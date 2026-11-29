BeforeAll {
	Import-Module Microsoft.Graph.Authentication
	$script:path = Join-Path $PSScriptRoot '../Get-ReviewAssignmentReconciliation.ps1'
	$script:catalog = '11111111-1111-1111-1111-111111111111'
	$script:group = '22222222-2222-2222-2222-222222222222'
	$script:userId = '33333333-3333-3333-3333-333333333333'
	$script:targetPackageId = '44444444-4444-4444-4444-444444444444'
	$script:targetReviewId = '55555555-5555-5555-5555-555555555555'
	$script:base = 'https://graph.microsoft.com/v1.0'
	function Invoke-Report {
		param([string]$Path)
		& $script:path -CatalogId $script:catalog `
			-ReviewPrefix 'AR ' -ReviewStartedFrom '2025-12-01T00:00:00Z' -ReviewStartedBefore '2026-01-04T00:00:00Z' `
			-ReportPath $Path
	}
	function Invoke-Approval {
		param([switch]$Apply, [switch]$Preview)
		$scope = @{
			CatalogId = $script:catalog
			ReviewPrefix = 'AR '; ReviewStartedFrom = '2025-12-01T00:00:00Z'; ReviewStartedBefore = '2026-01-04T00:00:00Z'
		}
		& $script:path @scope -ReportPath $script:reportPath -AuditPath $script:auditPath `
			-Remediate -WhatIf:($Preview -or -not $Apply) -Confirm:$false
	}
	function Read-Audit {
		@(Get-Content -LiteralPath $script:auditPath | ForEach-Object { $_ | ConvertFrom-Json })
	}
	function Invoke-TargetedCheck {
		& $script:path -CatalogId $script:catalog -AccessPackageId $script:targetPackageId `
			-ReviewId $script:targetReviewId -GroupId $script:group -ReportPath $script:reportPath
	}
	function New-CandidateCsv {
		$rows = @(foreach ($assignment in $script:fixture.Assignments) {
			$decision = @($script:fixture.Decisions | Where-Object { $_.principal.id -eq $assignment.target.objectId })[0]
			[pscustomobject]@{
				TenantId = 'tenant'; AssignmentId = $assignment.id; PackageId = $script:fixture.Package.id
				UserId = $assignment.target.objectId; GroupId = $script:group; ReviewId = 'review-1'
				InstanceId = 'instance-1'; DecisionId = $decision.id
				ReviewedAt = [string]$decision.reviewedDateTime; AppliedAt = [string]$decision.appliedDateTime
			}
		})
		$path = Join-Path $TestDrive "$([guid]::NewGuid()).candidates.csv"
		$rows | Export-Csv -LiteralPath $path -NoTypeInformation
		$path
	}
	function Invoke-CsvRemediation {
		param([string]$Csv, [switch]$Apply, [switch]$Preview)
		& $script:path -CatalogId $script:catalog -InputCsv $Csv `
			-ReportPath $script:reportPath -AuditPath $script:auditPath `
			-Remediate -WhatIf:($Preview -or -not $Apply) -Confirm:$false
	}
}

Describe 'Review assignment reconciliation' {
	BeforeEach {
		$script:fixture = @{
			Decisions = @(@{
				id = 'decision-1'; decision = 'Deny'; applyResult = 'AppliedSuccessfully'
				principalLink = "$script:base/users/$script:userId"; resourceLink = "$script:base/groups/$script:group"
				principal = @{ id = $script:userId; displayName = 'Example' }
				reviewedDateTime = '2026-01-02T12:00:00Z'
			})
			Instance = @{ id = 'instance-1'; startDateTime = '2025-12-15T00:00:00Z'; endDateTime = '2026-01-02T00:00:00Z'
				status = 'Completed'; scope = @{ query = "/groups/$script:group/members"; queryType = 'MicrosoftGraph' } }
			Roles = @(@{ role = @{ originSystem = 'AadGroup'; originId = "Member_$script:group" }
				scope = @{ originSystem = 'AadGroup'; originId = $script:group; isRootScope = $true } })
			Assignments = @(@{ id = 'assignment-1'; state = 'delivered'; target = @{ objectId = $script:userId } })
			Requests = @(@{ id = 'request-1'; requestType = 'adminAdd'; state = 'delivered'; createdDateTime = '2026-01-02T00:00:00Z'; assignment = @{ id = 'assignment-1'; target = @{ objectId = $script:userId } } })
			Package = @{ id = 'package-1'; displayName = 'Package'; createdDateTime = '2026-01-02T00:00:00Z'; catalog = @{ id = $script:catalog } }
			ExtraDefinitions = @(); OtherDecisions = @(); OtherStatus = 'Completed'; OtherScope = $null; LiveRoles = $null; LiveDecision = $null; LiveAssignments = $null
			ExtraPackages = @(); OtherPackageRoles = @()
			TargetMembers = @(); TargetInstances = $null
			Broken = $false; NextPage = $null; FailPost = $false; ResponseState = 'submitted'
			Posts = [System.Collections.Generic.List[object]]::new()
		}
		Mock Get-MgContext { @{ TenantId = 'tenant'; Environment = 'Global'; AuthType = 'AppOnly'; Scopes = @('AccessReview.Read.All', 'EntitlementManagement.ReadWrite.All') } }
		Mock Get-MgEnvironment { @{ GraphEndpoint = 'https://graph.microsoft.com' } }
		Mock Write-Progress {}
		$fixture = $script:fixture
		Mock Invoke-MgGraphRequest ({
			param($Method, $Uri, $OutputType, $Body, $ContentType)
			if ($Method -eq 'POST') {
				$fixture.Posts.Add(($Body | ConvertFrom-Json))
				if ($fixture.FailPost) { throw 'Simulated network failure' }
				return @{ id = 'remove-request'; state = $fixture.ResponseState }
			}
			if ($Method -ne 'GET') { throw 'Unexpected write method' }
			switch -Regex ($Uri) {
				'/accessPackages/44444444-4444-4444-4444-444444444444\?' {
					return @{ id = '44444444-4444-4444-4444-444444444444'; catalog = $fixture.Package.catalog; resourceRoleScopes = $fixture.Roles }
				}
				'/definitions/55555555-5555-5555-5555-555555555555/instances$' {
					if ($null -ne $fixture.TargetInstances) { return @{ value = $fixture.TargetInstances } }
					return @{ value = @($fixture.Instance) }
				}
				'/groups/22222222-2222-2222-2222-222222222222/members/microsoft.graph.user\?' {
					return @{ value = $fixture.TargetMembers }
				}
				'/accessReviews/definitions$' { return @{ value = @(@{ id = 'review-1'; displayName = 'AR example' }) + $fixture.ExtraDefinitions; '@odata.nextLink' = $fixture.NextPage } }
				'/accessReviews/definitions\?page=2$' { return @{ value = @() } }
				'/definitions/review-1$' { return @{ id = 'review-1'; displayName = 'AR example' } }
				'/definitions/review-1/instances$' { return @{ value = @($fixture.Instance) } }
				'/definitions/review-1/instances/instance-1$' { return $fixture.Instance }
				'/instances/instance-1/decisions/([^/]+)$' {
					$id = $Matches[1]
					if ($id -eq 'decision-1' -and $fixture.LiveDecision) { return $fixture.LiveDecision }
					return @($fixture.Decisions | Where-Object { $_.id -eq $id })[0]
				}
				'/instances/instance-1/decisions$' {
					if ($fixture.Broken) { return @{} }
					return @{ value = $fixture.Decisions }
				}
				'/definitions/review-2/instances$' {
					$scope = if ($null -ne $fixture.OtherScope) { $fixture.OtherScope } else { $fixture.Instance.scope }
					return @{ value = @(@{ id = 'instance-2'; status = $fixture.OtherStatus; scope = $scope }) }
				}
				'/instances/instance-2/decisions$' { return @{ value = $fixture.OtherDecisions } }
				'/accessPackages\?\$filter=.*&\$expand=catalog$' { return @{ value = @($fixture.Package) + $fixture.ExtraPackages } }
				'/accessPackages/package-1\?\$expand=catalog,' {
					$roles = if ($null -ne $fixture.LiveRoles) { $fixture.LiveRoles } else { $fixture.Roles }
					return @{ id = $fixture.Package.id; createdDateTime = $fixture.Package.createdDateTime; catalog = $fixture.Package.catalog; resourceRoleScopes = $roles }
				}
				'/accessPackages/package-1\?' { return @{ id = 'package-1'; resourceRoleScopes = $fixture.Roles } }
				'/accessPackages/package-2\?' { return @{ id = 'package-2'; resourceRoleScopes = $fixture.OtherPackageRoles } }
				'/assignments/([^?]+)\?' {
					$id = $Matches[1]
					$items = if ($null -ne $fixture.LiveAssignments) { $fixture.LiveAssignments } else { $fixture.Assignments }
					$match = @($items | Where-Object { $_.id -eq $id })
					if ($match.Count -ne 1) { throw 'Assignment not found' }
					$result = $match[0].Clone()
					$result.accessPackage = @{ id = $fixture.Package.id }
					return $result
				}
				'/assignments\?' { return @{ value = $fixture.Assignments } }
				'/assignmentRequests\?' { return @{ value = $fixture.Requests } }
				default { throw "Unexpected Graph URI: $Uri" }
			}
		}.GetNewClosure())
		$script:reportPath = Join-Path $TestDrive "$([guid]::NewGuid()).json"
		$script:auditPath = Join-Path $TestDrive "$([guid]::NewGuid()).jsonl"
	}

	It 'matches an applied group decision to an assignment without adminAdd history' {
		$script:fixture.Requests = @()
		Invoke-Report $script:reportPath
		$report = Get-Content -LiteralPath $script:reportPath -Raw | ConvertFrom-Json
		$report.Results.Count | Should -Be 1
		$report.Results[0].Review.ApplyResult | Should -Be 'AppliedSuccessfully'
		$report.Results[0].Assignment.Id | Should -Be 'assignment-1'
		$report.Results[0].Reason | Should -Match 'Candidate for removal'
		$report.PreliminaryCandidateCount | Should -Be 1
		(Import-Csv -LiteralPath $report.PreliminarySelectionPath).AssignmentId | Should -Be 'assignment-1'
		Should -Invoke Invoke-MgGraphRequest -ParameterFilter { $Method -ne 'GET' } -Times 0
	}

	It 'tests only the selected package and review without tenant-wide conflict scans or writes' {
		$script:fixture.TargetMembers = @(@{ id = $script:userId })
		$summary = Invoke-TargetedCheck
		$summary.DeliveredAssignments | Should -Be 1
		$summary.UniqueAppliedUserDenys | Should -Be 1
		$summary.CurrentDirectUserMembers | Should -Be 1
		$summary.MatchingAssignments | Should -Be 1
		$summary.MatchingUsersStillInGroup | Should -Be 1
		$report = Get-Content -LiteralPath $script:reportPath -Raw | ConvertFrom-Json
		$report.Mode | Should -Be 'TargetedReadOnlyCheck'
		$report.Matches[0].AssignmentId | Should -Be 'assignment-1'
		Test-Path -LiteralPath "$script:reportPath.candidates.csv" | Should -BeFalse
		Should -Invoke Invoke-MgGraphRequest -Times 0 -ParameterFilter {
			$Method -ne 'GET' -or $Uri -match '/accessReviews/definitions$|/assignmentRequests\?'
		}
	}

	It 'separates nested and unapplied Denys while matching a denied user no longer in the group' {
		$nested = $script:fixture.Decisions[0].Clone()
		$nested.id = 'nested'
		$nested.principalLink = "$script:base/groups/66666666-6666-6666-6666-666666666666"
		$nested.principal = @{ id = '66666666-6666-6666-6666-666666666666' }
		$unapplied = $script:fixture.Decisions[0].Clone()
		$unapplied.id = 'unapplied'
		$unapplied.applyResult = 'NotApplied'
		$script:fixture.Decisions += @($nested, $unapplied)
		$script:fixture.Assignments += @{ id = 'expired'; state = 'expired'; target = @{ objectId = $script:userId } }
		$summary = Invoke-TargetedCheck
		$summary.DenyDecisions | Should -Be 3
		$summary.NestedGroupDenys | Should -Be 1
		$summary.ExcludedUserDenys | Should -Be 1
		$summary.TotalAssignments | Should -Be 2
		$summary.DeliveredAssignments | Should -Be 1
		$summary.MatchingAssignments | Should -Be 1
		$summary.MatchingUsersStillInGroup | Should -Be 0
		$script:fixture.Posts.Count | Should -Be 0
	}

	It 'selects the latest instance instead of combining historical Denys' {
		$latest = $script:fixture.Instance.Clone()
		$latest.id = 'instance-2'
		$latest.startDateTime = '2026-01-03T00:00:00Z'
		$script:fixture.TargetInstances = @($script:fixture.Instance, $latest)
		$summary = Invoke-TargetedCheck
		$summary.InstanceId | Should -Be 'instance-2'
		$summary.MatchingAssignments | Should -Be 0
		Should -Invoke Invoke-MgGraphRequest -Times 0 -ParameterFilter { $Uri -match '/instances/instance-1/decisions$' }
	}

	It 'matches actual user IDs rather than subtracting the supplied large assignment and membership totals' {
		$script:fixture.Assignments = @(foreach ($n in 1..2766) {
			$id = 'aaaaaaaa-aaaa-aaaa-aaaa-{0:x12}' -f $n
			@{ id = "assignment-$n"; state = 'delivered'; target = @{ objectId = $id } }
		})
		$script:fixture.Decisions = @(foreach ($n in @((1..1000) + (3001..3433))) {
			$id = 'aaaaaaaa-aaaa-aaaa-aaaa-{0:x12}' -f $n
			@{ id = "deny-$n"; decision = 'Deny'; applyResult = 'AppliedSuccessfully'
				resourceLink = "$script:base/groups/$script:group"; principalLink = "$script:base/users/$id"
				principal = @{ id = $id } }
		})
		$script:fixture.TargetMembers = @(foreach ($n in 1..1462) {
			@{ id = ('aaaaaaaa-aaaa-aaaa-aaaa-{0:x12}' -f $n) }
		})
		$summary = Invoke-TargetedCheck
		$summary.DeliveredAssignments | Should -Be 2766
		$summary.DenyDecisions | Should -Be 1433
		$summary.CurrentDirectUserMembers | Should -Be 1462
		$summary.MatchingAssignments | Should -Be 1000
		$script:fixture.Posts.Count | Should -Be 0
	}

	It 'requires exactly the selected group Member role before a targeted test' {
		$script:fixture.Roles += $script:fixture.Roles[0]
		{ Invoke-TargetedCheck } | Should -Throw '*exactly the selected group Member role*'
		$script:fixture.Posts.Count | Should -Be 0
	}

	It 'does not allow targeted testing to submit remediation requests' {
		{ & $script:path -CatalogId $script:catalog -AccessPackageId $script:targetPackageId `
			-ReviewId $script:targetReviewId -GroupId $script:group -Remediate -ReportPath $script:reportPath } |
			Should -Throw
		$script:fixture.Posts.Count | Should -Be 0
	}

	It 'finds and remediates an assignment in one run without an adminAdd or CSV input' {
		$script:fixture.Requests = @()
		Invoke-Approval -Apply
		$script:fixture.Posts.Count | Should -Be 1
		$script:fixture.Posts[0].assignment.id | Should -Be 'assignment-1'
	}

	It 'reuses a real preview CSV without repeating the inventory or tenant-wide conflict scan' {
		Invoke-Report $script:reportPath
		$sourceReport = $script:reportPath
		$sourceCsv = "$sourceReport.candidates.csv"
		$original = Get-Content -LiteralPath $sourceCsv -Raw
		$script:reportPath = Join-Path $TestDrive "$([guid]::NewGuid()).json"
		Invoke-CsvRemediation -Csv $sourceCsv -Apply
		$script:fixture.Posts.Count | Should -Be 1
		$script:fixture.Posts[0].assignment.id | Should -Be 'assignment-1'
		(Get-Content -LiteralPath $sourceCsv -Raw) | Should -Be $original
		$report = Get-Content -LiteralPath $script:reportPath -Raw | ConvertFrom-Json
		$report.Mode | Should -Be 'CsvSelection'
		$report.ConflictCheckPerformed | Should -BeFalse
		@((Read-Audit) | Where-Object Type -EQ 'Started')[0].SourceCsv | Should -Be $sourceCsv
		Should -Invoke Invoke-MgGraphRequest -Times 1 -ParameterFilter { $Uri -match '/accessReviews/definitions$' }
		Should -Invoke Invoke-MgGraphRequest -Times 1 -ParameterFilter { $Uri -match '/definitions/review-1/instances$' }
	}

	It 'revalidates CSV selections with WhatIf without any inventory scan or writes' {
		$csv = New-CandidateCsv
		Invoke-CsvRemediation -Csv $csv -Preview
		$script:fixture.Posts.Count | Should -Be 0
		@((Read-Audit) | Where-Object Type -EQ 'Preview').Count | Should -Be 1
		Should -Invoke Invoke-MgGraphRequest -Times 0 -ParameterFilter {
			$Method -ne 'GET' -or $Uri -match '/accessReviews/definitions$|/definitions/[^/]+/instances$|/instances/[^/]+/decisions$|/accessPackages\?'
		}
	}

	It 'supports read-only CSV revalidation without applying a new default lookback window' {
		$csv = New-CandidateCsv
		& $script:path -CatalogId $script:catalog -InputCsv $csv -ReportPath $script:reportPath
		$report = Get-Content -LiteralPath $script:reportPath -Raw | ConvertFrom-Json
		$report.Results[0].Reason | Should -Match '^Revalidated CSV match'
		$script:fixture.Posts.Count | Should -Be 0
		Test-Path -LiteralPath "$script:reportPath.candidates.csv" | Should -BeFalse
	}

	It 'still respects an explicit review window when processing CSV selections' {
		$csv = New-CandidateCsv
		& $script:path -CatalogId $script:catalog -InputCsv $csv -ReportPath $script:reportPath `
			-AuditPath $script:auditPath -Remediate -Confirm:$false `
			-ReviewStartedFrom '2026-01-01T00:00:00Z' -ReviewStartedBefore '2026-01-04T00:00:00Z'
		$script:fixture.Posts.Count | Should -Be 0
		@((Read-Audit) | Where-Object Type -EQ 'Skipped')[0].Reason | Should -Match 'outside the chosen window'
	}

	It 'rejects an empty candidate CSV instead of implying there is nothing to remediate' {
		$csv = New-CandidateCsv
		(Get-Content -LiteralPath $csv -First 1) | Set-Content -LiteralPath $csv
		{ Invoke-CsvRemediation -Csv $csv -Apply } | Should -Throw '*contains no candidates*'
		$script:fixture.Posts.Count | Should -Be 0
	}

	It 'skips a CSV selection when fresh evidence no longer permits removal' -TestCases @(
		@{ Change = 'approval'; Reason = 'applied Deny' }
		@{ Change = 'expired'; Reason = 'delivered assignment' }
		@{ Change = 'target'; Reason = 'directory user' }
		@{ Change = 'roles'; Reason = 'exactly one matching' }
		@{ Change = 'pending'; Reason = 'pending or unresolved' }
	) {
		param($Change, $Reason)
		$csv = New-CandidateCsv
		switch ($Change) {
			'approval' { $script:fixture.Decisions[0].decision = 'Approve' }
			'expired' { $script:fixture.Assignments[0].state = 'expired' }
			'target' { $script:fixture.Assignments[0].target.objectId = '66666666-6666-6666-6666-666666666666' }
			'roles' { $script:fixture.Roles += $script:fixture.Roles[0] }
			'pending' {
				$script:fixture.Requests = @(@{ id = 'pending'; requestType = 'adminRemove'; state = 'submitted'
					assignment = @{ id = 'assignment-1'; target = @{ objectId = $script:userId } } })
			}
		}
		Invoke-CsvRemediation -Csv $csv -Apply
		$script:fixture.Posts.Count | Should -Be 0
		@((Read-Audit) | Where-Object Type -EQ 'Skipped')[0].Reason | Should -Match $Reason
	}

	It 'rejects invalid CSV selections before submitting any removals' -TestCases @(
		@{ Invalid = 'tenant'; Message = 'different tenant' }
		@{ Invalid = 'column'; Message = 'missing column' }
		@{ Invalid = 'duplicate'; Message = 'duplicate assignment' }
		@{ Invalid = 'timestamp'; Message = 'invalid*timestamp' }
	) {
		param($Invalid, $Message)
		$csv = New-CandidateCsv
		$items = @(Import-Csv -LiteralPath $csv)
		switch ($Invalid) {
			'tenant' { $items[0].TenantId = 'another-tenant' }
			'column' { $items = @($items | Select-Object -Property * -ExcludeProperty GroupId) }
			'duplicate' { $items += $items[0] }
			'timestamp' { $items[0].ReviewedAt = 'not-a-date' }
		}
		$items | Export-Csv -LiteralPath $csv -NoTypeInformation
		{ Invoke-CsvRemediation -Csv $csv -Apply } | Should -Throw "*$Message*"
		$script:fixture.Posts.Count | Should -Be 0
	}

	It 'round-trips spreadsheet escaping without changing the assignment removed from CSV' {
		$script:fixture.Assignments[0].id = '-assignment-1'
		$csv = New-CandidateCsv
		$item = Import-Csv -LiteralPath $csv
		$item.AssignmentId = "'-assignment-1"
		$item | Export-Csv -LiteralPath $csv -NoTypeInformation
		Invoke-CsvRemediation -Csv $csv -Apply
		$script:fixture.Posts[0].assignment.id | Should -Be '-assignment-1'
	}

	It 'revalidates every CSV row while caching package-level reads' {
		$script:fixture.Requests = @()
		foreach ($n in 2..10) {
			$user = ([guid]::NewGuid()).ToString()
			$script:fixture.Decisions += @{ id = "decision-$n"; decision = 'Deny'; applyResult = 'AppliedSuccessfully'
				principalLink = "$script:base/users/$user"; resourceLink = "$script:base/groups/$script:group"
				principal = @{ id = $user }; reviewedDateTime = '2026-01-02T12:00:00Z' }
			$script:fixture.Assignments += @{ id = "assignment-$n"; state = 'delivered'; target = @{ objectId = $user } }
		}
		$csv = New-CandidateCsv
		Invoke-CsvRemediation -Csv $csv -Apply
		$script:fixture.Posts.Count | Should -Be 10
		Should -Invoke Invoke-MgGraphRequest -Times 1 -ParameterFilter { $Uri -match '/accessPackages/package-1\?\$expand=catalog,' }
		Should -Invoke Invoke-MgGraphRequest -Times 1 -ParameterFilter { $Uri -match '/assignments\?' }
		Should -Invoke Invoke-MgGraphRequest -Times 1 -ParameterFilter { $Method -eq 'GET' -and $Uri -match '/assignmentRequests\?' }
		Should -Invoke Invoke-MgGraphRequest -Times 10 -ParameterFilter { $Uri -match '/decisions/decision-[^/]+$' }
		Should -Invoke Invoke-MgGraphRequest -Times 10 -ParameterFilter { $Uri -match '/assignments/assignment-[^?]+\?' }
	}

	It 'stops CSV remediation and audits an uncertain POST without retrying' {
		$csv = New-CandidateCsv
		$script:fixture.FailPost = $true
		{ Invoke-CsvRemediation -Csv $csv -Apply } | Should -Throw '*outcome is unknown*'
		$script:fixture.Posts.Count | Should -Be 1
		@((Read-Audit) | Where-Object Type -EQ 'Unknown').Count | Should -Be 1
		@((Read-Audit) | Where-Object Type -EQ 'Submitted').Count | Should -Be 0
	}

	It 'sanitizes CSV values without changing the assignment ID used for removal' {
		$script:fixture.Assignments[0].id = '-assignment-1'
		$script:fixture.Requests = @()
		Invoke-Approval -Apply
		$script:fixture.Posts[0].assignment.id | Should -Be '-assignment-1'
		@((Read-Audit) | Where-Object Type -EQ 'Skipped').Count | Should -Be 0
		(Import-Csv -LiteralPath "$script:reportPath.candidates.csv").AssignmentId | Should -Be "'-assignment-1"
	}

	It 'reports unidentifiable decisions instead of inferring group membership' {
		$script:fixture.Decisions[0].resourceLink = "$script:base/servicePrincipals/$script:group"
		Invoke-Report $script:reportPath
		$report = Get-Content -LiteralPath $script:reportPath -Raw | ConvertFrom-Json
		$report.Results.Count | Should -Be 0
		$report.UnmatchedDecisions.Count | Should -Be 1
		$report.UnmatchedDecisions[0].MissingGroup | Should -BeTrue
		$report.UnmatchedDecisions[0].MissingUser | Should -BeFalse
	}

	It 'ignores explicit application denials instead of reporting them as unknown group decisions' {
		$script:fixture.Decisions[0].resourceLink = $null
		$script:fixture.Decisions[0].resource = @{ type = 'ServicePrincipal'; id = '55555555-5555-5555-5555-555555555555' }
		$script:fixture.Instance.scope = @{}
		Invoke-Report $script:reportPath
		$report = Get-Content -LiteralPath $script:reportPath -Raw | ConvertFrom-Json
		$report.UnmatchedDecisions.Count | Should -Be 0
		$report.PreliminaryCandidateCount | Should -Be 0
	}

	It 'reports nested-group denials separately without blocking applied user denials' -TestCases @(
		@{ TypedIdentity = $false }
		@{ TypedIdentity = $true }
	) {
		param($TypedIdentity)
		$nestedGroup = '44444444-4444-4444-4444-444444444444'
		$decision = $script:fixture.Decisions[0].Clone()
		$decision.id = 'nested-denial'
		$decision.principalLink = "$script:base/groups/$nestedGroup"
		$decision.principal = @{ id = $nestedGroup }
		if ($TypedIdentity) { $decision.principal.'@odata.type' = '#microsoft.graph.identity' }
		$script:fixture.Decisions += $decision
		Invoke-Approval -Apply
		$script:fixture.Posts.Count | Should -Be 1
		$script:fixture.Posts[0].assignment.id | Should -Be 'assignment-1'
		$report = Get-Content -LiteralPath $script:reportPath -Raw | ConvertFrom-Json
		$report.UnmatchedDecisions.Count | Should -Be 0
		$report.ExcludedGroupPrincipalDecisions.Count | Should -Be 1
		$report.ExcludedGroupPrincipalDecisions[0].PrincipalGroupId | Should -Be $nestedGroup
		$report.ExcludedConflictGroupPrincipalCount | Should -Be 1
		$report.Results.Count | Should -Be 1
	}

	It 'does not infer user removals from a nested-group denial alone' {
		$nestedGroup = '44444444-4444-4444-4444-444444444444'
		$script:fixture.Decisions[0].principalLink = "$script:base/groups/$nestedGroup"
		$script:fixture.Decisions[0].principal = @{ id = $nestedGroup }
		Invoke-Approval -Apply
		$script:fixture.Posts.Count | Should -Be 0
		$report = Get-Content -LiteralPath $script:reportPath -Raw | ConvertFrom-Json
		$report.UnmatchedDecisions.Count | Should -Be 0
		$report.ExcludedGroupPrincipalDecisions.Count | Should -Be 1
		$report.PreliminaryCandidateCount | Should -Be 0
	}

	It 'does not infer a group from a conflicting structured resource' {
		$script:fixture.Decisions[0].resourceLink = $null
		$script:fixture.Decisions[0].resource = @{ type = 'Group'; id = '55555555-5555-5555-5555-555555555555' }
		Invoke-Approval -Apply
		$script:fixture.Posts.Count | Should -Be 0
		$report = Get-Content -LiteralPath $script:reportPath -Raw | ConvertFrom-Json
		$report.UnmatchedDecisions.Count | Should -Be 1
	}

	It 'does not infer group access from an application resource with a group scope' {
		$script:fixture.Decisions[0].resourceLink = $null
		$script:fixture.Decisions[0].resource = @{ type = 'ServicePrincipal'; id = '55555555-5555-5555-5555-555555555555' }
		Invoke-Approval -Apply
		$script:fixture.Posts.Count | Should -Be 0
		$report = Get-Content -LiteralPath $script:reportPath -Raw | ConvertFrom-Json
		$report.UnmatchedDecisions.Count | Should -Be 1
	}

	It 'uses the direct group scope and typed user when decision links are absent' {
		$script:fixture.Decisions[0].resourceLink = $null
		$script:fixture.Decisions[0].principalLink = $null
		$script:fixture.Decisions[0].principal.'@odata.type' = '#microsoft.graph.userIdentity'
		Invoke-Report $script:reportPath
		$report = Get-Content -LiteralPath $script:reportPath -Raw | ConvertFrom-Json
		$report.PreliminaryCandidateCount | Should -Be 1
		(Import-Csv -LiteralPath $report.PreliminarySelectionPath).UserId | Should -Be $script:userId
	}

	It 'matches the filtered instance scope and Applied status shown in Graph examples' {
		$script:fixture.Instance.scope.query = "/v1.0/groups/$script:group/members/microsoft.graph.user/?`$count=true&`$filter=(userType eq 'Guest')"
		$script:fixture.Instance.status = 'Applied'
		$script:fixture.Decisions[0].resourceLink = $null
		$script:fixture.Decisions[0].principal.'@odata.type' = '#microsoft.graph.userIdentity'
		$script:fixture.Requests = @()
		Invoke-Report $script:reportPath
		$report = Get-Content -LiteralPath $script:reportPath -Raw | ConvertFrom-Json
		$report.UnmatchedDecisions.Count | Should -Be 0
		$report.PreliminaryCandidateCount | Should -Be 1
		(Import-Csv -LiteralPath $report.PreliminarySelectionPath).AssignmentId | Should -Be 'assignment-1'
		$script:fixture.Posts.Count | Should -Be 0
	}

	It 'removes an applied denial with a filtered direct group scope in one run' {
		$script:fixture.Instance.scope.query = "/v1.0/groups/$script:group/members/microsoft.graph.user/?`$count=true&`$filter=(userType eq 'Guest')"
		$script:fixture.Instance.status = 'Applied'
		$script:fixture.Decisions[0].resourceLink = $null
		$script:fixture.Requests = @()
		Invoke-Approval -Apply
		$script:fixture.Posts.Count | Should -Be 1
		$script:fixture.Posts[0].assignment.id | Should -Be 'assignment-1'
	}

	It 'matches a relative direct-members query with an explicit group query root' {
		$script:fixture.Instance.scope = @{ query = "./members/microsoft.graph.user/?`$filter=(userType eq 'Guest')"
			queryRoot = "/v1.0/groups/$script:group"; queryType = 'MicrosoftGraph' }
		$script:fixture.Instance.status = 'Applied'
		$script:fixture.Decisions[0].resourceLink = $null
		$script:fixture.Requests = @()
		Invoke-Approval -Apply
		$script:fixture.Posts.Count | Should -Be 1
		$script:fixture.Posts[0].assignment.id | Should -Be 'assignment-1'
	}

	It 'does not infer a group from a relative query with a generic group root' {
		$script:fixture.Instance.scope = @{ query = "./members/microsoft.graph.user/?`$filter=(userType eq 'Guest')"
			queryRoot = '/v1.0/groups'; queryType = 'MicrosoftGraph' }
		$script:fixture.Decisions[0].resourceLink = $null
		Invoke-Approval -Apply
		$script:fixture.Posts.Count | Should -Be 0
		$report = Get-Content -LiteralPath $script:reportPath -Raw | ConvertFrom-Json
		$report.UnmatchedDecisions.Count | Should -Be 1
	}

	It 'does not infer a direct group review from a filtered transitive-members scope' {
		$script:fixture.Instance.scope.query = "/v1.0/groups/$script:group/transitiveMembers/microsoft.graph.user/?`$filter=(userType eq 'Guest')"
		$script:fixture.Decisions[0].resourceLink = $null
		Invoke-Approval -Apply
		$script:fixture.Posts.Count | Should -Be 0
		$report = Get-Content -LiteralPath $script:reportPath -Raw | ConvertFrom-Json
		$report.UnmatchedDecisions.Count | Should -Be 1
	}

	It 'does not remove an assignment when the decision group conflicts with the instance scope' {
		$other = '44444444-4444-4444-4444-444444444444'
		$script:fixture.Instance.scope.query = "/v1.0/groups/$other/members/microsoft.graph.user/?`$count=true"
		Invoke-Approval -Apply
		$script:fixture.Posts.Count | Should -Be 0
		@((Read-Audit) | Where-Object Type -EQ 'Skipped')[0].Reason | Should -Match 'direct group membership'
	}

	It 'does not remove an assignment when a review is still in progress' {
		$script:fixture.Instance.status = 'InProgress'
		Invoke-Approval -Apply
		$script:fixture.Posts.Count | Should -Be 0
		@((Read-Audit) | Where-Object Type -EQ 'Skipped')[0].Reason | Should -Match 'finished with an applied Deny'
	}

	It 'does not report other decisions as unidentified denials' {
		$script:fixture.Decisions[0].decision = 'NotReviewed'
		$script:fixture.Decisions[0].resourceLink = $null
		$script:fixture.Instance.scope = @{}
		Invoke-Report $script:reportPath
		$report = Get-Content -LiteralPath $script:reportPath -Raw | ConvertFrom-Json
		$report.UnmatchedDecisions.Count | Should -Be 0
		$report.PreliminaryCandidateCount | Should -Be 0
	}

	It 'does not infer an untyped principal when the user link is missing' {
		$script:fixture.Decisions[0].principalLink = $null
		Invoke-Report $script:reportPath
		$report = Get-Content -LiteralPath $script:reportPath -Raw | ConvertFrom-Json
		$report.UnmatchedDecisions.Count | Should -Be 1
		$report.PreliminaryCandidateCount | Should -Be 0
	}

	It 'does not match another user assignment' {
		$script:fixture.Assignments[0].target.objectId = '44444444-4444-4444-4444-444444444444'
		Invoke-Report $script:reportPath
		$report = Get-Content -LiteralPath $script:reportPath -Raw | ConvertFrom-Json
		$report.PreliminaryCandidateCount | Should -Be 0
	}

	It 'does not match an unrelated reviewed group' {
		$other = '44444444-4444-4444-4444-444444444444'
		$script:fixture.Decisions[0].resourceLink = "$script:base/groups/$other"
		$script:fixture.Instance.scope.query = "/groups/$other/members"
		Invoke-Report $script:reportPath
		$report = Get-Content -LiteralPath $script:reportPath -Raw | ConvertFrom-Json
		$report.PreliminaryCandidateCount | Should -Be 0
		$report.DecisionsWithoutMatchingPackage.Count | Should -Be 1
	}

	It 'reports multiple resource roles for manual review' {
		$script:fixture.Roles += @{ role = @{ originSystem = 'AadApplication'; originId = 'app' }; scope = @{ originSystem = 'AadApplication'; originId = 'app' } }
		$script:fixture.Requests[0].assignment.id = 'different-assignment'
		Invoke-Report $script:reportPath
		$report = Get-Content -LiteralPath $script:reportPath -Raw | ConvertFrom-Json
		$report.Results[0].ResourceRoles.Count | Should -Be 2
		$report.PreliminaryCandidateCount | Should -Be 0
		$report.Results[0].Reason | Should -Match 'manual review'
	}

	It 'fails instead of saving an incomplete collection' {
		$script:fixture.Broken = $true
		{ Invoke-Report $script:reportPath } | Should -Throw '*incomplete collection*'
		Test-Path -LiteralPath $script:reportPath | Should -BeFalse
	}

	It 'follows Graph pages' {
		$script:fixture.NextPage = "$script:base/identityGovernance/accessReviews/definitions?page=2"
		Invoke-Report $script:reportPath
		$report = Get-Content -LiteralPath $script:reportPath -Raw | ConvertFrom-Json
		$report.PreliminaryCandidateCount | Should -Be 1
		Should -Invoke Invoke-MgGraphRequest -ParameterFilter { $Uri -like '*definitions?page=2' } -Times 1
	}

	It 'refuses a paging URL outside the connected Graph endpoint' {
		$script:fixture.NextPage = 'https://example.invalid/v1.0/page'
		{ Invoke-Report $script:reportPath } | Should -Throw '*invalid or repeated paging URL*'
		Test-Path -LiteralPath $script:reportPath | Should -BeFalse
	}

	It 'reports missing assignment targets as an incomplete match' {
		$script:fixture.Assignments[0].target = @{}
		Invoke-Report $script:reportPath
		$report = Get-Content -LiteralPath $script:reportPath -Raw | ConvertFrom-Json
		$report.PackageIssues[0].Reason | Should -Match 'target object ID'
		$report.Results[0].Assignment | Should -BeNullOrEmpty
	}

	It 'never overwrites a previous report' {
		Set-Content -LiteralPath $script:reportPath -Value 'previous report'
		{ Invoke-Report $script:reportPath } | Should -Throw '*already exists*'
		Get-Content -LiteralPath $script:reportPath | Should -Be 'previous report'
	}

	It 'checks all packages in the catalog and reviews that overlap the 30-day default' {
		$now = [datetimeoffset]::UtcNow
		$script:fixture.Package.createdDateTime = $now.AddDays(-400).ToString('o')
		$script:fixture.Instance.startDateTime = $now.AddDays(-60).ToString('o')
		$script:fixture.Instance.endDateTime = $now.AddDays(-1).ToString('o')
		$script:fixture.Decisions[0].reviewedDateTime = $now.AddDays(-1).ToString('o')
		$script:fixture.Requests = @()
		& $script:path -CatalogId $script:catalog -ReportPath $script:reportPath
		$report = Get-Content -LiteralPath $script:reportPath -Raw | ConvertFrom-Json
		$report.ReviewWindowBasis | Should -Be 'ScheduledPeriodOverlap'
		$report.Results.Count | Should -Be 1
		$report.PreliminaryCandidateCount | Should -Be 1
		Should -Invoke Write-Progress -ParameterFilter { $Activity -eq 'Reconciling access reviews and assignments' -and $Completed } -Times 1
	}

	It 'previews an approved eligible assignment without writes' {
		Invoke-Approval
		$audit = Read-Audit
		@($audit | Where-Object Type -EQ 'Preview').Count | Should -Be 1
		$script:fixture.Posts.Count | Should -Be 0
	}

	It 'submits an adminRemove request for a revalidated approved assignment and audits it' {
		Invoke-Approval -Apply
		$script:fixture.Posts.Count | Should -Be 1
		$script:fixture.Posts[0].requestType | Should -Be 'adminRemove'
		$script:fixture.Posts[0].assignment.id | Should -Be 'assignment-1'
		$audit = Read-Audit
		@($audit | Where-Object Type -EQ 'Submitting').Count | Should -Be 1
		@($audit | Where-Object Type -EQ 'Submitted')[0].RequestId | Should -Be 'remove-request'
	}

	It 'submits multiple approved assignments without individual prompts' {
		$secondUser = '44444444-4444-4444-4444-444444444444'
		$script:fixture.Decisions += @{ id = 'decision-2'; decision = 'Deny'; applyResult = 'AppliedSuccessfully'
			principalLink = "$script:base/users/$secondUser"; resourceLink = "$script:base/groups/$script:group"
			principal = @{ id = $secondUser }; reviewedDateTime = '2026-01-02T12:00:00Z' }
		$script:fixture.Assignments += @{ id = 'assignment-2'; state = 'delivered'; target = @{ objectId = $secondUser } }
		$script:fixture.Requests += @{ id = 'request-2'; requestType = 'adminAdd'; state = 'delivered'; createdDateTime = '2026-01-02T00:00:00Z'; assignment = @{ id = 'assignment-2'; target = @{ objectId = $secondUser } } }
		Invoke-Approval -Apply
		$script:fixture.Posts.Count | Should -Be 2
		@((Read-Audit) | Where-Object Type -EQ 'Submitted').Count | Should -Be 2
		Should -Invoke Invoke-MgGraphRequest -ParameterFilter { $Uri -match '/definitions/review-1/instances/instance-1/decisions$' } -Times 1
		Should -Invoke Invoke-MgGraphRequest -ParameterFilter { $Uri -match '/accessPackages/package-1\?\$expand=catalog,' } -Times 1
		Should -Invoke Invoke-MgGraphRequest -ParameterFilter { $Uri -match '/assignmentRequests\?' -and $Method -eq 'GET' } -Times 1
	}

	It 'reuses review and package reads as assignment counts grow' {
		$script:fixture.Requests = @()
		foreach ($number in 2..10) {
			$user = ([guid]::NewGuid()).ToString()
			$script:fixture.Decisions += @{ id = "decision-$number"; decision = 'Deny'; applyResult = 'AppliedSuccessfully'
				principalLink = "$script:base/users/$user"; resourceLink = "$script:base/groups/$script:group"
				principal = @{ id = $user }; reviewedDateTime = '2026-01-02T12:00:00Z' }
			$script:fixture.Assignments += @{ id = "assignment-$number"; state = 'delivered'; target = @{ objectId = $user } }
		}
		Invoke-Approval -Apply
		$script:fixture.Posts.Count | Should -Be 10
		Should -Invoke Invoke-MgGraphRequest -ParameterFilter { $Uri -match '/definitions/review-1/instances$' } -Times 1
		Should -Invoke Invoke-MgGraphRequest -ParameterFilter { $Uri -match '/instances/instance-1/decisions$' } -Times 1
		Should -Invoke Invoke-MgGraphRequest -ParameterFilter { $Uri -match '/accessPackages/package-1\?\$expand=catalog,' } -Times 1
		Should -Invoke Invoke-MgGraphRequest -ParameterFilter { $Uri -match '/assignments\?' } -Times 2
		Should -Invoke Invoke-MgGraphRequest -ParameterFilter { $Uri -match '/assignmentRequests\?' -and $Method -eq 'GET' } -Times 1
		Should -Invoke Invoke-MgGraphRequest -ParameterFilter { $Uri -match '/assignments/assignment-[^?]+\?' } -Times 10
	}

	It 'keeps WhatIf read-only even when remediation is enabled' {
		Invoke-Approval -Apply -Preview
		$script:fixture.Posts.Count | Should -Be 0
		@((Read-Audit) | Where-Object Type -EQ 'Preview').Count | Should -Be 1
	}

	It 'refuses approval processing without tenant-wide entitlement permission' {
		Mock Get-MgContext { @{ TenantId = 'tenant'; Environment = 'Global'; AuthType = 'AppOnly'; Scopes = @('AccessReview.Read.All') } }
		{ Invoke-Approval } | Should -Throw '*EntitlementManagement.ReadWrite.All*'
		$script:fixture.Posts.Count | Should -Be 0
	}

	It 'skips a package containing another resource' {
		$script:fixture.Roles += @{ role = @{ originSystem = 'AadApplication'; originId = 'app' }; scope = @{ originSystem = 'AadApplication'; originId = 'app' } }
		Invoke-Approval -Apply
		$script:fixture.Posts.Count | Should -Be 0
		@((Read-Audit) | Where-Object Type -EQ 'Skipped')[0].Reason | Should -Match 'exactly one matching group Member role'
	}

	It 'skips a package that gains another resource after the inventory' {
		$script:fixture.LiveRoles = $script:fixture.Roles + @(@{ role = @{ originSystem = 'AadApplication' }; scope = @{ originSystem = 'AadApplication'; originId = 'app' } })
		Invoke-Approval -Apply
		$script:fixture.Posts.Count | Should -Be 0
		@((Read-Audit) | Where-Object Type -EQ 'Skipped')[0].Reason | Should -Match 'exactly one matching group Member role'
	}

	It 'does not exclude a group also used by a package outside the catalog' {
		$script:fixture.ExtraPackages = @(@{ id = 'package-2'; catalog = @{ id = '99999999-9999-9999-9999-999999999999' } })
		$script:fixture.OtherPackageRoles = $script:fixture.Roles
		Invoke-Approval -Apply
		$script:fixture.Posts.Count | Should -Be 1
	}

	It 'skips an applied result other than AppliedSuccessfully' {
		$script:fixture.Decisions[0].applyResult = 'AppliedSuccessfullyButObjectNotFound'
		Invoke-Approval -Apply
		$script:fixture.Posts.Count | Should -Be 0
		@((Read-Audit) | Where-Object Type -EQ 'Skipped')[0].Reason | Should -Match 'applied Deny'
	}

	It 'keeps unapplied denials out of the preview CSV' {
		$script:fixture.Decisions[0].applyResult = 'New'
		Invoke-Report $script:reportPath
		$report = Get-Content -LiteralPath $script:reportPath -Raw | ConvertFrom-Json
		$report.PreliminaryCandidateCount | Should -Be 0
		$report.Results[0].Reason | Should -Match 'applied Deny'
	}

	It 'separates other decisions from applied denials requiring review and prints the reason' {
		Mock Write-Host {}
		Mock Write-Warning {}
		$secondUser = '44444444-4444-4444-4444-444444444444'
		$script:fixture.Decisions[0].decision = 'Deny'
		$script:fixture.Decisions[0].applyResult = 'New'
		$script:fixture.Decisions += @{ id = 'decision-2'; decision = 'Deny'; applyResult = 'AppliedSuccessfully'
			principalLink = "$script:base/users/$secondUser"; resourceLink = "$script:base/groups/$script:group"
			principal = @{ id = $secondUser }; reviewedDateTime = '2026-01-02T12:00:00Z' }
		$script:fixture.Assignments += @{ id = 'assignment-2'; state = 'delivered'; target = @{ objectId = $secondUser } }
		$script:fixture.Roles += @{ role = @{ originSystem = 'AadApplication'; originId = 'app' }; scope = @{ originSystem = 'AadApplication'; originId = 'app' } }
		Invoke-Report $script:reportPath
		Should -Invoke Write-Warning -ParameterFilter { $Message -like '1 assignment(s) with an applied Deny*' } -Times 1
		Should -Invoke Write-Host -ParameterFilter { $Object -like '  1: The package is not exactly one matching group Member role*' } -Times 1
		Should -Invoke Write-Host -ParameterFilter { $Object -like '1 assignment(s) also matched decisions that were not confirmed applied Deny*' } -Times 1
		$report = Get-Content -LiteralPath $script:reportPath -Raw | ConvertFrom-Json
		$report.PreliminaryCandidateCount | Should -Be 0
	}

	It 'removes an assignment without any adminAdd history' {
		$script:fixture.Requests = @()
		Invoke-Approval -Apply
		$script:fixture.Posts.Count | Should -Be 1
	}

	It 'removes an applied denial without a review timestamp when there is no conflicting evidence' {
		$script:fixture.Decisions[0].reviewedDateTime = $null
		$script:fixture.Requests = @()
		Invoke-Approval -Apply
		$script:fixture.Posts.Count | Should -Be 1
	}

	It 'does not override a conflicting review when the denial has no review timestamp' {
		$script:fixture.Decisions[0].reviewedDateTime = $null
		$script:fixture.ExtraDefinitions = @(@{ id = 'review-2'; displayName = 'Other review' })
		$script:fixture.OtherDecisions = @(@{ id = 'other'; decision = 'Approve'; reviewedDateTime = '2026-01-03T00:00:00Z'
			principalLink = "$script:base/users/$script:userId"; resourceLink = "$script:base/groups/$script:group"
			principal = @{ id = $script:userId } })
		Invoke-Approval -Apply
		$script:fixture.Posts.Count | Should -Be 0
		@((Read-Audit) | Where-Object Type -EQ 'Skipped')[0].Reason | Should -Match 'conflicting, later or unresolved'
	}

	It 'skips pending requests even if their target cannot be identified' {
		$script:fixture.Requests += @{ id = 'pending'; requestType = 'userAdd'; state = 'pendingApproval'; assignment = @{} }
		Invoke-Approval -Apply
		$script:fixture.Posts.Count | Should -Be 0
		@((Read-Audit) | Where-Object Type -EQ 'Skipped')[0].Reason | Should -Match 'pending or unresolved'
	}

	It 'skips a later review approval outside the selected prefix' {
		$script:fixture.ExtraDefinitions = @(@{ id = 'review-2'; displayName = 'Other review' })
		$script:fixture.OtherDecisions = @(@{ id = 'other'; decision = 'Approve'; reviewedDateTime = '2026-01-03T00:00:00Z'
			principalLink = "$script:base/users/$script:userId"; resourceLink = "$script:base/groups/$script:group"
			principal = @{ id = $script:userId } })
		Invoke-Approval -Apply
		$script:fixture.Posts.Count | Should -Be 0
		@((Read-Audit) | Where-Object Type -EQ 'Skipped')[0].Reason | Should -Match 'conflicting, later or unresolved'
	}

	It 'also detects conflicting approvals on Applied review instances' {
		$script:fixture.Instance.status = 'Applied'
		$script:fixture.OtherStatus = 'Applied'
		$script:fixture.ExtraDefinitions = @(@{ id = 'review-2'; displayName = 'Other review' })
		$script:fixture.OtherDecisions = @(@{ id = 'other'; decision = 'Approve'; reviewedDateTime = '2026-01-03T00:00:00Z'
			principalLink = "$script:base/users/$script:userId"; resourceLink = "$script:base/groups/$script:group"
			principal = @{ id = $script:userId } })
		Invoke-Approval -Apply
		$script:fixture.Posts.Count | Should -Be 0
		@((Read-Audit) | Where-Object Type -EQ 'Skipped')[0].Reason | Should -Match 'conflicting, later or unresolved'
	}

	It 'does not let an unrelated typed application review block group remediation' {
		$script:fixture.ExtraDefinitions = @(@{ id = 'review-2'; displayName = 'Application review' })
		$script:fixture.OtherScope = @{}
		$script:fixture.OtherDecisions = @(@{ id = 'app-decision'; decision = 'Deny'; resource = @{ type = 'ServicePrincipal'; id = '55555555-5555-5555-5555-555555555555' }
			principalLink = "$script:base/users/$script:userId"; principal = @{ id = $script:userId } })
		Invoke-Approval -Apply
		$script:fixture.Posts.Count | Should -Be 1
	}

	It 'reports an unknown resource for another user without blocking remediation' {
		$otherUser = '44444444-4444-4444-4444-444444444444'
		$script:fixture.ExtraDefinitions = @(@{ id = 'review-2'; displayName = 'Other review' })
		$script:fixture.OtherScope = @{}
		$script:fixture.OtherDecisions = @(@{ id = 'other'; decision = 'Approve'
			principalLink = "$script:base/users/$otherUser"; principal = @{ id = $otherUser } })
		Invoke-Approval -Apply
		$script:fixture.Posts.Count | Should -Be 1
		$report = Get-Content -LiteralPath $script:reportPath -Raw | ConvertFrom-Json
		$report.UnidentifiedConflictDecisions.Count | Should -Be 1
		$report.UnidentifiedConflictDecisions[0].UserId | Should -Be $otherUser
		$report.UnknownConflictUserAndResource | Should -BeFalse
	}

	It 'does not let a nested-group approval block user remediation even when its resource is unknown' -TestCases @(
		@{ KnownResource = $false }
		@{ KnownResource = $true }
	) {
		param($KnownResource)
		$nestedGroup = '44444444-4444-4444-4444-444444444444'
		$script:fixture.ExtraDefinitions = @(@{ id = 'review-2'; displayName = 'Other review' })
		$script:fixture.OtherScope = @{}
		$script:fixture.OtherDecisions = @(@{ id = 'nested-approval'; decision = 'Approve'
			principalLink = "$script:base/groups/$nestedGroup"; principal = @{ id = $nestedGroup } })
		if ($KnownResource) { $script:fixture.OtherDecisions[0].resourceLink = "$script:base/groups/$script:group" }
		Invoke-Approval -Apply
		$script:fixture.Posts.Count | Should -Be 1
		$report = Get-Content -LiteralPath $script:reportPath -Raw | ConvertFrom-Json
		$report.ExcludedConflictGroupPrincipalCount | Should -Be 1
		$report.UnknownConflictUserAndResource | Should -BeFalse
		$report.UnidentifiedConflictDecisions.Count | Should -Be 0
	}

	It 'does not skip contradictory group principal evidence in conflict checking' -TestCases @(
		@{ Conflict = 'id' }
		@{ Conflict = 'type' }
		@{ Conflict = 'candidate' }
	) {
		param($Conflict)
		$nestedGroup = '44444444-4444-4444-4444-444444444444'
		$script:fixture.ExtraDefinitions = @(@{ id = 'review-2'; displayName = 'Other review' })
		$script:fixture.OtherScope = @{}
		$decision = @{ id = 'other'; decision = 'Approve'
			principalLink = "$script:base/groups/$nestedGroup"; principal = @{ id = $nestedGroup } }
		switch ($Conflict) {
			'id' { $decision.principal.id = $script:userId }
			'type' { $decision.principal.'@odata.type' = '#microsoft.graph.userIdentity' }
			'candidate' {
				$decision.principalLink = "$script:base/groups/$script:userId"
				$decision.principal.id = $script:userId
			}
		}
		$script:fixture.OtherDecisions = @($decision)
		Invoke-Approval -Apply
		$script:fixture.Posts.Count | Should -Be 0
		$report = Get-Content -LiteralPath $script:reportPath -Raw | ConvertFrom-Json
		$report.ExcludedConflictGroupPrincipalCount | Should -Be 0
		$report.UnknownConflictUserAndResource | Should -BeTrue
	}

	It 'blocks only the affected user when a conflicting resource is unknown' {
		$otherUser = '44444444-4444-4444-4444-444444444444'
		$otherDecision = $script:fixture.Decisions[0].Clone()
		$otherDecision.id = 'decision-2'
		$otherDecision.principalLink = "$script:base/users/$otherUser"
		$otherDecision.principal = @{ id = $otherUser; displayName = 'Other' }
		$script:fixture.Decisions += $otherDecision
		$script:fixture.Assignments += @{ id = 'assignment-2'; state = 'delivered'; target = @{ objectId = $otherUser } }
		$script:fixture.Requests = @()
		$script:fixture.ExtraDefinitions = @(@{ id = 'review-2'; displayName = 'Other review' })
		$script:fixture.OtherScope = @{}
		$script:fixture.OtherDecisions = @(@{ id = 'other'; decision = 'Approve'
			principalLink = "$script:base/users/$script:userId"; principal = @{ id = $script:userId } })
		Invoke-Approval -Apply
		$script:fixture.Posts.Count | Should -Be 1
		$script:fixture.Posts[0].assignment.id | Should -Be 'assignment-2'
		$report = Get-Content -LiteralPath $script:reportPath -Raw | ConvertFrom-Json
		$report.PreliminaryCandidateCount | Should -Be 1
		@($report.Results | Where-Object { $_.Assignment.Id -eq 'assignment-1' })[0].Reason | Should -Match 'unknown resource'
		@((Read-Audit) | Where-Object Type -EQ 'Skipped')[0].Reason | Should -Match 'unknown resource'
	}

	It 'saves the report and blocks all candidates when both conflict user and resource are unknown' {
		$script:fixture.ExtraDefinitions = @(@{ id = 'review-2'; displayName = 'Other review' })
		$script:fixture.OtherScope = @{}
		$script:fixture.OtherDecisions = @(@{ id = 'other'; decision = 'Approve' })
		Invoke-Approval -Apply
		$script:fixture.Posts.Count | Should -Be 0
		$report = Get-Content -LiteralPath $script:reportPath -Raw | ConvertFrom-Json
		$report.UnknownConflictUserAndResource | Should -BeTrue
		$report.UnidentifiedConflictDecisions.Count | Should -Be 1
		$report.PreliminaryCandidateCount | Should -Be 0
		$report.Results[0].Reason | Should -Match 'unknown user and resource'
		@((Read-Audit) | Where-Object Type -EQ 'Skipped')[0].Reason | Should -Match 'unknown user and resource'
		@(Import-Csv -LiteralPath $report.PreliminarySelectionPath).Count | Should -Be 0
	}

	It 'saves a read-only report when a conflict has an unknown user and resource' {
		$script:fixture.ExtraDefinitions = @(@{ id = 'review-2'; displayName = 'Other review' })
		$script:fixture.OtherScope = @{}
		$script:fixture.OtherDecisions = @(@{ id = 'other'; decision = 'Approve' })
		Invoke-Report $script:reportPath
		$report = Get-Content -LiteralPath $script:reportPath -Raw | ConvertFrom-Json
		$report.ConflictCheckPerformed | Should -BeTrue
		$report.UnknownConflictUserAndResource | Should -BeTrue
		$report.PreliminaryCandidateCount | Should -Be 0
		Should -Invoke Invoke-MgGraphRequest -ParameterFilter { $Method -ne 'GET' } -Times 0
	}

	It 'does not block a candidate for an explicitly typed service principal with an unknown resource' {
		$script:fixture.ExtraDefinitions = @(@{ id = 'review-2'; displayName = 'Other review' })
		$script:fixture.OtherScope = @{}
		$script:fixture.OtherDecisions = @(@{ id = 'other'; decision = 'Approve'
			principal = @{ '@odata.type' = '#microsoft.graph.servicePrincipalIdentity'; id = '44444444-4444-4444-4444-444444444444' } })
		Invoke-Approval -Apply
		$script:fixture.Posts.Count | Should -Be 1
		$report = Get-Content -LiteralPath $script:reportPath -Raw | ConvertFrom-Json
		$report.UnidentifiedConflictDecisions.Count | Should -Be 0
	}

	It 'blocks candidates when unknown-resource principal evidence is contradictory' {
		$script:fixture.ExtraDefinitions = @(@{ id = 'review-2'; displayName = 'Other review' })
		$script:fixture.OtherScope = @{}
		$script:fixture.OtherDecisions = @(@{ id = 'other'; decision = 'Approve'
			principalLink = "$script:base/users/$script:userId"
			principal = @{ '@odata.type' = '#microsoft.graph.servicePrincipalIdentity'; id = '44444444-4444-4444-4444-444444444444' } })
		Invoke-Approval -Apply
		$script:fixture.Posts.Count | Should -Be 0
		$report = Get-Content -LiteralPath $script:reportPath -Raw | ConvertFrom-Json
		$report.UnknownConflictUserAndResource | Should -BeTrue
		$report.Results[0].Reason | Should -Match 'unknown user and resource'
	}

	It 'does not ignore a service principal identity that contradicts a candidate user ID' {
		$script:fixture.ExtraDefinitions = @(@{ id = 'review-2'; displayName = 'Other review' })
		$script:fixture.OtherScope = @{}
		$script:fixture.OtherDecisions = @(@{ id = 'other'; decision = 'Approve'
			principal = @{ '@odata.type' = '#microsoft.graph.servicePrincipalIdentity'; id = $script:userId } })
		Invoke-Approval -Apply
		$script:fixture.Posts.Count | Should -Be 0
		$report = Get-Content -LiteralPath $script:reportPath -Raw | ConvertFrom-Json
		$report.UnknownConflictUserAndResource | Should -BeTrue
	}

	It 'does not ignore contradictory group and application evidence in another review' {
		$script:fixture.ExtraDefinitions = @(@{ id = 'review-2'; displayName = 'Application review' })
		$script:fixture.OtherScope = @{}
		$script:fixture.OtherDecisions = @(@{ id = 'other'; decision = 'Approve'
			resourceLink = "$script:base/groups/$script:group"
			resource = @{ type = 'ServicePrincipal'; id = '55555555-5555-5555-5555-555555555555' }
			principalLink = "$script:base/users/$script:userId"; principal = @{ id = $script:userId } })
		Invoke-Approval -Apply
		$script:fixture.Posts.Count | Should -Be 0
		@((Read-Audit) | Where-Object Type -EQ 'Skipped')[0].Reason | Should -Match 'conflict checking is incomplete'
	}

	It 'reports a later approval as a manual case in the initial preview' {
		$script:fixture.ExtraDefinitions = @(@{ id = 'review-2'; displayName = 'Other review' })
		$script:fixture.OtherDecisions = @(@{ id = 'other'; decision = 'Approve'; reviewedDateTime = '2026-01-03T00:00:00Z'
			principalLink = "$script:base/users/$script:userId"; resourceLink = "$script:base/groups/$script:group"
			principal = @{ id = $script:userId } })
		Invoke-Report $script:reportPath
		$report = Get-Content -LiteralPath $script:reportPath -Raw | ConvertFrom-Json
		$report.PreliminaryCandidateCount | Should -Be 0
		$report.Results[0].Reason | Should -Match 'conflicting, later or unresolved'
	}

	It 'does not assume an earlier decision was applied before the denial' {
		$script:fixture.ExtraDefinitions = @(@{ id = 'review-2'; displayName = 'Other review' })
		$script:fixture.OtherDecisions = @(@{ id = 'other'; decision = 'Approve'; reviewedDateTime = '2026-01-01T00:00:00Z'
			principalLink = "$script:base/users/$script:userId"; resourceLink = "$script:base/groups/$script:group"
			principal = @{ id = $script:userId } })
		Invoke-Approval -Apply
		$script:fixture.Posts.Count | Should -Be 0
		@((Read-Audit) | Where-Object Type -EQ 'Skipped')[0].Reason | Should -Match 'conflicting, later or unresolved'
	}

	It 'accepts an older review only when its decision and application both precede the denial' {
		$script:fixture.Decisions[0].appliedDateTime = '2026-01-02T13:00:00Z'
		$script:fixture.ExtraDefinitions = @(@{ id = 'review-2'; displayName = 'Other review' })
		$script:fixture.OtherDecisions = @(@{ id = 'other'; decision = 'Approve'; reviewedDateTime = '2026-01-01T00:00:00Z'; appliedDateTime = '2026-01-01T23:00:00Z'
			principalLink = "$script:base/users/$script:userId"; resourceLink = "$script:base/groups/$script:group"
			principal = @{ id = $script:userId } })
		Invoke-Approval -Apply
		$script:fixture.Posts.Count | Should -Be 1
	}

	It 'skips a group with another review still in progress even without returned decisions' {
		$script:fixture.ExtraDefinitions = @(@{ id = 'review-2'; displayName = 'Other review' })
		$script:fixture.OtherStatus = 'InProgress'
		Invoke-Approval -Apply
		$script:fixture.Posts.Count | Should -Be 0
		@((Read-Audit) | Where-Object Type -EQ 'Skipped')[0].Reason | Should -Match 'conflict checking is incomplete'
	}

	It 'skips when the decision changes after the inventory' {
		$script:fixture.LiveDecision = $script:fixture.Decisions[0].Clone()
		$script:fixture.LiveDecision.decision = 'Approve'
		Invoke-Approval -Apply
		$script:fixture.Posts.Count | Should -Be 0
		@((Read-Audit) | Where-Object Type -EQ 'Skipped')[0].Reason | Should -Match 'applied Deny'
	}

	It 'skips when the assignment target changes after inventory' {
		$script:fixture.LiveAssignments = @(@{ id = 'assignment-1'; state = 'delivered'; target = @{ objectId = '44444444-4444-4444-4444-444444444444' } })
		Invoke-Approval -Apply
		$script:fixture.Posts.Count | Should -Be 0
		@((Read-Audit) | Where-Object Type -EQ 'Skipped')[0].Reason | Should -Match 'directory user'
	}

	It 'skips a later request affecting the same user' {
		Mock Write-Host {}
		$script:fixture.Requests += @{ id = 'later'; requestType = 'userAdd'; state = 'delivered'; createdDateTime = '2026-01-03T00:00:00Z'
			assignment = @{ id = 'other-assignment'; target = @{ objectId = $script:userId } } }
		Invoke-Approval -Apply
		$script:fixture.Posts.Count | Should -Be 0
		@((Read-Audit) | Where-Object Type -EQ 'Skipped')[0].Reason | Should -Match 'later assignment request'
		Should -Invoke Write-Host -ParameterFilter { $Object -like '*1: A later assignment request may have changed*' } -Times 1
	}

	It 'skips later requests whose target cannot be identified' {
		$script:fixture.Requests += @{ id = 'later'; requestType = 'userAdd'; state = 'delivered'; createdDateTime = '2026-01-03T00:00:00Z'
			assignment = @{ id = 'other-assignment' } }
		Invoke-Approval -Apply
		$script:fixture.Posts.Count | Should -Be 0
		@((Read-Audit) | Where-Object Type -EQ 'Skipped')[0].Reason | Should -Match 'unknown target'
	}

	It 'skips another active assignment for the same user and package' {
		$script:fixture.Assignments += @{ id = 'other-assignment'; state = 'delivered'; target = @{ objectId = $script:userId } }
		Invoke-Approval -Apply
		$script:fixture.Posts.Count | Should -Be 0
		@((Read-Audit) | Where-Object Type -EQ 'Skipped')[0].Reason | Should -Match 'Another active assignment'
	}

	It 'records rejected requests without reporting them as submitted' {
		$script:fixture.ResponseState = 'denied'
		Invoke-Approval -Apply
		$audit = Read-Audit
		@($audit | Where-Object Type -EQ 'Rejected').Count | Should -Be 1
		@($audit | Where-Object Type -EQ 'Submitted').Count | Should -Be 0
	}

	It 'records an uncertain POST and stops instead of retrying it' {
		$script:fixture.FailPost = $true
		{ Invoke-Approval -Apply } | Should -Throw '*outcome is unknown*'
		$script:fixture.Posts.Count | Should -Be 1
		@((Read-Audit) | Where-Object Type -EQ 'Unknown').Count | Should -Be 1
	}
}
