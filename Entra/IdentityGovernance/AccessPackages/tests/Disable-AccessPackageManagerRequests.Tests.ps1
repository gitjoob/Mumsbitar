BeforeAll {
	Import-Module Microsoft.Graph.Authentication
	$script:path = Join-Path $PSScriptRoot '../Disable-AccessPackageManagerRequests.ps1'
	$script:catalogA = '11111111-1111-1111-1111-111111111111'
	$script:catalogB = '22222222-2222-2222-2222-222222222222'
	$script:base = 'https://graph.microsoft.com/v1.0/identityGovernance/entitlementManagement'
	function Invoke-Disable {
		param([switch]$Preview, [guid[]]$Catalogs = @($script:catalogA))
		& $script:path -CatalogIds $Catalogs -AuditPath $script:auditPath -WhatIf:$Preview -Confirm:$false
	}
	function Read-Audit {
		@(Get-Content -LiteralPath $script:auditPath | ForEach-Object { $_ | ConvertFrom-Json })
	}
}

Describe 'Disabling manager-on-behalf requests' {
	BeforeEach {
		$script:auditPath = Join-Path $TestDrive "$([guid]::NewGuid()).jsonl"
		$script:fixture = @{
			Policy = @{
				id = 'policy-1'; displayName = 'Requests'; description = 'Keep this description'
				createdDateTime = '2026-01-01T00:00:00Z'; modifiedDateTime = '2026-01-02T00:00:00Z'
				'@odata.context' = 'metadata'
				accessPackage = @{ id = 'package-1'; displayName = 'Finance' }
				allowedTargetScope = 'allMemberUsers'; specificAllowedTargets = @()
				expiration = @{ type = 'afterDuration'; duration = 'P365D' }
				automaticRequestSettings = $null
				requestorSettings = @{
					enableTargetsToSelfAddAccess = $true; enableTargetsToSelfUpdateAccess = $true
					enableTargetsToSelfRemoveAccess = $true; allowCustomAssignmentSchedule = $true
					enableOnBehalfRequestorsToAddAccess = $true; enableOnBehalfRequestorsToUpdateAccess = $true
					enableOnBehalfRequestorsToRemoveAccess = $false
					onBehalfRequestors = @(@{ '@odata.type' = '#microsoft.graph.targetManager'; managerLevel = 1 })
				}
				requestApprovalSettings = @{
					isApprovalRequiredForAdd = $true; isApprovalRequiredForUpdate = $true
					stages = @(@{ primaryApprovers = @(@{ '@odata.type' = '#microsoft.graph.targetManager'; managerLevel = 1 })
						fallbackPrimaryApprovers = @(@{ '@odata.type' = '#microsoft.graph.singleUser'; userId = 'approver' }) })
				}
				reviewSettings = $null; notificationSettings = @{ isAssignmentNotificationDisabled = $false }
				questions = @(@{ '@odata.type' = '#microsoft.graph.accessPackageTextInputQuestion'; id = 'question-1'
					isRequired = $true; isSingleLineQuestion = $true
					text = @{ defaultText = 'Reason?'; localizedTexts = @() } })
				customExtensionStageSettings = @(@{ id = 'stage-1'; stage = 'assignmentRequestCreated'
					customExtension = @{ id = 'extension-1' } })
			}
			Writes = [System.Collections.Generic.List[object]]::new()
			Catalogs = [System.Collections.Generic.List[string]]::new()
			Paginate = $false; BadPaging = $false; Incomplete = $false; WrongCatalog = $false
			FailPut = $false; DriftOnReadback = $false; CatalogBHasPackage = $false
		}
		Mock Get-MgContext { @{ TenantId = 'tenant'; Environment = 'Global' } }
		Mock Get-MgEnvironment { @{ GraphEndpoint = 'https://graph.microsoft.com' } }
		$fixture = $script:fixture
		Mock Invoke-MgGraphRequest ({
			param($Method, $Uri, $Body, $ContentType, $OutputType)
			if ($Method -eq 'PUT') {
				$updated = $Body | ConvertFrom-Json -AsHashtable
				$fixture.Writes.Add($updated)
				if ($fixture.FailPut) { throw 'Simulated network failure; update outcome unknown' }
				$updated.id = ($Uri -split '/')[-1]
				$fixture.Policy = $updated
				return $updated
			}
			if ($Method -ne 'GET') { throw "Unexpected write: $Method $Uri" }
			if ($Uri -match '/catalogs/([0-9a-f-]+)$') {
				$fixture.Catalogs.Add($Matches[1])
				return @{ id = $Matches[1] }
			}
			if ($Uri -match '/accessPackages\?') {
				$decoded = [uri]::UnescapeDataString($Uri)
				if ($decoded -notmatch "catalog/id eq '([0-9a-f-]+)'") { throw "Missing catalog filter: $Uri" }
				$catalog = $Matches[1]
				if ($fixture.Incomplete) { return @{} }
				if ($fixture.Paginate -and $decoded -notmatch 'page=2') {
					$next = "$Uri&page=2"
					if ($fixture.BadPaging) { $next = 'https://other.invalid/packages' }
					return @{ value = @(); '@odata.nextLink' = $next }
				}
				if ($fixture.WrongCatalog) { $catalog = '33333333-3333-3333-3333-333333333333' }
				if ($catalog -eq '22222222-2222-2222-2222-222222222222') {
					if (-not $fixture.CatalogBHasPackage) { return @{ value = @() } }
					return @{ value = @(@{ id = 'package-2'; displayName = 'Operations'; catalog = @{ id = $catalog }
						assignmentPolicies = @(@{ id = 'policy-2' }) }) }
				}
				return @{ value = @(@{ id = 'package-1'; displayName = 'Finance'; catalog = @{ id = $catalog }
					assignmentPolicies = @(@{ id = 'policy-1' }) }) }
			}
			if ($Uri -match '/assignmentPolicies/policy-([12])\?') {
				$number = $Matches[1]
				$decoded = [uri]::UnescapeDataString($Uri)
				if ($decoded -match '\$expand=[^&]*\bquestions\b') {
					throw "InvalidFilter: Property 'questions' is not a navigation property."
				}
				$copy = $fixture.Policy | ConvertTo-Json -Depth 100 | ConvertFrom-Json -AsHashtable
				if ($number -eq '2' -and $copy.id -ne 'policy-2') {
					$copy.id = 'policy-2'
					$copy.accessPackage.id = 'package-2'
					$copy.requestorSettings.onBehalfRequestors = @(@{ '@odata.type' = '#microsoft.graph.targetManager'; managerLevel = 1 })
					$copy.requestorSettings.enableOnBehalfRequestorsToAddAccess = $true
				}
				if ($fixture.Writes.Count -and $fixture.DriftOnReadback) { $copy.expiration.duration = 'P1D' }
				return $copy
			}
			throw "Unexpected URI: $Uri"
		}.GetNewClosure())
	}

	It 'removes manager requestors and verifies the policy while preserving approval and other settings' {
		Invoke-Disable
		$script:fixture.Writes.Count | Should -Be 1
		$body = $script:fixture.Writes[0]
		$body.requestorSettings.onBehalfRequestors | Should -HaveCount 0
		$body.requestorSettings.enableOnBehalfRequestorsToAddAccess | Should -BeFalse
		$body.requestorSettings.enableOnBehalfRequestorsToUpdateAccess | Should -BeFalse
		$body.requestorSettings.enableOnBehalfRequestorsToRemoveAccess | Should -BeFalse
		$body.requestorSettings.enableTargetsToSelfAddAccess | Should -BeTrue
		$body.requestorSettings.enableTargetsToSelfUpdateAccess | Should -BeTrue
		$body.requestorSettings.enableTargetsToSelfRemoveAccess | Should -BeTrue
		$body.requestorSettings.allowCustomAssignmentSchedule | Should -BeTrue
		$body.requestApprovalSettings.stages[0].primaryApprovers[0].'@odata.type' | Should -Be '#microsoft.graph.targetManager'
		$body.requestApprovalSettings.stages[0].fallbackPrimaryApprovers[0].userId | Should -Be 'approver'
		$body.expiration.duration | Should -Be 'P365D'
		$body.description | Should -Be 'Keep this description'
		$body.questions[0].text.defaultText | Should -Be 'Reason?'
		$body.customExtensionStageSettings[0].customExtension.id | Should -Be 'extension-1'
		$body.notificationSettings.isAssignmentNotificationDisabled | Should -BeFalse
		$body.ContainsKey('createdDateTime') | Should -BeFalse
		$body.ContainsKey('@odata.context') | Should -BeFalse
		$audit = Read-Audit
		@($audit | Where-Object Type -EQ 'Updated').Count | Should -Be 1
		@($audit | Where-Object Type -EQ 'Updating')[0].Before.requestorSettings.onBehalfRequestors.Count | Should -Be 1
		Should -Invoke Invoke-MgGraphRequest -Times 2 -ParameterFilter { $Uri -match '/assignmentPolicies/policy-1\?' }
	}

	It 'previews without Graph writes and audits the proposed change' {
		Invoke-Disable -Preview
		$script:fixture.Writes.Count | Should -Be 0
		@((Read-Audit) | Where-Object Type -EQ 'Preview').Count | Should -Be 1
		Should -Invoke Invoke-MgGraphRequest -Times 0 -ParameterFilter { $Method -ne 'GET' }
	}

	It 'preserves other on-behalf requestors and their enabled operations' {
		$script:fixture.Policy.requestorSettings.onBehalfRequestors += @{ '@odata.type' = '#microsoft.graph.singleUser'; userId = 'delegate' }
		Invoke-Disable
		$settings = $script:fixture.Writes[0].requestorSettings
		$settings.onBehalfRequestors | Should -HaveCount 1
		$settings.onBehalfRequestors[0].userId | Should -Be 'delegate'
		$settings.enableOnBehalfRequestorsToAddAccess | Should -BeTrue
		$settings.enableOnBehalfRequestorsToUpdateAccess | Should -BeTrue
	}

	It 'does not rewrite policies that have no manager requestors' {
		$script:fixture.Policy.requestorSettings.onBehalfRequestors = @()
		Invoke-Disable
		$script:fixture.Writes.Count | Should -Be 0
		@((Read-Audit) | Where-Object Type -EQ 'Unchanged').Count | Should -Be 1
	}

	It 'supports an explicit catalog list and paging without scanning other catalogs' {
		$script:fixture.Paginate = $true
		$script:fixture.CatalogBHasPackage = $true
		Invoke-Disable -Catalogs @($script:catalogA, $script:catalogB, $script:catalogA)
		$script:fixture.Catalogs | Should -HaveCount 2
		$script:fixture.Writes | Should -HaveCount 2
		$script:fixture.Writes[0].accessPackage.id | Should -Be 'package-1'
		$script:fixture.Writes[1].accessPackage.id | Should -Be 'package-2'
		Should -Invoke Invoke-MgGraphRequest -Times 0 -ParameterFilter { $Uri -match '/catalogs$|/assignments|/groups/' }
	}

	It 'refuses incomplete or out-of-scope responses without any updates' -TestCases @(
		@{ Invalid = 'collection'; Message = 'incomplete collection' }
		@{ Invalid = 'catalog'; Message = 'unexpected catalog' }
		@{ Invalid = 'paging'; Message = 'invalid or repeated' }
		@{ Invalid = 'settings'; Message = "missing 'reviewSettings'" }
		@{ Invalid = 'questions'; Message = "missing 'questions'" }
		@{ Invalid = 'unknown'; Message = 'unsupported property' }
		@{ Invalid = 'partial'; Message = 'partial policy settings' }
	) {
		param($Invalid, $Message)
		switch ($Invalid) {
			'collection' { $script:fixture.Incomplete = $true }
			'catalog' { $script:fixture.WrongCatalog = $true }
			'paging' { $script:fixture.Paginate = $true; $script:fixture.BadPaging = $true }
			'settings' { $script:fixture.Policy.Remove('reviewSettings') }
			'questions' { $script:fixture.Policy.Remove('questions') }
			'unknown' { $script:fixture.Policy.futureSetting = $true }
			'partial' { $script:fixture.Policy['questions@odata.nextLink'] = 'https://graph.microsoft.com/v1.0/more' }
		}
		{ Invoke-Disable } | Should -Throw "*$Message*"
		$script:fixture.Writes.Count | Should -Be 0
		@((Read-Audit) | Where-Object Type -EQ 'Error').Count | Should -Be 1
	}

	It 'fails verification rather than claiming success after an unexpected policy change' {
		$script:fixture.DriftOnReadback = $true
		{ Invoke-Disable } | Should -Throw '*read-back did not match*'
		@((Read-Audit) | Where-Object Type -EQ 'Updated').Count | Should -Be 0
		$script:fixture.Writes.Count | Should -Be 1
	}

	It 'does not retry an uncertain update and retains the original policy in the audit' {
		$script:fixture.FailPut = $true
		{ Invoke-Disable } | Should -Throw '*not verified*outcome unknown*'
		$script:fixture.Writes.Count | Should -Be 1
		@((Read-Audit) | Where-Object Type -EQ 'Updating')[0].Before.displayName | Should -Be 'Requests'
		@((Read-Audit) | Where-Object Type -EQ 'Updated').Count | Should -Be 0
		@((Read-Audit) | Where-Object Type -EQ 'UpdateNotVerified').Count | Should -Be 1
	}
}
