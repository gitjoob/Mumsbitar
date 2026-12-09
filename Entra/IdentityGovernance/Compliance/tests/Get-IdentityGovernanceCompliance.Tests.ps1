BeforeAll {
	Import-Module Microsoft.Graph.Authentication
	$script:path = Join-Path $PSScriptRoot '../Get-IdentityGovernanceCompliance.ps1'
}

Describe 'Identity Governance licensing assessment' {
	BeforeEach {
		$script:fixture = @{
			Calls = [System.Collections.Generic.List[object]]::new()
			Policy = @{
				id = 'policy-auto'; displayName = 'Automatic'; accessPackage = @{ id = 'package'; displayName = 'Package' }
				automaticRequestSettings = @{ }; requestorSettings = @{ enableOnBehalfRequestorsToAddAccess = $true }
				reviewSettings = @{ isEnabled = $true }; customExtensionStageSettings = @(@{ stage = 'assignmentRequestCreated' })
			}
			Reviews = @(
				@{ id = 'package-review'; displayName = 'Package'; scope = @{ '@odata.type' = '#microsoft.graph.accessReviewQueryScope'; query = '/v1.0/identityGovernance/entitlementManagement/assignments' }
					settings = @{ recommendationsEnabled = $true; recommendationInsightSettings = @(@{ '@odata.type' = '#microsoft.graph.groupPeerOutlierRecommendationInsightSettings' }) }
					stageSettings = @(@{ recommendationsEnabled = $true; recommendationInsightsSettings = @(@{ '@odata.type' = '#microsoft.graph.userLastSignInRecommendationInsightSetting' }) }) }
				@{ id = 'peer'; scope = @{ '@odata.type' = '#microsoft.graph.accessReviewQueryScope'; query = '/groups/example/members' }; stageSettings = @()
					settings = @{ recommendationsEnabled = $true; recommendationInsightSettings = @(@{ '@odata.type' = '#microsoft.graph.groupPeerOutlierRecommendationInsightSettings' }) } }
				@{ id = 'inactive'; scope = @{ '@odata.type' = '#microsoft.graph.accessReviewInactiveUsersQueryScope' }
					settings = @{ recommendationsEnabled = $false }; stageSettings = @() }
				@{ id = 'ordinary'; scope = @{ '@odata.type' = '#microsoft.graph.accessReviewQueryScope'; query = '/groups/example/members' }
					settings = @{ recommendationsEnabled = $true; recommendationInsightSettings = @(@{ '@odata.type' = '#microsoft.graph.userLastSignInRecommendationInsightSetting' }) }; stageSettings = @() }
			)
			Assignments = @(
				@{ state = 'delivered'; target = @{ objectId = 'member-1'; subjectType = 'user' }; assignmentPolicy = @{ id = 'policy-auto' } }
				@{ state = 'delivered'; target = @{ objectId = 'member-1'; subjectType = 'user' }; assignmentPolicy = @{ id = 'policy-auto' } }
				@{ state = 'delivered'; target = @{ objectId = 'member-2'; subjectType = 'user' }; assignmentPolicy = @{ id = 'other' } }
				@{ state = 'delivered'; target = @{ objectId = 'guest'; subjectType = 'user' }; assignmentPolicy = @{ id = 'policy-auto' } }
				@{ state = 'delivered'; target = @{ objectId = 'unknown'; subjectType = 'user' }; assignmentPolicy = $null }
				@{ state = 'delivered'; target = @{ objectId = 'unknown-type'; subjectType = 'user' }; assignmentPolicy = @{ id = 'other' } }
				@{ state = 'delivered'; target = @{ objectId = 'service'; subjectType = 'servicePrincipal' }; assignmentPolicy = @{ id = 'other' } }
			)
			Users = @(@{ id = 'member-1'; userType = 'Member' }, @{ id = 'member-2'; userType = 'Member' }, @{ id = 'guest'; userType = 'Guest' }, @{ id = 'unknown-type'; userType = $null })
			BadPage = $false; RepeatedPage = $false; ExternalPage = $false; FailWorkflows = $false; LargeDecisions = $null
		}
		$fixture = $script:fixture
		Mock Get-MgContext { @{ TenantId = 'tenant'; Environment = 'Global'; AuthType = 'AppOnly' } }
		Mock Get-MgEnvironment { @{ GraphEndpoint = 'https://graph.microsoft.com' } }
		Mock Invoke-MgGraphRequest ({
			param($Method, $Uri, $OutputType)
			$fixture.Calls.Add(@{ Method = $Method; Uri = $Uri })
			if ($Method -ne 'GET') { throw 'Unexpected write' }
			if ($Uri -match '/assignmentPolicies\?') {
				if ($fixture.BadPage) { return @{ other = @() } }
				if ($fixture.RepeatedPage) { return @{ value = @(); '@odata.nextLink' = [string]$Uri } }
				if ($fixture.ExternalPage) { return @{ value = @(); '@odata.nextLink' = 'https://example.com/v1.0/users' } }
				return @{ value = @($fixture.Policy) }
			}
			if ($Uri -match '/accessReviews/unified/definitions\?') { return @{ value = @(@{ id = 'catalog'; displayName = 'Catalog' }) } }
			if ($Uri -match '/accessReviews/definitions\?') { return @{ value = $fixture.Reviews } }
			if ($Uri -match '/(?:unified/)?definitions/(peer|inactive|catalog|package-review)/instances\?') {
				if ($Matches[1] -eq 'inactive') { return @{ value = @(@{ id = 'past'; status = 'Completed' }) } }
				return @{ value = @(@{ id = 'active'; status = 'InProgress' }, @{ id = 'future'; status = 'NotStarted' }) }
			}
			if ($Uri -match '/(?:unified/)?definitions/(peer|catalog|package-review)/instances/active/decisions\?') {
				if ($Matches[1] -eq 'peer' -and $null -ne $fixture.LargeDecisions) {
					return @{ value = @($fixture.LargeDecisions[0..1499]); '@odata.nextLink' = 'https://graph.microsoft.com/v1.0/peer-decisions-page-2' }
				}
				$secondMember = if ($Matches[1] -eq 'catalog') { 'member-2' } else { 'member-1' }
				return @{ value = @(
					@{ principal = @{ id = 'member-1'; '@odata.type' = '#microsoft.graph.userIdentity' } }
					@{ principal = @{ id = $secondMember; '@odata.type' = '#microsoft.graph.userIdentity' } }
					@{ principal = @{ id = 'guest'; '@odata.type' = '#microsoft.graph.userIdentity' } }
					@{ principal = @{ id = 'unknown'; '@odata.type' = '#microsoft.graph.userIdentity' } }
					@{ principal = $null }
					@{ principal = @{ id = 'service'; '@odata.type' = '#microsoft.graph.servicePrincipalIdentity' } }
				) }
			}
			if ($Uri -match '/peer-decisions-page-2$') { return @{ value = @($fixture.LargeDecisions[1499..3000]) } }
			if ($Uri -match '/entitlementManagement/assignments\?') { return @{ value = $fixture.Assignments } }
			if ($Uri -match '/users\?') { return @{ value = @($fixture.Users[0]); '@odata.nextLink' = 'https://graph.microsoft.com/v1.0/users-page-2' } }
			if ($Uri -match '/users-page-2$') { return @{ value = @($fixture.Users | Select-Object -Skip 1) } }
			if ($Uri -match '/lifecycleWorkflows/workflows\?') {
				if ($fixture.FailWorkflows) { throw 'Workflow permission denied' }
				return @{ value = @(@{ id = 'workflow'; displayName = 'Joiner'; isEnabled = $true }) }
			}
			throw "Unexpected URI: $Uri"
		}.GetNewClosure())
	}

	It 'flags zero capacities, counts distinct members and separates guests and unresolved targets' {
		$result = & $script:path -P2LicenseCount 0 -GovernanceLicenseCount 0 3>$null 6>$null
		$result.Assessment | Should -Be 'NeedsAssessment'
		$result.InputLicenses.OptimisticCombinedUpperBound | Should -Be 0
		$result.Inventory.DistinctDeliveredMemberAssignees | Should -Be 2
		$result.Inventory.DistinctDeliveredAutomaticPolicyMemberAssignees | Should -Be 1
		$result.Inventory.DistinctDeliveredGuestAssignees | Should -Be 1
		$result.Inventory.UnresolvedTargets | Should -Be 2
		$result.Inventory.UnresolvedAssignmentPolicies | Should -Be 4
		$result.CapacityChecks.Status | Should -Be @('PotentialCapacityGap', 'PotentialCapacityGap')
		($result.Findings | Where-Object Feature -eq 'Automatic assignment policy').Status | Should -Be 'NoSuppliedGovernanceSeats'
		($result.Findings | Where-Object Feature -eq 'Access package assignment review').RequiredTier | Should -Be 'UnclearPackageReview'
		($result.Findings | Where-Object Feature -eq 'Access package assignment review').Status | Should -Be 'NoSuppliedEligibleSeats'
		($result.Findings | Where-Object { $_.Feature -eq 'Access review without supplied eligible seats' -and $_.ObjectId -eq 'ordinary' }).Status | Should -Be 'NoSuppliedEligibleSeats'
		@($result.Limitations | Where-Object { $_ -match 'Lifecycle Workflows were not scanned' }) | Should -HaveCount 1
		@($script:fixture.Calls | Where-Object Method -ne 'GET') | Should -HaveCount 0
	}

	It 'identifies configured advanced settings without treating last-sign-in insights as affiliation' {
		$result = & $script:path -P2LicenseCount 1 -GovernanceLicenseCount 1 -IncludeLifecycleWorkflows 3>$null 6>$null
		$result.CapacityChecks.Status | Should -Be @('NotProven', 'NotProven')
		$result.Inventory.LifecycleWorkflowsScanned | Should -BeTrue
		foreach ($feature in 'Automatic assignment policy', 'Requests on behalf', 'Access package custom extension',
			'Built-in access package review', 'Inactive-only access review', 'Catalog access review', 'Lifecycle Workflow') {
			@($result.Findings | Where-Object Feature -eq $feature) | Should -HaveCount 1
		}
		$peer = @($result.Findings | Where-Object Feature -eq 'User-to-group affiliation recommendations')
		$peer | Should -HaveCount 1
		$peer[0].ObjectId | Should -Be 'peer'
		$peer[0].Status | Should -Be 'GovernanceSeatsNeedVerification'
		@($result.Findings | Where-Object ObjectId -eq 'ordinary') | Should -HaveCount 0
		($result.ReviewAssessments | Where-Object ObjectId -eq 'ordinary').Classification | Should -Be 'NoCheckedGovernanceFeatureDetected'
		($result.ReviewAssessments | Where-Object ObjectId -eq 'package-review').Classification | Should -Be 'PackageReviewLicenseUnclear'
		($result.ReviewAssessments | Where-Object ObjectId -eq 'peer').Classification | Should -Be 'GovernanceFeatureDetected'
		$peerCount = $result.ReviewCapacityChecks | Where-Object ObjectId -eq 'peer'
		$peerCount.DistinctMemberUsers | Should -Be 1
		$peerCount.DistinctGuestUsers | Should -Be 1
		$peerCount.UnresolvedDecisionItems | Should -Be 2
		$peerCount.Status | Should -Be 'NotProven'
		($result.ReviewCapacityChecks | Where-Object ObjectId -eq 'inactive').Status | Should -Be 'NoInProgressInstances'
		($result.ReviewCapacityChecks | Where-Object ObjectId -eq 'catalog').Status | Should -Be 'PotentialCapacityGap'
		$result.ReviewCapacitySummary.DistinctMemberUsersInProgress | Should -Be 2
		$result.ReviewCapacitySummary.Status | Should -Be 'PotentialCapacityGap'
		$result.CombinedGovernanceCapacity.DistinctMemberUsers | Should -Be 2
		$result.CombinedGovernanceCapacity.Status | Should -Be 'PotentialCapacityGap'
	}

	It 'finds affiliation recommendations in an enabled stage' {
		$script:fixture.Reviews[0].stageSettings[0].recommendationInsightsSettings[0].'@odata.type' = '#microsoft.graph.groupPeerOutlierRecommendationInsightSettings'
		$result = & $script:path -P2LicenseCount 5 -GovernanceLicenseCount 0 3>$null 6>$null
		$finding = $result.Findings | Where-Object { $_.Feature -eq 'User-to-group affiliation recommendations' -and $_.ObjectId -eq 'package-review' }
		$finding.Status | Should -Be 'NoSuppliedGovernanceSeats'
	}

	It 'does not flag disabled recommendations or absent optional features' {
		$script:fixture.Policy.automaticRequestSettings = $null
		$script:fixture.Policy.requestorSettings.enableOnBehalfRequestorsToAddAccess = $false
		$script:fixture.Policy.customExtensionStageSettings = $null
		$script:fixture.Reviews[1].settings.recommendationsEnabled = $false
		$result = & $script:path -P2LicenseCount 5 -GovernanceLicenseCount 0 3>$null 6>$null
		@($result.Findings | Where-Object Feature -in 'Automatic assignment policy', 'Requests on behalf',
			'Access package custom extension', 'User-to-group affiliation recommendations') | Should -HaveCount 0
	}

	It 'reports unrecognized review scope and insight types without asserting P2 coverage' {
		$script:fixture.Reviews[3].scope.'@odata.type' = '#microsoft.graph.futureScope'
		$script:fixture.Reviews[3].settings.recommendationInsightSettings[0].'@odata.type' = '#microsoft.graph.futureInsight'
		$result = & $script:path -P2LicenseCount 5 -GovernanceLicenseCount 1 3>$null 6>$null
		($result.ReviewAssessments | Where-Object ObjectId -eq 'ordinary').Classification | Should -Be 'UnknownConfiguration'
		$finding = $result.Findings | Where-Object ObjectId -eq 'ordinary'
		$finding.Feature | Should -Be 'Unrecognized access review configuration'
		$finding.Evidence | Should -Match 'unrecognized recommendation insight type'
		$finding.Evidence | Should -Match 'unrecognized scope type'
	}

	It 'detects inactive scopes nested in principal-resource reviews' {
		$script:fixture.Reviews[2].scope = @{
			'@odata.type' = '#microsoft.graph.principalResourceMembershipsScope'
			principalScopes = @(@{ '@odata.type' = '#microsoft.graph.accessReviewInactiveUsersQueryScope' })
			resourceScopes = @(@{ '@odata.type' = '#microsoft.graph.accessReviewQueryScope'; query = '/groups/example' })
		}
		$result = & $script:path -P2LicenseCount 5 -GovernanceLicenseCount 1 3>$null 6>$null
		($result.Findings | Where-Object Feature -eq 'Inactive-only access review').ObjectId | Should -Be 'inactive'
		@($result.Findings | Where-Object { $_.Feature -eq 'Unrecognized access review configuration' -and $_.ObjectId -eq 'inactive' }) | Should -HaveCount 0
	}

	It 'detects a capacity gap across paged decisions with 3001 distinct users' {
		$script:fixture.Users = @($script:fixture.Users) + @(3..3001 | ForEach-Object { @{ id = "member-$_"; userType = 'Member' } })
		$script:fixture.LargeDecisions = @(1..3001 | ForEach-Object { @{ principal = @{ id = "member-$_"; '@odata.type' = '#microsoft.graph.userIdentity' } } })
		$result = & $script:path -P2LicenseCount 50000 -GovernanceLicenseCount 3000 3>$null 6>$null
		$check = $result.ReviewCapacityChecks | Where-Object ObjectId -eq 'peer'
		$check.DistinctMemberUsers | Should -Be 3001
		$check.Status | Should -Be 'PotentialCapacityGap'
		$result.ReviewCapacitySummary.DistinctMemberUsersInProgress | Should -Be 3001
	}

	It 'fails instead of producing an incomplete report on malformed or repeated pages' -TestCases @(
		@{ Failure = 'BadPage'; Message = '*incomplete collection*' }
		@{ Failure = 'RepeatedPage'; Message = '*repeated paging URL*' }
		@{ Failure = 'ExternalPage'; Message = '*invalid or repeated paging URL*' }
	) {
		param($Failure, $Message)
		$script:fixture[$Failure] = $true
		{ & $script:path -P2LicenseCount 1 -GovernanceLicenseCount 1 3>$null 6>$null } | Should -Throw $Message
	}

	It 'surfaces workflow permission failures when workflows are requested' {
		$script:fixture.FailWorkflows = $true
		{ & $script:path -P2LicenseCount 1 -GovernanceLicenseCount 1 -IncludeLifecycleWorkflows 3>$null 6>$null } | Should -Throw '*Workflow permission denied*'
	}

	It 'writes a JSON report without replacing an existing file' {
		$reportPath = Join-Path $TestDrive 'assessment.json'
		$result = & $script:path -P2LicenseCount 2 -GovernanceLicenseCount 0 -ReportPath $reportPath 3>$null 6>$null
		$written = Get-Content -LiteralPath $reportPath -Raw | ConvertFrom-Json
		$written.TenantId | Should -Be $result.TenantId
		$written.Inventory.DistinctDeliveredMemberAssignees | Should -Be 2
		{ & $script:path -P2LicenseCount 2 -GovernanceLicenseCount 0 -ReportPath $reportPath 3>$null 6>$null } | Should -Throw '*already exists*'
	}
}
