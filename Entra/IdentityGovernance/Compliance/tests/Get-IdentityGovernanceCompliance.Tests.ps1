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
				@{ id = 'package-review'; displayName = 'Package'; scope = @{ query = '/v1.0/identityGovernance/entitlementManagement/assignments' }
					settings = @{ recommendationsEnabled = $true; recommendationInsightSettings = @(@{ '@odata.type' = '#microsoft.graph.groupPeerOutlierRecommendationInsightSettings' }) }
					stageSettings = @(@{ recommendationsEnabled = $true; recommendationInsightsSettings = @(@{ '@odata.type' = '#microsoft.graph.userLastSignInRecommendationInsightSetting' }) }) }
				@{ id = 'peer'; scope = @{ query = '/groups/example/members' }; stageSettings = @()
					settings = @{ recommendationsEnabled = $true; recommendationInsightSettings = @(@{ '@odata.type' = '#microsoft.graph.groupPeerOutlierRecommendationInsightSettings' }) } }
				@{ id = 'inactive'; scope = @{ '@odata.type' = '#microsoft.graph.accessReviewInactiveUsersQueryScope' }
					settings = @{ recommendationsEnabled = $false }; stageSettings = @() }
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
			BadPage = $false; RepeatedPage = $false; ExternalPage = $false; FailWorkflows = $false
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
			if ($Uri -match '/entitlementManagement/assignments\?') { return @{ value = $fixture.Assignments } }
			if ($Uri -match '/users\?') { return @{ value = @($fixture.Users[0]); '@odata.nextLink' = 'https://graph.microsoft.com/v1.0/users-page-2' } }
			if ($Uri -match '/users-page-2$') { return @{ value = @($fixture.Users[1], $fixture.Users[2], $fixture.Users[3]) } }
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
