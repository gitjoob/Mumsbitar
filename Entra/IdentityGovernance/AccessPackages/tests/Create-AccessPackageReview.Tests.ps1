BeforeAll {
	Import-Module Microsoft.Graph.Authentication
	$script:path = Join-Path $PSScriptRoot '../Create-AccessPackageReview.ps1'
	$script:catalogId = '11111111-1111-1111-1111-111111111111'
	$script:packageId = '22222222-2222-2222-2222-222222222222'
	$script:policyId = '33333333-3333-3333-3333-333333333333'
	$script:otherPolicyId = '44444444-4444-4444-4444-444444444444'
	$script:fallbackId = '55555555-5555-5555-5555-555555555555'
	$script:base = 'https://graph.microsoft.com/v1.0/identityGovernance'
}

Describe 'Creating access package reviews' {
	BeforeEach {
		$script:fixture = @{
			CatalogId = $script:catalogId
			Package = @{
				id = $script:packageId; displayName = 'Finance'; catalog = @{ id = $script:catalogId }
				assignmentPolicies = @(
					@{ id = $script:policyId; displayName = 'Requests'; reviewSettings = $null; allowedTargetScope = 'allMemberUsers' }
				)
			}
			Definitions = @(); Writes = [System.Collections.Generic.List[object]]::new()
			FailPost = $false; BadVerification = $false
		}
		$fixture = $script:fixture
		Mock Get-MgContext { @{ TenantId = 'tenant'; Environment = 'Global'; AuthType = 'AppOnly' } }
		Mock Get-MgEnvironment { @{ GraphEndpoint = 'https://graph.microsoft.com' } }
		Mock Invoke-MgGraphRequest ({
			param($Method, $Uri, $Body, $ContentType, $OutputType)
			if ($Method -eq 'POST') {
				$definition = $Body | ConvertFrom-Json -AsHashtable
				$definition.id = 'review-1'
				$fixture.Writes.Add($definition)
				if ($fixture.FailPost) { throw 'Simulated network failure' }
				return @{ id = 'review-1' }
			}
			if ($Method -ne 'GET') { throw "Unexpected write: $Method $Uri" }
			if ($Uri -match '/catalogs/[^/?]+$') { return @{ id = $fixture.CatalogId } }
			if ($Uri -match '/accessPackages/[^?]+\?') { return $fixture.Package }
			if ($Uri -match '/accessPackages\?') { return @{ value = @($fixture.Package) } }
			if ($Uri -match '/accessReviews/definitions\?') { return @{ value = $fixture.Definitions } }
			if ($Uri -match '/accessReviews/definitions/review-1$') {
				$result = $fixture.Writes[0] | ConvertTo-Json -Depth 30 | ConvertFrom-Json -AsHashtable
				if ($fixture.BadVerification) { $result.settings.autoApplyDecisionsEnabled = -not $result.settings.autoApplyDecisionsEnabled }
				return $result
			}
			throw "Unexpected URI: $Uri"
		}.GetNewClosure())
	}

	It 'creates a policy-scoped self then manager review with default removal' {
		$result = & $script:path -CatalogId $script:catalogId -AccessPackageId $script:packageId `
			-FallbackReviewerUserId $script:fallbackId -Frequency Quarterly -StartDate (Get-Date).Date.AddDays(1) -Confirm:$false 3>$null
		$result.Status | Should -Be 'Created'
		$body = $script:fixture.Writes[0]
		$body.scope.query | Should -Match $script:packageId
		$body.scope.query | Should -Match $script:policyId
		$body.scope.query | Should -Match $script:catalogId
		$body.stageSettings[0].reviewers | Should -HaveCount 0
		$body.stageSettings[1].dependsOn[0] | Should -Be '1'
		$body.stageSettings[1].reviewers[0].query | Should -Be './manager'
		$body.stageSettings[1].reviewers[0].queryRoot | Should -Be 'decisions'
		$body.stageSettings[1].fallbackReviewers[0].query | Should -Be "/users/$script:fallbackId"
		$body.settings.autoApplyDecisionsEnabled | Should -BeTrue
		$body.settings.defaultDecisionEnabled | Should -BeTrue
		$body.settings.defaultDecision | Should -Be 'Deny'
		$body.settings.mailNotificationsEnabled | Should -BeTrue
		$body.settings.recurrence.pattern.interval | Should -Be 3
	}

	It 'configures each non-response choice and stage recommendations' -TestCases @(
		@{ Action = 'NoChange'; Enabled = $false; Decision = 'None'; Recommendations = $false }
		@{ Action = 'RemoveAccess'; Enabled = $true; Decision = 'Deny'; Recommendations = $false }
		@{ Action = 'TakeRecommendations'; Enabled = $true; Decision = 'Recommendation'; Recommendations = $true }
	) {
		param($Action, $Enabled, $Decision, $Recommendations)
		$result = & $script:path -CatalogId $script:catalogId -NoResponseAction $Action -DoNotAutoApply -DisableNotifications -Confirm:$false 3>$null
		$result.Status | Should -Be 'Created'
		$body = $script:fixture.Writes[0]
		$body.settings.defaultDecisionEnabled | Should -Be $Enabled
		$body.settings.defaultDecision | Should -Be $Decision
		$body.settings.autoApplyDecisionsEnabled | Should -BeFalse
		$body.settings.mailNotificationsEnabled | Should -BeFalse
		$body.stageSettings[0].recommendationsEnabled | Should -Be $Recommendations
		$body.stageSettings[1].recommendationsEnabled | Should -Be $Recommendations
	}

	It 'includes the friendly description and extra message in the review and preview' {
		$preview = & $script:path -CatalogId $script:catalogId -ReviewDescription ' Confirm access. ' `
			-ReviewerMessage ' Contact the help desk. ' -WhatIf 3>$null 6>$null
		$preview.ReviewerDescription | Should -Be 'Confirm access. Contact the help desk.'
		$result = & $script:path -CatalogId $script:catalogId -ReviewDescription ' Confirm access. ' `
			-ReviewerMessage ' Contact the help desk. ' -Confirm:$false 3>$null
		$result.Status | Should -Be 'Created'
		$script:fixture.Writes[0].descriptionForReviewers | Should -Be 'Confirm access. Contact the help desk.'
	}

	It 'enforces the combined 256-character email limit before writing' {
		$description = 'a' * 255
		{ & $script:path -CatalogId $script:catalogId -ReviewDescription $description -ReviewerMessage 'b' -Confirm:$false } |
			Should -Throw '*at most 256*'
		$script:fixture.Writes | Should -HaveCount 0
		$preview = & $script:path -CatalogId $script:catalogId -ReviewDescription ('a' * 254) -ReviewerMessage 'b' -WhatIf 3>$null 6>$null
		$preview.ReviewerDescription.Length | Should -Be 256
	}

	It 'previews every policy in the selected catalog without writing' {
		$script:fixture.Package.assignmentPolicies += @{ id = $script:otherPolicyId; displayName = 'Other'; reviewSettings = $null; allowedTargetScope = 'allMemberUsers' }
		$result = @(& $script:path -CatalogId $script:catalogId -WhatIf 3>$null 6>$null)
		$result.Status | Should -Be @('Preview', 'Preview')
		$result[0].NoResponseAction | Should -Be 'RemoveAccess'
		$result[0].AutoApply | Should -BeTrue
		$script:fixture.Writes | Should -HaveCount 0
	}

	It 'skips an existing normalized policy review and a built-in review' {
		$script:fixture.Package.assignmentPolicies += @{ id = $script:otherPolicyId; displayName = 'Other'; reviewSettings = @{ isEnabled = $true }; allowedTargetScope = 'allMemberUsers' }
		$script:fixture.Definitions = @(@{ id = 'existing'; scope = @{ query = "/v1.0/identityGovernance/entitlementManagement/assignments?`$filter=(accessPackage/id eq '$script:packageId' and assignmentPolicy/id eq '$script:policyId')" } })
		$result = @(& $script:path -CatalogId $script:catalogId -Confirm:$false 3>$null)
		$result.Status | Should -Be @('Skipped', 'Skipped')
		$script:fixture.Writes | Should -HaveCount 0
	}

	It 'selects only the requested policy' {
		$script:fixture.Package.assignmentPolicies += @{ id = $script:otherPolicyId; displayName = 'Other'; reviewSettings = $null; allowedTargetScope = 'allMemberUsers' }
		$result = & $script:path -CatalogId $script:catalogId -AccessPackageId $script:packageId -PolicyId $script:otherPolicyId -WhatIf 3>$null 6>$null
		$result.PolicyId | Should -Be $script:otherPolicyId
	}

	It 'rejects a package outside the selected catalog' {
		$script:fixture.Package.catalog.id = $script:otherPolicyId
		{ & $script:path -CatalogId $script:catalogId -AccessPackageId $script:packageId -Confirm:$false 3>$null } | Should -Throw '*selected catalog*'
		$script:fixture.Writes | Should -HaveCount 0
	}

	It 'stops on an uncertain creation or a failed read-back' -TestCases @(
		@{ Failure = 'FailPost' }
		@{ Failure = 'BadVerification' }
	) {
		param($Failure)
		$script:fixture[$Failure] = $true
		{ & $script:path -CatalogId $script:catalogId -Confirm:$false 3>$null } | Should -Throw '*Inspect Entra before retrying*'
		$script:fixture.Writes | Should -HaveCount 1
	}

	It 'rejects stage durations that exceed a recurrence' {
		{ & $script:path -CatalogId $script:catalogId -Frequency Monthly -SelfReviewDurationInDays 20 -ManagerReviewDurationInDays 20 } | Should -Throw '*recurrence interval*'
	}
}
