<#
.SYNOPSIS
Creates two-stage access reviews for access package assignment policies.
.DESCRIPTION
Creates one separate access review per policy in a catalog, or in one selected
package. Stage one is self-review; stage two is the assignee's manager. All
decisions move to the next stage. Later decisions can override earlier ones.

This script does not directly modify policies or assignments. Policies with built-in
reviews, or with an existing matching review definition, are skipped. This
check does not detect every possible broader multi-resource review. Do not run
concurrent creation for the same policies. Graph errors or unverified creation
stop the script; inspect Entra before retrying.

By default, decisions are automatically applied and unanswered access is denied.
This can remove package assignments and their resource access. Use
NoResponseAction to select NoChange, RemoveAccess or TakeRecommendations.
Use DoNotAutoApply to require an administrator to apply results manually.
Emails and reminders are enabled by default.
ReviewDescription and ReviewerMessage are combined as the reviewer-facing
description included in email notifications, up to 256 characters.
No fallback is configured unless FallbackReviewerUserId is supplied; users
without a manager can therefore lack a stage-two reviewer.

Connect to Graph first with AccessReview.ReadWrite.All and
EntitlementManagement.Read.All (or EntitlementManagement.ReadWrite.All).
Appropriate Entra roles and governance licensing are also required.
Use -WhatIf to preview before creating reviews. See README.md for details.
.EXAMPLE
.\Create-AccessPackageReview.ps1 -CatalogId '<catalog ID>' -WhatIf
.EXAMPLE
.\Create-AccessPackageReview.ps1 -CatalogId '<catalog ID>' -AccessPackageId '<package ID>' -PolicyId '<policy ID>' -FallbackReviewerUserId '<user ID>' -Frequency Quarterly -WhatIf
#>
[CmdletBinding(SupportsShouldProcess, ConfirmImpact = 'High')]
param(
	[Parameter(Mandatory)][guid]$CatalogId,
	[guid]$AccessPackageId,
	[guid]$PolicyId,
	[guid[]]$FallbackReviewerUserId = @(),
	[ValidateSet('OneTime', 'Monthly', 'Quarterly', 'SemiAnnual', 'Annual')]
	[string]$Frequency = 'OneTime',
	[datetime]$StartDate = (Get-Date).Date.AddDays(1),
	[ValidateRange(1, 365)][int]$SelfReviewDurationInDays = 7,
	[ValidateRange(1, 365)][int]$ManagerReviewDurationInDays = 7,
	[ValidateSet('NoChange', 'RemoveAccess', 'TakeRecommendations')]
	[string]$NoResponseAction = 'RemoveAccess',
	[string]$ReviewDescription = 'Review whether continued access to this access package is needed.',
	[string]$ReviewerMessage = '',
	[switch]$DoNotAutoApply,
	[switch]$DisableNotifications
)

$ErrorActionPreference = 'Stop'
if ($CatalogId -eq [guid]::Empty -or ($PSBoundParameters.ContainsKey('AccessPackageId') -and $AccessPackageId -eq [guid]::Empty) -or
	($PSBoundParameters.ContainsKey('PolicyId') -and $PolicyId -eq [guid]::Empty) -or $FallbackReviewerUserId -contains [guid]::Empty) {
	throw 'Object IDs must not be empty GUIDs.'
}
if ($PSBoundParameters.ContainsKey('PolicyId') -and -not $PSBoundParameters.ContainsKey('AccessPackageId')) {
	throw 'PolicyId requires AccessPackageId.'
}
if ($StartDate.Date -lt (Get-Date).Date) { throw 'StartDate must not be in the past.' }
$reviewerDescription = $ReviewDescription.Trim()
if (-not $reviewerDescription) { throw 'ReviewDescription must not be empty.' }
if ($ReviewerMessage.Trim()) { $reviewerDescription += " $($ReviewerMessage.Trim())" }
if ($reviewerDescription.Length -gt 256) {
	throw "The combined review description and reviewer message are $($reviewerDescription.Length) characters; reviewer emails support at most 256."
}
$duration = $SelfReviewDurationInDays + $ManagerReviewDurationInDays
$interval = switch ($Frequency) { Monthly { 1 } Quarterly { 3 } SemiAnnual { 6 } Annual { 12 } }
if ($interval -and $duration -gt ($StartDate.Date.AddMonths($interval) - $StartDate.Date).Days) {
	throw 'The combined stage duration cannot exceed the recurrence interval.'
}

Import-Module Microsoft.Graph.Authentication -ErrorAction Stop
$context = Get-MgContext
if (-not $context.TenantId) { throw 'Connect to Microsoft Graph first.' }
if ($context.AuthType -eq 'Delegated') {
	if ($context.Scopes -notcontains 'AccessReview.ReadWrite.All' -or
		(-not @($context.Scopes | Where-Object { $_ -in 'EntitlementManagement.Read.All', 'EntitlementManagement.ReadWrite.All' }).Count)) {
		throw 'Delegated access requires AccessReview.ReadWrite.All and EntitlementManagement.Read.All or EntitlementManagement.ReadWrite.All.'
	}
}
$environment = Get-MgEnvironment -Name $context.Environment
if (-not $environment.GraphEndpoint) { throw 'Cannot determine the connected Graph endpoint.' }
$graph = "$($environment.GraphEndpoint.TrimEnd('/'))/v1.0"
$em = "$graph/identityGovernance/entitlementManagement"
$reviewsUri = "$graph/identityGovernance/accessReviews/definitions"

function Get-ReviewCollection {
	param([Parameter(Mandatory)][string]$Uri)
	$visited = [System.Collections.Generic.HashSet[string]]::new([StringComparer]::Ordinal)
	while ($Uri) {
		if (-not $Uri.StartsWith("$graph/", [StringComparison]::OrdinalIgnoreCase) -or -not $visited.Add($Uri)) {
			throw 'Graph returned an invalid or repeated paging URL.'
		}
		$page = Invoke-MgGraphRequest -Method GET -Uri $Uri -OutputType Hashtable -ErrorAction Stop
		if ($page -isnot [System.Collections.IDictionary] -or -not $page.Contains('value') -or $null -eq $page.value) {
			throw "Graph returned an incomplete collection for '$Uri'."
		}
		foreach ($item in $page.value) {
			if ($null -eq $item) { throw "Graph returned an empty collection item for '$Uri'." }
			$item
		}
		$Uri = [string]$page.'@odata.nextLink'
	}
}

function Test-ReviewTarget {
	param($Review, [string]$PackageId, [string]$AssignmentPolicyId)
	$queries = @([string]$Review.scope.query, [string]$Review.instanceEnumerationScope.query)
	$text = $queries -join ' '
	if ($text.IndexOf($AssignmentPolicyId, [StringComparison]::OrdinalIgnoreCase) -ge 0) { return $true }
	if ($text.IndexOf($PackageId, [StringComparison]::OrdinalIgnoreCase) -ge 0 -and
		$text -notmatch '(?i)assignmentPolicy(?:/id|Id)\s+eq\s+''[0-9a-f-]{36}''') { return $true }
	return $false
}

$catalog = Invoke-MgGraphRequest -Method GET -Uri "$em/catalogs/$CatalogId" -OutputType Hashtable -ErrorAction Stop
if ($catalog.id -ne "$CatalogId") { throw "Cannot verify catalog '$CatalogId'." }
if ($PSBoundParameters.ContainsKey('AccessPackageId')) {
	$package = Invoke-MgGraphRequest -Method GET -Uri "$em/accessPackages/$AccessPackageId`?`$expand=catalog,assignmentPolicies" -OutputType Hashtable -ErrorAction Stop
	$packages = @($package)
}
else {
	$filter = [uri]::EscapeDataString("catalog/id eq '$CatalogId'")
	$packages = @(Get-ReviewCollection "$em/accessPackages?`$filter=$filter&`$expand=catalog,assignmentPolicies")
}
$definitions = @(Get-ReviewCollection "$reviewsUri`?`$top=100")
$fallback = @($FallbackReviewerUserId | Select-Object -Unique | ForEach-Object {
	@{ query = "/users/$_"; queryType = 'MicrosoftGraph' }
})
if (-not $fallback.Count) {
	Write-Warning 'No manager fallback reviewers were supplied. Assignees without a manager may have no stage-two reviewer.'
}
if ($DoNotAutoApply) {
	Write-Warning 'Review decisions require manual application.'
}
else {
	Write-Warning "Review decisions will be applied automatically. Non-response action: $NoResponseAction. Denials can remove package assignments and resource access."
}
Write-Warning 'Check for broader catalog or multi-resource reviews before creating overlapping reviews.'
$defaultDecision = switch ($NoResponseAction) {
	NoChange { 'None' }
	RemoveAccess { 'Deny' }
	TakeRecommendations { 'Recommendation' }
}
$defaultDecisionEnabled = $NoResponseAction -ne 'NoChange'
$recommendationsEnabled = $NoResponseAction -eq 'TakeRecommendations'

$targets = @(
	foreach ($package in $packages) {
		if (-not $package.id -or $package.catalog.id -ne "$CatalogId" -or
			($PSBoundParameters.ContainsKey('AccessPackageId') -and $package.id -ne "$AccessPackageId")) {
			throw 'A package could not be verified in the selected catalog.'
		}
		if (-not $package.Contains('assignmentPolicies') -or $null -eq $package.assignmentPolicies) {
			throw "Graph did not return policies for package '$($package.id)'."
		}
		$policies = @($package.assignmentPolicies)
		if ($package.'assignmentPolicies@odata.nextLink') {
			$policies += @(Get-ReviewCollection $package.'assignmentPolicies@odata.nextLink')
		}
		foreach ($policy in $policies) {
			$parsedId = [guid]::Empty
			if (-not [guid]::TryParse([string]$policy.id, [ref]$parsedId) -or $parsedId -eq [guid]::Empty -or
				-not $policy.displayName -or -not $policy.Contains('reviewSettings') -or -not $policy.Contains('allowedTargetScope') -or
				($null -ne $policy.reviewSettings -and (-not $policy.reviewSettings.Contains('isEnabled') -or $null -eq $policy.reviewSettings.isEnabled))) {
				throw "Graph returned an incomplete policy for package '$($package.id)'."
			}
			if ($PSBoundParameters.ContainsKey('PolicyId') -and $policy.id -ne "$PolicyId") { continue }
			[pscustomobject]@{ Package = $package; Policy = $policy }
		}
	}
)
if ($PSBoundParameters.ContainsKey('PolicyId') -and $targets.Count -ne 1) {
	throw "Policy '$PolicyId' was not uniquely found in package '$AccessPackageId'."
}
if (-not $targets.Count) { Write-Warning 'No matching assignment policies were found.' }
$seenPolicies = [System.Collections.Generic.HashSet[string]]::new([StringComparer]::OrdinalIgnoreCase)
foreach ($target in $targets) {
	if (-not $seenPolicies.Add([string]$target.Policy.id)) { throw "Policy '$($target.Policy.id)' was returned more than once." }
}
foreach ($target in $targets) {
	$package = $target.Package
	$policy = $target.Policy
	$existing = @($definitions | Where-Object { Test-ReviewTarget $_ $package.id $policy.id })
	if ($policy.reviewSettings.isEnabled -eq $true -or $existing.Count) {
		Write-Warning "Skipping '$($package.displayName)' / '$($policy.displayName)': a built-in or matching review exists. Review IDs: $(@($existing.id) -join ', ')."
		[pscustomobject]@{ CatalogId = "$CatalogId"; PackageName = $package.displayName; PackageId = $package.id; PolicyName = $policy.displayName; PolicyId = $policy.id; Status = 'Skipped'; ReviewId = $null }
		continue
	}
	if ($policy.allowedTargetScope -in 'allDirectoryServicePrincipals', 'specificDirectoryServicePrincipals', 'allDirectoryAgentIdentities') {
		Write-Warning "Skipping '$($policy.displayName)': self-review requires user assignments."
		[pscustomobject]@{ CatalogId = "$CatalogId"; PackageName = $package.displayName; PackageId = $package.id; PolicyName = $policy.displayName; PolicyId = $policy.id; Status = 'Skipped'; ReviewId = $null }
		continue
	}
	$start = $StartDate.ToString('yyyy-MM-dd')
	$recurrence = if ($Frequency -eq 'OneTime') {
		@{ range = @{ type = 'endDate'; startDate = $start; endDate = $StartDate.AddDays($duration).ToString('yyyy-MM-dd') } }
	}
	else {
		@{ pattern = @{ type = 'absoluteMonthly'; interval = $interval; dayOfMonth = $StartDate.Day }
			range = @{ type = 'noEnd'; startDate = $start } }
	}
	$query = "/identityGovernance/entitlementManagement/accessPackageAssignments?`$filter=(accessPackageId eq '$($package.id)' and assignmentPolicyId eq '$($policy.id)' and catalogId eq '$CatalogId')"
	$body = @{
		displayName = "Access review - $($package.displayName) - $($policy.displayName)"
		descriptionForAdmins = "Two-stage review of access package assignments for policy $($policy.id)."
		descriptionForReviewers = $reviewerDescription
		scope = @{ '@odata.type' = '#microsoft.graph.accessReviewQueryScope'; query = $query; queryType = 'MicrosoftGraph' }
		stageSettings = @(
			@{ stageId = '1'; durationInDays = $SelfReviewDurationInDays; recommendationsEnabled = $recommendationsEnabled; reviewers = @() }
			@{ stageId = '2'; dependsOn = @('1'); durationInDays = $ManagerReviewDurationInDays; recommendationsEnabled = $recommendationsEnabled
				reviewers = @(@{ query = './manager'; queryType = 'MicrosoftGraph'; queryRoot = 'decisions' }); fallbackReviewers = $fallback }
		)
		settings = @{
			autoApplyDecisionsEnabled = -not $DoNotAutoApply; defaultDecisionEnabled = $defaultDecisionEnabled
			defaultDecision = $defaultDecision; recommendationsEnabled = $recommendationsEnabled
			mailNotificationsEnabled = -not $DisableNotifications; reminderNotificationsEnabled = -not $DisableNotifications
			justificationRequiredOnApproval = $false; instanceDurationInDays = $duration; recurrence = $recurrence
		}
	}
	$label = "$($package.displayName) / $($policy.displayName) ($($policy.id))"
	if (-not $PSCmdlet.ShouldProcess($label, "Create two-stage access review (non-response: $NoResponseAction; auto-apply: $(-not $DoNotAutoApply))")) {
		$status = if ($WhatIfPreference) { 'Preview' } else { 'Declined' }
		[pscustomobject]@{
			CatalogId = "$CatalogId"; PackageName = $package.displayName; PackageId = $package.id
			PolicyName = $policy.displayName; PolicyId = $policy.id; Status = $status; ReviewId = $null
			StartDate = $start; Frequency = $Frequency; SelfReviewDays = $SelfReviewDurationInDays
			ManagerReviewDays = $ManagerReviewDurationInDays; FallbackReviewerIds = @($FallbackReviewerUserId)
			ReviewerDescription = $reviewerDescription; NotificationsEnabled = -not $DisableNotifications
			NoResponseAction = $NoResponseAction; AutoApply = -not $DoNotAutoApply
		}
		continue
	}
	try {
		$created = Invoke-MgGraphRequest -Method POST -Uri $reviewsUri -Body ($body | ConvertTo-Json -Depth 30) -ContentType 'application/json' -OutputType Hashtable -ErrorAction Stop
		if (-not $created.id) { throw 'Graph returned no review ID.' }
		$verified = Invoke-MgGraphRequest -Method GET -Uri "$reviewsUri/$($created.id)" -OutputType Hashtable -ErrorAction Stop
		$stages = @($verified.stageSettings | Sort-Object stageId)
		$verifiedQueries = @([string]$verified.scope.query, [string]$verified.instanceEnumerationScope.query) -join ' '
		$expectedFallback = @($fallback | ForEach-Object { $_.query } | Sort-Object)
		$actualFallback = @($stages[1].fallbackReviewers | ForEach-Object { $_.query } | Sort-Object)
		if ($verified.id -ne $created.id -or $verified.descriptionForReviewers -cne $reviewerDescription -or
			$verifiedQueries.IndexOf([string]$package.id, [StringComparison]::OrdinalIgnoreCase) -lt 0 -or
			$verifiedQueries.IndexOf([string]$policy.id, [StringComparison]::OrdinalIgnoreCase) -lt 0 -or
			$stages.Count -ne 2 -or $stages[0].stageId -ne '1' -or @($stages[0].reviewers).Count -ne 0 -or
			$stages[0].durationInDays -ne $SelfReviewDurationInDays -or $stages[0].recommendationsEnabled -ne $recommendationsEnabled -or
			$stages[1].stageId -ne '2' -or $stages[1].durationInDays -ne $ManagerReviewDurationInDays -or
			$stages[1].recommendationsEnabled -ne $recommendationsEnabled -or @($stages[1].dependsOn) -notcontains '1' -or
			@($stages[1].reviewers).Count -ne 1 -or $stages[1].reviewers[0].query -ne './manager' -or
			$stages[1].reviewers[0].queryRoot -ne 'decisions' -or
			($actualFallback -join '|') -ne ($expectedFallback -join '|') -or
			$verified.settings.autoApplyDecisionsEnabled -ne (-not $DoNotAutoApply) -or
			$verified.settings.defaultDecisionEnabled -ne $defaultDecisionEnabled -or
			$verified.settings.defaultDecision -ne $defaultDecision -or
			$verified.settings.mailNotificationsEnabled -ne (-not $DisableNotifications) -or
			$verified.settings.reminderNotificationsEnabled -ne (-not $DisableNotifications) -or
			$verified.settings.recurrence.range.startDate -ne $start -or
			($Frequency -ne 'OneTime' -and ($verified.settings.recurrence.pattern.type -ne 'absoluteMonthly' -or
				$verified.settings.recurrence.pattern.interval -ne $interval -or $verified.settings.recurrence.range.type -ne 'noEnd')) -or
			($Frequency -eq 'OneTime' -and ($verified.settings.recurrence.range.type -ne 'endDate' -or
				$verified.settings.recurrence.range.endDate -ne $StartDate.AddDays($duration).ToString('yyyy-MM-dd')))) {
			throw 'Created review did not match the requested scope, stages, schedule or safety settings.'
		}
	}
	catch {
		throw "Creation was not verified for $label. Inspect Entra before retrying; earlier reviews remain. $($_.Exception.Message)"
	}
	$definitions += $verified
	[pscustomobject]@{ CatalogId = "$CatalogId"; PackageName = $package.displayName; PackageId = $package.id; PolicyName = $policy.displayName; PolicyId = $policy.id; Status = 'Created'; ReviewId = $created.id }
}
