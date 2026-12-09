<#
.SYNOPSIS
Read-only inventory of selected identity governance licensing risks.
.DESCRIPTION
Inventories access package policies, delivered assignments, and standard and
catalog access review definitions. Optionally inventories Lifecycle Workflows.
Enter counts of available P2 and Governance-equivalent user licenses. Include
Suite or other equivalent seats in the appropriate input only if entitled;
counts may overlap, so their sum is only an optimistic upper bound.

Findings identify configured features and possible gaps, not proof of actual
usage or license compliance. The distinct member counts only cover currently
delivered package assignments and omit reviewers, requestors, administrators,
other workloads and historical usage. No assignment, license, policy or review
is changed. Guest billing, P2-only coverage of package reviews, Agent ID and
other unscanned features require separate assessment. Read README.md first.

Connect with EntitlementManagement.Read.All, AccessReview.Read.All and
User.Read.All and tenant-wide read roles. IncludeLifecycleWorkflows additionally
requires LifecycleWorkflows-Workflow.ReadBasic.All and an appropriate role.
App permissions and delegated catalog-limited roles may return partial results;
this script cannot establish whether the caller can see the entire tenant.
.EXAMPLE
.\Get-IdentityGovernanceCompliance.ps1 -P2LicenseCount 50000 -GovernanceLicenseCount 10
.EXAMPLE
.\Get-IdentityGovernanceCompliance.ps1 -P2LicenseCount 0 -GovernanceLicenseCount 0 -IncludeLifecycleWorkflows -ReportPath '.\governance-assessment.json'
#>
[CmdletBinding()]
param(
	[Parameter(Mandatory)][ValidateRange(0, [int]::MaxValue)][int]$P2LicenseCount,
	[Parameter(Mandatory)][ValidateRange(0, [int]::MaxValue)][int]$GovernanceLicenseCount,
	[switch]$IncludeLifecycleWorkflows,
	[ValidateNotNullOrEmpty()][string]$ReportPath
)

$ErrorActionPreference = 'Stop'
if ($ReportPath) {
	$ReportPath = $ExecutionContext.SessionState.Path.GetUnresolvedProviderPathFromPSPath($ReportPath)
	if (Test-Path -LiteralPath $ReportPath) { throw "Report already exists: '$ReportPath'." }
	if (-not [IO.Directory]::Exists([IO.Path]::GetDirectoryName($ReportPath))) { throw 'Report parent directory does not exist.' }
}
Import-Module Microsoft.Graph.Authentication -ErrorAction Stop
$context = Get-MgContext
if (-not $context.TenantId) { throw 'Connect to Microsoft Graph first.' }
if ($context.AuthType -eq 'Delegated') {
	$requirements = @(
		@('EntitlementManagement.Read.All', 'EntitlementManagement.ReadWrite.All'),
		@('AccessReview.Read.All', 'AccessReview.ReadWrite.All'),
		@('User.Read.All', 'User.ReadWrite.All', 'Directory.Read.All', 'Directory.ReadWrite.All')
	)
	if ($IncludeLifecycleWorkflows) {
		$requirements += ,@('LifecycleWorkflows-Workflow.ReadBasic.All', 'LifecycleWorkflows-Workflow.Read.All',
			'LifecycleWorkflows-Workflow.ReadWrite.All', 'LifecycleWorkflows.Read.All', 'LifecycleWorkflows.ReadWrite.All')
	}
	foreach ($alternatives in $requirements) {
		if (-not @($alternatives | Where-Object { $context.Scopes -contains $_ }).Count) {
			throw "Missing delegated permission: $($alternatives -join ' OR ')."
		}
	}
}
$environment = Get-MgEnvironment -Name $context.Environment
if (-not $environment.GraphEndpoint) { throw 'Cannot determine the connected Graph endpoint.' }
$graph = "$($environment.GraphEndpoint.TrimEnd('/'))/v1.0"

function Get-ComplianceCollection {
	param([Parameter(Mandatory)][string]$Uri)
	$visited = [System.Collections.Generic.HashSet[string]]::new([StringComparer]::Ordinal)
	while ($Uri) {
		if (-not $Uri.StartsWith("$graph/", [StringComparison]::OrdinalIgnoreCase) -or -not $visited.Add($Uri)) {
			throw 'Graph returned an invalid or repeated paging URL; assessment stopped.'
		}
		$page = Invoke-MgGraphRequest -Method GET -Uri $Uri -OutputType Hashtable -ErrorAction Stop
		if ($page -isnot [System.Collections.IDictionary] -or -not $page.Contains('value') -or
			$page.value -isnot [System.Collections.IList]) {
			throw "Graph returned an incomplete collection for '$Uri'; assessment stopped."
		}
		foreach ($item in $page.value) {
			if ($null -eq $item -or $item -isnot [System.Collections.IDictionary]) {
				throw "Graph returned an invalid collection item for '$Uri'; assessment stopped."
			}
			$item
		}
		if ($page.Contains('@odata.nextLink') -and ($page.'@odata.nextLink' -isnot [string] -or -not $page.'@odata.nextLink')) {
			throw 'Graph returned an invalid paging URL; assessment stopped.'
		}
		$Uri = [string]$page.'@odata.nextLink'
	}
}

$findings = [System.Collections.Generic.List[object]]::new()
function Add-ComplianceFinding {
	param([string]$Feature, [string]$Tier, [string]$ObjectType, [string]$Id, [string]$Name, [string]$Evidence, [string]$Action)
	$status = if ($Tier -eq 'Governance' -and $GovernanceLicenseCount -eq 0) { 'NoSuppliedGovernanceSeats' }
		elseif ($Tier -eq 'Governance') { 'GovernanceSeatsNeedVerification' }
		elseif ($Tier -in 'P2OrGovernance', 'UnclearPackageReview' -and $P2LicenseCount -eq 0 -and $GovernanceLicenseCount -eq 0) { 'NoSuppliedEligibleSeats' }
		elseif ($Tier -eq 'UnclearPackageReview') { 'PackageReviewLicenseUnclear' }
		else { 'NeedsAssessment' }
	$findings.Add([pscustomobject]@{
		Feature = $Feature; RequiredTier = $Tier; Status = $status
		ObjectType = $ObjectType; ObjectId = $Id; ObjectName = $Name
		Evidence = $Evidence; NextStep = $Action
	})
}

Write-Host 'Reading assignment policies, access reviews and delivered assignments from Microsoft Graph.'
$policies = @(Get-ComplianceCollection "$graph/identityGovernance/entitlementManagement/assignmentPolicies?`$top=100&`$expand=accessPackage,customExtensionStageSettings")
$reviews = @(Get-ComplianceCollection "$graph/identityGovernance/accessReviews/definitions?`$top=100")
$catalogReviews = @(Get-ComplianceCollection "$graph/identityGovernance/accessReviews/unified/definitions?`$top=100")
$assignments = @(Get-ComplianceCollection "$graph/identityGovernance/entitlementManagement/assignments?`$filter=state%20eq%20%27delivered%27&`$expand=target,assignmentPolicy")
Write-Host 'Reading directory user IDs and user types to distinguish members from guests.'
$users = @(Get-ComplianceCollection "$graph/users?`$select=id,userType&`$top=999")
$userTypes = @{}
foreach ($user in $users) {
	if (-not $user.id) { throw 'Graph returned a user without an ID; member counts cannot be verified.' }
	$userTypes[[string]$user.id] = [string]$user.userType
}

$automaticPolicies = [System.Collections.Generic.HashSet[string]]::new([StringComparer]::OrdinalIgnoreCase)
$knownPolicies = [System.Collections.Generic.HashSet[string]]::new([StringComparer]::OrdinalIgnoreCase)
foreach ($policy in $policies) {
	if (-not $policy.id -or -not $policy.displayName -or -not $policy.accessPackage.id -or
		-not $policy.Contains('automaticRequestSettings') -or -not $policy.Contains('requestorSettings') -or
		-not $policy.Contains('reviewSettings') -or -not $policy.Contains('customExtensionStageSettings') -or
		$policy.'customExtensionStageSettings@odata.nextLink') {
		throw 'Graph returned an incomplete assignment policy or extension collection; assessment stopped.'
	}
	$id = [string]$policy.id
	$null = $knownPolicies.Add($id)
	$name = "$($policy.accessPackage.displayName) / $($policy.displayName)"
	Add-ComplianceFinding 'Access package assignment policy' 'P2OrGovernance' 'Policy' $id $name `
		'Configured assignment policy; configuration alone does not prove licensed usage.' 'Check users in scope, requestors and administrators.'
	if ($null -ne $policy.automaticRequestSettings) {
		$null = $automaticPolicies.Add($id)
		Add-ComplianceFinding 'Automatic assignment policy' 'Governance' 'Policy' $id $name `
			'automaticRequestSettings is configured.' 'Check governed member users, license capacity and other eligible subscriptions.'
	}
	$requestor = $policy.requestorSettings
	$onBehalfEnabled = $requestor.enableOnBehalfRequestorsToAddAccess -eq $true -or
		$requestor.enableOnBehalfRequestorsToUpdateAccess -eq $true -or
		$requestor.enableOnBehalfRequestorsToRemoveAccess -eq $true
	if ($onBehalfEnabled) {
		Add-ComplianceFinding 'Requests on behalf' 'Governance' 'Policy' $id $name `
			'An on-behalf request setting is enabled.' 'Check actual usage, requestors and targets.'
	}
	if ($null -ne $policy.customExtensionStageSettings -and $policy.customExtensionStageSettings.Count -gt 0) {
		Add-ComplianceFinding 'Access package custom extension' 'Governance' 'Policy' $id $name `
			'One or more custom extension stages are configured.' 'Check actual usage and users in scope.'
	}
	if ($policy.reviewSettings.isEnabled -eq $true) {
		Add-ComplianceFinding 'Built-in access package review' 'UnclearPackageReview' 'Policy' $id $name `
			'Policy lifecycle reviewSettings is enabled.' 'Confirm licensing of this package review with Microsoft; documentation is ambiguous about P2.'
	}
}

$reviewAssessments = [System.Collections.Generic.List[object]]::new()
foreach ($review in $reviews) {
	if (-not $review.id -or -not $review.scope -or -not $review.Contains('settings') -or -not $review.Contains('stageSettings')) {
		throw 'Graph returned a review without an ID, scope or settings; assessment stopped.'
	}
	$id = [string]$review.id
	$name = [string]$review.displayName
	$scopeType = [string]$review.scope.'@odata.type'
	$reviewScopes = @($review.scope) + @($review.scope.principalScopes) + @($review.scope.resourceScopes)
	$detected = [System.Collections.Generic.List[string]]::new()
	if (@($reviewScopes | Where-Object { $_.'@odata.type' -match '(?i)accessReviewInactiveUsersQueryScope$' }).Count) {
		$detected.Add('Inactive-only scope')
		Add-ComplianceFinding 'Inactive-only access review' 'Governance' 'Review' $id $name `
			'The review scope includes accessReviewInactiveUsersQueryScope.' 'Check reviewed users, reviewers and Governance license capacity.'
	}
	$settingsToCheck = if ($null -ne $review.stageSettings -and $review.stageSettings.Count -gt 0) { @($review.stageSettings) } else { @($review.settings) }
	$peerStages = [System.Collections.Generic.List[string]]::new()
	$unknownSettings = [System.Collections.Generic.List[string]]::new()
	$index = 0
	foreach ($setting in $settingsToCheck) {
		$index++
		$location = if ($review.stageSettings.Count -gt 0) { "stage $index" } else { 'review settings' }
		if ($setting -isnot [System.Collections.IDictionary] -or -not $setting.Contains('recommendationsEnabled')) {
			$unknownSettings.Add("$location has no recommendationsEnabled value")
			continue
		}
		if ($setting.recommendationsEnabled -ne $true) { continue }
		$insights = @($setting.recommendationInsightSettings) + @($setting.recommendationInsightsSettings)
		if (@($insights | Where-Object { $_.'@odata.type' -match '(?i)groupPeerOutlierRecommendationInsightSettings$' }).Count) {
			$peerStages.Add($location)
		}
		foreach ($insight in $insights) {
			if ($null -ne $insight -and $insight.'@odata.type' -notmatch '(?i)(groupPeerOutlierRecommendationInsightSettings|userLastSignInRecommendationInsightSetting)$') {
				$unknownSettings.Add("$location contains an unrecognized recommendation insight type")
			}
		}
	}
	if ($peerStages.Count) {
		$detected.Add('User-to-group affiliation recommendations')
		Add-ComplianceFinding 'User-to-group affiliation recommendations' 'Governance' 'Review' $id $name `
			"Enabled groupPeerOutlierRecommendationInsightSettings: $($peerStages -join ', ')." 'Check reviewed users, reviewers and Governance license capacity.'
	}
	$isPackageReview = @($reviewScopes | Where-Object { [string]$_.query -match '(?i)entitlementManagement/(?:accessPackageAssignments|assignments)' }).Count -gt 0
	if ($isPackageReview) {
		Add-ComplianceFinding 'Access package assignment review' 'UnclearPackageReview' 'Review' $id $name `
			'Review scope targets entitlement-management assignments.' 'Confirm P2 coverage for this exact review configuration with Microsoft.'
	}
	elseif ($P2LicenseCount -eq 0 -and $GovernanceLicenseCount -eq 0) {
		Add-ComplianceFinding 'Access review without supplied eligible seats' 'P2OrGovernance' 'Review' $id $name `
			'Both supplied P2 and Governance seat counts are zero.' 'Check licensing for review participants and any other eligible subscriptions.'
	}
	if ($scopeType -notmatch '(?i)^#microsoft\.graph\.(accessReviewQueryScope|accessReviewInactiveUsersQueryScope|principalResourceMembershipsScope)$') {
		$unknownSettings.Add("unrecognized scope type '$scopeType'")
	}
	if ($scopeType -match '(?i)principalResourceMembershipsScope$') {
		foreach ($nestedScope in @($review.scope.principalScopes) + @($review.scope.resourceScopes)) {
			if ($null -ne $nestedScope -and $nestedScope.'@odata.type' -notmatch '(?i)^#microsoft\.graph\.(accessReviewQueryScope|accessReviewInactiveUsersQueryScope|accessReviewPrincipalScope|accessReviewResourceScope)$') {
				$unknownSettings.Add('unrecognized nested scope type')
			}
		}
	}
	if ($unknownSettings.Count) {
		Add-ComplianceFinding 'Unrecognized access review configuration' 'UnknownReviewConfiguration' 'Review' $id $name `
			($unknownSettings -join '; ') 'Inspect the review configuration and confirm its licensing requirements.'
	}
	$classification = if ($detected.Count) { 'GovernanceFeatureDetected' }
		elseif ($unknownSettings.Count) { 'UnknownConfiguration' }
		elseif ($isPackageReview) { 'PackageReviewLicenseUnclear' }
		else { 'NoCheckedGovernanceFeatureDetected' }
	$reviewAssessments.Add([pscustomobject]@{
		ObjectType = 'Review'; ObjectId = $id; ObjectName = $name; ReviewStatus = [string]$review.status; StageCount = @($review.stageSettings | Where-Object { $null -ne $_ }).Count
		Classification = $classification; DetectedFeatures = @($detected.ToArray())
	})
}
foreach ($review in $catalogReviews) {
	if (-not $review.id) { throw 'Graph returned a catalog review without an ID; assessment stopped.' }
	Add-ComplianceFinding 'Catalog access review' 'Governance' 'CatalogReview' ([string]$review.id) ([string]$review.displayName) `
		'Review was returned by the unified catalog-review endpoint.' 'Check users in scope and Governance license capacity.'
	$reviewAssessments.Add([pscustomobject]@{
		ObjectType = 'CatalogReview'; ObjectId = [string]$review.id; ObjectName = [string]$review.displayName
		ReviewStatus = [string]$review.status; StageCount = @($review.stageSettings | Where-Object { $null -ne $_ }).Count
		Classification = 'GovernanceFeatureDetected'; DetectedFeatures = @('Catalog access review')
	})
}
if ($IncludeLifecycleWorkflows) {
	$workflows = @(Get-ComplianceCollection "$graph/identityGovernance/lifecycleWorkflows/workflows?`$top=100")
	foreach ($workflow in $workflows) {
		if (-not $workflow.id -or -not $workflow.Contains('isEnabled')) { throw 'Graph returned an incomplete lifecycle workflow.' }
		Add-ComplianceFinding 'Lifecycle Workflow' 'Governance' 'Workflow' ([string]$workflow.id) ([string]$workflow.displayName) `
			"Configured workflow; isEnabled=$($workflow.isEnabled)." 'Check execution scope and past use; agent-specific licensing may differ.'
	}
}

$members = [System.Collections.Generic.HashSet[string]]::new([StringComparer]::OrdinalIgnoreCase)
$autoMembers = [System.Collections.Generic.HashSet[string]]::new([StringComparer]::OrdinalIgnoreCase)
$guests = [System.Collections.Generic.HashSet[string]]::new([StringComparer]::OrdinalIgnoreCase)
$unknownTargets = 0
$unknownPolicies = 0
foreach ($assignment in $assignments) {
	if ($assignment.state -ne 'delivered') { throw 'Graph returned a non-delivered assignment despite the requested filter.' }
	if (-not $assignment.assignmentPolicy.id -or -not $knownPolicies.Contains([string]$assignment.assignmentPolicy.id)) { $unknownPolicies++ }
	$objectId = [string]$assignment.target.objectId
	if (-not $objectId) { $unknownTargets++; continue }
	if ($userTypes[$objectId] -eq 'Member') {
		$null = $members.Add($objectId)
		if ($assignment.assignmentPolicy.id -and $automaticPolicies.Contains([string]$assignment.assignmentPolicy.id)) {
			$null = $autoMembers.Add($objectId)
		}
	}
	elseif ($userTypes[$objectId] -eq 'Guest') { $null = $guests.Add($objectId) }
	elseif ($assignment.target.subjectType -notin 'servicePrincipal') { $unknownTargets++ }
}
$capacityUpperBound = [long]$P2LicenseCount + [long]$GovernanceLicenseCount
$packageCapacity = if ($members.Count -gt $capacityUpperBound) { 'PotentialCapacityGap' } else { 'NotProven' }
$autoCapacity = if ($autoMembers.Count -gt $GovernanceLicenseCount) { 'PotentialCapacityGap' } else { 'NotProven' }
$reviewCapacityChecks = [System.Collections.Generic.List[object]]::new()
$allReviewMembers = [System.Collections.Generic.HashSet[string]]::new([StringComparer]::OrdinalIgnoreCase)
$reviewGroups = @($findings | Where-Object { $_.RequiredTier -eq 'Governance' -and $_.ObjectType -in 'Review', 'CatalogReview' } |
	Group-Object ObjectType, ObjectId)
if ($reviewGroups.Count) { Write-Host 'Counting distinct reviewed users in in-progress Governance-feature review instances.' }
foreach ($group in $reviewGroups) {
	$finding = $group.Group[0]
	$route = if ($finding.ObjectType -eq 'CatalogReview') { 'unified/definitions' } else { 'definitions' }
	$definitionUri = "$graph/identityGovernance/accessReviews/$route/$([uri]::EscapeDataString($finding.ObjectId))"
	$instances = @(Get-ComplianceCollection "$definitionUri/instances?`$top=100")
	$reviewMembers = [System.Collections.Generic.HashSet[string]]::new([StringComparer]::OrdinalIgnoreCase)
	$reviewGuests = [System.Collections.Generic.HashSet[string]]::new([StringComparer]::OrdinalIgnoreCase)
	$unresolved = 0
	$activeInstances = 0
	foreach ($instance in $instances) {
		if (-not $instance.id -or -not $instance.status) { throw 'Graph returned an incomplete access review instance.' }
		if ($instance.status -ne 'InProgress') { continue }
		$activeInstances++
		$decisions = @(Get-ComplianceCollection "$definitionUri/instances/$([uri]::EscapeDataString([string]$instance.id))/decisions?`$top=100")
		foreach ($decision in $decisions) {
			$principalId = [string]$decision.principal.id
			if (-not $principalId) { $unresolved++; continue }
			if ($userTypes[$principalId] -eq 'Member') {
				$null = $reviewMembers.Add($principalId)
				$null = $allReviewMembers.Add($principalId)
			}
			elseif ($userTypes[$principalId] -eq 'Guest') { $null = $reviewGuests.Add($principalId) }
			elseif ($decision.principal.'@odata.type' -notmatch '(?i)servicePrincipalIdentity$') { $unresolved++ }
		}
	}
	$reviewCapacityChecks.Add([pscustomobject]@{
		ObjectType = $finding.ObjectType; ObjectId = $finding.ObjectId; ObjectName = $finding.ObjectName
		Features = @($group.Group.Feature); InProgressInstances = $activeInstances
		DistinctMemberUsers = $reviewMembers.Count; DistinctGuestUsers = $reviewGuests.Count; UnresolvedDecisionItems = $unresolved
		GovernanceSeats = $GovernanceLicenseCount
		Status = if ($reviewMembers.Count -gt $GovernanceLicenseCount) { 'PotentialCapacityGap' } elseif ($activeInstances -eq 0) { 'NoInProgressInstances' } else { 'NotProven' }
	})
}
$combinedGovernanceMembers = [System.Collections.Generic.HashSet[string]]::new($autoMembers, [StringComparer]::OrdinalIgnoreCase)
$combinedGovernanceMembers.UnionWith($allReviewMembers)
$limitations = @(
	'This is a partial, configuration-based risk assessment, not a compliance determination or license assignment audit.'
	'Counts are supplied by the caller; overlapping P2 and Governance seats and unlisted products cannot be resolved from these numbers.'
	'Delivered package assignees exclude requestors, reviewers, administrators, eligible users, historical use and other workloads; counts are not total licensed population.'
	'Configured features do not prove active use. Some advanced policy, resource, review and other identity-governance features are not inspected.'
	'Package review P2 eligibility is unclear in Microsoft documentation and must be confirmed with Microsoft.'
	'Review counts cover decision principals in InProgress instances of detected Governance-feature reviews only; they exclude future and completed instances, reviewers, administrators and users not yet in decisions.'
	'The combined Governance comparison deduplicates active-review principals and delivered automatic-policy assignees but omits users of other Governance-only features.'
	'PIM for Groups access reviews and custom-data resources are not independently detected; catalog reviews using custom data are still flagged as catalog reviews.'
	'Guest billing, Agent ID, other product terms and prerequisite subscriptions are not calculated.'
	'The caller must have tenant-wide visibility; catalog-restricted or otherwise partial Graph access is not detectable.'
)
if (-not $IncludeLifecycleWorkflows) { $limitations += 'Lifecycle Workflows were not scanned; use -IncludeLifecycleWorkflows with the required permission.' }
if ($unknownTargets) { $limitations += "$unknownTargets delivered assignment(s) had an unresolved non-service-principal target; counts may be understated." }
if ($unknownPolicies) { $limitations += "$unknownPolicies delivered assignment(s) had an unresolved policy; the automatic-policy member count may be understated." }
$report = [pscustomobject]@{
	GeneratedAtUtc = [datetimeoffset]::UtcNow.ToString('o')
	TenantId = [string]$context.TenantId
	Assessment = 'NeedsAssessment'
	InputLicenses = [pscustomobject]@{ P2 = $P2LicenseCount; GovernanceEquivalent = $GovernanceLicenseCount; OptimisticCombinedUpperBound = $capacityUpperBound }
	Inventory = [pscustomobject]@{
		Policies = $policies.Count; AccessReviewDefinitions = $reviews.Count; CatalogReviewDefinitions = $catalogReviews.Count
		LifecycleWorkflowsScanned = [bool]$IncludeLifecycleWorkflows
		DeliveredAssignments = $assignments.Count; DistinctDeliveredMemberAssignees = $members.Count
		DistinctDeliveredGuestAssignees = $guests.Count; UnresolvedTargets = $unknownTargets; UnresolvedAssignmentPolicies = $unknownPolicies
		DistinctDeliveredAutomaticPolicyMemberAssignees = $autoMembers.Count
	}
	CapacityChecks = @(
		[pscustomobject]@{ Scope = 'Delivered package member assignees only'; Observed = $members.Count; Capacity = $capacityUpperBound; Status = $packageCapacity }
		[pscustomobject]@{ Scope = 'Delivered automatic-policy member assignees only'; Observed = $autoMembers.Count; Capacity = $GovernanceLicenseCount; Status = $autoCapacity }
	)
	ReviewAssessments = @($reviewAssessments.ToArray())
	ReviewCapacityChecks = @($reviewCapacityChecks.ToArray())
	ReviewCapacitySummary = [pscustomobject]@{
		DistinctMemberUsersInProgress = $allReviewMembers.Count; GovernanceSeats = $GovernanceLicenseCount
		Status = if ($allReviewMembers.Count -gt $GovernanceLicenseCount) { 'PotentialCapacityGap' } else { 'NotProven' }
	}
	CombinedGovernanceCapacity = [pscustomobject]@{
		Scope = 'Delivered automatic-policy assignees and in-progress Governance-feature review principals only'
		DistinctMemberUsers = $combinedGovernanceMembers.Count; GovernanceSeats = $GovernanceLicenseCount
		Status = if ($combinedGovernanceMembers.Count -gt $GovernanceLicenseCount) { 'PotentialCapacityGap' } else { 'NotProven' }
	}
	Findings = @($findings.ToArray())
	Limitations = $limitations
	Sources = @(
		'https://learn.microsoft.com/en-us/entra/id-governance/licensing-fundamentals'
		'https://learn.microsoft.com/en-us/entra/id-governance/entitlement-management-access-reviews-create'
		'https://learn.microsoft.com/en-us/entra/id-governance/microsoft-entra-id-governance-licensing-for-guest-users'
		'https://learn.microsoft.com/en-us/entra/id-governance/review-recommendations-access-reviews'
		'https://learn.microsoft.com/en-us/entra/id-governance/create-access-review-pim-for-groups'
	)
}
if ($ReportPath) {
	$json = $report | ConvertTo-Json -Depth 30
	$stream = [IO.File]::Open($ReportPath, [IO.FileMode]::CreateNew, [IO.FileAccess]::Write, [IO.FileShare]::None)
	try {
		$writer = [IO.StreamWriter]::new($stream, [Text.UTF8Encoding]::new($false))
		try { $writer.Write($json) } finally { $writer.Dispose() }
	}
	finally { $stream.Dispose() }
	Write-Host "Report written to $ReportPath"
}
Write-Warning 'Assessment is incomplete by design. Review findings, capacity checks and limitations; no compliance conclusion is made.'
$report
