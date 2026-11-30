<#
.SYNOPSIS
Disables manager-on-behalf requests in explicitly selected catalogs.
.DESCRIPTION
Connect to Graph with EntitlementManagement.ReadWrite.All and permission to
manage policies in each selected catalog. -WhatIf performs reads only.
Removes targetManager entries from onBehalfRequestors, not approval stages.
Other on-behalf requestors are retained. If no requestors remain, all three
enableOnBehalfRequestors flags are disabled. Self-service, approval, expiration,
notification, review and assignment settings are otherwise preserved.

Graph requires a full policy PUT, not a requestorSettings-only PATCH. Each
policy is read before updating and read back for verification. Do not edit
policies concurrently. An error stops the run; earlier verified changes remain.
The append-only JSONL audit includes original settings and planned changes;
store it privately. An uncertain update is never retried automatically.
No packages, assignments or group memberships are created or removed.
.EXAMPLE
Connect-MgGraph -Scopes 'EntitlementManagement.ReadWrite.All'
.\Disable-AccessPackageManagerRequests.ps1 -CatalogIds '<catalog ID>','<another catalog ID>' -WhatIf
.EXAMPLE
.\Disable-AccessPackageManagerRequests.ps1 -CatalogIds '<catalog ID>','<another catalog ID>'
#>
[CmdletBinding(SupportsShouldProcess, ConfirmImpact = 'Medium')]
param(
	[Parameter(Mandatory)][ValidateNotNullOrEmpty()][guid[]]$CatalogIds,
	[ValidateNotNullOrEmpty()][string]$AuditPath = (Join-Path (Get-Location).Path "manager-requests-$([datetime]::UtcNow.ToString('yyyyMMddTHHmmssfff'))-$([guid]::NewGuid().ToString('N')).jsonl")
)

$ErrorActionPreference = 'Stop'
if ($CatalogIds -contains [guid]::Empty) { throw 'Catalog IDs must not be empty GUIDs.' }
Import-Module Microsoft.Graph.Authentication -ErrorAction Stop
$context = Get-MgContext
if (-not $context.TenantId) { throw 'Connect to Microsoft Graph first.' }
$environment = Get-MgEnvironment -Name $context.Environment
if (-not $environment.GraphEndpoint) { throw 'Cannot determine the connected Graph endpoint.' }
$graphBase = "$($environment.GraphEndpoint.TrimEnd('/'))/v1.0"
$em = "$graphBase/identityGovernance/entitlementManagement"

function Get-ManagerRequestCollection {
	param([string]$Uri)
	$visited = [System.Collections.Generic.HashSet[string]]::new([StringComparer]::Ordinal)
	while ($Uri) {
		if (-not $Uri.StartsWith("$graphBase/", [StringComparison]::OrdinalIgnoreCase) -or -not $visited.Add($Uri)) {
			throw 'Graph returned an invalid or repeated paging URL.'
		}
		$page = Invoke-MgGraphRequest -Method GET -Uri $Uri -OutputType Hashtable -ErrorAction Stop
		if ($page -isnot [System.Collections.IDictionary] -or -not $page.Contains('value') -or $null -eq $page.value) {
			throw 'Graph returned an incomplete collection.'
		}
		foreach ($item in $page.value) {
			if ($null -eq $item) { throw 'Graph returned an empty collection item.' }
			$item
		}
		$Uri = [string]$page.'@odata.nextLink'
	}
}

function Copy-ManagerRequestValue {
	param($Value)
	if ($Value -is [System.Collections.IDictionary]) {
		$copy = [ordered]@{}
		foreach ($key in @($Value.Keys | Sort-Object)) {
			if ($key -like '*@odata.*' -and $key -ne '@odata.type') {
				if ($key -like '*@odata.nextLink') { throw 'Graph returned partial policy settings; no update is safe.' }
				continue
			}
			$copy[$key] = Copy-ManagerRequestValue $Value[$key]
		}
		return $copy
	}
	if ($Value -is [System.Collections.IList]) {
		$items = @(foreach ($item in $Value) { Copy-ManagerRequestValue $item })
		return ,$items
	}
	$Value
}

function Get-ManagerRequestPolicyBody {
	param($Policy, [string]$PolicyId, [string]$PackageId)
	if ($Policy -isnot [System.Collections.IDictionary] -or $Policy.id -ne $PolicyId -or $Policy.accessPackage.id -ne $PackageId) {
		throw 'The policy identity or access package could not be verified.'
	}
	if (@($Policy.Keys | Where-Object { $_ -like '*@odata.nextLink' }).Count) {
		throw 'Graph returned partial policy settings; no update is safe.'
	}
	$body = [ordered]@{ accessPackage = @{ id = $PackageId } }
	$required = @('displayName', 'description', 'allowedTargetScope', 'specificAllowedTargets',
		'expiration', 'requestorSettings', 'requestApprovalSettings', 'reviewSettings', 'questions', 'customExtensionStageSettings')
	foreach ($key in $required) {
		if (-not $Policy.Contains($key)) { throw "Policy '$PolicyId' is missing '$key'; refusing a potentially destructive PUT." }
		$body[$key] = Copy-ManagerRequestValue $Policy[$key]
	}
	if ($null -eq $body.requestorSettings -or $null -eq $body.questions -or $null -eq $body.customExtensionStageSettings) {
		throw "Policy '$PolicyId' has incomplete requestor, question or extension settings."
	}
	$body.automaticRequestSettings = Copy-ManagerRequestValue $Policy.automaticRequestSettings
	foreach ($key in @('notificationSettings', 'accessPackageNotificationSettings')) {
		if ($Policy.Contains($key)) { $body[$key] = Copy-ManagerRequestValue $Policy[$key] }
	}
	# Do not silently drop newly introduced policy properties during a full PUT.
	foreach ($key in $Policy.Keys) {
		if ($key -notin @($body.Keys) -and $key -notin @('id', 'createdDateTime', 'modifiedDateTime', 'catalog') -and
			$key -notlike '*@odata.*') { throw "Policy '$PolicyId' has an unsupported property '$key'; no update submitted." }
	}
	Copy-ManagerRequestValue $body
}

function Write-ManagerRequestAudit {
	param([hashtable]$Record)
	$Record.Timestamp = [datetimeoffset]::UtcNow.ToString('o')
	$writer.WriteLine(($Record | ConvertTo-Json -Depth 100 -Compress))
	$writer.Flush()
	$stream.Flush($true)
}

$fullPath = $ExecutionContext.SessionState.Path.GetUnresolvedProviderPathFromPSPath($AuditPath)
$stream = [System.IO.File]::Open($fullPath, [System.IO.FileMode]::CreateNew, [System.IO.FileAccess]::Write, [System.IO.FileShare]::Read)
try {
	$writer = [System.IO.StreamWriter]::new($stream, [System.Text.UTF8Encoding]::new($false))
	try {
		Write-Host "Audit: $fullPath"
		Write-Warning 'Do not edit these policies concurrently. The audit contains policy and identity data; store it privately.'
		Write-ManagerRequestAudit @{ Type = 'Started'; TenantId = [string]$context.TenantId; CatalogIds = @($CatalogIds | Select-Object -Unique); WhatIf = [bool]$WhatIfPreference }
		$updated = 0
		$unchanged = 0
		$previewed = 0
		$seenPolicies = [System.Collections.Generic.HashSet[string]]::new([StringComparer]::OrdinalIgnoreCase)
		foreach ($catalogId in @($CatalogIds | Select-Object -Unique)) {
			Write-Host "Reading packages in catalog $catalogId."
			$catalog = Invoke-MgGraphRequest -Method GET -Uri "$em/catalogs/$catalogId" -OutputType Hashtable -ErrorAction Stop
			if ($catalog.id -ne $catalogId.ToString()) { throw "Cannot verify catalog '$catalogId'." }
			$filter = [uri]::EscapeDataString("catalog/id eq '$catalogId'")
			$packages = @(Get-ManagerRequestCollection "$em/accessPackages?`$filter=$filter&`$expand=catalog,assignmentPolicies")
			foreach ($package in $packages) {
				if (-not $package.id -or $package.catalog.id -ne $catalogId.ToString()) { throw 'A returned package has an unexpected catalog or missing ID.' }
				if (-not $package.Contains('assignmentPolicies') -or $null -eq $package.assignmentPolicies) {
					throw "Package '$($package.id)' has no policy collection."
				}
				$policies = @($package.assignmentPolicies)
				if ($package.'assignmentPolicies@odata.nextLink') { $policies += @(Get-ManagerRequestCollection $package.'assignmentPolicies@odata.nextLink') }
				foreach ($reference in $policies) {
					if (-not $reference.id -or -not $seenPolicies.Add([string]$reference.id)) { throw 'A policy has a missing or repeated ID.' }
					$policyId = [string]$reference.id
					$policyUri = "$em/assignmentPolicies/$([uri]::EscapeDataString($policyId))"
					$readUri = "$policyUri`?`$expand=accessPackage,questions,customExtensionStageSettings"
					Write-Host "Checking '$($package.displayName)' policy $policyId."
					$policy = Invoke-MgGraphRequest -Method GET -Uri $readUri -OutputType Hashtable -ErrorAction Stop
					$body = Get-ManagerRequestPolicyBody $policy $policyId ([string]$package.id)
					$settings = $body.requestorSettings
					if (-not $settings.Contains('onBehalfRequestors') -or $null -eq $settings.onBehalfRequestors) {
						throw "Policy '$policyId' has no on-behalf requestor collection."
					}
					$managers = @($settings.onBehalfRequestors | Where-Object { $_.'@odata.type' -match '^#?microsoft\.graph\.targetManager$' })
					if (-not $managers.Count) {
						$unchanged++
						Write-ManagerRequestAudit @{ Type = 'Unchanged'; CatalogId = "$catalogId"; PackageId = $package.id; PolicyId = $policyId }
						continue
					}
					$before = Copy-ManagerRequestValue $body
					$settings.onBehalfRequestors = @($settings.onBehalfRequestors | Where-Object { $_.'@odata.type' -notmatch '^#?microsoft\.graph\.targetManager$' })
					if (-not $settings.onBehalfRequestors.Count) {
						$settings.enableOnBehalfRequestorsToAddAccess = $false
						$settings.enableOnBehalfRequestorsToUpdateAccess = $false
						$settings.enableOnBehalfRequestorsToRemoveAccess = $false
					}
					$body = Copy-ManagerRequestValue $body
					if (-not $PSCmdlet.ShouldProcess("$($package.displayName) / $($policy.displayName) ($policyId)", 'Disable manager-on-behalf requests')) {
						$type = if ($WhatIfPreference) { 'Preview' } else { 'Declined' }
						Write-ManagerRequestAudit @{ Type = $type; CatalogId = "$catalogId"; PackageId = $package.id; PolicyId = $policyId; Before = $before; After = $body }
						$previewed++
						continue
					}
					Write-ManagerRequestAudit @{ Type = 'Updating'; CatalogId = "$catalogId"; PackageId = $package.id; PolicyId = $policyId; Before = $before; After = $body }
					try {
						$null = Invoke-MgGraphRequest -Method PUT -Uri $policyUri -Body ($body | ConvertTo-Json -Depth 100) -ContentType 'application/json' -OutputType Hashtable -ErrorAction Stop
					}
					catch {
						Write-ManagerRequestAudit @{ Type = 'UpdateNotVerified'; CatalogId = "$catalogId"; PackageId = $package.id; PolicyId = $policyId; Message = $_.Exception.Message }
						throw "Update was not verified for policy '$policyId'. Inspect Entra and the audit before retrying. $($_.Exception.Message)"
					}
					$verified = Invoke-MgGraphRequest -Method GET -Uri $readUri -OutputType Hashtable -ErrorAction Stop
					$actual = Get-ManagerRequestPolicyBody $verified $policyId ([string]$package.id)
					if (($actual | ConvertTo-Json -Depth 100 -Compress) -cne ($body | ConvertTo-Json -Depth 100 -Compress)) {
						throw "Policy '$policyId' read-back did not match the intended settings. Inspect the audit and Entra before proceeding."
					}
					Write-ManagerRequestAudit @{ Type = 'Updated'; CatalogId = "$catalogId"; PackageId = $package.id; PolicyId = $policyId }
					Write-Host "Updated and verified policy $policyId."
					$updated++
				}
			}
		}
		Write-ManagerRequestAudit @{ Type = 'Finished'; Updated = $updated; Unchanged = $unchanged; PreviewedOrDeclined = $previewed }
		Write-Host "Complete: $updated updated and verified; $unchanged unchanged; $previewed previewed or declined."
	}
	catch {
		Write-ManagerRequestAudit @{ Type = 'Error'; Message = $_.Exception.Message }
		throw
	}
	finally { $writer.Dispose() }
}
finally { $stream.Dispose() }
