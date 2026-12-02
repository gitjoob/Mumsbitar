<#
.SYNOPSIS
Creates access packages from a CSV/XLSX file or one group or enterprise application.
.DESCRIPTION
Connect to Microsoft Graph first. Requires EntitlementManagement.ReadWrite.All,
group read permissions, user read permissions, and appropriate licensing and roles.
CatalogName is mandatory. An exact matching catalog is reused; a missing catalog
is created. Multiple matching catalogs cause the script to stop.

CSV columns: Name, Description, GroupId, AppOwnerIds (semicolon-separated user IDs),
plus optional Application, Role, Region and Comments.
When a row has both Application and Role, the end-user package name is
"Application - Role" and any Name value is ignored; Name is then not required.
Otherwise Name is required. Description plus all details not already in the name
(Application/Role when not both given, Region, Comments) form the package
description. Blank optional values are omitted.
DefaultAppOwnerIds supplies owners when a row's AppOwnerIds is empty.
FallbackApproverIds is optional and is used when a recipient has no manager.
Manager stages without fallback users produce a warning.
For XLSX, install ImportExcel and use the first worksheet. Access Package Name
sets the name; GroupId accepts one or more Entra group object IDs separated
by commas, semicolons, or line breaks. When GroupId is present, Access Group
is ignored. Older workbooks can still use Access Group.
Each workbook approval stage accepts <Employee Manager>, <Line Manager>,
<Resource Owner>, or user object IDs, UPNs, or mail addresses separated by
semicolons, commas, or line breaks. Resource owners are captured from all
listed groups as named users. Use NA to omit a later stage.
Names and descriptions must use business-friendly application and access terms.
Names must not contain "Access Package", "AP", or "SG", or identify the owner.

All directory member users, excluding guests, can request access for themselves.
Manager requests on behalf of employees are disabled; authorized administrators
retain their standard assignment permissions. Justification and approval are required.
CSV uses manager approval and adds a stage when application owners are supplied.
XLSX uses its specified stages regardless of group size. Each stage allows 14 days.
Single-object mode uses -Approver1, -Approver2 and -Approver3 to specify
consecutive stages. Each accepts Manager, ResourceOwner or user IDs, UPNs or
mail addresses. ResourceOwner snapshots human owners as named approvers.
Use a group object ID or enterprise application's service principal object ID,
not the application/client ID. Single mode also needs Directory.Read.All.
For applications, specify -AppRoleId when multiple enabled user roles exist.
When no app roles are defined, the Default Access role is selected.
Assignments expire after 365 days. Custom schedules and approved extensions
are enabled. Assignment emails are enabled; access reviews are disabled.

MANUAL STEP: For policies with a manager approval stage, enable "Bypass approval
stage if manager is the requester and approver" in the Entra portal. The public Graph policy
schema does not expose this switch. The script does not claim to configure it.

Existing packages with the same name in the catalog are skipped, not updated.
Each row produces a result object. The console shows approvers by stage for
created and previewed packages, plus skipped/failed rows and a summary.
WhatIf performs reads and validation but never writes to Microsoft Graph.
Backfill of eligible direct group members under the 365-day Requests policy
is enabled by default for new and existing same-name packages, including
discovery workbooks. Each run reads current group membership from Graph;
recent changes may take time to appear. Set $CreateAssignments to $false
in the script to disable it.
Application backfill only considers direct member-user assignments for the
selected role; group assignments and guests are excluded. Granting a package
assignment can cause the user's direct application assignment to be removed
when the package assignment expires. Recent assignment changes can be delayed.
.EXAMPLE
.\Create-AccessPackage.ps1 -CsvPath '.\access-packages.csv' -CatalogName 'Business applications' -FallbackApproverIds '11111111-1111-1111-1111-111111111111' -WhatIf
.EXAMPLE
.\Create-AccessPackage.ps1 -CsvPath '.\access-packages.csv' -CatalogName 'Business applications' -FallbackApproverIds '11111111-1111-1111-1111-111111111111' -DefaultAppOwnerIds '22222222-2222-2222-2222-222222222222'
.EXAMPLE
.\Create-AccessPackage.ps1 -ObjectId '<group or service principal object ID>' -Name 'Finance reporting' -Description 'Access to financial reports.' -CatalogName 'Business applications' -Approver1 Manager -Approver2 ResourceOwner -FallbackApproverIds '<user object ID>' -WhatIf
#>
[CmdletBinding(SupportsShouldProcess, DefaultParameterSetName = 'File')]
param(
	[Parameter(Mandatory, ParameterSetName = 'File')]
	[ValidateNotNullOrEmpty()]
	[Alias('CsvPath')]
	[string]$InputPath,
	[Parameter(Mandatory, ParameterSetName = 'Single')]
	[guid]$ObjectId,
	[Parameter(Mandatory, ParameterSetName = 'Single')]
	[ValidateNotNullOrEmpty()]
	[Alias('Name')]
	[string]$PackageName,
	[Parameter(Mandatory, ParameterSetName = 'Single')]
	[ValidateNotNullOrEmpty()]
	[Alias('Description')]
	[string]$PackageDescription,
	[Parameter(Mandatory, ParameterSetName = 'Single')]
	[ValidateNotNullOrEmpty()]
	[string]$Approver1,
	[Parameter(ParameterSetName = 'Single')]
	[string]$Approver2,
	[Parameter(ParameterSetName = 'Single')]
	[string]$Approver3,
	[Parameter(ParameterSetName = 'Single')]
	[guid]$AppRoleId,
	[Parameter(Mandatory)]
	[ValidateNotNullOrEmpty()]
	[string]$CatalogName,
	[guid[]]$FallbackApproverIds = @(),
	[Parameter(ParameterSetName = 'File')]
	[guid[]]$DefaultAppOwnerIds = @()
)

$CreateAssignments = $true

$ErrorActionPreference = 'Stop'
$CatalogName = $CatalogName.Trim()
if (-not $CatalogName) {
	throw 'CatalogName must not be whitespace.'
}
$isSingle = $PSCmdlet.ParameterSetName -eq 'Single'
if ($isSingle -and $ObjectId -eq [guid]::Empty) { throw 'ObjectId must not be the empty GUID.' }
if ($isSingle -and ($Approver3 -and -not $Approver2)) { throw 'Approver3 requires Approver2.' }
if (-not $isSingle -and -not (Test-Path -LiteralPath $InputPath -PathType Leaf)) {
	throw "Input file '$InputPath' was not found."
}
$extension = if ($isSingle) { '' } else { [IO.Path]::GetExtension($InputPath) }
$isWorkbook = $extension -eq '.xlsx'
$isDiscoveryWorkbook = $false
if ($isSingle) {
	$groupColumn = 'GroupId'
	$rows = @([pscustomobject]@{
		'Access Package Name' = $PackageName; Description = $PackageDescription; GroupId = "$ObjectId"
		'Approver 1 List' = $Approver1; 'Approver 2' = $Approver2; 'Approver 3' = $Approver3
	})
}
elseif ($isWorkbook) {
	if (-not (Get-Module -ListAvailable -Name ImportExcel)) {
		throw 'Reading XLSX requires the ImportExcel module. Install it with: Install-Module ImportExcel -Scope CurrentUser'
	}
	Import-Module ImportExcel -WarningAction SilentlyContinue
	$workbookPath = (Get-Item -LiteralPath $InputPath).FullName
	try {
		$workbookRows = @(ImportExcel\Import-Excel -Path ([WildcardPattern]::Escape($workbookPath)) -ErrorAction Stop)
	}
	catch {
		$message = "Could not read Excel workbook '$InputPath'. Confirm it opens in Excel and use a local .xlsx copy that policy permits this script to read. Password-protected or rights-managed files may not be readable. Import error: $($_.Exception.Message)"
		throw [System.IO.InvalidDataException]::new($message, $_.Exception)
	}
	$rows = @($workbookRows | Where-Object {
		@($_.PSObject.Properties | Where-Object { -not [string]::IsNullOrWhiteSpace([string]$_.Value) }).Count
	})
	if (-not $rows.Count) { throw 'The first worksheet contains no access packages.' }
	$sheetNames = @(ImportExcel\Get-ExcelSheetInfo -Path ([WildcardPattern]::Escape($workbookPath)) | ForEach-Object { $_.Name })
	$hasDiscoveryColumns = $rows[0].PSObject.Properties['Discovery ServicePrincipalId'] -or $rows[0].PSObject.Properties['Discovery RootGroupId']
	$isDiscoveryWorkbook = $sheetNames -contains 'Discovery metadata'
	if ($isDiscoveryWorkbook -or $hasDiscoveryColumns) {
		if (-not $isDiscoveryWorkbook -or -not $rows[0].PSObject.Properties['Discovery ServicePrincipalId'] -or
			-not $rows[0].PSObject.Properties['Discovery RootGroupId'] -or -not $rows[0].PSObject.Properties['GroupId']) {
			throw 'Discovery workbook metadata and both discovery ID columns are required. Regenerate the workbook.'
		}
		$metadataStream = [IO.File]::Open($workbookPath, [IO.FileMode]::Open, [IO.FileAccess]::Read, [IO.FileShare]::ReadWrite)
		$package = [OfficeOpenXml.ExcelPackage]::new($metadataStream)
		try {
			$metadata = $package.Workbook.Worksheets['Discovery metadata']
			$metadataVersion = "$($metadata.Cells[1, 2].Value)"
			if ($metadata.Cells[1, 1].Value -ne 'Discovery workbook version' -or $metadataVersion -notin @('1', '2', '3', '4', '5', '6', '7') -or
				-not $metadata.Dimension -or $metadata.Dimension.End.Row -lt 2) {
				throw 'Discovery workbook metadata is invalid.'
			}
			$discoveryApplicationIds = [System.Collections.Generic.HashSet[string]]::new([StringComparer]::OrdinalIgnoreCase)
			$discoveryRootIds = [System.Collections.Generic.HashSet[string]]::new([StringComparer]::OrdinalIgnoreCase)
			$groupOnlyDiscovery = $metadataVersion -in '6', '7'
			for ($rowIndex = 2; $rowIndex -le $metadata.Dimension.End.Row; $rowIndex++) {
				$expectedLabel = if ($groupOnlyDiscovery) { 'Root group ID' } else { 'Service principal ID' }
				if ($metadata.Cells[$rowIndex, 1].Value -ne $expectedLabel) {
					throw "Discovery workbook metadata is missing a $expectedLabel."
				}
				$applicationId = [guid]::Empty
				if (-not [guid]::TryParse([string]$metadata.Cells[$rowIndex, 2].Value, [ref]$applicationId) -or
					$applicationId -eq [guid]::Empty) {
					throw "Discovery workbook metadata contains an invalid $expectedLabel."
				}
				$added = if ($groupOnlyDiscovery) { $discoveryRootIds.Add("$applicationId") } else { $discoveryApplicationIds.Add("$applicationId") }
				if (-not $added) { throw "Discovery workbook metadata contains a duplicate $expectedLabel." }
			}
			if (($metadataVersion -eq '1' -and $discoveryApplicationIds.Count -ne 1) -or
				($metadataVersion -eq '2' -and $discoveryApplicationIds.Count -lt 2) -or
				($metadataVersion -in '3', '4', '5' -and $discoveryApplicationIds.Count -lt 1) -or
				($groupOnlyDiscovery -and $discoveryRootIds.Count -lt 1)) {
				throw 'Discovery workbook metadata does not match its version.'
			}
		}
		finally { $package.Dispose(); $metadataStream.Dispose() }
	}
	$groupColumn = if ($rows[0].PSObject.Properties['GroupId']) { 'GroupId' } else { 'Access Group' }
	foreach ($column in @('Access Package Name', $groupColumn, 'Approver 1 List')) {
		if (-not $rows[0].PSObject.Properties[$column]) {
			throw "The first worksheet is missing the '$column' column."
		}
	}
}
elseif ($extension -eq '.csv') {
	$groupColumn = 'GroupId'
	$rows = @(Import-Csv -LiteralPath $InputPath)
	if (-not $rows.Count) { throw 'The CSV file contains no access packages.' }
	foreach ($column in 'GroupId', 'AppOwnerIds') {
		if (-not $rows[0].PSObject.Properties[$column]) {
			throw "The CSV file must contain a '$column' column."
		}
	}
	if (-not $rows[0].PSObject.Properties['Name'] -and
		-not ($rows[0].PSObject.Properties['Application'] -and $rows[0].PSObject.Properties['Role'])) {
		throw "The CSV file must contain a 'Name' column, or both 'Application' and 'Role' columns."
	}
}
else { throw "Unsupported input file extension '$extension'. Use .csv or .xlsx." }

Import-Module Microsoft.Graph.Authentication
Import-Module Microsoft.Graph.Groups
. (Join-Path $PSScriptRoot 'AccessPackage.Group.ps1')
if ($isDiscoveryWorkbook) {
	. (Join-Path $PSScriptRoot 'AccessPackage.Coverage.ps1')
	. (Join-Path $PSScriptRoot 'AccessPackage.Discovery.ps1')
}
$context = Get-MgContext
if (-not $context) {
	throw 'Connect to Microsoft Graph first.'
}
if ($context.AuthType -eq 'Delegated') {
	$permissionAlternatives = @(
		@{ Purpose = 'Create catalogs, access packages and policies'; Scopes = @('EntitlementManagement.ReadWrite.All') },
		@{ Purpose = 'Read groups and count their members'; Scopes = @('Group.Read.All', 'Group.ReadWrite.All', 'Directory.Read.All', 'Directory.ReadWrite.All') },
		@{ Purpose = 'Validate approver users'; Scopes = @('User.ReadBasic.All', 'User.Read.All', 'User.ReadWrite.All', 'Directory.Read.All', 'Directory.ReadWrite.All') }
	)
	if ($isSingle) {
		$permissionAlternatives += @{ Purpose = 'Identify the single directory object and read application assignments'; Scopes = @('Directory.Read.All', 'Directory.ReadWrite.All') }
	}
	$missingPermissions = @(foreach ($requirement in $permissionAlternatives) {
		if (-not @($requirement.Scopes | Where-Object { $context.Scopes -contains $_ }).Count) {
			"  - $($requirement.Purpose): $($requirement.Scopes -join ' OR ')"
		}
	})
	if ($missingPermissions.Count) {
		$currentScopes = if ($context.Scopes) { $context.Scopes -join ', ' } else { '(none)' }
		$connectScopes = "'EntitlementManagement.ReadWrite.All','Group.Read.All','User.ReadBasic.All'"
		if ($isSingle) { $connectScopes += ",'Directory.Read.All'" }
		throw @"
Microsoft Graph permission check failed. The current Get-MgContext is missing:
$($missingPermissions -join [Environment]::NewLine)

Current scopes: $currentScopes

Reconnect with the required delegated permissions:
Disconnect-MgGraph
Connect-MgGraph -Scopes $connectScopes

Obtain administrator consent if prompted, then rerun the script.
These scopes do not grant Entra roles. An appropriate active role is also required; a Graph 403 can still indicate missing role permissions.
"@
	}
}

$baseUri = '/v1.0/identityGovernance/entitlementManagement'
$manualAction = 'In the Entra portal, enable "Bypass approval stage if manager is the requester and approver" for this policy.'
$validatedUsers = @{}

function Invoke-PackageGraphRequest {
	param(
		[Parameter(Mandatory)][string]$Uri,
		[Parameter(Mandatory)][ValidateSet('GET', 'POST', 'DELETE')][string]$Method,
		[string]$Body,
		[string]$ContentType,
		[hashtable]$Headers,
		[string]$OutputType = 'Hashtable'
	)

	try {
		Invoke-MgGraphRequest @PSBoundParameters -ErrorAction Stop
	}
	catch {
		$failure = $_
		$details = @("$Method $Uri", $failure.Exception.Message)
		if ($failure.ErrorDetails.Message) {
			$details += $failure.ErrorDetails.Message
		}
		$response = $failure.Exception.Response
		if ($response -is [System.Net.Http.HttpResponseMessage]) {
			$details += "HTTP $([int]$response.StatusCode) ($($response.ReasonPhrase))"
			if ($response.Headers.Contains('request-id')) {
				$details += "Request ID: $($response.Headers.GetValues('request-id') -join ', ')"
			}
			if (-not $failure.ErrorDetails.Message -and $response.Content) {
				try {
					$responseBody = $response.Content.ReadAsStringAsync().GetAwaiter().GetResult()
					if ($responseBody) { $details += $responseBody }
				}
				catch {
					$details += "Unable to read Graph error response body: $($_.Exception.Message)"
				}
			}
		}
		throw [System.InvalidOperationException]::new(($details -join [Environment]::NewLine), $failure.Exception)
	}
}

function Get-GraphCollection {
	param(
		[Parameter(Mandatory)][string]$Uri,
		[string]$Filter,
		[string]$Expand,
		[string]$Select
	)

	$query = @()
	if ($Filter) { $query += '$filter=' + [uri]::EscapeDataString($Filter) }
	if ($Expand) { $query += '$expand=' + [uri]::EscapeDataString($Expand) }
	if ($Select) { $query += '$select=' + [uri]::EscapeDataString($Select) }
	if ($query.Count) { $Uri += '?' + ($query -join '&') }
	do {
		$page = Invoke-PackageGraphRequest -Method GET -Uri $Uri -OutputType Hashtable
		if (-not $page.ContainsKey('value')) {
			throw "Microsoft Graph returned no collection for '$Uri'."
		}
		$page.value
		$Uri = $page.'@odata.nextLink'
	} while ($Uri)
}

function Send-GraphBody {
	param(
		[Parameter(Mandatory)][string]$Uri,
		[Parameter(Mandatory)][hashtable]$Body
	)

	Invoke-PackageGraphRequest -Method POST -Uri $Uri -Body ($Body | ConvertTo-Json -Depth 20) -ContentType 'application/json' -OutputType Hashtable
}

function Get-InputText {
	param([Parameter(Mandatory)]$Row, [Parameter(Mandatory)][string]$Column)

	$property = $Row.PSObject.Properties[$Column]
	if ($property) { "$($property.Value)".Trim() }
	else { '' }
}

function ConvertTo-UserApprovers {
	param([Parameter(Mandatory)][guid[]]$Ids)

	foreach ($id in @($Ids | Select-Object -Unique)) {
		if ($id -eq [guid]::Empty) {
			throw 'Approver IDs must not be the empty GUID.'
		}
		$key = "$id"
		if (-not $validatedUsers.ContainsKey($key)) {
			$user = Invoke-PackageGraphRequest -Method GET -Uri "/v1.0/users/$id`?`$select=id,displayName,userPrincipalName" -OutputType Hashtable
			if ($user.id -ne $key) {
				throw "Unable to validate approver user '$id'."
			}
			$validatedUsers[$key] = $user
		}
		@{ '@odata.type' = '#microsoft.graph.singleUser'; userId = $key }
	}
}

function Get-WorkbookApproverIds {
	param([string]$Text, [string]$Column)

	$values = @($Text -split '[;,\r\n]+' | ForEach-Object { $_.Trim() } | Where-Object { $_ } | Select-Object -Unique)
	if (-not $values.Count) { throw "$Column must contain at least one Entra user object ID, UPN, or mail address." }
	foreach ($value in $values) {
		$id = [guid]::Empty
		if ([guid]::TryParse($value, [ref]$id) -and $id -ne [guid]::Empty) {
			$id
		}
		elseif ($value -match '^[^\s@]+@[^\s@]+$') {
			$address = $value.Replace("'", "''")
			$users = @(Get-GraphCollection -Uri '/v1.0/users' -Filter "userPrincipalName eq '$address' or mail eq '$address'" -Select 'id,userPrincipalName,mail,displayName' |
				Where-Object { $_.userPrincipalName -eq $value -or $_.mail -eq $value })
			$userIds = @{}
			foreach ($user in $users) {
				if (-not [guid]::TryParse($user['id'], [ref]$id) -or $id -eq [guid]::Empty) {
					throw "$Column address '$value' matched an Entra user, but Graph did not return a valid user object ID. Specify the user object ID."
				}
				$userIds["$id"] = $user
			}
			if ($userIds.Count -ne 1) {
				throw "$Column address '$value' matched $($userIds.Count) Entra users by UPN or mail. Specify the user object ID."
			}
			$user = @($userIds.Values)[0]
			$id = [guid]$user['id']
			$validatedUsers["$id"] = $user
			$id
		}
		else { throw "$Column contains '$value'; use Entra user object IDs, UPNs, or mail addresses." }
	}
}

function Get-WorkbookApprovalStage {
	param([string]$Text, [string]$Column, [string[]]$GroupIds, [string]$ServicePrincipalId)

	$tokens = @($Text -split '[;,\r\n]+' | ForEach-Object { $_.Trim() } | Where-Object { $_ })
	if (-not $tokens.Count) { throw "$Column must specify an approver." }
	$approvers = [System.Collections.Generic.List[object]]::new()
	$userIds = [System.Collections.Generic.HashSet[string]]::new([System.StringComparer]::OrdinalIgnoreCase)
	$hasManager = $false
	$hasOwners = $false
	foreach ($token in $tokens) {
		$kind = $token.Trim()
		if ($kind -match '^<\s*(.*?)\s*>$') { $kind = $Matches[1] }
		if ($kind -match '^(?:Employee|Line|Recipient.s)\s+Manager$|^Manager$') {
			$hasManager = $true
			continue
		}
		if ($kind -match '^(?:Resource|Group)\s*Owner(?:s)?$') {
			$hasOwners = $true
			continue
		}
		if ($kind -match '^(?:Self(?:\s*[- ]?\s*Review)?|Request(?:or|er))$') {
			throw "$Column`: self-review is not supported as request approval. Access reviews are separate and disabled."
		}
		foreach ($id in @(Get-WorkbookApproverIds -Text $token -Column $Column)) { $null = $userIds.Add("$id") }
	}
	if ($hasOwners) {
		$resources = if ($ServicePrincipalId) { @(@{ Id = $ServicePrincipalId; Path = 'servicePrincipals' }) }
			else { @($GroupIds | ForEach-Object { @{ Id = $_; Path = 'groups' } }) }
		foreach ($ownerResource in $resources) {
			$resourceId = $ownerResource.Id
			$owners = @(Get-GraphCollection -Uri "/v1.0/$($ownerResource.Path)/$resourceId/owners" -Select 'id')
			if (@($owners | Where-Object { -not $_.'@odata.type' }).Count) {
				throw "$Column`: owner type unavailable for resource '$resourceId'; cannot safely resolve resource owners."
			}
			$users = @($owners | Where-Object { $_.'@odata.type' -eq '#microsoft.graph.user' })
			if (-not $users.Count) { throw "$Column`: resource '$resourceId' has no human owners. Specify named approvers instead." }
			foreach ($user in $users) {
				$id = [guid]::Empty
				if (-not [guid]::TryParse("$($user.id)", [ref]$id) -or $id -eq [guid]::Empty) {
					throw "$Column`: Graph returned an owner without a valid user ID for '$resourceId'."
				}
				$null = $userIds.Add("$id")
			}
		}
	}
	if ($hasManager) { $approvers.Add(@{ '@odata.type' = '#microsoft.graph.targetManager'; managerLevel = 1 }) }
	if ($userIds.Count) {
		foreach ($approver in @(ConvertTo-UserApprovers -Ids @($userIds | ForEach-Object { [guid]$_ }))) { $approvers.Add($approver) }
	}
	$fallbacks = @()
	if ($hasManager) { $fallbacks = @($fallbackApprovers) }
	$stage = New-PackageApprovalStage -Approvers $approvers.ToArray() -Fallbacks $fallbacks
	[pscustomobject]@{ Stage = $stage; HasManager = $hasManager; HasResourceOwners = $hasOwners }
}

function Get-WorkbookGroupIds {
	param([string]$Text, [string]$Column)

	if (-not $Text) { throw "$Column must not be blank." }
	$tokens = @($Text -split '[;,\r\n]+' | ForEach-Object { $_.Trim() } | Where-Object { $_ })
	$guidTokens = @($tokens | Where-Object { $parsed = [guid]::Empty; [guid]::TryParse($_, [ref]$parsed) })
	if ($Column -eq 'GroupId' -or $guidTokens.Count) {
		if (-not $tokens.Count -or $guidTokens.Count -ne $tokens.Count) {
			throw "$Column '$Text' must contain only valid Entra group object IDs."
		}
		foreach ($token in $guidTokens) {
			$id = [guid]$token
			if ($id -eq [guid]::Empty) { throw "$Column contains the empty GUID." }
			"$id"
		}
		return
	}

	$groups = @(Get-GraphCollection -Uri '/v1.0/groups' -Filter "displayName eq '$($Text.Replace("'", "''"))'" -Select 'id,displayName' |
		Where-Object { $_.displayName -eq $Text })
	if ($groups.Count -ne 1) {
		throw "Access Group '$Text' matched $($groups.Count) groups by exact name. Use the group object ID."
	}
	$id = [guid]::Empty
	if (-not [guid]::TryParse($groups[0].id, [ref]$id) -or $id -eq [guid]::Empty) {
		throw "Access Group '$Text' matched a group, but Graph did not return a valid group object ID."
	}
	"$id"
}

function New-PackageApprovalStage {
	param([object[]]$Approvers, [object[]]$Fallbacks = @())

	@{
		durationBeforeAutomaticDenial = 'P14D'
		isApproverJustificationRequired = $false
		isEscalationEnabled = $false
		durationBeforeEscalation = 'PT0S'
		escalationApprovers = @()
		fallbackEscalationApprovers = @()
		primaryApprovers = @($Approvers)
		fallbackPrimaryApprovers = @($Fallbacks)
	}
}

function Get-PackageApproverLabel {
	param([hashtable]$Approver)

	if ($Approver.'@odata.type' -eq '#microsoft.graph.targetManager') {
		return "Recipient's direct manager"
	}
	if (-not $Approver.userId) { throw "Invalid approver: $($Approver | ConvertTo-Json -Compress -Depth 10)" }
	$user = $validatedUsers[$Approver.userId]
	$identity = if ($user.userPrincipalName) { $user.userPrincipalName }
		elseif ($user.mail) { $user.mail }
		else { $Approver.userId }
	if ($user.displayName) { "$($user.displayName) <$identity>" }
	else { $identity }
}

function Get-GroupResource {
	param(
		[Parameter(Mandatory)][string]$CatalogId,
		[Parameter(Mandatory)][guid]$GroupId
	)

	$resources = @(Get-GraphCollection -Uri "$baseUri/catalogs/$CatalogId/resources" `
		-Filter "originSystem eq 'AadGroup' and originId eq '$GroupId'" -Expand 'roles,scopes')
	if ($resources.Count -gt 1) {
		throw "Multiple catalog resources match group '$GroupId'."
	}
	if ($resources.Count -eq 1) {
		$resource = $resources[0]
		$resource.roles = @(Get-GraphCollection -Uri "$baseUri/catalogs/$CatalogId/resourceRoles" `
			-Filter "originSystem eq 'AadGroup' and resource/id eq '$($resource.id)'")
		$resource
	}
}

function Get-MemberRoleScope {
	param([Parameter(Mandatory)][hashtable]$Resource)

	# Match the stable origin ID, not a localized display name or the Owner role.
	$roles = @($Resource.roles | Where-Object {
		$_.originSystem -eq 'AadGroup' -and $_.originId -eq "Member_$($Resource.originId)"
	})
	$scopes = @($Resource.scopes | Where-Object { $_.isRootScope -eq $true -and $_.originSystem -eq 'AadGroup' })
	if ($roles.Count -gt 1 -or $scopes.Count -gt 1) {
		throw "Ambiguous Member role or root scope for group '$($Resource.originId)'."
	}
	if ($roles.Count -eq 1 -and $scopes.Count -eq 1) {
		@{
			role = @{
				id = $roles[0].id
				originId = $roles[0].originId
				originSystem = $roles[0].originSystem
				resource = @{ id = $Resource.id }
			}
			scope = @{
				id = $scopes[0].id
				originId = $scopes[0].originId
				originSystem = $scopes[0].originSystem
				isRootScope = $true
			}
		}
	}
}

function Get-ApplicationResource {
	param([string]$CatalogId, [guid]$ServicePrincipalId)
	$resources = @(Get-GraphCollection -Uri "$baseUri/catalogs/$CatalogId/resources" `
		-Filter "originSystem eq 'AadApplication' and originId eq '$ServicePrincipalId'" -Expand 'roles,scopes')
	if ($resources.Count -gt 1) { throw "Multiple catalog resources match application '$ServicePrincipalId'." }
	if ($resources.Count -eq 1) {
		$resource = $resources[0]
		$resource.roles = @(Get-GraphCollection -Uri "$baseUri/catalogs/$CatalogId/resourceRoles" `
			-Filter "originSystem eq 'AadApplication' and resource/id eq '$($resource.id)'")
		$resource
	}
}

function Get-ApplicationRoleScope {
	param([hashtable]$Resource, [guid]$RoleId)
	$roles = @($Resource.roles | Where-Object { $_.originSystem -eq 'AadApplication' -and $_.originId -eq "$RoleId" })
	$scopes = @($Resource.scopes | Where-Object { $_.isRootScope -eq $true -and $_.originSystem -eq 'AadApplication' })
	if ($roles.Count -gt 1 -or $scopes.Count -gt 1) { throw 'Ambiguous application role or root scope in the catalog.' }
	if ($roles.Count -eq 1 -and $scopes.Count -eq 1) {
		@{
			role = @{ id = $roles[0].id; originId = $roles[0].originId; originSystem = 'AadApplication'; resource = @{ id = $Resource.id } }
			scope = @{ id = $scopes[0].id; originId = $scopes[0].originId; originSystem = 'AadApplication'; isRootScope = $true }
		}
	}
}

function Invoke-PackageAssignmentBackfill {
	param([System.Collections.IDictionary]$Result, [System.Management.Automation.PSCmdlet]$Caller)

	Update-PackageProgress "Checking existing package and assignments for '$($Result.Name)'"
	$coveredUsers = @{}
	$policyId = $null
	$packageId = $Result.AccessPackageId
	if ($packageId) {
		$expand = [uri]::EscapeDataString('catalog,assignmentPolicies,resourceRoleScopes($expand=role,scope)')
		$package = Invoke-PackageGraphRequest -Method GET -Uri "$baseUri/accessPackages/$packageId`?`$expand=$expand" -OutputType Hashtable
		$packageCatalogId = if ($package.catalog.id) { $package.catalog.id } else { $package.catalogId }
		if ($package.id -ne $packageId -or $packageCatalogId -ne $Result.CatalogId -or $package.displayName -ne $Result.Name) {
			throw 'Could not verify the package identity in the requested catalog.'
		}
		if ($package.'resourceRoleScopes@odata.nextLink' -or $package.'assignmentPolicies@odata.nextLink') {
			throw 'The package resources or policies were returned only partially; no assignments submitted.'
		}
		if ($package -isnot [System.Collections.IDictionary] -or -not $package.Contains('resourceRoleScopes') -or
			$null -eq $package.resourceRoleScopes) {
			throw 'Graph did not return the package resource roles and scopes; no assignments submitted.'
		}
		if ($Result.ResourceType -eq 'Application') {
			$bindings = @($package.resourceRoleScopes)
			if ($bindings.Count -ne 1 -or $bindings[0].scope.originSystem -ne 'AadApplication' -or
				$bindings[0].role.originSystem -ne 'AadApplication' -or $bindings[0].scope.isRootScope -ne $true -or
				$bindings[0].scope.originId -ne $Result.ServicePrincipalId -or
				$bindings[0].role.originId -ne $Result.ApplicationRoleId) {
				throw 'The package does not contain exactly the requested application role and root scope; no assignments submitted.'
			}
		}
		else {
			# A package assignment grants every role, not just the groups named in the input.
			$actualGroups = @{}
			foreach ($binding in $package.resourceRoleScopes) {
				$originId = [string]$binding.scope.originId
				if ($binding.scope.originSystem -ne 'AadGroup' -or $binding.role.originSystem -ne 'AadGroup' -or
					$binding.scope.isRootScope -ne $true -or $binding.role.originId -ne "Member_$originId" -or $originId -notin $Result.GroupIds) {
					throw 'The package contains a role outside the requested group Member roles; no assignments submitted.'
				}
				$actualGroups[$originId] = $true
			}
			if ($actualGroups.Count -ne $Result.GroupIds.Count) {
				$missingGroups = @($Result.GroupIds | Where-Object { -not $actualGroups.ContainsKey($_) })
				throw "The actual package group Member roles do not match the input. Group IDs in the input but not in the package: $($missingGroups -join ', '). Update the input after verifying the package resources; no assignments submitted."
			}
		}
		$policies = @($package.assignmentPolicies | Where-Object { $_.displayName -eq "$($Result.Name) - Requests" })
		if ($policies.Count -ne 1 -or -not $policies[0].id -or $policies[0].expiration.type -ne 'afterDuration' -or
			$policies[0].expiration.duration -ne 'P365D' -or $policies[0].allowedTargetScope -ne 'allMemberUsers') {
			throw 'Expected exactly one matching 365-day Requests policy for directory members; no assignments submitted.'
		}
		$policyId = $policies[0].id
		$Result.PolicyId = $policyId
		$filter = "accessPackage/id eq '$packageId'"
		foreach ($assignment in @(Get-GraphCollection -Uri "$baseUri/assignments" -Filter $filter -Expand 'target')) {
			if ($assignment.state -eq 'expired') { continue }
			if (-not $assignment.target.objectId) { throw 'An existing assignment has no directory object ID; duplicate checks are incomplete.' }
			$coveredUsers[$assignment.target.objectId] = $true
		}
		foreach ($request in @(Get-GraphCollection -Uri "$baseUri/assignmentRequests" -Filter $filter -Expand 'accessPackage,assignment($expand=target)')) {
			if ($request.requestType -notin 'adminAdd', 'userAdd' -or
				$request.state -in 'delivered', 'denied', 'canceled', 'deliveryFailed') { continue }
			if (-not $request.assignment.target.objectId) { throw 'An outstanding assignment request has no directory object ID; duplicate checks are incomplete.' }
			$coveredUsers[$request.assignment.target.objectId] = $true
		}
	}

	$memberCounts = @{}
	if ($Result.ResourceType -eq 'Application') {
		Update-PackageProgress "Reading direct application assignments for '$($Result.Name)'"
		foreach ($assignment in @(Get-GraphCollection -Uri "/v1.0/servicePrincipals/$($Result.ServicePrincipalId)/appRoleAssignedTo")) {
			if ($assignment.resourceId -ne $Result.ServicePrincipalId -or -not $assignment.ContainsKey('appRoleId') -or
				-not $assignment.principalType -or -not $assignment.principalId) {
				throw 'Application assignment data is incomplete or refers to another application; no assignments submitted.'
			}
			$assignmentRoleId = [guid]::Empty
			if (-not [guid]::TryParse([string]$assignment.appRoleId, [ref]$assignmentRoleId)) {
				throw 'Application assignment has an invalid role ID; no assignments submitted.'
			}
			if ("$assignmentRoleId" -ne $Result.ApplicationRoleId) { continue }
			if ($assignment.principalType -in 'Group', 'ServicePrincipal') { $Result.ApplicationNonUserAssignmentsExcluded++; continue }
			if ($assignment.principalType -ne 'User') { throw "Unknown application assignment principal type '$($assignment.principalType)'." }
			$userId = [guid]::Empty
			if (-not [guid]::TryParse([string]$assignment.principalId, [ref]$userId) -or $userId -eq [guid]::Empty) {
				throw 'Application assignment has an invalid user ID; no assignments submitted.'
			}
			$user = Invoke-PackageGraphRequest -Method GET -Uri "/v1.0/users/$userId`?`$select=id,userType" -OutputType Hashtable
			if ($user.id -ne "$userId" -or $user.userType -notin 'Member', 'Guest') {
				throw "Could not verify user type for application assignee '$userId'; no assignments submitted."
			}
			if ($user.userType -eq 'Member') { $memberCounts["$userId"] = 1 }
		}
	}
	else {
		foreach ($groupId in $Result.GroupIds) {
			Update-PackageProgress "Reading direct members for '$($Result.Name)'"
			$groupUsers = @{}
			foreach ($user in @(Get-MgGroupMemberAsUser -GroupId $groupId -All -Property id, userType -ConsistencyLevel eventual -CountVariable groupMemberCount -ErrorAction Stop)) {
				if ($user.UserType -eq 'Guest') { continue }
				$userId = [guid]::Empty
				if ($user.UserType -ne 'Member' -or -not [guid]::TryParse($user.Id, [ref]$userId) -or $userId -eq [guid]::Empty) {
					throw "Could not verify a direct member's user type or object ID for group '$groupId'. Check directory read permissions."
				}
				$groupUsers["$userId"] = $true
			}
			foreach ($userId in $groupUsers.Keys) {
				$memberCounts[$userId] = 1 + [int]$memberCounts[$userId]
			}
		}
	}
	$memberIndex = 0
	foreach ($userId in @($memberCounts.Keys | Sort-Object)) {
		$memberIndex++
		Update-PackageProgress "Checking backfill users for '$($Result.Name)' ($memberIndex/$($memberCounts.Count))"
		if ($Result.ResourceType -ne 'Application' -and $memberCounts[$userId] -ne $Result.GroupIds.Count) { $Result.AssignmentPartialMembership++; continue }
		if ($coveredUsers.ContainsKey($userId)) { $Result.AssignmentsAlreadyCovered++; continue }
		if ($Caller.ShouldProcess("$userId on '$($Result.Name)'", 'Submit access package assignment under the 365-day Requests policy')) {
			try {
				$request = Send-GraphBody -Uri "$baseUri/assignmentRequests" -Body @{
					requestType = 'adminAdd'
					assignment = @{ accessPackageId = $packageId; assignmentPolicyId = $policyId; targetId = $userId }
				}
				if (-not $request.id -or $request.state -in 'denied', 'canceled', 'deliveryFailed') {
					throw "Graph did not confirm an accepted request (state: '$($request.state)'). Check Entra before retrying."
				}
				$Result.AssignmentsSubmitted++
			}
			catch {
				$Result.AssignmentsFailed++
				Write-Warning "Assignment for '$userId' on '$($Result.Name)': $($_.Exception.Message)"
			}
		}
		elseif ($WhatIfPreference) { $Result.AssignmentsWouldSubmit++ }
	}
}

function Format-PackageDuration {
	param([double]$Seconds)
	$duration = [timespan]::FromSeconds([math]::Min([double][int]::MaxValue, [math]::Ceiling($Seconds)))
	$parts = @()
	if ($duration.Days) { $parts += "$($duration.Days)d" }
	if ($duration.Days -or $duration.Hours) { $parts += "$($duration.Hours)h" }
	if ($duration.Days -or $duration.Hours -or $duration.Minutes) { $parts += "$($duration.Minutes)m" }
	$parts += "$($duration.Seconds)s"
	$parts -join ' '
}

function Update-PackageProgress {
	param([Parameter(Mandatory)][string]$Phase)
	$completed = $progressState.Completed
	$total = $progressState.Total
	$eta = 'estimating'
	if ($completed -gt 0 -and $completed -lt $total) {
		$average = $progressState.CompletedElapsedSeconds / $completed
		$currentRowElapsed = $progressState.RowTimer.Elapsed.TotalSeconds - $progressState.CompletedElapsedSeconds
		$seconds = $average * ($total - $completed) - $currentRowElapsed
		$eta = if ($seconds -le 0) { 'overdue' } else { "~$(Format-PackageDuration $seconds)" }
	}
	elseif ($completed -eq $total) { $eta = 'complete' }
	$status = "ETA: $eta. $completed of $total rows completed. $Phase. Last update: $(Get-Date -Format 'HH:mm:ss')"
	$parameters = @{
		Activity = 'Processing access packages'
		Status = $status
		PercentComplete = [int][math]::Floor(100.0 * $completed / $total)
	}
	Write-Progress @parameters
}

$singleApplication = $null
$singleRoleId = $null
if ($isSingle) {
	$object = Invoke-PackageGraphRequest -Method GET -Uri "/v1.0/directoryObjects/$ObjectId" -OutputType Hashtable
	if ($object.id -ne "$ObjectId") { throw "Could not verify directory object '$ObjectId'." }
	switch ($object.'@odata.type') {
		'#microsoft.graph.group' {
			if ($PSBoundParameters.ContainsKey('AppRoleId')) { throw 'AppRoleId is only valid for a service principal.' }
		}
		'#microsoft.graph.servicePrincipal' {
			$singleApplication = Invoke-PackageGraphRequest -Method GET -Uri "/v1.0/servicePrincipals/$ObjectId`?`$select=id,displayName,appRoles" -OutputType Hashtable
			if ($singleApplication.id -ne "$ObjectId" -or -not $singleApplication.displayName -or
				-not $singleApplication.ContainsKey('appRoles') -or $null -eq $singleApplication.appRoles) {
				throw "Could not read the service principal and its app roles for '$ObjectId'."
			}
			$allRoles = @($singleApplication.appRoles)
			$availableRoles = @($allRoles | Where-Object { $_.isEnabled -eq $true -and $_.allowedMemberTypes -contains 'User' })
			if (-not $allRoles.Count) {
				$availableRoles = @(@{ id = '00000000-0000-0000-0000-000000000000'; displayName = 'Default Access' })
			}
			if ($PSBoundParameters.ContainsKey('AppRoleId')) {
				$chosen = @($availableRoles | Where-Object { $_.id -eq "$AppRoleId" })
			}
			else { $chosen = $availableRoles }
			if ($chosen.Count -ne 1) {
				$choices = @($availableRoles | ForEach-Object { "$($_.displayName) [$($_.id)]" }) -join '; '
				throw "Select exactly one enabled user application role with -AppRoleId. Available roles: $choices"
			}
			$selectedId = [guid]::Empty
			if (-not [guid]::TryParse([string]$chosen[0].id, [ref]$selectedId)) { throw 'Selected application role has an invalid ID.' }
			$singleRoleId = "$selectedId"
			Write-Host "Application role: $($chosen[0].displayName) [$singleRoleId]"
		}
		default { throw "ObjectId '$ObjectId' is not a group or service principal (type: '$($object.'@odata.type')')." }
	}
}

$progressState = @{
	Completed = 0
	Total = $rows.Count
	CompletedElapsedSeconds = 0
	RowTimer = [System.Diagnostics.Stopwatch]::new()
}
try {
Update-PackageProgress 'Preparing and validating input'
$discoveryOverlaps = @{}
if ($isDiscoveryWorkbook) {
	$groupOwners = @{}
	foreach ($row in $rows) {
		$rowApplication = [guid]::Empty
		$root = [guid]::Empty
		$appText = Get-InputText $row 'Discovery ServicePrincipalId'
		$validSource = if ($groupOnlyDiscovery) { -not $appText }
			else { [guid]::TryParse($appText, [ref]$rowApplication) -and $discoveryApplicationIds.Contains("$rowApplication") }
		if (-not $validSource -or -not [guid]::TryParse((Get-InputText $row 'Discovery RootGroupId'), [ref]$root) -or
			$root -eq [guid]::Empty -or ($metadataVersion -eq '6' -and -not $discoveryRootIds.Contains("$root"))) {
			throw 'Each discovery workbook row must retain valid source and root group IDs matching its metadata.'
		}
		foreach ($id in @(Get-WorkbookGroupIds -Text (Get-InputText $row 'GroupId') -Column 'GroupId' | Select-Object -Unique)) {
			if ($groupOwners.ContainsKey($id) -and $metadataVersion -notin '3', '5', '6') { $discoveryOverlaps[$id] = $true }
			else { $groupOwners[$id] = $true }
		}
	}
	$reviewScript = Join-Path (Split-Path $PSScriptRoot -Parent) 'AccessReviews/Create-AccessReview.ps1'
	$currentDiscoveries = @{}
	if ($groupOnlyDiscovery) {
		try {
			Update-PackageProgress 'Refreshing group discovery'
			Write-Host 'Refreshing group discovery (read-only; no access reviews will be created).'
			$currentGroupDiscovery = Get-CurrentGroupPackageDiscovery -RootGroupIds @($discoveryRootIds | Sort-Object) `
				-ReviewScriptPath $reviewScript -TemporaryParent ([IO.Path]::GetDirectoryName($workbookPath))
		}
		catch { throw "Unable to refresh group discovery; no packages were created. $($_.Exception.Message)" }
	}
	foreach ($applicationId in $discoveryApplicationIds) {
		try {
			Update-PackageProgress "Refreshing discovery for application '$applicationId'"
			Write-Host "Refreshing group discovery for application '$applicationId' (read-only; no access reviews will be created)."
			$currentDiscoveries["$applicationId"] = Get-CurrentPackageDiscovery -ServicePrincipalId ([guid]$applicationId) `
				-ReviewScriptPath $reviewScript -TemporaryParent ([IO.Path]::GetDirectoryName($workbookPath)) `
				-AllowSharedGroups:($metadataVersion -in '3', '4', '5')
		}
		catch { throw "Unable to refresh application '$applicationId' group discovery; no packages were created. $($_.Exception.Message)" }
	}
}
$fallbackApprovers = @(if ($FallbackApproverIds.Count) { ConvertTo-UserApprovers -Ids $FallbackApproverIds })
$catalogs = @(Get-GraphCollection -Uri "$baseUri/catalogs" -Filter "displayName eq '$($CatalogName.Replace("'", "''"))'")
if ($catalogs.Count -gt 1) {
	throw "Multiple catalogs have the name '$CatalogName'. Use a unique catalog name."
}
$catalog = if ($catalogs.Count -eq 1) { $catalogs[0] } else { $null }
if ($catalog -and $catalog.state -ne 'published') {
	throw "Catalog '$CatalogName' is not published. Publish it before creating requestable access packages."
}

Write-Warning "Manual step required for new policies with a manager approval stage: $manualAction"
$results = [System.Collections.Generic.List[object]]::new()
$processedNames = @{}
$backfillNames = @{}
$progressState.RowTimer.Start()

foreach ($row in $rows) {
	$nameColumn = if ($isWorkbook -or $isSingle) { 'Access Package Name' } else { 'Name' }
	Update-PackageProgress "Processing row $($progressState.Completed + 1): $(Get-InputText $row $nameColumn)"
	$result = [ordered]@{
		Name = Get-InputText $row $nameColumn
		Description = $null
		GroupId = Get-InputText $row $groupColumn
		GroupIds = @()
		GroupNames = @()
		ResourceType = if ($singleApplication) { 'Application' } else { 'Group' }
		ServicePrincipalId = if ($singleApplication) { "$ObjectId" } else { $null }
		ApplicationRoleId = $singleRoleId
		ApplicationNonUserAssignmentsExcluded = 0
		CatalogId = if ($catalog) { $catalog.id } else { $null }
		AccessPackageId = $null
		PolicyId = $null
		UserCount = $null
		ApprovalStages = $null
		ApprovalStageDetails = $null
		Status = $null
		Reason = $null
		ManualAction = $null
		AssignmentBackfill = $null
		AssignmentsSubmitted = 0
		AssignmentsWouldSubmit = 0
		AssignmentsAlreadyCovered = 0
		AssignmentPartialMembership = 0
		AssignmentsFailed = 0
		AssignmentBackfillError = $null
	}
	$newPackageId = $null
	try {
		$application = if (-not $isWorkbook -and -not $isSingle) { Get-InputText $row 'Application' }
		$role = Get-InputText $row 'Role'
		$namedFromDetails = $application -and $role
		if ($namedFromDetails) {
			$result.Name = "$application - $role"
		}
		$name = $result.Name
		$details = @(
			if (-not $namedFromDetails -and $application) { "Application: $application" }
			if (-not $namedFromDetails -and $role) { "Role: $role" }
			foreach ($column in 'Region', 'Comments') {
				$text = Get-InputText $row $column
				if ($text) { "${column}: $text" }
			}
			if ($isWorkbook) {
				foreach ($column in 'Brand', 'Potential Teams') {
					$text = Get-InputText $row $column
					if ($text) { "${column}: $text" }
				}
			}
		)
		$description = (@(Get-InputText $row 'Description') + $details | Where-Object { $_ }) -join [Environment]::NewLine
		if (-not $description -and $namedFromDetails) { $description = $name }
		$result.Description = $description
		if (-not $name -or -not $description) {
			if ($isWorkbook) { throw 'Access Package Name and description text (Description or details) are required.' }
			throw 'A name (Name, or both Application and Role) and description text (Description or details) are required.'
		}
		if ($isDiscoveryWorkbook -and $metadataVersion -in '1', '2' -and -not $description.Contains((Get-DiscoveryPackageWarning))) {
			throw 'Discovery package descriptions must retain the generated warning about all-group access and possible other application access.'
		}
		if ($name -match '(?i)(?<![a-z0-9])(?:access[\s_-]*package|ap|sg)(?![a-z0-9])') {
			throw "Name '$name' must not contain 'Access Package', 'AP', or 'SG'."
		}
		if ($singleApplication) {
			$result.GroupIds = @()
		}
		elseif ($isWorkbook -or $isSingle) {
			$result.GroupIds = @(Get-WorkbookGroupIds -Text $result.GroupId -Column $groupColumn | Select-Object -Unique)
		}
		else {
			$groupId = [guid]::Empty
			if (-not [guid]::TryParse($result.GroupId, [ref]$groupId) -or $groupId -eq [guid]::Empty) {
				throw "GroupId '$($result.GroupId)' must be a nonempty GUID."
			}
			$result.GroupIds = @("$groupId")
		}
		$result.GroupId = $result.GroupIds -join ','

		if ($processedNames.ContainsKey($name)) {
			$result.Status = 'Skipped'
			$result.Reason = if ($isWorkbook) { 'A package with this name was already processed in this worksheet.' }
				else { 'A package with this name was already processed in this CSV.' }
		}
		elseif ($catalog) {
			$existing = @(Get-GraphCollection -Uri "$baseUri/accessPackages" `
				-Filter "catalog/id eq '$($catalog.id)' and displayName eq '$($name.Replace("'", "''"))'")
			if ($existing.Count) {
				$result.Status = 'Skipped'
				$result.Reason = "$($existing.Count) package(s) with this name already exist in the catalog; no changes made."
				if ($CreateAssignments -and $existing.Count -eq 1) {
					$result.Reason = 'A package with this name already exists in the catalog; package and policy not recreated.'
				}
				if ($existing.Count -eq 1) { $result.AccessPackageId = $existing[0].id }
			}
		}

		if (-not $result.Status) {
			$stageOne = ''
			$stageTwo = ''
			$stageThree = ''
			if ($isWorkbook -or $isSingle) {
				$stageOne = Get-InputText $row 'Approver 1 List'
				if (-not $stageOne -or $stageOne -eq 'NA') { throw 'Approver 1 List must specify an approver.' }
				$stageTwo = Get-InputText $row 'Approver 2'
				$stageThree = Get-InputText $row 'Approver 3'
				if ($stageTwo -eq 'NA') { $stageTwo = '' }
				if ($stageThree -eq 'NA') { $stageThree = '' }
				if ($stageThree -and -not $stageTwo) { throw 'Approver 3 requires Approver 2 to be populated.' }
			}
			$userCount = 0
			$groupPlans = @(foreach ($groupId in $result.GroupIds) {
				$group = Get-PackageGroup -GroupId $groupId
				$countResponse = Invoke-PackageGraphRequest -Method GET `
					-Uri "/v1.0/groups/$groupId/transitiveMembers/microsoft.graph.user/`$count" `
					-Headers @{ ConsistencyLevel = 'eventual' } -OutputType PSObject
				$groupCount = 0
				if (-not [int]::TryParse("$countResponse", [ref]$groupCount) -or $groupCount -lt 0) {
					throw "Graph returned an invalid transitive user count for group '$groupId'."
				}
				$userCount = [Math]::Max($userCount, $groupCount)
				$resource = if ($catalog) { Get-GroupResource -CatalogId $catalog.id -GroupId $groupId } else { $null }
				$roleScope = if ($resource) { Get-MemberRoleScope -Resource $resource } else { $null }
				if ($resource -and -not $roleScope) {
					throw "Existing catalog resource for '$groupId' has no Member role/root scope. Check its provisioning state."
				}
				@{ Group = $group; RoleScope = $roleScope }
			})
			$result.GroupNames = @(foreach ($plan in $groupPlans) { $plan.Group.DisplayName })
			$result.UserCount = if ($singleApplication) { $null } else { $userCount }
			$applicationPlan = $null
			if ($singleApplication) {
				$resource = if ($catalog) { Get-ApplicationResource -CatalogId $catalog.id -ServicePrincipalId $ObjectId } else { $null }
				$roleScope = if ($resource) { Get-ApplicationRoleScope -Resource $resource -RoleId ([guid]$singleRoleId) } else { $null }
				if ($resource -and -not $roleScope) { throw "Catalog application resource has no selected role/root scope. Check its provisioning state." }
				$applicationPlan = @{ Application = $singleApplication; RoleScope = $roleScope }
			}
			$stageOwnerSnapshot = @()
			if ($isWorkbook -or $isSingle) {
				$stageInputs = @(@{ Column = 'Approver 1 List'; Text = $stageOne }, @{ Column = 'Approver 2'; Text = $stageTwo }, @{ Column = 'Approver 3'; Text = $stageThree })
				$resolved = @(foreach ($inputStage in $stageInputs) {
					if ($inputStage.Text) { Get-WorkbookApprovalStage -Text $inputStage.Text -Column $inputStage.Column -GroupIds $result.GroupIds -ServicePrincipalId $result.ServicePrincipalId }
				})
				if (@($resolved | Where-Object HasManager).Count -gt 1) {
					throw 'Manager approval can only be selected in one approval stage.'
				}
				$stages = @($resolved | ForEach-Object { $_.Stage })
				$stageOwnerSnapshot = @($resolved | ForEach-Object { $_.HasResourceOwners })
			}
			else {
				$ownerIds = @($DefaultAppOwnerIds)
				if (-not [string]::IsNullOrWhiteSpace($row.AppOwnerIds)) {
					$ownerIds = @(foreach ($value in $row.AppOwnerIds.Split(';')) {
						$ownerId = [guid]::Empty
						if (-not [guid]::TryParse($value.Trim(), [ref]$ownerId) -or $ownerId -eq [guid]::Empty) {
							throw "AppOwnerIds contains an invalid user GUID: '$value'."
						}
						$ownerId
					})
				}
				$stages = @(New-PackageApprovalStage -Approvers @(@{ '@odata.type' = '#microsoft.graph.targetManager'; managerLevel = 1 }) -Fallbacks $fallbackApprovers)
				if ($ownerIds.Count) { $stages += New-PackageApprovalStage -Approvers @(ConvertTo-UserApprovers -Ids $ownerIds) }
			}
			$result.ApprovalStages = $stages.Count
			$hasManagerStage = @($stages | Where-Object { @($_.primaryApprovers | Where-Object { $_.'@odata.type' -eq '#microsoft.graph.targetManager' }).Count }).Count -gt 0
			if ($hasManagerStage -and -not $fallbackApprovers.Count) {
				Write-Warning "Package '$name' has a manager approval stage without fallback approvers. Users without a manager may be unable to get approval."
			}
			$result.ApprovalStageDetails = @(for ($i = 0; $i -lt $stages.Count; $i++) {
				$stage = $stages[$i]
				$approvers = @($stage.primaryApprovers | ForEach-Object { Get-PackageApproverLabel $_ }) -join '; '
				$line = "Stage $($i + 1): $approvers"
				if (($isWorkbook -or $isSingle) -and $stageOwnerSnapshot[$i]) {
					$ownerType = if ($singleApplication) { 'application' } else { 'group' }
					$line += " (includes current $ownerType owners captured as named users)"
				}
				if ($stage.fallbackPrimaryApprovers.Count) {
					$fallbacks = @($stage.fallbackPrimaryApprovers | ForEach-Object { Get-PackageApproverLabel $_ }) -join '; '
					$line += " (if no manager: $fallbacks)"
				}
				$line
			}) -join [Environment]::NewLine

			$groupLabels = @($groupPlans | ForEach-Object { "$($_.Group.DisplayName) [$($_.Group.Id)]" }) -join '; '
			if ($singleApplication) { $groupLabels = "Application: $($singleApplication.displayName) [$ObjectId], role [$singleRoleId]" }
			if ($isDiscoveryWorkbook) {
				Update-PackageProgress "Checking current discovery and package coverage for '$name'"
				$overlappingIds = @($result.GroupIds | Where-Object { $discoveryOverlaps.ContainsKey($_) })
				if ($overlappingIds.Count) {
					$result.Status = 'Manual review'
					$result.Reason = "Groups are shared with another workbook row: $($overlappingIds -join ', ')."
				}
				else {
					$rowApplication = if ($groupOnlyDiscovery) { [guid]::Empty } else { [guid](Get-InputText $row 'Discovery ServicePrincipalId') }
					$currentDiscovery = if ($groupOnlyDiscovery) { $currentGroupDiscovery } else { $currentDiscoveries["$rowApplication"] }
					$coverage = Test-DiscoveryPackageCandidate -Discovery $currentDiscovery `
						-RootGroupId ([guid](Get-InputText $row 'Discovery RootGroupId')) -GroupIds $result.GroupIds `
						-ServicePrincipalId $rowApplication -AllowSharedGroups:($metadataVersion -in '3', '4', '5', '6', '7') `
						-SingleGroup:($metadataVersion -in '4', '7') -RootOnly:($metadataVersion -in '5', '6')
					if ($coverage.Status -ne 'Ready') { $result.Status = $coverage.Status; $result.Reason = $coverage.Reason }
				}
			}
			if (-not $result.Status -and $PSCmdlet.ShouldProcess(
				"$name (groups: $groupLabels; catalog '$CatalogName')",
				"Create missing catalog/resource, access package and $($result.ApprovalStages)-stage policy"
			)) {
				Update-PackageProgress "Creating resources, package and policy for '$name'"
				if (-not $catalog) {
					$catalog = Send-GraphBody -Uri "$baseUri/catalogs" -Body @{
						displayName = $CatalogName
						description = "Business application and service access for $CatalogName."
						state = 'published'
						isExternallyVisible = $true
					}
					if (-not $catalog.id) { throw 'Graph did not return an ID for the new catalog. Check the portal before rerunning.' }
				}
				$result.CatalogId = $catalog.id
				if ($applicationPlan -and -not $applicationPlan.RoleScope) {
					$null = Send-GraphBody -Uri "$baseUri/resourceRequests" -Body @{
						requestType = 'adminAdd'
						resource = @{ originId = "$ObjectId"; originSystem = 'AadApplication'; displayName = $singleApplication.displayName }
						catalog = @{ id = $catalog.id }
					}
					for ($attempt = 0; $attempt -lt 6; $attempt++) {
						if ($attempt -gt 0) { Start-Sleep -Seconds 2 }
						$resource = Get-ApplicationResource -CatalogId $catalog.id -ServicePrincipalId $ObjectId
						$applicationPlan.RoleScope = if ($resource) { Get-ApplicationRoleScope -Resource $resource -RoleId ([guid]$singleRoleId) } else { $null }
						if ($applicationPlan.RoleScope) { break }
					}
					if (-not $applicationPlan.RoleScope) { throw "The selected application role/root scope did not become available. Check the catalog before rerunning." }
				}
				foreach ($plan in $groupPlans) {
					if ($plan.RoleScope) { continue }
					$group = $plan.Group
					$groupId = $group.id
					$null = Send-GraphBody -Uri "$baseUri/resourceRequests" -Body @{
						requestType = 'adminAdd'
						resource = @{ originId = "$groupId"; originSystem = 'AadGroup'; displayName = $group.displayName }
						catalog = @{ id = $catalog.id }
					}
					# Resource import can complete before its role and scope become readable.
					for ($attempt = 0; $attempt -lt 6; $attempt++) {
						if ($attempt -gt 0) { Start-Sleep -Seconds 2 }
						$resource = Get-GroupResource -CatalogId $catalog.id -GroupId $groupId
						$plan.RoleScope = if ($resource) { Get-MemberRoleScope -Resource $resource } else { $null }
						if ($plan.RoleScope) { break }
					}
					if (-not $plan.RoleScope) {
						throw "The catalog resource for group '$groupId' did not expose a Member role/root scope within the retry window. Check provisioning before rerunning."
					}
				}
				$package = Send-GraphBody -Uri "$baseUri/accessPackages" -Body @{
					displayName = $name
					description = $description
					isHidden = $false
					catalog = @{ id = $catalog.id }
				}
				if (-not $package.id) { throw 'Graph did not return an ID for the new package. Check the portal before rerunning.' }
				$newPackageId = $package.id
				$result.AccessPackageId = $newPackageId
				foreach ($plan in $groupPlans) {
					$null = Send-GraphBody -Uri "$baseUri/accessPackages/$newPackageId/resourceRoleScopes" -Body $plan.RoleScope
				}
				if ($applicationPlan) {
					$null = Send-GraphBody -Uri "$baseUri/accessPackages/$newPackageId/resourceRoleScopes" -Body $applicationPlan.RoleScope
				}
				$policy = Send-GraphBody -Uri "$baseUri/assignmentPolicies" -Body @{
					displayName = "$name - Requests"
					description = 'All directory members excluding guests; self-service requests and administrative assignments.'
					accessPackage = @{ id = $newPackageId }
					allowedTargetScope = 'allMemberUsers'
					specificAllowedTargets = @()
					questions = @()
					expiration = @{ type = 'afterDuration'; duration = 'P365D' }
					requestorSettings = @{
						enableTargetsToSelfAddAccess = $true
						enableTargetsToSelfUpdateAccess = $true
						enableTargetsToSelfRemoveAccess = $true
						allowCustomAssignmentSchedule = $true
						enableOnBehalfRequestorsToAddAccess = $false
						enableOnBehalfRequestorsToUpdateAccess = $false
						enableOnBehalfRequestorsToRemoveAccess = $false
						onBehalfRequestors = @()
					}
					requestApprovalSettings = @{
						isApprovalRequiredForAdd = $true
						isApprovalRequiredForUpdate = $true
						isRequestorJustificationRequired = $true
						stages = $stages
					}
					notificationSettings = @{ isAssignmentNotificationDisabled = $false }
					reviewSettings = $null
				}
				if (-not $policy.id) { throw 'Graph did not return an ID for the new policy.' }
				$result.PolicyId = $policy.id
				$result.Status = 'Created'
			}
			elseif (-not $result.Status) {
				$result.Status = if ($WhatIfPreference) { 'Would be created' } else { 'Not created' }
			}
			if ($result.Status -in 'Created', 'Would be created') {
				if ($hasManagerStage) { $result.ManualAction = $manualAction }
				$processedNames[$name] = $true
				Write-Host "$($result.Status): $name"
				Write-Host 'Description:'
				Write-Host $result.Description
				Write-Host 'Approval for new and extension requests for directory members (excluding guests):'
				Write-Host $result.ApprovalStageDetails
			}
		}
	}
	catch {
		$result.Status = 'Failed'
		$result.Reason = $_.Exception.Message
		if ($newPackageId) {
			try {
				$null = Invoke-PackageGraphRequest -Method DELETE -Uri "$baseUri/accessPackages/$newPackageId"
				$result.AccessPackageId = $null
				$result.Reason += ' The newly created package was removed; catalog resources were retained.'
			}
			catch {
				$result.Reason += " ROLLBACK FAILED for package '$newPackageId': $($_.Exception.Message). Inspect and remove the incomplete package manually."
			}
		}
		Write-Warning "Failed '$($result.Name)': $($result.Reason)"
	}

	if ($CreateAssignments -and $result.Name -and -not $backfillNames.ContainsKey($result.Name) -and (
		$result.Status -in 'Created', 'Would be created' -or ($result.Status -eq 'Skipped' -and $result.AccessPackageId)
	)) {
		$backfillNames[$result.Name] = $true
		try {
			Invoke-PackageAssignmentBackfill -Result $result -Caller $PSCmdlet
			$result.AssignmentBackfill = if ($result.AssignmentsFailed) { 'Completed with errors' } elseif ($WhatIfPreference) { 'Preview' } else { 'Processed' }
		}
		catch {
			$result.AssignmentBackfill = 'Failed'
			$result.AssignmentBackfillError = $_.Exception.Message
			Write-Warning "Assignment backfill for '$($result.Name)' failed: $($result.AssignmentBackfillError)"
		}
		Write-Host "Assignment backfill for '$($result.Name)': $($result.AssignmentBackfill); $($result.AssignmentsSubmitted) submitted, $($result.AssignmentsWouldSubmit) would submit, $($result.AssignmentsAlreadyCovered) already covered, $($result.AssignmentPartialMembership) not in every group, $($result.AssignmentsFailed) failed."
		if ($singleApplication) { Write-Host "Application group/service principal assignments excluded: $($result.ApplicationNonUserAssignmentsExcluded)." }
	}
	$resultObject = [pscustomobject]$result
	$results.Add($resultObject)
	$progressState.Completed++
	$progressState.CompletedElapsedSeconds = $progressState.RowTimer.Elapsed.TotalSeconds
	Update-PackageProgress "Finished '$($result.Name)' ($($result.Status))"
	$resultObject
}

$notCreated = @($results | Where-Object { $_.Status -in 'Skipped', 'Failed', 'Manual review' })
if ($notCreated.Count) {
	Write-Host ($notCreated | Select-Object Name, Status, Reason | Format-Table -AutoSize -Wrap | Out-String -Width 200)
}
$backfillFailures = @($results | Where-Object { $_.AssignmentBackfill -eq 'Failed' })
if ($backfillFailures.Count) {
	Write-Host ($backfillFailures | Select-Object Name, AccessPackageId, AssignmentBackfillError | Format-List | Out-String -Width 200)
}
$createdStatus = if ($WhatIfPreference) { 'Would be created' } else { 'Created' }
$createdCount = @($results | Where-Object { $_.Status -eq $createdStatus }).Count
$skippedCount = @($results | Where-Object { $_.Status -eq 'Skipped' }).Count
$failedCount = @($results | Where-Object { $_.Status -eq 'Failed' }).Count
$declinedCount = @($results | Where-Object { $_.Status -eq 'Not created' }).Count
$manualCount = @($results | Where-Object { $_.Status -eq 'Manual review' }).Count
$manualSummary = if ($isDiscoveryWorkbook) { ", $manualCount require manual review" } else { '' }
Write-Host "$($results.Count) package(s): $createdCount $($createdStatus.ToLower()), $skippedCount skipped, $failedCount failed, $declinedCount not created$manualSummary."
}
finally {
	Write-Progress -Activity 'Processing access packages' -Completed
}
