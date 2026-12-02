<#
.SYNOPSIS
Export Microsoft Entra directory audit events for groups listed in an Excel workbook.
.DESCRIPTION
Reads GroupId from a worksheet and queries Graph for each distinct group ID.
When an audit event has no group display name, the group is read from Graph.
GroupNameSource identifies whether the name came from the event or the current
group object; the current name may differ from the historical name.
The date range is inclusive and in UTC. Only events returned by the directory
audit API with the group ID in targetResources are included, regardless of
category. Events that do not identify the group as a target are not included.
The script is read-only and writes CSV, JSON, and HTML reports. The JSON report
includes the full Graph event. Reports may contain sensitive identity data.
Audit log retention and ingestion delays limit what Graph can return.

Requires Microsoft.Graph.Authentication and ImportExcel, and an existing
Graph connection with AuditLog.Read.All and Group.ReadBasic.All. Delegated users also
need an appropriate Entra role, such as Reports Reader.
.PARAMETER WorkbookPath
Path to an .xlsx workbook with a GroupId column.
.PARAMETER WorksheetName
Worksheet to read; defaults to Application name.
.PARAMETER StartDate
First date to include, in UTC, formatted yyyy-MM-dd.
.PARAMETER EndDate
Last date to include, in UTC, formatted yyyy-MM-dd.
.PARAMETER OutputDirectory
Directory for the three new reports. Defaults to the Groups/reports folder.
.EXAMPLE
Connect-MgGraph -Scopes 'AuditLog.Read.All','Group.ReadBasic.All'
.\Export-GroupAuditLogs.ps1 -WorkbookPath 'C:\Reports\Groups.xlsx' -StartDate '2026-11-01' -EndDate '2026-11-30'
#>
[CmdletBinding()]
param(
	[Parameter(Mandatory)]
	[ValidateNotNullOrEmpty()]
	[string]$WorkbookPath,
	[ValidateNotNullOrEmpty()]
	[string]$WorksheetName = 'Application name',
	[Parameter(Mandatory)]
	[string]$StartDate,
	[Parameter(Mandatory)]
	[string]$EndDate,
	[string]$OutputDirectory = (Join-Path $PSScriptRoot 'reports')
)

$ErrorActionPreference = 'Stop'

function ConvertTo-UtcDate {
	param([string]$Value, [string]$ParameterName)
	$date = [datetime]::MinValue
	if (-not [datetime]::TryParseExact($Value, 'yyyy-MM-dd', [cultureinfo]::InvariantCulture,
			[System.Globalization.DateTimeStyles]::None, [ref]$date)) {
		throw "$ParameterName must be a date in yyyy-MM-dd format."
	}
	[datetime]::SpecifyKind($date, [DateTimeKind]::Utc)
}

$start = ConvertTo-UtcDate $StartDate 'StartDate'
$end = ConvertTo-UtcDate $EndDate 'EndDate'
if ($end -lt $start) { throw 'EndDate must not be earlier than StartDate.' }
if ($end -eq [datetime]::SpecifyKind([datetime]::MaxValue.Date, [DateTimeKind]::Utc)) {
	throw 'EndDate is too large.'
}
$endInclusive = $end.AddDays(1).AddTicks(-1)
if ([IO.Path]::GetExtension($WorkbookPath) -ine '.xlsx' -or -not (Test-Path -LiteralPath $WorkbookPath -PathType Leaf)) {
	throw "WorkbookPath must be an existing .xlsx file: $WorkbookPath"
}
Import-Module Microsoft.Graph.Authentication -ErrorAction Stop
Import-Module ImportExcel -WarningAction SilentlyContinue -ErrorAction Stop
$context = Get-MgContext
if (-not $context) { throw "Connect to Graph first: Connect-MgGraph -Scopes 'AuditLog.Read.All','Group.ReadBasic.All'." }
$environment = Get-MgEnvironment -Name $context.Environment
if (-not $environment.GraphEndpoint) { throw 'Could not determine the connected Graph endpoint.' }
$base = "$($environment.GraphEndpoint.TrimEnd('/'))/v1.0"

$escapedPath = [WildcardPattern]::Escape((Resolve-Path -LiteralPath $WorkbookPath).Path)
$sheets = @(ImportExcel\Get-ExcelSheetInfo -Path $escapedPath -ErrorAction Stop)
if ($sheets.Name -notcontains $WorksheetName) { throw "Worksheet '$WorksheetName' was not found in the workbook." }
$workbookRows = @(ImportExcel\Import-Excel -Path $escapedPath -WorksheetName $WorksheetName -ErrorAction Stop)
if (-not $workbookRows.Count -or $workbookRows[0].PSObject.Properties.Name -notcontains 'GroupId') {
	throw "Worksheet '$WorksheetName' must contain at least one row and a GroupId column."
}
$groupIds = [System.Collections.Generic.HashSet[string]]::new([StringComparer]::OrdinalIgnoreCase)
$rowNumber = 1
foreach ($row in $workbookRows) {
	$rowNumber++
	$value = ([string]$row.GroupId).Trim()
	if (-not $value) { continue }
	$id = [guid]::Empty
	if (-not [guid]::TryParse($value, [ref]$id) -or $id -eq [guid]::Empty) {
		throw "Invalid GroupId '$value' on imported row $rowNumber."
	}
	$null = $groupIds.Add($id.ToString())
}
if (-not $groupIds.Count) { throw 'No group IDs were found in the workbook.' }

function Protect-CsvCell {
	param([object]$Value)
	$text = [string]$Value
	if ($text -match '^[\s]*[=+\-@]') { return "'$text" }
	$text
}

$records = [System.Collections.Generic.List[object]]::new()
$groups = [System.Collections.Generic.List[object]]::new()
$groupIndex = 0
$missingGroupNames = 0
Write-Warning 'Results depend on Entra audit retention and ingestion. Events without the group ID in targetResources cannot be matched.'
foreach ($groupId in ($groupIds | Sort-Object)) {
	$groupIndex++
	Write-Progress -Activity 'Reading group audit logs' -Status "Group $groupIndex of $($groupIds.Count): $groupId" -PercentComplete (100 * ($groupIndex - 1) / $groupIds.Count)
	$filter = "activityDateTime ge $($start.ToString('yyyy-MM-ddTHH:mm:ss.fffffffZ')) and activityDateTime le $($endInclusive.ToString('yyyy-MM-ddTHH:mm:ss.fffffffZ')) and targetResources/any(t:t/id eq '$groupId')"
	$uri = "$base/auditLogs/directoryAudits?`$filter=$([uri]::EscapeDataString($filter))"
	$seenPages = [System.Collections.Generic.HashSet[string]]::new([StringComparer]::Ordinal)
	$seenEvents = [System.Collections.Generic.HashSet[string]]::new([StringComparer]::Ordinal)
	$count = 0
	$groupLookupAttempted = $false
	$currentGroupName = $null
	while ($uri) {
		if (-not $uri.StartsWith("$base/", [StringComparison]::OrdinalIgnoreCase) -or -not $seenPages.Add($uri)) {
			throw "Invalid or repeated Graph paging URL for group $groupId."
		}
		$response = Invoke-MgGraphRequest -Method GET -Uri $uri -OutputType PSObject -ErrorAction Stop
		if ($null -eq $response -or $response.PSObject.Properties.Name -notcontains 'value' -or $null -eq $response.value) {
			throw "Incomplete Graph audit response for group $groupId."
		}
		foreach ($event in $response.value) {
			if (-not $event.id) { throw "Graph returned an audit event without an ID for group $groupId." }
			$targets = @($event.targetResources | Where-Object { [string]$_.id -eq $groupId })
			if (-not $targets.Count) { throw "Graph returned an event without the requested group target: $($event.id)." }
			if (-not $seenEvents.Add([string]$event.id)) { continue }
			$eventName = [string]$targets[0].displayName
			$groupName = $eventName
			$nameSource = 'Audit event'
			if ([string]::IsNullOrWhiteSpace($eventName)) {
				if (-not $groupLookupAttempted) {
					$groupLookupAttempted = $true
					try {
						$group = Invoke-MgGraphRequest -Method GET -Uri "$base/groups/$groupId`?`$select=id,displayName" -OutputType PSObject -ErrorAction Stop
						if ([string]$group.id -ne $groupId -or [string]::IsNullOrWhiteSpace([string]$group.displayName)) {
							throw "Graph returned an invalid group or empty display name for '$groupId'."
						}
						$currentGroupName = [string]$group.displayName
					}
					catch [Microsoft.Graph.PowerShell.Authentication.Helpers.HttpResponseException] {
						if ([int]$_.Exception.Response.StatusCode -ne 404) { throw }
						Write-Warning "Group '$groupId' was not found in Graph; its current display name is unavailable."
					}
				}
				if ($currentGroupName) {
					$groupName = $currentGroupName
					$nameSource = 'Current group'
				} else {
					$groupName = ''
					$nameSource = 'Unavailable'
					$missingGroupNames++
				}
			}
			$records.Add([pscustomobject]@{ GroupId = $groupId; GroupName = $groupName; GroupNameSource = $nameSource; Event = $event })
			$count++
		}
		$uri = [string]$response.'@odata.nextLink'
	}
	$groups.Add([pscustomobject]@{ GroupId = $groupId; EventCount = $count })
	Write-Host "[$groupIndex/$($groupIds.Count)] $groupId : $count event(s)"
}
Write-Progress -Activity 'Reading group audit logs' -Completed
if ($missingGroupNames) {
	Write-Warning "$missingGroupNames event(s) have no group display name in the audit event or current Graph group."
}

$rows = @(
	foreach ($record in $records) {
		$event = $record.Event
		$actor = if ($event.initiatedBy.user) { $event.initiatedBy.user } else { $event.initiatedBy.app }
		$otherTargets = @(
			foreach ($target in $event.targetResources) {
				if ([string]$target.id -eq $record.GroupId) { continue }
				$parts = @($target.type, $target.displayName, $target.userPrincipalName, $target.id) |
					Where-Object { -not [string]::IsNullOrWhiteSpace([string]$_) }
				$parts -join ' | '
			}
		) -join '; '
		[pscustomobject]@{
			ActivityDateTimeUtc = Protect-CsvCell $event.activityDateTime
			GroupId = $record.GroupId
			GroupName = Protect-CsvCell $record.GroupName
			GroupNameSource = $record.GroupNameSource
			Activity = Protect-CsvCell $event.activityDisplayName
			Category = Protect-CsvCell $event.category
			OperationType = Protect-CsvCell $event.operationType
			Result = Protect-CsvCell $event.result
			ResultReason = Protect-CsvCell $event.resultReason
			InitiatedByName = Protect-CsvCell $actor.displayName
			InitiatedByUserPrincipalName = Protect-CsvCell $actor.userPrincipalName
			InitiatedById = Protect-CsvCell $actor.id
			InitiatedByAppId = Protect-CsvCell $actor.appId
			OtherTargets = Protect-CsvCell $otherTargets
			LoggedByService = Protect-CsvCell $event.loggedByService
			CorrelationId = Protect-CsvCell $event.correlationId
			AuditEventId = Protect-CsvCell $event.id
			TargetResourcesJson = Protect-CsvCell (ConvertTo-Json -InputObject @($event.targetResources) -Depth 30 -Compress)
			AdditionalDetailsJson = Protect-CsvCell (ConvertTo-Json -InputObject @($event.additionalDetails) -Depth 30 -Compress)
		}
	}
)
$report = [pscustomobject]@{
	TenantId = $context.TenantId
	StartDateUtc = $StartDate
	EndDateUtc = $EndDate
	GeneratedAtUtc = [datetime]::UtcNow.ToString('o')
	Scope = 'Directory audit events with a workbook group ID in targetResources; subject to retention and ingestion delays.'
	Groups = @($groups.ToArray())
	Records = @($records.ToArray())
}
$output = [IO.Path]::GetFullPath($OutputDirectory)
if (-not (Test-Path -LiteralPath $output)) { $null = New-Item -ItemType Directory -Path $output -Force }
$name = 'GroupAudit_{0}_{1}' -f [datetime]::UtcNow.ToString('yyyyMMddTHHmmss'), [guid]::NewGuid().ToString('N')
$csvPath = Join-Path $output "$name.csv"
$jsonPath = Join-Path $output "$name.json"
$htmlPath = Join-Path $output "$name.html"
if ($rows.Count) { $rows | Export-Csv -LiteralPath $csvPath -NoTypeInformation -Encoding UTF8 }
else {
	$header = '"ActivityDateTimeUtc","GroupId","GroupName","GroupNameSource","Activity","Category","OperationType","Result","ResultReason","InitiatedByName","InitiatedByUserPrincipalName","InitiatedById","InitiatedByAppId","OtherTargets","LoggedByService","CorrelationId","AuditEventId","TargetResourcesJson","AdditionalDetailsJson"'
	Set-Content -LiteralPath $csvPath -Value $header -Encoding UTF8
}
ConvertTo-Json -InputObject $report -Depth 50 | Set-Content -LiteralPath $jsonPath -Encoding UTF8
$summary = "UTC dates: $StartDate to $EndDate (inclusive). Groups: $($groups.Count). Events: $($records.Count). Only audit events identifying a group target are included; retention and ingestion delays apply. Current group names may not be historical."
$html = @(
	'<!DOCTYPE html><html><head><meta charset="utf-8"><title>Group audit logs</title>'
	'<style>body{font-family:Arial,sans-serif;margin:2em}table{border-collapse:collapse;width:100%}th,td{border:1px solid #ccc;padding:6px;text-align:left;vertical-align:top}th{background:#eee}</style></head><body>'
	'<h1>Group audit logs</h1>'
	"<p>$([Net.WebUtility]::HtmlEncode($summary))</p>"
	if ($rows.Count) {
		$rows | Select-Object ActivityDateTimeUtc,GroupId,GroupName,GroupNameSource,Activity,Result,InitiatedByName,InitiatedByUserPrincipalName,OtherTargets,AuditEventId |
			ConvertTo-Html -Fragment
	} else { '<p>No matching events were returned.</p>' }
	'</body></html>'
)
$html | Set-Content -LiteralPath $htmlPath -Encoding UTF8
Write-Host "Saved $($records.Count) group-event row(s) for $($groups.Count) group(s)."
Write-Host "CSV: $csvPath`nJSON: $jsonPath`nHTML: $htmlPath"
