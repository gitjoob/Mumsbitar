BeforeAll {
	Import-Module Microsoft.Graph.Authentication
	Import-Module ImportExcel -WarningAction SilentlyContinue
	$script:scriptPath = Join-Path $PSScriptRoot '../Export-GroupAuditLogs.ps1'
	$script:groupA = '11111111-1111-1111-1111-111111111111'
	$script:groupB = '22222222-2222-2222-2222-222222222222'
	function Invoke-Export {
		& $script:scriptPath -WorkbookPath $script:workbook -StartDate '2026-11-01' -EndDate '2026-11-30' -OutputDirectory $script:output
	}
}

Describe 'Group audit export' {
	BeforeEach {
		$script:workbook = Join-Path $TestDrive "$([guid]::NewGuid()).xlsx"
		$script:output = Join-Path $TestDrive ([guid]::NewGuid().ToString())
		@([pscustomobject]@{ GroupId = $script:groupA }, [pscustomobject]@{ GroupId = $script:groupB },
			[pscustomobject]@{ GroupId = $script:groupA }) |
			Export-Excel -Path $script:workbook -WorksheetName 'Application name'
		$script:fixture = @{ Empty = $false; BadPaging = $false; Fail = $false; Mismatch = $false; Paginate = $false }
		$fixture = $script:fixture
		Mock Get-MgContext { [pscustomobject]@{ TenantId = 'tenant'; Environment = 'Global' } }
		Mock Get-MgEnvironment { [pscustomobject]@{ GraphEndpoint = 'https://graph.microsoft.com' } }
		Mock Invoke-MgGraphRequest ({
			param($Method, $Uri, $OutputType)
			if ($Method -ne 'GET') { throw 'Unexpected write' }
			if ($fixture.Fail) { throw 'Graph error' }
			$decoded = [uri]::UnescapeDataString($Uri)
			if ($decoded -notmatch "targetResources/any\(t:t/id eq '([0-9a-f-]+)'\)") { throw 'Missing group filter' }
			$group = $Matches[1]
			if ($decoded -notmatch 'activityDateTime ge 2026-11-01T00:00:00.0000000Z' -or
				$decoded -notmatch 'activityDateTime le 2026-11-30T23:59:59.9999999Z') { throw 'Incorrect date filter' }
			if ($fixture.Empty) { return [pscustomobject]@{ value = @() } }
			if ($fixture.BadPaging) { return [pscustomobject]@{ value = @(); '@odata.nextLink' = 'https://other.invalid/page' } }
			if ($fixture.Mismatch) { $group = '33333333-3333-3333-3333-333333333333' }
			if ($fixture.Paginate -and $decoded -notmatch '&page=2') {
				return [pscustomobject]@{ value = @(); '@odata.nextLink' = "$Uri&page=2" }
			}
			$event = [pscustomobject]@{
				id = "event-$group"; activityDateTime = '2026-11-30T23:59:59Z'
				activityDisplayName = 'Add member to group'; category = 'GroupManagement'
				result = 'success'; initiatedBy = [pscustomobject]@{ user = [pscustomobject]@{ displayName = '<Admin>'; userPrincipalName = 'admin@example.com' } }
				targetResources = @([pscustomobject]@{ id = $group; displayName = '=GROUP'; type = 'Group'; modifiedProperties = @() },
					[pscustomobject]@{ id = 'member'; type = 'User'; userPrincipalName = 'user@example.com' })
				additionalDetails = @()
			}
			[pscustomobject]@{ value = @($event) }
		}.GetNewClosure())
	}

	It 'reads distinct workbook group IDs and exports complete events safely' {
		Invoke-Export
		Should -Invoke Invoke-MgGraphRequest -Times 2 -Exactly
		$csv = @(Import-Csv -LiteralPath (Get-ChildItem $script:output -Filter '*.csv').FullName)
		$csv.Count | Should -Be 2
		$csv[0].GroupName | Should -Be "'=GROUP"
		$csv[0].TargetResourcesJson | Should -Match 'user@example.com'
		$csv[0].OtherTargets | Should -Match 'user@example.com'
		$json = Get-Content -Raw -LiteralPath (Get-ChildItem $script:output -Filter '*.json').FullName | ConvertFrom-Json
		$json.Groups.Count | Should -Be 2
		$json.Records.Count | Should -Be 2
		$json.Records[0].Event.targetResources[1].userPrincipalName | Should -Be 'user@example.com'
		$html = Get-Content -Raw -LiteralPath (Get-ChildItem $script:output -Filter '*.html').FullName
		$html | Should -Match '&lt;Admin&gt;'
		$html | Should -Match 'user@example.com'
		$html | Should -Not -Match '<Admin>'
	}

	It 'exports an empty report for groups with no events' {
		$script:fixture.Empty = $true
		Invoke-Export
		$json = Get-Content -Raw -LiteralPath (Get-ChildItem $script:output -Filter '*.json').FullName | ConvertFrom-Json
		$json.Groups.Count | Should -Be 2
		$json.Records.Count | Should -Be 0
		@(Import-Csv -LiteralPath (Get-ChildItem $script:output -Filter '*.csv').FullName).Count | Should -Be 0
	}

	It 'follows Graph paging for each group' {
		$script:fixture.Paginate = $true
		Invoke-Export
		Should -Invoke Invoke-MgGraphRequest -Times 4 -Exactly
		$json = Get-Content -Raw -LiteralPath (Get-ChildItem $script:output -Filter '*.json').FullName | ConvertFrom-Json
		$json.Records.Count | Should -Be 2
	}

	It 'stops without reports when Graph fails, returns an unexpected target, or returns an unsafe next link' -TestCases @(
		@{ Flag = 'Fail' }, @{ Flag = 'Mismatch' }, @{ Flag = 'BadPaging' }
	) {
		param($Flag)
		$script:fixture[$Flag] = $true
		{ Invoke-Export } | Should -Throw
		Test-Path -LiteralPath $script:output | Should -BeFalse
	}

	It 'rejects invalid group IDs before making requests' {
		[pscustomobject]@{ GroupId = 'not-an-id' } | Export-Excel -Path $script:workbook -WorksheetName 'Application name' -ClearSheet
		{ Invoke-Export } | Should -Throw '*Invalid GroupId*'
		Should -Invoke Invoke-MgGraphRequest -Times 0
	}
}
