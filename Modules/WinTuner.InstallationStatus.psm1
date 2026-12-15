Set-StrictMode -Version Latest
Import-Module (Join-Path $PSScriptRoot 'WinTuner.Intune.psm1') -ErrorAction Stop

function Get-WinTunerInstallProperty {
    param([AllowNull()][object]$Object, [string]$Name)
    if ($null -eq $Object) { return $null }
    if ($Object -is [Collections.IDictionary]) { return $Object[$Name] }
    $property = $Object.PSObject.Properties[$Name]
    if ($property) { return $property.Value }
    return $null
}

function Assert-WinTunerInstallationTenant {
    param([guid]$TenantId, [scriptblock]$GetContext)
    $actual = [guid]::Empty
    $context = & $GetContext
    if ($TenantId -eq [guid]::Empty -or -not [guid]::TryParse([string](Get-WinTunerInstallProperty $context 'TenantId'), [ref]$actual) -or $actual -ne $TenantId) {
        throw 'Installation status requires the same verified tenant. Sign in again before reading reports.'
    }
}

function Get-WinTunerInstallationApps {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)][guid]$TenantId,
        [scriptblock]$GetContext = { Get-WinTunerGraphContext },
        [scriptblock]$GetApps,
        [scriptblock]$Request = { param($Uri) Invoke-WinTunerGraphRequest -Uri $Uri -Method GET }
    )
    Assert-WinTunerInstallationTenant -TenantId $TenantId -GetContext $GetContext
    if ($GetApps) {
        $apps = @(& $GetApps)
    } else {
        $apps = [Collections.Generic.List[object]]::new()
        $filter = "isof('microsoft.graph.win32LobApp') and (contains(notes,'[WinTuner|') or contains(notes,'[WingetIntune|'))"
        $next = 'https://graph.microsoft.com/beta/deviceAppManagement/mobileApps?$filter=' + [uri]::EscapeDataString($filter) + '&$top=100'
        $visited = [Collections.Generic.HashSet[string]]::new([StringComparer]::Ordinal)
        while ($next) {
            $uri = [uri]$next
            if (-not $uri.IsAbsoluteUri -or $uri.Scheme -ne 'https' -or $uri.Host -ne 'graph.microsoft.com' -or $uri.Port -ne 443 -or $uri.UserInfo -or $uri.AbsolutePath -ne '/beta/deviceAppManagement/mobileApps' -or -not $visited.Add($next)) { throw 'Invalid installation app-list pagination link.' }
            Assert-WinTunerInstallationTenant -TenantId $TenantId -GetContext $GetContext
            $page = & $Request $next
            Assert-WinTunerInstallationTenant -TenantId $TenantId -GetContext $GetContext
            $hasValue = if ($page -is [Collections.IDictionary]) { $page.Contains('value') } else { $null -ne $page -and $null -ne $page.PSObject.Properties['value'] }
            if (-not $hasValue) { throw 'Invalid installation app-list response.' }
            foreach ($row in @(Get-WinTunerInstallProperty $page 'value')) {
                if ($null -eq $row) { continue }
                $apps.Add([pscustomobject]@{ Name=(Get-WinTunerInstallProperty $row 'displayName'); CurrentVersion=(Get-WinTunerInstallProperty $row 'displayVersion'); GraphId=(Get-WinTunerInstallProperty $row 'id') })
            }
            $next = [string](Get-WinTunerInstallProperty $page '@odata.nextLink')
        }
    }
    Assert-WinTunerInstallationTenant -TenantId $TenantId -GetContext $GetContext
    $result = [Collections.Generic.List[object]]::new()
    $seen = [Collections.Generic.HashSet[guid]]::new()
    $skipped = 0
    foreach ($app in $apps) {
        $id = [guid]::Empty
        $name = [string](Get-WinTunerInstallProperty $app 'Name')
        if (-not [guid]::TryParse([string](Get-WinTunerInstallProperty $app 'GraphId'), [ref]$id) -or $id -eq [guid]::Empty -or [string]::IsNullOrWhiteSpace($name)) { $skipped++; continue }
        if (-not $seen.Add($id)) { continue }
        $version = [string](Get-WinTunerInstallProperty $app 'CurrentVersion')
        $result.Add([pscustomobject]@{
            Name = $name; Version = $version; GraphId = $id.ToString('D')
            Label = "$name | $version | $id"
        })
    }
    [pscustomobject]@{ TenantId = $TenantId.ToString('D'); Apps = @($result.ToArray() | Sort-Object Name,Version,GraphId); SkippedCount = $skipped }
}

function Get-WinTunerInstallationSummary {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)][guid]$TenantId,
        [Parameter(Mandatory)][guid]$GraphId,
        [scriptblock]$GetContext = { Get-WinTunerGraphContext },
        [scriptblock]$Request = { param($Id) Invoke-WinTunerAppStatusReport -GraphId $Id }
    )
    if ($GraphId -eq [guid]::Empty) { throw 'An exact Intune application ID is required.' }
    Assert-WinTunerInstallationTenant -TenantId $TenantId -GetContext $GetContext
    # Microsoft replaced mobileApps/{id}/installSummary with this report action.
    $response = & $Request $GraphId.ToString('D')
    Assert-WinTunerInstallationTenant -TenantId $TenantId -GetContext $GetContext
    $unavailable = [pscustomobject]@{ Succeeded = $false; TenantId = $TenantId.ToString('D'); GraphId = $GraphId.ToString('D'); RetrievedAtUtc = ''; Counts = $null; Message = 'Intune has not supplied a complete, valid installation report. Counts are unavailable; refresh later.' }
    try {
        if ($response -is [byte[]] -or ($response -is [object[]] -and $response.Count -gt 0 -and @($response | Where-Object { $_ -isnot [byte] }).Count -eq 0)) { $response = [Text.Encoding]::UTF8.GetString([byte[]]$response) }
        if ($response -is [string]) { $response = $response | ConvertFrom-Json -AsHashtable -ErrorAction Stop }
        elseif ($null -ne $response -and $response -isnot [Collections.IDictionary]) { $response = $response | ConvertTo-Json -Depth 12 | ConvertFrom-Json -AsHashtable -ErrorAction Stop }
    } catch { return $unavailable }
    if ($null -eq $response -or $response -isnot [Collections.IDictionary]) { return $unavailable }
    foreach ($key in @('Schema','Values','TotalRowCount')) { if (-not $response.Contains($key)) { return $unavailable } }
    if ([string]$response['TotalRowCount'] -ne '1' -or @($response['Values']).Count -ne 1) { return $unavailable }
    $schema = @($response['Schema'])
    $row = @($response['Values'][0])
    if ($row.Count -ne $schema.Count) { return $unavailable }
    $columns = @{}
    for ($index = 0; $index -lt $schema.Count; $index++) {
        $column = [string](Get-WinTunerInstallProperty $schema[$index] 'Column')
        if ([string]::IsNullOrWhiteSpace($column) -or $columns.ContainsKey($column)) { return $unavailable }
        $columns[$column] = $index
    }
    $reportedApp = [guid]::Empty
    if (-not $columns.ContainsKey('ApplicationId') -or -not [guid]::TryParse([string]$row[$columns.ApplicationId],[ref]$reportedApp) -or $reportedApp -ne $GraphId) { throw [InvalidOperationException]::new('InstallationReportAppMismatch') }
    $counts = [ordered]@{}
    foreach ($field in @('installedDeviceCount','pendingInstallDeviceCount','failedDeviceCount','notInstalledDeviceCount','notApplicableDeviceCount')) {
        if (-not $columns.ContainsKey($field)) { return $unavailable }
        $value = $row[$columns[$field]]
        $count = 0L
        if ($null -eq $value -or $value -is [bool] -or -not [long]::TryParse([string]$value,[Globalization.NumberStyles]::None,[Globalization.CultureInfo]::InvariantCulture,[ref]$count) -or $count -lt 0) { return $unavailable }
        $counts[$field] = $count
    }
    [pscustomobject]@{
        Succeeded = $true; TenantId = $TenantId.ToString('D'); GraphId = $GraphId.ToString('D')
        RetrievedAtUtc = [datetimeoffset]::UtcNow.ToString('o'); Counts = [pscustomobject]$counts
        Message = 'Device counts reported by Intune. Reports can lag behind uploads and device check-ins; zero counts do not confirm rollout completion.'
    }
}

function Get-WinTunerInstallationFailure {
    param([Parameter(Mandatory)][Management.Automation.ErrorRecord]$ErrorRecord, [ValidateSet('Authentication','Apps','Report')][string]$Stage='Report')
    $status = 0
    $exception = $ErrorRecord.Exception
    $tenantMismatch = $false
    $appMismatch = $false
    $type = $exception.GetType().Name
    while ($exception) {
        if ($exception.Message -eq 'Installation status requires the same verified tenant. Sign in again before reading reports.') { $tenantMismatch=$true }
        if ($exception.Message -eq 'InstallationReportAppMismatch') { $appMismatch=$true }
        try { $status = [int]$exception.Response.StatusCode } catch {}
        if (-not $status) { try { $status = [int]$exception.StatusCode } catch {} }
        if ($status) { break }
        $exception = $exception.InnerException
    }
    if (-not $status -and $ErrorRecord.Exception.Message -match '(?<!\d)([45]\d\d)(?!\d)') { $status = [int]$Matches[1] }
    $graphCode=''
    try {
        $details=$ErrorRecord.ErrorDetails.Message | ConvertFrom-Json -ErrorAction Stop
        $candidate=[string]$details.error.code
        if ($candidate -in @('BadRequest','UnknownError','Forbidden','Authorization_RequestDenied','InvalidAuthenticationToken','TooManyRequests','ServiceUnavailable','InternalServerError','Request_ResourceNotFound')) { $graphCode=$candidate }
    } catch {}
    $category=if($tenantMismatch){'TenantChanged'}elseif($appMismatch){'ReportAppMismatch'}elseif($Stage -eq 'Authentication'){'SessionInvalid'}elseif($status){'HttpError'}else{'LocalQueryError'}
    $message = if ($tenantMismatch) { 'The verified tenant changed. Close this view and sign in again.' }
    elseif ($appMismatch) { 'The report returned a different app ID. Counts were discarded.' }
    elseif ($Stage -eq 'Authentication') { 'The sign-in context is no longer valid. Close this view and sign in again.' }
    else { switch ($status) {
        401 { 'Authentication is no longer valid. Close this view and sign in again.' }
        403 { 'Installation report access denied (HTTP 403). Verify DeviceManagementApps.Read.All or DeviceManagementApps.ReadWrite.All and tenant access.' }
        404 { 'The app or report is unavailable (HTTP 404). Reload the app list; a newly uploaded app may need time to appear.' }
        429 { 'The service is rate limiting requests (HTTP 429). Wait before refreshing again.' }
        400 { 'The reporting service rejected the query (HTTP 400). The query or report format needs checking.' }
        default { if ($status) { "The reporting service failed (HTTP $status). Try again later." } else { 'The installation query failed locally. See the diagnostic category in the log.' } }
    } }
    # Only fixed categories, HTTP numbers and framework type names; never raw service text.
    if ($type -notmatch '^[A-Za-z0-9_]{1,80}$') { $type='Exception' }
    [pscustomobject]@{ Message=$message; StatusCode=$status; Category=$category; ExceptionType=$type; GraphCode=$graphCode; Stage=$Stage }
}

function Get-WinTunerInstallationErrorMessage {
    param([Parameter(Mandatory)][Management.Automation.ErrorRecord]$ErrorRecord)
    (Get-WinTunerInstallationFailure -ErrorRecord $ErrorRecord).Message
}

Export-ModuleMember -Function Get-WinTunerInstallationApps, Get-WinTunerInstallationSummary, Get-WinTunerInstallationErrorMessage, Get-WinTunerInstallationFailure
