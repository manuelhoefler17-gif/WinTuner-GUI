BeforeAll {
    $script:root=Split-Path $PSScriptRoot -Parent
    Import-Module (Join-Path $root 'Modules\WinTuner.InstallationStatus.psm1') -Force
    $script:tenant='11111111-1111-1111-1111-111111111111'
    $script:appId='22222222-2222-2222-2222-222222222222'
    $script:otherTenant='33333333-3333-3333-3333-333333333333'
    $script:context={ [pscustomobject]@{TenantId='11111111-1111-1111-1111-111111111111'} }
    function New-TestInstallCounts {
        @{ installedDeviceCount=5; pendingInstallDeviceCount=2; failedDeviceCount=1; notInstalledDeviceCount=3; notApplicableDeviceCount=4 }
    }
    function New-TestInstallReport {
        param($Counts, [string]$Id=$script:appId)
        $fields=@('ApplicationId','InstalledDeviceCount','PendingInstallDeviceCount','FailedDeviceCount','NotInstalledDeviceCount','NotApplicableDeviceCount')
        $row=@($Id)
        foreach($field in $fields[1..5]) { $row += $Counts[$field] }
        @{ TotalRowCount=1; Schema=@($fields | ForEach-Object { @{Column=$_;PropertyType='Int64'} }); Values=@(,$row) }
    }
}

Describe 'Tenant-bound read-only installation reports' {
    It 'reads exactly the selected app and preserves distinct device states across JSON' {
        $calls=[Collections.Generic.List[string]]::new()
        $report=New-TestInstallReport -Counts (New-TestInstallCounts)
        $result=Get-WinTunerInstallationSummary -TenantId $tenant -GraphId $appId -GetContext $context -Request {
            param($id) $calls.Add($id); $report
        }.GetNewClosure()
        $result.Succeeded | Should -BeTrue
        $result.GraphId | Should -Be $appId
        $result.TenantId | Should -Be $tenant
        $calls.Count | Should -Be 1
        $calls[0] | Should -Be $appId
        $copy=$result | ConvertTo-Json -Depth 5 | ConvertFrom-Json
        $copy.Counts.installedDeviceCount | Should -Be 5
        $copy.Counts.pendingInstallDeviceCount | Should -Be 2
        $copy.Counts.failedDeviceCount | Should -Be 1
        $copy.Counts.notInstalledDeviceCount | Should -Be 3
        $copy.Counts.notApplicableDeviceCount | Should -Be 4
        [datetimeoffset]$copy.RetrievedAtUtc | Should -BeLessOrEqual ([datetimeoffset]::UtcNow)
    }
    It 'accepts a UTF8 report stream with real zero counts without claiming completion' {
        $report=New-TestInstallReport -Counts @{installedDeviceCount=0;pendingInstallDeviceCount=0;failedDeviceCount=0;notInstalledDeviceCount=0;notApplicableDeviceCount=0}
        $bytes=[Text.Encoding]::UTF8.GetBytes(($report | ConvertTo-Json -Depth 8 -Compress))
        $result=Get-WinTunerInstallationSummary -TenantId $tenant -GraphId $appId -GetContext $context -Request { $bytes }.GetNewClosure()
        $result.Succeeded | Should -BeTrue
        $result.Counts.installedDeviceCount | Should -Be 0
        $result.Message | Should -Match 'do not confirm rollout completion'
    }
    It 'does not replace missing or malformed counters with zero' -ForEach @(@{Bad=$null},@{Bad=-1},@{Bad=1.5},@{Bad=$true},@{Bad='not-a-number'},@{Bad='9223372036854775808'}) {
        $counts=New-TestInstallCounts
        $counts.pendingInstallDeviceCount=$Bad
        $report=New-TestInstallReport -Counts $counts
        $result=Get-WinTunerInstallationSummary -TenantId $tenant -GraphId $appId -GetContext $context -Request {$report}.GetNewClosure()
        $result.Succeeded | Should -BeFalse
        $result.Counts | Should -BeNullOrEmpty
        $result.RetrievedAtUtc | Should -Be ''
    }
    It 'blocks a different or absent tenant before any request and discards a mid-request tenant change' {
        $state=@{Calls=0; Tenant=$otherTenant}
        $getContext={ [pscustomobject]@{TenantId=$state.Tenant} }.GetNewClosure()
        $counts=New-TestInstallCounts
        $request={ $state.Calls++; $counts }.GetNewClosure()
        { Get-WinTunerInstallationSummary -TenantId $tenant -GraphId $appId -GetContext $getContext -Request $request } | Should -Throw '*same verified tenant*'
        $state.Calls | Should -Be 0
        { Get-WinTunerInstallationSummary -TenantId $tenant -GraphId $appId -GetContext {$null} -Request $request } | Should -Throw
        $state.Tenant=$tenant
        $request={ $state.Calls++; $state.Tenant=$otherTenant; $counts }.GetNewClosure()
        { Get-WinTunerInstallationSummary -TenantId $tenant -GraphId $appId -GetContext $getContext -Request $request } | Should -Throw '*same verified tenant*'
        $state.Calls | Should -Be 1
    }
    It 'rejects empty IDs without requests' {
        { Get-WinTunerInstallationSummary -TenantId $tenant -GraphId ([guid]::Empty) -GetContext $context -Request {throw 'Must not request'} } | Should -Throw '*exact Intune application ID*'
    }
    It 'treats an empty or ambiguous report as unavailable instead of choosing an app or showing zeros' -ForEach @(@{Rows=0},@{Rows=2}) {
        $report=New-TestInstallReport -Counts (New-TestInstallCounts)
        $report.TotalRowCount=$Rows
        $report.Values=if($Rows -eq 0){@()}else{@($report.Values[0],$report.Values[0])}
        $result=Get-WinTunerInstallationSummary -TenantId $tenant -GraphId $appId -GetContext $context -Request {$report}.GetNewClosure()
        $result.Succeeded | Should -BeFalse
        $result.Counts | Should -BeNullOrEmpty
    }
    It 'rejects duplicate schema columns and a report for another application' {
        $report=New-TestInstallReport -Counts (New-TestInstallCounts)
        $report.Schema += @{Column='InstalledDeviceCount'}
        $report.Values[0] += 99
        $result=Get-WinTunerInstallationSummary -TenantId $tenant -GraphId $appId -GetContext $context -Request {$report}.GetNewClosure()
        $result.Succeeded | Should -BeFalse
        $report=New-TestInstallReport -Counts (New-TestInstallCounts) -Id '44444444-4444-4444-4444-444444444444'
        $request={$report}.GetNewClosure()
        { Get-WinTunerInstallationSummary -TenantId $tenant -GraphId $appId -GetContext $context -Request $request } | Should -Throw '*InstallationReportAppMismatch*'
    }
    It 'accepts the Int64 counters used by the report API' {
        $counts=New-TestInstallCounts
        $counts.installedDeviceCount=2147483648L
        $report=New-TestInstallReport -Counts $counts
        $result=Get-WinTunerInstallationSummary -TenantId $tenant -GraphId $appId -GetContext $context -Request {$report}.GetNewClosure()
        $result.Succeeded | Should -BeTrue
        $result.Counts.installedDeviceCount | Should -Be 2147483648L
    }
    It 'classifies HTTP 400 without claiming a tenant switch or exposing service text' {
        $exception=[Net.Http.HttpRequestException]::new('private-token-and-url',$null,[Net.HttpStatusCode]::BadRequest)
        $record=[Management.Automation.ErrorRecord]::new($exception,'Failed','NotSpecified',$null)
        $record.ErrorDetails=[Management.Automation.ErrorDetails]::new('{"error":{"code":"BadRequest","message":"secret-service-body"}}')
        $failure=Get-WinTunerInstallationFailure -ErrorRecord $record -Stage Report
        $failure.StatusCode | Should -Be 400
        $failure.GraphCode | Should -Be 'BadRequest'
        $failure.Message | Should -Not -Match 'tenant changed'
        ($failure | ConvertTo-Json) | Should -Not -Match 'private-token|secret-service-body'
    }
    It 'loads current managed apps without Winget queries and keeps exact duplicate-name IDs' {
        $calls=@{Count=0}
        $apps=@(
            @{Name='App'; CurrentVersion='1.0'; GraphId=$appId},
            @{Name='App'; CurrentVersion='2.0'; GraphId='44444444-4444-4444-4444-444444444444'},
            @{Name='Duplicate'; CurrentVersion='1.0'; GraphId=$appId},
            @{Name='Broken'; GraphId='invalid'}
        )
        $result=Get-WinTunerInstallationApps -TenantId $tenant -GetContext $context -GetApps {$calls.Count++; $apps}.GetNewClosure()
        $calls.Count | Should -Be 1
        $result.Apps.Count | Should -Be 2
        $result.SkippedCount | Should -Be 1
        $result.Apps[0].Label | Should -Match $appId
        $result.Apps[1].Version | Should -Be '2.0'
    }
    It 'discards an app list if its tenant changes while loading' {
        $state=@{Tenant=$tenant}
        $getContext={ [pscustomobject]@{TenantId=$state.Tenant} }.GetNewClosure()
        $getApps={ $state.Tenant=$otherTenant; @() }.GetNewClosure()
        { Get-WinTunerInstallationApps -TenantId $tenant -GetContext $getContext -GetApps $getApps } | Should -Throw '*same verified tenant*'
    }
    It 'loads paged managed apps through the verified Graph connection and handles an empty inventory' {
        $calls=[Collections.Generic.List[string]]::new()
        $next='https://graph.microsoft.com/beta/deviceAppManagement/mobileApps?$skiptoken=fixture'
        $fixtureAppId=$appId
        $request={
            param($uri)
            $calls.Add($uri)
            if ($calls.Count -eq 1) { return @{value=@(@{id=$fixtureAppId;displayName='App';displayVersion='2.0'}); '@odata.nextLink'=$next} }
            @{value=@()}
        }.GetNewClosure()
        $result=Get-WinTunerInstallationApps -TenantId $tenant -GetContext $context -Request $request
        $result.Apps.Count | Should -Be 1
        $calls.Count | Should -Be 2
        [uri]::UnescapeDataString($calls[0]) | Should -Match '\[WinTuner\|'
        $empty=Get-WinTunerInstallationApps -TenantId $tenant -GetContext $context -Request { @{value=@()} }
        $empty.Apps.Count | Should -Be 0
        $empty.SkippedCount | Should -Be 0
    }
    It 'rejects external and cyclic pagination before sending another request' -ForEach @(@{External=$true},@{External=$false}) {
        $calls=@{Count=0}
        $request={
            param($uri)
            $calls.Count++
            @{value=@(); '@odata.nextLink'=$(if($External){'https://outside.example/report'}else{$uri})}
        }.GetNewClosure()
        { Get-WinTunerInstallationApps -TenantId $tenant -GetContext $context -Request $request } | Should -Throw '*pagination link*'
        $calls.Count | Should -Be 1
    }
    It 'sanitizes report errors while identifying HTTP failure categories' -ForEach @(@{Code=401},@{Code=403},@{Code=404},@{Code=429},@{Code=500}) {
        $exception=[Net.Http.HttpRequestException]::new('private-response-with-token', $null, [Net.HttpStatusCode]$Code)
        $errorRecord=[Management.Automation.ErrorRecord]::new($exception,'ReportFailed','NotSpecified',$null)
        $message=Get-WinTunerInstallationErrorMessage -ErrorRecord $errorRecord
        $message | Should -Not -Match 'private-response-with-token'
        $message | Should -Not -BeNullOrEmpty
        if($Code -in @(403,404,429)) { $message | Should -Match ([string]$Code) }
    }
}

Describe 'Read-only report POST guard' {
    It 'does not permit arbitrary POST writes or broad report bodies' {
        InModuleScope WinTuner.Intune {
            { Invoke-WinTunerDelegatedGraphRequest -Uri 'https://graph.microsoft.com/v1.0/deviceAppManagement/mobileApps' -Method POST -Body '{}' } | Should -Throw '*read-only POST*'
            { Invoke-WinTunerDelegatedGraphRequest -Uri 'https://graph.microsoft.com/beta/deviceManagement/reports/getAppStatusOverviewReport' -Method POST -Body '{"filter":""}' } | Should -Throw '*exact application-ID filter*'
            { Invoke-WinTunerGraphRequest -Uri 'https://graph.microsoft.com/v1.0/deviceAppManagement/mobileApps' -Method POST } | Should -Throw
        }
    }
}

Describe 'Actual installation-report worker' {
    BeforeAll {
        $tokens=$null; $errors=$null
        $ast=[Management.Automation.Language.Parser]::ParseFile((Join-Path $root 'WinTuner_GUI.ps1'),[ref]$tokens,[ref]$errors)
        $function=$ast.Find({param($n) $n -is [Management.Automation.Language.FunctionDefinitionAst] -and $n.Name -eq 'Show-WinTunerInstallationStatus'},$true)
        $assignment=$function.Find({param($n) $n -is [Management.Automation.Language.AssignmentStatementAst] -and $n.Left.Extent.Text -eq '$worker'},$true)
        $script:worker=$assignment.Right.Find({param($n) $n -is [Management.Automation.Language.StringConstantExpressionAst]},$true).Value
        function Invoke-InstallWorkerFixture {
            param([string]$Mode='Interactive',[string]$Operation='Summary',[string]$ActualTenant=$tenant,[switch]$Forbidden)
            $runner=[powershell]::Create()
            $fixture=@'
param($Root,$Worker,$Mode,$Operation,$Tenant,$ActualTenant,$AppId,$Forbidden)
$ErrorActionPreference='Stop'
$global:fixture=@{Calls=0; Forbidden=$Forbidden; Context=[pscustomobject]@{Account='admin@example.com'; TenantId=$ActualTenant; ClientId='55555555-5555-5555-5555-555555555555'; AuthType=$(if($Mode -eq 'Interactive'){'Delegated'}else{'AppOnly'})}}
function Import-Module { [CmdletBinding()] param($Name,[switch]$Force) if($Name -ne 'WinTuner') { Microsoft.PowerShell.Core\Import-Module $Name -Force -Global } }
function Get-MgContext { $global:fixture.Context }
function Get-WtToken { [CmdletBinding()] param([switch]$ShowToken,[switch]$DecodeToken) 'fixture-token' }
function Invoke-RestMethod {
    [CmdletBinding()] param($Uri,$Method,$Headers,$MaximumRedirection,$Body,$ContentType)
    $global:fixture.Calls++
    if($Method -eq 'POST') {
        if([string]$Uri -ne 'https://graph.microsoft.com/beta/deviceManagement/reports/getAppStatusOverviewReport') { throw 'Unexpected write' }
        if(($Body | ConvertFrom-Json).filter -ne "(ApplicationId eq '$AppId')") { throw 'Missing exact app filter' }
    } elseif($Method -ne 'GET') { throw 'Unexpected write' }
    if($global:fixture.Forbidden) { throw [Net.Http.HttpRequestException]::new('private-service-error',$null,[Net.HttpStatusCode]::Forbidden) }
    if($Method -eq 'GET') { return @{value=@(@{id=$AppId;displayName='App';displayVersion='2.0'})} }
    # Report columns may arrive in a different order, and the response is a UTF8 stream.
    $report=@{TotalRowCount=1;Schema=@(@{Column='ApplicationId'},@{Column='FailedDeviceCount'},@{Column='InstalledDeviceCount'},@{Column='NotApplicableDeviceCount'},@{Column='PendingInstallDeviceCount'},@{Column='NotInstalledDeviceCount'});Values=@(,@($AppId,0,2,0,1,4))}
    $report | ConvertTo-Json -Depth 8 -Compress
}
function Invoke-MgGraphRequest {
    [CmdletBinding()] param($Uri,$Method,$Body,$ContentType,$OutputType)
    $result=Invoke-RestMethod -Uri $Uri -Method $Method -Body $Body
    if($OutputType -eq 'HttpResponseMessage') {
        $response=[Net.Http.HttpResponseMessage]::new([Net.HttpStatusCode]::OK)
        $response.Content=[Net.Http.ByteArrayContent]::new([Text.Encoding]::UTF8.GetBytes($result))
        return $response
    }
    $result
}
try {
    if($Mode -eq 'Interactive') { [AppDomain]::CurrentDomain.SetData('WinTuner.GUI.DelegatedGraphContext',$global:fixture.Context) }
    $output=@(& ([scriptblock]::Create($Worker)) $Root $Operation $Tenant $Mode 'admin@example.com' $global:fixture.Context.ClientId $AppId)
    [pscustomobject]@{Calls=$global:fixture.Calls; Result=([string]$output[-1] | ConvertFrom-Json)} | ConvertTo-Json -Depth 10 -Compress
} finally { [AppDomain]::CurrentDomain.SetData('WinTuner.GUI.DelegatedGraphContext',$null) }
'@
            try {
                $null=$runner.AddScript($fixture).AddArgument($root).AddArgument($worker).AddArgument($Mode).AddArgument($Operation).AddArgument($tenant).AddArgument($ActualTenant).AddArgument($appId).AddArgument([bool]$Forbidden)
                $output=@($runner.Invoke())
                if($output.Count -eq 0) { throw 'Worker returned no result' }
                [string]$output[-1] | ConvertFrom-Json
            } finally { $runner.Dispose() }
        }
    }
    It 'reads the report with the existing interactive, secret and certificate contexts' -ForEach @(@{Mode='Interactive'},@{Mode='ClientSecret'},@{Mode='Certificate'}) {
        $result=Invoke-InstallWorkerFixture -Mode $Mode
        $result.Result.Succeeded | Should -BeTrue
        $result.Result.Data.Counts.installedDeviceCount | Should -Be 2
        $result.Calls | Should -Be 1
    }
    It 'loads app choices and never reads counts for every app automatically' {
        $result=Invoke-InstallWorkerFixture -Operation Apps
        $result.Result.Succeeded | Should -BeTrue
        @($result.Result.Data.Apps).Count | Should -Be 1
        $result.Calls | Should -Be 1
    }
    It 'rejects a changed tenant without issuing a request' {
        $result=Invoke-InstallWorkerFixture -ActualTenant $otherTenant
        $result.Result.Succeeded | Should -BeFalse
        $result.Calls | Should -Be 0
    }
    It 'returns a sanitized access-denied result instead of fake zero counts' {
        $result=Invoke-InstallWorkerFixture -Forbidden
        $result.Result.Succeeded | Should -BeFalse
        $result.Result.Data | Should -BeNullOrEmpty
        $result.Result.Message | Should -Match '403'
        $result.Result.Message | Should -Not -Match 'private-service-error'
    }
}
