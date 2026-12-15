BeforeAll {
    Import-Module (Join-Path $PSScriptRoot '..\Modules\WinTuner.PackageList.psm1') -Force
}

Describe 'Package list import' {
    It 'accepts the real Notepad++ package ID including plus signs in TXT and CSV' {
        foreach($extension in 'txt','csv') {
            $path=Join-Path $TestDrive "notepad.$extension"
            $content=if($extension -eq 'csv'){"PackageId`r`nNotepad++.Notepad++"}else{'Notepad++.Notepad++'}
            [IO.File]::WriteAllText($path,$content)
            (Import-WinTunerPackageList $path).PackageIds | Should -Be @('Notepad++.Notepad++')
        }
    }
    It 'reads TXT with blank lines and comments and merges case-insensitive duplicates' {
        $path=Join-Path $TestDrive 'packages.txt'
        "# Packages`n7zip.7zip`n`nMicrosoft.PowerToys`n7ZIP.7ZIP"|Set-Content -LiteralPath $path
        $result=Import-WinTunerPackageList $path
        $result.PackageIds | Should -Be @('7zip.7zip','Microsoft.PowerToys')
        $result.DuplicateCount | Should -Be 1
    }

    It 'reads a CSV PackageId column with <Delimiter> delimiters' -ForEach @(@{Delimiter=','},@{Delimiter=';'}) {
        $path=Join-Path $TestDrive 'packages.csv'
        @([pscustomobject]@{PackageId='7zip.7zip';Comment='ignored'},[pscustomobject]@{PackageId='Microsoft.PowerToys';Comment='other'}) | Export-Csv -LiteralPath $path -Delimiter $Delimiter -NoTypeInformation
        (Import-WinTunerPackageList $path).PackageIds | Should -Be @('7zip.7zip','Microsoft.PowerToys')
    }

    It 'rejects malformed or executable-looking IDs as data' -ForEach @(
        @{Id='../escape'},@{Id='Vendor.App;Get-Process'},@{Id='https://example.com'},@{Id='Vendor..App'},@{Id='CON.App'}
    ) {
        $path=Join-Path $TestDrive 'bad.txt'
        $Id|Set-Content -LiteralPath $path
        {Import-WinTunerPackageList $path}|Should -Throw '*Invalid PackageId*'
    }

    It 'rejects empty lists, missing CSV headers and more than 500 rows' {
        $empty=Join-Path $TestDrive 'empty.txt'
        ''|Set-Content -LiteralPath $empty
        {Import-WinTunerPackageList $empty}|Should -Throw '*between 1 and 500*'
        $csv=Join-Path $TestDrive 'wrong.csv'
        "Other`n7zip.7zip"|Set-Content -LiteralPath $csv
        {Import-WinTunerPackageList $csv}|Should -Throw '*PackageId column*'
        $many=Join-Path $TestDrive 'many.txt'
        (1..501|ForEach-Object {"Vendor.App$_"})|Set-Content -LiteralPath $many
        {Import-WinTunerPackageList $many}|Should -Throw '*between 1 and 500*'
    }
}

Describe 'Reviewed package list operations' {
    BeforeEach {
        $script:listState=@{Built=[Collections.Generic.List[string]]::new();Uploads=[Collections.Generic.List[string]]::new()}
        Mock Resolve-WinTunerListPackage -ModuleName WinTuner.PackageList {
            param($PackageId)
            [pscustomobject]@{PackageId=$PackageId;Name=$PackageId;Version='2.0';Status='Ready';Message=''}
        }
        Mock Test-WinTunerPackageArtifact -ModuleName WinTuner.PackageList {
            param($RootPackageFolder,$PackageId,$Version)
            [pscustomobject]@{IsValid=$script:listState.Built.Contains($PackageId);Reason='Expected artifact missing.'}
        }
        Mock Invoke-WinTunerPackageBuild -ModuleName WinTuner.PackageList {
            param($PackageId,$DesiredVersion)
            $script:listState.Built.Add($PackageId)
            [pscustomobject]@{Succeeded=$true;EffectiveVersion=$DesiredVersion}
        }
        Mock Invoke-WinTunerPackageUpload -ModuleName WinTuner.PackageList {
            param($PackageId)
            $script:listState.Uploads.Add($PackageId)
            [pscustomobject]@{Succeeded=$true}
        }
        Mock Get-WinTunerGraphContext -ModuleName WinTuner.PackageList { [pscustomobject]@{TenantId='aaaaaaaa-aaaa-aaaa-aaaa-aaaaaaaaaaaa'} }
        $script:plan=New-WinTunerPackageListPlan -PackageIds @('Vendor.First','Vendor.Second') -RootPackageFolder $TestDrive
    }

    It 'packages without tenant access or uploads and freezes reviewed versions' {
        $result=Invoke-WinTunerPackageList -Plan $script:plan
        $result.SuccessCount | Should -Be 2
        $result.Results.Status | Should -Be @('Packaged','Packaged')
        Should -Invoke Invoke-WinTunerPackageUpload -ModuleName WinTuner.PackageList -Times 0
        Should -Invoke Get-WinTunerGraphContext -ModuleName WinTuner.PackageList -Times 0
        Should -Invoke Invoke-WinTunerPackageBuild -ModuleName WinTuner.PackageList -Times 2 -Exactly -ParameterFilter {$DesiredVersion -eq '2.0' -and $Mode -eq 'RetrySame'}
    }

    It 'uploads each validated package once to the reviewed tenant' {
        $script:plan.Upload=$true
        $script:plan.TenantId='aaaaaaaa-aaaa-aaaa-aaaa-aaaaaaaaaaaa'
        $result=Invoke-WinTunerPackageList -Plan $script:plan
        $result.Results.Status | Should -Be @('Uploaded','Uploaded')
        $script:listState.Uploads | Should -Be @('Vendor.First','Vendor.Second')
    }

    It 'reports the real upload stage and safe HTTP/type fields without logging response bodies' {
        $script:plan.Upload=$true
        $script:plan.TenantId='aaaaaaaa-aaaa-aaaa-aaaa-aaaaaaaaaaaa'
        Mock Invoke-WinTunerPackageUpload -ModuleName WinTuner.PackageList {
            [pscustomobject]@{Succeeded=$false;ReasonCode='DeploymentFailed';ErrorType='System.Net.Http.HttpRequestException';StatusCode=403;ErrorMessage='private-response-body-and-token'}
        }
        $result=Invoke-WinTunerPackageList -Plan $script:plan
        $result.Results[0].Status | Should -Be 'DeploymentFailed'
        $result.Results[0].Message | Should -Match 'HTTP 403'
        $result.Results[0].Message | Should -Match 'HttpRequestException'
        $result.Results[0].Message | Should -Not -Match 'private-response|token'
    }

    It 'reuses artifacts only when centralized validation succeeds' {
        $script:listState.Built.Add('Vendor.First')
        $result=Invoke-WinTunerPackageList -Plan $script:plan
        $result.Results[0].Message | Should -Match 'Reused'
        Should -Invoke Invoke-WinTunerPackageBuild -ModuleName WinTuner.PackageList -Times 1 -Exactly
    }

    It 'blocks upload after a hash mismatch and continues with later packages' {
        $script:plan.Upload=$true
        $script:plan.TenantId='aaaaaaaa-aaaa-aaaa-aaaa-aaaaaaaaaaaa'
        Mock Invoke-WinTunerPackageBuild -ModuleName WinTuner.PackageList {
            param($PackageId,$DesiredVersion)
            if($PackageId -eq 'Vendor.First'){return [pscustomobject]@{Succeeded=$false;ErrorMessage='Hash mismatch with raw-body-secret'}}
            $script:listState.Built.Add($PackageId)
            [pscustomobject]@{Succeeded=$true;EffectiveVersion=$DesiredVersion}
        }
        $result=Invoke-WinTunerPackageList -Plan $script:plan
        $result.FailureCount | Should -Be 1
        $result.SuccessCount | Should -Be 1
        $result.Results[0].Message | Should -Match 'SHA256'
        $result.Results[0].Message | Should -Not -Match 'raw-body-secret'
        $script:listState.Uploads | Should -Be @('Vendor.Second')
    }

    It 'blocks uploads if exact post-build artifact validation fails' {
        $script:plan.Upload=$true
        $script:plan.TenantId='aaaaaaaa-aaaa-aaaa-aaaa-aaaaaaaaaaaa'
        Mock Test-WinTunerPackageArtifact -ModuleName WinTuner.PackageList { [pscustomobject]@{IsValid=$false;Reason='Missing exact artifact'} }
        (Invoke-WinTunerPackageList -Plan $script:plan).FailureCount | Should -Be 2
        Should -Invoke Invoke-WinTunerPackageUpload -ModuleName WinTuner.PackageList -Times 0
    }

    It 'blocks execution before builds when the tenant changed' {
        $script:plan.Upload=$true
        $script:plan.TenantId='bbbbbbbb-bbbb-bbbb-bbbb-bbbbbbbbbbbb'
        {Invoke-WinTunerPackageList -Plan $script:plan}|Should -Throw '*tenant changed*'
        Should -Invoke Invoke-WinTunerPackageBuild -ModuleName WinTuner.PackageList -Times 0
    }

    It 'checks the tenant again after package creation and before upload' {
        $script:plan.Upload=$true
        $script:plan.TenantId='aaaaaaaa-aaaa-aaaa-aaaa-aaaaaaaaaaaa'
        $script:reads=0
        Mock Get-WinTunerGraphContext -ModuleName WinTuner.PackageList {
            $script:reads++
            [pscustomobject]@{TenantId=$(if($script:reads -lt 3){'aaaaaaaa-aaaa-aaaa-aaaa-aaaaaaaaaaaa'}else{'bbbbbbbb-bbbb-bbbb-bbbb-bbbbbbbbbbbb'})}
        }
        (Invoke-WinTunerPackageList -Plan $script:plan).FailureCount | Should -Be 2
        Should -Invoke Invoke-WinTunerPackageUpload -ModuleName WinTuner.PackageList -Times 0
    }

    It 'never deploys a version different from the reviewed version' {
        Mock Invoke-WinTunerPackageBuild -ModuleName WinTuner.PackageList { [pscustomobject]@{Succeeded=$true;EffectiveVersion='1.0'} }
        (Invoke-WinTunerPackageList -Plan $script:plan).FailureCount | Should -Be 2
        Should -Invoke Invoke-WinTunerPackageUpload -ModuleName WinTuner.PackageList -Times 0
    }

    It 'stops cooperatively between packages without replaying completed work' {
        $cancel=Join-Path $TestDrive 'cancel'
        Mock Invoke-WinTunerPackageBuild -ModuleName WinTuner.PackageList {
            param($PackageId,$DesiredVersion)
            $script:listState.Built.Add($PackageId)
            [IO.File]::WriteAllText($cancel,'cancel')
            [pscustomobject]@{Succeeded=$true;EffectiveVersion=$DesiredVersion}
        }
        $result=Invoke-WinTunerPackageList -Plan $script:plan -CancelPath $cancel
        $result.SuccessCount | Should -Be 1
        $result.UnprocessedCount | Should -Be 1
        Should -Invoke Invoke-WinTunerPackageBuild -ModuleName WinTuner.PackageList -Times 1 -Exactly
    }

    It 'cancels before upload if cancellation arrived during a package build' {
        $script:plan.Upload=$true
        $script:plan.TenantId='aaaaaaaa-aaaa-aaaa-aaaa-aaaaaaaaaaaa'
        $cancel=Join-Path $TestDrive 'cancel-before-upload'
        Mock Invoke-WinTunerPackageBuild -ModuleName WinTuner.PackageList {
            param($PackageId,$DesiredVersion)
            $script:listState.Built.Add($PackageId)
            [IO.File]::WriteAllText($cancel,'cancel')
            [pscustomobject]@{Succeeded=$true;EffectiveVersion=$DesiredVersion}
        }
        $result=Invoke-WinTunerPackageList -Plan $script:plan -CancelPath $cancel
        $result.Results[0].Message | Should -Match 'canceled before deployment'
        $result.UnprocessedCount | Should -Be 1
        Should -Invoke Invoke-WinTunerPackageUpload -ModuleName WinTuner.PackageList -Times 0
    }

    It 'returns completed results even when the intermediate progress path cannot be written' {
        $progress=Join-Path $TestDrive 'missing-directory/progress.json'
        (Invoke-WinTunerPackageList -Plan $script:plan -ProgressPath $progress).SuccessCount | Should -Be 2
    }

    It 'blocks all execution for unresolved or duplicate preview rows' {
        $script:plan.Items[0].Status='Unresolved'
        {Invoke-WinTunerPackageList -Plan $script:plan}|Should -Throw '*invalid*'
        $script:plan.Items[0].Status='Ready'
        $script:plan.Items[1].PackageId='Vendor.First'
        {Invoke-WinTunerPackageList -Plan $script:plan}|Should -Throw '*duplicate*'
        Should -Invoke Invoke-WinTunerPackageBuild -ModuleName WinTuner.PackageList -Times 0
    }

    It 'surfaces unresolved IDs without building packages during preview' {
        Mock Resolve-WinTunerListPackage -ModuleName WinTuner.PackageList {throw 'Not found'}
        $preview=New-WinTunerPackageListPlan -PackageIds @('Unknown.Package') -RootPackageFolder $TestDrive
        $preview.CanStart | Should -BeFalse
        $preview.Items[0].Status | Should -Be 'Unresolved'
        Should -Invoke Invoke-WinTunerPackageBuild -ModuleName WinTuner.PackageList -Times 0
    }
}

Describe 'Real nested upload module scope' {
    It 'uses the actual final validator and uploader with RemoveBeforeUpload=<RemoveBeforeUpload>' -ForEach @(
        @{RemoveBeforeUpload=$false},@{RemoveBeforeUpload=$true}
    ) {
        $folder=Join-Path $TestDrive ([guid]::NewGuid().ToString('N'))
        $package=Join-Path $folder 'Vendor.Test/2.0'
        [void](New-Item -ItemType Directory -Path $package -Force)
        [IO.File]::WriteAllText((Join-Path $package 'win32LobApp.json'),'{"fileName":"test.intunewin","displayVersion":"2.0"}')
        [IO.File]::WriteAllText((Join-Path $package 'test.intunewin'),'fixture-artifact-never-uploaded')
        $fixture=@'
param($Root,$Folder,$RemoveBeforeUpload)
$ErrorActionPreference='Stop'
Import-Module (Join-Path $Root 'Modules\WinTuner.PackageList.psm1') -Force -ErrorAction Stop
$global:fixture=@{Uploads=0;Reads=0;Remove=$RemoveBeforeUpload;Artifact=(Join-Path $Folder 'Vendor.Test/2.0/test.intunewin')}
function global:Deploy-WtWin32App {
    [CmdletBinding()]param($PackageId,$Version,$RootPackageFolder)
    $global:fixture.Uploads++
    [pscustomobject]@{Id='simulated-intune-app'}
}
& (Get-Module WinTuner.PackageList) {
    function script:Get-WinTunerGraphContext {
        $global:fixture.Reads++
        if($global:fixture.Remove -and $global:fixture.Reads -eq 3) {Remove-Item -LiteralPath $global:fixture.Artifact}
        [pscustomobject]@{TenantId='aaaaaaaa-aaaa-aaaa-aaaa-aaaaaaaaaaaa'}
    }
}
$plan=[pscustomobject]@{RootPackageFolder=$Folder;Upload=$true;TenantId='aaaaaaaa-aaaa-aaaa-aaaa-aaaaaaaaaaaa';CanStart=$true;Items=@([pscustomobject]@{PackageId='Vendor.Test';Name='Test';Version='2.0';Status='Ready'})}
$result=Invoke-WinTunerPackageList -Plan $plan
[pscustomobject]@{Batch=$result;Uploads=$global:fixture.Uploads}|ConvertTo-Json -Depth 8 -Compress
'@
        $runner=[powershell]::Create()
        try {
            $null=$runner.AddScript($fixture).AddArgument((Split-Path $PSScriptRoot -Parent)).AddArgument($folder).AddArgument($RemoveBeforeUpload)
            $output=@($runner.Invoke())
            if($runner.HadErrors){throw $runner.Streams.Error[0]}
            $result=$output[-1]|ConvertFrom-Json
            if($RemoveBeforeUpload) {
                $result.Uploads|Should -Be 0
                $result.Batch.Results[0].Status|Should -Be 'IntuneWinNotFound'
            } else {
                $result.Uploads|Should -Be 1
                $result.Batch.SuccessCount|Should -Be 1
            }
        } finally {$runner.Dispose()}
    }
}

Describe 'Actual package list GUI worker' {
    BeforeAll {
        $script:repositoryRoot=Split-Path $PSScriptRoot -Parent
        $tokens=$null; $errors=$null
        $ast=[Management.Automation.Language.Parser]::ParseFile((Join-Path $script:repositoryRoot 'WinTuner_GUI.ps1'),[ref]$tokens,[ref]$errors)
        $function=$ast.Find({param($n)$n -is [Management.Automation.Language.FunctionDefinitionAst] -and $n.Name -eq 'Show-WinTunerPackageList'},$true)
        $assignment=$function.Find({param($n)$n -is [Management.Automation.Language.AssignmentStatementAst] -and $n.Left.Extent.Text -eq '$worker'},$true)
        $script:listWorker=$assignment.Right.Find({param($n)$n -is [Management.Automation.Language.StringConstantExpressionAst]},$true).Value
        function Invoke-ListWorkerFixture {
            param([string]$Operation,[string]$Folder,[bool]$Upload,[string]$PlanJson='')
            $fixture=@'
param($Root,$Worker,$Operation,$Folder,$Upload,$PlanJson)
$ErrorActionPreference='Stop'
$global:uploads=0
$global:contextReads=0
function Import-Module {
    [CmdletBinding()] param($Name,[switch]$Force)
    if($Name -eq 'WinTuner'){return}
    Microsoft.PowerShell.Core\Import-Module $Name -Force:$Force -Global
    function global:Confirm-WinTunerGraphContext {
        param($AuthenticationMode,$UserPrincipalName,$TenantId,$ClientId)
        [pscustomobject]@{TenantId=$TenantId}
    }
    if($Name -like '*WinTuner.PackageList.psm1') {
        & (Get-Module WinTuner.PackageList) {
            function script:Resolve-WinTunerListPackage {
                param($PackageId)
                [pscustomobject]@{PackageId=$PackageId;Name='Fixture';Version='2.0';Status='Ready';Message=''}
            }
            function script:Test-WinTunerPackageArtifact {param($RootPackageFolder,$PackageId,$Version) [pscustomobject]@{IsValid=$true} }
            function script:Invoke-WinTunerPackageUpload {
                param($PackageId,$Version,$RootPackageFolder)
                $global:uploads++
                [pscustomobject]@{Succeeded=$true}
            }
            function script:Get-WinTunerGraphContext {
                $global:contextReads++
                [pscustomobject]@{TenantId='aaaaaaaa-aaaa-aaaa-aaaa-aaaaaaaaaaaa'}
            }
        }
    }
}
function Confirm-WinTunerGraphContext {
    param($AuthenticationMode,$UserPrincipalName,$TenantId,$ClientId)
    [pscustomobject]@{TenantId=$TenantId}
}
$scriptBlock=[scriptblock]::Create($Worker)
$result=& $scriptBlock $Root $Operation '["Notepad++.Notepad++"]' $PlanJson $Folder $Upload 'aaaaaaaa-aaaa-aaaa-aaaa-aaaaaaaaaaaa' 'Interactive' 'admin@example.com' '' '' '' | ConvertFrom-Json
[pscustomobject]@{Result=$result;Uploads=$global:uploads;ContextReads=$global:contextReads}|ConvertTo-Json -Depth 12 -Compress
'@
            $runner=[powershell]::Create()
            try {
                $null=$runner.AddScript($fixture).AddArgument($script:repositoryRoot).AddArgument($script:listWorker).AddArgument($Operation).AddArgument($Folder).AddArgument($Upload).AddArgument($PlanJson)
                $output=@($runner.Invoke())
                if($runner.HadErrors){throw $runner.Streams.Error[0]}
                $output[-1]|ConvertFrom-Json
            } finally {$runner.Dispose()}
        }
    }

    It 'prepares and runs a single-row list across the real JSON boundary with Upload=<Upload>' -ForEach @(@{Upload=$false},@{Upload=$true}) {
        $preview=Invoke-ListWorkerFixture -Operation Prepare -Folder $TestDrive -Upload $Upload
        $preview.Result.Succeeded | Should -BeTrue
        $preview.Result.Data.CanStart | Should -BeTrue
        $preview.Uploads | Should -Be 0
        $selected=Select-WinTunerPackageListPlan -Plan $preview.Result.Data -PackageIds @('Notepad++.Notepad++') -Upload:$Upload -TenantId 'aaaaaaaa-aaaa-aaaa-aaaa-aaaaaaaaaaaa'
        $planJson=$selected|ConvertTo-Json -Depth 8 -Compress
        $run=Invoke-ListWorkerFixture -Operation Run -Folder $TestDrive -Upload $Upload -PlanJson $planJson
        $run.Result.Succeeded | Should -BeTrue
        $run.Result.Data.SuccessCount | Should -Be 1
        $run.Uploads | Should -Be ([int]$Upload)
        if(-not $Upload){$run.ContextReads|Should -Be 0}
    }

    It 'rejects a changed operation mode at the worker boundary' {
        $preview=Invoke-ListWorkerFixture -Operation Prepare -Folder $TestDrive -Upload $false
        $planJson=$preview.Result.Data|ConvertTo-Json -Depth 8 -Compress
        $run=Invoke-ListWorkerFixture -Operation Run -Folder $TestDrive -Upload $true -PlanJson $planJson
        $run.Result.Succeeded | Should -BeFalse
        $run.Result.Message | Should -Match 'operation changed'
        $run.Uploads | Should -Be 0
    }
}
