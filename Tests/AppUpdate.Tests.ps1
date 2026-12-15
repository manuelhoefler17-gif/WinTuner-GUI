BeforeAll {
    $modulePath = Join-Path $PSScriptRoot '..\Modules\WinTuner.AppUpdate.psm1'
    Import-Module $modulePath -Force
}

Describe 'Invoke-WinTunerAppUpdateBatch' {
    It 'explains a missing package resource without claiming which resource failed or uploading' {
        $state=@{Deploys=0; Validations=0}
        $app=[pscustomobject]@{Name='RingCentral';CurrentVersion='1';LatestVersion='26.3.3012';GraphId='old-app';PackageId='RingCentral.RingCentral'}
        Mock New-WinTunerUpdatePackage -ModuleName WinTuner.AppUpdate -MockWith {
            [pscustomobject]@{Succeeded=$false; ErrorMessage='Response status code does not indicate success: 404 (Not Found).'}
        }
        Mock Test-WinTunerUpdateArtifact -ModuleName WinTuner.AppUpdate -MockWith {$state.Validations++}.GetNewClosure()
        Mock Publish-WinTunerUpdatePackage -ModuleName WinTuner.AppUpdate -MockWith {$state.Deploys++}.GetNewClosure()
        $result=Invoke-WinTunerAppUpdateBatch -Apps @($app) -RootPackageFolder $TestDrive
        $result.FailureCount | Should -Be 1
        $result.Results[0].ReasonCode | Should -Be 'PackageResourceNotFound'
        $result.Results[0].Message | Should -Match 'RingCentral.RingCentral, 26.3.3012'
        $result.Results[0].Message | Should -Match 'manifest and installer'
        $result.Results[0].Message | Should -Match 'No upload was performed'
        $state.Deploys | Should -Be 0
        $state.Validations | Should -Be 0
    }
    It 'preserves other build errors and does not treat an incidental 404 as an HTTP failure' -ForEach @(
        @{Detail='Response status code does not indicate success: 500 (Internal Server Error).'},
        @{Detail='Cannot build package Vendor404.App version 404.1'}
    ) {
        $app=[pscustomobject]@{Name='Vendor';CurrentVersion='1';LatestVersion='2';PackageId='Vendor.App'}
        Mock New-WinTunerUpdatePackage -ModuleName WinTuner.AppUpdate -MockWith {
            [pscustomobject]@{Succeeded=$false; ErrorMessage=$Detail}
        }.GetNewClosure()
        $result=Invoke-WinTunerAppUpdateBatch -Apps @($app) -RootPackageFolder $TestDrive
        $result.Results[0].ReasonCode | Should -Be 'PackageBuildFailed'
        $result.Results[0].Message | Should -Be "Package creation failed for Vendor: $Detail"
    }
    It 'blocks a mismatched installer before validation and upload and explains the integrity failure' {
        $state=@{Deploys=0; Validations=0}
        $app=[pscustomobject]@{Name='Google Chrome';CurrentVersion='1.0';LatestVersion='2.0';GraphId='old-app';PackageId='Google.Chrome'}
        Mock New-WinTunerUpdatePackage -ModuleName WinTuner.AppUpdate -MockWith {
            [pscustomobject]@{Succeeded=$false; ErrorMessage='Hash mismatch: expected fakehash but got anotherhash'; ChoiceRequired='HashMismatch'}
        }
        Mock Test-WinTunerUpdateArtifact -ModuleName WinTuner.AppUpdate -MockWith {$state.Validations++}.GetNewClosure()
        Mock Publish-WinTunerUpdatePackage -ModuleName WinTuner.AppUpdate -MockWith {$state.Deploys++}.GetNewClosure()
        $result=Invoke-WinTunerAppUpdateBatch -Apps @($app) -RootPackageFolder $TestDrive
        $result.FailureCount | Should -Be 1
        $result.Results[0].ReasonCode | Should -Be 'HashMismatch'
        $result.Results[0].Message | Should -Match 'No upload was performed'
        $result.Results[0].Message | Should -Not -Match 'fakehash'
        $state.Deploys | Should -Be 0
        $state.Validations | Should -Be 0
    }
    It 'builds, validates, and deploys an update while preserving the Graph identifier' {
        $calls = [System.Collections.Generic.List[string]]::new()
        $app = [pscustomobject]@{
            Name           = 'Vendor App'
            CurrentVersion = '1.0.0'
            LatestVersion  = '2.0.0'
            GraphId        = 'graph-123'
            PackageId      = 'Vendor.App'
        }

        Mock New-WinTunerUpdatePackage -ModuleName WinTuner.AppUpdate -MockWith {
                param($Id, $Folder, $Target, $Installed)
                $calls.Add("build|$Id|$Folder|$Target|$Installed")
                [pscustomobject]@{ Succeeded = $true; EffectiveVersion = $Target }
            }.GetNewClosure()
        Mock Test-WinTunerUpdateArtifact -ModuleName WinTuner.AppUpdate -MockWith {
                param($Root, $Id, $Version)
                $calls.Add("validate|$Root|$Id|$Version")
                [pscustomobject]@{ IsValid = $true; IntuneWinPath = (Join-Path $Root 'package.intunewin') }
            }.GetNewClosure()
        Mock Publish-WinTunerUpdatePackage -ModuleName WinTuner.AppUpdate -MockWith {
                param($App, $Id, $Version, $Root)
                $calls.Add("deploy|$($App.GraphId)|$Id|$Version|$Root")
                [pscustomobject]@{ Id = 'new-graph-456' }
            }.GetNewClosure()
        $result = Invoke-WinTunerAppUpdateBatch `
            -Apps @($app) `
            -RootPackageFolder $TestDrive `
            -ConfigureAvailableAssignmentAutoUpdate {
                param($GraphId)
                $calls.Add("autoupdate|$GraphId")
                [pscustomobject]@{ Summary = 'Enabled AutoUpdate for 1 Available assignment(s); already enabled for 0.' }
            }.GetNewClosure()

        $result.SuccessCount | Should -Be 1
        $result.FailureCount | Should -Be 0
        $result.Results[0].ReasonCode | Should -Be 'Updated'
        $calls | Should -HaveCount 4
        $calls[0] | Should -Be "build|Vendor.App|$TestDrive|2.0.0|1.0.0"
        $calls[1] | Should -Be "validate|$TestDrive|Vendor.App|2.0.0"
        $calls[2] | Should -Be "deploy|graph-123|Vendor.App|2.0.0|$TestDrive"
        $calls[3] | Should -Be 'autoupdate|new-graph-456'
        $result.Results[0].AutoUpdateSummary | Should -Be 'Enabled AutoUpdate for 1 Available assignment(s); already enabled for 0.'
    }

    It 'blocks deployment when exact artifact validation fails' {
        $deployCalls = 0
        Mock New-WinTunerUpdatePackage -ModuleName WinTuner.AppUpdate -MockWith { [pscustomobject]@{ Succeeded = $true; EffectiveVersion = '2' } }
        Mock Test-WinTunerUpdateArtifact -ModuleName WinTuner.AppUpdate -MockWith { [pscustomobject]@{ IsValid = $false; ReasonCode = 'MissingIntuneWin'; Reason = 'Expected file is missing.' } }
        Mock Publish-WinTunerUpdatePackage -ModuleName WinTuner.AppUpdate -MockWith { $deployCalls++ }.GetNewClosure()
        $result = Invoke-WinTunerAppUpdateBatch `
            -Apps @([pscustomobject]@{
                Name = 'Unsafe App'; CurrentVersion = '1'; LatestVersion = '2'; PackageId = 'Unsafe.App'
            }) `
            -RootPackageFolder $TestDrive

        $result.SuccessCount | Should -Be 0
        $result.FailureCount | Should -Be 1
        $result.Results[0].ReasonCode | Should -Be 'MissingIntuneWin'
        $deployCalls | Should -Be 0
    }

    It 'blocks package creation when the verified scan result has no PackageId' {
        $buildCalls = 0
        Mock New-WinTunerUpdatePackage -ModuleName WinTuner.AppUpdate -MockWith { $buildCalls++ }.GetNewClosure()
        $result = Invoke-WinTunerAppUpdateBatch `
            -Apps @([pscustomobject]@{
                Name = 'Unknown App'; CurrentVersion = '1'; LatestVersion = '2'; PackageId = ''
            }) `
            -RootPackageFolder $TestDrive

        $result.FailureCount | Should -Be 1
        $result.Results[0].ReasonCode | Should -Be 'MissingPackageId'
        $buildCalls | Should -Be 0
    }

    It 'continues with later apps after a deployment failure' {
        $deployCalls = [System.Collections.Generic.List[string]]::new()
        $apps = @(
            [pscustomobject]@{ Name = 'First'; CurrentVersion = '1'; LatestVersion = '2'; PackageId = 'Vendor.First' }
            [pscustomobject]@{ Name = 'Second'; CurrentVersion = '1'; LatestVersion = '2'; PackageId = 'Vendor.Second' }
        )

        Mock New-WinTunerUpdatePackage -ModuleName WinTuner.AppUpdate -MockWith { param($Id, $Folder, $Target) [pscustomobject]@{ Succeeded = $true; EffectiveVersion = $Target } }
        Mock Test-WinTunerUpdateArtifact -ModuleName WinTuner.AppUpdate -MockWith { [pscustomobject]@{ IsValid = $true } }
        Mock Publish-WinTunerUpdatePackage -ModuleName WinTuner.AppUpdate -MockWith {
                param($App, $Id)
                $deployCalls.Add($Id)
                if ($Id -eq 'Vendor.First') { throw 'Tenant rejected deployment' }
            }.GetNewClosure()
        $result = Invoke-WinTunerAppUpdateBatch `
            -Apps $apps `
            -RootPackageFolder $TestDrive

        $result.SuccessCount | Should -Be 1
        $result.FailureCount | Should -Be 1
        $result.Results[0].ReasonCode | Should -Be 'DeploymentFailed'
        $result.Results[1].ReasonCode | Should -Be 'Updated'
        $deployCalls | Should -Be @('Vendor.First', 'Vendor.Second')
    }

    It 'enables and verifies AutoUpdate for <TargetType> without changing targeting or other settings' -ForEach @(
        @{TargetType='allLicensedUsersAssignmentTarget'},
        @{TargetType='allDevicesAssignmentTarget'}
    ) {
        $targetTypeName=$TargetType
        $state=@{Patches=[Collections.Generic.List[object]]::new();Enabled=$false}
        $assignment=@{id='global_0_0';intent='available';target=@{'@odata.type'="#microsoft.graph.$targetTypeName";deviceAndAppManagementAssignmentFilterId='filter-id'};settings=@{notifications='showAll';restartSettings=@{gracePeriodInMinutes=20};autoUpdateSettings=@{autoUpdateSupersededAppsState='notConfigured'}}}
        $request={
            param($Method,$Uri,$Body)
            if($Method -eq 'PATCH'){$state.Patches.Add(($Body|ConvertFrom-Json -AsHashtable));$state.Enabled=$true;return}
            if($Uri -match '/assignments\?'){return @{value=@($assignment)}}
            $copy=$assignment|ConvertTo-Json -Depth 20|ConvertFrom-Json -AsHashtable
            if($state.Enabled){$copy.settings.autoUpdateSettings.autoUpdateSupersededAppsState='enabled'}
            return $copy
        }.GetNewClosure()
        $result=& (Get-Module WinTuner.AppUpdate) {param($r) Set-WinTunerAvailableAssignmentAutoUpdate -GraphId new-app -InvokeGraphRequest $r} $request
        $result.EnabledCount | Should -Be 1
        $result.FailedCount | Should -Be 0
        $state.Patches | Should -HaveCount 1
        @($state.Patches[0].Keys) | Should -Be @('settings')
        $state.Patches[0].settings.notifications | Should -Be 'showAll'
        $state.Patches[0].settings.restartSettings.gracePeriodInMinutes | Should -Be 20
        $assignment.target.deviceAndAppManagementAssignmentFilterId | Should -Be 'filter-id'
        $assignment.settings.autoUpdateSettings.autoUpdateSupersededAppsState | Should -Be 'notConfigured'
    }

    It 'continues to All users and All devices after an earlier assignment fails' {
        $state=@{Patched=[Collections.Generic.List[string]]::new()}
        $request={
            param($Method,$Uri,$Body)
            if($Method -eq 'PATCH') {
                if($Uri -match '/broken$'){throw 'HTTP 404 secret-response-body'}
                $state.Patched.Add($Uri);return
            }
            if($Uri -match '/assignments\?'){return @{value=@(
                @{id='broken';intent='available';settings=@{}},
                @{id='users';intent='available';target=@{'@odata.type'='#microsoft.graph.allLicensedUsersAssignmentTarget'};settings=@{}},
                @{id='devices';intent='available';target=@{'@odata.type'='#microsoft.graph.allDevicesAssignmentTarget'};settings=@{}},
                @{id='required';intent='required';settings=@{}},
                @{id='uninstall';intent='uninstall';settings=@{}}
            )}}
            return @{id=($Uri -split '/')[-1];intent='available';settings=@{autoUpdateSettings=@{autoUpdateSupersededAppsState='enabled'}}}
        }.GetNewClosure()
        $result=& (Get-Module WinTuner.AppUpdate) {param($r) Set-WinTunerAvailableAssignmentAutoUpdate -GraphId new-app -InvokeGraphRequest $r} $request
        $result.AvailableCount | Should -Be 3
        $result.EnabledCount | Should -Be 2
        $result.FailedCount | Should -Be 1
        $state.Patched | Should -HaveCount 2
        $state.Patched[0] | Should -Match '/users$'
        $state.Patched[1] | Should -Match '/devices$'
        $result.Summary | Should -Match '^Warning:'
        $result.Summary | Should -Not -Match 'secret-response-body'
    }

    It 'does not claim success when Intune returns an unchanged AutoUpdate setting' {
        $request={
            param($Method,$Uri,$Body)
            if($Method -eq 'PATCH'){return}
            $a=@{id='users';intent='available';target=@{'@odata.type'='#microsoft.graph.allLicensedUsersAssignmentTarget'};settings=@{autoUpdateSettings=@{autoUpdateSupersededAppsState='notConfigured'}}}
            if($Uri -match '/assignments\?'){return @{value=@($a)}}
            return $a
        }
        $result=& (Get-Module WinTuner.AppUpdate) {param($r) Set-WinTunerAvailableAssignmentAutoUpdate -GraphId new-app -InvokeGraphRequest $r} $request
        $result.EnabledCount | Should -Be 0
        $result.FailedCount | Should -Be 1
        $result.Summary | Should -Match 'All users'
    }

    It 'enables AutoUpdate only for Available assignments and preserves their existing settings' {
        $requests = [System.Collections.Generic.List[object]]::new()
        $graphRequest = {
            param($Method, $Uri, $Body)
            $requests.Add([pscustomobject]@{ Method = $Method; Uri = $Uri; Body = $Body })
            if ($Method -eq 'GET' -and $Uri -match '/assignments/available-assignment$') {
                return @{id='available-assignment';intent='available';settings=@{autoUpdateSettings=@{autoUpdateSupersededAppsState='enabled'}}}
            }
            if ($Method -eq 'GET') {
                return @{ value = @(
                    [pscustomobject]@{
                        id = 'available-assignment'
                        intent = 'available'
                        settings = [pscustomobject]@{
                            '@odata.type' = '#microsoft.graph.win32LobAppAssignmentSettings'
                            notifications = 'showAll'
                        }
                    },
                    [pscustomobject]@{
                        id = 'required-assignment'
                        intent = 'required'
                        settings = [pscustomobject]@{ '@odata.type' = '#microsoft.graph.win32LobAppAssignmentSettings' }
                    }
                ) }
            }
        }.GetNewClosure()

        $module = Get-Module WinTuner.AppUpdate
        $result = & $module {
            param($Request)
            Set-WinTunerAvailableAssignmentAutoUpdate -GraphId 'new-app-id' -InvokeGraphRequest $Request
        } $graphRequest

        $result.AvailableCount | Should -Be 1
        $result.EnabledCount | Should -Be 1
        $requests | Should -HaveCount 3
        $requests[0].Method | Should -Be 'GET'
        $requests[1].Method | Should -Be 'PATCH'
        $requests[1].Uri | Should -Match '/assignments/available-assignment$'
        $body = $requests[1].Body | ConvertFrom-Json -AsHashtable
        $body.settings.notifications | Should -Be 'showAll'
        $body.settings.autoUpdateSettings.autoUpdateSupersededAppsState | Should -Be 'enabled'
    }
}
