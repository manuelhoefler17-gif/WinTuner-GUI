BeforeAll {
    Import-Module (Join-Path $PSScriptRoot '..\Modules\WinTuner.Core.psm1') -Force
}

Describe 'WinTuner dependency startup' {
    BeforeEach {
        $state=@{Versions=@('1.0.0');Installs=[Collections.Generic.List[string]]::new();Imports=[Collections.Generic.List[string]]::new();Messages=[Collections.Generic.List[string]]::new()}
        $parameters=@{
            GetInstalled={foreach($version in $state.Versions){[pscustomobject]@{Name='WinTuner';Version=[version]$version}}}.GetNewClosure()
            FindLatest={ [pscustomobject]@{Name='WinTuner';Version='2.0.0'} }
            InstallVersion={param($Version) $state.Installs.Add($Version);$state.Versions+=@($Version)}.GetNewClosure()
            GetLoaded={}
            ImportVersion={param($Version) $state.Imports.Add($Version)}.GetNewClosure()
            ReportStatus={param($Message) $state.Messages.Add($Message)}.GetNewClosure()
        }
    }

    It 'installs the latest version before importing it and preserves the previous version' {
        $result=Initialize-WinTunerDependency @parameters
        $result.Version | Should -Be '2.0.0'
        $result.Changed | Should -BeTrue
        $state.Installs | Should -Be @('2.0.0')
        $state.Imports | Should -Be @('2.0.0')
        $state.Versions | Should -Be @('1.0.0','2.0.0')
    }

    It 'installs on first use when no module exists' {
        $state.Versions=@()
        (Initialize-WinTunerDependency @parameters).Changed | Should -BeTrue
        $state.Imports | Should -Be @('2.0.0')
    }

    It 'does not reinstall or downgrade an installed version <Version>' -ForEach @(
        @{Version='2.0.0'},@{Version='3.0.0'}
    ) {
        $state.Versions=@($Version,'1.0.0')
        $result=Initialize-WinTunerDependency @parameters
        $result.Version | Should -Be $Version
        $result.Changed | Should -BeFalse
        $state.Installs | Should -HaveCount 0
        $state.Imports | Should -Be @($Version)
    }

    It 'warns explicitly and imports the installed version if the Gallery is unavailable' {
        $parameters.FindLatest={throw 'network-error-body'}
        $result=Initialize-WinTunerDependency @parameters
        $result.Version | Should -Be '1.0.0'
        $result.Warning | Should -Match 'could not be verified'
        $state.Messages -join ' ' | Should -Match 'Warning:'
        $state.Messages -join ' ' | Should -Not -Match 'network-error-body'
        $state.Installs | Should -HaveCount 0
    }

    It 'fails without an import if no module is installed and the Gallery is unavailable' {
        $state.Versions=@()
        $parameters.FindLatest={throw 'Offline'}
        {Initialize-WinTunerDependency @parameters} | Should -Throw '*not installed*'
        $state.Imports | Should -HaveCount 0
    }

    It 'fails without silently loading the older version when the update fails' {
        $parameters.InstallVersion={throw 'write-failure-body'}
        {Initialize-WinTunerDependency @parameters} | Should -Throw '*could not be installed*'
        $state.Imports | Should -HaveCount 0
        $state.Versions | Should -Be @('1.0.0')
    }

    It 'verifies the new version exists after installation' {
        $parameters.InstallVersion={}
        {Initialize-WinTunerDependency @parameters} | Should -Throw '*not found after installation*'
        $state.Imports | Should -HaveCount 0
    }

    It 'requires a fresh process if an older module is already loaded' {
        $parameters.GetLoaded={ [pscustomobject]@{Version=[version]'1.0.0'} }
        {Initialize-WinTunerDependency @parameters} | Should -Throw '*already loaded*'
        $state.Installs | Should -HaveCount 0
        $state.Imports | Should -HaveCount 0
    }

    It 'fails on import errors and never reports an import success' {
        $parameters.ImportVersion={throw 'assembly-load-failure'}
        {Initialize-WinTunerDependency @parameters} | Should -Throw '*could not be imported*'
        $state.Messages -join ' ' | Should -Not -Match 'module imported'
    }

    It 'does not mutate caller default parameters' {
        $PSDefaultParameterValues=@{'*:Verbose'=$true}
        $parameters.FindLatest={[pscustomobject]@{Name='WinTuner';Version='1.0.0'}}
        $result=Initialize-WinTunerDependency @parameters
        $result.Warning | Should -BeNullOrEmpty
        $PSDefaultParameterValues['*:Verbose'] | Should -BeTrue
    }

    It 'uses PSGallery and CurrentUser with an exact stable version and no publisher bypass' {
        Mock Get-PSRepository -ModuleName WinTuner.Core { @{SourceLocation='https://www.powershellgallery.com/api/v2'} }
        Mock Find-Module -ModuleName WinTuner.Core { [pscustomobject]@{Name='WinTuner';Version='2.0.0'} }
        Mock Install-Module -ModuleName WinTuner.Core {}
        $parameters.Remove('FindLatest')
        $parameters.Remove('InstallVersion')
        $state.Versions=@('2.0.0')
        Initialize-WinTunerDependency @parameters | Out-Null
        Should -Invoke Find-Module -ModuleName WinTuner.Core -Times 1 -Exactly -ParameterFilter { $Name -eq 'WinTuner' -and $Repository -eq 'PSGallery' -and -not $AllowPrerelease }
        $state.Versions=@('1.0.0')
        $sequence=@{Reads=0}
        $parameters.GetInstalled={$sequence.Reads++;[pscustomobject]@{Version=$(if($sequence.Reads -eq 1){'1.0.0'}else{'2.0.0'})}}.GetNewClosure()
        Initialize-WinTunerDependency @parameters | Out-Null
        Should -Invoke Install-Module -ModuleName WinTuner.Core -Times 1 -Exactly -ParameterFilter { $Name -eq 'WinTuner' -and $Repository -eq 'PSGallery' -and $Scope -eq 'CurrentUser' -and $RequiredVersion -eq '2.0.0' -and -not $AllowPrerelease -and -not $SkipPublisherCheck }
    }
}
