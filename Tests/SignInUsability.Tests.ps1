BeforeAll {
    Add-Type -AssemblyName System.Windows.Forms
    $root=Split-Path $PSScriptRoot -Parent
    Import-Module (Join-Path $root 'Modules\WinTuner.Settings.psm1') -Force
    Import-Module (Join-Path $root 'Modules\WinTuner.TenantProfiles.psm1') -Force
    Import-Module (Join-Path $root 'Modules\WinTuner.Authentication.psm1') -Force
    $tokens=$null; $errors=$null
    $script:ast=[Management.Automation.Language.Parser]::ParseFile((Join-Path $root 'WinTuner_GUI.ps1'),[ref]$tokens,[ref]$errors)
    foreach($name in @('Switch-WinTunerManualSignIn','Update-WinTunerSignInActions','Test-WinTunerProfileSwitchBusy','Initialize-WinTunerActiveTenantProfile','Get-WinTunerConfiguredAuthentication','Update-WinTunerAuthenticationUI','Update-WinTunerLoginButtonState','Update-WinTunerTenantProfileSummary')) {
        $definition=$ast.Find({param($n) $n -is [Management.Automation.Language.FunctionDefinitionAst] -and $n.Name -eq $name},$true)
        Invoke-Expression $definition.Extent.Text
    }
    $script:textUpdate=$ast.Find({param($n) $n -is [Management.Automation.Language.InvokeMemberExpressionAst] -and $n.Expression.Extent.Text -eq '$usernameBox' -and $n.Member.Value -eq 'Add_TextUpdate'},$true).Arguments[0].ScriptBlock.GetScriptBlock()
    $script:textChanged=$ast.Find({param($n) $n -is [Management.Automation.Language.InvokeMemberExpressionAst] -and $n.Expression.Extent.Text -eq '$usernameBox' -and $n.Member.Value -eq 'add_TextChanged'},$true).Arguments[0].ScriptBlock.GetScriptBlock()
    $script:selectionUpdate=$ast.Find({param($n) $n -is [Management.Automation.Language.InvokeMemberExpressionAst] -and $n.Expression.Extent.Text -eq '$usernameBox' -and $n.Member.Value -eq 'Add_SelectionChangeCommitted'},$true).Arguments[0].ScriptBlock.GetScriptBlock()
    function Update-Status {param($status)}
}

Describe 'Clear profile-to-manual sign-in transitions' {
    BeforeEach {
        $fixtureFolder=Join-Path $TestDrive ([guid]::NewGuid().ToString('N'))
        $script:settingsPath=Join-Path $fixtureFolder 'settings.json'
        $script:profilePath=Join-Path $fixtureFolder 'profiles.json'
        $script:storedProfile=New-WinTunerTenantProfile -Name 'Customer A' -TenantId '11111111-1111-1111-1111-111111111111' -AuthenticationMode Interactive -UserPrincipalName 'old@example.com'
        Set-WinTunerTenantProfile -Profile $storedProfile -Path $profilePath
        $script:settings=Get-WinTunerTenantProfileSettings -Settings (New-WinTunerDefaultSettings) -Profile $storedProfile
        [void](Export-WinTunerSettings -Settings $settings -Path $settingsPath)
        $script:activeTenantProfile=$storedProfile
        $script:tenantProfileError=''
        $script:isConnected=$false
        foreach($flag in @('isLoginOperationActive','isUpdateOperationActive','updateScanRunning','isSupersededOperationActive','discoveryScanRunning','isDiscoveryDeploymentActive','isPackageSearchActive','isVersionLookupActive','isPackageBuildActive','isPackageUploadActive')) { Set-Variable -Scope Script -Name $flag -Value $false }
        $script:usernameBox=New-Object System.Windows.Forms.ComboBox
        $usernameBox.Text=$storedProfile.UserPrincipalName
        $usernameBox.Add_TextUpdate($textUpdate)
        $usernameBox.Add_SelectionChangeCommitted($selectionUpdate)
        foreach($name in @('usernameLabel','clearHistoryButton','rememberCheckBox','authSummaryLabel','usernameError','authenticationSettingsButton','manualSignInButton','signInProfilesButton','loginButton','tenantProfileSummaryLabel')) {
            Set-Variable -Scope Script -Name $name -Value ([pscustomobject]@{Text='';Visible=$true;Enabled=$false;ForeColor=[Drawing.Color]::Red})
        }
        $script:pathBox=[pscustomobject]@{Text='C:\Temp'}
        $script:defaultPathTextBox=[pscustomobject]@{Text='C:\Temp'}
        Mock Get-WinTunerTenantProfiles {$script:storedProfile}
        $usernameBox.Add_TextChanged($textChanged)
        Update-WinTunerAuthenticationUI
    }
    AfterEach { $script:usernameBox.Dispose() }

    It 'allows username entry after logout while explaining the active-profile behavior' {
        $script:isConnected=$true
        Update-WinTunerAuthenticationUI
        $manualSignInButton.Visible | Should -BeFalse
        $script:isConnected=$false
        Update-WinTunerAuthenticationUI
        $usernameBox.Enabled | Should -BeTrue
        $manualSignInButton.Visible | Should -BeTrue
        $manualSignInButton.Enabled | Should -BeTrue
        $signInProfilesButton.Enabled | Should -BeTrue
        $usernameError.Text | Should -Match 'Editing the username switches to Manual'
    }
    It 'keeps the profile on programmatic restore but detaches it when a user edits the username' {
        $profileHash=(Get-FileHash $profilePath).Hash
        Initialize-WinTunerActiveTenantProfile
        $settings.ActiveTenantProfileId | Should -Be $storedProfile.Id
        $usernameBox.Text='next@example.com'
        # Native TextUpdate models a user edit; setting Text alone must not detach a profile.
        $settings.ActiveTenantProfileId | Should -Be $storedProfile.Id
        $method=$usernameBox.GetType().GetMethod('OnTextUpdate',[Reflection.BindingFlags]'Instance,NonPublic')
        [void]$method.Invoke($usernameBox,[object[]]@([EventArgs]::Empty))
        $settings.ActiveTenantProfileId | Should -Be ''
        $settings.EntraTenantId | Should -Be ''
        $settings.AuthenticationMode | Should -Be 'Interactive'
        $usernameBox.Text | Should -Be 'next@example.com'
        $loginButton.Enabled | Should -BeTrue
        (Import-WinTunerSettings -Path $settingsPath).ActiveTenantProfileId | Should -Be ''
        (Get-FileHash $profilePath).Hash | Should -Be $profileHash
    }
    It 'also detaches on a committed recent-account selection' {
        $usernameBox.Text='recent@example.com'
        $method=$usernameBox.GetType().GetMethod('OnSelectionChangeCommitted',[Reflection.BindingFlags]'Instance,NonPublic')
        [void]$method.Invoke($usernameBox,[object[]]@([EventArgs]::Empty))
        $settings.ActiveTenantProfileId | Should -Be ''
        $usernameBox.Text | Should -Be 'recent@example.com'
    }
    It 'keeps login disabled for a partial new username and enables it when typing is complete' {
        $usernameBox.Text='n'
        $method=$usernameBox.GetType().GetMethod('OnTextUpdate',[Reflection.BindingFlags]'Instance,NonPublic')
        [void]$method.Invoke($usernameBox,[object[]]@([EventArgs]::Empty))
        $settings.ActiveTenantProfileId | Should -Be ''
        $usernameBox.Text | Should -Be 'n'
        $loginButton.Enabled | Should -BeFalse
        $usernameBox.Text='next@example.com'
        $usernameBox.Text | Should -Be 'next@example.com'
        $loginButton.Enabled | Should -BeTrue
    }
    It 'clears previous app credentials on explicit manual sign-in and keeps other settings' {
        $script:settings.AuthenticationMode='ClientSecret'
        $script:settings.EntraClientId='22222222-2222-2222-2222-222222222222'
        $script:settings.EntraClientSecretProtected='test-protected-value'
        $script:settings.EntraCertificateThumbprint='old-thumbprint'
        $script:settings.DefaultPackagePath='C:\CustomerPackages'
        Switch-WinTunerManualSignIn | Should -BeTrue
        $settings.AuthenticationMode | Should -Be 'Interactive'
        foreach($key in @('ActiveTenantProfileId','EntraTenantId','EntraClientId','EntraClientSecretProtected','EntraCertificateThumbprint')) { $settings[$key] | Should -Be '' }
        $settings.DefaultPackagePath | Should -Be 'C:\CustomerPackages'
        $usernameBox.Text | Should -Be ''
    }
    It 'blocks changes during a login, another operation or a connected session' -ForEach @(@{Flag='isLoginOperationActive'},@{Flag='isPackageBuildActive'},@{Flag='isConnected'}) {
        Set-Variable -Scope Script -Name $Flag -Value $true
        Update-WinTunerSignInActions
        $usernameBox.Enabled | Should -BeFalse
        $manualSignInButton.Enabled | Should -BeFalse
        Switch-WinTunerManualSignIn -UserPrincipalName 'other@example.com' | Should -BeFalse
        $settings.ActiveTenantProfileId | Should -Be $storedProfile.Id
    }
    It 'fails closed if the new configuration cannot be saved' {
        Mock Export-WinTunerSettings { $false }
        $before=Get-Content $settingsPath -Raw
        Switch-WinTunerManualSignIn -UserPrincipalName 'other@example.com' | Should -BeFalse
        $settings.ActiveTenantProfileId | Should -Be $storedProfile.Id
        $usernameBox.Text | Should -Be 'old@example.com'
        $loginButton.Enabled | Should -BeFalse
        $usernameBox.Enabled | Should -BeFalse
        $manualSignInButton.Enabled | Should -BeTrue
        Get-Content $settingsPath -Raw | Should -Be $before
    }
}
