# WinTuner.Core.psm1
# Core helper functions for WinTuner GUI.

Set-StrictMode -Version Latest

function Initialize-WinTunerDependency {
    [CmdletBinding()]
    param(
        [scriptblock]$GetInstalled = { Get-Module -ListAvailable -Name WinTuner -ErrorAction Stop },
        [scriptblock]$FindLatest = {
            $repository = Get-PSRepository -Name PSGallery -ErrorAction Stop
            if ([string]$repository.SourceLocation -notin @('https://www.powershellgallery.com/api/v2','https://www.powershellgallery.com/api/v2/')) {
                throw 'PSGallery does not point to the public PowerShell Gallery.'
            }
            Find-Module -Name WinTuner -Repository PSGallery -ErrorAction Stop
        },
        [scriptblock]$InstallVersion = {
            param($Version)
            Install-Module -Name WinTuner -RequiredVersion $Version -Repository PSGallery -Scope CurrentUser -Force -Confirm:$false -ErrorAction Stop
        },
        [scriptblock]$GetLoaded = { Get-Module -Name WinTuner },
        [scriptblock]$ImportVersion = {
            param($Version)
            Import-Module -FullyQualifiedName @{ModuleName='WinTuner';RequiredVersion=$Version} -Global -ErrorAction Stop
        },
        [scriptblock]$ReportStatus = { param($Message) }
    )

    $ErrorActionPreference = 'Stop'
    # Avoid ambient wildcard defaults interfering with PowerShellGet's HTTP calls.
    # This scope does not alter the caller's PSDefaultParameterValues.
    $PSDefaultParameterValues = @{}
    $installed = @(& $GetInstalled | Sort-Object { [version]$_.Version } -Descending | Select-Object -First 1)
    $selectedVersion = if ($installed.Count) { [version]$installed[0].Version } else { $null }
    $latestVersion = $null
    $warning = ''
    & $ReportStatus 'Checking WinTuner module updates in PSGallery...'
    try {
        $latest = @(& $FindLatest)
        if ($latest.Count -ne 1 -or [string]$latest[0].Name -ne 'WinTuner') { throw 'Invalid Gallery module result.' }
        $latestVersion = [version]$latest[0].Version
        if ($latestVersion -le [version]'0.0') { throw 'Invalid Gallery module version.' }
    }
    catch {
        if ($null -eq $selectedVersion) { throw 'WinTuner is not installed and its latest version could not be checked in PSGallery. Check the connection and restart.' }
        $warning = "Latest WinTuner version could not be verified in PSGallery. Using installed version $selectedVersion."
        & $ReportStatus "Warning: $warning"
    }

    $changed = $false
    if ($null -ne $latestVersion -and ($null -eq $selectedVersion -or $latestVersion -gt $selectedVersion)) {
        # .NET assemblies from an older WinTuner must not be mixed with new ones.
        if (@(& $GetLoaded).Count -gt 0) { throw 'WinTuner is already loaded. Close this PowerShell process and start the GUI in a fresh PowerShell 7 process to update it.' }
        & $ReportStatus "Installing WinTuner $latestVersion for the current Windows user..."
        try { $null = & $InstallVersion $latestVersion.ToString() }
        catch { throw "WinTuner $latestVersion could not be installed. Check PSGallery connectivity, write permissions and any installation conflicts, then restart. Existing versions were not removed." }
        $verified = @(& $GetInstalled | Where-Object { [version]$_.Version -eq $latestVersion })
        if ($verified.Count -eq 0) { throw "WinTuner $latestVersion was not found after installation. Restart after checking the module installation." }
        $selectedVersion = $latestVersion
        $changed = $true
    }

    $loaded = @(& $GetLoaded)
    if (@($loaded | Where-Object { [version]$_.Version -ne $selectedVersion }).Count -gt 0) {
        throw 'A different WinTuner version is already loaded. Start the GUI in a fresh PowerShell 7 process.'
    }
    try { $null = & $ImportVersion $selectedVersion.ToString() }
    catch { throw "WinTuner $selectedVersion could not be imported. Start a fresh PowerShell 7 process and check the module installation." }
    & $ReportStatus "WinTuner module imported: v$selectedVersion"
    [pscustomobject]@{ Version=$selectedVersion.ToString(); LatestVersion=$(if ($null -ne $latestVersion) {$latestVersion.ToString()} else {''}); Changed=$changed; Warning=$warning }
}

function Test-IsNewerVersion {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)]
        [AllowEmptyString()]
        [string]$Latest,

        [Parameter(Mandatory)]
        [AllowEmptyString()]
        [string]$Current
    )

    if ([string]::IsNullOrWhiteSpace($Latest) -or [string]::IsNullOrWhiteSpace($Current)) {
        return $false
    }

    try {
        return ([version]$Latest -gt [version]$Current)
    }
    catch {
        # Some WinGet versions contain suffixes such as "1.2.3-beta".
        # Fall back to the leading numeric version (up to four components),
        # preserving the behavior of the original monolithic script.
        $latestMatch  = [regex]::Match($Latest, '^\s*(\d+(?:\.\d+){0,3})')
        $currentMatch = [regex]::Match($Current, '^\s*(\d+(?:\.\d+){0,3})')

        if (-not $latestMatch.Success -or -not $currentMatch.Success) {
            return $false
        }

        $latestNumeric  = $latestMatch.Groups[1].Value
        $currentNumeric = $currentMatch.Groups[1].Value

        try {
            return ([version]$latestNumeric -gt [version]$currentNumeric)
        }
        catch {
            $latestParts  = @($latestNumeric.Split('.')  | ForEach-Object { [int]$_ })
            $currentParts = @($currentNumeric.Split('.') | ForEach-Object { [int]$_ })
            $length = [Math]::Max($latestParts.Count, $currentParts.Count)

            for ($index = 0; $index -lt $length; $index++) {
                $latestPart  = if ($index -lt $latestParts.Count)  { $latestParts[$index] }  else { 0 }
                $currentPart = if ($index -lt $currentParts.Count) { $currentParts[$index] } else { 0 }

                if ($latestPart -gt $currentPart) { return $true }
                if ($latestPart -lt $currentPart) { return $false }
            }

            return $false
        }
    }
}

function Test-WinTunerPackageRoot {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)]
        [AllowEmptyString()]
        [string]$RootPackageFolder
    )

    $result = [ordered]@{
        IsValid    = $false
        ReasonCode = 'Unknown'
        Reason     = 'Package root validation did not complete.'
        FullPath   = $null
    }

    if ([string]::IsNullOrWhiteSpace($RootPackageFolder)) {
        $result['ReasonCode'] = 'InvalidRoot'
        $result['Reason'] = 'Package root folder is empty.'
        return [pscustomobject]$result
    }

    try {
        $fullPath = [System.IO.Path]::GetFullPath($RootPackageFolder.Trim())
    }
    catch {
        $result['ReasonCode'] = 'InvalidRoot'
        $result['Reason'] = "Package root folder is invalid: $($_.Exception.Message)"
        return [pscustomobject]$result
    }

    $result['FullPath'] = $fullPath

    if (Test-Path -LiteralPath $fullPath -PathType Leaf) {
        $result['ReasonCode'] = 'RootIsFile'
        $result['Reason'] = 'Package root points to a file instead of a directory.'
        return [pscustomobject]$result
    }

    $normalizedPath = $fullPath.TrimEnd(
        [System.IO.Path]::DirectorySeparatorChar,
        [System.IO.Path]::AltDirectorySeparatorChar
    )
    $volumeRoot = [System.IO.Path]::GetPathRoot($fullPath).TrimEnd(
        [System.IO.Path]::DirectorySeparatorChar,
        [System.IO.Path]::AltDirectorySeparatorChar
    )

    if ($normalizedPath.Equals($volumeRoot, [System.StringComparison]::OrdinalIgnoreCase)) {
        $result['ReasonCode'] = 'ProtectedRoot'
        $result['Reason'] = 'The selected package root cannot be a drive root.'
        return [pscustomobject]$result
    }

    $protectedPaths = @(
        [Environment]::GetFolderPath('Windows'),
        [Environment]::GetFolderPath('System'),
        $env:ProgramFiles,
        ${env:ProgramFiles(x86)}
    ) | Where-Object { -not [string]::IsNullOrWhiteSpace([string]$_) }

    foreach ($protectedPath in $protectedPaths) {
        try {
            $normalizedProtectedPath = [System.IO.Path]::GetFullPath([string]$protectedPath).TrimEnd(
                [System.IO.Path]::DirectorySeparatorChar,
                [System.IO.Path]::AltDirectorySeparatorChar
            )
        }
        catch {
            continue
        }

        if (
            $normalizedPath.Equals($normalizedProtectedPath, [System.StringComparison]::OrdinalIgnoreCase) -or
            $normalizedPath.StartsWith(
                $normalizedProtectedPath + [System.IO.Path]::DirectorySeparatorChar,
                [System.StringComparison]::OrdinalIgnoreCase
            )
        ) {
            $result['ReasonCode'] = 'ProtectedRoot'
            $result['Reason'] = 'The selected package root is a protected system directory.'
            return [pscustomobject]$result
        }
    }

    $result['IsValid'] = $true
    $result['ReasonCode'] = 'Valid'
    $result['Reason'] = 'Package root is valid.'
    return [pscustomobject]$result
}

function Test-WinTunerPackageArtifact {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)]
        [AllowEmptyString()]
        [string]$RootPackageFolder,

        [Parameter(Mandatory)]
        [AllowEmptyString()]
        [string]$PackageId,

        [Parameter(Mandatory)]
        [AllowEmptyString()]
        [string]$Version
    )

    $result = [ordered]@{
        IsValid      = $false
        ReasonCode   = 'Unknown'
        Reason       = 'Package artifact validation did not complete.'
        RootPath     = $null
        PackagePath  = $null
        MetadataPath = $null
        IntuneWinPath = $null
        FileName     = $null
        DisplayVersion = $null
    }


    foreach ($component in @(
        @{ Name = 'PackageId'; Value = $PackageId },
        @{ Name = 'Version'; Value = $Version }
    )) {
        $value = [string]$component.Value

        if (
            [string]::IsNullOrWhiteSpace($value) -or
            [System.IO.Path]::IsPathRooted($value) -or
            $value -in '.', '..' -or
            $value.IndexOfAny([System.IO.Path]::GetInvalidFileNameChars()) -ge 0
        ) {
            $result['ReasonCode'] = "Invalid$($component.Name)"
            $result['Reason'] = "$($component.Name) is not a safe package path component."
            return [pscustomobject]$result
        }
    }

    $rootValidation = Test-WinTunerPackageRoot -RootPackageFolder $RootPackageFolder
    $result['RootPath'] = $rootValidation.FullPath

    if (-not $rootValidation.IsValid) {
        $result['ReasonCode'] = $rootValidation.ReasonCode
        $result['Reason'] = $rootValidation.Reason
        return [pscustomobject]$result
    }

    $rootPath = $rootValidation.FullPath

    if (-not (Test-Path -LiteralPath $rootPath -PathType Container)) {
        $result['ReasonCode'] = 'RootNotFound'
        $result['Reason'] = 'Package root folder does not exist.'
        return [pscustomobject]$result
    }

    try {
        $packagePath = [System.IO.Path]::GetFullPath(
            [System.IO.Path]::Combine($rootPath, $PackageId, $Version)
        )
    }
    catch {
        $result['ReasonCode'] = 'InvalidPackagePath'
        $result['Reason'] = "Package directory path is invalid: $($_.Exception.Message)"
        return [pscustomobject]$result
    }

    $rootPrefix = $rootPath.TrimEnd(
        [System.IO.Path]::DirectorySeparatorChar,
        [System.IO.Path]::AltDirectorySeparatorChar
    ) + [System.IO.Path]::DirectorySeparatorChar

    if (-not $packagePath.StartsWith($rootPrefix, [System.StringComparison]::OrdinalIgnoreCase)) {
        $result['ReasonCode'] = 'InvalidPackagePath'
        $result['Reason'] = 'Package directory resolves outside the selected package root.'
        return [pscustomobject]$result
    }

    $result['PackagePath'] = $packagePath

    if (-not (Test-Path -LiteralPath $packagePath -PathType Container)) {
        $result['ReasonCode'] = 'PackageNotFound'
        $result['Reason'] = 'Package directory does not exist for the selected package and version.'
        return [pscustomobject]$result
    }

    $metadataPath = Join-Path -Path $packagePath -ChildPath 'win32LobApp.json'
    $result['MetadataPath'] = $metadataPath

    if (-not (Test-Path -LiteralPath $metadataPath -PathType Leaf)) {
        $result['ReasonCode'] = 'MetadataNotFound'
        $result['Reason'] = 'win32LobApp.json was not found in the package directory.'
        return [pscustomobject]$result
    }

    try {
        $metadata = Get-Content -LiteralPath $metadataPath -Raw -ErrorAction Stop |
            ConvertFrom-Json -ErrorAction Stop
    }
    catch {
        $result['ReasonCode'] = 'InvalidMetadata'
        $result['Reason'] = "win32LobApp.json could not be read: $($_.Exception.Message)"
        return [pscustomobject]$result
    }

    $fileName = ''
    if ($null -ne $metadata) {
        $fileNameProperty = $metadata.PSObject.Properties['fileName']
        if ($null -ne $fileNameProperty) {
            $fileName = ([string]$fileNameProperty.Value).Trim()
        }
    }

    if ([string]::IsNullOrWhiteSpace($fileName)) {
        $result['ReasonCode'] = 'MissingFileName'
        $result['Reason'] = 'win32LobApp.json does not contain a package filename.'
        return [pscustomobject]$result
    }

    $displayVersion = ''
    if ($null -ne $metadata) {
        $displayVersionProperty = $metadata.PSObject.Properties['displayVersion']
        if ($null -ne $displayVersionProperty) {
            $displayVersion = ([string]$displayVersionProperty.Value).Trim()
        }
    }

    $result['DisplayVersion'] = $displayVersion

    if ([string]::IsNullOrWhiteSpace($displayVersion)) {
        $result['ReasonCode'] = 'MissingDisplayVersion'
        $result['Reason'] = 'win32LobApp.json does not contain a display version.'
        return [pscustomobject]$result
    }

    if (-not $displayVersion.Equals($Version, [System.StringComparison]::OrdinalIgnoreCase)) {
        $result['ReasonCode'] = 'VersionMismatch'
        $result['Reason'] = "The package metadata version '$displayVersion' does not match selected version '$Version'."
        return [pscustomobject]$result
    }

    if (
        [System.IO.Path]::IsPathRooted($fileName) -or
        $fileName -ne [System.IO.Path]::GetFileName($fileName) -or
        $fileName.IndexOfAny([System.IO.Path]::GetInvalidFileNameChars()) -ge 0
    ) {
        $result['ReasonCode'] = 'InvalidFileName'
        $result['Reason'] = 'The package filename in win32LobApp.json is not a safe file name.'
        return [pscustomobject]$result
    }

    if (-not $fileName.EndsWith('.intunewin', [System.StringComparison]::OrdinalIgnoreCase)) {
        $result['ReasonCode'] = 'InvalidFileType'
        $result['Reason'] = 'The package filename in win32LobApp.json is not an .intunewin file.'
        return [pscustomobject]$result
    }

    $intuneWinPath = Join-Path -Path $packagePath -ChildPath $fileName
    $result['FileName'] = $fileName
    $result['IntuneWinPath'] = $intuneWinPath

    if (-not (Test-Path -LiteralPath $intuneWinPath -PathType Leaf)) {
        $result['ReasonCode'] = 'IntuneWinNotFound'
        $result['Reason'] = 'The exact .intunewin file referenced by win32LobApp.json was not found.'
        return [pscustomobject]$result
    }

    try {
        $intuneWinFile = Get-Item -LiteralPath $intuneWinPath -ErrorAction Stop
    }
    catch {
        $result['ReasonCode'] = 'IntuneWinNotReadable'
        $result['Reason'] = "The referenced .intunewin file could not be read: $($_.Exception.Message)"
        return [pscustomobject]$result
    }

    if ($intuneWinFile.Length -le 0) {
        $result['ReasonCode'] = 'IntuneWinEmpty'
        $result['Reason'] = 'The referenced .intunewin file is empty.'
        return [pscustomobject]$result
    }

    if (($intuneWinFile.Attributes -band [System.IO.FileAttributes]::ReparsePoint) -ne 0) {
        $result['ReasonCode'] = 'IntuneWinReparsePoint'
        $result['Reason'] = 'The referenced .intunewin file is a reparse point and cannot be trusted.'
        return [pscustomobject]$result
    }

    $result['IsValid'] = $true
    $result['ReasonCode'] = 'Valid'
    $result['Reason'] = 'Package metadata and the referenced .intunewin file are valid.'
    return [pscustomobject]$result
}

function Get-WinTunerUpdateActionState {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)]
        [bool]$Connected,

        [Parameter(Mandatory)]
        [bool]$IsBusy,

        [Parameter(Mandatory)]
        [ValidateRange(0, [int]::MaxValue)]
        [int]$CandidateCount,

        [Parameter(Mandatory)]
        [ValidateRange(0, [int]::MaxValue)]
        [int]$CheckedCount,

        [bool]$IsScanRunning = $false,

        [bool]$CancelRequested = $false,
        [int]$EligibleAllCount = -1,
        [int]$EligibleCheckedCount = -1,
        [int]$SelectableCount = -1
    )

    $effectiveCheckedCount = [Math]::Min($CheckedCount, $CandidateCount)
    $allCount = if ($EligibleAllCount -lt 0) { $CandidateCount } else { [Math]::Min($EligibleAllCount, $CandidateCount) }
    $checkedAllowed = if ($EligibleCheckedCount -lt 0) { $effectiveCheckedCount } else { [Math]::Min($EligibleCheckedCount, $effectiveCheckedCount) }
    $selectable = if ($SelectableCount -lt 0) { $CandidateCount } else { [Math]::Min($SelectableCount, $CandidateCount) }
    $canInteract = $Connected -and -not $IsBusy
    $canCancelScan = $Connected -and $IsBusy -and $IsScanRunning -and -not $CancelRequested

    return [pscustomobject]@{
        CanSearch         = $canInteract -or $canCancelScan
        SearchButtonText  = if ($IsScanRunning) {
            if ($CancelRequested) { 'Cancelling...' } else { 'Cancel Scan' }
        } else {
            'Search Updates'
        }
        CanCheckAll       = $canInteract -and $selectable -gt 0 -and $checkedAllowed -lt $selectable
        CanUncheckAll     = $canInteract -and $effectiveCheckedCount -gt 0
        CanUpdateSelected = $canInteract -and $checkedAllowed -gt 0
        CanUpdateAll      = $canInteract -and $allCount -gt 0
        CanLogout         = $canInteract
    }
}

function Get-WinTunerDiscoveryActionState {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)]
        [bool]$Connected,

        [Parameter(Mandatory)]
        [bool]$IsScanning,

        [Parameter(Mandatory)]
        [bool]$CancelRequested,

        [Parameter(Mandatory)]
        [bool]$IsDeploying,

        [Parameter(Mandatory)]
        [ValidateRange(0, [int]::MaxValue)]
        [int]$ResultCount,

        [Parameter(Mandatory)]
        [ValidateRange(0, [int]::MaxValue)]
        [int]$CheckedCount,

        [bool]$IsOtherOperationActive = $false
    )

    $effectiveCheckedCount = [Math]::Min($CheckedCount, $ResultCount)
    $isIdle = $Connected -and -not $IsScanning -and -not $IsDeploying -and -not $IsOtherOperationActive

    return [pscustomobject]@{
        CanScan       = $Connected -and -not $IsDeploying -and -not $CancelRequested -and -not $IsOtherOperationActive
        CanDeploy     = $isIdle -and $effectiveCheckedCount -gt 0
        CanExport     = $isIdle -and $ResultCount -gt 0
        CanCheckAll   = $isIdle -and $ResultCount -gt 0 -and $effectiveCheckedCount -lt $ResultCount
        CanUncheckAll = $isIdle -and $effectiveCheckedCount -gt 0
    }
}

function Get-WinTunerSupersededActionState {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)]
        [bool]$Connected,

        [Parameter(Mandatory)]
        [bool]$IsBusy,

        [Parameter(Mandatory)]
        [ValidateRange(0, [int]::MaxValue)]
        [int]$ResultCount,

        [Parameter(Mandatory)]
        [int]$SelectedIndex
    )

    $canInteract = $Connected -and -not $IsBusy
    $hasSelection = $SelectedIndex -ge 0 -and $SelectedIndex -lt $ResultCount

    return [pscustomobject]@{
        CanSearch         = $canInteract
        CanDeleteSelected = $canInteract -and $hasSelection
        CanDeleteAll      = $canInteract -and $ResultCount -gt 0
        CanLogout         = $canInteract
    }
}

function Get-WinTunerPackageSearchActionState {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)]
        [bool]$IsBusy,

        [Parameter(Mandatory)]
        [ValidateRange(0, [int]::MaxValue)]
        [int]$ResultCount,

        [Parameter(Mandatory)]
        [int]$SelectedIndex
    )

    $hasSelection = $SelectedIndex -ge 0 -and $SelectedIndex -lt $ResultCount
    $canInteractWithSelection = -not $IsBusy -and $hasSelection

    return [pscustomobject]@{
        CanSearch         = -not $IsBusy
        CanEditQuery      = -not $IsBusy
        CanSelectResult   = -not $IsBusy -and $ResultCount -gt 0
        CanSelectVersion  = $canInteractWithSelection
        CanCreatePackage  = $canInteractWithSelection
    }
}

Export-ModuleMember -Function Initialize-WinTunerDependency, Test-IsNewerVersion, Test-WinTunerPackageRoot, Test-WinTunerPackageArtifact, Get-WinTunerUpdateActionState, Get-WinTunerDiscoveryActionState, Get-WinTunerSupersededActionState, Get-WinTunerPackageSearchActionState
