# WinTuner GUI by Manuel Höfler
# v0.10.11 – Hotfix: $progressBar/$statusLabel/$outputBox als $script: Variablen für BackgroundWorker-Closures
# v0.10.10 – Hotfix: Invoke-AsyncOperation Closure-Bug – $progressBar war $null in RunWorkerCompleted
# v0.10.9 – Hotfix: ProgressBar Maximum-Reset an allen Stellen + graceful "not found" bei Remove
# v0.10.8 – Hotfix: Update-Check status feedback & checkUpdateButton re-enable after async
# v0.10.7 – Fix: Phase 5 – error handling, security, module import guard
# v0.10.6 – Fix: Phase 4 – performance improvements & code quality
# v0.10.5 – Fix: Phase 3 – UX improvements, ProgressBar crash hotfix, batch update summary
# v0.10.4 – Fix: Phase 2 – async update check, disconnect timeout, dead code removal
# v0.10.3 – Fix: Phase 1 critical bugfixes – error handling & logging consistency
# v0.10.2 – Fix: Remove updated apps immediately from update list
# v0.10.1 – Fix: Synchronize RememberMe checkboxes (login page ↔ Settings tab)
# v0.10.0 – Phase 6: Login/Logout improvements & recent users ComboBox
# --- PowerShell version gate (runs on PS<7 without parsing the main body) ---
try { $psMajor = $PSVersionTable.PSVersion.Major } catch { $psMajor = 0 }
if ($psMajor -lt 7) {
    try { Add-Type -AssemblyName System.Windows.Forms -ErrorAction SilentlyContinue } catch {}
    [void][System.Windows.Forms.MessageBox]::Show(
        "This script requires PowerShell 7 or higher. Please upgrade your PowerShell version to continue.",
        "PowerShell Version Error",
        [System.Windows.Forms.MessageBoxButtons]::OK,
        [System.Windows.Forms.MessageBoxIcon]::Error
    )
    return
}

Add-Type -AssemblyName System.Windows.Forms
Add-Type -AssemblyName System.Drawing

# Enable visual styles BEFORE creating controls
[System.Windows.Forms.Application]::EnableVisualStyles()

# Configure error handling for WinForms event handlers
# Suppress Write-* cmdlet errors that occur from non-pipeline threads
$WarningPreference = 'SilentlyContinue'
$InformationPreference = 'SilentlyContinue'
$VerbosePreference = 'SilentlyContinue'
$DebugPreference = 'SilentlyContinue'
$ProgressPreference = 'SilentlyContinue'

# Redirect all output streams to prevent threading issues
# Note: '*:ProgressAction' is intentionally omitted here — using a wildcard for ProgressAction
# can corrupt URI parameter binding in Invoke-WebRequest/Invoke-RestMethod on some PS7 builds.
# $ProgressPreference = 'SilentlyContinue' (set above) already suppresses progress output globally.
$PSDefaultParameterValues = @{
  '*:WarningAction' = 'SilentlyContinue'
  '*:InformationAction' = 'SilentlyContinue'
  '*:Verbose' = $false
  '*:Debug' = $false
}

# ============================================================
# Script configuration – central place for all script-scoped
# constants and mutable state variables
# ============================================================

# --- Application metadata ---
$script:appVersion  = "0.10.29"

# Bootstrap release dependencies and keep them synchronized with the GUI release.
$requiredReleaseFiles = @(
  'Modules/WinTuner.AppUpdate.psm1',
  'Modules/WinTuner.Retry.psm1',
  'Modules/WinTuner.UpdateHistory.psm1',
  'Modules/WinTuner.UpdateRules.psm1',
  'Modules/WinTuner.TenantProfiles.psm1',
  'Modules/WinTuner.InstallationStatus.psm1',
  'Modules/WinTuner.PackageList.psm1',
  'Modules/WinTuner.Authentication.psm1',
  'Modules/WinTuner.Connection.psm1',
  'Modules/WinTuner.Core.psm1',
  'Modules/WinTuner.DiscoveryDeployment.psm1',
  'Modules/WinTuner.DiscoveryScan.psm1',
  'Modules/WinTuner.PackageBuild.psm1',
  'Modules/WinTuner.PackageUpload.psm1',
  'Modules/WinTuner.Winget.psm1',
  'Modules/WinTuner.UpdateScan.psm1',
  'Modules/WinTuner.Settings.psm1',
  'Modules/WinTuner.Logging.psm1',
  'Modules/WinTuner.Intune.psm1',
  'Modules/WinTuner.SupersededRemoval.psm1',
  'Workers/WinTuner.DiscoveryWorker.ps1'
)

$releaseMarkerPath = Join-Path $PSScriptRoot '.wintuner-release-version'
$installedReleaseVersion = $null

if (Test-Path $releaseMarkerPath) {
  try {
    $installedReleaseVersion = (Get-Content $releaseMarkerPath -Raw -ErrorAction Stop).Trim()
  } catch {
    $installedReleaseVersion = $null
  }
}

$isDevelopmentCheckout = Test-Path (Join-Path $PSScriptRoot '.git')

$missingReleaseFiles = @(
  $requiredReleaseFiles | Where-Object {
    -not (Test-Path (Join-Path $PSScriptRoot $_))
  }
)

if ($isDevelopmentCheckout -and $missingReleaseFiles.Count -gt 0) {
  try {
    Add-Type -AssemblyName System.Windows.Forms -ErrorAction SilentlyContinue

    [void][System.Windows.Forms.MessageBox]::Show(
      "WinTuner development checkout is missing required local files:`n`n$($missingReleaseFiles -join "`n")",
      "WinTuner Development Error",
      [System.Windows.Forms.MessageBoxButtons]::OK,
      [System.Windows.Forms.MessageBoxIcon]::Error
    )
  } catch {}

  return
}

$refreshAllReleaseFiles = (
  -not $isDevelopmentCheckout -and
  ($installedReleaseVersion -ne $script:appVersion)
)

$releaseFilesToDownload = if ($isDevelopmentCheckout) {
  @()
} elseif ($refreshAllReleaseFiles) {
  @($requiredReleaseFiles)
} else {
  @($missingReleaseFiles)
}

if ($releaseFilesToDownload.Count -gt 0) {
  try {
    $releaseTag = "v$($script:appVersion)"
    $rawBaseUrl = "https://raw.githubusercontent.com/manuelhoefler17-gif/WinTuner-GUI/$releaseTag"

    foreach ($relativePath in $releaseFilesToDownload) {
      $targetPath = Join-Path $PSScriptRoot $relativePath
      $targetDirectory = Split-Path -Parent $targetPath

      if (-not (Test-Path $targetDirectory)) {
        New-Item -ItemType Directory -Path $targetDirectory -Force | Out-Null
      }

      $downloadUrl = "$rawBaseUrl/$($relativePath -replace '\\','/')"
      $tempPath = "$targetPath.download-$PID-$([guid]::NewGuid().ToString('N'))"

      try {
        $savedDefaults = $PSDefaultParameterValues.Clone()

        try {
          $PSDefaultParameterValues = @{}

          Invoke-WebRequest `
            -Uri $downloadUrl `
            -OutFile $tempPath `
            -Headers @{ 'User-Agent' = "WinTuner-GUI/$($script:appVersion)" } `
            -TimeoutSec 30 `
            -UseBasicParsing `
            -ErrorAction Stop
        } finally {
          $PSDefaultParameterValues = $savedDefaults
        }

        if (-not (Test-Path $tempPath)) {
          throw "Bootstrap download did not create a file for $relativePath"
        }

        $downloadedFile = Get-Item $tempPath -ErrorAction Stop

        if ($downloadedFile.Length -lt 100) {
          throw "Bootstrap download for $relativePath is unexpectedly small ($($downloadedFile.Length) bytes)"
        }

        $downloadedContent = Get-Content $tempPath -Raw -ErrorAction Stop
        $parseTokens = $null
        $parseErrors = $null

        [void][System.Management.Automation.Language.Parser]::ParseInput(
          $downloadedContent,
          [ref]$parseTokens,
          [ref]$parseErrors
        )

        if ($parseErrors.Count -gt 0) {
          throw "Bootstrap download for $relativePath contains invalid PowerShell syntax: $($parseErrors[0].Message)"
        }

        Move-Item -Path $tempPath -Destination $targetPath -Force
      } catch {
        Remove-Item $tempPath -Force -ErrorAction SilentlyContinue
        throw
      }
    }

    # Only mark the release as installed after every dependency completed successfully.
    $markerTempPath = "$releaseMarkerPath.download-$PID-$([guid]::NewGuid().ToString('N'))"

    try {
      [System.IO.File]::WriteAllText(
        $markerTempPath,
        $script:appVersion,
        [System.Text.UTF8Encoding]::new($false)
      )

      Move-Item -Path $markerTempPath -Destination $releaseMarkerPath -Force
    } catch {
      Remove-Item $markerTempPath -Force -ErrorAction SilentlyContinue
      throw
    }
  } catch {
    try {
      Add-Type -AssemblyName System.Windows.Forms -ErrorAction SilentlyContinue

      [void][System.Windows.Forms.MessageBox]::Show(
        "WinTuner GUI could not download required release files.`n`n$($_.Exception.Message)",
        "WinTuner Update Error",
        [System.Windows.Forms.MessageBoxButtons]::OK,
        [System.Windows.Forms.MessageBoxIcon]::Error
      )
    } catch {}

    return
  }
}
# Load WinTuner core helpers
$coreModulePath = Join-Path $PSScriptRoot 'Modules\WinTuner.Core.psm1'
Import-Module $coreModulePath -Force

# Load authentication configuration helpers
$authenticationModulePath = Join-Path $PSScriptRoot 'Modules\WinTuner.Authentication.psm1'
Import-Module $authenticationModulePath -Force
# Load WinTuner WinGet helpers
$wingetModulePath = Join-Path $PSScriptRoot 'Modules\WinTuner.Winget.psm1'
Import-Module $wingetModulePath -Force

# Load WinTuner settings helpers
$settingsModulePath = Join-Path $PSScriptRoot 'Modules\WinTuner.Settings.psm1'
Import-Module $settingsModulePath -Force

# Load WinTuner logging helpers
$loggingModulePath = Join-Path $PSScriptRoot 'Modules\WinTuner.Logging.psm1'
Import-Module $loggingModulePath -Force

# Load WinTuner Intune / Graph helpers
$intuneModulePath = Join-Path $PSScriptRoot 'Modules\WinTuner.Intune.psm1'
Import-Module $intuneModulePath -Force
Import-Module (Join-Path $PSScriptRoot 'Modules\WinTuner.UpdateHistory.psm1') -Force
Import-Module (Join-Path $PSScriptRoot 'Modules\WinTuner.AppUpdate.psm1') -Force
Import-Module (Join-Path $PSScriptRoot 'Modules\WinTuner.UpdateRules.psm1') -Force
Import-Module (Join-Path $PSScriptRoot 'Modules\WinTuner.TenantProfiles.psm1') -Force
$script:activeTenantProfile = $null
$script:tenantProfileError = ''
$script:updateRules = @()
$script:updateRulesTenant = ''
$script:updateRulesError = ''

# Initialize file logging. The GUI output box is attached after it is created.
Initialize-WinTunerLogging -BasePath $PSScriptRoot
$script:repoOwner = "manuelhoefler17-gif"
$script:repoName = "WinTuner-GUI"
$script:githubRepo  = "$($script:repoOwner)/$($script:repoName)"
$script:githubApiUrl = "https://api.github.com/repos/$($script:repoOwner)/$($script:repoName)/releases/latest"
$script:skipLowValueWingetCandidates = $false  # keep all discovered apps; persistent caches handle repeated scans

# --- Runtime state (set during execution) ---
# $script:isConnected      – whether the user is logged in to a tenant
# $script:currentUserUpn   – UPN of the currently logged-in user
# $script:builtVersions    – caches effective or validated package versions per PackageId
# $script:wingetVersionCache – in-memory cache for winget version lookups
# $script:versionCachePath – path to the on-disk version cache JSON file
# $script:isDarkMode       – current theme state (true = dark)
# $script:currentTheme     – active theme hashtable (darkTheme or lightTheme)
# $script:asyncResult      – last result from Invoke-AsyncOperation
# $script:diskCache        – in-memory copy of the on-disk version cache (loaded once)
# $script:diskCacheLoaded  – whether $script:diskCache has been populated from disk

# Version comparison helper: returns $true if Latest > Current



function Test-AppUpdateAvailable {
  $result = [pscustomobject]@{
    UpdateAvailable = $false
    LatestVersion   = $null
    DownloadUrl     = $null
    HashUrl         = $null
    ReleaseUrl      = $null
    ReleaseNotes    = $null
    ErrorMessage    = $null
  }

  try {
    Write-Log "[Update] Prüfe auf neue Version..."

    $releaseInfo = Invoke-RestMethod -Uri $script:githubApiUrl -Method Get -ErrorAction Stop

    $latestVersionTag = [string]$releaseInfo.tag_name
    $latestVersionTag = $latestVersionTag -replace '[^0-9.]', ''
    if ([string]::IsNullOrWhiteSpace($latestVersionTag)) {
      throw "Release enthält keine gültige Versionsnummer (tag_name)."
    }

    $latestVersion = [version]$latestVersionTag
    $currentVersion = [version]$script:appVersion

    $result.LatestVersion = $latestVersion.ToString()
    $result.ReleaseUrl    = $releaseInfo.html_url
    $result.ReleaseNotes  = $releaseInfo.body

    $scriptFileName = if ($PSCommandPath) { [System.IO.Path]::GetFileName($PSCommandPath) } else { 'WinTuner_GUI.ps1' }
    $asset = $releaseInfo.assets | Where-Object { $_.name -like "*$scriptFileName*" } | Select-Object -First 1
    if (-not $asset) {
      $asset = $releaseInfo.assets | Where-Object { $_.name -like '*.ps1' } | Select-Object -First 1
    }
    if ($asset) { $result.DownloadUrl = $asset.browser_download_url }

    $shaAsset = $releaseInfo.assets | Where-Object { $_.name -like '*.sha256' } | Select-Object -First 1
    if ($shaAsset) { $result.HashUrl = $shaAsset.browser_download_url }

    if ($latestVersion -gt $currentVersion) {
      $result.UpdateAvailable = $true
      Write-Log "[*] Neue Version verfügbar: $latestVersion"
    } else {
      Write-Log "[√] Skript ist aktuell."
    }
  } catch {
    $result.ErrorMessage = $_.Exception.Message
    Write-Log "Update-Check konnte nicht durchgeführt werden: $($_.Exception.Message)"
  }

  return $result
}

function Invoke-AsyncUpdateCheck {
  param(
    [Parameter(Mandatory=$true)]
    [scriptblock]$OnComplete,

    [string]$StatusText = "Checking for updates..."
  )

  Update-Status $StatusText
  Write-Log "[Update] Prüfe asynchron auf neue Version..."

  $progressControl = $null
  if ($script:progressBar -is [System.Windows.Forms.ProgressBar] -and -not $script:progressBar.IsDisposed) {
    $progressControl = $script:progressBar
    try {
      $progressControl.Style = [System.Windows.Forms.ProgressBarStyle]::Marquee
      $progressControl.MarqueeAnimationSpeed = 30
      $progressControl.Visible = $true
    } catch {
      Write-LogSafe "Async update progress warning: $($_.Exception.Message)"
    }
  }

  $httpClient = [System.Net.Http.HttpClient]::new()
  $httpClient.Timeout = [TimeSpan]::FromSeconds(15)
  $httpClient.DefaultRequestHeaders.UserAgent.ParseAdd("WinTuner-GUI/$($script:appVersion)")

  $requestTask = $httpClient.GetStringAsync($script:githubApiUrl)

  # Capture primitive values before GetNewClosure creates its own script scope.
  $currentAppVersion = [string]$script:appVersion

  $timer = New-Object System.Windows.Forms.Timer
  $timer.Interval = 100

  $tickHandler = {
    param($sender, $e)

    if (-not $requestTask.IsCompleted) {
      return
    }

    $sender.Stop()

    $result = [pscustomobject]@{
      UpdateAvailable = $false
      LatestVersion   = $null
      DownloadUrl     = $null
      HashUrl         = $null
      ReleaseUrl      = $null
      ReleaseNotes    = $null
      ErrorMessage    = $null
    }

    try {
      if ($requestTask.IsCanceled) {
        throw "GitHub update request was canceled."
      }

      if ($requestTask.IsFaulted) {
        $exception = $requestTask.Exception

        if ($exception.InnerException) {
          throw $exception.InnerException
        }

        throw $exception
      }

      $json = $requestTask.GetAwaiter().GetResult()
      $releaseInfo = $json | ConvertFrom-Json -ErrorAction Stop

      $latestVersionTag = [string]$releaseInfo.tag_name
      $latestVersionTag = $latestVersionTag -replace '[^0-9.]', ''

      if ([string]::IsNullOrWhiteSpace($latestVersionTag)) {
        throw "Release enthält keine gültige Versionsnummer (tag_name)."
      }

      $latestVersion = [version]$latestVersionTag
      $currentVersion = [version]$currentAppVersion

      $result.LatestVersion = $latestVersion.ToString()
      $result.ReleaseUrl    = $releaseInfo.html_url
      $result.ReleaseNotes  = $releaseInfo.body

      $scriptFileName = if ($PSCommandPath) {
        [System.IO.Path]::GetFileName($PSCommandPath)
      } else {
        'WinTuner_GUI.ps1'
      }

      $asset = $releaseInfo.assets |
        Where-Object { $_.name -like "*$scriptFileName*" } |
        Select-Object -First 1

      if (-not $asset) {
        $asset = $releaseInfo.assets |
          Where-Object { $_.name -like '*.ps1' } |
          Select-Object -First 1
      }

      if ($asset) {
        $result.DownloadUrl = $asset.browser_download_url
      }

      $shaAsset = $releaseInfo.assets |
        Where-Object { $_.name -like '*.sha256' } |
        Select-Object -First 1

      if ($shaAsset) {
        $result.HashUrl = $shaAsset.browser_download_url
      }

      if ($latestVersion -gt $currentVersion) {
        $result.UpdateAvailable = $true
        Write-Log "[*] Neue Version verfügbar: $latestVersion"
      } else {
        Write-Log "[√] Skript ist aktuell."
      }
    } catch {
      $result.ErrorMessage = $_.Exception.Message
      Write-Log "Async update check failed: $($_.Exception.Message)"
    } finally {
      try {
        $httpClient.Dispose()
      } catch {}

      try {
        if ($progressControl -and -not $progressControl.IsDisposed) {
          $progressControl.Style = [System.Windows.Forms.ProgressBarStyle]::Continuous
          $progressControl.Value = 0
          $progressControl.Visible = $false
        }
      } catch {
        Write-LogSafe "Async update progress cleanup warning: $($_.Exception.Message)"
      }

      try {
        & $OnComplete $result
      } catch {
        Write-LogSafe "Async update completion callback error: $($_.Exception.Message)"
      }

      try {
        $sender.Dispose()
      } catch {}
    }
  }.GetNewClosure()

  $timer.Add_Tick($tickHandler)
  $timer.Start()
}
function Invoke-AppSelfUpdate {
  param(
    [Parameter(Mandatory=$true)]
    [string]$DownloadUrl,
    [string]$HashUrl = $null
  )

  $tempFile = $null
  $backupPath = $null
  $scriptReplaced = $false

  try {
    # Determine current script path
    $currentPath = $null
    if ($PSCommandPath) {
      $currentPath = $PSCommandPath
    } elseif ($MyInvocation.ScriptName) {
      $currentPath = $MyInvocation.ScriptName
    } else {
      $sfd = New-Object System.Windows.Forms.SaveFileDialog
      $sfd.Title = "Save updated WinTuner GUI"
      $sfd.Filter = "PowerShell Script (*.ps1)|*.ps1"
      $sfd.FileName = "WinTuner_GUI.ps1"

      if ($sfd.ShowDialog() -eq [System.Windows.Forms.DialogResult]::OK) {
        $currentPath = $sfd.FileName
      } else {
        Write-Log "Update canceled: no save path selected"
        return $false
      }
    }

    $currentPath = [System.IO.Path]::GetFullPath($currentPath)

    Write-Log "Downloading update from: $DownloadUrl"
    Update-Status "Downloading update..."

    $tempFile = [System.IO.Path]::GetTempFileName() + ".ps1"

    # Temporarily clear PSDefaultParameterValues to prevent parameter binding conflicts.
    $savedDefaults = $PSDefaultParameterValues.Clone()
    try {
      $PSDefaultParameterValues = @{}
      $headers = @{ 'User-Agent' = 'WinTuner-GUI-UpdateCheck' }

      Invoke-WebRequest `
        -Uri $DownloadUrl `
        -OutFile $tempFile `
        -Headers $headers `
        -TimeoutSec 60 `
        -UseBasicParsing `
        -ErrorAction Stop
    } finally {
      $PSDefaultParameterValues = $savedDefaults
    }

    # Validate download.
    if (-not (Test-Path $tempFile)) {
      throw "Download failed: temp file not found"
    }

    $fileSize = (Get-Item $tempFile).Length

    if ($fileSize -lt 1000) {
      throw "Download failed: file too small ($fileSize bytes)"
    }

    $content = Get-Content $tempFile -Raw -ErrorAction Stop

    if ($content -notmatch 'WinTuner GUI') {
      throw "Download validation failed: file doesn't appear to be WinTuner GUI"
    }

    # Validate PowerShell syntax before replacing the running script.
    $parseTokens = $null
    $parseErrors = $null

    [void][System.Management.Automation.Language.Parser]::ParseInput(
      $content,
      [ref]$parseTokens,
      [ref]$parseErrors
    )

    if ($parseErrors.Count -gt 0) {
      throw "Downloaded update contains invalid PowerShell syntax: $($parseErrors[0].Message)"
    }

    # SHA256 integrity check.
    if ($HashUrl) {
      $hashMismatch = $false

      try {
        Write-Log "Verifying SHA256 integrity..."

        $savedDefaults2 = $PSDefaultParameterValues.Clone()

        try {
          $PSDefaultParameterValues = @{}

          $expectedHash = (
            Invoke-RestMethod `
              -Uri $HashUrl `
              -TimeoutSec 15 `
              -ErrorAction Stop
          ).Trim().ToUpper()
        } finally {
          $PSDefaultParameterValues = $savedDefaults2
        }

        $expectedHash = ($expectedHash -split '\s+')[0].ToUpper()
        $actualHash = (Get-FileHash $tempFile -Algorithm SHA256).Hash.ToUpper()

        if ($actualHash -ne $expectedHash) {
          $hashMismatch = $true
          throw "SHA256 mismatch: download may be corrupt or tampered! Expected: $expectedHash, Got: $actualHash"
        }

        Write-Log "SHA256 verified OK: $actualHash"
      } catch {
        if ($hashMismatch) {
          throw
        }

        Write-Log "Warning: SHA256 check skipped (could not fetch hash): $($_.Exception.Message)"
      }
    }

    Write-Log "Download complete ($fileSize bytes). Replacing script..."

    # Create backup. A valid backup is required before replacing the script.
    $backupPath = "$currentPath.backup"

    Copy-Item `
      -Path $currentPath `
      -Destination $backupPath `
      -Force `
      -ErrorAction Stop

    Write-Log "Backup created: $backupPath"

    # Replace current script.
    Move-Item `
      -Path $tempFile `
      -Destination $currentPath `
      -Force `
      -ErrorAction Stop

    $tempFile = $null
    $scriptReplaced = $true

    Write-Log "Script replaced successfully. Starting updated version..."
    Update-Status "Update installed. Restarting..."

    # Start the updated script using the same PowerShell 7 host.
    $pwshPath = Join-Path $PSHOME 'pwsh.exe'

    if (-not (Test-Path $pwshPath)) {
      throw "PowerShell 7 executable not found: $pwshPath"
    }

    $startInfo = [System.Diagnostics.ProcessStartInfo]::new()
    $startInfo.FileName = $pwshPath
    $startInfo.UseShellExecute = $false
    [void]$startInfo.ArgumentList.Add('-NoProfile')
    [void]$startInfo.ArgumentList.Add('-ExecutionPolicy')
    [void]$startInfo.ArgumentList.Add('Bypass')
    [void]$startInfo.ArgumentList.Add('-File')
    [void]$startInfo.ArgumentList.Add($currentPath)

    $newProcess = [System.Diagnostics.Process]::Start($startInfo)

    if (-not $newProcess) {
      throw "Updated WinTuner process could not be started"
    }

    Write-Log "Updated WinTuner started successfully. PID: $($newProcess.Id)"

    return $true

  } catch {
    $updateError = $_.Exception.Message
    $rollbackMessage = $null

    Write-Log "Self-update failed: $updateError"

    if ($tempFile -and (Test-Path $tempFile)) {
      Remove-Item $tempFile -Force -ErrorAction SilentlyContinue
    }

    if ($scriptReplaced) {
      if ($backupPath -and (Test-Path $backupPath)) {
        try {
          Write-Log "Update failed after script replacement. Rolling back from backup..."

          Copy-Item `
            -Path $backupPath `
            -Destination $currentPath `
            -Force `
            -ErrorAction Stop

          $rollbackMessage = "The previous WinTuner version was restored automatically."
          Write-Log "Rollback completed successfully: $currentPath"
        } catch {
          $rollbackError = $_.Exception.Message
          $rollbackMessage = "Automatic rollback also failed: $rollbackError"
          Write-Log "CRITICAL: Automatic rollback failed: $rollbackError"
        }
      } else {
        $rollbackMessage = "The script was replaced, but no backup was available for rollback."
        Write-Log "CRITICAL: Script was replaced but backup is unavailable."
      }
    }

    $errorMessage = "Update failed: $updateError"

    if ($rollbackMessage) {
      $errorMessage += "`n`n$rollbackMessage"
    }

    $errorMessage += "`n`nYou can update manually from:`nhttps://github.com/$($script:githubRepo)/releases/latest"

    [void][System.Windows.Forms.MessageBox]::Show(
      $errorMessage,
      "Update Failed",
      [System.Windows.Forms.MessageBoxButtons]::OK,
      [System.Windows.Forms.MessageBoxIcon]::Error
    )

    return $false
  }
}

function Invoke-UpdateCheckFeedback {
  param(
    [object]$UpdateResult,
    [ValidateSet('Manual','Startup')]
    [string]$Context = 'Manual'
  )

  # Safe logger: works in normal scope and BackgroundWorker closures where Write-Log may not be visible
  $_SafeLog = {
    param([string]$Msg)
    $logCmd = Get-Command -Name 'Write-Log' -CommandType Function -ErrorAction SilentlyContinue
    if ($logCmd) { & $logCmd $Msg }
    else {
      try {
        $base = if ($PSScriptRoot) { $PSScriptRoot } else { [Environment]::GetFolderPath('LocalApplicationData') }
        $lp   = Join-Path $base 'WinTuner_GUI.log'
        Add-Content -Path $lp -Value "$(Get-Date -Format 'yyyy-MM-dd HH:mm:ss') - $Msg" -Encoding utf8 -ErrorAction SilentlyContinue
      } catch {}
    }
  }

  $setStatus = {
    param([string]$Text)
    try {
      $statusCmd = Get-Command -Name 'Update-Status' -CommandType Function -ErrorAction SilentlyContinue
      if ($statusCmd) { & $statusCmd $Text }
      elseif (-not [string]::IsNullOrWhiteSpace($Text)) { & $_SafeLog "Status fallback: $Text" }
    } catch {}
  }.GetNewClosure()

  $isManual = ($Context -eq 'Manual')
  $errorDetail = if ($UpdateResult -and $UpdateResult.Error) { $UpdateResult.Error } `
                 elseif ($UpdateResult -and $UpdateResult.ErrorMessage) { $UpdateResult.ErrorMessage } `
                 else { $null }

  if ($errorDetail) {
    if ($isManual) {
      [System.Windows.Forms.MessageBox]::Show(
        "Could not check for updates.`n`nError: $errorDetail`n`nCheck your internet connection and try again.",
        "Update Check Failed",
        [System.Windows.Forms.MessageBoxButtons]::OK,
        [System.Windows.Forms.MessageBoxIcon]::Warning
      )
    }
    & $setStatus "Update check failed (v$($script:appVersion)) – check internet connection"
    return
  }

  if ($UpdateResult -and $UpdateResult.LatestVersion -and (Test-IsNewerVersion -Latest $UpdateResult.LatestVersion -Current $script:appVersion)) {
    & $setStatus "Update available: v$($UpdateResult.LatestVersion)"
    try {
      $msg  = "A new version of WinTuner GUI is available!`n`n"
      $msg += "Current version: v$($script:appVersion)`n"
      $msg += "Latest version:  v$($UpdateResult.LatestVersion)`n`n"

      if ($UpdateResult.DownloadUrl) {
        $msg += "Do you want to download and install the update now?`n`n"
        $msg += "(A backup of your current version will be created)"

        $answer = [System.Windows.Forms.MessageBox]::Show(
          $msg,
          "Update Available",
          [System.Windows.Forms.MessageBoxButtons]::YesNo,
          [System.Windows.Forms.MessageBoxIcon]::Information
        )

        if ($answer -eq [System.Windows.Forms.DialogResult]::Yes) {
          & $setStatus "Downloading update..."

          $success = Invoke-AppSelfUpdate -DownloadUrl $UpdateResult.DownloadUrl -HashUrl $UpdateResult.HashUrl

          if ($success) {
            & $setStatus "Update installed successfully. Restarting WinTuner..."
            $form.Close()
          } else {
            & $setStatus "Update download/install failed. See log for details."
          }
        } else {
          if ($isManual) {
            & $setStatus "Update postponed by user"
          } else {
            & $setStatus "Update available: v$($UpdateResult.LatestVersion) - Go to Settings to update later."
          }
        }
      } else {
        & $setStatus "Update available: v$($UpdateResult.LatestVersion) (manual download required)"
        $msg += "No direct download available for this release.`n"
        $msg += "Please download manually from:`n$($UpdateResult.ReleaseUrl)"

        [System.Windows.Forms.MessageBox]::Show(
          $msg,
          "Update Available",
          [System.Windows.Forms.MessageBoxButtons]::OK,
          [System.Windows.Forms.MessageBoxIcon]::Information
        )
      }
    } catch {
      Write-Log "$Context update dialog error: $($_.Exception.Message)"
      & $setStatus "Update check completed (dialog error). See log for details."
    }
    return
  }

  $latestVer = if ($UpdateResult -and $UpdateResult.LatestVersion) { $UpdateResult.LatestVersion } else { $null }
  if (-not $latestVer) {
    # Retry once synchronously when async callback returned incomplete/empty payload.
    # NOTE: this closure may run inside a BackgroundWorker RunWorkerCompleted delegate where
    # Write-Log is not in scope. Use $_SafeLog (captured via GetNewClosure) for all logging here.
    if (-not ($UpdateResult -and $UpdateResult.ErrorMessage)) {
      & $_SafeLog "Update check returned no version and no error. Retrying once synchronously..."
      $retryResult = $null
      $retryError  = $null
      try { $retryResult = Test-AppUpdateAvailable } catch { $retryError = $_.Exception.Message }
      if ($retryError) {
        & $_SafeLog "Synchronous retry failed: $retryError"
      } elseif ($retryResult -and $retryResult.LatestVersion) {
        & $_SafeLog "Synchronous retry succeeded. GitHub version: v$($retryResult.LatestVersion)"
        # Re-enter with the full fresh result so the UpdateAvailable branch above handles it correctly
        Invoke-UpdateCheckFeedback -UpdateResult $retryResult -Context $Context
        return
      } elseif ($retryResult -and $retryResult.ErrorMessage) {
        $UpdateResult = $retryResult
      }
    }
  }

  $resolvedUpdateAvailable = $false
  if ($latestVer) {
    $resolvedUpdateAvailable = Test-IsNewerVersion -Latest $latestVer -Current $script:appVersion
  }

  if (-not $latestVer) {
    $errText = if ($UpdateResult -and $UpdateResult.ErrorMessage) { $UpdateResult.ErrorMessage } else { 'No version information returned by GitHub.' }
    Write-Log "Update check could not resolve GitHub version: $errText"
    & $setStatus "Update check failed (GitHub version unavailable). Local: v$($script:appVersion)"
  } elseif ($resolvedUpdateAvailable) {
    & $setStatus "Update available: v$latestVer"
  } else {
    $statusMsg = "Up to date – Local: v$($script:appVersion) | GitHub: v$latestVer"
    & $setStatus $statusMsg
  }

  if ($isManual) {
    if (-not $resolvedUpdateAvailable) {
      [System.Windows.Forms.MessageBox]::Show(
        "WinTuner GUI is up to date.`n`nLocal version:  v$($script:appVersion)`nGitHub version: v$(if ($latestVer) { $latestVer } else { 'unavailable' })",
        "No Update Available",
        [System.Windows.Forms.MessageBoxButtons]::OK,
        [System.Windows.Forms.MessageBoxIcon]::Information
      )
    }
    # Note: if $resolvedUpdateAvailable is true here without $UpdateResult.UpdateAvailable,
    # the version was detected via Test-IsNewerVersion but DownloadUrl may be missing.
    # The status bar already shows "Update available" — user can use the Check Update button.
  }
}

# Helper: resolve Winget Package Identifier across possible property names
function Resolve-WtWingetId {
    param([object]$AppOrResult)

    if (-not $AppOrResult) { return $null }
    # Do NOT consider Graph 'Id' as Winget Id
    foreach ($prop in 'PackageId','PackageID','WingetId','PackageIdentifier') {
        $p = $AppOrResult.PSObject.Properties[$prop]
        if ($p -and $AppOrResult.$prop) { return [string]$AppOrResult.$prop }
    }
    if ($AppOrResult -is [hashtable]) {
        foreach ($prop in 'PackageId','PackageID','WingetId','PackageIdentifier') {
            if ($AppOrResult.ContainsKey($prop) -and $AppOrResult[$prop]) { return [string]$AppOrResult[$prop] }
        }
    }
    return $null
}

function Resolve-WingetIdForApp {
  param([object]$App)
  $id = Resolve-WtWingetId -AppOrResult $App
  if (-not [string]::IsNullOrWhiteSpace($id)) { return $id }
  try {
    $res = @(Search-WtWinGetPackage -SearchQuery $App.Name)
  } catch { $res = @() }
  if ($res -and $res.Count -gt 0) {
    # Avoid Select-Object -First 1 to prevent WinForms pipeline crash; use array index [0] instead
    $exact = @($res | Where-Object { $_.Name -and ($_.Name -eq $App.Name) })
    if ($exact.Count -gt 0 -and $exact[0].PackageID) { return [string]$exact[0].PackageID }
    
    $first = $res[0]
    if ($first -and $first.PackageID) { return [string]$first.PackageID }
  }
  return $null
}












function Show-VersionPickerDialog {
  param([string]$Title,[string[]]$Versions)
  $f = New-Object System.Windows.Forms.Form
  $f.Text = $Title
  $f.Size = New-Object System.Drawing.Size(400,500)
  $lb = New-Object System.Windows.Forms.ListBox
  $lb.Location = New-Object System.Drawing.Point(10,10)
  $lb.Size = New-Object System.Drawing.Size(360,400)
  foreach ($v in @($Versions)) { [void]$lb.Items.Add($v) }
  if ($lb.Items.Count -gt 0) { $lb.SelectedIndex = 0 }
  $ok = New-Object System.Windows.Forms.Button
  $ok.Text = 'OK'
  $ok.Location = New-Object System.Drawing.Point(210,420)
  $ok.Add_Click({ $f.Tag = $lb.SelectedItem; $f.DialogResult = [System.Windows.Forms.DialogResult]::OK; $f.Close() })
  $cancel = New-Object System.Windows.Forms.Button
  $cancel.Text = 'Cancel'
  $cancel.Location = New-Object System.Drawing.Point(290,420)
  $cancel.Add_Click({ $f.DialogResult = [System.Windows.Forms.DialogResult]::Cancel; $f.Close() })
  $f.Controls.Add($lb)
  $f.Controls.Add($ok)
  $f.Controls.Add($cancel)
  [void]$f.ShowDialog()
  return [string]$f.Tag
}

function New-WingetPackageWithFallback {
  param(
    [string]$PackageId,
    [string]$PackageFolder,
    [string]$DesiredVersion,
    [string]$LatestVersion,
    [string]$InstalledVersion,
    [switch]$AllowUserRetry
  )
  $attemptVersion = $DesiredVersion
  if (-not $attemptVersion) { $attemptVersion = $LatestVersion }
  try {
    if ($attemptVersion) { New-WtWingetPackage -PackageId $PackageId -PackageFolder $PackageFolder -Version $attemptVersion -ErrorAction Stop }
    else { New-WtWingetPackage -PackageId $PackageId -PackageFolder $PackageFolder -ErrorAction Stop }
    return [pscustomobject]@{ Succeeded=$true; EffectiveVersion=$attemptVersion }
  } catch {
    $m = $_.Exception.Message
    if ($m -match '404' -or $m -match 'Not Found') {
      $prev = Get-PreviousWingetVersion -PackageId $PackageId -LatestVersion $attemptVersion
      # Only allow previous if it's newer than current tenant version (if known)
      if ($prev -and ( -not $InstalledVersion -or (Test-IsNewerVersion $prev $InstalledVersion) )) {
        try { New-WtWingetPackage -PackageId $PackageId -PackageFolder $PackageFolder -Version $prev -ErrorAction Stop; return [pscustomobject]@{ Succeeded=$true; EffectiveVersion=$prev } } catch { return [pscustomobject]@{ Succeeded=$false; EffectiveVersion=$null; ErrorMessage=$_.Exception.Message } }
      } else { return [pscustomobject]@{ Succeeded=$false; EffectiveVersion=$null; ErrorMessage=$m } }
    } elseif ($m -match 'Hash mismatch') {
      if ($AllowUserRetry) {
        $res = [System.Windows.Forms.MessageBox]::Show("Hash mismatch detected. Retry download? Click Yes to retry, No to use previous available version, or Cancel to abort.", "Hash mismatch", [System.Windows.Forms.MessageBoxButtons]::YesNoCancel, [System.Windows.Forms.MessageBoxIcon]::Warning, [System.Windows.Forms.MessageBoxDefaultButton]::Button1)
        if ($res -eq [System.Windows.Forms.DialogResult]::Yes) {
          try { if ($attemptVersion) { New-WtWingetPackage -PackageId $PackageId -PackageFolder $PackageFolder -Version $attemptVersion -ErrorAction Stop } else { New-WtWingetPackage -PackageId $PackageId -PackageFolder $PackageFolder -ErrorAction Stop }; return [pscustomobject]@{ Succeeded=$true; EffectiveVersion=$attemptVersion } } catch { return [pscustomobject]@{ Succeeded=$false; EffectiveVersion=$null; ErrorMessage=$_.Exception.Message } }
        } elseif ($res -eq [System.Windows.Forms.DialogResult]::No) {
          $latest = $attemptVersion; if (-not $latest) { $latest = $LatestVersion }
          $prev = Get-PreviousWingetVersion -PackageId $PackageId -LatestVersion $latest
          # Only allow previous if it's newer than current tenant version (if known)
          if ($prev -and ( -not $InstalledVersion -or (Test-IsNewerVersion $prev $InstalledVersion) )) {
            try { New-WtWingetPackage -PackageId $PackageId -PackageFolder $PackageFolder -Version $prev -ErrorAction Stop; return [pscustomobject]@{ Succeeded=$true; EffectiveVersion=$prev } } catch { return [pscustomobject]@{ Succeeded=$false; EffectiveVersion=$null; ErrorMessage=$_.Exception.Message } }
          } else { return [pscustomobject]@{ Succeeded=$false; EffectiveVersion=$null; ErrorMessage=$m } }
        } else { return [pscustomobject]@{ Succeeded=$false; EffectiveVersion=$null; ErrorMessage="Cancelled by user" } }
      } else { return [pscustomobject]@{ Succeeded=$false; EffectiveVersion=$null; ErrorMessage=$m } }
    } else { return [pscustomobject]@{ Succeeded=$false; EffectiveVersion=$null; ErrorMessage=$m } }
  }
}

# Build authoritative update candidate list using winget verification when available
function Get-UpdateCandidates {
  $all = @()
  try {
    $all = @(Get-WtWin32Apps -Superseded:$false -ErrorAction Stop)
    Write-Log ("Get-WtWin32Apps (all) returned {0} item(s)" -f ($all | Measure-Object).Count)
  } catch {
    Write-Log ("Get-WtWin32Apps (all) failed: {0}" -f $_.Exception.Message)
    $all = @()
  }
  $candidates = [System.Collections.Generic.List[object]]::new()
  foreach ($app in @($all)) {
    if (-not $app -or -not $app.CurrentVersion) { continue }
    $wingetId = Resolve-WingetIdForApp -App $app
    $usedLatest = $null
    if ($wingetId) {
      try { $wgVersions = @(Get-WingetVersions -PackageId $wingetId) } catch { $wgVersions = @() }
      if ($wgVersions -and $wgVersions.Count -gt 0) { $usedLatest = $wgVersions[0] }
    }
    if (-not $usedLatest) { $usedLatest = $app.LatestVersion }
    if ($usedLatest -and (Test-IsNewerVersion $usedLatest $app.CurrentVersion)) {
      try { 
        $app.LatestVersion = $usedLatest 
      } catch {
        Write-Log "Warning: Could not update LatestVersion property for $($app.Name): $($_.Exception.Message)"
      }
      $candidates.Add($app)
    }
  }
  return @($candidates)
}

# Dark mode theme colors
$script:darkTheme = @{
  BackColor       = [System.Drawing.Color]::FromArgb(32, 32, 32)
  ForeColor       = [System.Drawing.Color]::FromArgb(255, 255, 255)
  ButtonBackColor = [System.Drawing.Color]::FromArgb(64, 64, 64)
  ButtonForeColor = [System.Drawing.Color]::FromArgb(255, 255, 255)
  TextBoxBackColor= [System.Drawing.Color]::FromArgb(48, 48, 48)
  TextBoxForeColor= [System.Drawing.Color]::FromArgb(255, 255, 255)
  TabBackColor    = [System.Drawing.Color]::FromArgb(40, 40, 40)
  TabForeColor    = [System.Drawing.Color]::FromArgb(255, 255, 255)
}
# Light mode theme colors
$script:lightTheme = @{
  BackColor       = [System.Drawing.Color]::FromArgb(240, 240, 240)
  ForeColor       = [System.Drawing.Color]::FromArgb(0, 0, 0)
  ButtonBackColor = [System.Drawing.Color]::FromArgb(225, 225, 225)
  ButtonForeColor = [System.Drawing.Color]::FromArgb(0, 0, 0)
  TextBoxBackColor= [System.Drawing.Color]::FromArgb(255, 255, 255)
  TextBoxForeColor= [System.Drawing.Color]::FromArgb(0, 0, 0)
  TabBackColor    = [System.Drawing.Color]::FromArgb(240, 240, 240)
  TabForeColor    = [System.Drawing.Color]::FromArgb(0, 0, 0)
}

$script:isDarkMode   = $true
$script:currentTheme = $script:darkTheme

# Function to apply theme to all controls
function Set-GuiTheme {
  param([System.Windows.Forms.Control]$control, [hashtable]$theme)
  if ($control -is [System.Windows.Forms.Form]) {
    $control.BackColor = $theme.BackColor
    $control.ForeColor = $theme.ForeColor
  }
  elseif ($control -is [System.Windows.Forms.Button]) {
    $control.BackColor = $theme.ButtonBackColor
    $control.ForeColor = $theme.ButtonForeColor
    $control.FlatStyle = [System.Windows.Forms.FlatStyle]::Flat
    $control.FlatAppearance.BorderColor = [System.Drawing.Color]::FromArgb(100,100,100)
  }
  elseif ($control -is [System.Windows.Forms.TextBox]) {
    $control.BackColor = $theme.TextBoxBackColor
    $control.ForeColor = $theme.TextBoxForeColor
  }
  elseif ($control -is [System.Windows.Forms.ComboBox]) {
    $control.BackColor = $theme.TextBoxBackColor
    $control.ForeColor = $theme.TextBoxForeColor
    $control.FlatStyle = [System.Windows.Forms.FlatStyle]::Flat
  }
  elseif ($control -is [System.Windows.Forms.Label]) {
    $control.BackColor = [System.Drawing.Color]::Transparent
    $control.ForeColor = $theme.ForeColor
  }
  elseif ($control -is [System.Windows.Forms.TabControl]) {
    $control.BackColor = $theme.TabBackColor
    $control.ForeColor = $theme.TabForeColor
  }
  elseif ($control -is [System.Windows.Forms.TabPage]) {
    $control.BackColor = $theme.BackColor
    $control.ForeColor = $theme.ForeColor
  }
  elseif ($control -is [System.Windows.Forms.ProgressBar]) {
    $control.BackColor = $theme.TextBoxBackColor
  }
  else {
    $control.BackColor = $theme.BackColor
    $control.ForeColor = $theme.ForeColor
  }
  foreach ($childControl in @($control.Controls)) {
    Set-GuiTheme -control $childControl -theme $theme
  }
}

# Function to toggle theme
function Switch-GuiTheme {
  $script:isDarkMode   = -not $script:isDarkMode
  $script:currentTheme = if ($script:isDarkMode) { $script:darkTheme } else { $script:lightTheme }
  Set-GuiTheme -control $form -theme $script:currentTheme
  # Button text indicates the action (target)
  $themeToggleButton.Text = if ($script:isDarkMode) { "Light Mode" } else { "Dark Mode" }
  $form.Refresh()
}

# Logging function (thread-safe for WinForms event handlers)


# Logging helper that never throws if Write-Log is unavailable in delegate scopes


# Runs an action on the UI thread if required
function Invoke-UiAction {
  param(
    [Parameter(Mandatory=$true)]
    [System.Windows.Forms.Control]$Control,
    [Parameter(Mandatory=$true)]
    [scriptblock]$Action
  )

  if (-not $Control) { return }
  if ($Control.IsDisposed) { return }

  if ($Control.InvokeRequired) {
    $Control.Invoke([Action]$Action)
  } else {
    & $Action
  }
}

# Status update function
function Update-Status {
  param([string]$status)
  $statusText = if ([string]::IsNullOrWhiteSpace($status)) { "" } else { $status }
  try {
    Invoke-UiAction -Control $script:statusLabel -Action {
      $script:statusLabel.Text = $statusText
    }
  } catch {
    # Keep status updates non-fatal even on cross-thread/disposed-control races
  }
  try {
    $safeLogger = Get-Command -Name Write-LogSafe -CommandType Function -ErrorAction SilentlyContinue
    if ($safeLogger) {
      & $safeLogger $status
    }
  } catch {}
}

# Async operation helper - runs long operations in background
function Invoke-AsyncOperation {
  <#
  .SYNOPSIS
    Executes a long-running operation in background without blocking UI
  .PARAMETER ScriptBlock
    The script block to execute
  .PARAMETER OnComplete
    Script block to execute when operation completes (runs on UI thread)
  .PARAMETER StatusText
    Status text to display
  .PARAMETER DisableControls
    Array of controls to disable during operation
  #>
  param(
    [Parameter(Mandatory=$true)]
    [scriptblock]$ScriptBlock,
    [scriptblock]$OnComplete,
    [string]$StatusText = "Processing...",
    [System.Windows.Forms.Control[]]$DisableControls = @()
  )

  # Capture a stable ProgressBar reference for async callbacks (avoid script-scope resolution drift)
  $progressControl = $null
  if ($script:progressBar -is [System.Windows.Forms.ProgressBar] -and -not $script:progressBar.IsDisposed) {
    $progressControl = $script:progressBar
  }
  
  # Update UI - show progress in marquee style (indefinite)
  Update-Status $StatusText
  if ($progressControl) {
    try {
      $progressControl.Style = [System.Windows.Forms.ProgressBarStyle]::Marquee
      $progressControl.MarqueeAnimationSpeed = 30
      $progressControl.Visible = $true
    } catch {
      Write-LogSafe "Async start progress warning: $($_.Exception.Message)"
    }
  }
  
  # Disable controls
  foreach ($ctrl in $DisableControls) {
    if ($ctrl) { $ctrl.Enabled = $false }
  }
  
  # Create background worker
  $bw = New-Object System.ComponentModel.BackgroundWorker
  $bw.WorkerReportsProgress = $false
  $bw.WorkerSupportsCancellation = $false
  
  # Store result
  $script:asyncResult = $null
  
  # Lokale Kopien der Parameter für Closure-Binding
  $_ScriptBlock     = $ScriptBlock
  $_OnComplete      = $OnComplete
  $_DisableControls = $DisableControls
  $_SafeLog         = {
    param([string]$Msg)
    if ([string]::IsNullOrWhiteSpace($Msg)) { return }
    try {
      $safeLogger = Get-Command -Name Write-LogSafe -CommandType Function -ErrorAction SilentlyContinue
      if ($safeLogger) {
        & $safeLogger $Msg
        return
      }
    } catch {}
    try {
      $base = if ($PSScriptRoot) { $PSScriptRoot } else { [Environment]::GetFolderPath('LocalApplicationData') }
      if (-not (Test-Path $base)) { New-Item -ItemType Directory -Path $base -Force | Out-Null }
      $logPath = Join-Path $base 'WinTuner_GUI.log'
      $timestamp = Get-Date -Format "yyyy-MM-dd HH:mm:ss"
      Add-Content -Path $logPath -Value "$timestamp - $Msg" -Encoding utf8 -ErrorAction SilentlyContinue
    } catch {}
  }.GetNewClosure()

  # Do work in background
  $doWork = {
    param($sender, $e)
    try {
      $rawResult = & $_ScriptBlock
      # Serialize the result to JSON so it survives the BackgroundWorker thread boundary intact.
      # PSCustomObject properties are silently dropped when crossing managed-thread boundaries
      # unless the object is serialized first. Primitives and $null pass through unchanged.
      if ($null -eq $rawResult) {
        $e.Result = $null
      } else {
        try { $e.Result = $rawResult | ConvertTo-Json -Depth 10 -Compress -ErrorAction Stop }
        catch { $e.Result = $rawResult }   # fallback: pass as-is for primitive types
      }
    } catch {
      $errMsg = $_.Exception.Message
      $e.Result = (@{ Error = $errMsg } | ConvertTo-Json -Compress)
      try {
        $base = if ($PSScriptRoot) { $PSScriptRoot } else { [Environment]::GetFolderPath('LocalApplicationData') }
        $logPath = Join-Path $base 'WinTuner_GUI.log'
        $timestamp = Get-Date -Format "yyyy-MM-dd HH:mm:ss"
        Add-Content -Path $logPath -Value "$timestamp - Async operation error: $errMsg" -Encoding utf8 -ErrorAction SilentlyContinue
      } catch {}
    }
  }.GetNewClosure()
  $bw.Add_DoWork($doWork)

  # On completion (runs on UI thread)
  # .GetNewClosure() wird genutzt, um $_OnComplete und $_DisableControls sowie
  # die stabile $progressControl-Referenz sicher in die Delegate-Scopes zu übernehmen.
  $runCompleted = {
    param($sender, $e)
    try {
      try {
        if ($progressControl -and -not $progressControl.IsDisposed) {
          $progressControl.Style   = [System.Windows.Forms.ProgressBarStyle]::Continuous
          $progressControl.Maximum = 100
          $progressControl.Value   = 100
        }
      } catch {
        & $_SafeLog "Async completion UI reset warning: $($_.Exception.Message)"
      }

      # Execute completion callback with result
      if ($_OnComplete) {
        try {
          # Deserialize the JSON-encoded result (serialized in DoWork to survive thread boundary)
          $callbackResult = $e.Result
          if ($callbackResult -is [string] -and $callbackResult -match '^\s*[\{\[]') {
            try { $callbackResult = $callbackResult | ConvertFrom-Json -ErrorAction Stop } catch {}
          }
          & $_OnComplete $callbackResult
        } catch {
          & $_SafeLog "Async completion callback error: $($_.Exception.Message)"
          # Update-Status cannot be called directly inside a BackgroundWorker closure
          # because PowerShell delegates do not inherit the parent session's function table.
          # Use Get-Command lookup (the same pattern used for Write-LogSafe/_SafeLog above).
          try {
            $statusCmd = Get-Command -Name 'Update-Status' -CommandType Function -ErrorAction SilentlyContinue
            if ($statusCmd) { & $statusCmd "Operation completed with errors" }
          } catch {}
        }
      }

      # Hide progress after short delay
      try {
        $hideTimer = New-Object System.Windows.Forms.Timer
        $hideTimer.Interval = 1000
        $hideTimer.Add_Tick({
          param($sender, $e)
          try {
            if ($progressControl -and -not $progressControl.IsDisposed) {
                $progressControl.Visible = $false
                $progressControl.Value = 0
              }
          } catch {
            & $_SafeLog "Async completion timer tick warning: $($_.Exception.Message)"
          } finally {
            try { $sender.Stop() } catch {}
            try { $sender.Dispose() } catch {}
          }
        })
        $hideTimer.Start()
      } catch {
        & $_SafeLog "Async completion timer warning: $($_.Exception.Message)"
      }
    } finally {
      # Re-enable controls even if callback/UI reset throws
      foreach ($ctrl in $_DisableControls) {
        if ($ctrl) { $ctrl.Enabled = $true }
      }
      # Dispose the BackgroundWorker to prevent memory leaks
      $sender.Dispose()
    }
  }.GetNewClosure()
  $bw.Add_RunWorkerCompleted($runCompleted)

  # Start async operation
  $bw.RunWorkerAsync()
}

function Request-WinTunerUpdateScanCancellation {
  if (-not $script:updateScanRunning -or -not $script:updateScanContext) { return }
  if ($script:cancelUpdateScan) { return }

  $script:cancelUpdateScan = $true
  try {
    [System.IO.File]::WriteAllText(
      $script:updateScanContext.CancelPath,
      (Get-Date).ToString('O'),
      [System.Text.UTF8Encoding]::new($false)
    )
  } catch {
    Write-Log "Update scan cancellation signal failed: $($_.Exception.Message)"
  }

  Update-Status 'Cancel requested - finishing current WinGet query...'
  Write-Log 'Update scan cancellation requested.'
  Update-UpdateActionState
}

function Complete-WinTunerUpdateScan {
  param([Parameter(Mandatory=$true)][object]$Context)

  $scanResult = $null
  $completionError = $null

  try {
    $output = @($Context.PowerShell.EndInvoke($Context.AsyncResult))
    if ($output.Count -eq 0) {
      if ($Context.PowerShell.Streams.Error.Count -gt 0) {
        throw $Context.PowerShell.Streams.Error[0].Exception
      }
      throw 'The update scan returned no result.'
    }

    $json = [string]$output[$output.Count - 1]
    $scanResult = $json | ConvertFrom-Json -ErrorAction Stop
  } catch {
    $completionError = $_.Exception.Message
  } finally {
    try { $Context.Timer.Stop() } catch {}
    try { $Context.Timer.Dispose() } catch {}
    try { $Context.PowerShell.Dispose() } catch {}
    Remove-Item -LiteralPath $Context.ProgressPath, $Context.CancelPath -Force -ErrorAction SilentlyContinue

    if ($script:updateScanContext -eq $Context) {
      $script:updateScanContext = $null
    }
    $script:updateScanRunning = $false
    $script:cancelUpdateScan = $false
    $script:isUpdateOperationActive = $false

    try {
      $script:progressBar.Style = [System.Windows.Forms.ProgressBarStyle]::Continuous
      $script:progressBar.Maximum = 100
      $script:progressBar.Value = 0
      $script:progressBar.Visible = $false
    } catch {}
  }

  if ($completionError) {
    Update-Status "Update scan failed: $completionError"
    Write-Log "Update scan failed: $completionError"
    Update-UpdateActionState
    return
  }

  if ($scanResult.ErrorMessage) {
    Update-Status "Update scan failed: $($scanResult.ErrorMessage)"
    Write-Log "Update scan failed: $($scanResult.ErrorMessage)"
    Update-UpdateActionState
    return
  }

  if ($scanResult.Canceled) {
    Update-Status "Update scan canceled | Checked: $($scanResult.CheckedApps)/$($scanResult.TotalApps)"
    Write-Log "Update scan canceled after $($scanResult.CheckedApps) of $($scanResult.TotalApps) apps; partial results discarded."
    Update-UpdateActionState
    return
  }

  $script:updateApps = [System.Collections.Generic.List[object]]::new()
  $script:updateVisibleApps = [System.Collections.Generic.List[object]]::new()
  Read-WinTunerGuiUpdateRules -Force
  $updateListBox.BeginUpdate()
  try {
    $updateListBox.Items.Clear()
    foreach ($app in @($scanResult.Candidates | Sort-Object Name)) {
      if (-not $app -or [string]::IsNullOrWhiteSpace([string]$app.Name)) { continue }
      $app.Checked = $false
      [void]$updateListBox.Items.Add((Get-UpdateCandidateDisplayText -App $app))
      [void]$script:updateApps.Add($app)
      [void]$script:updateVisibleApps.Add($app)
      Write-Log ("Update available: {0} ({1} -> {2})" -f $app.Name, $app.CurrentVersion, $app.LatestVersion)
    }
  } finally {
    $updateListBox.EndUpdate()
  }

  if ([int]$scanResult.LookupFailureCount -gt 0) {
    Write-Log "Update scan WinGet lookup failures: $($scanResult.LookupFailureCount); available tenant versions were used as fallback where possible."
  }

  $candidateCount = $script:updateApps.Count
  Update-Status "Update scan complete | Checked: $($scanResult.CheckedApps) | Candidates: $candidateCount"
  Write-Log "Update scan summary -> Checked: $($scanResult.CheckedApps), Candidates: $candidateCount"
  Update-UpdateActionState
}

function Start-WinTunerUpdateScan {
  if ($script:updateScanRunning -or $script:isUpdateOperationActive -or $script:isPackageSearchActive -or $script:isVersionLookupActive -or $script:isPackageBuildActive -or $script:isPackageUploadActive -or $script:isSupersededOperationActive -or $script:discoveryScanRunning -or $script:isDiscoveryDeploymentActive) { return }

  $scanModulePath = Join-Path $PSScriptRoot 'Modules\WinTuner.UpdateScan.psm1'
  if (-not (Test-Path -LiteralPath $scanModulePath -PathType Leaf)) {
    Update-Status 'Update scan failed: update scan module is missing.'
    Write-Log "Update scan module missing: $scanModulePath"
    return
  }

  $operationId = [guid]::NewGuid().ToString('N')
  $progressPath = Join-Path ([System.IO.Path]::GetTempPath()) "wintuner-update-scan-$operationId.progress.json"
  $cancelPath = Join-Path ([System.IO.Path]::GetTempPath()) "wintuner-update-scan-$operationId.cancel"

  $updateFilterBox.Text = ''
  $updateListBox.Items.Clear()
  $script:updateApps = [System.Collections.Generic.List[object]]::new()
  $script:updateVisibleApps = [System.Collections.Generic.List[object]]::new()
  $script:isUpdateOperationActive = $true
  $script:updateScanRunning = $true
  $script:cancelUpdateScan = $false

  $script:progressBar.Style = [System.Windows.Forms.ProgressBarStyle]::Continuous
  $script:progressBar.Minimum = 0
  $script:progressBar.Maximum = 1
  $script:progressBar.Value = 0
  $script:progressBar.Visible = $true
  Update-Status 'Loading apps from Intune...'
  Write-Log 'Starting asynchronous update scan.'
  Update-UpdateActionState

  $scanScript = @'
param($RepositoryRoot, $ProgressPath, $CancelPath)
$ErrorActionPreference = 'Stop'
$ProgressPreference = 'SilentlyContinue'

Import-Module WinTuner -ErrorAction Stop
Import-Module (Join-Path $RepositoryRoot 'Modules\WinTuner.Core.psm1') -Force -ErrorAction Stop
Import-Module (Join-Path $RepositoryRoot 'Modules\WinTuner.Winget.psm1') -Force -ErrorAction Stop
Import-Module (Join-Path $RepositoryRoot 'Modules\WinTuner.UpdateScan.psm1') -Force -ErrorAction Stop

function Write-UpdateScanProgressFile {
  param([object]$ProgressInfo)
  $tempPath = "$ProgressPath.$([guid]::NewGuid().ToString('N')).tmp"
  try {
    $json = $ProgressInfo | ConvertTo-Json -Depth 4 -Compress
    [System.IO.File]::WriteAllText($tempPath, $json, [System.Text.UTF8Encoding]::new($false))
    Move-Item -LiteralPath $tempPath -Destination $ProgressPath -Force
  } finally {
    Remove-Item -LiteralPath $tempPath -Force -ErrorAction SilentlyContinue
  }
}

$result = Invoke-WinTunerUpdateScan `
  -GetApps { @(Get-WtWin32Apps -Superseded:$false -ErrorAction Stop) } `
  -ResolvePackageId {
    param($app)
    foreach ($propertyName in 'PackageId','PackageID','WingetId','PackageIdentifier') {
      $property = $app.PSObject.Properties[$propertyName]
      if ($property -and -not [string]::IsNullOrWhiteSpace([string]$property.Value)) {
        return [string]$property.Value
      }
    }

    $matches = @(Search-WtWinGetPackage -SearchQuery $app.Name -ErrorAction SilentlyContinue)
    $exact = @($matches | Where-Object { $_.Name -and $_.Name -eq $app.Name })
    if ($exact.Count -gt 0 -and $exact[0].PackageID) { return [string]$exact[0].PackageID }
    if ($matches.Count -gt 0 -and $matches[0].PackageID) { return [string]$matches[0].PackageID }
    return $null
  } `
  -GetVersions { param($packageId) @(Get-WingetVersions -PackageId $packageId -ErrorAction Stop) } `
  -IsNewerVersion { param($latest, $current) Test-IsNewerVersion -Latest $latest -Current $current } `
  -ShouldCancel { Test-Path -LiteralPath $CancelPath } `
  -ReportProgress { param($progressInfo) Write-UpdateScanProgressFile -ProgressInfo $progressInfo }

$result | ConvertTo-Json -Depth 6 -Compress
'@

  $powerShell = [System.Management.Automation.PowerShell]::Create()
  $null = $powerShell.AddScript($scanScript).AddArgument($PSScriptRoot).AddArgument($progressPath).AddArgument($cancelPath)

  $timer = New-Object System.Windows.Forms.Timer
  $timer.Interval = 150
  $context = [pscustomobject]@{
    PowerShell   = $powerShell
    AsyncResult = $null
    Timer        = $timer
    ProgressPath = $progressPath
    CancelPath   = $cancelPath
    LastProgress = $null
  }
  $script:updateScanContext = $context

  $timer.Add_Tick({
    $currentContext = $script:updateScanContext
    if (-not $currentContext) { return }

    if (Test-Path -LiteralPath $currentContext.ProgressPath -PathType Leaf) {
      try {
        $progressJson = Get-Content -LiteralPath $currentContext.ProgressPath -Raw -ErrorAction Stop
        if ($progressJson -and $progressJson -ne $currentContext.LastProgress) {
          $currentContext.LastProgress = $progressJson
          $progressInfo = $progressJson | ConvertFrom-Json -ErrorAction Stop
          if ($progressInfo.Stage -eq 'Checking') {
            $maximum = [Math]::Max(1, [int]$progressInfo.Total)
            $script:progressBar.Maximum = $maximum
            $script:progressBar.Value = [Math]::Min([int]$progressInfo.Processed, $maximum)
            Update-Status ("Checking ({0}/{1}): {2}" -f $progressInfo.Processed, $progressInfo.Total, $progressInfo.AppName)
          }
        }
      } catch {}
    }

    if ($currentContext.AsyncResult -and $currentContext.AsyncResult.IsCompleted) {
      Complete-WinTunerUpdateScan -Context $currentContext
    }
  })

  try {
    $context.AsyncResult = $powerShell.BeginInvoke()
    $timer.Start()
  } catch {
    try { $timer.Dispose() } catch {}
    try { $powerShell.Dispose() } catch {}
    Remove-Item -LiteralPath $progressPath, $cancelPath -Force -ErrorAction SilentlyContinue
    $script:updateScanContext = $null
    $script:updateScanRunning = $false
    $script:cancelUpdateScan = $false
    $script:isUpdateOperationActive = $false
    $script:progressBar.Visible = $false
    Update-Status "Update scan failed to start: $($_.Exception.Message)"
    Write-Log "Update scan failed to start: $($_.Exception.Message)"
    Update-UpdateActionState
  }
}

function Show-WinTunerUpdatePreview {
  param([Parameter(Mandatory)][object]$Plan)
  $dialog = New-Object System.Windows.Forms.Form
  try {
    $dialog.Text = 'Deployment preview'
    $dialog.StartPosition = 'CenterParent'
    $dialog.Size = New-Object System.Drawing.Size(880,600)
    $dialog.MinimumSize = New-Object System.Drawing.Size(600,400)
    $text = New-Object System.Windows.Forms.TextBox
    $text.Multiline = $true
    $text.ReadOnly = $true
    $text.WordWrap = $false
    $text.ScrollBars = 'Both'
    $text.Dock = 'Fill'
    $text.Font = New-Object System.Drawing.Font('Consolas',10)
    $text.Text = Format-WinTunerUpdatePlan -Plan $Plan
    $buttons = New-Object System.Windows.Forms.FlowLayoutPanel
    $buttons.Dock = 'Bottom'
    $buttons.Height = 48
    $buttons.FlowDirection = 'RightToLeft'
    $cancel = New-Object System.Windows.Forms.Button
    $cancel.Text = 'Cancel'
    $cancel.DialogResult = 'Cancel'
    $cancel.Width = 120
    $approve = New-Object System.Windows.Forms.Button
    $approve.Text = 'Start updates'
    $approve.DialogResult = 'OK'
    $approve.Width = 150
    $buttons.Controls.Add($cancel)
    $buttons.Controls.Add($approve)
    $dialog.Controls.Add($text)
    $dialog.Controls.Add($buttons)
    $dialog.AcceptButton = $cancel
    $dialog.CancelButton = $cancel
    return ($dialog.ShowDialog($form) -eq [System.Windows.Forms.DialogResult]::OK)
  } finally { $dialog.Dispose() }
}

function Show-WinTunerPackageList {
  if (Test-WinTunerProfileSwitchBusy) { Update-Status 'Wait for the active operation to finish before importing a list.'; return }
  Import-Module (Join-Path $PSScriptRoot 'Modules\WinTuner.PackageList.psm1') -Force -ErrorAction Stop
  $importListCommand = Get-Command Import-WinTunerPackageList -ErrorAction Stop
  $selectListCommand = Get-Command Select-WinTunerPackageListPlan -ErrorAction Stop
  $mergeListCommand = Get-Command Merge-WinTunerPackageListPlan -ErrorAction Stop
  $root = [string]$pathBox.Text
  $repositoryRoot = $PSScriptRoot
  $tenantId = [string]$script:currentGraphTenantId
  $authenticationMode = [string]$script:currentAuthenticationMode
  $upn = [string]$script:currentUserUpn
  $clientId = [string]$script:currentClientId
  $state = @{ Runner=$null; Async=$null; Plan=$null; Operation=''; Duplicates=0; Logged=0; CloseRequested=$false; ActiveIds=@() }
  $operationId = [guid]::NewGuid().ToString('N')
  $cancelPath = Join-Path ([IO.Path]::GetTempPath()) "wintuner-list-$operationId.cancel"
  $progressPath = Join-Path ([IO.Path]::GetTempPath()) "wintuner-list-$operationId.json"
  $dialog = [System.Windows.Forms.Form]::new()
  $dialog.Text = 'Import package list'
  $dialog.Size = [Drawing.Size]::new(950,650)
  $dialog.MinimumSize = [Drawing.Size]::new(800,540)
  $dialog.StartPosition = 'CenterParent'
  $load = [System.Windows.Forms.Button]::new()
  $load.Text = 'Load TXT / CSV...'
  $load.SetBounds(12,12,150,28)
  $mode = [System.Windows.Forms.ComboBox]::new()
  $mode.DropDownStyle = 'DropDownList'
  $mode.SetBounds(174,14,260,26)
  [void]$mode.Items.AddRange(@('Package only','Package and upload to Intune'))
  $mode.SelectedIndex = 0
  $start = [System.Windows.Forms.Button]::new()
  $start.Text = 'Start selected'
  $start.SetBounds(446,12,165,28)
  $start.Enabled = $false
  $close = [System.Windows.Forms.Button]::new()
  $close.Text = 'Close'
  $close.SetBounds(623,12,155,28)
  $folderLabel = [System.Windows.Forms.Label]::new()
  $folderLabel.SetBounds(12,50,900,20)
  $folderLabel.Anchor = 'Top,Left,Right'
  $folderLabel.AutoEllipsis = $true
  $folderLabel.Text = "Package folder: $root"
  $help = [System.Windows.Forms.Label]::new()
  $help.SetBounds(12,75,900,45)
  $help.Anchor = 'Top,Left,Right'
  $help.Text = "Load IDs or app names from TXT/CSV, or search by name. Check the apps to process; up to 500 entries.`r`nUploads create new Intune apps without assignments. Tenant: $(if($script:isConnected){$tenantId}else{'sign in before opening this dialog'})."
  $searchBox = [System.Windows.Forms.TextBox]::new()
  $searchBox.SetBounds(12,126,300,24)
  $searchBox.PlaceholderText = 'App name or package ID'
  $search = [System.Windows.Forms.Button]::new()
  $search.Text = 'Search apps'
  $search.SetBounds(324,124,130,28)
  $checkAll = [System.Windows.Forms.Button]::new()
  $checkAll.Text = 'Check all'
  $checkAll.SetBounds(466,124,100,28)
  $checkNone = [System.Windows.Forms.Button]::new()
  $checkNone.Text = 'Uncheck all'
  $checkNone.SetBounds(578,124,100,28)
  $grid = [System.Windows.Forms.DataGridView]::new()
  $resultsLabel = [System.Windows.Forms.Label]::new()
  $resultsLabel.SetBounds(12,158,900,20)
  $resultsLabel.Text = 'Search results — click a result to add it to the package list'
  $searchResults = [System.Windows.Forms.DataGridView]::new()
  $searchResults.SetBounds(12,180,906,100)
  $searchResults.Anchor = 'Top,Left,Right'
  $searchResults.ReadOnly = $true
  $searchResults.AllowUserToAddRows = $false
  $searchResults.AllowUserToDeleteRows = $false
  $searchResults.RowHeadersVisible = $false
  $searchResults.MultiSelect = $false
  $searchResults.SelectionMode = 'FullRowSelect'
  $searchResults.AutoSizeColumnsMode = 'Fill'
  foreach ($column in 'Name','PackageId','Version') {
    [void]$searchResults.Columns.Add($column,$column)
    $searchResults.Columns[$column].SortMode = 'NotSortable'
  }
  $listLabel = [System.Windows.Forms.Label]::new()
  $listLabel.SetBounds(12,288,900,20)
  $listLabel.Text = 'Package list — check the apps to process'
  $grid.SetBounds(12,310,906,236)
  $grid.Anchor = 'Top,Bottom,Left,Right'
  $grid.ReadOnly = $false
  $grid.AllowUserToAddRows = $false
  $grid.AllowUserToDeleteRows = $false
  $grid.RowHeadersVisible = $false
  $grid.AutoSizeColumnsMode = 'Fill'
  $selectionColumn = [System.Windows.Forms.DataGridViewCheckBoxColumn]::new()
  $selectionColumn.Name = 'Selected'
  $selectionColumn.HeaderText = ''
  $selectionColumn.AutoSizeMode = 'None'
  $selectionColumn.Width = 35
  [void]$grid.Columns.Add($selectionColumn)
  foreach ($column in 'PackageId','Name','Version','Status','Message') {
    [void]$grid.Columns.Add($column,$column)
    $grid.Columns[$column].SortMode = 'NotSortable'
    $grid.Columns[$column].ReadOnly = $true
  }
  $grid.Columns['Message'].FillWeight = 180
  $status = [System.Windows.Forms.Label]::new()
  $status.SetBounds(12,554,900,48)
  $status.Anchor = 'Bottom,Left,Right'
  $status.Text = "Load a package list. Upload tenant: $(if($script:isConnected){$tenantId}else{'sign-in required'})."
  $dialog.Controls.AddRange(@($load,$mode,$start,$close,$folderLabel,$help,$searchBox,$search,$checkAll,$checkNone,$resultsLabel,$searchResults,$listLabel,$grid,$status))
  $timer = [System.Windows.Forms.Timer]::new()
  $timer.Interval = 200
  $selectedIds = {
    @($grid.Rows | Where-Object { $_.Cells['Selected'].Value -eq $true } | ForEach-Object { [string]$_.Cells['PackageId'].Value })
  }.GetNewClosure()
  $refreshControls = {
    $busy = $null -ne $state.Runner
    $load.Enabled = -not $busy
    $mode.Enabled = -not $busy
    $search.Enabled = -not $busy
    $searchBox.Enabled = -not $busy
    $searchResults.Enabled = -not $busy
    $checkAll.Enabled = (-not $busy -and $state.Plan -and $grid.Rows.Count -gt 0)
    $checkNone.Enabled = $checkAll.Enabled
    $grid.Columns['Selected'].ReadOnly = $busy
    $count = @(& $selectedIds).Count
    $start.Enabled = (-not $busy -and $state.Plan -and $count -gt 0)
    $start.Text = "Start selected ($count)"
    $close.Text = if ($busy) { 'Cancel after current' } else { 'Close' }
  }.GetNewClosure()
  $showSearchResults = {
    param($Plan)
    $searchResults.Rows.Clear()
    foreach ($item in $Plan.Items) {
      $index=$searchResults.Rows.Add($item.Name,$item.PackageId,$item.Version)
      $searchResults.Rows[$index].Tag=$item
    }
    $searchResults.Tag=$Plan
    $searchResults.ClearSelection()
    $status.Text="Found $($searchResults.Rows.Count) matches (up to 100). Click a result to add it to the package list."
  }.GetNewClosure()
  $addSearchResult = {
    param([int]$RowIndex)
    if ($state.Runner -or $RowIndex -lt 0 -or $RowIndex -ge $searchResults.Rows.Count) { return }
    $item=$searchResults.Rows[$RowIndex].Tag
    if (-not $item) { return }
    $existing=$grid.Rows | Where-Object { [string]$_.Cells['PackageId'].Value -ieq [string]$item.PackageId } | Select-Object -First 1
    if ($existing) {
      $status.Text="$($item.PackageId) is already in the package list."
      return
    }
    try {
      $additional=[pscustomobject]@{RootPackageFolder=$searchResults.Tag.RootPackageFolder;Items=@($item)}
      $combined=& $mergeListCommand -Plan $state.Plan -AdditionalPlan $additional
      [void]$grid.Rows.Add($true,$item.PackageId,$item.Name,$item.Version,$item.Status,$item.Message)
      $state.Plan=$combined
      $status.Text="Added $($item.Name) [$($item.PackageId)] to the package list."
      & $refreshControls
    } catch { $status.Text=$_.Exception.Message }
  }.GetNewClosure()
  $applyResults = {
    param($Results)
    $rows = @($Results)
    for ($index=0; $index -lt $rows.Count; $index++) {
      $item = $rows[$index]
      $row = $grid.Rows | Where-Object { [string]$_.Cells['PackageId'].Value -ieq [string]$item.PackageId } | Select-Object -First 1
      if (-not $row) { continue }
      $row.Cells['Status'].Value = [string]$item.Status
      $row.Cells['Message'].Value = [string]$item.Message
      if ($item.Succeeded) { $row.Cells['Selected'].Value = $false }
      if ($index -ge $state.Logged) {
        Write-Log "Package list $($item.Status): $($item.PackageId) v$($item.Version) - $($item.Message)"
      }
    }
    $state.Logged = [Math]::Max($state.Logged,$rows.Count)
  }.GetNewClosure()
  $worker = @'
param($Root,$Operation,$IdsJson,$PlanJson,$Folder,$Upload,$Tenant,$Mode,$Upn,$ClientId,$CancelPath,$ProgressPath)
$ErrorActionPreference='Stop'
$ProgressPreference='SilentlyContinue'
try {
  Import-Module WinTuner -ErrorAction Stop
  Import-Module (Join-Path $Root 'Modules\WinTuner.PackageList.psm1') -Force -ErrorAction Stop
  Import-Module (Join-Path $Root 'Modules\WinTuner.Intune.psm1') -ErrorAction Stop
  if ($Upload -and $Operation -eq 'Run') {
    $context=Confirm-WinTunerGraphContext -AuthenticationMode $Mode -UserPrincipalName $Upn -TenantId $Tenant -ClientId $ClientId
    if ([string]$context.TenantId -ine $Tenant) { throw 'The verified tenant changed.' }
  }
  if ($Operation -eq 'Prepare') {
    $data=New-WinTunerPackageListPlan -PackageIds @($IdsJson|ConvertFrom-Json) -RootPackageFolder $Folder -TenantId $Tenant -CancelPath $CancelPath
  } elseif ($Operation -eq 'Search') {
    $query=@($IdsJson|ConvertFrom-Json)[0]
    $data=Find-WinTunerPackageListCandidates -Query $query -RootPackageFolder $Folder
    if (Test-Path -LiteralPath $CancelPath) { throw 'App search canceled.' }
  } else {
    $plan=$PlanJson|ConvertFrom-Json -ErrorAction Stop
    if ([bool]$plan.Upload -ne $Upload -or [string]$plan.RootPackageFolder -cne $Folder -or ($Upload -and [string]$plan.TenantId -ine $Tenant)) { throw 'The reviewed operation changed. Load the list again.' }
    $data=Invoke-WinTunerPackageList -Plan $plan -CancelPath $CancelPath -ProgressPath $ProgressPath
  }
  [pscustomobject]@{Succeeded=$true;Data=$data;Message=''}|ConvertTo-Json -Depth 10 -Compress
} catch {
  [pscustomobject]@{Succeeded=$false;Data=$null;Message=$_.Exception.Message}|ConvertTo-Json -Depth 4 -Compress
}
'@
  $begin = {
    param([string]$Operation,[string[]]$Ids)
    if ($state.Runner) { return }
    $upload = $mode.SelectedIndex -eq 1
    if ($upload -and $Operation -eq 'Run' -and -not (Test-WinTunerInstallationSession -TenantId $tenantId -AuthenticationMode $authenticationMode -Upn $upn -ClientId $clientId)) {
      $status.Text='Close this dialog and sign in to the intended tenant before uploading.'
      & $refreshControls
      return
    }
    $planJson = ''
    if ($Operation -eq 'Run') {
      try {
        $state.ActiveIds = @(& $selectedIds)
        $operationPlan = & $selectListCommand -Plan $state.Plan -PackageIds $state.ActiveIds -Upload:$upload -TenantId $tenantId
        $planJson = $operationPlan | ConvertTo-Json -Depth 8 -Compress
      } catch { $status.Text=$_.Exception.Message; return }
    }
    $folder = if ($Operation -eq 'Run') { [string]$state.Plan.RootPackageFolder } else { $root }
    Remove-Item -LiteralPath $cancelPath,$progressPath -Force -ErrorAction SilentlyContinue
    if ($Operation -eq 'Search') { $searchResults.Rows.Clear() }
    $state.Operation=$Operation
    $state.Logged=0
    $state.Runner=[powershell]::Create()
    $status.Text = switch ($Operation) {
      'Prepare' { 'Resolving exact IDs and target versions...' }
      'Search' { 'Searching app names and package IDs...' }
      default { 'Processing the checked apps...' }
    }
    & $refreshControls
    try {
      $null=$state.Runner.AddScript($worker).AddArgument($repositoryRoot).AddArgument($Operation).AddArgument((ConvertTo-Json -InputObject @($Ids) -Compress)).AddArgument($planJson).AddArgument($folder).AddArgument($upload).AddArgument($tenantId).AddArgument($authenticationMode).AddArgument($upn).AddArgument($clientId).AddArgument($cancelPath).AddArgument($progressPath)
      $state.Async=$state.Runner.BeginInvoke()
    } catch {
      $state.Runner.Dispose()
      $state.Runner=$null
      $status.Text="Could not start package list: $($_.Exception.Message)"
      & $refreshControls
    }
  }.GetNewClosure()
  $load.Add_Click({
    $picker=[System.Windows.Forms.OpenFileDialog]::new()
    $picker.Filter='Package ID lists (*.txt;*.csv)|*.txt;*.csv'
    try {
      if ($picker.ShowDialog($dialog) -ne 'OK') { return }
      $import=& $importListCommand -Path $picker.FileName
      $state.Duplicates=$import.DuplicateCount
      & $begin 'Prepare' $import.PackageIds
    } catch {
      $status.Text=$_.Exception.Message
    } finally { $picker.Dispose() }
  }.GetNewClosure())
  $mode.Add_SelectedIndexChanged({
    $status.Text="Selected action: $($mode.SelectedItem). Review the checked apps, then start."
    & $refreshControls
  }.GetNewClosure())
  $start.Add_Click({ if ($state.Plan -and @(& $selectedIds).Count -gt 0) { & $begin 'Run' @() } }.GetNewClosure())
  $search.Add_Click({
    $query=$searchBox.Text.Trim()
    if ($query.Length -lt 2) { $status.Text='Enter at least two characters to search for apps.'; return }
    & $begin 'Search' @($query)
  }.GetNewClosure())
  $searchBox.Add_KeyDown({
    param($sender,$eventArgs)
    if ($eventArgs.KeyCode -eq 'Enter' -and $search.Enabled) {
      $eventArgs.SuppressKeyPress=$true
      $search.PerformClick()
    }
  }.GetNewClosure())
  $searchResults.Add_CellClick({
    param($sender,$eventArgs)
    & $addSearchResult $eventArgs.RowIndex
  }.GetNewClosure())
  $grid.Add_CurrentCellDirtyStateChanged({
    if ($grid.IsCurrentCellDirty) { [void]$grid.CommitEdit([System.Windows.Forms.DataGridViewDataErrorContexts]::Commit) }
  }.GetNewClosure())
  $grid.Add_CellValueChanged({ & $refreshControls }.GetNewClosure())
  $checkAll.Add_Click({
    foreach ($row in $grid.Rows) { if (-not $row.Cells['Selected'].ReadOnly) { $row.Cells['Selected'].Value=$true } }
    & $refreshControls
  }.GetNewClosure())
  $checkNone.Add_Click({
    foreach ($row in $grid.Rows) { $row.Cells['Selected'].Value=$false }
    & $refreshControls
  }.GetNewClosure())
  $close.Add_Click({
    if ($state.Runner) {
      [IO.File]::WriteAllText($cancelPath,'cancel')
      $status.Text='Cancel requested. Waiting for the current operation to finish...'
    } else { $dialog.Close() }
  }.GetNewClosure())
  $timer.Add_Tick({
    if (-not $state.Runner) { return }
    if ($state.Operation -eq 'Run' -and (Test-Path -LiteralPath $progressPath)) {
      try { & $applyResults @(Get-Content -LiteralPath $progressPath -Raw|ConvertFrom-Json -ErrorAction Stop) } catch {}
    }
    if (-not $state.Async -or -not $state.Async.IsCompleted) { return }
    $operation=$state.Operation
    try {
      $output=@($state.Runner.EndInvoke($state.Async))
      if (-not $output.Count) { throw 'The package list worker returned no result.' }
      $result=([string]$output[-1])|ConvertFrom-Json -ErrorAction Stop
      if (-not $result.Succeeded) { throw $result.Message }
      if ($operation -eq 'Prepare') {
        $state.Plan=$result.Data
        $folderLabel.Text="Package folder: $($state.Plan.RootPackageFolder)"
        $grid.Rows.Clear()
        foreach ($item in $state.Plan.Items) {
          $ready=$item.Status -eq 'Ready'
          $checked=$ready -and -not ($item.PSObject.Properties['RequiresSelection'] -and $item.RequiresSelection)
          $index=$grid.Rows.Add($checked,$item.PackageId,$item.Name,$item.Version,$item.Status,$item.Message)
          $grid.Rows[$index].Cells['Selected'].ReadOnly = -not $ready
        }
        $status.Text="Loaded $($state.Plan.Items.Count) apps; $($state.Duplicates) duplicate IDs merged. Check the resolved apps to process."
      } elseif ($operation -eq 'Search') {
        & $showSearchResults $result.Data
      } else {
        & $applyResults @($result.Data.Results)
        $completed = @($result.Data.Results | ForEach-Object { [string]$_.PackageId })
        foreach ($row in $grid.Rows) {
          if ([string]$row.Cells['PackageId'].Value -in $state.ActiveIds -and [string]$row.Cells['PackageId'].Value -notin $completed) {
            $row.Cells['Status'].Value='Not processed'
          }
        }
        $status.Text="Completed: $($result.Data.SuccessCount) successful, $($result.Data.FailureCount) failed, $($result.Data.UnprocessedCount) not processed."
        Write-Log "Package list completed: $($result.Data.SuccessCount) successful, $($result.Data.FailureCount) failed, $($result.Data.UnprocessedCount) not processed."
      }
    } catch {
      $status.Text="Package list failed: $($_.Exception.Message)"
      Write-Log $status.Text
    } finally {
      $state.Runner.Dispose()
      $state.Runner=$null
      $state.Async=$null
      & $refreshControls
      if ($state.CloseRequested) { $dialog.Close() }
    }
  }.GetNewClosure())
  $dialog.Add_FormClosing({
    param($sender,$eventArgs)
    if ($state.Runner) {
      $eventArgs.Cancel=$true
      $state.CloseRequested=$true
      [IO.File]::WriteAllText($cancelPath,'cancel')
      $status.Text='Waiting for the current operation to finish before closing...'
    }
  }.GetNewClosure())
  $dialog.Add_Shown({$timer.Start()}.GetNewClosure())
  try { [void]$dialog.ShowDialog($form) }
  finally {
    $timer.Stop()
    $timer.Dispose()
    $dialog.Dispose()
    Remove-Item -LiteralPath $cancelPath,$progressPath -Force -ErrorAction SilentlyContinue
    Update-PackageActionState
  }
}

function Test-WinTunerInstallationSession {
  param([string]$TenantId, [string]$AuthenticationMode, [string]$Upn, [string]$ClientId)
  return [bool]($script:isConnected -and $script:currentGraphTenantId -eq $TenantId -and $script:currentAuthenticationMode -eq $AuthenticationMode -and $script:currentUserUpn -eq $Upn -and $script:currentClientId -eq $ClientId)
}

function Show-WinTunerInstallationStatus {
  $tenant = [guid]::Empty
  if (-not $script:isConnected -or -not [guid]::TryParse([string]$script:currentGraphTenantId,[ref]$tenant) -or $tenant -eq [guid]::Empty) {
    Update-Status 'Sign in to view installation status for the verified tenant.'
    return
  }
  if (Test-WinTunerProfileSwitchBusy) { Update-Status 'Wait for the active operation to finish before opening installation status.'; return }
  $tenantId = $tenant.ToString('D')
  $mode = [string]$script:currentAuthenticationMode
  $upn = [string]$script:currentUserUpn
  $clientId = [string]$script:currentClientId
  $repositoryRoot = $PSScriptRoot
  $dialog = New-Object System.Windows.Forms.Form
  $dialog.Text = 'Installation status'
  $dialog.ClientSize = New-Object System.Drawing.Size(900,490)
  $dialog.MinimumSize = New-Object System.Drawing.Size(760,500)
  $dialog.StartPosition = 'CenterParent'
  $identity = New-Object System.Windows.Forms.Label
  $identity.Text = "Tenant: $tenantId | Auth: $mode"
  $identity.Location = New-Object System.Drawing.Point(15,15)
  $identity.Size = New-Object System.Drawing.Size(865,20)
  $identity.Anchor = 'Top,Left,Right'
  $dialog.Controls.Add($identity)
  $appsBox = New-Object System.Windows.Forms.ComboBox
  $appsBox.DropDownStyle = 'DropDownList'
  $appsBox.DisplayMember = 'Label'
  $appsBox.Location = New-Object System.Drawing.Point(15,45)
  $appsBox.Size = New-Object System.Drawing.Size(865,25)
  $appsBox.DropDownWidth = 1000
  $appsBox.Anchor = 'Top,Left,Right'
  $dialog.Controls.Add($appsBox)
  $load = New-Object System.Windows.Forms.Button
  $load.Text = 'Reload apps'
  $load.Location = New-Object System.Drawing.Point(15,85)
  $load.Size = New-Object System.Drawing.Size(150,30)
  $dialog.Controls.Add($load)
  $refresh = New-Object System.Windows.Forms.Button
  $refresh.Text = 'Refresh selected status'
  $refresh.Location = New-Object System.Drawing.Point(175,85)
  $refresh.Size = New-Object System.Drawing.Size(190,30)
  $refresh.Enabled = $false
  $dialog.Controls.Add($refresh)
  $stamp = New-Object System.Windows.Forms.Label
  $stamp.Location = New-Object System.Drawing.Point(380,91)
  $stamp.Size = New-Object System.Drawing.Size(500,20)
  $stamp.Anchor = 'Top,Left,Right'
  $dialog.Controls.Add($stamp)
  $grid = New-Object System.Windows.Forms.DataGridView
  $grid.Location = New-Object System.Drawing.Point(15,130)
  $grid.Size = New-Object System.Drawing.Size(865,235)
  $grid.Anchor = 'Top,Bottom,Left,Right'
  $grid.ReadOnly = $true
  $grid.AllowUserToAddRows = $false
  $grid.AllowUserToDeleteRows = $false
  $grid.RowHeadersVisible = $false
  $grid.AutoSizeColumnsMode = 'Fill'
  [void]$grid.Columns.Add('State','Device state')
  [void]$grid.Columns.Add('Count','Device count')
  foreach ($label in @('Installed','Pending installation','Failed','Not installed','Not applicable')) { [void]$grid.Rows.Add($label,'Not queried') }
  $dialog.Controls.Add($grid)
  $status = New-Object System.Windows.Forms.Label
  $status.Location = New-Object System.Drawing.Point(15,375)
  $status.Size = New-Object System.Drawing.Size(865,35)
  $status.Anchor = 'Bottom,Left,Right'
  $dialog.Controls.Add($status)
  $hint = New-Object System.Windows.Forms.Label
  $hint.Text = 'Read-only Intune device reports; uploads do not confirm device installation. Reports can arrive later. Zero counts do not confirm rollout completion. Reload apps after an upload or update.'
  $hint.Location = New-Object System.Drawing.Point(15,420)
  $hint.Size = New-Object System.Drawing.Size(865,55)
  $hint.Anchor = 'Bottom,Left,Right'
  $dialog.Controls.Add($hint)
  $state = @{ Runner=$null; Async=$null; StopAsync=$null; CloseRequested=$false; Operation=''; GraphId=''; NextQueryUtc=[datetimeoffset]::MinValue; LastFailure=''; LastFailureUtc=[datetimeoffset]::MinValue }
  $updateActions = {
    $idle = (-not $state.Runner -and [datetimeoffset]::UtcNow -ge $state.NextQueryUtc)
    $load.Enabled=$idle
    $appsBox.Enabled=(-not $state.Runner)
    $refresh.Enabled=($idle -and $null -ne $appsBox.SelectedItem)
  }.GetNewClosure()
  $clear = {
    foreach ($row in $grid.Rows) { $row.Cells[1].Value = 'Not queried' }
    $stamp.Text = ''
  }.GetNewClosure()
  $worker = @'
param($Root,$Operation,$TenantId,$Mode,$Upn,$ClientId,$GraphId)
$ErrorActionPreference='Stop'
$ProgressPreference='SilentlyContinue'
Import-Module WinTuner -ErrorAction Stop
Import-Module (Join-Path $Root 'Modules\WinTuner.Intune.psm1') -Force -ErrorAction Stop
Import-Module (Join-Path $Root 'Modules\WinTuner.InstallationStatus.psm1') -Force -ErrorAction Stop
$stage='Authentication'
try {
  $null = Confirm-WinTunerGraphContext -AuthenticationMode $Mode -UserPrincipalName $Upn -TenantId $TenantId -ClientId $ClientId
  $contextReader = { Confirm-WinTunerGraphContext -AuthenticationMode $Mode -UserPrincipalName $Upn -TenantId $TenantId -ClientId $ClientId }.GetNewClosure()
  $stage=if($Operation -eq 'Apps'){'Apps'}else{'Report'}
  $data = if ($Operation -eq 'Apps') { Get-WinTunerInstallationApps -TenantId $TenantId -GetContext $contextReader } else { Get-WinTunerInstallationSummary -TenantId $TenantId -GraphId $GraphId -GetContext $contextReader }
  [pscustomobject]@{ Succeeded=$true; Data=$data; Message='' } | ConvertTo-Json -Depth 8 -Compress
} catch {
  $failure=Get-WinTunerInstallationFailure -ErrorRecord $_ -Stage $stage
  [pscustomobject]@{ Succeeded=$false; Data=$null; Message=$failure.Message; ErrorInfo=$failure } | ConvertTo-Json -Depth 4 -Compress
}
'@
  $begin = {
    param([string]$operation)
    if ($state.Runner -or [datetimeoffset]::UtcNow -lt $state.NextQueryUtc) { return }
    if (-not (Test-WinTunerInstallationSession -TenantId $tenantId -AuthenticationMode $mode -Upn $upn -ClientId $clientId)) { & $clear; $status.Text='Session changed. Close this view and sign in again.'; return }
    if ($operation -eq 'Summary' -and -not $appsBox.SelectedItem) { return }
    & $clear
    $state.Operation = $operation
    $state.GraphId = if ($operation -eq 'Summary') { [string]$appsBox.SelectedItem.GraphId } else { '' }
    $load.Enabled=$false; $refresh.Enabled=$false; $appsBox.Enabled=$false
    $status.Text = if ($operation -eq 'Apps') { 'Loading current WinTuner-managed apps from Intune...' } else { 'Reading device installation counts from Intune...' }
    $runner = [powershell]::Create()
    $state.Runner = $runner
    try {
      $null = $runner.AddScript($worker).AddArgument($repositoryRoot).AddArgument($operation).AddArgument($tenantId).AddArgument($mode).AddArgument($upn).AddArgument($clientId).AddArgument($state.GraphId)
      $state.Async = $runner.BeginInvoke()
    } catch {
      $runner.Dispose(); $state.Runner=$null; $state.Async=$null
      $load.Enabled=$true; $appsBox.Enabled=$true; $refresh.Enabled=($null -ne $appsBox.SelectedItem)
      $status.Text='The report query could not be started. Close this view and try again.'
    }
  }.GetNewClosure()
  $load.Add_Click({ & $begin 'Apps' }.GetNewClosure())
  $refresh.Add_Click({ & $begin 'Summary' }.GetNewClosure())
  $appsBox.Add_SelectedIndexChanged({
    & $clear
    & $updateActions
    $status.Text='Select Refresh selected status to read this app report.'
  }.GetNewClosure())
  $timer = New-Object System.Windows.Forms.Timer
  $timer.Interval=150
  $timer.Add_Tick({
    & $updateActions
    if (-not $state.Runner -or -not $state.Async -or -not $state.Async.IsCompleted) { return }
    if ($state.StopAsync -and -not $state.StopAsync.IsCompleted) { return }
    $result=$null
    try {
      if ($state.StopAsync) { $state.Runner.EndStop($state.StopAsync) }
      $output=@($state.Runner.EndInvoke($state.Async))
      if ($output.Count -eq 0) { throw 'No report query result.' }
      $result=([string]$output[-1]) | ConvertFrom-Json -ErrorAction Stop
    } catch {
      $status.Text='Installation status could not be read. Close this view and check the connection.'
      if (-not $state.CloseRequested) { Write-Log 'Installation status query failed; no report data was displayed.' }
    }
    finally {
      $state.Runner.Dispose(); $state.Runner=$null; $state.Async=$null; $state.StopAsync=$null
      $load.Enabled=$true; $appsBox.Enabled=$true; $refresh.Enabled=($null -ne $appsBox.SelectedItem)
    }
    if ($state.CloseRequested) { $dialog.Close(); return }
    if (-not (Test-WinTunerInstallationSession -TenantId $tenantId -AuthenticationMode $mode -Upn $upn -ClientId $clientId)) { & $clear; $status.Text='Session changed; results discarded. Close this view.'; return }
    if (-not $result) { return }
    if (-not $result.Succeeded) {
      & $clear
      $info=$result.ErrorInfo
      $diagnostic="Stage=$($info.Stage); HTTP=$($info.StatusCode); Category=$($info.Category); Type=$($info.ExceptionType); Graph=$($info.GraphCode)"
      $status.Text=[string]$result.Message
      $stamp.Text=if([int]$info.StatusCode -gt 0){"HTTP $($info.StatusCode) | $($info.Category)"}else{[string]$info.Category}
      $signature="$($state.Operation)|$($state.GraphId)|$diagnostic"
      if ($signature -ne $state.LastFailure -or ([datetimeoffset]::UtcNow-$state.LastFailureUtc).TotalSeconds -ge 30) {
        Write-Log ("Installation status query failed: {0} | {1}" -f [string]$result.Message,$diagnostic)
        $state.LastFailure=$signature; $state.LastFailureUtc=[datetimeoffset]::UtcNow
      }
      $delay=if([int]$info.StatusCode -eq 429){30}else{3}
      $state.NextQueryUtc=[datetimeoffset]::UtcNow.AddSeconds($delay)
      & $updateActions
      return
    }
    if ($state.Operation -eq 'Apps') {
      if ([string]$result.Data.TenantId -ne $tenantId) { & $clear; $status.Text='Tenant changed; app list discarded.'; return }
      $appsBox.Items.Clear()
      foreach ($app in @($result.Data.Apps)) { [void]$appsBox.Items.Add($app) }
      $status.Text="Loaded $($appsBox.Items.Count) apps; skipped $($result.Data.SkippedCount) entries with missing IDs/names."
      if ($appsBox.Items.Count -gt 0) { $appsBox.SelectedIndex=0; & $begin 'Summary' }
    } else {
      $state.NextQueryUtc=[datetimeoffset]::UtcNow.AddSeconds(2)
      & $updateActions
      $data=$result.Data
      if ([string]$data.TenantId -ne $tenantId -or [string]$data.GraphId -ne $state.GraphId -or -not $appsBox.SelectedItem -or [string]$appsBox.SelectedItem.GraphId -ne $state.GraphId) { & $clear; $status.Text='The selected app or tenant changed; results discarded.'; return }
      if (-not $data.Succeeded) { & $clear; $status.Text=[string]$data.Message; return }
      $fields=@('installedDeviceCount','pendingInstallDeviceCount','failedDeviceCount','notInstalledDeviceCount','notApplicableDeviceCount')
      for ($index=0; $index -lt $fields.Count; $index++) { $grid.Rows[$index].Cells[1].Value=[string]$data.Counts.($fields[$index]) }
      $stamp.Text='Retrieved: ' + ([datetimeoffset]$data.RetrievedAtUtc).ToLocalTime().ToString('yyyy-MM-dd HH:mm:ss')
      $status.Text=[string]$data.Message
      $state.LastFailure=''
      Write-Log "Installation status read for app $($state.GraphId) in tenant $tenantId."
    }
  }.GetNewClosure())
  $dialog.Add_Shown({ $timer.Start(); & $begin 'Apps' }.GetNewClosure())
  $dialog.Add_FormClosing({
    param($sender,$eventArgs)
    if ($state.Runner) {
      $eventArgs.Cancel=$true; $state.CloseRequested=$true; $status.Text='Canceling the report query...'
      if (-not $state.StopAsync) { try { $state.StopAsync=$state.Runner.BeginStop($null,$null) } catch {} }
    }
  }.GetNewClosure())
  try { [void]$dialog.ShowDialog($form) }
  finally { $timer.Stop(); $timer.Dispose(); if ($state.Runner) { $state.Runner.Dispose() }; $dialog.Dispose() }
}

function Show-WinTunerUpdateHistory {
  $tenant = [guid]::Empty
  if (-not $script:isConnected -or -not [guid]::TryParse([string]$script:currentGraphTenantId, [ref]$tenant)) {
    Update-Status 'Sign in to view the update history for the current tenant.'
    return
  }
  $dialog = New-Object System.Windows.Forms.Form
  try {
    $entries = @(Get-WinTunerUpdateHistory -TenantId $tenant)
    $dialog.Text = "Update history - $tenant (latest $($entries.Count) entries)"
    $dialog.Size = New-Object System.Drawing.Size(1050,550)
    $dialog.MinimumSize = New-Object System.Drawing.Size(600,350)
    $dialog.StartPosition = 'CenterParent'
    $grid = New-Object System.Windows.Forms.DataGridView
    $grid.Dock = 'Fill'
    $grid.ReadOnly = $true
    $grid.AllowUserToAddRows = $false
    $grid.AllowUserToDeleteRows = $false
    $grid.AutoSizeColumnsMode = 'DisplayedCells'
    foreach ($field in 'TimestampUtc','Name','CurrentVersion','TargetVersion','EffectiveVersion','Status','ReasonCode','PackageId') {
      [void]$grid.Columns.Add($field, $field)
    }
    foreach ($entry in $entries) {
      [void]$grid.Rows.Add([object[]]@($entry.TimestampUtc,$entry.Name,$entry.CurrentVersion,$entry.TargetVersion,$entry.EffectiveVersion,$entry.Status,$entry.ReasonCode,$entry.PackageId))
    }
    $export = New-Object System.Windows.Forms.Button
    $export.Text = 'Export displayed history to CSV...'
    $export.Dock = 'Bottom'
    $export.Height = 40
    $export.Enabled = $entries.Count -gt 0
    $export.Add_Click({
      $save = New-Object System.Windows.Forms.SaveFileDialog
      try {
        $save.Filter = 'CSV files (*.csv)|*.csv'
        $save.FileName = "WinTuner-UpdateHistory-$tenant.csv"
        if ($save.ShowDialog($dialog) -eq [System.Windows.Forms.DialogResult]::OK) {
          try {
            Export-WinTunerUpdateHistory -Entries $entries -Path $save.FileName
            Write-Log "Exported $($entries.Count) update history entries for tenant $tenant."
          } catch {
            [void][System.Windows.Forms.MessageBox]::Show('The update history could not be exported.', 'Export failed')
          }
        }
      } finally { $save.Dispose() }
    }.GetNewClosure())
    $dialog.Controls.Add($grid)
    $dialog.Controls.Add($export)
    [void]$dialog.ShowDialog($form)
  } catch {
    Write-Log "Update history could not be opened: $($_.Exception.Message)"
    Update-Status 'Update history could not be opened.'
  } finally { $dialog.Dispose() }
}

function Complete-WinTunerAppUpdateBatch {
  param([Parameter(Mandatory=$true)][object]$Context)
  $batchResult = $null
  $completionError = $null
  try {
    $output = @($Context.PowerShell.EndInvoke($Context.AsyncResult))
    if ($output.Count -eq 0) {
      if ($Context.PowerShell.Streams.Error.Count -gt 0) { throw $Context.PowerShell.Streams.Error[0].Exception }
      throw 'The background update returned no result.'
    }
    $batchResult = ([string]$output[$output.Count - 1]) | ConvertFrom-Json -ErrorAction Stop
  } catch { $completionError = $_.Exception.Message }
  finally {
    try { $Context.Timer.Stop() } catch {}
    try { $Context.Timer.Dispose() } catch {}
    try { $Context.PowerShell.Dispose() } catch {}
    Remove-Item -LiteralPath $Context.ProgressPath -Force -ErrorAction SilentlyContinue
    if ($script:updateDeploymentContext -eq $Context) { $script:updateDeploymentContext = $null }
    $script:isUpdateOperationActive = $false
    try {
      $script:progressBar.Style = [System.Windows.Forms.ProgressBarStyle]::Continuous
      $script:progressBar.Maximum = 100
      $script:progressBar.Value = 0
      $script:progressBar.Visible = $false
    } catch {}
  }
  if ($completionError) {
    $script:lastUpdateResultSummary = 'Last update: failed before item results were returned'
    Update-Status "App update failed: $completionError"
    Write-Log "Background app update failed: $completionError"
    Update-UpdateActionState
    Update-DiscoveryActionState
    return
  }
  if ($Context.IsPreview) {
    try {
      if (-not $script:isConnected -or [string]$script:currentGraphTenantId -ne [string]$batchResult.TenantId) { throw 'The tenant changed. Start a new preview.' }
      if (Show-WinTunerUpdatePreview -Plan $batchResult) {
        $approvedApps = @($Context.Apps | Where-Object { [string]$_.GraphId -in @($batchResult.Items.GraphId) })
        Start-WinTunerAppUpdateBatch -Apps $approvedApps -RootPackageFolder $Context.RootPackageFolder -Mode $Context.Mode -ApprovedPlan $batchResult
      } else {
        $script:lastUpdateResultSummary = 'Last update: canceled before deployment'
        Update-Status 'Deployment preview canceled. No apps were changed.'
        Write-Log 'Update canceled at deployment preview.'
        Update-UpdateActionState
        Update-DiscoveryActionState
      }
    } catch {
      Update-Status "Deployment preview failed: $($_.Exception.Message)"
      Write-Log "Deployment preview failed: $($_.Exception.Message)"
      Update-UpdateActionState
      Update-DiscoveryActionState
    }
    return
  }
  $failedItems = [System.Collections.Generic.List[object]]::new()
  $autoUpdateWarnings = [System.Collections.Generic.List[string]]::new()
  foreach ($itemResult in @($batchResult.Results)) {
    if ($itemResult.PSObject.Properties['HistoryWarning']) { Write-Log $itemResult.HistoryWarning }
    if ($itemResult.Succeeded) {
      Write-Log "Successfully updated in background: $($itemResult.Name) ($($itemResult.CurrentVersion) -> $($itemResult.EffectiveVersion))"
      if (-not [string]::IsNullOrWhiteSpace([string]$itemResult.AutoUpdateSummary)) {
        Write-Log "Available-assignment AutoUpdate for $($itemResult.Name): $($itemResult.AutoUpdateSummary)"
        if ([string]$itemResult.AutoUpdateSummary -like 'Warning:*') {
          $autoUpdateWarnings.Add("$($itemResult.Name): $($itemResult.AutoUpdateSummary)")
        }
      }
      $cachedApp = $null
      foreach ($candidate in @($script:updateApps)) {
        $graphMatches = (-not [string]::IsNullOrWhiteSpace([string]$itemResult.GraphId) -and [string]$candidate.GraphId -eq [string]$itemResult.GraphId)
        $packageMatches = ([string]::IsNullOrWhiteSpace([string]$itemResult.GraphId) -and [string]$candidate.PackageId -eq [string]$itemResult.PackageId -and [string]$candidate.Name -eq [string]$itemResult.Name)
        if ($graphMatches -or $packageMatches) { $cachedApp = $candidate; break }
      }
      if ($cachedApp) {
        $visibleIndex = $script:updateVisibleApps.IndexOf($cachedApp)
        if ($visibleIndex -ge 0) {
          $script:updateVisibleApps.RemoveAt($visibleIndex)
          $updateListBox.Items.RemoveAt($visibleIndex)
        }
        [void]$script:updateApps.Remove($cachedApp)
      }
    } else {
      Write-Log "Background update failed for $($itemResult.Name) ($($itemResult.ReasonCode)): $($itemResult.Message)"
      $failedItems.Add($itemResult)
    }
  }
  if ($failedItems.Count -gt 0 -or $autoUpdateWarnings.Count -gt 0) {
    $summary = ''
    if ($failedItems.Count -gt 0) {
      $summary = "The following $($failedItems.Count) app(s) could not be updated:$([Environment]::NewLine)$([Environment]::NewLine)"
      $summary += ($failedItems | ForEach-Object { "• $($_.Name): $($_.Message)" }) -join [Environment]::NewLine
    }
    if ($autoUpdateWarnings.Count -gt 0) {
      $summary += "$([Environment]::NewLine)$([Environment]::NewLine)App uploads succeeded, but AutoUpdate needs review in Intune:$([Environment]::NewLine)"
      $summary += $autoUpdateWarnings -join [Environment]::NewLine
    }
    [void][System.Windows.Forms.MessageBox]::Show($summary.Trim(), "Update Summary – $($failedItems.Count) Failed, $($autoUpdateWarnings.Count) AutoUpdate Warnings", [System.Windows.Forms.MessageBoxButtons]::OK, [System.Windows.Forms.MessageBoxIcon]::Warning)
  }
  $successCount = [int]$batchResult.SuccessCount
  $failureCount = [int]$batchResult.FailureCount
  $script:lastUpdateResultSummary = "Last update: $successCount successful, $failureCount failed"
  if ($autoUpdateWarnings.Count -gt 0) { $script:lastUpdateResultSummary += ", $($autoUpdateWarnings.Count) AutoUpdate warning(s)" }
  $statusPrefix = if ($Context.Mode -eq 'Checked') { 'Checked apps updated' } else { 'All updates completed' }
  $retryHint = if ($failureCount -gt 0) { ' Failed candidates remain available for retry.' } else { '' }
  if ($autoUpdateWarnings.Count -gt 0) { $retryHint += " $($autoUpdateWarnings.Count) AutoUpdate warning(s); review assignments in Intune." }
  Update-Status ("{0}: {1} successful, {2} failed.{3}" -f $statusPrefix, $successCount, $failureCount, $retryHint)
  Write-Log "Background update summary -> Mode: $($Context.Mode), Successful: $successCount, Failed: $failureCount"
  Update-UpdateActionState
  Update-DiscoveryActionState
}

function Update-WinTunerAppUpdateRetryStatus {
  param([Parameter(Mandatory)][object]$ProgressInfo)
  $codeProperty = $ProgressInfo.PSObject.Properties['StatusCode']
  $code = if ($codeProperty) { [int]$codeProperty.Value } else { 0 }
  $reason = if ($code -eq 429) { 'HTTP 429 (Too Many Requests)' } elseif ($code -gt 0) { "HTTP $code" } else { 'Temporary network error or timeout' }
  # Update-Status already writes to the GUI and file log; do not log the retry twice.
  Update-Status "Waiting $($ProgressInfo.DelaySeconds)s before retry $($ProgressInfo.Attempt)/$($ProgressInfo.MaxAttempts): $($ProgressInfo.AppName) | $reason"
}

function Start-WinTunerAppUpdateBatch {
  param(
    [Parameter(Mandatory=$true)][object[]]$Apps,
    [Parameter(Mandatory=$true)][string]$RootPackageFolder,
    [ValidateSet('Checked','All')][string]$Mode,
    [AllowNull()][object]$ApprovedPlan
  )
  if (-not $script:isConnected -or $script:isUpdateOperationActive -or $script:updateScanRunning -or $script:isPackageSearchActive -or $script:isVersionLookupActive -or $script:isPackageBuildActive -or $script:isPackageUploadActive -or $script:isSupersededOperationActive -or $script:discoveryScanRunning -or $script:isDiscoveryDeploymentActive) {
    Update-UpdateActionState
    return
  }
  $items = @($Apps)
  if ($items.Count -eq 0) {
    Update-Status 'No update candidates were provided.'
    Update-UpdateActionState
    return
  }
  $updateModulePath = Join-Path $PSScriptRoot 'Modules\WinTuner.AppUpdate.psm1'
  if (-not (Test-Path -LiteralPath $updateModulePath -PathType Leaf)) {
    Update-Status 'App update failed: update module is missing.'
    Write-Log "App update module missing: $updateModulePath"
    return
  }
  $workerApps = [System.Collections.Generic.List[object]]::new()
  foreach ($app in $items) {
    $workerApps.Add([pscustomobject]@{
      Name = [string]$app.Name
      CurrentVersion = [string]$app.CurrentVersion
      LatestVersion = [string]$app.LatestVersion
      GraphId = [string]$app.GraphId
      PackageId = [string]$app.PackageId
      ScannedLatestVersion = if ($app.PSObject.Properties['ScannedLatestVersion']) { [string]$app.ScannedLatestVersion } else { [string]$app.LatestVersion }
    })
  }
  $appsJson = @($workerApps) | ConvertTo-Json -Depth 5 -Compress
  $planJson = if ($ApprovedPlan) { $ApprovedPlan | ConvertTo-Json -Depth 40 -Compress } else { '' }
  $isPreview = -not [bool]$ApprovedPlan
  $operationId = [guid]::NewGuid().ToString('N')
  $progressPath = Join-Path ([System.IO.Path]::GetTempPath()) "wintuner-app-update-$operationId.progress.json"
  $script:isUpdateOperationActive = $true
  $script:progressBar.Style = [System.Windows.Forms.ProgressBarStyle]::Continuous
  $script:progressBar.Minimum = 0
  $script:progressBar.Maximum = [Math]::Max(1, $workerApps.Count)
  $script:progressBar.Value = 0
  $script:progressBar.Visible = $true
  $script:lastUpdateResultSummary = if ($isPreview) { 'Last update: preparing deployment preview' } else { "Last update: running ($($workerApps.Count) app(s))" }
  if ($isPreview) { Update-Status 'Loading deployment preview and current Intune assignments...' }
  else { Update-Status "Starting background update for $($workerApps.Count) app(s)..." }
  Write-Log "Starting background app update -> Mode: $Mode, Apps: $($workerApps.Count)"
  Update-UpdateActionState
  Update-DiscoveryActionState
  Update-SupersededActionState
  $updateScript = @'
param($RepositoryRoot, $AppsJson, $RootPackageFolder, $ProgressPath, $TenantId, $PlanJson, $OperationId, $HistoryBasePath, $UpdateMode = 'Checked', $RulesBasePath)
$ErrorActionPreference = 'Stop'
$ProgressPreference = 'SilentlyContinue'
Import-Module WinTuner -ErrorAction Stop
Import-Module (Join-Path $RepositoryRoot 'Modules\WinTuner.Core.psm1') -Force -ErrorAction Stop
Import-Module (Join-Path $RepositoryRoot 'Modules\WinTuner.Winget.psm1') -Force -ErrorAction Stop
Import-Module (Join-Path $RepositoryRoot 'Modules\WinTuner.PackageBuild.psm1') -Force -ErrorAction Stop
Import-Module (Join-Path $RepositoryRoot 'Modules\WinTuner.Intune.psm1') -Force -ErrorAction Stop
Import-Module (Join-Path $RepositoryRoot 'Modules\WinTuner.AppUpdate.psm1') -Force -ErrorAction Stop
Import-Module (Join-Path $RepositoryRoot 'Modules\WinTuner.UpdateHistory.psm1') -Force -ErrorAction Stop
Import-Module (Join-Path $RepositoryRoot 'Modules\WinTuner.UpdateRules.psm1') -Force -ErrorAction Stop
function Write-AppUpdateProgressFile {
  param([object]$ProgressInfo)
  $tempPath = "$ProgressPath.$([guid]::NewGuid().ToString('N')).tmp"
  try {
    $json = $ProgressInfo | ConvertTo-Json -Depth 4 -Compress
    [System.IO.File]::WriteAllText($tempPath, $json, [System.Text.UTF8Encoding]::new($false))
    Move-Item -LiteralPath $tempPath -Destination $ProgressPath -Force
  } finally { Remove-Item -LiteralPath $tempPath -Force -ErrorAction SilentlyContinue }
}
$apps = @($AppsJson | ConvertFrom-Json -ErrorAction Stop)
$graphContext = Get-WinTunerGraphContext
if (-not $graphContext -or [string]$graphContext.TenantId -ne [string]$TenantId) { throw 'The active Graph tenant does not match the update tenant.' }
$rules = @(Get-WinTunerUpdateRules -TenantId $TenantId -BasePath $RulesBasePath)
$selection = Resolve-WinTunerUpdateCandidates -Apps $apps -Rules $rules -Mode $UpdateMode
if (@($selection.Apps).Count -eq 0) { throw 'No apps are eligible under the current update rules.' }
if (-not [string]::IsNullOrWhiteSpace($PlanJson) -and @($selection.Skipped).Count -gt 0) { throw 'Update rules changed after preview. Review a new preview.' }
$apps = @($selection.Apps)
foreach ($app in $apps) {
  if (-not [string]::IsNullOrWhiteSpace([string]$app.PinnedVersion)) {
    $versions = @(Get-WingetVersions -PackageId $app.PackageId)
    if ($versions -cnotcontains [string]$app.PinnedVersion) { throw "Pinned version '$($app.PinnedVersion)' is not available in WinGet for '$($app.PackageId)'." }
  }
}
if ([string]::IsNullOrWhiteSpace($PlanJson)) {
  $plan = New-WinTunerUpdatePlan -Apps $apps -TenantId $TenantId -RootPackageFolder $RootPackageFolder
  $plan | Add-Member -NotePropertyName Skipped -NotePropertyValue @($selection.Skipped)
  $plan | ConvertTo-Json -Depth 40 -Compress
  return
}
$approvedPlan = $PlanJson | ConvertFrom-Json -ErrorAction Stop
if ([string]$approvedPlan.TenantId -ne [string]$TenantId -or [string]$approvedPlan.RootPackageFolder -cne $RootPackageFolder) { throw 'The approved update plan does not match this operation.' }
foreach ($app in $apps) {
  $expected = @($approvedPlan.Items | Where-Object { $_.GraphId -eq $app.GraphId -and $_.PackageId -eq $app.PackageId })
  if ($expected.Count -ne 1 -or [string]$expected[0].LatestVersion -cne [string]$app.LatestVersion) { throw 'The update target changed after preview. Review a new preview.' }
}
$result = Invoke-WinTunerAppUpdateBatch -Apps $apps -RootPackageFolder $RootPackageFolder -ValidatePlan {
  param($app, $effectiveVersion)
  $expected = @($approvedPlan.Items | Where-Object { $_.GraphId -eq $app.GraphId -and $_.PackageId -eq $app.PackageId })
  if ($expected.Count -ne 1 -or $effectiveVersion -cne [string]$expected[0].LatestVersion) { throw 'The built version differs from the approved preview. Review a new preview before upload.' }
  $currentContext = Get-WinTunerGraphContext
  if (-not $currentContext -or [string]$currentContext.TenantId -ne [string]$TenantId) { throw 'The Graph tenant changed.' }
  $currentRules = @(Get-WinTunerUpdateRules -TenantId $TenantId -BasePath $RulesBasePath)
  $decision = Get-WinTunerUpdateRuleDecision -App $app -Rules $currentRules
  $eligible = if ($UpdateMode -eq 'All') { $decision.CanUpdateAll } else { $decision.CanUpdateSelected }
  if (-not $eligible -or $decision.TargetVersion -cne $effectiveVersion) { throw 'Update rules changed before upload. Review a new preview.' }
  $current = New-WinTunerUpdatePlan -Apps @($app) -TenantId $TenantId -RootPackageFolder $RootPackageFolder
  if ($current.Items[0].AssignmentHash -cne $expected[0].AssignmentHash) { throw 'The Intune assignments changed after preview. Review a new preview before upload.' }
}.GetNewClosure() -RecordResult {
  param($itemResult)
  Add-WinTunerUpdateHistory -TenantId $TenantId -OperationId $OperationId -Result $itemResult -BasePath $HistoryBasePath
}.GetNewClosure() -ReportProgress {
  param($progressInfo)
  Write-AppUpdateProgressFile -ProgressInfo $progressInfo
}
$result | ConvertTo-Json -Depth 7 -Compress
'@
  $powerShell = [System.Management.Automation.PowerShell]::Create()
  $null = $powerShell.AddScript($updateScript).AddArgument($PSScriptRoot).AddArgument($appsJson).AddArgument($RootPackageFolder).AddArgument($progressPath).AddArgument([string]$script:currentGraphTenantId).AddArgument($planJson).AddArgument($operationId).AddArgument($null).AddArgument($Mode)
  $timer = New-Object System.Windows.Forms.Timer
  $timer.Interval = 150
  $context = [pscustomobject]@{ PowerShell = $powerShell; AsyncResult = $null; Timer = $timer; ProgressPath = $progressPath; LastProgress = $null; Mode = $Mode; IsPreview = $isPreview; Apps = @($workerApps); RootPackageFolder = $RootPackageFolder }
  $script:updateDeploymentContext = $context
  $timer.Add_Tick({
    $currentContext = $script:updateDeploymentContext
    if (-not $currentContext) { return }
    if (Test-Path -LiteralPath $currentContext.ProgressPath -PathType Leaf) {
      try {
        $progressJson = Get-Content -LiteralPath $currentContext.ProgressPath -Raw -ErrorAction Stop
        if ($progressJson -and $progressJson -ne $currentContext.LastProgress) {
          $currentContext.LastProgress = $progressJson
          $progressInfo = $progressJson | ConvertFrom-Json -ErrorAction Stop
          $maximum = [Math]::Max(1, [int]$progressInfo.Total)
          $script:progressBar.Maximum = $maximum
          $script:progressBar.Value = [Math]::Min([int]$progressInfo.Processed, $maximum)
          if ([string]$progressInfo.Stage -eq 'Retry') {
            Update-WinTunerAppUpdateRetryStatus -ProgressInfo $progressInfo
          } else { Update-Status ("Updating ({0}/{1}): {2}" -f $progressInfo.Processed, $progressInfo.Total, $progressInfo.AppName) }
        }
      } catch {}
    }
    if ($currentContext.AsyncResult -and $currentContext.AsyncResult.IsCompleted) { Complete-WinTunerAppUpdateBatch -Context $currentContext }
  })
  try {
    $context.AsyncResult = $powerShell.BeginInvoke()
    $timer.Start()
  } catch {
    try { $timer.Dispose() } catch {}
    try { $powerShell.Dispose() } catch {}
    Remove-Item -LiteralPath $progressPath -Force -ErrorAction SilentlyContinue
    $script:updateDeploymentContext = $null
    $script:isUpdateOperationActive = $false
    $script:progressBar.Visible = $false
    Update-Status "App update failed to start: $($_.Exception.Message)"
    Write-Log "Background app update failed to start: $($_.Exception.Message)"
    Update-UpdateActionState
    Update-DiscoveryActionState
  }
}

function Complete-WinTunerSupersededSearch {
  param([Parameter(Mandatory=$true)][object]$Context)

  $searchResult = $null
  $completionError = $null

  try {
    $output = @($Context.PowerShell.EndInvoke($Context.AsyncResult))
    if ($output.Count -eq 0) {
      if ($Context.PowerShell.Streams.Error.Count -gt 0) {
        throw $Context.PowerShell.Streams.Error[0].Exception
      }
      throw 'The superseded-app search returned no result.'
    }

    $json = [string]$output[$output.Count - 1]
    $searchResult = $json | ConvertFrom-Json -ErrorAction Stop
  } catch {
    $completionError = $_.Exception.Message
  } finally {
    try { $Context.Timer.Stop() } catch {}
    try { $Context.Timer.Dispose() } catch {}
    try { $Context.PowerShell.Dispose() } catch {}
    if ($script:supersededSearchContext -eq $Context) {
      $script:supersededSearchContext = $null
    }
    $script:isSupersededOperationActive = $false
    try {
      $script:progressBar.Style = [System.Windows.Forms.ProgressBarStyle]::Continuous
      $script:progressBar.Value = 0
      $script:progressBar.Visible = $false
    } catch {}
  }

  if ($completionError) {
    Update-Status "Superseded-app search failed: $completionError"
    Write-Log "Superseded-app search failed: $completionError"
    Update-UpdateActionState
    Update-DiscoveryActionState
    Update-SupersededActionState
    return
  }

  $script:supersededApps = @()
  $supersededDropdown.BeginUpdate()
  try {
    $supersededDropdown.Items.Clear()
    foreach ($app in @($searchResult.Apps | Sort-Object Name, CurrentVersion)) {
      if (-not $app -or [string]::IsNullOrWhiteSpace([string]$app.Name) -or [string]::IsNullOrWhiteSpace([string]$app.GraphId)) { continue }
      $script:supersededApps += $app
      [void]$supersededDropdown.Items.Add("$($app.Name) — $($app.CurrentVersion)")
    }
    if ($supersededDropdown.Items.Count -gt 0) {
      $supersededDropdown.SelectedIndex = 0
    }
  } finally {
    $supersededDropdown.EndUpdate()
  }

  Update-Status ("Search completed: {0} superseded Apps found." -f $script:supersededApps.Count)
  Write-Log "Asynchronous superseded-app search completed: $($script:supersededApps.Count) result(s)."
  Update-UpdateActionState
  Update-DiscoveryActionState
  Update-SupersededActionState
}

function Start-WinTunerSupersededSearch {
  if (
    -not $script:isConnected -or
    $script:isSupersededOperationActive -or
    $script:isPackageSearchActive -or
    $script:isVersionLookupActive -or
    $script:isPackageBuildActive -or
    $script:isPackageUploadActive -or
    $script:isUpdateOperationActive -or
    $script:discoveryScanRunning -or
    $script:isDiscoveryDeploymentActive
  ) {
    Update-SupersededActionState
    return
  }

  $script:supersededApps = @()
  $supersededDropdown.Items.Clear()
  $script:isSupersededOperationActive = $true
  $script:progressBar.Style = [System.Windows.Forms.ProgressBarStyle]::Marquee
  $script:progressBar.MarqueeAnimationSpeed = 30
  $script:progressBar.Visible = $true
  Update-Status 'Search for superseded apps...'
  Write-Log 'Starting asynchronous superseded-app search.'
  Update-UpdateActionState
  Update-DiscoveryActionState
  Update-SupersededActionState

  $searchScript = @(
    '$ErrorActionPreference = ''Stop'''
    '$ProgressPreference = ''SilentlyContinue'''
    'Import-Module WinTuner -ErrorAction Stop'
    '$apps = @('
    '  Get-WtWin32Apps -Superseded:$true -ErrorAction Stop | ForEach-Object {'
    '    [pscustomobject]@{'
    '      Name = [string]$_.Name'
    '      CurrentVersion = [string]$_.CurrentVersion'
    '      GraphId = [string]$_.GraphId'
    '    }'
    '  }'
    ')'
    '[pscustomobject]@{ Apps = $apps } | ConvertTo-Json -Depth 4 -Compress'
  ) -join [Environment]::NewLine

  $powerShell = [System.Management.Automation.PowerShell]::Create()
  $null = $powerShell.AddScript($searchScript)
  $timer = New-Object System.Windows.Forms.Timer
  $timer.Interval = 150
  $context = [pscustomobject]@{
    PowerShell  = $powerShell
    AsyncResult = $null
    Timer       = $timer
  }
  $script:supersededSearchContext = $context

  $timer.Add_Tick({
    $currentContext = $script:supersededSearchContext
    if ($currentContext -and $currentContext.AsyncResult -and $currentContext.AsyncResult.IsCompleted) {
      Complete-WinTunerSupersededSearch -Context $currentContext
    }
  })

  try {
    $context.AsyncResult = $powerShell.BeginInvoke()
    $timer.Start()
  } catch {
    try { $timer.Dispose() } catch {}
    try { $powerShell.Dispose() } catch {}
    $script:supersededSearchContext = $null
    $script:isSupersededOperationActive = $false
    $script:progressBar.Style = [System.Windows.Forms.ProgressBarStyle]::Continuous
    $script:progressBar.Value = 0
    $script:progressBar.Visible = $false
    Update-Status "Superseded-app search failed to start: $($_.Exception.Message)"
    Write-Log "Superseded-app search failed to start: $($_.Exception.Message)"
    Update-UpdateActionState
    Update-DiscoveryActionState
    Update-SupersededActionState
  }
}
function Set-WinTunerSupersededResults {
  param([AllowNull()][object[]]$Apps)

  $script:supersededApps = @($Apps | Where-Object {
    $_ -and
    -not [string]::IsNullOrWhiteSpace([string]$_.Name) -and
    -not [string]::IsNullOrWhiteSpace([string]$_.GraphId)
  } | Sort-Object Name, CurrentVersion)

  $supersededDropdown.BeginUpdate()
  try {
    $supersededDropdown.Items.Clear()
    foreach ($app in $script:supersededApps) {
      [void]$supersededDropdown.Items.Add("$($app.Name) — $($app.CurrentVersion)")
    }
    if ($supersededDropdown.Items.Count -gt 0) { $supersededDropdown.SelectedIndex = 0 }
  } finally {
    $supersededDropdown.EndUpdate()
  }
}

function Complete-WinTunerSupersededRemoval {
  param([Parameter(Mandatory=$true)][object]$Context)

  $removalResult = $null
  $completionError = $null
  try {
    $output = @($Context.PowerShell.EndInvoke($Context.AsyncResult))
    if ($output.Count -eq 0) {
      if ($Context.PowerShell.Streams.Error.Count -gt 0) { throw $Context.PowerShell.Streams.Error[0].Exception }
      throw 'The superseded-app removal returned no result.'
    }
    $removalResult = ([string]$output[$output.Count - 1]) | ConvertFrom-Json -ErrorAction Stop
  } catch {
    $completionError = $_.Exception.Message
  } finally {
    try { $Context.Timer.Stop() } catch {}
    try { $Context.Timer.Dispose() } catch {}
    try { $Context.PowerShell.Dispose() } catch {}
    Remove-Item -LiteralPath $Context.ProgressPath -Force -ErrorAction SilentlyContinue
    if ($script:supersededRemovalContext -eq $Context) { $script:supersededRemovalContext = $null }
    $script:isSupersededOperationActive = $false
    try {
      $script:progressBar.Style = [System.Windows.Forms.ProgressBarStyle]::Continuous
      $script:progressBar.Value = 0
      $script:progressBar.Visible = $false
    } catch {}
  }

  if ($completionError) {
    Update-Status "Superseded-app removal failed: $completionError"
    Write-Log "Background superseded-app removal failed: $completionError"
  } else {
    $successfulIds = [System.Collections.Generic.HashSet[string]]::new([System.StringComparer]::OrdinalIgnoreCase)
    $failedItems = [System.Collections.Generic.List[object]]::new()
    foreach ($itemResult in @($removalResult.Results)) {
      if ($itemResult.Succeeded) {
        if (-not [string]::IsNullOrWhiteSpace([string]$itemResult.GraphId)) { $null = $successfulIds.Add([string]$itemResult.GraphId) }
        if ($itemResult.AlreadyAbsent) {
          Write-Log "Superseded app already absent: $($itemResult.Name)"
        } else {
          Write-Log "Removed superseded app in background: $($itemResult.Name)"
        }
      } else {
        $failedItems.Add($itemResult)
        Write-Log "Superseded removal failed for $($itemResult.Name) ($($itemResult.ReasonCode)): $($itemResult.Message)"
      }
    }

    $remainingApps = @($script:supersededApps | Where-Object { -not $successfulIds.Contains([string]$_.GraphId) })
    Set-WinTunerSupersededResults -Apps $remainingApps
    Update-Status ("Superseded removal complete: {0} removed, {1} failed." -f $removalResult.SuccessCount, $removalResult.FailureCount)
    Write-Log "Background superseded removal summary -> Mode: $($Context.Mode), Removed: $($removalResult.SuccessCount), Failed: $($removalResult.FailureCount)"

    if ($failedItems.Count -gt 0) {
      $summary = "The following $($failedItems.Count) app(s) could not be removed:$([Environment]::NewLine)$([Environment]::NewLine)"
      $summary += ($failedItems | ForEach-Object { "• $($_.Name): $($_.Message)" }) -join [Environment]::NewLine
      [void][System.Windows.Forms.MessageBox]::Show($summary, "Removal Summary – $($failedItems.Count) Failed", [System.Windows.Forms.MessageBoxButtons]::OK, [System.Windows.Forms.MessageBoxIcon]::Warning)
    }
  }

  Update-UpdateActionState
  Update-DiscoveryActionState
  Update-SupersededActionState
}

function Start-WinTunerSupersededRemoval {
  param(
    [Parameter(Mandatory=$true)][object[]]$Apps,
    [ValidateSet('Selected','All')][string]$Mode
  )

  if (-not $script:isConnected -or $script:isSupersededOperationActive) {
    Update-SupersededActionState
    return
  }
  $items = @($Apps)
  if ($items.Count -eq 0) {
    Update-Status 'No superseded apps were provided.'
    return
  }

  $modulePath = Join-Path $PSScriptRoot 'Modules\WinTuner.SupersededRemoval.psm1'
  if (-not (Test-Path -LiteralPath $modulePath -PathType Leaf)) {
    Update-Status 'Superseded-app removal failed: removal module is missing.'
    Write-Log "Superseded removal module missing: $modulePath"
    return
  }

  $workerItems = @($items | ForEach-Object {
    [pscustomobject]@{
      Name = [string]$_.Name
      CurrentVersion = [string]$_.CurrentVersion
      GraphId = [string]$_.GraphId
    }
  })
  $itemsJson = $workerItems | ConvertTo-Json -Depth 4 -Compress
  $operationId = [guid]::NewGuid().ToString('N')
  $progressPath = Join-Path ([System.IO.Path]::GetTempPath()) "wintuner-superseded-removal-$operationId.progress.json"

  $script:isSupersededOperationActive = $true
  $script:progressBar.Style = [System.Windows.Forms.ProgressBarStyle]::Continuous
  $script:progressBar.Minimum = 0
  $script:progressBar.Maximum = [Math]::Max(1, $workerItems.Count)
  $script:progressBar.Value = 0
  $script:progressBar.Visible = $true
  Update-Status "Starting background removal for $($workerItems.Count) superseded app(s)..."
  Write-Log "Starting background superseded removal -> Mode: $Mode, Apps: $($workerItems.Count)"
  Update-UpdateActionState
  Update-DiscoveryActionState
  Update-SupersededActionState

  $workerScript = @'
param($RepositoryRoot, $ItemsJson, $ProgressPath)
$ErrorActionPreference = 'Stop'
$ProgressPreference = 'SilentlyContinue'
Import-Module WinTuner -ErrorAction Stop
Import-Module (Join-Path $RepositoryRoot 'Modules\WinTuner.SupersededRemoval.psm1') -Force -ErrorAction Stop
function Write-SupersededRemovalProgress {
  param([object]$ProgressInfo)
  $tempPath = "$ProgressPath.$([guid]::NewGuid().ToString('N')).tmp"
  try {
    [System.IO.File]::WriteAllText($tempPath, ($ProgressInfo | ConvertTo-Json -Depth 4 -Compress), [System.Text.UTF8Encoding]::new($false))
    Move-Item -LiteralPath $tempPath -Destination $ProgressPath -Force
  } finally { Remove-Item -LiteralPath $tempPath -Force -ErrorAction SilentlyContinue }
}
$items = @($ItemsJson | ConvertFrom-Json -ErrorAction Stop)
$result = Invoke-WinTunerSupersededRemoval -Apps $items -ReportProgress {
  param($progressInfo)
  Write-SupersededRemovalProgress -ProgressInfo $progressInfo
}
$result | ConvertTo-Json -Depth 6 -Compress
'@

  $powerShell = [System.Management.Automation.PowerShell]::Create()
  $null = $powerShell.AddScript($workerScript).AddArgument($PSScriptRoot).AddArgument($itemsJson).AddArgument($progressPath)
  $timer = New-Object System.Windows.Forms.Timer
  $timer.Interval = 150
  $context = [pscustomobject]@{ PowerShell = $powerShell; AsyncResult = $null; Timer = $timer; ProgressPath = $progressPath; LastProgress = $null; Mode = $Mode }
  $script:supersededRemovalContext = $context

  $timer.Add_Tick({
    $currentContext = $script:supersededRemovalContext
    if (-not $currentContext) { return }
    if (Test-Path -LiteralPath $currentContext.ProgressPath -PathType Leaf) {
      try {
        $progressJson = Get-Content -LiteralPath $currentContext.ProgressPath -Raw -ErrorAction Stop
        if ($progressJson -and $progressJson -ne $currentContext.LastProgress) {
          $currentContext.LastProgress = $progressJson
          $progressInfo = $progressJson | ConvertFrom-Json -ErrorAction Stop
          $maximum = [Math]::Max(1, [int]$progressInfo.Total)
          $script:progressBar.Maximum = $maximum
          $script:progressBar.Value = [Math]::Min([int]$progressInfo.Processed, $maximum)
          Update-Status ("Removing ({0}/{1}): {2}" -f $progressInfo.Processed, $progressInfo.Total, $progressInfo.AppName)
        }
      } catch {}
    }
    if ($currentContext.AsyncResult -and $currentContext.AsyncResult.IsCompleted) { Complete-WinTunerSupersededRemoval -Context $currentContext }
  })

  try {
    $context.AsyncResult = $powerShell.BeginInvoke()
    $timer.Start()
  } catch {
    try { $timer.Dispose() } catch {}
    try { $powerShell.Dispose() } catch {}
    Remove-Item -LiteralPath $progressPath -Force -ErrorAction SilentlyContinue
    $script:supersededRemovalContext = $null
    $script:isSupersededOperationActive = $false
    $script:progressBar.Visible = $false
    Update-Status "Superseded-app removal failed to start: $($_.Exception.Message)"
    Write-Log "Background superseded-app removal failed to start: $($_.Exception.Message)"
    Update-UpdateActionState
    Update-DiscoveryActionState
    Update-SupersededActionState
  }
}

function Request-WinTunerDiscoveryScanCancellation {
  if (-not $script:discoveryScanRunning -or -not $script:discoveryScanContext -or $script:cancelDiscoveryScan) { return }
  $script:cancelDiscoveryScan = $true
  try {
    [System.IO.File]::WriteAllText($script:discoveryScanContext.CancelPath, (Get-Date).ToString('O'), [System.Text.UTF8Encoding]::new($false))
  } catch {
    Write-Log "Discovery cancellation signal failed: $($_.Exception.Message)"
  }
  Update-Status 'Cancel requested - finishing current Discovery step...'
  Write-Log 'Discovery scan cancellation requested.'
  Update-DiscoveryActionState
}

function Complete-WinTunerDiscoveryScan {
  param([Parameter(Mandatory=$true)][object]$Context)

  $scanResult = $null
  $completionError = $null
  try {
    $output = @($Context.PowerShell.EndInvoke($Context.AsyncResult))
    if ($output.Count -eq 0) {
      if ($Context.PowerShell.Streams.Error.Count -gt 0) { throw $Context.PowerShell.Streams.Error[0].Exception }
      throw 'The Discovery scan returned no result.'
    }
    $scanResult = ([string]$output[$output.Count - 1]) | ConvertFrom-Json -ErrorAction Stop
  } catch {
    $completionError = $_.Exception.Message
  } finally {
    try { $Context.Timer.Stop() } catch {}
    try { $Context.Timer.Dispose() } catch {}
    try { $Context.PowerShell.Dispose() } catch {}
    Remove-Item -LiteralPath $Context.ProgressPath, $Context.CancelPath -Force -ErrorAction SilentlyContinue
    if ($script:discoveryScanContext -eq $Context) { $script:discoveryScanContext = $null }
    $script:discoveryScanRunning = $false
    $script:cancelDiscoveryScan = $false
    try {
      $script:progressBar.MarqueeAnimationSpeed = 0
      $script:progressBar.Style = [System.Windows.Forms.ProgressBarStyle]::Continuous
      $script:progressBar.Maximum = 100
      $script:progressBar.Value = 0
      $script:progressBar.Visible = $false
    } catch {}
  }

  if ($completionError) {
    Clear-DiscoveryCandidateState
    Update-Status "Discovery scan failed: $completionError"
    Write-Log "Background Discovery scan failed: $completionError; partial results discarded."
    Update-DiscoveryActionState
    return
  }
  if ($scanResult.ErrorMessage) {
    Clear-DiscoveryCandidateState
    $failureStage = [string]$scanResult.FailureStage
    $failureContext = if ([string]::IsNullOrWhiteSpace($failureStage)) { '' } else { " during $failureStage" }
    $failureMessage = "Discovery scan failed{0}: {1}" -f $failureContext, $scanResult.ErrorMessage
    Update-Status $failureMessage
    Write-Log "$failureMessage; partial results discarded."
    Update-DiscoveryActionState
    return
  }
  if ($scanResult.Canceled) {
    Clear-DiscoveryCandidateState
    Update-Status 'Discovery scan canceled; partial results discarded.'
    Write-Log 'Background Discovery scan canceled; partial results discarded.'
    Update-DiscoveryActionState
    return
  }

  $script:discoveredRaw = [System.Collections.Generic.List[object]]::new()
  foreach ($app in @($scanResult.Apps | Sort-Object DisplayName)) {
    if (-not $app -or -not $app.WingetApp -or [string]::IsNullOrWhiteSpace([string]$app.WingetApp.PackageID)) { continue }
    $app.Checked = $false
    [void]$script:discoveredRaw.Add($app)
  }

  $publishers = @($script:discoveredRaw | Select-Object -ExpandProperty Publisher -Unique | Sort-Object)
  $discoveredPublisherBox.BeginUpdate()
  try {
    $discoveredPublisherBox.Items.Clear()
    [void]$discoveredPublisherBox.Items.Add('<All Publishers>')
    foreach ($publisher in $publishers) {
      if (-not [string]::IsNullOrWhiteSpace([string]$publisher)) { [void]$discoveredPublisherBox.Items.Add($publisher) }
    }
    $discoveredPublisherBox.SelectedIndex = 0
  } finally {
    $discoveredPublisherBox.EndUpdate()
  }
  Update-DiscoveredListUI

  $lastDiscoveryTime = Get-Date
  $graphAgeMinutes = [math]::Max(0, [double]$scanResult.GraphDataAgeMinutes)
  $graphSource = if ($scanResult.GraphFromCache) {
    $ageText = if ($graphAgeMinutes -lt 1) { '<1 min' } elseif ($graphAgeMinutes -lt 60) { "{0} min" -f [math]::Round($graphAgeMinutes) } else { "{0:N1} h" -f ($graphAgeMinutes / 60) }
    "Cached ($ageText old)"
  } else {
    'Fresh'
  }
  $graphSourceShort = if ($scanResult.GraphFromCache) {
    if ($graphAgeMinutes -lt 1) { 'Cached <1m' } elseif ($graphAgeMinutes -lt 60) { "Cached $([math]::Round($graphAgeMinutes))m" } else { "Cached $([math]::Round($graphAgeMinutes / 60, 1))h" }
  } else {
    'Fresh'
  }
  $lastDiscoveryLabel.Text = "Last: $($lastDiscoveryTime.ToString('HH:mm')) | $graphSourceShort"
  $wingetCacheSummary = "$($scanResult.CacheHits)/$($scanResult.TotalQueries) cached"
  if ($scanResult.GraphLimitReached) {
    Write-Log "Warning: Graph API pagination limit reached after $($scanResult.GraphPageCount) page(s). Some apps may not be shown."
  }

  if ($script:discoveredRaw.Count -gt 0) {
    Update-Status "Scanned: $($scanResult.DetectedCount) | Filtered: $($scanResult.FilteredCount) | Matched apps: $($scanResult.MatchedRawCount) | Unique packages: $($script:discoveredRaw.Count) | Graph: $graphSource | WinGet: $wingetCacheSummary"
  } else {
    Update-Status "No WinGet matches found (or all are already managed). | Graph: $graphSource | WinGet: $wingetCacheSummary"
  }
  Write-Log "Discovery summary -> Scanned: $($scanResult.DetectedCount), Filtered: $($scanResult.FilteredCount), Normalized: $($scanResult.NormalizedCount), Matched apps: $($scanResult.MatchedRawCount), Unique packages: $($script:discoveredRaw.Count), Skipped: $($scanResult.SkippedNonCandidateCount), Graph: $graphSource, WinGet cache: $wingetCacheSummary, Workers: $($scanResult.WorkerCount)"
  Update-DiscoveryActionState
}

function Start-WinTunerDiscoveryScan {
  if (
    -not $script:isConnected -or
    $script:discoveryScanRunning -or
    $script:isDiscoveryDeploymentActive -or
    $script:isUpdateOperationActive -or
    $script:isSupersededOperationActive -or
    $script:isPackageSearchActive -or
    $script:isVersionLookupActive -or
    $script:isPackageBuildActive -or
    $script:isPackageUploadActive
  ) {
    Update-DiscoveryActionState
    return
  }

  $modulePath = Join-Path $PSScriptRoot 'Modules\WinTuner.DiscoveryScan.psm1'
  if (-not (Test-Path -LiteralPath $modulePath -PathType Leaf)) {
    Update-Status 'Discovery scan failed: scan module is missing.'
    Write-Log "Discovery scan module missing: $modulePath"
    return
  }

  $forceGraphRefresh = [bool]$forceFreshDiscoveryCheckBox.Checked
  $operationId = [guid]::NewGuid().ToString('N')
  $progressPath = Join-Path ([System.IO.Path]::GetTempPath()) "wintuner-discovery-scan-$operationId.progress.json"
  $cancelPath = Join-Path ([System.IO.Path]::GetTempPath()) "wintuner-discovery-scan-$operationId.cancel"
  Clear-DiscoveryCandidateState
  $script:discoveryScanRunning = $true
  $script:cancelDiscoveryScan = $false
  $script:progressBar.Style = [System.Windows.Forms.ProgressBarStyle]::Marquee
  $script:progressBar.MarqueeAnimationSpeed = 25
  $script:progressBar.Visible = $true
  $graphMode = if ($forceGraphRefresh) { 'fresh Graph data requested' } else { 'cached Graph data allowed' }
  Update-Status "Starting background Discovery scan ($graphMode)..."
  Write-Log "Starting fully asynchronous Discovery scan. Force Graph refresh: $forceGraphRefresh."
  Update-DiscoveryActionState
  Update-UpdateActionState

  $workerScript = @'
param($RepositoryRoot, $ProgressPath, $CancelPath, $AuthenticationMode, $UserPrincipalName, $GraphTenantId, $ClientId, $SkipLowValueCandidates, $ForceGraphRefresh)
$ErrorActionPreference = 'Stop'
$ProgressPreference = 'SilentlyContinue'
$InformationPreference = 'SilentlyContinue'
Import-Module WinTuner -ErrorAction Stop
Import-Module (Join-Path $RepositoryRoot 'Modules\WinTuner.Core.psm1') -Force -ErrorAction Stop
Import-Module (Join-Path $RepositoryRoot 'Modules\WinTuner.Intune.psm1') -Force -ErrorAction Stop
Import-Module (Join-Path $RepositoryRoot 'Modules\WinTuner.Winget.psm1') -Force -ErrorAction Stop
Import-Module (Join-Path $RepositoryRoot 'Modules\WinTuner.DiscoveryScan.psm1') -Force -ErrorAction Stop

function Write-DiscoveryScanProgress {
  param([object]$ProgressInfo)
  $tempPath = "$ProgressPath.$([guid]::NewGuid().ToString('N')).tmp"
  try {
    [System.IO.File]::WriteAllText($tempPath, ($ProgressInfo | ConvertTo-Json -Depth 4 -Compress), [System.Text.UTF8Encoding]::new($false))
    Move-Item -LiteralPath $tempPath -Destination $ProgressPath -Force
  } finally { Remove-Item -LiteralPath $tempPath -Force -ErrorAction SilentlyContinue }
}

try {
  $result = Invoke-WinTunerDiscoveryScan -ConnectGraph {
    if ($AuthenticationMode -eq 'Interactive') {
      Connect-WinTunerGraph -AuthenticationMode Interactive -UserPrincipalName $UserPrincipalName
    } else {
      Confirm-WinTunerGraphContext -AuthenticationMode $AuthenticationMode -TenantId $GraphTenantId -ClientId $ClientId
    }
  } -GetExistingApps {
    @(Get-WtWin32Apps -Superseded:$false -ErrorAction Stop)
  } -ResolvePackageId {
    param($App)
    foreach ($propertyName in 'PackageId','PackageID','WingetId','PackageIdentifier') {
      $property = $App.PSObject.Properties[$propertyName]
      if ($property -and -not [string]::IsNullOrWhiteSpace([string]$property.Value)) { return [string]$property.Value }
    }
    return ''
  } -GetDetectedApps {
    if ([bool]$ForceGraphRefresh) {
      Get-WinTunerDetectedApps -PageSize 500 -MaxPages 1000 -ForceRefresh
    } else {
      Get-WinTunerDetectedApps -PageSize 500 -MaxPages 1000
    }
  } -SearchPackages {
    param($Queries, $CancelCheck)
    Search-WinTunerDiscoveryPackagesBatchCached -SearchQueries @($Queries) -BatchSize 25 -QueryTimeoutSeconds 12 -CacheTtlHours 24 -OnWait {} -ShouldCancel $CancelCheck
  } -ShouldCancel {
    Test-Path -LiteralPath $CancelPath
  } -ReportProgress {
    param($ProgressInfo)
    Write-DiscoveryScanProgress -ProgressInfo $ProgressInfo
  } -SkipLowValueCandidates ([bool]$SkipLowValueCandidates)
} finally {
  try { Save-WinTunerDiscoveryCache } catch {}
}
$result | ConvertTo-Json -Depth 8 -Compress
'@

  $powerShell = [System.Management.Automation.PowerShell]::Create()
  $null = $powerShell.AddScript($workerScript).AddArgument($PSScriptRoot).AddArgument($progressPath).AddArgument($cancelPath).AddArgument($script:currentAuthenticationMode).AddArgument($script:currentUserUpn).AddArgument($script:currentGraphTenantId).AddArgument($script:currentClientId).AddArgument([bool]$script:skipLowValueWingetCandidates).AddArgument($forceGraphRefresh)
  $timer = New-Object System.Windows.Forms.Timer
  $timer.Interval = 150
  $context = [pscustomobject]@{ PowerShell = $powerShell; AsyncResult = $null; Timer = $timer; ProgressPath = $progressPath; CancelPath = $cancelPath; LastProgress = $null }
  $script:discoveryScanContext = $context

  $timer.Add_Tick({
    $currentContext = $script:discoveryScanContext
    if (-not $currentContext) { return }
    if (Test-Path -LiteralPath $currentContext.ProgressPath -PathType Leaf) {
      try {
        $progressJson = Get-Content -LiteralPath $currentContext.ProgressPath -Raw -ErrorAction Stop
        if ($progressJson -and $progressJson -ne $currentContext.LastProgress) {
          $currentContext.LastProgress = $progressJson
          $progressInfo = $progressJson | ConvertFrom-Json -ErrorAction Stop
          switch ([string]$progressInfo.Stage) {
            'Connecting' { Update-Status 'Checking Microsoft Graph session...' }
            'LoadingExisting' { Update-Status 'Loading existing managed apps...' }
            'LoadingExistingRetry' {
              Update-Status ("Existing app inventory changed; retrying ({0}/{1})..." -f $progressInfo.Processed, $progressInfo.Total)
              Write-Log ("Discovery: existing app inventory changed during enumeration; retry {0} of {1}." -f $progressInfo.Processed, $progressInfo.Total)
            }
            'FetchingDetected' { Update-Status 'Fetching all detected apps from Intune...' }
            'Searching' { Update-Status ("Searching WinGet for {0} unique app name(s)..." -f $progressInfo.Total) }
            'Matching' {
              $script:progressBar.MarqueeAnimationSpeed = 0
              $script:progressBar.Style = [System.Windows.Forms.ProgressBarStyle]::Continuous
              $maximum = [Math]::Max(1, [int]$progressInfo.Total)
              $script:progressBar.Maximum = $maximum
              $script:progressBar.Value = [Math]::Min([int]$progressInfo.Processed, $maximum)
              Update-Status ("Matching ({0}/{1}): {2}" -f $progressInfo.Processed, $progressInfo.Total, $progressInfo.AppName)
            }
          }
        }
      } catch {}
    }
    if ($currentContext.AsyncResult -and $currentContext.AsyncResult.IsCompleted) { Complete-WinTunerDiscoveryScan -Context $currentContext }
  })

  try {
    $context.AsyncResult = $powerShell.BeginInvoke()
    $timer.Start()
  } catch {
    try { $timer.Dispose() } catch {}
    try { $powerShell.Dispose() } catch {}
    Remove-Item -LiteralPath $progressPath, $cancelPath -Force -ErrorAction SilentlyContinue
    $script:discoveryScanContext = $null
    $script:discoveryScanRunning = $false
    $script:cancelDiscoveryScan = $false
    $script:progressBar.Visible = $false
    Update-Status "Discovery scan failed to start: $($_.Exception.Message)"
    Write-Log "Background Discovery scan failed to start: $($_.Exception.Message)"
    Update-DiscoveryActionState
  }
}

function Complete-WinTunerDiscoveryDeployment {
  param([Parameter(Mandatory=$true)][object]$Context)

  $deploymentResult = $null
  $completionError = $null
  try {
    $output = @($Context.PowerShell.EndInvoke($Context.AsyncResult))
    if ($output.Count -eq 0) {
      if ($Context.PowerShell.Streams.Error.Count -gt 0) { throw $Context.PowerShell.Streams.Error[0].Exception }
      throw 'The Discovery deployment returned no result.'
    }
    $deploymentResult = ([string]$output[$output.Count - 1]) | ConvertFrom-Json -ErrorAction Stop
  } catch {
    $completionError = $_.Exception.Message
  } finally {
    try { $Context.Timer.Stop() } catch {}
    try { $Context.Timer.Dispose() } catch {}
    try { $Context.PowerShell.Dispose() } catch {}
    Remove-Item -LiteralPath $Context.ProgressPath -Force -ErrorAction SilentlyContinue
    if ($script:discoveryDeploymentContext -eq $Context) { $script:discoveryDeploymentContext = $null }
    $script:isDiscoveryDeploymentActive = $false
    try {
      $script:progressBar.Style = [System.Windows.Forms.ProgressBarStyle]::Continuous
      $script:progressBar.Maximum = 100
      $script:progressBar.Value = 0
      $script:progressBar.Visible = $false
    } catch {}
  }

  if ($completionError) {
    Update-Status "Discovery deployment failed: $completionError"
    Write-Log "Background Discovery deployment failed: $completionError"
  } else {
    $successfulIds = [System.Collections.Generic.HashSet[string]]::new([System.StringComparer]::OrdinalIgnoreCase)
    $failedItems = [System.Collections.Generic.List[object]]::new()
    foreach ($itemResult in @($deploymentResult.Results)) {
      if ($itemResult.Succeeded) {
        $null = $successfulIds.Add([string]$itemResult.PackageId)
        Write-Log "Successfully deployed discovered app in background: $($itemResult.PackageId) v$($itemResult.EffectiveVersion)"
      } else {
        $failedItems.Add($itemResult)
        Write-Log "Discovery deployment failed for $($itemResult.Name) ($($itemResult.ReasonCode)): $($itemResult.Message)"
      }
    }

    $remaining = @($script:discoveredRaw | Where-Object { -not $successfulIds.Contains([string]$_.WingetApp.PackageID) })
    $script:discoveredRaw = [System.Collections.Generic.List[object]]::new()
    foreach ($item in $remaining) { [void]$script:discoveredRaw.Add($item) }
    Update-DiscoveredListUI
    Update-Status ("Deployment complete: {0} successful, {1} failed." -f $deploymentResult.SuccessCount, $deploymentResult.FailureCount)

    if ($failedItems.Count -gt 0) {
      $summary = "The following $($failedItems.Count) app(s) could not be deployed:$([Environment]::NewLine)$([Environment]::NewLine)"
      $summary += ($failedItems | ForEach-Object { "• $($_.Name): $($_.Message)" }) -join [Environment]::NewLine
      [void][System.Windows.Forms.MessageBox]::Show($summary, "Deployment Summary – $($failedItems.Count) Failed", [System.Windows.Forms.MessageBoxButtons]::OK, [System.Windows.Forms.MessageBoxIcon]::Warning)
    } else {
      [void][System.Windows.Forms.MessageBox]::Show("Deployment finished successfully for $($deploymentResult.SuccessCount) app(s).", 'Deploy Complete', [System.Windows.Forms.MessageBoxButtons]::OK, [System.Windows.Forms.MessageBoxIcon]::Information)
    }
  }

  Update-DiscoveryActionState
  Update-UpdateActionState
  Update-SupersededActionState
}

function Start-WinTunerDiscoveryDeployment {
  param([Parameter(Mandatory=$true)][object[]]$Apps, [Parameter(Mandatory=$true)][string]$RootPackageFolder)

  if (-not $script:isConnected -or $script:isDiscoveryDeploymentActive -or $script:discoveryScanRunning) {
    Update-DiscoveryActionState
    return
  }
  $items = @($Apps)
  if ($items.Count -eq 0) {
    Update-Status 'No discovered apps were provided.'
    return
  }

  $modulePath = Join-Path $PSScriptRoot 'Modules\WinTuner.DiscoveryDeployment.psm1'
  if (-not (Test-Path -LiteralPath $modulePath -PathType Leaf)) {
    Update-Status 'Discovery deployment failed: deployment module is missing.'
    Write-Log "Discovery deployment module missing: $modulePath"
    return
  }

  $itemsJson = $items | ConvertTo-Json -Depth 6 -Compress
  $operationId = [guid]::NewGuid().ToString('N')
  $progressPath = Join-Path ([System.IO.Path]::GetTempPath()) "wintuner-discovery-deployment-$operationId.progress.json"
  $script:isDiscoveryDeploymentActive = $true
  $script:progressBar.Style = [System.Windows.Forms.ProgressBarStyle]::Continuous
  $script:progressBar.Minimum = 0
  $script:progressBar.Maximum = [Math]::Max(1, $items.Count)
  $script:progressBar.Value = 0
  $script:progressBar.Visible = $true
  Update-Status "Starting background deployment for $($items.Count) discovered app(s)..."
  Write-Log "Starting background Discovery deployment -> Apps: $($items.Count)"
  Update-DiscoveryActionState
  Update-UpdateActionState
  Update-SupersededActionState

  $workerScript = @'
param($RepositoryRoot, $ItemsJson, $RootPackageFolder, $ProgressPath)
$ErrorActionPreference = 'Stop'
$ProgressPreference = 'SilentlyContinue'
Import-Module WinTuner -ErrorAction Stop
Import-Module (Join-Path $RepositoryRoot 'Modules\WinTuner.Core.psm1') -Force -ErrorAction Stop
Import-Module (Join-Path $RepositoryRoot 'Modules\WinTuner.Winget.psm1') -Force -ErrorAction Stop
Import-Module (Join-Path $RepositoryRoot 'Modules\WinTuner.PackageBuild.psm1') -Force -ErrorAction Stop
Import-Module (Join-Path $RepositoryRoot 'Modules\WinTuner.DiscoveryDeployment.psm1') -Force -ErrorAction Stop
function Write-DiscoveryDeploymentProgress {
  param([object]$ProgressInfo)
  $tempPath = "$ProgressPath.$([guid]::NewGuid().ToString('N')).tmp"
  try {
    [System.IO.File]::WriteAllText($tempPath, ($ProgressInfo | ConvertTo-Json -Depth 4 -Compress), [System.Text.UTF8Encoding]::new($false))
    Move-Item -LiteralPath $tempPath -Destination $ProgressPath -Force
  } finally { Remove-Item -LiteralPath $tempPath -Force -ErrorAction SilentlyContinue }
}
$items = @($ItemsJson | ConvertFrom-Json -ErrorAction Stop)
$result = Invoke-WinTunerDiscoveryDeployment -Apps $items -RootPackageFolder $RootPackageFolder -ReportProgress {
  param($ProgressInfo)
  Write-DiscoveryDeploymentProgress -ProgressInfo $ProgressInfo
}
$result | ConvertTo-Json -Depth 7 -Compress
'@

  $powerShell = [System.Management.Automation.PowerShell]::Create()
  $null = $powerShell.AddScript($workerScript).AddArgument($PSScriptRoot).AddArgument($itemsJson).AddArgument($RootPackageFolder).AddArgument($progressPath)
  $timer = New-Object System.Windows.Forms.Timer
  $timer.Interval = 150
  $context = [pscustomobject]@{ PowerShell = $powerShell; AsyncResult = $null; Timer = $timer; ProgressPath = $progressPath; LastProgress = $null }
  $script:discoveryDeploymentContext = $context

  $timer.Add_Tick({
    $currentContext = $script:discoveryDeploymentContext
    if (-not $currentContext) { return }
    if (Test-Path -LiteralPath $currentContext.ProgressPath -PathType Leaf) {
      try {
        $progressJson = Get-Content -LiteralPath $currentContext.ProgressPath -Raw -ErrorAction Stop
        if ($progressJson -and $progressJson -ne $currentContext.LastProgress) {
          $currentContext.LastProgress = $progressJson
          $progressInfo = $progressJson | ConvertFrom-Json -ErrorAction Stop
          $maximum = [Math]::Max(1, [int]$progressInfo.Total)
          $script:progressBar.Maximum = $maximum
          $script:progressBar.Value = [Math]::Min([int]$progressInfo.Processed, $maximum)
          Update-Status ("Packaging and deploying ({0}/{1}): {2}" -f $progressInfo.Processed, $progressInfo.Total, $progressInfo.AppName)
        }
      } catch {}
    }
    if ($currentContext.AsyncResult -and $currentContext.AsyncResult.IsCompleted) { Complete-WinTunerDiscoveryDeployment -Context $currentContext }
  })

  try {
    $context.AsyncResult = $powerShell.BeginInvoke()
    $timer.Start()
  } catch {
    try { $timer.Dispose() } catch {}
    try { $powerShell.Dispose() } catch {}
    Remove-Item -LiteralPath $progressPath -Force -ErrorAction SilentlyContinue
    $script:discoveryDeploymentContext = $null
    $script:isDiscoveryDeploymentActive = $false
    $script:progressBar.Visible = $false
    Update-Status "Discovery deployment failed to start: $($_.Exception.Message)"
    Write-Log "Background Discovery deployment failed to start: $($_.Exception.Message)"
    Update-DiscoveryActionState
    Update-UpdateActionState
    Update-SupersededActionState
  }
}

function Test-WinTunerProfileSwitchBusy {
  return [bool]($script:isLoginOperationActive -or $script:isUpdateOperationActive -or $script:updateScanRunning -or $script:isSupersededOperationActive -or $script:discoveryScanRunning -or $script:isDiscoveryDeploymentActive -or $script:isPackageSearchActive -or $script:isVersionLookupActive -or $script:isPackageBuildActive -or $script:isPackageUploadActive)
}

function Switch-WinTunerManualSignIn {
  param([AllowEmptyString()][string]$UserPrincipalName = '')
  if ($script:isConnected -or (Test-WinTunerProfileSwitchBusy)) {
    Update-Status 'Sign out and wait for the current operation before changing sign-in.'
    return $false
  }
  try {
    $manualSettings = Get-WinTunerTenantProfileSettings -Settings $script:settings -Profile $null -Connected $false -IsBusy $false
    if (-not (Export-WinTunerSettings -Settings $manualSettings -Path $script:settingsPath)) { throw 'Manual sign-in could not be saved. Retry Manual sign-in.' }
    $script:settings = $manualSettings
    $script:activeTenantProfile = $null
    $script:tenantProfileError = ''
    if ([string]$usernameBox.Text -cne $UserPrincipalName) { $usernameBox.Text = $UserPrincipalName }
    Update-WinTunerAuthenticationUI
    Update-Status 'Manual sign-in selected. Enter the account for the next tenant.'
    return $true
  } catch {
    $script:tenantProfileError = 'Manual sign-in could not be saved. Retry Manual sign-in.'
    if ($script:activeTenantProfile) { $usernameBox.Text = [string]$script:activeTenantProfile.UserPrincipalName }
    Update-WinTunerAuthenticationUI
    Update-Status $script:tenantProfileError
    return $false
  }
}

function Update-WinTunerSignInActions {
  if (-not $script:settings) { return }
  $canChange = (-not $script:isConnected -and -not (Test-WinTunerProfileSwitchBusy))
  if ($usernameBox) { $usernameBox.Enabled = ($canChange -and -not $script:tenantProfileError) }
  if ($clearHistoryButton) { $clearHistoryButton.Enabled = ($canChange -and -not $script:settings.ActiveTenantProfileId) }
  if ($manualSignInButton) {
    $manualSignInButton.Visible = (-not $script:isConnected)
    $manualSignInButton.Enabled = ($canChange -and ([bool]$script:settings.ActiveTenantProfileId -or $script:settings.AuthenticationMode -ne 'Interactive' -or [bool]$script:tenantProfileError))
  }
  if ($signInProfilesButton) {
    $signInProfilesButton.Visible = (-not $script:isConnected)
    $signInProfilesButton.Enabled = $canChange
  }
}

function Initialize-WinTunerActiveTenantProfile {
  $script:activeTenantProfile = $null
  $script:tenantProfileError = ''
  if (-not $script:settings.ActiveTenantProfileId) { return }
  try {
    $profiles = @(Get-WinTunerTenantProfiles)
    $matching = @($profiles | Where-Object Id -EQ $script:settings.ActiveTenantProfileId)
    if ($matching.Count -ne 1) { throw 'The selected tenant profile no longer exists. Select another profile or manual configuration.' }
    $settings = Get-WinTunerTenantProfileSettings -Settings $script:settings -Profile $matching[0] -Connected ([bool]$script:isConnected) -IsBusy (Test-WinTunerProfileSwitchBusy)
    $script:activeTenantProfile = $matching[0]
    $script:settings = $settings
    $usernameBox.Text = $matching[0].UserPrincipalName
    if ($pathBox) { $pathBox.Text = $settings.DefaultPackagePath }
    if ($defaultPathTextBox) { $defaultPathTextBox.Text = $settings.DefaultPackagePath }
  } catch { $script:tenantProfileError = $_.Exception.Message }
}

function Update-WinTunerTenantProfileSummary {
  if (-not $tenantProfileSummaryLabel) { return }
  $name = if ($script:isConnected) { [string]$script:currentTenantProfileName } elseif ($script:activeTenantProfile) { [string]$script:activeTenantProfile.Name } else { 'Manual' }
  $shortName = if ($name.Length -gt 24) { $name.Substring(0,21) + '...' } else { $name }
  if ($script:isConnected) {
    $tenantProfileSummaryLabel.Text = "Profile: $shortName | Tenant: $($script:currentGraphTenantId) | Auth: $($script:currentAuthenticationMode)"
  } elseif ($script:tenantProfileError) {
    $tenantProfileSummaryLabel.Text = 'Sign-in configuration unavailable. Choose Manual sign-in or Tenant profiles below the username.'
  } elseif ($script:activeTenantProfile) {
    $tenantProfileSummaryLabel.Text = "Profile: $shortName | Expected tenant: $($script:activeTenantProfile.TenantId) | Auth: $($script:activeTenantProfile.AuthenticationMode)"
  } else {
    $tenantProfileSummaryLabel.Text = "Profile: Manual | Auth: $($script:settings.AuthenticationMode)"
  }
}

function Show-WinTunerTenantProfiles {
  $dialog = New-Object System.Windows.Forms.Form
  $dialog.Text = 'Tenant profiles'
  $dialog.ClientSize = New-Object System.Drawing.Size(720,425)
  $dialog.StartPosition = 'CenterParent'
  $dialog.FormBorderStyle = 'FixedDialog'
  $dialog.MaximizeBox = $false
  $dialog.MinimizeBox = $false
  $list = New-Object System.Windows.Forms.ListBox
  $list.Location = New-Object System.Drawing.Point(15,15)
  $list.Size = New-Object System.Drawing.Size(690,125)
  $list.DisplayMember = 'Name'
  $dialog.Controls.Add($list)
  $info = New-Object System.Windows.Forms.Label
  $info.Location = New-Object System.Drawing.Point(15,145)
  $info.Size = New-Object System.Drawing.Size(690,40)
  $dialog.Controls.Add($info)
  $nameLabel = New-Object System.Windows.Forms.Label
  $nameLabel.Text = 'Save current configuration as:'
  $nameLabel.Location = New-Object System.Drawing.Point(15,195)
  $nameLabel.Size = New-Object System.Drawing.Size(200,20)
  $dialog.Controls.Add($nameLabel)
  $name = New-Object System.Windows.Forms.TextBox
  $name.Location = New-Object System.Drawing.Point(220,192)
  $name.Width = 480
  $name.MaxLength = 80
  $dialog.Controls.Add($name)
  $tenantLabel = New-Object System.Windows.Forms.Label
  $tenantLabel.Text = 'Expected tenant ID (GUID):'
  $tenantLabel.Location = New-Object System.Drawing.Point(15,225)
  $tenantLabel.Size = New-Object System.Drawing.Size(200,20)
  $dialog.Controls.Add($tenantLabel)
  $tenant = New-Object System.Windows.Forms.TextBox
  $tenant.Location = New-Object System.Drawing.Point(220,222)
  $tenant.Width = 480
  $tenant.Text = if ($script:isConnected) { $script:currentGraphTenantId } else { $script:settings.EntraTenantId }
  $tenant.ReadOnly = [bool]$script:isConnected
  $dialog.Controls.Add($tenant)
  $secret = New-Object System.Windows.Forms.CheckBox
  $secret.Text = 'Include the existing DPAPI-protected client secret (this Windows user only)'
  $secret.Location = New-Object System.Drawing.Point(15,255)
  $secret.Size = New-Object System.Drawing.Size(690,25)
  $secret.Enabled = ($script:settings.AuthenticationMode -eq 'ClientSecret' -and -not [string]::IsNullOrWhiteSpace($script:settings.EntraClientSecretProtected))
  $dialog.Controls.Add($secret)
  $hint = New-Object System.Windows.Forms.Label
  $hint.Text = 'Profiles store the username and package folder explicitly. No passwords or tokens are saved. Switching requires logout and idle operations. Saving does not switch the current session.'
  $hint.Location = New-Object System.Drawing.Point(15,287)
  $hint.Size = New-Object System.Drawing.Size(690,45)
  $dialog.Controls.Add($hint)
  $state = @{ Apply = $false; Profile = $null }
  $settingsSnapshot = $script:settings.Clone()
  $upnSnapshot = [string]$usernameBox.Text
  $canSwitch = (-not $script:isConnected -and -not (Test-WinTunerProfileSwitchBusy))
  $refresh = {
    $list.Items.Clear()
    try { foreach ($p in @(Get-WinTunerTenantProfiles)) { [void]$list.Items.Add($p) }; $info.Text = 'Select a saved profile, or save the current authentication configuration below.' }
    catch { $info.Text = $_.Exception.Message }
  }.GetNewClosure()
  $list.Add_SelectedIndexChanged({
    if ($list.SelectedItem) { $p = $list.SelectedItem; $info.Text = "Tenant: $($p.TenantId)`nAuth: $($p.AuthenticationMode) | Identity: $($p.UserPrincipalName)$($p.ClientId)" }
  }.GetNewClosure())
  $use = New-Object System.Windows.Forms.Button
  $use.Text = 'Use selected'
  $use.Location = New-Object System.Drawing.Point(15,350)
  $use.Size = New-Object System.Drawing.Size(125,30)
  $use.Enabled = $canSwitch
  $use.Add_Click({ if ($list.SelectedItem) { $state.Profile = $list.SelectedItem; $state.Apply = $true; $dialog.Close() } }.GetNewClosure())
  $dialog.Controls.Add($use)
  $manual = New-Object System.Windows.Forms.Button
  $manual.Text = 'Manual configuration'
  $manual.Location = New-Object System.Drawing.Point(150,350)
  $manual.Size = New-Object System.Drawing.Size(160,30)
  $manual.Enabled = $canSwitch
  $manual.Add_Click({ $state.Apply = $true; $state.Profile = $null; $dialog.Close() }.GetNewClosure())
  $dialog.Controls.Add($manual)
  $save = New-Object System.Windows.Forms.Button
  $save.Text = 'Save as new profile'
  $save.Location = New-Object System.Drawing.Point(320,350)
  $save.Size = New-Object System.Drawing.Size(155,30)
  $save.Enabled = (-not (Test-WinTunerProfileSwitchBusy))
  $save.Add_Click({
    try {
      $protected = if ($secret.Checked) { [string]$settingsSnapshot.EntraClientSecretProtected } else { '' }
      $profile = New-WinTunerTenantProfile -Name $name.Text -TenantId $tenant.Text -AuthenticationMode $settingsSnapshot.AuthenticationMode -UserPrincipalName $upnSnapshot -ClientId $settingsSnapshot.EntraClientId -CertificateThumbprint $settingsSnapshot.EntraCertificateThumbprint -EntraClientSecretProtected $protected -DefaultPackagePath $settingsSnapshot.DefaultPackagePath
      Set-WinTunerTenantProfile -Profile $profile
      & $refresh
      $list.SelectedIndex = $list.Items.Count - 1
      $name.Clear()
    } catch { [void][System.Windows.Forms.MessageBox]::Show($_.Exception.Message, 'Profile not saved') }
  }.GetNewClosure())
  $dialog.Controls.Add($save)
  $delete = New-Object System.Windows.Forms.Button
  $delete.Text = 'Delete selected'
  $delete.Location = New-Object System.Drawing.Point(485,350)
  $delete.Size = New-Object System.Drawing.Size(130,30)
  $delete.Enabled = $canSwitch
  $delete.Add_Click({
    if (-not $list.SelectedItem) { return }
    if ([System.Windows.Forms.MessageBox]::Show('Delete this saved profile? Its protected secret copy is removed too.', 'Delete profile', 'YesNo', 'Warning') -ne 'Yes') { return }
    try { Set-WinTunerTenantProfile -Profile $list.SelectedItem -Remove; & $refresh }
    catch { [void][System.Windows.Forms.MessageBox]::Show($_.Exception.Message, 'Profile not deleted') }
  }.GetNewClosure())
  $dialog.Controls.Add($delete)
  & $refresh
  try { [void]$dialog.ShowDialog($form) } finally { $dialog.Dispose() }
  if ($state.Apply) {
    try {
      # Re-read on use: another GUI instance may have removed or changed the selected profile.
      $profile = $null
      if ($state.Profile) {
        $found = @(Get-WinTunerTenantProfiles | Where-Object Id -EQ $state.Profile.Id)
        if ($found.Count -ne 1) { throw 'The selected profile no longer exists.' }
        $profile = $found[0]
      }
      $newSettings = Get-WinTunerTenantProfileSettings -Settings $script:settings -Profile $profile -Connected ([bool]$script:isConnected) -IsBusy (Test-WinTunerProfileSwitchBusy)
      if (-not (Export-WinTunerSettings -Settings $newSettings -Path $script:settingsPath)) { throw 'Could not save the selected profile. Configuration unchanged.' }
      $script:settings = $newSettings
      $script:activeTenantProfile = $profile
      $script:tenantProfileError = ''
      $usernameBox.Text = $newSettings.LastUser
      $pathBox.Text = $newSettings.DefaultPackagePath
      $defaultPathTextBox.Text = $newSettings.DefaultPackagePath
      Set-ConnectedUIState -Connected $false
      Update-PackageActionState
      $profileLabel = if ($profile) { $profile.Name } else { 'Manual' }
      Update-Status "Selected tenant profile: $profileLabel. Sign in to verify tenant access."
      Write-Log "Tenant profile selected: $profileLabel; authentication: $($newSettings.AuthenticationMode)."
    } catch { [void][System.Windows.Forms.MessageBox]::Show($_.Exception.Message, 'Profile switch blocked') }
  } elseif (-not $script:isConnected -and -not (Test-WinTunerProfileSwitchBusy)) {
    Initialize-WinTunerActiveTenantProfile
    Update-WinTunerAuthenticationUI
  }
}

function Get-WinTunerConfiguredAuthentication {
  $mode = if ($script:settings -and [string]$script:settings.AuthenticationMode -in @('Interactive', 'ClientSecret', 'Certificate')) {
    [string]$script:settings.AuthenticationMode
  } else {
    'Interactive'
  }

  $validation = Test-WinTunerAuthenticationConfiguration -Mode $mode -UserPrincipalName ([string]$usernameBox.Text) -TenantId ([string]$script:settings.EntraTenantId) -ClientId ([string]$script:settings.EntraClientId) -CertificateThumbprint ([string]$script:settings.EntraCertificateThumbprint)
  if ($script:tenantProfileError) { $validation.IsValid = $false; $validation.Reason = $script:tenantProfileError }
  return $validation
}

function Update-WinTunerLoginButtonState {
  if (-not $loginButton) { return }
  $validation = Get-WinTunerConfiguredAuthentication
  $loginButton.Enabled = (
    -not [bool]$script:isConnected -and
    -not [bool]$script:isLoginOperationActive -and
    -not (Test-WinTunerProfileSwitchBusy) -and
    [bool]$validation.IsValid
  )
}

function Update-WinTunerAuthenticationUI {
  if (-not $script:settings) { return }
  $validation = Get-WinTunerConfiguredAuthentication
  $isInteractive = ($validation.Mode -eq 'Interactive')
  $showLoginControls = -not [bool]$script:isConnected

  if ($usernameLabel) {
    $usernameLabel.Visible = ($showLoginControls -and $isInteractive)
    $usernameLabel.Text = 'Username:'
  }
  if ($usernameBox) {
    $usernameBox.Visible = ($showLoginControls -and $isInteractive)
  }
  if ($clearHistoryButton) {
    $clearHistoryButton.Visible = ($showLoginControls -and $isInteractive)
  }
  if ($rememberCheckBox) {
    $rememberCheckBox.Visible = ($showLoginControls -and $isInteractive)
  }
  if ($authSummaryLabel) {
    $authSummaryLabel.Visible = ($showLoginControls -and -not $isInteractive)
    if (-not $isInteractive) {
      $modeText = if ($validation.Mode -eq 'ClientSecret') { 'Client secret' } else { 'Certificate' }
      $authSummaryLabel.Text = "$modeText | Tenant: $($validation.TenantId) | Client: $($validation.ClientId)"
    } else {
      $authSummaryLabel.Text = ''
    }
  }
  if ($usernameError) {
    $usernameError.Visible = $showLoginControls
    $usernameError.Text = if (-not $validation.IsValid) { $validation.Reason } elseif ($script:settings.ActiveTenantProfileId -and $isInteractive) { 'Editing the username switches to Manual sign-in. Use Tenant profiles to choose another saved customer.' } elseif ($script:settings.ActiveTenantProfileId) { 'This profile uses application authentication. Choose Manual sign-in to use a user account.' } else { '' }
    $usernameError.ForeColor = if ($validation.IsValid) { [System.Drawing.Color]::DodgerBlue } else { [System.Drawing.Color]::FromArgb(220,80,80) }
  }
  if ($authenticationSettingsButton) {
    $authenticationSettingsButton.Enabled = (-not [bool]$script:isConnected -and -not [bool]$script:isLoginOperationActive)
  }
  Update-WinTunerTenantProfileSummary
  Update-WinTunerSignInActions

  Update-WinTunerLoginButtonState
}

function Show-WinTunerClientSecretPrompt {
  $dialog = New-Object System.Windows.Forms.Form
  $dialog.Text = 'Client Secret'
  $dialog.Size = New-Object System.Drawing.Size(520, 190)
  $dialog.StartPosition = [System.Windows.Forms.FormStartPosition]::CenterParent
  $dialog.FormBorderStyle = [System.Windows.Forms.FormBorderStyle]::FixedDialog
  $dialog.MaximizeBox = $false
  $dialog.MinimizeBox = $false
  $dialog.ShowInTaskbar = $false

  $label = New-Object System.Windows.Forms.Label
  $label.Text = 'Enter the client secret. It is used for this login only and is never saved.'
  $label.Location = New-Object System.Drawing.Point(15, 15)
  $label.Size = New-Object System.Drawing.Size(475, 35)
  $dialog.Controls.Add($label)

  $secretBox = New-Object System.Windows.Forms.TextBox
  $secretBox.Location = New-Object System.Drawing.Point(15, 55)
  $secretBox.Width = 475
  $secretBox.UseSystemPasswordChar = $true
  $dialog.Controls.Add($secretBox)

  $okButton = New-Object System.Windows.Forms.Button
  $okButton.Text = 'Login'
  $okButton.Location = New-Object System.Drawing.Point(315, 100)
  $okButton.DialogResult = [System.Windows.Forms.DialogResult]::OK
  $dialog.Controls.Add($okButton)

  $cancelButton = New-Object System.Windows.Forms.Button
  $cancelButton.Text = 'Cancel'
  $cancelButton.Location = New-Object System.Drawing.Point(405, 100)
  $cancelButton.DialogResult = [System.Windows.Forms.DialogResult]::Cancel
  $dialog.Controls.Add($cancelButton)

  $dialog.AcceptButton = $okButton
  $dialog.CancelButton = $cancelButton
  $secretBox.Select()

  try {
    if ($dialog.ShowDialog($form) -ne [System.Windows.Forms.DialogResult]::OK) {
      return $null
    }
    return [string]$secretBox.Text
  } finally {
    $secretBox.Clear()
    $dialog.Dispose()
  }
}

function Show-WinTunerAuthenticationSettings {
  if ($script:isConnected -or $script:isLoginOperationActive) {
    Update-Status 'Authentication settings can only be changed while disconnected.'
    return
  }

  $dialog = New-Object System.Windows.Forms.Form
  $dialog.Text = 'Authentication Options'
  $dialog.Size = New-Object System.Drawing.Size(620, 550)
  $dialog.StartPosition = [System.Windows.Forms.FormStartPosition]::CenterParent
  $dialog.FormBorderStyle = [System.Windows.Forms.FormBorderStyle]::FixedDialog
  $dialog.MaximizeBox = $false
  $dialog.MinimizeBox = $false
  $dialog.ShowInTaskbar = $false

  $modeLabel = New-Object System.Windows.Forms.Label
  $modeLabel.Text = 'Authentication mode:'
  $modeLabel.Location = New-Object System.Drawing.Point(20, 25)
  $modeLabel.AutoSize = $true
  $dialog.Controls.Add($modeLabel)

  $modeBox = New-Object System.Windows.Forms.ComboBox
  $modeBox.DropDownStyle = [System.Windows.Forms.ComboBoxStyle]::DropDownList
  $modeBox.Location = New-Object System.Drawing.Point(190, 22)
  $modeBox.Width = 370
  [void]$modeBox.Items.Add('Interactive user')
  [void]$modeBox.Items.Add('Client secret')
  [void]$modeBox.Items.Add('Certificate')
  $modeBox.SelectedIndex = switch ([string]$script:settings.AuthenticationMode) {
    'ClientSecret' { 1 }
    'Certificate' { 2 }
    default { 0 }
  }
  $dialog.Controls.Add($modeBox)

  $tenantLabel = New-Object System.Windows.Forms.Label
  $tenantLabel.Text = 'Tenant ID or domain:'
  $tenantLabel.Location = New-Object System.Drawing.Point(20, 75)
  $tenantLabel.AutoSize = $true
  $dialog.Controls.Add($tenantLabel)

  $tenantBox = New-Object System.Windows.Forms.TextBox
  $tenantBox.Location = New-Object System.Drawing.Point(190, 72)
  $tenantBox.Width = 370
  $tenantBox.Text = [string]$script:settings.EntraTenantId
  $dialog.Controls.Add($tenantBox)

  $clientLabel = New-Object System.Windows.Forms.Label
  $clientLabel.Text = 'Application (client) ID:'
  $clientLabel.Location = New-Object System.Drawing.Point(20, 115)
  $clientLabel.AutoSize = $true
  $dialog.Controls.Add($clientLabel)

  $clientBox = New-Object System.Windows.Forms.TextBox
  $clientBox.Location = New-Object System.Drawing.Point(190, 112)
  $clientBox.Width = 370
  $clientBox.Text = [string]$script:settings.EntraClientId
  $dialog.Controls.Add($clientBox)

  $secretLabel = New-Object System.Windows.Forms.Label
  $secretLabel.Text = 'Client secret:'
  $secretLabel.Location = New-Object System.Drawing.Point(20, 155)
  $secretLabel.AutoSize = $true
  $dialog.Controls.Add($secretLabel)

  $secretBox = New-Object System.Windows.Forms.TextBox
  $secretBox.Location = New-Object System.Drawing.Point(190, 152)
  $secretBox.Width = 370
  $secretBox.UseSystemPasswordChar = $true
  $dialog.Controls.Add($secretBox)

  $storeSecretCheckBox = New-Object System.Windows.Forms.CheckBox
  $storeSecretCheckBox.Text = 'Store securely for this Windows user'
  $storeSecretCheckBox.Location = New-Object System.Drawing.Point(190, 185)
  $storeSecretCheckBox.AutoSize = $true
  $storeSecretCheckBox.Checked = -not [string]::IsNullOrWhiteSpace([string]$script:settings.EntraClientSecretProtected)
  $dialog.Controls.Add($storeSecretCheckBox)

  $certificateLabel = New-Object System.Windows.Forms.Label
  $certificateLabel.Text = 'Certificate thumbprint:'
  $certificateLabel.Location = New-Object System.Drawing.Point(20, 225)
  $certificateLabel.AutoSize = $true
  $dialog.Controls.Add($certificateLabel)

  $certificateBox = New-Object System.Windows.Forms.TextBox
  $certificateBox.Location = New-Object System.Drawing.Point(190, 222)
  $certificateBox.Width = 370
  $certificateBox.Text = [string]$script:settings.EntraCertificateThumbprint
  $dialog.Controls.Add($certificateBox)

  $informationLabel = New-Object System.Windows.Forms.Label
  $informationLabel.Location = New-Object System.Drawing.Point(20, 270)
  $informationLabel.Size = New-Object System.Drawing.Size(540, 165)
  $dialog.Controls.Add($informationLabel)

  $saveButton = New-Object System.Windows.Forms.Button
  $saveButton.Text = 'Save'
  $saveButton.Location = New-Object System.Drawing.Point(385, 455)
  $saveButton.Width = 80
  $dialog.Controls.Add($saveButton)

  $cancelButton = New-Object System.Windows.Forms.Button
  $cancelButton.Text = 'Cancel'
  $cancelButton.Location = New-Object System.Drawing.Point(480, 455)
  $cancelButton.Width = 80
  $cancelButton.DialogResult = [System.Windows.Forms.DialogResult]::Cancel
  $dialog.Controls.Add($cancelButton)
  $dialog.CancelButton = $cancelButton

  $updateDialogState = {
    $isAppOnly = ($modeBox.SelectedIndex -gt 0)
    $isCertificate = ($modeBox.SelectedIndex -eq 2)
    $tenantLabel.Enabled = $isAppOnly
    $tenantBox.Enabled = $isAppOnly
    $clientLabel.Enabled = $isAppOnly
    $clientBox.Enabled = $isAppOnly
    $isClientSecret = ($modeBox.SelectedIndex -eq 1)
    $secretLabel.Enabled = $isClientSecret
    $secretBox.Enabled = ($isClientSecret -and $storeSecretCheckBox.Checked)
    $storeSecretCheckBox.Enabled = $isClientSecret
    $certificateLabel.Enabled = $isCertificate
    $certificateBox.Enabled = $isCertificate
    $permissionLines = if (-not $isAppOnly) {
      @(
        'USER LOGIN (Interactive)'
        'No customer-owned Entra App Registration is required.'
        'The shared WinTuner sign-in requests these delegated Microsoft Graph permissions:'
        'DeviceManagementApps.ReadWrite.All'
        'DeviceManagementConfiguration.ReadWrite.All'
        'DeviceManagementManagedDevices.Read.All'
        'Directory.Read.All'
        'Admin consent and an appropriate Intune role are required.'
      )
    } else {
      $linesForApp = @(
        'ENTRA APPLICATION (Client secret or certificate)'
        'Add only these Microsoft Graph > Application permissions:'
        'DeviceManagementApps.ReadWrite.All'
        'DeviceManagementManagedDevices.Read.All'
        'Grant admin consent. Delegated permissions and User.Read are not required for this App Registration.'
      )
      if ($isCertificate) {
        $linesForApp += 'Certificate: the certificate and private key must exist in CurrentUser\My; private-key material is not copied.'
      } elseif ($storeSecretCheckBox.Checked) {
        $linesForApp += 'Secret: leave this field blank to keep the existing DPAPI-protected value, or enter a new value to replace it; plaintext is never saved or logged.'
      } else {
        $linesForApp += 'Secret: enable secure storage for DPAPI-protected reuse, or leave it cleared to be prompted at each login; plaintext is never saved or logged.'
      }
      $linesForApp
    }
    $informationLabel.Text = $permissionLines -join [Environment]::NewLine
  }.GetNewClosure()
  $modeBox.Add_SelectedIndexChanged($updateDialogState)
  $storeSecretCheckBox.Add_CheckedChanged($updateDialogState)
  & $updateDialogState

  $settingsReference = $script:settings
  $settingsPathReference = $script:settingsPath

  $saveButton.Add_Click({
    $mode = switch ($modeBox.SelectedIndex) {
      1 { 'ClientSecret' }
      2 { 'Certificate' }
      default { 'Interactive' }
    }
    $validation = if ($mode -eq 'Interactive') {
      [pscustomobject]@{
        IsValid = $true
        Reason = ''
        TenantId = ([string]$tenantBox.Text).Trim()
        ClientId = ([string]$clientBox.Text).Trim()
        CertificateThumbprint = ConvertTo-WinTunerCertificateThumbprint -Thumbprint ([string]$certificateBox.Text)
      }
    } else {
      Test-WinTunerAuthenticationConfiguration -Mode $mode -TenantId ([string]$tenantBox.Text) -ClientId ([string]$clientBox.Text) -CertificateThumbprint ([string]$certificateBox.Text)
    }
    if (-not $validation.IsValid) {
      [void][System.Windows.Forms.MessageBox]::Show($validation.Reason, 'Invalid Authentication Configuration', [System.Windows.Forms.MessageBoxButtons]::OK, [System.Windows.Forms.MessageBoxIcon]::Warning)
      return
    }

    $protectedClientSecret = ''
    if ($mode -eq 'ClientSecret' -and $storeSecretCheckBox.Checked) {
      if (-not [string]::IsNullOrWhiteSpace([string]$secretBox.Text)) {
        try {
          $protectedClientSecret = Protect-WinTunerClientSecretForCurrentUser -ClientSecret ([string]$secretBox.Text)
          $secretBox.Clear()
        } catch {
          [void][System.Windows.Forms.MessageBox]::Show($_.Exception.Message, 'Client Secret Error', [System.Windows.Forms.MessageBoxButtons]::OK, [System.Windows.Forms.MessageBoxIcon]::Error)
          return
        }
      } elseif (-not [string]::IsNullOrWhiteSpace([string]$settingsReference.EntraClientSecretProtected)) {
        $protectedClientSecret = [string]$settingsReference.EntraClientSecretProtected
      } else {
        [void][System.Windows.Forms.MessageBox]::Show('Enter the client secret to store it securely, or clear the storage checkbox to be prompted at each login.', 'Client Secret Required', [System.Windows.Forms.MessageBoxButtons]::OK, [System.Windows.Forms.MessageBoxIcon]::Warning)
        return
      }
    }

    $settingsReference.AuthenticationMode = $mode
    $settingsReference.ActiveTenantProfileId = ''
    $settingsReference.EntraTenantId = $validation.TenantId
    $settingsReference.EntraClientId = $validation.ClientId
    $settingsReference.EntraClientSecretProtected = $protectedClientSecret
    $settingsReference.EntraCertificateThumbprint = $validation.CertificateThumbprint
    if (-not (Export-WinTunerSettings -Settings $settingsReference -Path $settingsPathReference)) {
      [void][System.Windows.Forms.MessageBox]::Show('Authentication settings could not be saved.', 'Settings Error', [System.Windows.Forms.MessageBoxButtons]::OK, [System.Windows.Forms.MessageBoxIcon]::Error)
      return
    }

    Initialize-WinTunerActiveTenantProfile
    Update-WinTunerAuthenticationUI
    Update-Status "Authentication mode saved: $mode"
    $secretStorageState = if (-not [string]::IsNullOrWhiteSpace($protectedClientSecret)) { 'protected client secret saved for the current Windows user' } else { 'no client secret saved' }
    Write-Log "Authentication configuration changed to $mode; $secretStorageState."
    $dialog.DialogResult = [System.Windows.Forms.DialogResult]::OK
    $dialog.Close()
  }.GetNewClosure())

  try {
    [void]$dialog.ShowDialog($form)
  } finally {
    $secretBox.Clear()
    $dialog.Dispose()
  }
}
function Show-WinTunerLoginError {
  param([Parameter(Mandatory=$true)][string]$Message)

  $isAppOnly = (
    $script:settings -and
    [string]$script:settings.AuthenticationMode -in @('ClientSecret', 'Certificate')
  )
  if ($isAppOnly -and $Message -imatch 'Forbidden|Required Application permission') {
    $requiredPermission = if ($Message -imatch 'DeviceManagementManagedDevices\.Read\.All') {
      'DeviceManagementManagedDevices.Read.All'
    } else {
      'DeviceManagementApps.ReadWrite.All'
    }
    $permissionMessage = @"
App-only authentication reached Microsoft Graph, but Intune access was denied (403 Forbidden).

Required permission for the failed check:
Microsoft Graph > Application permissions

$requiredPermission

Select Grant admin consent. A delegated permission with the same name does not authorize app-only access.

WinTuner requested a fresh app-only token during this login, so an older WinTuner token was not reused. If consent was granted recently, allow time for propagation and sign in again. Also verify that the tenant has an active Microsoft Intune license.
"@
    [void][System.Windows.Forms.MessageBox]::Show(
      $permissionMessage.Trim(),
      'App-only Intune Access Denied',
      [System.Windows.Forms.MessageBoxButtons]::OK,
      [System.Windows.Forms.MessageBoxIcon]::Warning
    )
    return
  }

  if ($Message -imatch 'network|connection|timeout|unreachable') {
    [void][System.Windows.Forms.MessageBox]::Show("Network error: Please check your internet connection.$([Environment]::NewLine)$([Environment]::NewLine)Details: $Message", 'Network Error', [System.Windows.Forms.MessageBoxButtons]::OK, [System.Windows.Forms.MessageBoxIcon]::Error)
  } elseif ($Message -imatch 'unauthorized|authentication|credential|access') {
    [void][System.Windows.Forms.MessageBox]::Show("Authentication failed: Please check your credentials.$([Environment]::NewLine)$([Environment]::NewLine)Details: $Message", 'Authentication Error', [System.Windows.Forms.MessageBoxButtons]::OK, [System.Windows.Forms.MessageBoxIcon]::Error)
  } else {
    [void][System.Windows.Forms.MessageBox]::Show("Login failed: $Message", 'Login Error', [System.Windows.Forms.MessageBoxButtons]::OK, [System.Windows.Forms.MessageBoxIcon]::Error)
  }
}

function Complete-WinTunerLoginVerification {
  param([Parameter(Mandatory=$true)][object]$Context)
  $verificationResult = $null
  $completionError = $null
  try {
    $output = @($Context.PowerShell.EndInvoke($Context.AsyncResult))
    if ($output.Count -eq 0) {
      if ($Context.PowerShell.Streams.Error.Count -gt 0) { throw $Context.PowerShell.Streams.Error[0].Exception }
      throw 'The connection verification returned no result.'
    }
    $verificationResult = ([string]$output[-1]) | ConvertFrom-Json -ErrorAction Stop
  } catch { $completionError = $_.Exception.Message
  } finally {
    try { $Context.Timer.Stop() } catch {}
    try { $Context.Timer.Dispose() } catch {}
    try { $Context.PowerShell.Dispose() } catch {}
    if ($script:loginVerificationContext -eq $Context) { $script:loginVerificationContext = $null }
    $script:isLoginOperationActive = $false
  }
  $errorMessage = if ($completionError) { $completionError } elseif (-not $verificationResult.Succeeded) {
    if ($verificationResult.ErrorMessage) { [string]$verificationResult.ErrorMessage } else { 'Authentication error or connection verification failed.' }
  } else { '' }
  if ($errorMessage) {
    try { Disconnect-WtWinTuner -ErrorAction SilentlyContinue } catch {}
    Disconnect-WinTunerGraph
    $script:isConnected = $false
    $script:currentUserUpn = ''
    $script:currentIdentityLabel = ''
    $script:currentAuthenticationMode = 'Interactive'
    $script:currentGraphTenantId = ''
    $script:currentClientId = ''
    Show-WinTunerLoginError -Message $errorMessage
    Update-Status ("Login canceled/failed: {0}" -f $errorMessage)
    $attemptCount = if ($verificationResult) { [int]$verificationResult.Attempts } else { 0 }
    Write-Log "Login verification failed after $attemptCount attempt(s): $errorMessage"
    $loginButton.Text = 'Login to Tenant'
    Set-ConnectedUIState -Connected $false
    Update-PackageSearchActionState
    return
  }
  $script:isConnected = $true
  $script:currentUserUpn = [string]$Context.Upn
  $script:currentIdentityLabel = [string]$Context.IdentityLabel
  $script:currentTenantProfileName = [string]$Context.ProfileName
  $script:currentAuthenticationMode = [string]$Context.AuthenticationMode
  $script:currentClientId = [string]$Context.ClientId
  $script:currentGraphTenantId = if (-not [string]::IsNullOrWhiteSpace([string]$verificationResult.GraphTenantId)) { [string]$verificationResult.GraphTenantId } else { [string]$Context.GraphTenantId }
  Update-Status "Login success using $($script:currentAuthenticationMode); connection verified after $($verificationResult.Attempts) attempt(s)."
  Write-Log "Login connection verified using $($script:currentAuthenticationMode) after $($verificationResult.Attempts) attempt(s)."
  if ($script:currentAuthenticationMode -eq 'Interactive') {
    if ($rememberCheckBox) { $script:settings.RememberMe = [bool]$rememberCheckBox.Checked }
    if ($script:settings.RememberMe) { $script:settings.LastUser = $Context.Upn } else { $script:settings.LastUser = '' }
    Add-RecentUser -Upn $Context.Upn
    $usernameBox.Items.Clear()
    foreach ($user in @($script:settings.RecentUsers)) { if ($user) { [void]$usernameBox.Items.Add($user) } }
    [void](Export-WinTunerSettings -Settings $script:settings -Path $script:settingsPath)
  }
  $loginButton.Text = 'Login to Tenant'
  Set-ConnectedUIState -Connected $true
  Update-PackageActionState
  Update-PackageSearchActionState
  if ($script:settings.AutoCheckUpdates) {
    Write-Log 'Auto-check for updates enabled - triggering update search'
    Update-Status 'Auto-checking for updates...'
    try {
      $tabControl.SelectedTab = $tabUpdate
      $updateSearchButton.PerformClick()
    } catch { Write-Log "Auto-check for updates failed: $($_.Exception.Message)" }
  }
}

function Start-WinTunerLogin {
  if ($script:isLoginOperationActive -or $script:isConnected) { return }
  if ($script:settings.ActiveTenantProfileId -and (Test-WinTunerProfileSwitchBusy)) {
    Update-Status 'Wait for the current operation to finish before signing in with a tenant profile.'
    return
  }
  Initialize-WinTunerActiveTenantProfile
  $configuration = Get-WinTunerConfiguredAuthentication
  if (-not $configuration.IsValid) {
    [void][System.Windows.Forms.MessageBox]::Show($configuration.Reason, 'Invalid Authentication Configuration', [System.Windows.Forms.MessageBoxButtons]::OK, [System.Windows.Forms.MessageBoxIcon]::Warning)
    Update-WinTunerAuthenticationUI
    return
  }
  $clientSecret = $null
  if ($configuration.Mode -eq 'ClientSecret') {
    if (-not [string]::IsNullOrWhiteSpace([string]$script:settings.EntraClientSecretProtected)) {
      try {
        $clientSecret = Unprotect-WinTunerClientSecretForCurrentUser -ProtectedClientSecret ([string]$script:settings.EntraClientSecretProtected)
      } catch {
        [void][System.Windows.Forms.MessageBox]::Show($_.Exception.Message, 'Saved Client Secret Unavailable', [System.Windows.Forms.MessageBoxButtons]::OK, [System.Windows.Forms.MessageBoxIcon]::Warning)
        Update-Status 'Login blocked: the saved client secret could not be decrypted.'
        Write-Log 'Client-secret login blocked because the protected value could not be decrypted for the current Windows user.'
        Update-WinTunerAuthenticationUI
        return
      }
    } else {
      $clientSecret = Show-WinTunerClientSecretPrompt
    }
    if ($null -eq $clientSecret) {
      Update-Status 'Login canceled before authentication.'
      Update-WinTunerAuthenticationUI
      return
    }
    $configuration = Test-WinTunerAuthenticationConfiguration -Mode ClientSecret -TenantId $configuration.TenantId -ClientId $configuration.ClientId -ClientSecret $clientSecret -RequireSecret
    if (-not $configuration.IsValid) {
      [void][System.Windows.Forms.MessageBox]::Show($configuration.Reason, 'Invalid Authentication Configuration', [System.Windows.Forms.MessageBoxButtons]::OK, [System.Windows.Forms.MessageBoxIcon]::Warning)
      $clientSecret = $null
      Update-WinTunerAuthenticationUI
      return
    }
  } elseif ($configuration.Mode -eq 'Certificate') {
    $certificateValidation = Test-WinTunerCertificateAvailable -Thumbprint $configuration.CertificateThumbprint
    if (-not $certificateValidation.IsAvailable) {
      [void][System.Windows.Forms.MessageBox]::Show($certificateValidation.Reason, 'Certificate Unavailable', [System.Windows.Forms.MessageBoxButtons]::OK, [System.Windows.Forms.MessageBoxIcon]::Warning)
      Update-Status "Login blocked: $($certificateValidation.Reason)"
      Write-Log "Certificate login blocked: $($certificateValidation.Reason)"
      Update-WinTunerAuthenticationUI
      return
    }
    $certificateValidation = $null
  }
  $modulePath = Join-Path $PSScriptRoot 'Modules\WinTuner.Connection.psm1'
  if (-not (Test-Path -LiteralPath $modulePath -PathType Leaf)) {
    $clientSecret = $null
    Update-Status 'Login failed: connection verification module is missing.'
    Write-Log "Connection verification module missing: $modulePath"
    return
  }
  $script:isLoginOperationActive = $true
  $script:isConnected = $false
  $loginButton.Enabled = $false
  $loginButton.Text = 'Connecting...'
  Update-WinTunerAuthenticationUI
  Update-Status "Connecting to tenant using $($configuration.Mode)..."
  Update-PackageSearchActionState
  $connectionParameters = $null
  $graphContext = $null
  try {
    $connectionParameters = New-WinTunerModuleConnectionParameters -Mode $configuration.Mode -UserPrincipalName ([string]$usernameBox.Text) -TenantId $configuration.TenantId -ClientId $configuration.ClientId -ClientSecret $clientSecret -CertificateThumbprint $configuration.CertificateThumbprint
    if ($script:activeTenantProfile) { $connectionParameters.TenantId = $script:activeTenantProfile.TenantId }
    if ($configuration.Mode -in @('ClientSecret', 'Certificate')) {
      try { Disconnect-WtWinTuner -ErrorAction SilentlyContinue } catch {}
      $tokenCacheReset = Clear-WinTunerAppOnlyTokenCache
      if ($tokenCacheReset.Cleared) {
        Write-Log 'Cleared the dedicated WinTuner app-only token cache before authentication.'
      } else {
        Write-Log 'No existing WinTuner app-only token cache was present before authentication.'
      }
    }
    Disconnect-WinTunerGraph
    $null = Connect-WtWinTuner @connectionParameters
    if ($configuration.Mode -eq 'ClientSecret') {
      $graphContext = Connect-WinTunerGraph -AuthenticationMode ClientSecret -TenantId $configuration.TenantId -ClientId $configuration.ClientId -ClientSecret $clientSecret
    } elseif ($configuration.Mode -eq 'Certificate') {
      $graphContext = Connect-WinTunerGraph -AuthenticationMode Certificate -TenantId $configuration.TenantId -ClientId $configuration.ClientId -CertificateThumbprint $configuration.CertificateThumbprint
    }
  } catch {
    $message = Protect-WinTunerAuthenticationErrorMessage -Message $_.Exception.Message -Secret $clientSecret
    $script:isLoginOperationActive = $false
    try { Disconnect-WtWinTuner -ErrorAction SilentlyContinue } catch {}
    Disconnect-WinTunerGraph
    $loginButton.Text = 'Login to Tenant'
    Show-WinTunerLoginError -Message $message
    Update-Status ("Login canceled/failed: {0}" -f $message)
    Write-Log "Login connection failed using $($configuration.Mode): $message"
    Set-ConnectedUIState -Connected $false
    Update-PackageSearchActionState
    return
  } finally {
    if ($connectionParameters -and $connectionParameters.ContainsKey('ClientSecret')) {
      $connectionParameters['ClientSecret'] = $null
      [void]$connectionParameters.Remove('ClientSecret')
    }
    $clientSecret = $null
  }
  $graphTenantId = if ($graphContext -and -not [string]::IsNullOrWhiteSpace([string]$graphContext.TenantId)) { [string]$graphContext.TenantId } else { [string]$configuration.TenantId }
  $upn = if ($configuration.Mode -eq 'Interactive') { [string]$usernameBox.Text } else { '' }
  if ($configuration.Mode -in @('ClientSecret', 'Certificate')) {
    Update-Status 'Tenant authentication completed; checking app-only Graph permissions...'
  } else {
    Update-Status 'Tenant authentication completed; verifying tenant access...'
  }
  $workerScript = @'
param($RepositoryRoot, $AuthenticationMode, $UserPrincipalName, $GraphTenantId, $ClientId, $ExpectedTenantId)
$ErrorActionPreference = 'Stop'
$ProgressPreference = 'SilentlyContinue'
Import-Module WinTuner -ErrorAction Stop
Import-Module (Join-Path $RepositoryRoot 'Modules\WinTuner.Connection.psm1') -Force -ErrorAction Stop
Import-Module (Join-Path $RepositoryRoot 'Modules\WinTuner.Intune.psm1') -Force -ErrorAction Stop
Import-Module (Join-Path $RepositoryRoot 'Modules\WinTuner.TenantProfiles.psm1') -Force -ErrorAction Stop
if ($AuthenticationMode -eq 'Interactive') {
  $graphContext = Connect-WinTunerGraph -AuthenticationMode Interactive -UserPrincipalName $UserPrincipalName
} else {
  $graphContext = Confirm-WinTunerGraphContext -AuthenticationMode $AuthenticationMode -TenantId $GraphTenantId -ClientId $ClientId
}
Assert-WinTunerTenantProfileContext -ExpectedTenantId $ExpectedTenantId -ActualTenantId ([string]$graphContext.TenantId)
if ($AuthenticationMode -ne 'Interactive') {
  $permissionPreflight = Invoke-WinTunerGraphPermissionPreflight -GetManagedApps {
    Invoke-MgGraphRequest -Method GET -Uri 'https://graph.microsoft.com/v1.0/deviceAppManagement/mobileApps?$top=1' -ErrorAction Stop
  } -GetDetectedApps {
    Invoke-MgGraphRequest -Method GET -Uri 'https://graph.microsoft.com/v1.0/deviceManagement/detectedApps?$top=1' -ErrorAction Stop
  }
  if (-not $permissionPreflight.Succeeded) {
    [pscustomobject]@{
      Succeeded = $false
      Attempts = 1
      ErrorMessage = [string]$permissionPreflight.ErrorMessage
      GraphTenantId = [string]$graphContext.TenantId
      PermissionPreflightPassed = $false
      MissingPermission = [string]$permissionPreflight.MissingPermission
    } | ConvertTo-Json -Depth 4 -Compress
    return
  }
}
$result = Invoke-WinTunerConnectionVerification -GetApps {
  @(Get-WtWin32Apps -Update:$false -Superseded:$false -ErrorAction Stop)
} -MaxAttempts 4 -RetryDelayMilliseconds 500
$result | Add-Member -NotePropertyName GraphTenantId -NotePropertyValue ([string]$graphContext.TenantId) -Force
$result | Add-Member -NotePropertyName PermissionPreflightPassed -NotePropertyValue ($AuthenticationMode -in @('ClientSecret', 'Certificate')) -Force
$result | ConvertTo-Json -Depth 4 -Compress
'@
  $powerShell = [System.Management.Automation.PowerShell]::Create()
  $expectedTenantId = if ($script:activeTenantProfile) { [string]$script:activeTenantProfile.TenantId } else { '' }
  $null = $powerShell.AddScript($workerScript).AddArgument($PSScriptRoot).AddArgument($configuration.Mode).AddArgument($upn).AddArgument($graphTenantId).AddArgument($configuration.ClientId).AddArgument($expectedTenantId)
  $timer = New-Object System.Windows.Forms.Timer
  $timer.Interval = 150
  $context = [pscustomobject]@{
    PowerShell = $powerShell
    AsyncResult = $null
    Timer = $timer
    Upn = $upn
    IdentityLabel = $configuration.IdentityLabel
    AuthenticationMode = $configuration.Mode
    GraphTenantId = $graphTenantId
    ClientId = $configuration.ClientId
    ProfileName = $(if ($script:activeTenantProfile) { [string]$script:activeTenantProfile.Name } else { 'Manual' })
  }
  $script:loginVerificationContext = $context
  $timer.Add_Tick({
    $currentContext = $script:loginVerificationContext
    if ($currentContext -and $currentContext.AsyncResult -and $currentContext.AsyncResult.IsCompleted) {
      Complete-WinTunerLoginVerification -Context $currentContext
    }
  })
  try {
    $context.AsyncResult = $powerShell.BeginInvoke()
    $timer.Start()
  } catch {
    try { $timer.Dispose() } catch {}
    try { $powerShell.Dispose() } catch {}
    $script:loginVerificationContext = $null
    $script:isLoginOperationActive = $false
    try { Disconnect-WtWinTuner -ErrorAction SilentlyContinue } catch {}
    Disconnect-WinTunerGraph
    $message = $_.Exception.Message
    Show-WinTunerLoginError -Message $message
    Update-Status "Login verification failed to start: $message"
    Write-Log "Login verification failed to start using $($configuration.Mode): $message"
    $loginButton.Text = 'Login to Tenant'
    Set-ConnectedUIState -Connected $false
    Update-PackageSearchActionState
  }
}

function Complete-WinTunerPackageSearch {
  param([Parameter(Mandatory=$true)][object]$Context)

  $searchResult = $null
  $completionError = $null
  try {
    $output = @($Context.PowerShell.EndInvoke($Context.AsyncResult))
    if ($output.Count -eq 0) {
      if ($Context.PowerShell.Streams.Error.Count -gt 0) {
        throw $Context.PowerShell.Streams.Error[0].Exception
      }
      throw 'The WinGet package search returned no result.'
    }

    $json = [string]$output[$output.Count - 1]
    $searchResult = $json | ConvertFrom-Json -ErrorAction Stop
  } catch {
    $completionError = $_.Exception.Message
  } finally {
    try { $Context.Timer.Stop() } catch {}
    try { $Context.Timer.Dispose() } catch {}
    try { $Context.PowerShell.Dispose() } catch {}
    if ($script:packageSearchContext -eq $Context) {
      $script:packageSearchContext = $null
    }
    $script:isPackageSearchActive = $false
    try {
      $script:progressBar.Style = [System.Windows.Forms.ProgressBarStyle]::Continuous
      $script:progressBar.Value = 0
      $script:progressBar.Visible = $false
    } catch {}
  }

  if ($completionError) {
    Update-Status "WinGet search failed: $completionError"
    Write-Log "WinGet package search failed for '$($Context.Query)': $completionError"
    Update-PackageActionState
    Update-UpdateActionState
    Update-DiscoveryActionState
    Update-SupersededActionState
    Update-PackageSearchActionState
    return
  }

  $dropdown.BeginUpdate()
  try {
    $dropdown.Items.Clear()
    $script:packageMap.Clear()
    foreach ($result in @($searchResult.Results)) {
      $name = [string]$result.Name
      $packageId = [string]$result.PackageID
      if ([string]::IsNullOrWhiteSpace($name) -or [string]::IsNullOrWhiteSpace($packageId)) { continue }
      $displayText = "$name — $packageId"
      [void]$dropdown.Items.Add($displayText)
      $script:packageMap[$displayText] = @{
        PackageID = $packageId
        Version   = [string]$result.Version
      }
    }
    if ($dropdown.Items.Count -gt 0) {
      $dropdown.SelectedIndex = 0
    }
  } finally {
    $dropdown.EndUpdate()
  }

  if ($dropdown.Items.Count -eq 0) {
    Update-Status "No results found for '$($Context.Query)'"
  } else {
    Update-Status "Search completed: $($dropdown.Items.Count) package(s) found."
  }
  Write-Log "Asynchronous WinGet package search completed for '$($Context.Query)': $($dropdown.Items.Count) result(s)."
  Update-PackageActionState
  Update-UpdateActionState
  Update-DiscoveryActionState
  Update-SupersededActionState
  Update-PackageSearchActionState
}

function Start-WinTunerPackageSearch {
  $query = [string]$appSearchBox.Text
  if ([string]::IsNullOrWhiteSpace($query)) {
    [void][System.Windows.Forms.MessageBox]::Show(
      "App search can't be empty.",
      'Validation',
      [System.Windows.Forms.MessageBoxButtons]::OK,
      [System.Windows.Forms.MessageBoxIcon]::Information
    )
    return
  }
  $query = $query.Trim()

  if (
    $script:isPackageSearchActive -or
    $script:isVersionLookupActive -or
    $script:isPackageBuildActive -or
    $script:isPackageUploadActive -or
    $script:isUpdateOperationActive -or
    $script:discoveryScanRunning -or
    $script:isDiscoveryDeploymentActive -or
    $script:isSupersededOperationActive
  ) {
    Update-PackageSearchActionState
    return
  }

  $dropdown.Items.Clear()
  $script:packageMap.Clear()
  Update-PackageActionState
  $script:isPackageSearchActive = $true
  $script:progressBar.Style = [System.Windows.Forms.ProgressBarStyle]::Marquee
  $script:progressBar.MarqueeAnimationSpeed = 30
  $script:progressBar.Visible = $true
  Update-Status "Searching WinGet for '$query'..."
  Write-Log "Starting asynchronous WinGet package search for '$query'."
  Update-UpdateActionState
  Update-DiscoveryActionState
  Update-SupersededActionState
  Update-PackageSearchActionState

  $searchScript = @(
    'param($Query)'
    '$ErrorActionPreference = ''Stop'''
    '$ProgressPreference = ''SilentlyContinue'''
    'Import-Module WinTuner -ErrorAction Stop'
    '$results = @('
    '  Search-WtWinGetPackage -SearchQuery $Query -ErrorAction Stop | ForEach-Object {'
    '    [pscustomobject]@{'
    '      Name = [string]$_.Name'
    '      PackageID = [string]$_.PackageID'
    '      Version = [string]$_.Version'
    '    }'
    '  }'
    ')'
    '[pscustomobject]@{ Results = $results } | ConvertTo-Json -Depth 4 -Compress'
  ) -join [Environment]::NewLine

  $powerShell = [System.Management.Automation.PowerShell]::Create()
  $null = $powerShell.AddScript($searchScript).AddArgument($query)
  $timer = New-Object System.Windows.Forms.Timer
  $timer.Interval = 150
  $context = [pscustomobject]@{
    PowerShell  = $powerShell
    AsyncResult = $null
    Timer       = $timer
    Query       = $query
  }
  $script:packageSearchContext = $context

  $timer.Add_Tick({
    $currentContext = $script:packageSearchContext
    if ($currentContext -and $currentContext.AsyncResult -and $currentContext.AsyncResult.IsCompleted) {
      Complete-WinTunerPackageSearch -Context $currentContext
    }
  })

  try {
    $context.AsyncResult = $powerShell.BeginInvoke()
    $timer.Start()
  } catch {
    try { $timer.Dispose() } catch {}
    try { $powerShell.Dispose() } catch {}
    $script:packageSearchContext = $null
    $script:isPackageSearchActive = $false
    $script:progressBar.Style = [System.Windows.Forms.ProgressBarStyle]::Continuous
    $script:progressBar.Value = 0
    $script:progressBar.Visible = $false
    Update-Status "WinGet search failed to start: $($_.Exception.Message)"
    Write-Log "WinGet package search failed to start for '$query': $($_.Exception.Message)"
    Update-PackageActionState
    Update-UpdateActionState
    Update-DiscoveryActionState
    Update-SupersededActionState
    Update-PackageSearchActionState
  }
}
function Complete-WinTunerVersionLookup {
  param([Parameter(Mandatory=$true)][object]$Context)

  $lookupResult = $null
  $completionError = $null
  try {
    $output = @($Context.PowerShell.EndInvoke($Context.AsyncResult))
    if ($output.Count -eq 0) {
      if ($Context.PowerShell.Streams.Error.Count -gt 0) {
        throw $Context.PowerShell.Streams.Error[0].Exception
      }
      throw 'The WinGet version lookup returned no result.'
    }

    $json = [string]$output[$output.Count - 1]
    $lookupResult = $json | ConvertFrom-Json -ErrorAction Stop
  } catch {
    $completionError = $_.Exception.Message
  } finally {
    try { $Context.Timer.Stop() } catch {}
    try { $Context.Timer.Dispose() } catch {}
    try { $Context.PowerShell.Dispose() } catch {}
    if ($script:versionLookupContext -eq $Context) {
      $script:versionLookupContext = $null
    }
    try {
      $script:progressBar.Style = [System.Windows.Forms.ProgressBarStyle]::Continuous
      $script:progressBar.Value = 0
      $script:progressBar.Visible = $false
    } catch {}
  }

  if ($completionError) {
    $script:isVersionLookupActive = $false
    Update-Status "Version lookup failed: $completionError"
    Write-Log "WinGet version lookup failed for '$($Context.PackageId)': $completionError"
    Update-PackageActionState
    Update-UpdateActionState
    Update-DiscoveryActionState
    Update-SupersededActionState
    Update-PackageSearchActionState
    return
  }

  $versions = @($lookupResult.Versions | ForEach-Object { [string]$_ } | Where-Object { -not [string]::IsNullOrWhiteSpace($_) })
  if ($versions.Count -eq 0) {
    $script:isVersionLookupActive = $false
    Update-Status 'No versions found for the selected package.'
    Write-Log "WinGet version lookup returned no versions for '$($Context.PackageId)'."
    Update-PackageActionState
    Update-UpdateActionState
    Update-DiscoveryActionState
    Update-SupersededActionState
    Update-PackageSearchActionState
    return
  }

  Write-Log "WinGet version lookup completed for '$($Context.PackageId)': $($versions.Count) version(s)."
  try {
    $chosen = Show-VersionPickerDialog -Title ("Select version for {0}" -f $Context.PackageId) -Versions $versions
    if ($chosen) {
      $script:selectedPackageVersions[$Context.PackageId] = $chosen
      Update-Status ("Selected version for {0}: {1}" -f $Context.PackageId, $chosen)
    } else {
      Update-Status 'Version selection canceled.'
    }
  } catch {
    Update-Status "Version selection failed: $($_.Exception.Message)"
    Write-Log "Version selection dialog failed for '$($Context.PackageId)': $($_.Exception.Message)"
  } finally {
    $script:isVersionLookupActive = $false
    Update-PackageActionState
    Update-UpdateActionState
    Update-DiscoveryActionState
    Update-SupersededActionState
    Update-PackageSearchActionState
  }
}

function Start-WinTunerVersionLookup {
  $selectedDisplay = [string]$dropdown.SelectedItem
  if ([string]::IsNullOrWhiteSpace($selectedDisplay)) {
    Update-Status 'Please select a package first.'
    return
  }

  $package = $script:packageMap[$selectedDisplay]
  if (-not $package -or [string]::IsNullOrWhiteSpace([string]$package.PackageID)) {
    Update-Status 'Selected item is invalid.'
    Update-PackageSearchActionState
    return
  }

  if (
    $script:isPackageSearchActive -or
    $script:isVersionLookupActive -or
    $script:isPackageBuildActive -or
    $script:isPackageUploadActive -or
    $script:isUpdateOperationActive -or
    $script:discoveryScanRunning -or
    $script:isDiscoveryDeploymentActive -or
    $script:isSupersededOperationActive
  ) {
    Update-PackageSearchActionState
    return
  }

  $packageId = [string]$package.PackageID
  $script:isVersionLookupActive = $true
  $script:progressBar.Style = [System.Windows.Forms.ProgressBarStyle]::Marquee
  $script:progressBar.MarqueeAnimationSpeed = 30
  $script:progressBar.Visible = $true
  Update-Status "Loading versions for '$packageId'..."
  Write-Log "Starting asynchronous WinGet version lookup for '$packageId'."
  Update-UpdateActionState
  Update-DiscoveryActionState
  Update-SupersededActionState
  Update-PackageSearchActionState

  $lookupScript = @(
    'param($RepositoryRoot, $PackageId)'
    '$ErrorActionPreference = ''Stop'''
    '$ProgressPreference = ''SilentlyContinue'''
    'Import-Module (Join-Path $RepositoryRoot ''Modules\WinTuner.Winget.psm1'') -Force -ErrorAction Stop'
    '$versions = @(Get-WingetVersions -PackageId $PackageId -ErrorAction Stop | ForEach-Object { [string]$_ })'
    '[pscustomobject]@{ Versions = $versions } | ConvertTo-Json -Depth 3 -Compress'
  ) -join [Environment]::NewLine

  $powerShell = [System.Management.Automation.PowerShell]::Create()
  $null = $powerShell.AddScript($lookupScript).AddArgument($PSScriptRoot).AddArgument($packageId)
  $timer = New-Object System.Windows.Forms.Timer
  $timer.Interval = 150
  $context = [pscustomobject]@{
    PowerShell  = $powerShell
    AsyncResult = $null
    Timer       = $timer
    PackageId   = $packageId
  }
  $script:versionLookupContext = $context

  $timer.Add_Tick({
    $currentContext = $script:versionLookupContext
    if ($currentContext -and $currentContext.AsyncResult -and $currentContext.AsyncResult.IsCompleted) {
      Complete-WinTunerVersionLookup -Context $currentContext
    }
  })

  try {
    $context.AsyncResult = $powerShell.BeginInvoke()
    $timer.Start()
  } catch {
    try { $timer.Dispose() } catch {}
    try { $powerShell.Dispose() } catch {}
    $script:versionLookupContext = $null
    $script:isVersionLookupActive = $false
    $script:progressBar.Style = [System.Windows.Forms.ProgressBarStyle]::Continuous
    $script:progressBar.Value = 0
    $script:progressBar.Visible = $false
    Update-Status "Version lookup failed to start: $($_.Exception.Message)"
    Write-Log "WinGet version lookup failed to start for '$packageId': $($_.Exception.Message)"
    Update-PackageActionState
    Update-UpdateActionState
    Update-DiscoveryActionState
    Update-SupersededActionState
    Update-PackageSearchActionState
  }
}
function Complete-WinTunerPackageBuild {
  param([Parameter(Mandatory=$true)][object]$Context)

  $buildResult = $null
  $completionError = $null
  try {
    $output = @($Context.PowerShell.EndInvoke($Context.AsyncResult))
    if ($output.Count -eq 0) {
      if ($Context.PowerShell.Streams.Error.Count -gt 0) {
        throw $Context.PowerShell.Streams.Error[0].Exception
      }
      throw 'The package build returned no result.'
    }

    $json = [string]$output[$output.Count - 1]
    $buildResult = $json | ConvertFrom-Json -ErrorAction Stop
  } catch {
    $completionError = $_.Exception.Message
  } finally {
    try { $Context.Timer.Stop() } catch {}
    try { $Context.Timer.Dispose() } catch {}
    try { $Context.PowerShell.Dispose() } catch {}
    if ($script:packageBuildContext -eq $Context) {
      $script:packageBuildContext = $null
    }
    try {
      $script:progressBar.Style = [System.Windows.Forms.ProgressBarStyle]::Continuous
      $script:progressBar.Value = 0
      $script:progressBar.Visible = $false
    } catch {}
  }

  if ($completionError) {
    $script:isPackageBuildActive = $false
    Update-Status "Package creation failed: $completionError"
    Write-Log "Background package build failed for '$($Context.PackageId)': $completionError"
    Update-PackageActionState
    Update-UpdateActionState
    Update-DiscoveryActionState
    Update-SupersededActionState
    Update-PackageSearchActionState
    return
  }

  if ([string]$buildResult.ChoiceRequired -eq 'HashMismatch') {
    Write-Log "Package build for '$($Context.PackageId)' requires a hash-mismatch decision."
    $answer = [System.Windows.Forms.MessageBox]::Show(
      'Hash mismatch detected. Retry download? Click Yes to retry, No to use the previous available version, or Cancel to abort.',
      'Hash mismatch',
      [System.Windows.Forms.MessageBoxButtons]::YesNoCancel,
      [System.Windows.Forms.MessageBoxIcon]::Warning,
      [System.Windows.Forms.MessageBoxDefaultButton]::Button1
    )

    $script:isPackageBuildActive = $false
    if ($answer -eq [System.Windows.Forms.DialogResult]::Yes) {
      Start-WinTunerPackageBuild -PackageId $Context.PackageId -PackageFolder $Context.PackageFolder -DesiredVersion $Context.DesiredVersion -LatestVersion $Context.LatestVersion -Mode RetrySame
      return
    }
    if ($answer -eq [System.Windows.Forms.DialogResult]::No) {
      Start-WinTunerPackageBuild -PackageId $Context.PackageId -PackageFolder $Context.PackageFolder -DesiredVersion $Context.DesiredVersion -LatestVersion $Context.LatestVersion -Mode Previous
      return
    }

    Update-Status 'Package creation canceled.'
    Write-Log "Package creation canceled after a hash mismatch for '$($Context.PackageId)'."
    Update-PackageActionState
    Update-UpdateActionState
    Update-DiscoveryActionState
    Update-SupersededActionState
    Update-PackageSearchActionState
    return
  }

  $script:isPackageBuildActive = $false
  if (-not [bool]$buildResult.Succeeded) {
    $message = if ([string]::IsNullOrWhiteSpace([string]$buildResult.ErrorMessage)) { 'Unknown package creation error.' } else { [string]$buildResult.ErrorMessage }
    Update-Status "Package creation failed: $message"
    Write-Log "Package creation failed for '$($Context.PackageId)': $message"
    Update-PackageActionState
    Update-UpdateActionState
    Update-DiscoveryActionState
    Update-SupersededActionState
    Update-PackageSearchActionState
    return
  }

  $effectiveVersion = [string]$buildResult.EffectiveVersion
  if ([string]::IsNullOrWhiteSpace($effectiveVersion)) {
    $effectiveVersion = [string]$Context.LatestVersion
  }
  $createdArtifact = Test-WinTunerPackageArtifact `
    -RootPackageFolder $Context.PackageFolder `
    -PackageId $Context.PackageId `
    -Version $effectiveVersion

  if ($createdArtifact.IsValid) {
    $script:builtVersions[$Context.PackageId] = $effectiveVersion
    Update-Status ("Package created successfully (version {0})" -f $effectiveVersion)
    Write-Log "Background package build validated for '$($Context.PackageId)' version $effectiveVersion -> $($createdArtifact.IntuneWinPath)"
  } else {
    $script:builtVersions.Remove($Context.PackageId)
    Update-Status 'Package creation completed, but artifact validation failed.'
    Write-Log "Package build validation failed for '$($Context.PackageId)' version $effectiveVersion ($($createdArtifact.ReasonCode)): $($createdArtifact.Reason)"
  }

  Update-PackageActionState
  Update-UpdateActionState
  Update-DiscoveryActionState
  Update-SupersededActionState
  Update-PackageSearchActionState
}

function Start-WinTunerPackageBuild {
  param(
    [Parameter(Mandatory=$true)][string]$PackageId,
    [Parameter(Mandatory=$true)][string]$PackageFolder,
    [AllowNull()][string]$DesiredVersion,
    [AllowNull()][string]$LatestVersion,
    [ValidateSet('Automatic', 'RetrySame', 'Previous')][string]$Mode = 'Automatic'
  )

  if (
    $script:isPackageSearchActive -or
    $script:isVersionLookupActive -or
    $script:isPackageBuildActive -or
    $script:isPackageUploadActive -or
    $script:isUpdateOperationActive -or
    $script:discoveryScanRunning -or
    $script:isDiscoveryDeploymentActive -or
    $script:isSupersededOperationActive
  ) {
    Update-PackageSearchActionState
    return
  }

  $buildModulePath = Join-Path $PSScriptRoot 'Modules\WinTuner.PackageBuild.psm1'
  if (-not (Test-Path -LiteralPath $buildModulePath -PathType Leaf)) {
    Update-Status 'Package creation failed: package build module is missing.'
    Write-Log "Package build module missing: $buildModulePath"
    return
  }

  $script:isPackageBuildActive = $true
  $script:progressBar.Style = [System.Windows.Forms.ProgressBarStyle]::Marquee
  $script:progressBar.MarqueeAnimationSpeed = 30
  $script:progressBar.Visible = $true
  $operationText = if ($Mode -eq 'RetrySame') { 'Retrying package creation' } elseif ($Mode -eq 'Previous') { 'Creating previous package version' } else { 'Creating package' }
  Update-Status "$operationText for $PackageId..."
  Write-Log "Starting background package build for '$PackageId' (mode: $Mode)."
  Update-UpdateActionState
  Update-DiscoveryActionState
  Update-SupersededActionState
  Update-PackageSearchActionState

  $buildScript = @(
    'param($RepositoryRoot, $PackageId, $PackageFolder, $DesiredVersion, $LatestVersion, $Mode)'
    '$ErrorActionPreference = ''Stop'''
    '$ProgressPreference = ''SilentlyContinue'''
    'Import-Module WinTuner -ErrorAction Stop'
    'Import-Module (Join-Path $RepositoryRoot ''Modules\WinTuner.Core.psm1'') -Force -ErrorAction Stop'
    'Import-Module (Join-Path $RepositoryRoot ''Modules\WinTuner.Winget.psm1'') -Force -ErrorAction Stop'
    'Import-Module (Join-Path $RepositoryRoot ''Modules\WinTuner.PackageBuild.psm1'') -Force -ErrorAction Stop'
    '$result = Invoke-WinTunerPackageBuild -PackageId $PackageId -PackageFolder $PackageFolder -DesiredVersion $DesiredVersion -LatestVersion $LatestVersion -Mode $Mode'
    '$result | ConvertTo-Json -Depth 4 -Compress'
  ) -join [Environment]::NewLine

  $powerShell = [System.Management.Automation.PowerShell]::Create()
  $null = $powerShell.AddScript($buildScript).AddArgument($PSScriptRoot).AddArgument($PackageId).AddArgument($PackageFolder).AddArgument($DesiredVersion).AddArgument($LatestVersion).AddArgument($Mode)
  $timer = New-Object System.Windows.Forms.Timer
  $timer.Interval = 150
  $context = [pscustomobject]@{
    PowerShell     = $powerShell
    AsyncResult    = $null
    Timer          = $timer
    PackageId      = $PackageId
    PackageFolder  = $PackageFolder
    DesiredVersion = $DesiredVersion
    LatestVersion  = $LatestVersion
    Mode           = $Mode
  }
  $script:packageBuildContext = $context

  $timer.Add_Tick({
    $currentContext = $script:packageBuildContext
    if ($currentContext -and $currentContext.AsyncResult -and $currentContext.AsyncResult.IsCompleted) {
      Complete-WinTunerPackageBuild -Context $currentContext
    }
  })

  try {
    $context.AsyncResult = $powerShell.BeginInvoke()
    $timer.Start()
  } catch {
    try { $timer.Dispose() } catch {}
    try { $powerShell.Dispose() } catch {}
    $script:packageBuildContext = $null
    $script:isPackageBuildActive = $false
    $script:progressBar.Style = [System.Windows.Forms.ProgressBarStyle]::Continuous
    $script:progressBar.Value = 0
    $script:progressBar.Visible = $false
    Update-Status "Package creation failed to start: $($_.Exception.Message)"
    Write-Log "Background package build failed to start for '$PackageId': $($_.Exception.Message)"
    Update-PackageActionState
    Update-UpdateActionState
    Update-DiscoveryActionState
    Update-SupersededActionState
    Update-PackageSearchActionState
  }
}
function Complete-WinTunerPackageUpload {
  param([Parameter(Mandatory=$true)][object]$Context)

  $uploadResult = $null
  $completionError = $null
  try {
    $output = @($Context.PowerShell.EndInvoke($Context.AsyncResult))
    if ($output.Count -eq 0) {
      if ($Context.PowerShell.Streams.Error.Count -gt 0) {
        throw $Context.PowerShell.Streams.Error[0].Exception
      }
      throw 'The package upload returned no result.'
    }

    $json = [string]$output[$output.Count - 1]
    $uploadResult = $json | ConvertFrom-Json -ErrorAction Stop
  } catch {
    $completionError = $_.Exception.Message
  } finally {
    try { $Context.Timer.Stop() } catch {}
    try { $Context.Timer.Dispose() } catch {}
    try { $Context.PowerShell.Dispose() } catch {}
    if ($script:packageUploadContext -eq $Context) {
      $script:packageUploadContext = $null
    }
    try {
      $script:progressBar.Style = [System.Windows.Forms.ProgressBarStyle]::Continuous
      $script:progressBar.Value = 0
      $script:progressBar.Visible = $false
    } catch {}
  }

  $script:isPackageUploadActive = $false
  if ($completionError -or -not [bool]$uploadResult.Succeeded) {
    $reasonCode = if ($completionError) { 'RunspaceError' } elseif ([string]::IsNullOrWhiteSpace([string]$uploadResult.ReasonCode)) { 'UploadFailed' } else { [string]$uploadResult.ReasonCode }
    $errorMessage = if ($completionError) { $completionError } elseif ([string]::IsNullOrWhiteSpace([string]$uploadResult.ErrorMessage)) { 'Unknown upload error.' } else { [string]$uploadResult.ErrorMessage }

    if ($reasonCode -ne 'DeploymentFailed' -and $script:builtVersions.ContainsKey($Context.PackageId)) {
      $script:builtVersions.Remove($Context.PackageId)
    }

    Update-Status 'Upload failed: See log for details'
    Write-Log "Background upload failed for '$($Context.PackageId)' version $($Context.Version) ($reasonCode): $errorMessage"
    Update-PackageActionState
    Update-UpdateActionState
    Update-DiscoveryActionState
    Update-SupersededActionState
    Update-PackageSearchActionState

    $errorDetails = "Upload of $($Context.PackageId) (v$($Context.Version)) failed.`n`n"
    $errorDetails += "Error: $errorMessage`n`n"
    $errorDetails += "Possible solutions:`n"
    $errorDetails += "1. Check if the app already exists in Intune (delete and retry)`n"
    $errorDetails += "2. Update WinTuner module: Update-Module WinTuner`n"
    $errorDetails += "3. Try a different app to test`n"
    $errorDetails += "4. Check Intune service health`n"
    $errorDetails += "`nActivity logged to WinTuner_GUI.log"
    [void][System.Windows.Forms.MessageBox]::Show(
      $errorDetails,
      'Upload Failed',
      [System.Windows.Forms.MessageBoxButtons]::OK,
      [System.Windows.Forms.MessageBoxIcon]::Error
    )
    return
  }

  Update-Status 'Upload completed successfully'
  Write-Log "Background upload completed for '$($Context.PackageId)' version $($Context.Version) -> $($uploadResult.IntuneWinPath)"
  $appSearchBox.Text = ''
  $dropdown.Items.Clear()
  $script:packageMap.Clear()
  if ($script:selectedPackageVersions.ContainsKey($Context.PackageId)) {
    $script:selectedPackageVersions.Remove($Context.PackageId)
    Write-Log "Cleared cached version for $($Context.PackageId) after upload"
  }

  Update-PackageActionState
  Update-UpdateActionState
  Update-DiscoveryActionState
  Update-SupersededActionState
  Update-PackageSearchActionState
}

function Start-WinTunerPackageUpload {
  param(
    [Parameter(Mandatory=$true)][string]$PackageId,
    [Parameter(Mandatory=$true)][string]$Version,
    [Parameter(Mandatory=$true)][string]$RootPackageFolder
  )

  if (
    -not $script:isConnected -or
    $script:isPackageSearchActive -or
    $script:isVersionLookupActive -or
    $script:isPackageBuildActive -or
    $script:isPackageUploadActive -or
    $script:isUpdateOperationActive -or
    $script:discoveryScanRunning -or
    $script:isDiscoveryDeploymentActive -or
    $script:isSupersededOperationActive
  ) {
    Update-PackageActionState
    return
  }

  $artifactValidation = Test-WinTunerPackageArtifact `
    -RootPackageFolder $RootPackageFolder `
    -PackageId $PackageId `
    -Version $Version
  if (-not $artifactValidation.IsValid) {
    Update-Status "Cannot upload: $($artifactValidation.Reason)"
    Write-Log "Upload blocked for $PackageId version $Version ($($artifactValidation.ReasonCode)): $($artifactValidation.Reason)"
    if (
      $script:builtVersions.ContainsKey($PackageId) -and
      ([string]$script:builtVersions[$PackageId] -eq $Version)
    ) {
      $script:builtVersions.Remove($PackageId)
    }
    Update-PackageActionState
    return
  }

  $uploadModulePath = Join-Path $PSScriptRoot 'Modules\WinTuner.PackageUpload.psm1'
  if (-not (Test-Path -LiteralPath $uploadModulePath -PathType Leaf)) {
    Update-Status 'Upload failed: package upload module is missing.'
    Write-Log "Package upload module missing: $uploadModulePath"
    return
  }

  $script:isPackageUploadActive = $true
  $script:progressBar.Style = [System.Windows.Forms.ProgressBarStyle]::Marquee
  $script:progressBar.MarqueeAnimationSpeed = 30
  $script:progressBar.Visible = $true
  Update-Status "Uploading $PackageId (v$Version) to tenant..."
  Write-Log "Starting background upload for '$PackageId' version $Version after click-time validation -> $($artifactValidation.IntuneWinPath)"
  Update-PackageActionState
  Update-UpdateActionState
  Update-DiscoveryActionState
  Update-SupersededActionState
  Update-PackageSearchActionState

  $uploadScript = @(
    'param($RepositoryRoot, $PackageId, $Version, $RootPackageFolder)'
    '$ErrorActionPreference = ''Stop'''
    '$ProgressPreference = ''SilentlyContinue'''
    'Import-Module WinTuner -ErrorAction Stop'
    'Import-Module (Join-Path $RepositoryRoot ''Modules\WinTuner.Core.psm1'') -Force -ErrorAction Stop'
    'Import-Module (Join-Path $RepositoryRoot ''Modules\WinTuner.PackageUpload.psm1'') -Force -ErrorAction Stop'
    '$result = Invoke-WinTunerPackageUpload -PackageId $PackageId -Version $Version -RootPackageFolder $RootPackageFolder'
    '$result | ConvertTo-Json -Depth 4 -Compress'
  ) -join [Environment]::NewLine

  $powerShell = [System.Management.Automation.PowerShell]::Create()
  $null = $powerShell.AddScript($uploadScript).AddArgument($PSScriptRoot).AddArgument($PackageId).AddArgument($Version).AddArgument($RootPackageFolder)
  $timer = New-Object System.Windows.Forms.Timer
  $timer.Interval = 150
  $context = [pscustomobject]@{
    PowerShell       = $powerShell
    AsyncResult      = $null
    Timer            = $timer
    PackageId        = $PackageId
    Version          = $Version
    RootPackageFolder = $RootPackageFolder
  }
  $script:packageUploadContext = $context

  $timer.Add_Tick({
    $currentContext = $script:packageUploadContext
    if ($currentContext -and $currentContext.AsyncResult -and $currentContext.AsyncResult.IsCompleted) {
      Complete-WinTunerPackageUpload -Context $currentContext
    }
  })

  try {
    $context.AsyncResult = $powerShell.BeginInvoke()
    $timer.Start()
  } catch {
    try { $timer.Dispose() } catch {}
    try { $powerShell.Dispose() } catch {}
    $script:packageUploadContext = $null
    $script:isPackageUploadActive = $false
    $script:progressBar.Style = [System.Windows.Forms.ProgressBarStyle]::Continuous
    $script:progressBar.Value = 0
    $script:progressBar.Visible = $false
    Update-Status "Upload failed to start: $($_.Exception.Message)"
    Write-Log "Background upload failed to start for '$PackageId': $($_.Exception.Message)"
    Update-PackageActionState
    Update-UpdateActionState
    Update-DiscoveryActionState
    Update-SupersededActionState
    Update-PackageSearchActionState
  }
}
# Helper: validate M365 username (UPN-like)
function Test-ValidM365UserName {
  param([string]$UserName)
  if ([string]::IsNullOrWhiteSpace($UserName)) { return $false }
  # Balanced, pragmatic UPN check
  $upnRegex = '^(?=.{3,256}$)(?![.])(?!.*[.]{2})[A-Za-z0-9._%+\-]+@(?:[A-Za-z0-9-]+\.)+[A-Za-z]{2,}$'
  return ($UserName -match $upnRegex)
}

# Adds a UPN to the recent users list (only if RememberMe is active)
function Add-RecentUser {
  param([string]$Upn)
  if (-not $script:settings.RememberMe) { return }
  if ([string]::IsNullOrWhiteSpace($Upn)) { return }
  $max = if ($script:settings.MaxRecentUsers -gt 0) { $script:settings.MaxRecentUsers } else { 3 }
  $list = [System.Collections.Generic.List[string]]::new()
  foreach ($u in @($script:settings.RecentUsers)) {
    if ($u -and $u -ne $Upn) { $list.Add($u) }
  }
  $list.Insert(0, $Upn)
  while ($list.Count -gt $max) { $list.RemoveAt($list.Count - 1) }
  $script:settings.RecentUsers = $list.ToArray()
  $script:settings.LastUser = $Upn
  [void](Export-WinTunerSettings -Settings $script:settings -Path $script:settingsPath)
}

# Clears the recent users list and resets LastUser
function Clear-RecentUsers {
  $script:settings.RecentUsers = @()
  $script:settings.LastUser = ""
  [void](Export-WinTunerSettings -Settings $script:settings -Path $script:settingsPath)
}

# Helper: check if WinTuner is connected (simple smoke test)


# Heuristic filter to avoid very slow/low-value WinGet queries (mainly mobile/system artifacts)


# Helper: toggle UI based on connection state
function Set-ConnectedUIState {
  param([bool]$Connected)

  if ($Connected) {
    $loginButton.Visible = $false
    $usernameBox.Visible = $false
    $usernameLabel.Visible = $false
    if ($usernameError) { $usernameError.Visible = $false }
    if ($authSummaryLabel) { $authSummaryLabel.Visible = $false }
    $tabControl.Visible = $true
    $logoutButton.Visible = $true
    if ($clearHistoryButton) { $clearHistoryButton.Visible = $false }
    if ($rememberCheckBox) { $rememberCheckBox.Visible = $false }
  } else {
    $loginButton.Visible = $true
    $tabControl.Visible = $true
    $logoutButton.Visible = $false
    Update-WinTunerAuthenticationUI
  }

  if ($loginButton) {
    $loginButton.Text = 'Login to Tenant'
    Update-WinTunerLoginButtonState
  }

  if (-not $Connected) {
    $script:updateApps = [System.Collections.Generic.List[object]]::new()
    $script:updateVisibleApps = [System.Collections.Generic.List[object]]::new()
    $script:lastUpdateResultSummary = ''
    if ($updateListBox) { $updateListBox.Items.Clear() }
    if ($updateFilterBox) { $updateFilterBox.Text = '' }
    Clear-DiscoveryCandidateState
    $script:supersededApps = @()
    if ($supersededDropdown) { $supersededDropdown.Items.Clear() }
  }

  Update-UpdateActionState
  Update-DiscoveryActionState
  Update-SupersededActionState

  if ($loginInfoLabel) {
    $loginInfoLabel.Visible = $Connected
    $loginInfoLabel.Text = if ($Connected) { "Logged in as: $($script:currentIdentityLabel)" } else { '' }
  }
  Update-WinTunerTenantProfileSummary
}
$script:isConnected = $false
$script:currentUserUpn = ""
$script:currentIdentityLabel = ''
$script:currentAuthenticationMode = 'Interactive'
$script:currentGraphTenantId = ''
$script:currentClientId = ''
$script:currentTenantProfileName = ''

# Cache effective builds and package versions validated from disk
$script:builtVersions = @{}
$script:lastUpdateResultSummary = ''
$script:updateApps = [System.Collections.Generic.List[object]]::new()
$script:updateVisibleApps = [System.Collections.Generic.List[object]]::new()
$script:isUpdateOperationActive = $false
$script:updateScanRunning = $false
$script:cancelUpdateScan = $false
$script:updateScanContext = $null
$script:updateDeploymentContext = $null
$script:supersededApps = @()
$script:isSupersededOperationActive = $false
$script:supersededSearchContext = $null
$script:supersededRemovalContext = $null
$script:discoveryScanRunning = $false
$script:cancelDiscoveryScan = $false
$script:discoveryScanContext = $null
$script:discoveryDeploymentContext = $null
$script:isLoginOperationActive = $false
$script:loginVerificationContext = $null
# Cache for winget version lookups (speeds up repeated searches)
# Disk cache loaded once at first use (Fix 1)
# Create form
$form = New-Object System.Windows.Forms.Form
$form.Text = "WinTuner GUI"
$form.Size = New-Object System.Drawing.Size(960, 850)
$form.MinimumSize = New-Object System.Drawing.Size(800, 700)
$form.Padding = '5,5,5,5'
$contentWidth = [Math]::Max(760, $form.ClientSize.Width - 20)

# Header panel – contains all login/top controls so they stay in one row
$headerPanel = New-Object System.Windows.Forms.Panel
$headerPanel.Dock = [System.Windows.Forms.DockStyle]::Top
$headerPanel.Height = 105
$form.Controls.Add($headerPanel)

# Theme toggle button (top right, anchored so it never clips)
$themeToggleButton = New-Object System.Windows.Forms.Button
$themeToggleButton.Text = "Light Mode"  # indicates action from dark -> light
$themeToggleButton.Location = New-Object System.Drawing.Point(835, 8)
$themeToggleButton.Size = New-Object System.Drawing.Size(100, 27)
$themeToggleButton.Add_Click({ Switch-GuiTheme })
$themeToggleButton.Anchor = [System.Windows.Forms.AnchorStyles]::Top -bor [System.Windows.Forms.AnchorStyles]::Right
$headerPanel.Controls.Add($themeToggleButton)

# Username label and textbox
$usernameLabel = New-Object System.Windows.Forms.Label
$usernameLabel.Text = "Username:"
$usernameLabel.Location = New-Object System.Drawing.Point(10, 10)
$usernameLabel.AutoSize = $true
$headerPanel.Controls.Add($usernameLabel)

$usernameBox = New-Object System.Windows.Forms.ComboBox
$usernameBox.DropDownStyle = [System.Windows.Forms.ComboBoxStyle]::DropDown
# ENTER in Username -> "Login"
if ($usernameBox -ne $null) {
  $usernameBox.Add_KeyDown({
    param($sender, $e)
    if ($e.KeyCode -eq [System.Windows.Forms.Keys]::Enter) {
      if ($loginButton -and $loginButton.Enabled) {
        $loginButton.PerformClick()
      } else {
        [void][System.Windows.Forms.MessageBox]::Show(
          "Please enter a valid M365 UPN, e.g. name@firma.de",
          "Validation",
          [System.Windows.Forms.MessageBoxButtons]::OK,
          [System.Windows.Forms.MessageBoxIcon]::Information
        )
      }
      $e.SuppressKeyPress = $true
    }
  })
}
$usernameBox.Location = New-Object System.Drawing.Point(88, 10)
$usernameBox.Width = 365
$usernameBox.Height = 27
$headerPanel.Controls.Add($usernameBox)

# "Clear history" button next to username ComboBox
$clearHistoryButton = New-Object System.Windows.Forms.Button
$clearHistoryButton.Text = ([System.Char]::ConvertFromUtf32(0x1F5D1)) + " Clear History"
$clearHistoryButton.Width = 115
$clearHistoryButton.Height = 27
$clearHistoryButton.Location = New-Object System.Drawing.Point(461, 10)
$clearHistoryButton.FlatStyle = [System.Windows.Forms.FlatStyle]::Flat
$headerPanel.Controls.Add($clearHistoryButton)

$clearHistoryButton.Add_Click({
  Clear-RecentUsers
  $usernameBox.Items.Clear()
  $usernameBox.Text = ""
  Update-Status "Username history cleared."
  Write-Log "Username history cleared by user."
})

# Validation hint label for username
$usernameError = New-Object System.Windows.Forms.Label
$usernameError.Text = ""
$usernameError.Location = New-Object System.Drawing.Point(10, 88)
$usernameError.Size = New-Object System.Drawing.Size(740,17)
$usernameError.Anchor = 'Top,Left,Right'
$usernameError.AutoEllipsis = $true
$usernameError.ForeColor = [System.Drawing.Color]::FromArgb(220,80,80)
$headerPanel.Controls.Add($usernameError)

# Live validation for username field
$usernameBox.add_TextChanged({
  if ($script:settings -and [string]$script:settings.AuthenticationMode -eq 'Interactive') {
    Update-WinTunerAuthenticationUI
  }
})
$usernameBox.Add_TextUpdate({
  if ($script:settings.ActiveTenantProfileId -and $script:settings.AuthenticationMode -eq 'Interactive') {
    [void](Switch-WinTunerManualSignIn -UserPrincipalName ([string]$usernameBox.Text))
  }
})
$usernameBox.Add_SelectionChangeCommitted({
  if ($script:settings.ActiveTenantProfileId -and $script:settings.AuthenticationMode -eq 'Interactive') {
    [void](Switch-WinTunerManualSignIn -UserPrincipalName ([string]$usernameBox.Text))
  }
})

$manualSignInButton = New-Object System.Windows.Forms.Button
$manualSignInButton.Text = 'Manual sign-in'
$manualSignInButton.Location = New-Object System.Drawing.Point(10,43)
$manualSignInButton.Size = New-Object System.Drawing.Size(145,24)
$manualSignInButton.Add_Click({
  $upn = if ($script:settings.AuthenticationMode -eq 'Interactive') { [string]$usernameBox.Text } else { '' }
  if (Switch-WinTunerManualSignIn -UserPrincipalName $upn) { [void]$usernameBox.Focus() }
})
$headerPanel.Controls.Add($manualSignInButton)

$signInProfilesButton = New-Object System.Windows.Forms.Button
$signInProfilesButton.Text = 'Tenant profiles...'
$signInProfilesButton.Location = New-Object System.Drawing.Point(165,43)
$signInProfilesButton.Size = New-Object System.Drawing.Size(145,24)
$signInProfilesButton.Add_Click({ Show-WinTunerTenantProfiles })
$headerPanel.Controls.Add($signInProfilesButton)

# Status label
$script:statusLabel = New-Object System.Windows.Forms.Label
$script:statusLabel.Text = ""
$script:statusLabel.Location = New-Object System.Drawing.Point(10, 745)
$script:statusLabel.Width = $contentWidth
$script:statusLabel.Anchor = [System.Windows.Forms.AnchorStyles]::Bottom -bor [System.Windows.Forms.AnchorStyles]::Left -bor [System.Windows.Forms.AnchorStyles]::Right
$form.Controls.Add($script:statusLabel)

# Output textbox (Log area below tabs and progress bar)
$script:outputBox = New-Object System.Windows.Forms.TextBox
$script:outputBox.Location = New-Object System.Drawing.Point(10, 620)
$script:outputBox.Size = New-Object System.Drawing.Size($contentWidth, 120)
$script:outputBox.Anchor = [System.Windows.Forms.AnchorStyles]::Bottom -bor [System.Windows.Forms.AnchorStyles]::Left -bor [System.Windows.Forms.AnchorStyles]::Right
$script:outputBox.Multiline = $true
$script:outputBox.ScrollBars = "Vertical"
$script:outputBox.ReadOnly = $true
$form.Controls.Add($script:outputBox)

# Attach GUI log output to the logging module
Initialize-WinTunerLogging -BasePath $PSScriptRoot -OutputBox $script:outputBox

# Progress bar (appears between tabs and log when active)
$script:progressBar = New-Object System.Windows.Forms.ProgressBar
$script:progressBar.Location = New-Object System.Drawing.Point(10, 595)
$script:progressBar.Width = $contentWidth
$script:progressBar.Height = 20
$script:progressBar.Anchor = [System.Windows.Forms.AnchorStyles]::Bottom -bor [System.Windows.Forms.AnchorStyles]::Left -bor [System.Windows.Forms.AnchorStyles]::Right
$script:progressBar.Visible = $false
$form.Controls.Add($script:progressBar)

# Logout button
$logoutButton = New-Object System.Windows.Forms.Button
$logoutButton.Text = "Tenant Logout"
$logoutButton.Location = New-Object System.Drawing.Point(584, 10)
$logoutButton.Size = New-Object System.Drawing.Size(150, 27)
$logoutButton.Visible = $false
$headerPanel.Controls.Add($logoutButton)

$loginInfoLabel = New-Object System.Windows.Forms.Label
$loginInfoLabel.Text = ""
$loginInfoLabel.Location = New-Object System.Drawing.Point(88, 10)
$loginInfoLabel.AutoSize = $true
$loginInfoLabel.Visible = $false
$headerPanel.Controls.Add($loginInfoLabel)

$authSummaryLabel = New-Object System.Windows.Forms.Label
$authSummaryLabel.Text = ''
$authSummaryLabel.Location = New-Object System.Drawing.Point(88, 10)
$authSummaryLabel.Size = New-Object System.Drawing.Size(480, 32)
$authSummaryLabel.AutoEllipsis = $true
$authSummaryLabel.Visible = $false
$headerPanel.Controls.Add($authSummaryLabel)

$tenantProfileSummaryLabel = New-Object System.Windows.Forms.Label
$tenantProfileSummaryLabel.Location = New-Object System.Drawing.Point(10,71)
$tenantProfileSummaryLabel.Size = New-Object System.Drawing.Size(740,17)
$tenantProfileSummaryLabel.AutoEllipsis = $true
$tenantProfileSummaryLabel.Anchor = 'Top,Left,Right'
$headerPanel.Controls.Add($tenantProfileSummaryLabel)

# TabControl
$tabControl = New-Object System.Windows.Forms.TabControl
$tabControl.Location = New-Object System.Drawing.Point(10, 110)
$tabControl.Size = New-Object System.Drawing.Size($contentWidth, 478)
$tabControl.Visible = $true
$tabControl.Anchor = [System.Windows.Forms.AnchorStyles]::Top -bor [System.Windows.Forms.AnchorStyles]::Left -bor [System.Windows.Forms.AnchorStyles]::Right -bor [System.Windows.Forms.AnchorStyles]::Bottom
$form.Controls.Add($tabControl)

# Tab: WinGet Apps
$tabCreate = New-Object System.Windows.Forms.TabPage
$tabCreate.Text = "WinGet Apps"
$tabControl.TabPages.Add($tabCreate)

$appSearchLabel = New-Object System.Windows.Forms.Label
$appSearchLabel.Text = "App search:"
$appSearchLabel.Location = New-Object System.Drawing.Point(10,20)
$appSearchLabel.AutoSize = $true
$tabCreate.Controls.Add($appSearchLabel)

$appSearchBox = New-Object System.Windows.Forms.TextBox
# ENTER in App search -> "Search"
if ($appSearchBox -ne $null) {
  $appSearchBox.Add_KeyDown({
    param($sender, $e)
    if ($e.KeyCode -eq [System.Windows.Forms.Keys]::Enter) {
      if ($searchButton -and $searchButton.Enabled) {
        $searchButton.PerformClick()
      }
      $e.SuppressKeyPress = $true
    }
  })
}
$appSearchBox.Location = New-Object System.Drawing.Point(100,20)
$appSearchBox.Width = 450
$appSearchBox.BorderStyle = 'FixedSingle'
$tabCreate.Controls.Add($appSearchBox)

$searchButton = New-Object System.Windows.Forms.Button
$searchButton.Text = "Search"
$searchButton.Location = New-Object System.Drawing.Point(570,20)
$searchButton.Width = 180
$tabCreate.Controls.Add($searchButton)

$dropdown = New-Object System.Windows.Forms.ComboBox
$dropdown.Location = New-Object System.Drawing.Point(100,60)
$dropdown.Width = 450
$dropdown.DropDownStyle = [System.Windows.Forms.ComboBoxStyle]::DropDownList
$dropdown.Enabled = $false
$tabCreate.Controls.Add($dropdown)

$versionsButton = New-Object System.Windows.Forms.Button
$versionsButton.Text = "Versions..."
$versionsButton.Location = New-Object System.Drawing.Point(570,60)
$versionsButton.Width = 180
$versionsButton.Enabled = $false
$tabCreate.Controls.Add($versionsButton)

$pathLabel = New-Object System.Windows.Forms.Label
$pathLabel.Text = "File path:"
$pathLabel.Location = New-Object System.Drawing.Point(10,100)
$pathLabel.AutoSize = $true
$tabCreate.Controls.Add($pathLabel)

$pathBox = New-Object System.Windows.Forms.TextBox
$pathBox.Location = New-Object System.Drawing.Point(100,100)
$pathBox.Width = 450
$pathBox.BorderStyle = 'FixedSingle'
$pathBox.Text = "C:\Temp"
$tabCreate.Controls.Add($pathBox)

$browseButton = New-Object System.Windows.Forms.Button
$browseButton.Text = "Select..."
$browseButton.Location = New-Object System.Drawing.Point(570,100)
$browseButton.Width = 180
$tabCreate.Controls.Add($browseButton)

$browseButton.Add_Click({
  $folderBrowser = New-Object System.Windows.Forms.FolderBrowserDialog
  if ($folderBrowser.ShowDialog() -eq [System.Windows.Forms.DialogResult]::OK) {
    $pathBox.Text = $folderBrowser.SelectedPath
  }
})

$createButton = New-Object System.Windows.Forms.Button
$createButton.Text = "Create package"
$createButton.Location = New-Object System.Drawing.Point(100,140)
$createButton.Width = 180
$createButton.Enabled = $false
$tabCreate.Controls.Add($createButton)

$uploadButton = New-Object System.Windows.Forms.Button
$uploadButton.Text = "Upload to Tenant"
$uploadButton.Location = New-Object System.Drawing.Point(290,140)
$uploadButton.Width = 180
$uploadButton.Visible = $true
$uploadButton.Enabled = $false
$tabCreate.Controls.Add($uploadButton)

$importPackageListButton = [System.Windows.Forms.Button]::new()
$importPackageListButton.Text = 'Import package list...'
$importPackageListButton.Location = [Drawing.Point]::new(570,140)
$importPackageListButton.Width = 180
$importPackageListButton.Add_Click({ Show-WinTunerPackageList })
$tabCreate.Controls.Add($importPackageListButton)

# Recalculate package readiness whenever the selected app or package root changes.
$dropdown.Add_SelectedIndexChanged({
  Update-PackageActionState
  Update-PackageSearchActionState
})
$pathBox.Add_TextChanged({
  Update-PackageActionState
})

# Tab: Updates
$tabUpdate = New-Object System.Windows.Forms.TabPage
$tabUpdate.Text = "Updates"
$tabControl.TabPages.Add($tabUpdate)

# Label over "Search Updates"
$updateHeaderLabel = New-Object System.Windows.Forms.Label
$updateHeaderLabel.Text = "Update existing apps"
$updateHeaderLabel.Location = New-Object System.Drawing.Point(100,20)
$updateHeaderLabel.AutoSize = $true
$updateHeaderLabel.Font = New-Object System.Drawing.Font("Segoe UI", 12, [System.Drawing.FontStyle]::Bold)
$tabUpdate.Controls.Add($updateHeaderLabel)

$updateRuleButton = New-Object System.Windows.Forms.Button
$updateRuleButton.Text = 'Update rule for selected app...'
$updateRuleButton.Location = New-Object System.Drawing.Point(390,15)
$updateRuleButton.Size = New-Object System.Drawing.Size(260,26)
$updateRuleButton.Enabled = $false
$updateRuleButton.Add_Click({ Show-WinTunerUpdateRuleEditor })
$tabUpdate.Controls.Add($updateRuleButton)

$updateSearchButton = New-Object System.Windows.Forms.Button
$updateSearchButton.Text = "Search Updates"
$updateSearchButton.Location = New-Object System.Drawing.Point(100,50)
$updateSearchButton.Width = 180
$updateSearchButton.Enabled = $false
$tabUpdate.Controls.Add($updateSearchButton)

# Filter TextBox for Update List (on same row as Search button)
$updateFilterLabel = New-Object System.Windows.Forms.Label
$updateFilterLabel.Text = "Filter:"
$updateFilterLabel.Location = New-Object System.Drawing.Point(300,53)
$updateFilterLabel.AutoSize = $true
$tabUpdate.Controls.Add($updateFilterLabel)

$updateFilterBox = New-Object System.Windows.Forms.TextBox
$updateFilterBox.Location = New-Object System.Drawing.Point(355,50)
$updateFilterBox.Width = [Math]::Max(395, $tabUpdate.ClientSize.Width - 365)
$updateFilterBox.PlaceholderText = "Type to filter apps..."
$updateFilterBox.Anchor = [System.Windows.Forms.AnchorStyles]::Top -bor [System.Windows.Forms.AnchorStyles]::Left -bor [System.Windows.Forms.AnchorStyles]::Right
$tabUpdate.Controls.Add($updateFilterBox)

# CheckedListBox for multi-select updates
$updateListBox = New-Object System.Windows.Forms.CheckedListBox
$updateListBox.Location = New-Object System.Drawing.Point(100,85)
$updateListBox.Width = [Math]::Max(650, $tabUpdate.ClientSize.Width - 120)
$updateListBox.Height = 130
$updateListBox.CheckOnClick = $true
$updateListBox.Anchor = [System.Windows.Forms.AnchorStyles]::Top -bor [System.Windows.Forms.AnchorStyles]::Left -bor [System.Windows.Forms.AnchorStyles]::Right
$tabUpdate.Controls.Add($updateListBox)
$updateListBox.Add_SelectedIndexChanged({ Update-UpdateActionState })

$updateSummaryLabel = New-Object System.Windows.Forms.Label
$updateSummaryLabel.Text = "Candidates: 0 | Checked: 0"
$updateSummaryLabel.Location = New-Object System.Drawing.Point(100,218)
$updateSummaryLabel.AutoSize = $true
$tabUpdate.Controls.Add($updateSummaryLabel)

# Helper buttons for check/uncheck all
$checkAllButton = New-Object System.Windows.Forms.Button
$checkAllButton.Text = "✓ Check All"
$checkAllButton.Location = New-Object System.Drawing.Point(100,245)
$checkAllButton.Width = 120
$checkAllButton.Enabled = $false
$tabUpdate.Controls.Add($checkAllButton)

$uncheckAllButton = New-Object System.Windows.Forms.Button
$uncheckAllButton.Text = "☐ Uncheck All"
$uncheckAllButton.Location = New-Object System.Drawing.Point(230,245)
$uncheckAllButton.Width = 120
$uncheckAllButton.Enabled = $false
$tabUpdate.Controls.Add($uncheckAllButton)

$updateSelectedButton = New-Object System.Windows.Forms.Button
$updateSelectedButton.Text = "Update checked apps"
$updateSelectedButton.Location = New-Object System.Drawing.Point(370,245)
$updateSelectedButton.Width = 200
$updateSelectedButton.Enabled = $false
$tabUpdate.Controls.Add($updateSelectedButton)

$updateAllButton = New-Object System.Windows.Forms.Button
$updateAllButton.Text = "Update ALL (unchecked too)"
$updateAllButton.Location = New-Object System.Drawing.Point(580,245)
$updateAllButton.Width = 170
$updateAllButton.Enabled = $false
$tabUpdate.Controls.Add($updateAllButton)

# Label over "Search Superseded Apps"
$supersededHeaderLabel = New-Object System.Windows.Forms.Label
$supersededHeaderLabel.Text = "Search for superseded Apps"
$supersededHeaderLabel.Location = New-Object System.Drawing.Point(100,275)
$supersededHeaderLabel.AutoSize = $true
$supersededHeaderLabel.Font = New-Object System.Drawing.Font("Segoe UI", 12, [System.Drawing.FontStyle]::Bold)
$tabUpdate.Controls.Add($supersededHeaderLabel)

$supersededSearchButton = New-Object System.Windows.Forms.Button
$supersededSearchButton.Text = "Search Superseded Apps"
$supersededSearchButton.Location = New-Object System.Drawing.Point(100,305)
$supersededSearchButton.Width = 250
$supersededSearchButton.Enabled = $false
$tabUpdate.Controls.Add($supersededSearchButton)

# Dropdown: Superseded Apps (Name + Version)
$supersededDropdown = New-Object System.Windows.Forms.ComboBox
$supersededDropdown.Location = New-Object System.Drawing.Point(100,345)
$supersededDropdown.Width = 650
$supersededDropdown.DropDownStyle = [System.Windows.Forms.ComboBoxStyle]::DropDownList
$tabUpdate.Controls.Add($supersededDropdown)

# Button: Delete selected app
$deleteSelectedAppButton = New-Object System.Windows.Forms.Button
$deleteSelectedAppButton.Text = "Delete Selected App"
$deleteSelectedAppButton.Location = New-Object System.Drawing.Point(100,385)
$deleteSelectedAppButton.Width = 250
$deleteSelectedAppButton.Enabled = $false
$tabUpdate.Controls.Add($deleteSelectedAppButton)

$removeOldAppsButton = New-Object System.Windows.Forms.Button
$removeOldAppsButton.Text = "Delete all Superseded Apps"
$removeOldAppsButton.Location = New-Object System.Drawing.Point(360,385)
$removeOldAppsButton.Width = 250
$removeOldAppsButton.Enabled = $false
$tabUpdate.Controls.Add($removeOldAppsButton)

# ==================================================
# Tab: Discovered Apps
# ==================================================
$tabDiscovered = New-Object System.Windows.Forms.TabPage
$tabDiscovered.Text = "Discovered Apps"
$tabControl.TabPages.Add($tabDiscovered)

$discoveredHeaderLabel = New-Object System.Windows.Forms.Label
$discoveredHeaderLabel.Text = "Discovered Apps in Intune"
$discoveredHeaderLabel.Location = New-Object System.Drawing.Point(20,20)
$discoveredHeaderLabel.AutoSize = $true
$discoveredHeaderLabel.Font = New-Object System.Drawing.Font("Segoe UI", 12, [System.Drawing.FontStyle]::Bold)
$tabDiscovered.Controls.Add($discoveredHeaderLabel)

$lastDiscoveryLabel = New-Object System.Windows.Forms.Label
$lastDiscoveryLabel.Text = "Last: Never"
$lastDiscoveryLabel.Location = New-Object System.Drawing.Point(250,24)
$lastDiscoveryLabel.AutoSize = $true
$tabDiscovered.Controls.Add($lastDiscoveryLabel)

$scanDiscoveredButton = New-Object System.Windows.Forms.Button
$scanDiscoveredButton.Text = "1. Scan Discovered Apps"
$scanDiscoveredButton.Location = New-Object System.Drawing.Point(20,50)
$scanDiscoveredButton.Width = 200
$scanDiscoveredButton.Enabled = $false
$tabDiscovered.Controls.Add($scanDiscoveredButton)

$deployDiscoveredButton = New-Object System.Windows.Forms.Button
$deployDiscoveredButton.Text = "2. Deploy Checked Apps"
$deployDiscoveredButton.Location = New-Object System.Drawing.Point(230,50)
$deployDiscoveredButton.Width = 200
$deployDiscoveredButton.Enabled = $false
$tabDiscovered.Controls.Add($deployDiscoveredButton)

$exportDiscoveredCsvButton = New-Object System.Windows.Forms.Button
$exportDiscoveredCsvButton.Text = "3. Export Winget IDs CSV"
$exportDiscoveredCsvButton.Location = New-Object System.Drawing.Point(250,74)
$exportDiscoveredCsvButton.Width = 180
$exportDiscoveredCsvButton.Enabled = $false
$tabDiscovered.Controls.Add($exportDiscoveredCsvButton)

$checkAllDiscoveredButton = New-Object System.Windows.Forms.Button
$checkAllDiscoveredButton.Text = "☑ Check All"
$checkAllDiscoveredButton.Location = New-Object System.Drawing.Point(20,74)
$checkAllDiscoveredButton.Width = 100
$checkAllDiscoveredButton.Enabled = $false
$tabDiscovered.Controls.Add($checkAllDiscoveredButton)

$uncheckAllDiscoveredButton = New-Object System.Windows.Forms.Button
$uncheckAllDiscoveredButton.Text = "☐ Uncheck All"
$uncheckAllDiscoveredButton.Location = New-Object System.Drawing.Point(130,74)
$uncheckAllDiscoveredButton.Width = 110
$uncheckAllDiscoveredButton.Enabled = $false
$tabDiscovered.Controls.Add($uncheckAllDiscoveredButton)

$forceFreshDiscoveryCheckBox = New-Object System.Windows.Forms.CheckBox
$forceFreshDiscoveryCheckBox.Text = "Force fresh Graph data (ignore detected-app cache)"
$forceFreshDiscoveryCheckBox.Location = New-Object System.Drawing.Point(20,101)
$forceFreshDiscoveryCheckBox.AutoSize = $true
$forceFreshDiscoveryCheckBox.Enabled = $false
$tabDiscovered.Controls.Add($forceFreshDiscoveryCheckBox)

# --- NEU: Filter & Sortierung ---
$discoveryFilterLabelX = [Math]::Max(440, $tabDiscovered.ClientSize.Width - 310)
$discoveryFilterControlX = [Math]::Max(540, $tabDiscovered.ClientSize.Width - 210)

$discoveredAppSearchLabel = New-Object System.Windows.Forms.Label
$discoveredAppSearchLabel.Text = "Search App:"
$discoveredAppSearchLabel.Location = New-Object System.Drawing.Point($discoveryFilterLabelX, 15)
$discoveredAppSearchLabel.AutoSize = $true
$discoveredAppSearchLabel.Anchor = [System.Windows.Forms.AnchorStyles]::Top -bor [System.Windows.Forms.AnchorStyles]::Right
$tabDiscovered.Controls.Add($discoveredAppSearchLabel)

$discoveredAppSearchBox = New-Object System.Windows.Forms.TextBox
$discoveredAppSearchBox.Location = New-Object System.Drawing.Point($discoveryFilterControlX, 12)
$discoveredAppSearchBox.Width = 150
$discoveredAppSearchBox.Anchor = [System.Windows.Forms.AnchorStyles]::Top -bor [System.Windows.Forms.AnchorStyles]::Right
$tabDiscovered.Controls.Add($discoveredAppSearchBox)

$discoveredPublisherLabel = New-Object System.Windows.Forms.Label
$discoveredPublisherLabel.Text = "Publisher:"
$discoveredPublisherLabel.Location = New-Object System.Drawing.Point($discoveryFilterLabelX, 42)
$discoveredPublisherLabel.AutoSize = $true
$discoveredPublisherLabel.Anchor = [System.Windows.Forms.AnchorStyles]::Top -bor [System.Windows.Forms.AnchorStyles]::Right
$tabDiscovered.Controls.Add($discoveredPublisherLabel)

$discoveredPublisherBox = New-Object System.Windows.Forms.ComboBox
$discoveredPublisherBox.Location = New-Object System.Drawing.Point($discoveryFilterControlX, 39)
$discoveredPublisherBox.Width = 150
$discoveredPublisherBox.DropDownStyle = [System.Windows.Forms.ComboBoxStyle]::DropDownList
[void]$discoveredPublisherBox.Items.Add("<All Publishers>")
$discoveredPublisherBox.SelectedIndex = 0
$discoveredPublisherBox.Anchor = [System.Windows.Forms.AnchorStyles]::Top -bor [System.Windows.Forms.AnchorStyles]::Right
$tabDiscovered.Controls.Add($discoveredPublisherBox)

$discoveredSortLabel = New-Object System.Windows.Forms.Label
$discoveredSortLabel.Text = "Sort by:"
$discoveredSortLabel.Location = New-Object System.Drawing.Point($discoveryFilterLabelX, 69)
$discoveredSortLabel.AutoSize = $true
$discoveredSortLabel.Anchor = [System.Windows.Forms.AnchorStyles]::Top -bor [System.Windows.Forms.AnchorStyles]::Right
$tabDiscovered.Controls.Add($discoveredSortLabel)

$discoveredSortBox = New-Object System.Windows.Forms.ComboBox
$discoveredSortBox.Location = New-Object System.Drawing.Point($discoveryFilterControlX, 66)
$discoveredSortBox.Width = 150
$discoveredSortBox.DropDownStyle = [System.Windows.Forms.ComboBoxStyle]::DropDownList
[void]$discoveredSortBox.Items.Add("Device Count")
[void]$discoveredSortBox.Items.Add("Alphabetical")
$discoveredSortBox.SelectedIndex = 0
$discoveredSortBox.Anchor = [System.Windows.Forms.AnchorStyles]::Top -bor [System.Windows.Forms.AnchorStyles]::Right
$tabDiscovered.Controls.Add($discoveredSortBox)

function Update-WinTunerDiscoveryFilterLayout {
    $clientWidth = [Math]::Max(760, $tabDiscovered.ClientSize.Width)
    $rightMargin = 20
    $controlWidth = [Math]::Min(260, [Math]::Max(150, [int]($clientWidth * 0.22)))
    $controlX = $clientWidth - $rightMargin - $controlWidth
    $labelX = $controlX - 100

    if ($labelX -lt 440) {
        $labelX = 440
        $controlX = 540
        $controlWidth = [Math]::Max(150, $clientWidth - $controlX - $rightMargin)
    }

    foreach ($control in @(
        $discoveredAppSearchLabel,
        $discoveredAppSearchBox,
        $discoveredPublisherLabel,
        $discoveredPublisherBox,
        $discoveredSortLabel,
        $discoveredSortBox
    )) {
        $control.Anchor = [System.Windows.Forms.AnchorStyles]::Top -bor [System.Windows.Forms.AnchorStyles]::Left
    }

    $discoveredAppSearchLabel.Location = New-Object System.Drawing.Point($labelX, 15)
    $discoveredAppSearchBox.Location = New-Object System.Drawing.Point($controlX, 12)
    $discoveredAppSearchBox.Width = $controlWidth
    $discoveredPublisherLabel.Location = New-Object System.Drawing.Point($labelX, 42)
    $discoveredPublisherBox.Location = New-Object System.Drawing.Point($controlX, 39)
    $discoveredPublisherBox.Width = $controlWidth
    $discoveredSortLabel.Location = New-Object System.Drawing.Point($labelX, 69)
    $discoveredSortBox.Location = New-Object System.Drawing.Point($controlX, 66)
    $discoveredSortBox.Width = $controlWidth
}

$tabDiscovered.Add_Resize({ Update-WinTunerDiscoveryFilterLayout })
Update-WinTunerDiscoveryFilterLayout
$discoveredListBox = New-Object System.Windows.Forms.CheckedListBox
$discoveredListBox.Location = New-Object System.Drawing.Point(20,130)
$discoveredListBox.Width = [Math]::Max(710, $tabDiscovered.ClientSize.Width - 40)
$discoveredListBox.Height = 305
$discoveredListBox.CheckOnClick = $true
$discoveredListBox.Anchor = [System.Windows.Forms.AnchorStyles]::Top -bor [System.Windows.Forms.AnchorStyles]::Left -bor [System.Windows.Forms.AnchorStyles]::Right -bor [System.Windows.Forms.AnchorStyles]::Bottom
$tabDiscovered.Controls.Add($discoveredListBox)

$script:discoveredRaw = [System.Collections.Generic.List[object]]::new()
$script:discoveredVisible = [System.Collections.Generic.List[object]]::new()
$script:isDiscoveryDeploymentActive = $false

# ==================================================
# Tab: Settings
# ==================================================
$tabSettings = New-Object System.Windows.Forms.TabPage
$tabSettings.Text = "Settings"
$tabSettings.AutoScroll = $true
$tabControl.TabPages.Add($tabSettings)

# Settings Header
$settingsHeaderLabel = New-Object System.Windows.Forms.Label
$settingsHeaderLabel.Text = "Application Settings"
$settingsHeaderLabel.Location = New-Object System.Drawing.Point(20,20)
$settingsHeaderLabel.AutoSize = $true
$settingsHeaderLabel.Font = New-Object System.Drawing.Font("Segoe UI", 14, [System.Drawing.FontStyle]::Bold)
$tabSettings.Controls.Add($settingsHeaderLabel)

# Default Package Path
$defaultPathLabel = New-Object System.Windows.Forms.Label
$defaultPathLabel.Text = "Default Package Folder:"
$defaultPathLabel.Location = New-Object System.Drawing.Point(20,60)
$defaultPathLabel.AutoSize = $true
$tabSettings.Controls.Add($defaultPathLabel)

$defaultPathTextBox = New-Object System.Windows.Forms.TextBox
$defaultPathTextBox.Location = New-Object System.Drawing.Point(200,57)
$defaultPathTextBox.Width = 400
$defaultPathTextBox.Text = if ($script:settings.DefaultPackagePath) { $script:settings.DefaultPackagePath } else { "C:\Temp" }
$tabSettings.Controls.Add($defaultPathTextBox)

$browsePathButton = New-Object System.Windows.Forms.Button
$browsePathButton.Text = "Browse..."
$browsePathButton.Location = New-Object System.Drawing.Point(610,55)
$browsePathButton.Width = 100
$tabSettings.Controls.Add($browsePathButton)

# Auto-Check Updates on Login
$autoCheckUpdatesCheckbox = New-Object System.Windows.Forms.CheckBox
$autoCheckUpdatesCheckbox.Text = "Check for updates on login"
$autoCheckUpdatesCheckbox.Location = New-Object System.Drawing.Point(20,100)
$autoCheckUpdatesCheckbox.AutoSize = $true
$autoCheckUpdatesCheckbox.Checked = if ($script:settings.AutoCheckUpdates) { $script:settings.AutoCheckUpdates } else { $false }
$tabSettings.Controls.Add($autoCheckUpdatesCheckbox)

# RememberMe Checkbox (moved to settings)
$rememberMeCheckbox = New-Object System.Windows.Forms.CheckBox
$rememberMeCheckbox.Text = "Remember last username"
$rememberMeCheckbox.Location = New-Object System.Drawing.Point(20,130)
$rememberMeCheckbox.AutoSize = $true
$rememberMeCheckbox.Checked = if ($script:settings.RememberMe) { $script:settings.RememberMe } else { $false }
$tabSettings.Controls.Add($rememberMeCheckbox)

# Save Settings Button
$saveSettingsButton = New-Object System.Windows.Forms.Button
$saveSettingsButton.Text = "Save Settings"
$saveSettingsButton.Location = New-Object System.Drawing.Point(20,180)
$saveSettingsButton.Width = 150
$saveSettingsButton.Height = 35
$tabSettings.Controls.Add($saveSettingsButton)

# Clear Version Cache Button
$clearCacheButton = New-Object System.Windows.Forms.Button
$clearCacheButton.Text = "Clear All Caches"
$clearCacheButton.Location = New-Object System.Drawing.Point(20,225)
$clearCacheButton.Width = 180
$clearCacheButton.Height = 35
$tabSettings.Controls.Add($clearCacheButton)

# Browse Path Button Handler
$browsePathButton.Add_Click({
  $folderBrowser = New-Object System.Windows.Forms.FolderBrowserDialog
  $folderBrowser.Description = "Select default package folder"
  $folderBrowser.SelectedPath = $defaultPathTextBox.Text
  
  if ($folderBrowser.ShowDialog() -eq [System.Windows.Forms.DialogResult]::OK) {
    $defaultPathTextBox.Text = $folderBrowser.SelectedPath
    Update-Status "Package folder path updated (not saved yet)"
  }
})

# Save Settings Button Handler
$saveSettingsButton.Add_Click({
  try {
    $script:settings.DefaultPackagePath = $defaultPathTextBox.Text
    $script:settings.AutoCheckUpdates = $autoCheckUpdatesCheckbox.Checked
    $script:settings.RememberMe = $rememberMeCheckbox.Checked
    $rememberCheckBox.Checked = $rememberMeCheckbox.Checked
    if (-not $script:settings.RememberMe) {
      $script:settings.LastUser    = ""
      $script:settings.RecentUsers = @()
    }
    
    # Update pathBox on WinGet Apps tab with new default
    if ($pathBox) {
      $pathBox.Text = $script:settings.DefaultPackagePath
    }
    
    [void](Export-WinTunerSettings -Settings $script:settings -Path $script:settingsPath)
    Update-Status "Settings saved successfully!"
    
    [System.Windows.Forms.MessageBox]::Show(
      "Settings have been saved successfully!",
      "Settings Saved",
      [System.Windows.Forms.MessageBoxButtons]::OK,
      [System.Windows.Forms.MessageBoxIcon]::Information
    )
  } catch {
    Update-Status "Failed to save settings: $($_.Exception.Message)"
    Write-Log "Settings save error: $($_.Exception.Message)"
    
    [System.Windows.Forms.MessageBox]::Show(
      "Failed to save settings: $($_.Exception.Message)",
      "Error",
      [System.Windows.Forms.MessageBoxButtons]::OK,
      [System.Windows.Forms.MessageBoxIcon]::Error
    )
  }
})

# Clear Version Cache Button Handler
$clearCacheButton.Add_Click({
  try {
    Clear-WingetVersionCache
    Clear-WinTunerDiscoveryCache
    Clear-WinTunerDetectedAppsCache

    Write-Log "All local caches cleared: WinGet versions, Discovery WinGet searches, Graph detected apps."
    Update-Status "All local caches cleared."
  } catch {
    Write-Log "Cache cleanup failed: $($_.Exception.Message)"
    Update-Status "Cache cleanup failed: $($_.Exception.Message)"
  }
})

# --- Self-Update Section in Settings Tab ---
$updateSectionLabel = New-Object System.Windows.Forms.Label
$updateSectionLabel.Text = "Application Updates"
$updateSectionLabel.Location = New-Object System.Drawing.Point(20, 270)
$updateSectionLabel.AutoSize = $true
$updateSectionLabel.Font = New-Object System.Drawing.Font("Segoe UI", 11, [System.Drawing.FontStyle]::Bold)
$tabSettings.Controls.Add($updateSectionLabel)

$currentVersionLabel = New-Object System.Windows.Forms.Label
$currentVersionLabel.Text = "Current version: v$($script:appVersion)"
$currentVersionLabel.Location = New-Object System.Drawing.Point(20, 300)
$currentVersionLabel.AutoSize = $true
$tabSettings.Controls.Add($currentVersionLabel)

$checkUpdateButton = New-Object System.Windows.Forms.Button
$checkUpdateButton.Text = "Check for Updates"
$checkUpdateButton.Location = New-Object System.Drawing.Point(20, 330)
$checkUpdateButton.Width = 180
$checkUpdateButton.Height = 35
$tabSettings.Controls.Add($checkUpdateButton)

$graphPermissionsButton = New-Object System.Windows.Forms.Button
$graphPermissionsButton.Text = "Graph Permissions..."
$graphPermissionsButton.Location = New-Object System.Drawing.Point(220, 330)
$graphPermissionsButton.Width = 180
$graphPermissionsButton.Height = 35
$tabSettings.Controls.Add($graphPermissionsButton)

$authenticationSettingsButton = New-Object System.Windows.Forms.Button
$authenticationSettingsButton.Text = "Authentication..."
$authenticationSettingsButton.Location = New-Object System.Drawing.Point(420, 330)
$authenticationSettingsButton.Width = 180
$authenticationSettingsButton.Height = 35
$tabSettings.Controls.Add($authenticationSettingsButton)
$authenticationSettingsButton.Add_Click({ Show-WinTunerAuthenticationSettings })

$historyButton = New-Object System.Windows.Forms.Button
$historyButton.Text = 'Update history...'
$historyButton.Location = New-Object System.Drawing.Point(20,375)
$historyButton.Size = New-Object System.Drawing.Size(180,35)
$historyButton.Add_Click({ Show-WinTunerUpdateHistory })
$tabSettings.Controls.Add($historyButton)

$tenantProfilesButton = New-Object System.Windows.Forms.Button
$tenantProfilesButton.Text = 'Tenant profiles...'
$tenantProfilesButton.Location = New-Object System.Drawing.Point(220,375)
$tenantProfilesButton.Size = New-Object System.Drawing.Size(180,35)
$tenantProfilesButton.Add_Click({ Show-WinTunerTenantProfiles })
$tabSettings.Controls.Add($tenantProfilesButton)

$installationStatusButton = New-Object System.Windows.Forms.Button
$installationStatusButton.Text = 'Installation status...'
$installationStatusButton.Location = New-Object System.Drawing.Point(420,375)
$installationStatusButton.Size = New-Object System.Drawing.Size(180,35)
$installationStatusButton.Add_Click({ Show-WinTunerInstallationStatus })
$tabSettings.Controls.Add($installationStatusButton)

$graphPermissionsButton.Add_Click({
  $permissionSummary = @"
USER LOGIN (Interactive)

No customer-owned Entra App Registration is required.
The shared WinTuner sign-in requests these delegated permissions:

DeviceManagementApps.ReadWrite.All
DeviceManagementConfiguration.ReadWrite.All
DeviceManagementManagedDevices.Read.All
Directory.Read.All

An administrator must grant consent. The signed-in user also needs an appropriate Intune role.

ENTRA APPLICATION (Client secret or certificate)

Configure the customer-owned App Registration with only these Microsoft Graph Application permissions:

DeviceManagementApps.ReadWrite.All
DeviceManagementManagedDevices.Read.All

Grant admin consent. Delegated permissions and User.Read are not required on this App Registration.
The tenant must have an active Microsoft Intune license.

Client secrets can optionally be stored with Windows DPAPI for this user and computer;
plaintext is never saved or logged. Certificate authentication uses CurrentUserMy.
"@

  [void][System.Windows.Forms.MessageBox]::Show(
    $permissionSummary.Trim(),
    "Required Microsoft Graph Permissions",
    [System.Windows.Forms.MessageBoxButtons]::OK,
    [System.Windows.Forms.MessageBoxIcon]::Information
  )
})

$checkUpdateButton.Add_Click({

  $checkUpdateButton.Enabled = $false
  Invoke-AsyncUpdateCheck -StatusText "Checking for updates..." -OnComplete {
    param($updateResult)
    $checkUpdateButton.Enabled = $true
    Invoke-UpdateCheckFeedback -UpdateResult $updateResult -Context 'Manual'
  }
})

# Hashtable: AppName -> {PackageID, Version}
$script:packageMap = @{}
$script:isPackageSearchActive = $false
$script:packageSearchContext = $null
$script:isVersionLookupActive = $false
$script:versionLookupContext = $null
$script:isPackageBuildActive = $false
$script:packageBuildContext = $null
$script:isPackageUploadActive = $false
$script:packageUploadContext = $null

# Optional: user-chosen versions per PackageID
$script:selectedPackageVersions = @{}

function Read-WinTunerGuiUpdateRules {
    param([switch]$Force)
    $tenant = [string]$script:currentGraphTenantId
    if (-not $script:isConnected -or [string]::IsNullOrWhiteSpace($tenant)) {
        $script:updateRules = @(); $script:updateRulesTenant = ''; $script:updateRulesError = ''
        return
    }
    if (-not $Force -and $script:updateRulesTenant -eq $tenant) { return }
    try {
        $script:updateRules = @(Get-WinTunerUpdateRules -TenantId $tenant)
        $script:updateRulesError = ''
    } catch {
        $script:updateRules = @()
        $script:updateRulesError = 'Update rules unavailable; updates are blocked.'
        Write-Log $script:updateRulesError
    }
    $script:updateRulesTenant = $tenant
}

function Get-WinTunerGuiUpdateDecision {
    param([Parameter(Mandatory)][object]$App)
    Read-WinTunerGuiUpdateRules
    if ($script:updateRulesError) {
        return [pscustomobject]@{ CanUpdateAll = $false; CanUpdateSelected = $false; TargetVersion = [string]$App.LatestVersion; Description = $script:updateRulesError }
    }
    Get-WinTunerUpdateRuleDecision -App $App -Rules $script:updateRules
}

function Show-WinTunerUpdateRuleEditor {
    $index = $updateListBox.SelectedIndex
    if (-not $script:isConnected -or $script:isUpdateOperationActive -or $script:updateScanRunning -or $index -lt 0 -or $index -ge $script:updateVisibleApps.Count) { return }
    $app = $script:updateVisibleApps[$index]
    if ([string]::IsNullOrWhiteSpace([string]$app.PackageId)) { Update-Status 'The selected app has no verified package ID.'; return }
    $tenant = [string]$script:currentGraphTenantId
    $dialog = New-Object System.Windows.Forms.Form
    try {
        $existing = @(Get-WinTunerUpdateRules -TenantId $tenant | Where-Object { $_.PackageId -ieq $app.PackageId })
        $dialog.Text = "Update rule - $($app.Name)"
        $dialog.StartPosition = 'CenterParent'
        $dialog.ClientSize = New-Object System.Drawing.Size(650,390)
        $dialog.FormBorderStyle = 'FixedDialog'
        $dialog.MaximizeBox = $false
        $scope = New-Object System.Windows.Forms.Label
        $scope.Location = New-Object System.Drawing.Point(15,15)
        $scope.Size = New-Object System.Drawing.Size(620,45)
        $scope.Text = "Package: $($app.PackageId)`r`nTenant: $tenant (applies to every Intune app for this package)"
        $exclude = New-Object System.Windows.Forms.CheckBox
        $exclude.Location = New-Object System.Drawing.Point(15,65)
        $exclude.Size = New-Object System.Drawing.Size(620,25)
        $exclude.Text = 'Exclude from Update All (checked individual updates remain allowed)'
        $pin = New-Object System.Windows.Forms.CheckBox
        $pin.Location = New-Object System.Drawing.Point(15,100)
        $pin.Size = New-Object System.Drawing.Size(155,25)
        $pin.Text = 'Pin exact version:'
        $version = New-Object System.Windows.Forms.TextBox
        $version.Location = New-Object System.Drawing.Point(175,100)
        $version.Size = New-Object System.Drawing.Size(230,25)
        $version.Text = [string]$app.CurrentVersion
        $version.Enabled = $false
        $hold = New-Object System.Windows.Forms.Button
        $hold.Location = New-Object System.Drawing.Point(420,98)
        $hold.Size = New-Object System.Drawing.Size(210,29)
        $hold.Text = 'Hold installed version'
        $reasonLabel = New-Object System.Windows.Forms.Label
        $reasonLabel.Location = New-Object System.Drawing.Point(15,145)
        $reasonLabel.Text = 'Reason (optional):'
        $reasonLabel.AutoSize = $true
        $reason = New-Object System.Windows.Forms.TextBox
        $reason.Location = New-Object System.Drawing.Point(175,140)
        $reason.Size = New-Object System.Drawing.Size(455,70)
        $reason.Multiline = $true
        $reason.MaxLength = 500
        $expiryLabel = New-Object System.Windows.Forms.Label
        $expiryLabel.Location = New-Object System.Drawing.Point(15,235)
        $expiryLabel.Size = New-Object System.Drawing.Size(155,40)
        $expiryLabel.Text = 'Expires (local time):'
        $expiry = New-Object System.Windows.Forms.DateTimePicker
        $expiry.Location = New-Object System.Drawing.Point(175,230)
        $expiry.Size = New-Object System.Drawing.Size(270,25)
        $expiry.Format = 'Custom'
        $expiry.CustomFormat = 'yyyy-MM-dd HH:mm'
        $expiry.ShowCheckBox = $true
        $expiry.Value = [datetime]::Now.AddDays(7)
        $expiry.Checked = $false
        $help = New-Object System.Windows.Forms.Label
        $help.Location = New-Object System.Drawing.Point(15,275)
        $help.Size = New-Object System.Drawing.Size(615,48)
        $help.Text = 'Pinning to the installed version holds updates. A newer pinned version must exist in WinGet. Pins apply to both update actions; downgrades are blocked. Leave expiry unchecked for no expiry.'
        if ($existing.Count -eq 1) {
            $exclude.Checked = [bool]$existing[0].ExcludeFromAll
            $pin.Checked = -not [string]::IsNullOrWhiteSpace([string]$existing[0].PinnedVersion)
            if ($pin.Checked) { $version.Text = [string]$existing[0].PinnedVersion }
            $version.Enabled = $pin.Checked
            $reason.Text = [string]$existing[0].Reason
            if ($existing[0].ExpiresUtc) { $expiry.Value = ([datetimeoffset]$existing[0].ExpiresUtc).LocalDateTime; $expiry.Checked = $true }
        }
        $pin.Add_CheckedChanged({ $version.Enabled = $pin.Checked }.GetNewClosure())
        $hold.Add_Click({ $pin.Checked = $true; $version.Text = [string]$app.CurrentVersion }.GetNewClosure())
        $buttons = New-Object System.Windows.Forms.FlowLayoutPanel
        $buttons.Dock = 'Bottom'; $buttons.Height = 48; $buttons.FlowDirection = 'RightToLeft'
        $cancel = New-Object System.Windows.Forms.Button
        $cancel.Text = 'Cancel'; $cancel.Width = 120; $cancel.DialogResult = 'Cancel'
        $save = New-Object System.Windows.Forms.Button
        $save.Text = 'Save rule'; $save.Width = 120
        $remove = New-Object System.Windows.Forms.Button
        $remove.Text = 'Remove rule'; $remove.Width = 120; $remove.Enabled = $existing.Count -gt 0
        $save.Add_Click({
            try {
                $pinnedVersion = if ($pin.Checked) { $version.Text.Trim() } else { '' }
                if ($pin.Checked -and -not $pinnedVersion) { throw 'Enter the exact version to pin.' }
                $expiresUtc = if ($expiry.Checked) { $expiry.Value.ToUniversalTime().ToString('o') } else { '' }
                if ($expiry.Checked -and $expiry.Value -le [datetime]::Now) { throw 'Choose a future expiry or leave expiry unchecked.' }
                Set-WinTunerUpdateRule -TenantId $tenant -PackageId $app.PackageId -ExcludeFromAll $exclude.Checked -PinnedVersion $pinnedVersion -Reason $reason.Text -ExpiresUtc $expiresUtc
                Write-Log "Saved update rule for $($app.PackageId) in tenant $tenant."
                $dialog.DialogResult = 'OK'; $dialog.Close()
            } catch { [void][System.Windows.Forms.MessageBox]::Show($_.Exception.Message, 'Update rule could not be saved') }
        }.GetNewClosure())
        $remove.Add_Click({
            try {
                Set-WinTunerUpdateRule -TenantId $tenant -PackageId $app.PackageId -Remove
                Write-Log "Removed update rule for $($app.PackageId) in tenant $tenant."
                $dialog.DialogResult = 'OK'; $dialog.Close()
            } catch { [void][System.Windows.Forms.MessageBox]::Show($_.Exception.Message, 'Update rule could not be removed') }
        }.GetNewClosure())
        foreach ($control in @($scope,$exclude,$pin,$version,$hold,$reasonLabel,$reason,$expiryLabel,$expiry,$help)) { $dialog.Controls.Add($control) }
        foreach ($control in @($cancel,$save,$remove)) { $buttons.Controls.Add($control) }
        $dialog.Controls.Add($buttons)
        $dialog.CancelButton = $cancel
        if ($dialog.ShowDialog($form) -eq [System.Windows.Forms.DialogResult]::OK) {
            Read-WinTunerGuiUpdateRules -Force
            $updateFilterDebounceTimer.Stop(); $updateFilterDebounceTimer.Start()
            Update-UpdateActionState
        }
    } catch { Update-Status "Update rules unavailable: $($_.Exception.Message)" }
    finally { $dialog.Dispose() }
}

function Get-UpdateCandidateDisplayText {
    param([Parameter(Mandatory)][object]$App)

    $current = if ([string]::IsNullOrWhiteSpace([string]$App.CurrentVersion)) { '?' } else { [string]$App.CurrentVersion }
    $latest = if ([string]::IsNullOrWhiteSpace([string]$App.LatestVersion)) { '?' } else { [string]$App.LatestVersion }
    $decision = Get-WinTunerGuiUpdateDecision -App $App
    $display = "$($App.Name) [$current -> $($decision.TargetVersion)]"
    if ($decision.Description) { $display += " | $($decision.Description)" }
    return $display
}

function Resolve-WinTunerPackageRootForOperation {
    param(
        [Parameter(Mandatory)]
        [AllowEmptyString()]
        [string]$Path,
        [switch]$CreateIfMissing
    )

    $validation = Test-WinTunerPackageRoot -RootPackageFolder $Path
    if (-not $validation.IsValid) {
        Update-Status "Invalid package folder: $($validation.Reason)"
        Write-Log "Package operation blocked ($($validation.ReasonCode)): $($validation.Reason)"
        [void][System.Windows.Forms.MessageBox]::Show(
            $validation.Reason,
            'Invalid Folder',
            [System.Windows.Forms.MessageBoxButtons]::OK,
            [System.Windows.Forms.MessageBoxIcon]::Warning
        )
        return $null
    }

    if ($CreateIfMissing -and -not (Test-Path -LiteralPath $validation.FullPath -PathType Container)) {
        try {
            New-Item -ItemType Directory -Path $validation.FullPath -Force -ErrorAction Stop | Out-Null
        }
        catch {
            Update-Status "Cannot create package folder: $($_.Exception.Message)"
            Write-Log "Package folder creation failed: $($_.Exception.Message)"
            return $null
        }
    }

    return [string]$validation.FullPath
}
function Update-PackageActionState {
    $uploadButton.Enabled = $false
    $uploadButton.Text = if ($script:isPackageUploadActive) { 'Uploading...' } else { 'Upload to Tenant' }

    if ($script:isLoginOperationActive -or $script:isPackageBuildActive -or $script:isPackageUploadActive) {
        return
    }

    try {
        if (-not $dropdown.SelectedItem) {
            return
        }

        $appName = [string]$dropdown.SelectedItem
        $package = $script:packageMap[$appName]

        if (-not $package -or [string]::IsNullOrWhiteSpace([string]$package.PackageID)) {
            return
        }

        $packageID = [string]$package.PackageID
        $desiredVersion = if ($script:selectedPackageVersions.ContainsKey($packageID)) {
            [string]$script:selectedPackageVersions[$packageID]
        } else {
            [string]$package.Version
        }

        if ([string]::IsNullOrWhiteSpace($desiredVersion)) {
            return
        }

        $validation = Test-WinTunerPackageArtifact `
            -RootPackageFolder ([string]$pathBox.Text) `
            -PackageId $packageID `
            -Version $desiredVersion

        if (-not $validation.IsValid) {
            if (
                $script:builtVersions.ContainsKey($packageID) -and
                ([string]$script:builtVersions[$packageID] -eq $desiredVersion)
            ) {
                $script:builtVersions.Remove($packageID)
                Write-Log "Invalidated package state for $packageID version $desiredVersion ($($validation.ReasonCode)): $($validation.Reason)"
            }

            return
        }

        $knownBuildMatches = (
            $script:builtVersions.ContainsKey($packageID) -and
            ([string]$script:builtVersions[$packageID] -eq $desiredVersion)
        )

        if (-not $knownBuildMatches) {
            $script:builtVersions[$packageID] = $desiredVersion
            Write-Log "Validated existing package for cross-session reuse: $packageID version $desiredVersion -> $($validation.IntuneWinPath)"
        }

        if (-not $script:isConnected) {
            return
        }

        $uploadButton.Enabled = $true
    } catch {
        $uploadButton.Enabled = $false
        Write-LogSafe "Package action state validation warning: $($_.Exception.Message)"
    }
}

function Update-PackageSearchActionState {
    try {
        $resultCount = if ($dropdown) { [int]$dropdown.Items.Count } else { 0 }
        $selectedIndex = if ($dropdown) { [int]$dropdown.SelectedIndex } else { -1 }
        $isBusy = (
            [bool]$script:isLoginOperationActive -or
            [bool]$script:isPackageSearchActive -or
            [bool]$script:isVersionLookupActive -or
            [bool]$script:isPackageBuildActive -or
            [bool]$script:isPackageUploadActive -or
            [bool]$script:isUpdateOperationActive -or
            [bool]$script:discoveryScanRunning -or
            [bool]$script:isDiscoveryDeploymentActive -or
            [bool]$script:isSupersededOperationActive
        )
        $state = Get-WinTunerPackageSearchActionState `
            -IsBusy $isBusy `
            -ResultCount $resultCount `
            -SelectedIndex $selectedIndex

        $searchButton.Enabled = $state.CanSearch
        $appSearchBox.Enabled = $state.CanEditQuery
        $dropdown.Enabled = $state.CanSelectResult
        $versionsButton.Text = if ($script:isVersionLookupActive) { 'Loading...' } else { 'Versions...' }
        $versionsButton.Enabled = $state.CanSelectVersion
        $createButton.Text = if ($script:isPackageBuildActive) { 'Creating...' } else { 'Create package' }
        $createButton.Enabled = $state.CanCreatePackage
        $pathBox.Enabled = -not [bool]($script:isPackageBuildActive -or $script:isPackageUploadActive)
        $browseButton.Enabled = -not [bool]($script:isPackageBuildActive -or $script:isPackageUploadActive)
    } catch {
        if ($searchButton) { $searchButton.Enabled = $false }
        if ($appSearchBox) { $appSearchBox.Enabled = $false }
        if ($dropdown) { $dropdown.Enabled = $false }
        if ($versionsButton) { $versionsButton.Enabled = $false }
        if ($createButton) { $createButton.Enabled = $false }
        Write-LogSafe "Package search action state warning: $($_.Exception.Message)"
    }
}
function Update-LogoutActionState {
    Update-WinTunerSignInActions
    try {
        $logoutButton.Enabled = (
            [bool]$script:isConnected -and
            -not [bool]$script:isUpdateOperationActive -and
            -not [bool]$script:discoveryScanRunning -and
            -not [bool]$script:isDiscoveryDeploymentActive -and
            -not [bool]$script:isSupersededOperationActive -and
            -not [bool]$script:isPackageBuildActive -and
            -not [bool]$script:isPackageUploadActive
        )
    } catch {
        $logoutButton.Enabled = $false
        Write-LogSafe "Logout action state warning: $($_.Exception.Message)"
    }
}

function Update-UpdateActionState {
    try {
        $isDeployingUpdates = [bool]$script:updateDeploymentContext
        $updateSelectedButton.Text = if ($isDeployingUpdates) { 'Updating...' } else { 'Update checked apps' }
        $updateAllButton.Text = if ($isDeployingUpdates) { 'Updating...' } else { 'Update ALL (unchecked too)' }
        $candidates = @($script:updateApps)
        $checkedCount = @($candidates | Where-Object { $_ -and $_.Checked }).Count
        $allowedAllCount = @($candidates | Where-Object { (Get-WinTunerGuiUpdateDecision -App $_).CanUpdateAll }).Count
        $selectableCount = @($candidates | Where-Object { (Get-WinTunerGuiUpdateDecision -App $_).CanUpdateSelected }).Count
        $allowedCheckedCount = @($candidates | Where-Object { $_.Checked -and (Get-WinTunerGuiUpdateDecision -App $_).CanUpdateSelected }).Count
        $state = Get-WinTunerUpdateActionState `
            -Connected ([bool]$script:isConnected) `
            -IsBusy ([bool]($script:isLoginOperationActive -or $script:isUpdateOperationActive -or $script:isSupersededOperationActive -or $script:isPackageSearchActive -or $script:isVersionLookupActive -or $script:isPackageBuildActive -or $script:isPackageUploadActive)) `
            -CandidateCount $candidates.Count `
            -CheckedCount $checkedCount `
            -EligibleAllCount $allowedAllCount `
            -EligibleCheckedCount $allowedCheckedCount `
            -SelectableCount $selectableCount `
            -IsScanRunning ([bool]$script:updateScanRunning) `
            -CancelRequested ([bool]$script:cancelUpdateScan)

        $updateSearchButton.Text = $state.SearchButtonText
        $updateSearchButton.Enabled = $state.CanSearch
        $checkAllButton.Enabled = $state.CanCheckAll
        $uncheckAllButton.Enabled = $state.CanUncheckAll
        $updateSelectedButton.Enabled = $state.CanUpdateSelected
        $updateAllButton.Enabled = $state.CanUpdateAll
        if ($updateRuleButton) { $updateRuleButton.Enabled = $state.CanSearch -and -not $script:updateScanRunning -and $updateListBox.SelectedIndex -ge 0 }
        if ($updateSummaryLabel) {
            $baseSummary = "Candidates: $($candidates.Count) | Checked: $checkedCount | Eligible All: $allowedAllCount"
            $updateSummaryLabel.Text = if ([string]::IsNullOrWhiteSpace($script:lastUpdateResultSummary)) { $baseSummary } else { "$baseSummary | $($script:lastUpdateResultSummary)" }
        }
    } catch {
        $updateSearchButton.Enabled = $false
        $checkAllButton.Enabled = $false
        $uncheckAllButton.Enabled = $false
        $updateSelectedButton.Enabled = $false
        $updateAllButton.Enabled = $false
        if ($updateRuleButton) { $updateRuleButton.Enabled = $false }
        Write-LogSafe "Update action state warning: $($_.Exception.Message)"
    }

    Update-LogoutActionState
    Update-SupersededActionState
    Update-PackageSearchActionState
}

function Clear-DiscoveryCandidateState {
    $script:discoveredRaw = [System.Collections.Generic.List[object]]::new()
    $script:discoveredVisible = [System.Collections.Generic.List[object]]::new()
    $discoveredListBox.Items.Clear()
    $discoveredAppSearchBox.Text = ''
    $discoveredPublisherBox.BeginUpdate()
    $discoveredPublisherBox.Items.Clear()
    [void]$discoveredPublisherBox.Items.Add('<All Publishers>')
    $discoveredPublisherBox.SelectedIndex = 0
    $discoveredPublisherBox.EndUpdate()
    $lastDiscoveryLabel.Text = 'Last: Never'
}

function Update-DiscoveryActionState {
    try {
        $results = @($script:discoveredRaw)
        $checkedCount = @($results | Where-Object { $_ -and $_.Checked }).Count
        $state = Get-WinTunerDiscoveryActionState `
            -Connected ([bool]$script:isConnected) `
            -IsScanning ([bool]$script:discoveryScanRunning) `
            -CancelRequested ([bool]$script:cancelDiscoveryScan) `
            -IsDeploying ([bool]$script:isDiscoveryDeploymentActive) `
            -IsOtherOperationActive ([bool]($script:isLoginOperationActive -or $script:isUpdateOperationActive -or $script:isSupersededOperationActive -or $script:isPackageSearchActive -or $script:isVersionLookupActive -or $script:isPackageBuildActive -or $script:isPackageUploadActive)) `
            -ResultCount $results.Count `
            -CheckedCount $checkedCount

        $scanDiscoveredButton.Text = if ($script:discoveryScanRunning) {
            if ($script:cancelDiscoveryScan) { 'Cancelling...' } else { 'Cancel Scan' }
        } else {
            '1. Scan Discovered Apps'
        }
        $scanDiscoveredButton.Enabled = $state.CanScan
        $forceFreshDiscoveryCheckBox.Enabled = ($state.CanScan -and -not $script:discoveryScanRunning)
        $deployDiscoveredButton.Text = if ($script:isDiscoveryDeploymentActive) { 'Deploying...' } else { '2. Deploy Checked Apps' }
        $deployDiscoveredButton.Enabled = $state.CanDeploy
        $exportDiscoveredCsvButton.Enabled = $state.CanExport
        $checkAllDiscoveredButton.Enabled = $state.CanCheckAll
        $uncheckAllDiscoveredButton.Enabled = $state.CanUncheckAll
    } catch {
        $scanDiscoveredButton.Enabled = $false
        if ($forceFreshDiscoveryCheckBox) { $forceFreshDiscoveryCheckBox.Enabled = $false }
        $deployDiscoveredButton.Enabled = $false
        $exportDiscoveredCsvButton.Enabled = $false
        $checkAllDiscoveredButton.Enabled = $false
        $uncheckAllDiscoveredButton.Enabled = $false
        Write-LogSafe "Discovery action state warning: $($_.Exception.Message)"
    }

    Update-LogoutActionState
    Update-SupersededActionState
    Update-PackageSearchActionState
}

function Update-SupersededActionState {
    try {
        $results = @($script:supersededApps)
        $selectedIndex = if ($supersededDropdown) { [int]$supersededDropdown.SelectedIndex } else { -1 }
        $isBusy = (
            [bool]$script:isLoginOperationActive -or
            [bool]$script:isSupersededOperationActive -or
            [bool]$script:isUpdateOperationActive -or
            [bool]$script:discoveryScanRunning -or
            [bool]$script:isDiscoveryDeploymentActive -or
            [bool]$script:isPackageSearchActive -or
            [bool]$script:isVersionLookupActive -or
            [bool]$script:isPackageBuildActive -or
            [bool]$script:isPackageUploadActive
        )
        $state = Get-WinTunerSupersededActionState `
            -Connected ([bool]$script:isConnected) `
            -IsBusy $isBusy `
            -ResultCount $results.Count `
            -SelectedIndex $selectedIndex

        $supersededSearchButton.Text = if ($script:supersededSearchContext) { 'Searching...' } else { 'Search Superseded Apps' }
        $deleteSelectedAppButton.Text = if ($script:supersededRemovalContext) { 'Deleting...' } else { 'Delete Selected App' }
        $removeOldAppsButton.Text = if ($script:supersededRemovalContext) { 'Deleting...' } else { 'Delete all Superseded Apps' }
        $supersededSearchButton.Enabled = $state.CanSearch
        $deleteSelectedAppButton.Enabled = $state.CanDeleteSelected
        $removeOldAppsButton.Enabled = $state.CanDeleteAll
    } catch {
        if ($supersededSearchButton) { $supersededSearchButton.Enabled = $false }
        if ($deleteSelectedAppButton) { $deleteSelectedAppButton.Enabled = $false }
        if ($removeOldAppsButton) { $removeOldAppsButton.Enabled = $false }
        Write-LogSafe "Superseded action state warning: $($_.Exception.Message)"
    }

    Update-LogoutActionState
    Update-PackageSearchActionState
}
# Cache for winget searches to speed up repeated searches
# (initialized at script scope; see earlier declaration)

# Check/install the latest stable upstream dependency before its first import.
Update-Status 'Checking WinTuner Module...'
try {
  $moduleStartup = Initialize-WinTunerDependency -ReportStatus { param($Message) Update-Status $Message }
  if (-not [string]::IsNullOrWhiteSpace($moduleStartup.Warning)) {
    [void][System.Windows.Forms.MessageBox]::Show(
      $moduleStartup.Warning,
      'WinTuner Module Update Warning',
      [System.Windows.Forms.MessageBoxButtons]::OK,
      [System.Windows.Forms.MessageBoxIcon]::Warning
    )
  }
} catch {
  Update-Status $_.Exception.Message
  [void][System.Windows.Forms.MessageBox]::Show(
    $_.Exception.Message,
    'WinTuner Module Startup Failed',
    [System.Windows.Forms.MessageBoxButtons]::OK,
    [System.Windows.Forms.MessageBoxIcon]::Error
  )
  $form.Dispose()
  return
}
# Login button
$loginButton = New-Object System.Windows.Forms.Button
$loginButton.Text = "Login to Tenant"
$loginButton.Location = New-Object System.Drawing.Point(584, 10)
$loginButton.Size = New-Object System.Drawing.Size(150, 27)
$headerPanel.Controls.Add($loginButton)

# Authentication settings are loaded below before the final Login state is calculated.
$loginButton.Enabled = $false

$rememberCheckBox = New-Object System.Windows.Forms.CheckBox
$rememberCheckBox.Text = "Remember me"
$rememberCheckBox.Location = New-Object System.Drawing.Point(461, 46)
$rememberCheckBox.AutoSize = $true
$rememberCheckBox.Checked = $false
$headerPanel.Controls.Add($rememberCheckBox)

function Update-WinTunerHeaderLayout {
    $rightMargin = 10
    $themeX = [Math]::Max(
        $rightMargin,
        $headerPanel.ClientSize.Width - $themeToggleButton.Width - $rightMargin
    )
    $fixedActionRight = [Math]::Max($loginButton.Right, $logoutButton.Right)
    $themeY = if ($themeX -lt ($fixedActionRight + 10)) { 44 } else { 8 }

    $themeToggleButton.Location = New-Object System.Drawing.Point($themeX, $themeY)
}

$headerPanel.Add_Resize({ Update-WinTunerHeaderLayout })
Update-WinTunerHeaderLayout

$script:settingsPath = Join-Path ([Environment]::GetFolderPath('ApplicationData')) 'WinTunerGUI\settings.json'
$script:settings = Import-WinTunerSettings -Path $script:settingsPath
$rememberCheckBox.Checked = [bool]$script:settings.RememberMe
$rememberMeCheckbox.Checked = [bool]$script:settings.RememberMe
if ($script:settings.RememberMe -and $script:settings.LastUser) { $usernameBox.Text = $script:settings.LastUser } else { $usernameBox.Text = "" }
Initialize-WinTunerActiveTenantProfile
Update-WinTunerAuthenticationUI

# Populate username ComboBox with recent users (only if RememberMe is on)
if ($script:settings.RememberMe -and $script:settings.RecentUsers) {
  $usernameBox.Items.Clear()
  foreach ($u in @($script:settings.RecentUsers)) {
    if ($u) { [void]$usernameBox.Items.Add($u) }
  }
}

# Initialize pathBox with saved default package path
if ($pathBox) {
  if ($script:settings.DefaultPackagePath) {
    $pathBox.Text = $script:settings.DefaultPackagePath
  } else {
    $pathBox.Text = "C:\Temp"
  }
}

$rememberCheckBox.Add_CheckedChanged({
  try {
    $script:settings.RememberMe = [bool]$rememberCheckBox.Checked
    $rememberMeCheckbox.Checked = $rememberCheckBox.Checked
    if ($script:settings.RememberMe) { $script:settings.LastUser = $usernameBox.Text } else {
      $script:settings.LastUser = ""
      $script:settings.RecentUsers = @()
      $usernameBox.Items.Clear()
    }
    [void](Export-WinTunerSettings -Settings $script:settings -Path $script:settingsPath)
  } catch {
    Write-Log "Error in RememberMe checkbox handler: $($_.Exception.Message)"
  }
})

$loginButton.Add_Click({
  Start-WinTunerLogin
})
$searchButton.Add_Click({
  Start-WinTunerPackageSearch
})

$versionsButton.Add_Click({
  Start-WinTunerVersionLookup
})

$createButton.Add_Click({
  if (
    $script:isPackageSearchActive -or
    $script:isVersionLookupActive -or
    $script:isPackageBuildActive -or
    $script:isPackageUploadActive -or
    $script:isUpdateOperationActive -or
    $script:discoveryScanRunning -or
    $script:isDiscoveryDeploymentActive -or
    $script:isSupersededOperationActive
  ) {
    Update-PackageSearchActionState
    return
  }

  if (-not $dropdown.SelectedItem) { Update-Status 'Please select a package.'; return }
  $appName = [string]$dropdown.SelectedItem
  $package = $script:packageMap[$appName]
  if (-not $package -or [string]::IsNullOrWhiteSpace([string]$package.PackageID)) { Update-Status 'Selected item is invalid.'; return }
  $packageID = [string]$package.PackageID
  $folder = Resolve-WinTunerPackageRootForOperation -Path $pathBox.Text -CreateIfMissing
  if ([string]::IsNullOrWhiteSpace($folder)) { return }
  $desired = $null
  if ($script:selectedPackageVersions.ContainsKey($packageID)) {
    $desired = [string]$script:selectedPackageVersions[$packageID]
  }

  $targetVersion = if ($desired) { $desired } else { [string]$package.Version }
  $existingArtifact = Test-WinTunerPackageArtifact `
    -RootPackageFolder $folder `
    -PackageId $packageID `
    -Version $targetVersion

  if ($targetVersion -and $existingArtifact.IsValid) {
    $script:builtVersions[$packageID] = $targetVersion
    Update-Status ("Package already built (version {0}). Reusing validated package files." -f $targetVersion)
    Write-Log "Reusing validated package files for $packageID version $targetVersion -> $($existingArtifact.IntuneWinPath)"
    Update-PackageActionState
    return
  }

  if (
    $targetVersion -and
    $script:builtVersions.ContainsKey($packageID) -and
    ([string]$script:builtVersions[$packageID] -eq $targetVersion)
  ) {
    $script:builtVersions.Remove($packageID)
    Write-Log "Existing package for $packageID version $targetVersion failed validation ($($existingArtifact.ReasonCode)); rebuilding."
  }

  Start-WinTunerPackageBuild `
    -PackageId $packageID `
    -PackageFolder $folder `
    -DesiredVersion $desired `
    -LatestVersion ([string]$package.Version)
})
$uploadButton.Add_Click({
    if (
        $script:isPackageSearchActive -or
        $script:isVersionLookupActive -or
        $script:isPackageBuildActive -or
        $script:isPackageUploadActive -or
        $script:isUpdateOperationActive -or
        $script:discoveryScanRunning -or
        $script:isDiscoveryDeploymentActive -or
        $script:isSupersededOperationActive
    ) {
        Update-PackageActionState
        return
    }
    if (-not $script:isConnected) {
        [void][System.Windows.Forms.MessageBox]::Show(
            'Please login to your tenant first.',
            'Information',
            [System.Windows.Forms.MessageBoxButtons]::OK,
            [System.Windows.Forms.MessageBoxIcon]::Information
        )
        return
    }
    if (-not $dropdown.SelectedItem) { Update-Status 'Please select a package.'; return }
    $appName = [string]$dropdown.SelectedItem
    $package = $script:packageMap[$appName]
    if (-not $package) { Update-Status 'Selected item is invalid.'; return }
    $packageID = [string]$package.PackageID
    $version = if ($script:selectedPackageVersions.ContainsKey($packageID)) {
        [string]$script:selectedPackageVersions[$packageID]
    } else {
        [string]$package.Version
    }
    if ([string]::IsNullOrWhiteSpace($version)) { Update-Status 'Version could not be determined.'; return }
    if ([string]::IsNullOrWhiteSpace($packageID)) { Update-Status 'Cannot upload: failed to resolve PackageId.'; return }
    $folder = Resolve-WinTunerPackageRootForOperation -Path $pathBox.Text
    if ([string]::IsNullOrWhiteSpace($folder)) { return }

    Start-WinTunerPackageUpload `
        -PackageId $packageID `
        -Version $version `
        -RootPackageFolder $folder
})
# ----------------------------------------------
# Check All / Uncheck All Buttons
# ----------------------------------------------
$checkAllButton.Add_Click({
  foreach ($app in $script:updateApps) { $app.Checked = [bool](Get-WinTunerGuiUpdateDecision -App $app).CanUpdateSelected }
  for ($i = 0; $i -lt $updateListBox.Items.Count; $i++) {
    $updateListBox.SetItemChecked($i, [bool]$script:updateVisibleApps[$i].Checked)
  }
  Update-UpdateActionState
  $eligibleChecked = @($script:updateApps | Where-Object Checked).Count
  Update-Status "Eligible update candidates checked ($eligibleChecked items)"
})

$uncheckAllButton.Add_Click({
  foreach ($app in $script:updateApps) { $app.Checked = $false }
  for ($i = 0; $i -lt $updateListBox.Items.Count; $i++) {
    $updateListBox.SetItemChecked($i, $false)
  }
  Update-UpdateActionState
  Update-Status "All update candidates unchecked"
})

# Save checked state when user checks/unchecks an item in the update list
$updateListBox.Add_ItemCheck({
  param($sender, $e)
  if ($e.Index -ge 0 -and $e.Index -lt $script:updateVisibleApps.Count) {
    $appObj = $script:updateVisibleApps[$e.Index]
    $appObj.Checked = ($e.NewValue -eq [System.Windows.Forms.CheckState]::Checked)
    Update-UpdateActionState
  }
})

# ----------------------------------------------
# Update List Filter - filters as you type (debounced 200ms)
# ----------------------------------------------
$updateFilterDebounceTimer = New-Object System.Windows.Forms.Timer
$updateFilterDebounceTimer.Interval = 200
$updateFilterDebounceTimer.Add_Tick({
  $updateFilterDebounceTimer.Stop()
  $filterText = $updateFilterBox.Text.Trim()

  # Clear and repopulate list with filtered items
  $updateListBox.BeginUpdate()
  $updateListBox.Items.Clear()
  $script:updateVisibleApps = [System.Collections.Generic.List[object]]::new()

  if ([string]::IsNullOrWhiteSpace($filterText)) {
    # No filter - show all apps
    foreach ($app in @($script:updateApps)) {
      if ($app -and $app.Name) {
        $idx = $updateListBox.Items.Add((Get-UpdateCandidateDisplayText -App $app))
        [void]$script:updateVisibleApps.Add($app)
        if ($app.Checked) { $updateListBox.SetItemChecked($idx, $true) }
      }
    }
  } else {
    # Filter apps by name (case-insensitive)
    $filtered = $script:updateApps | Where-Object {
      $_.Name -like "*$filterText*"
    }
    foreach ($app in @($filtered)) {
      if ($app -and $app.Name) {
        $idx = $updateListBox.Items.Add((Get-UpdateCandidateDisplayText -App $app))
        [void]$script:updateVisibleApps.Add($app)
        if ($app.Checked) { $updateListBox.SetItemChecked($idx, $true) }
      }
    }
  }
  $updateListBox.EndUpdate()
  Update-UpdateActionState
  # Update status with filter info
  if (-not [string]::IsNullOrWhiteSpace($filterText)) {
    Update-Status "Filter: $($updateListBox.Items.Count) apps match '$filterText'"
  }
})

$updateFilterBox.Add_TextChanged({
  $updateFilterDebounceTimer.Stop()
  $updateFilterDebounceTimer.Start()
})

$updateRulesRefreshTimer = New-Object System.Windows.Forms.Timer
$updateRulesRefreshTimer.Interval = 30000
$script:updateRulesDisplayStamp = ''
$updateRulesRefreshTimer.Add_Tick({
  if (-not $script:isConnected -or $script:isUpdateOperationActive -or $script:updateScanRunning) { return }
  Read-WinTunerGuiUpdateRules -Force
  $stamp = ($script:updateRules | ConvertTo-Json -Depth 5 -Compress) + '|' + $script:updateRulesError
  foreach ($rule in $script:updateRules) {
    if ($rule.ExpiresUtc) { $stamp += '|' + ([datetimeoffset]$rule.ExpiresUtc -le [datetimeoffset]::UtcNow) }
  }
  if ($stamp -ne $script:updateRulesDisplayStamp) {
    $script:updateRulesDisplayStamp = $stamp
    $updateFilterDebounceTimer.Stop(); $updateFilterDebounceTimer.Start()
  }
  Update-UpdateActionState
})
$updateRulesRefreshTimer.Start()
$form.Add_FormClosed({ $updateRulesRefreshTimer.Stop(); $updateRulesRefreshTimer.Dispose() })


# ----------------------------------------------
# Asynchronous and cancelable update scan
# ----------------------------------------------
$updateSearchButton.Add_Click({
  if ($script:updateScanRunning) {
    Request-WinTunerUpdateScanCancellation
    return
  }

  if (-not $script:isConnected) {
    Update-Status 'Please login to your tenant first.'
    return
  }

  Start-WinTunerUpdateScan
})

# -----------------------------
# UPDATED: Update Checked Apps flow
# -----------------------------
$updateSelectedButton.Add_Click({
    $checkedApps = [System.Collections.Generic.List[object]]::new()
    foreach ($app in $script:updateApps) {
        if ($app -and $app.Checked) {
            [void]$checkedApps.Add($app)
        }
    }

    if ($checkedApps.Count -eq 0) {
        Update-Status "No update candidates are checked."
        Write-Log "Update checked apps blocked: no candidates are checked."
        Update-UpdateActionState
        return
    }

    Write-Log "Starting update for $($checkedApps.Count) checked candidate(s), including filtered items."

    $rootPackageFolder = Resolve-WinTunerPackageRootForOperation -Path $pathBox.Text -CreateIfMissing
    if ([string]::IsNullOrWhiteSpace($rootPackageFolder)) { return }
    try {
        Update-Status "Starting update for $($checkedApps.Count) checked apps..."
        Start-WinTunerAppUpdateBatch -Apps @($checkedApps) -RootPackageFolder $rootPackageFolder -Mode Checked
    } catch {
        Update-Status "Update error: $($_.Exception.Message)"
        Write-Log "updateSelectedButton error: $($_.Exception.Message)"
    }
})


# -------------------------
# UPDATED: Update All flow
# -------------------------
$updateAllButton.Add_Click({
    $rootPackageFolder = Resolve-WinTunerPackageRootForOperation -Path $pathBox.Text -CreateIfMissing
    if ([string]::IsNullOrWhiteSpace($rootPackageFolder)) { return }

    $updatedApps = @($script:updateApps | Where-Object {
        $_ -and $_.LatestVersion -and $_.CurrentVersion -and
        (Test-IsNewerVersion $_.LatestVersion $_.CurrentVersion)
    } | Sort-Object Name)
    if (-not $updatedApps -or $updatedApps.Count -eq 0) {
        Update-Status "No update candidates found."
        return
    }

    try {
        Update-Status "Starting mass update for $($updatedApps.Count) apps..."
        Start-WinTunerAppUpdateBatch -Apps $updatedApps -RootPackageFolder $rootPackageFolder -Mode All
    } catch {
        Update-Status "Mass update error: $($_.Exception.Message)"
        Write-Log "updateAllButton error: $($_.Exception.Message)"
    }
})


$removeOldAppsButton.Add_Click({
  $apps = @($script:supersededApps)
  if (-not $script:isConnected -or $script:isSupersededOperationActive) {
    Update-SupersededActionState
    return
  }
  if ($apps.Count -eq 0) {
    Update-Status 'No Superseded Apps Found'
    return
  }
  $appNames = ($apps | Select-Object -ExpandProperty Name) -join [Environment]::NewLine
  $confirmation = [System.Windows.Forms.MessageBox]::Show(
    "The following outdated apps will be removed:$([Environment]::NewLine)$appNames",
    'Confirmation',
    [System.Windows.Forms.MessageBoxButtons]::YesNo,
    [System.Windows.Forms.MessageBoxIcon]::Question
  )
  if ($confirmation -ne [System.Windows.Forms.DialogResult]::Yes) {
    Update-Status 'Removal aborted.'
    return
  }
  Start-WinTunerSupersededRemoval -Apps $apps -Mode All
})
# Handler: Search superseded apps
$supersededSearchButton.Add_Click({
  Start-WinTunerSupersededSearch
})

$supersededDropdown.Add_SelectedIndexChanged({
  Update-SupersededActionState
})

# Handler: Delete selected superseded app
$deleteSelectedAppButton.Add_Click({
  $selectedIndex = $supersededDropdown.SelectedIndex
  if (
    -not $script:isConnected -or
    $script:isSupersededOperationActive -or
    $selectedIndex -lt 0 -or
    $selectedIndex -ge @($script:supersededApps).Count
  ) {
    Update-Status 'Please first select a superseded app from the dropdown.'
    Update-SupersededActionState
    return
  }
  $app = $script:supersededApps[$selectedIndex]
  $confirmation = [System.Windows.Forms.MessageBox]::Show(
    "Delete App '$($app.Name)'?",
    'Confirmation',
    [System.Windows.Forms.MessageBoxButtons]::YesNo,
    [System.Windows.Forms.MessageBoxIcon]::Question
  )
  if ($confirmation -ne [System.Windows.Forms.DialogResult]::Yes) {
    Update-Status 'Removal aborted.'
    return
  }
  Start-WinTunerSupersededRemoval -Apps @($app) -Mode Selected
})
$logoutButton.Add_Click({
  try {
    Disconnect-WtWinTuner -ErrorAction Stop
  } catch {
    Write-Log "Logout warning: $($_.Exception.Message)"
  }
  Disconnect-WinTunerGraph
  $script:isConnected = $false
  $script:currentUserUpn = ''
  $script:currentIdentityLabel = ''
  $script:currentAuthenticationMode = 'Interactive'
  $script:currentGraphTenantId = ''
  $script:currentClientId = ''
  Update-PackageActionState
  if ($loginInfoLabel) { $loginInfoLabel.Text = '' }
  if ([string]$script:settings.AuthenticationMode -eq 'Interactive' -and -not $script:settings.RememberMe -and -not $script:settings.ActiveTenantProfileId) {
    $usernameBox.Text = ''
  }
  Update-Status 'Logout success.'
  Set-ConnectedUIState -Connected $false
})
# ==================================================
# ==================================================
# Discovered Apps Handlers
# ==================================================

# Handler für das Filtern / Sortieren
function Update-DiscoveredListUI {
    $discoveredListBox.BeginUpdate()
    $discoveredListBox.Items.Clear()
    $script:discoveredVisible = [System.Collections.Generic.List[object]]::new()
    
    $searchText = $discoveredAppSearchBox.Text
    $pubText = $discoveredPublisherBox.Text
    $sortType = $discoveredSortBox.Text

    # Use a List for efficient collection building
    $newFiltered = [System.Collections.Generic.List[object]]::new()

    foreach ($item in $script:discoveredRaw) {
        $match = $true

        # 1. Filtern nach Textfeld (DisplayName oder Winget-Name)
        if (-not [string]::IsNullOrWhiteSpace($searchText)) {
            $escapedSearch = [regex]::Escape($searchText)
            # Wenn der Text weder im Anzeigenamen noch im Winget-Namen vorkommt, ist es kein Match
            if (($item.DisplayName -notmatch "(?i)$escapedSearch") -and ($item.WingetApp.Name -notmatch "(?i)$escapedSearch") -and ($item.WingetApp.PackageID -notmatch "(?i)$escapedSearch")) {
                $match = $false
            }
        }

        # 2. Filtern nach Publisher (Dropdown)
        if ($match -and -not [string]::IsNullOrWhiteSpace($pubText) -and $pubText -ne "<All Publishers>") {
            $escapedPub = [regex]::Escape($pubText)
            if ($item.Publisher -notmatch "(?i)$escapedPub") {
                $match = $false
            }
        }

        # Wenn die App beide Filter übersteht, zum neuen Array hinzufügen
        if ($match) {
            $newFiltered.Add($item)
        }
    }
    
    # 3. Sortieren
    if ($sortType -eq "Alphabetical") {
        $newFiltered = $newFiltered | Sort-Object DisplayName
    } else {
        $newFiltered = $newFiltered | Sort-Object DeviceCount -Descending
    }
    
    # 4. In die sichtbare ListBox einfügen
    if ($newFiltered) {
        foreach ($obj in $newFiltered) {
            $idx = $discoveredListBox.Items.Add($obj.DisplayText)
            [void]$script:discoveredVisible.Add($obj)
            # Stellt den Haken (Checked-Status) wieder her, falls er vorher gesetzt war
            $discoveredListBox.SetItemChecked($idx, $obj.Checked)
        }
    }
    $discoveredListBox.EndUpdate()
    Update-DiscoveryActionState
}

# Listener für das Suchfeld (Text-Eingabe) – debounced 200ms
$discoveredSearchDebounceTimer = New-Object System.Windows.Forms.Timer
$discoveredSearchDebounceTimer.Interval = 200
$discoveredSearchDebounceTimer.Add_Tick({
  $discoveredSearchDebounceTimer.Stop()
  Update-DiscoveredListUI
})

$discoveredAppSearchBox.Add_TextChanged({
  $discoveredSearchDebounceTimer.Stop()
  $discoveredSearchDebounceTimer.Start()
})

# Listener für das Publisher-Dropdown
$discoveredPublisherBox.Add_SelectedIndexChanged({ Update-DiscoveredListUI })

# Listener für das Sortierungs-Dropdown
$discoveredSortBox.Add_SelectedIndexChanged({ Update-DiscoveredListUI })

# Wenn ein Haken gesetzt/entfernt wird, Zustand im Array speichern (überlebt Filterung!)
$discoveredListBox.Add_ItemCheck({
    param($sender, $e)
    if ($e.Index -ge 0 -and $e.Index -lt $script:discoveredVisible.Count) {
        $obj = $script:discoveredVisible[$e.Index]
        $obj.Checked = ($e.NewValue -eq [System.Windows.Forms.CheckState]::Checked)
        Update-DiscoveryActionState
    }
})

$checkAllDiscoveredButton.Add_Click({
    foreach ($obj in $script:discoveredRaw) { $obj.Checked = $true }
    Update-DiscoveredListUI
    Update-Status "All discovered apps checked ($($script:discoveredRaw.Count) items)"
})

$uncheckAllDiscoveredButton.Add_Click({
    foreach ($obj in $script:discoveredRaw) { $obj.Checked = $false }
    Update-DiscoveredListUI
    Update-Status "All discovered apps unchecked"
})

$script:discoveryScanRunning = $false
$script:cancelDiscoveryScan = $false

$scanDiscoveredButton.Add_Click({
  if ($script:discoveryScanRunning) {
    Request-WinTunerDiscoveryScanCancellation
  } else {
    Start-WinTunerDiscoveryScan
  }
})

$deployDiscoveredButton.Add_Click({
  $checkedItems = @($script:discoveredRaw | Where-Object { $_.Checked })
  if ($checkedItems.Count -eq 0) {
    Update-Status 'No apps checked.'
    return
  }
  $rootFolder = [string]$script:settings.DefaultPackagePath
  if ([string]::IsNullOrWhiteSpace($rootFolder)) { $rootFolder = 'C:\Temp' }
  $rootFolder = Resolve-WinTunerPackageRootForOperation -Path $rootFolder -CreateIfMissing
  if ([string]::IsNullOrWhiteSpace($rootFolder)) { return }
  Start-WinTunerDiscoveryDeployment -Apps $checkedItems -RootPackageFolder $rootFolder
})
$exportDiscoveredCsvButton.Add_Click({
    if (-not $script:discoveredRaw -or $script:discoveredRaw.Count -eq 0) {
        Update-Status "No discovered Winget matches to export."
        return
    }

    $sfd = New-Object System.Windows.Forms.SaveFileDialog
    $sfd.Title = "Export Discovered Winget IDs"
    $sfd.Filter = "CSV files (*.csv)|*.csv|All files (*.*)|*.*"
    $sfd.FileName = ("Discovered_WingetIDs_{0}.csv" -f (Get-Date -Format "yyyyMMdd_HHmmss"))

    if ($sfd.ShowDialog() -ne [System.Windows.Forms.DialogResult]::OK) {
        Update-Status "CSV export canceled."
        return
    }

    try {
        $rows = @($script:discoveredRaw | Sort-Object DisplayName | ForEach-Object {
            [pscustomobject]@{
                DisplayName   = $_.DisplayName
                Publisher     = $_.Publisher
                DeviceCount   = $_.DeviceCount
                MatchScore    = [Math]::Round([double]$_.MatchScore)
                WingetName    = $_.WingetApp.Name
                WingetId      = $_.WingetApp.PackageID
                WingetVersion = $_.WingetApp.Version
            }
        })

        $rows | Export-Csv -Path $sfd.FileName -NoTypeInformation -Encoding utf8
        Write-Log "Exported discovered Winget IDs: $($rows.Count) row(s) -> $($sfd.FileName)"
        Update-Status "Export completed: $($rows.Count) row(s) saved to $($sfd.FileName)"
    } catch {
        Write-Log "Export discovered Winget IDs failed: $($_.Exception.Message)"
        Update-Status "CSV export failed: $($_.Exception.Message)"
    }
})
# Apply initial theme (Dark by default)
Set-GuiTheme -control $form -theme $script:currentTheme

# Safe logger for closing context
function Write-FileLog {
  param([string]$message)
  try { Write-Log $message } catch {}
}

# Re-entrancy protection for closing
$script:_closingInProgress = $false
$form.Add_FormClosing({
    param($sender, [System.Windows.Forms.FormClosingEventArgs]$e)
    
    # 1. Einstellungen speichern
    try { 
        if ($script:settings) { 
            if ($script:settings.RememberMe) { $script:settings.LastUser = $usernameBox.Text } 
            else { $script:settings.LastUser = "" }
            [void](Export-WinTunerSettings -Settings $script:settings -Path $script:settingsPath)
        } 
    } catch {}

    # 2. Wenn bereits geschlossen wird, ignorieren
    if ($script:_closingInProgress) { return }
    $script:_closingInProgress = $true

    # 3. Falls verbunden, regulär abmelden
    if ($script:isConnected) {
        try {
            $form.Enabled = $false
            if ($script:statusLabel) { 
                Update-Status "Closing... signing out from tenant"
                # Zwingt die UI, sich noch einmal schnell zu aktualisieren, bevor sie blockiert wird
            }
        } catch {}

        Write-FileLog 'Shutdown: starting tenant disconnect.'

        try {
            # Use Start-ThreadJob (PS 7+) so the WinTuner module is available in the same process
            $job = Start-ThreadJob { Disconnect-WtWinTuner }
            $null = Wait-Job $job -Timeout 5
            if ($job.State -ne 'Completed') {
                Write-FileLog 'Shutdown: disconnect timed out after 5s, closing anyway.'
            }
            Remove-Job $job -Force -ErrorAction SilentlyContinue
        } catch {
            Write-FileLog "FormClosing disconnect warning: $($_.Exception.Message)"
        }
        
        Write-FileLog 'Shutdown: disconnect finished. Closing form.'
        $script:isConnected = $false
    }
})

# ==================================================
# Globale Fehlererfassung (Crashes & unhandled Exceptions)
# ==================================================
try {
    # Fängt Abstürze ab, die direkt durch die Benutzeroberfläche (Klicks etc.) passieren
    [System.Windows.Forms.Application]::add_ThreadException({
        param($sender, $e)
        $ex = $e.Exception
        $errMsg = "FATAL UI ERROR: $($ex.Message)`n$($ex.StackTrace)"
        Write-FileLog $errMsg
    })
    
    # Fängt tieferliegende System- und PowerShell-Abstürze ab
    [System.AppDomain]::CurrentDomain.add_UnhandledException({
        param($sender, $e)
        $ex = $e.ExceptionObject
        $errMsg = "FATAL APP ERROR: $($ex.Message)`n$($ex.StackTrace)"
        Write-FileLog $errMsg
    })
} catch {
    # Ignoriere Fehler, falls die Event-Registrierung in älteren PS-Versionen zickt
}

# Async update check on startup so it doesn't block the UI
$form.Add_Shown({
  Invoke-AsyncUpdateCheck -StatusText "Checking for updates..." -OnComplete {
    param($updateResult)
    Invoke-UpdateCheckFeedback -UpdateResult $updateResult -Context 'Startup'
  }
})

# Tooltips for main buttons
$toolTip = New-Object System.Windows.Forms.ToolTip
$toolTip.AutoPopDelay = 5000
$toolTip.InitialDelay = 500
$toolTip.ReshowDelay  = 500
$toolTip.ShowAlways   = $true

$toolTip.SetToolTip($searchButton,          "Search the WinGet repository without blocking the window")
$toolTip.SetToolTip($versionsButton,        "Load and select a specific version without blocking the window")
$toolTip.SetToolTip($browseButton,          "Choose the local folder to store package files")
if ($createButton)          { $toolTip.SetToolTip($createButton,          "Create the .wtpackage file locally") }
if ($uploadButton)          { $toolTip.SetToolTip($uploadButton,          "Upload and deploy the package to Microsoft Intune without blocking the window") }
if ($updateSearchButton)    { $toolTip.SetToolTip($updateSearchButton,    "Scan Intune Win32 apps for WinGet updates; click again to cancel an active scan") }
if ($updateAllButton)       { $toolTip.SetToolTip($updateAllButton,       "Update all available apps in the background") }
if ($updateSelectedButton)  { $toolTip.SetToolTip($updateSelectedButton,  "Update only the checked apps in the background") }
if ($scanDiscoveredButton)  { $toolTip.SetToolTip($scanDiscoveredButton,  "Scan Intune Discovered Apps and match them to WinGet packages") }
if ($logoutButton)          { $toolTip.SetToolTip($logoutButton,          "Disconnect from the current Microsoft 365 tenant") }
if ($themeToggleButton)     { $toolTip.SetToolTip($themeToggleButton,     "Switch between Dark Mode and Light Mode") }
if ($clearHistoryButton)    { $toolTip.SetToolTip($clearHistoryButton,    "Clears the list of saved M365 login names") }

# Header / Login area
if ($loginButton)           { $toolTip.SetToolTip($loginButton,           "Sign in to your Microsoft 365 tenant") }
if ($rememberCheckBox)      { $toolTip.SetToolTip($rememberCheckBox,      "Save your username so it is pre-filled on the next launch") }
if ($forceFreshDiscoveryCheckBox) { $toolTip.SetToolTip($forceFreshDiscoveryCheckBox, "Bypass the detected-app cache for the next Discovery scan") }

# tabUpdate
if ($checkAllButton)        { $toolTip.SetToolTip($checkAllButton,        "Check all apps in the update list") }
if ($uncheckAllButton)      { $toolTip.SetToolTip($uncheckAllButton,      "Uncheck all apps in the update list") }
if ($supersededSearchButton){ $toolTip.SetToolTip($supersededSearchButton,"Search for outdated (superseded) app versions in Intune without blocking the window") }
if ($deleteSelectedAppButton){ $toolTip.SetToolTip($deleteSelectedAppButton, "Delete the app currently selected in the dropdown from Intune") }
if ($removeOldAppsButton)   { $toolTip.SetToolTip($removeOldAppsButton,   "Delete all superseded app versions from Intune at once") }

# tabDiscovered
if ($deployDiscoveredButton){ $toolTip.SetToolTip($deployDiscoveredButton,"Deploy the checked discovered apps to Microsoft Intune") }
if ($exportDiscoveredCsvButton){ $toolTip.SetToolTip($exportDiscoveredCsvButton,"Export discovered apps with Winget IDs to a CSV file") }
if ($checkAllDiscoveredButton)  { $toolTip.SetToolTip($checkAllDiscoveredButton,   "Check all apps in the discovered apps list") }
if ($uncheckAllDiscoveredButton){ $toolTip.SetToolTip($uncheckAllDiscoveredButton, "Uncheck all apps in the discovered apps list") }

# tabSettings
if ($browsePathButton)         { $toolTip.SetToolTip($browsePathButton,         "Open a folder browser to choose the default package folder") }
if ($autoCheckUpdatesCheckbox) { $toolTip.SetToolTip($autoCheckUpdatesCheckbox, "Automatically scan for app updates each time you log in") }
if ($rememberMeCheckbox)       { $toolTip.SetToolTip($rememberMeCheckbox,       "Save your username so it is pre-filled on the next launch") }
if ($saveSettingsButton)       { $toolTip.SetToolTip($saveSettingsButton,       "Save all settings to disk") }
if ($clearCacheButton)         { $toolTip.SetToolTip($clearCacheButton,         "Clear WinGet version cache, Discovery search cache, and Graph detected-apps cache") }
if ($checkUpdateButton)        { $toolTip.SetToolTip($checkUpdateButton,        "Check GitHub for a newer version of WinTuner GUI") }
if ($graphPermissionsButton)  { $toolTip.SetToolTip($graphPermissionsButton,  "Show the Microsoft Graph permissions required for interactive and app-only authentication") }
if ($authenticationSettingsButton) { $toolTip.SetToolTip($authenticationSettingsButton, "Configure interactive or app-only Entra authentication and optional DPAPI-protected secret storage") }

# Run the form mit finalem Sicherheitsnetz
try {
    [System.Windows.Forms.Application]::Run($form)
} catch {
    # Fängt ab, falls das Skript als Ganzes unerwartet beendet wird
    Write-FileLog "FATAL SCRIPT CRASH: $($_.Exception.Message)`n$($_.ScriptStackTrace)"
} finally {
    $activeScan = $script:updateScanContext
    if ($activeScan) {
        try {
            [System.IO.File]::WriteAllText(
                $activeScan.CancelPath,
                (Get-Date).ToString('O'),
                [System.Text.UTF8Encoding]::new($false)
            )
        } catch {}
        try { $activeScan.Timer.Stop() } catch {}
        try { $activeScan.PowerShell.Stop() } catch {}
        try { $activeScan.PowerShell.Dispose() } catch {}
        try { $activeScan.Timer.Dispose() } catch {}
        Remove-Item -LiteralPath $activeScan.ProgressPath, $activeScan.CancelPath -Force -ErrorAction SilentlyContinue
        $script:updateScanContext = $null
    }

    $activeUpdateDeployment = $script:updateDeploymentContext
    if ($activeUpdateDeployment) {
        try { $activeUpdateDeployment.Timer.Stop() } catch {}
        try { $activeUpdateDeployment.PowerShell.Stop() } catch {}
        try { $activeUpdateDeployment.PowerShell.Dispose() } catch {}
        try { $activeUpdateDeployment.Timer.Dispose() } catch {}
        Remove-Item -LiteralPath $activeUpdateDeployment.ProgressPath -Force -ErrorAction SilentlyContinue
        $script:updateDeploymentContext = $null
    }
    $activeSupersededSearch = $script:supersededSearchContext
    if ($activeSupersededSearch) {
        try { $activeSupersededSearch.Timer.Stop() } catch {}
        try { $activeSupersededSearch.PowerShell.Stop() } catch {}
        try { $activeSupersededSearch.PowerShell.Dispose() } catch {}
        try { $activeSupersededSearch.Timer.Dispose() } catch {}
        $script:supersededSearchContext = $null
    }

    $activeSupersededRemoval = $script:supersededRemovalContext
    if ($activeSupersededRemoval) {
        try { $activeSupersededRemoval.Timer.Stop() } catch {}
        try { $activeSupersededRemoval.PowerShell.Stop() } catch {}
        try { $activeSupersededRemoval.PowerShell.Dispose() } catch {}
        try { $activeSupersededRemoval.Timer.Dispose() } catch {}
        Remove-Item -LiteralPath $activeSupersededRemoval.ProgressPath -Force -ErrorAction SilentlyContinue
        $script:supersededRemovalContext = $null
    }

    $activeDiscoveryScan = $script:discoveryScanContext
    if ($activeDiscoveryScan) {
        try { [System.IO.File]::WriteAllText($activeDiscoveryScan.CancelPath, (Get-Date).ToString('O'), [System.Text.UTF8Encoding]::new($false)) } catch {}
        try { $activeDiscoveryScan.Timer.Stop() } catch {}
        try { $activeDiscoveryScan.PowerShell.Stop() } catch {}
        try { $activeDiscoveryScan.PowerShell.Dispose() } catch {}
        try { $activeDiscoveryScan.Timer.Dispose() } catch {}
        Remove-Item -LiteralPath $activeDiscoveryScan.ProgressPath, $activeDiscoveryScan.CancelPath -Force -ErrorAction SilentlyContinue
        $script:discoveryScanContext = $null
    }

    $activeDiscoveryDeployment = $script:discoveryDeploymentContext
    if ($activeDiscoveryDeployment) {
        try { $activeDiscoveryDeployment.Timer.Stop() } catch {}
        try { $activeDiscoveryDeployment.PowerShell.Stop() } catch {}
        try { $activeDiscoveryDeployment.PowerShell.Dispose() } catch {}
        try { $activeDiscoveryDeployment.Timer.Dispose() } catch {}
        Remove-Item -LiteralPath $activeDiscoveryDeployment.ProgressPath -Force -ErrorAction SilentlyContinue
        $script:discoveryDeploymentContext = $null
    }

    $activeLoginVerification = $script:loginVerificationContext
    if ($activeLoginVerification) {
        try { $activeLoginVerification.Timer.Stop() } catch {}
        try { $activeLoginVerification.PowerShell.Stop() } catch {}
        try { $activeLoginVerification.PowerShell.Dispose() } catch {}
        try { $activeLoginVerification.Timer.Dispose() } catch {}
        $script:loginVerificationContext = $null
    }

    $activePackageSearch = $script:packageSearchContext
    if ($activePackageSearch) {
        try { $activePackageSearch.Timer.Stop() } catch {}
        try { $activePackageSearch.PowerShell.Stop() } catch {}
        try { $activePackageSearch.PowerShell.Dispose() } catch {}
        try { $activePackageSearch.Timer.Dispose() } catch {}
        $script:packageSearchContext = $null
    }

    $activeVersionLookup = $script:versionLookupContext
    if ($activeVersionLookup) {
        try { $activeVersionLookup.Timer.Stop() } catch {}
        try { $activeVersionLookup.PowerShell.Stop() } catch {}
        try { $activeVersionLookup.PowerShell.Dispose() } catch {}
        try { $activeVersionLookup.Timer.Dispose() } catch {}
        $script:versionLookupContext = $null
    }

    $activePackageBuild = $script:packageBuildContext
    if ($activePackageBuild) {
        try { $activePackageBuild.Timer.Stop() } catch {}
        try { $activePackageBuild.PowerShell.Stop() } catch {}
        try { $activePackageBuild.PowerShell.Dispose() } catch {}
        try { $activePackageBuild.Timer.Dispose() } catch {}
        $script:packageBuildContext = $null
    }

    $activePackageUpload = $script:packageUploadContext
    if ($activePackageUpload) {
        try { $activePackageUpload.Timer.Stop() } catch {}
        try { $activePackageUpload.PowerShell.Stop() } catch {}
        try { $activePackageUpload.PowerShell.Dispose() } catch {}
        try { $activePackageUpload.Timer.Dispose() } catch {}
        $script:packageUploadContext = $null
    }
}
