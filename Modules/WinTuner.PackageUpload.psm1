Set-StrictMode -Version Latest
Import-Module (Join-Path $PSScriptRoot 'WinTuner.Core.psm1') -ErrorAction Stop

function Test-WinTunerUploadArtifact {
    param($Root, $Id, $Version)
    Test-WinTunerPackageArtifact -RootPackageFolder $Root -PackageId $Id -Version $Version
}

function Publish-WinTunerUploadPackage {
    param($Id, $Version, $Root)
    Deploy-WtWin32App -PackageId $Id -Version $Version -RootPackageFolder $Root -ErrorAction Stop
}

function New-WinTunerPackageUploadResult {
    param(
        [bool]$Succeeded,
        [AllowNull()][string]$ErrorMessage,
        [AllowNull()][string]$ReasonCode,
        [AllowNull()][string]$IntuneWinPath,
        [string]$ErrorType = '',
        [int]$StatusCode = 0
    )

    [pscustomobject]@{
        Succeeded     = $Succeeded
        ErrorMessage  = $ErrorMessage
        ReasonCode    = $ReasonCode
        IntuneWinPath = $IntuneWinPath
        ErrorType     = $ErrorType
        StatusCode    = $StatusCode
    }
}

function New-WinTunerPackageUploadFailure {
    param(
        [Management.Automation.ErrorRecord]$Failure,
        [string]$ReasonCode,
        [string]$IntuneWinPath = ''
    )
    $status = 0
    $exception = $Failure.Exception
    while ($exception) {
        $statusProperty = $exception.PSObject.Properties['StatusCode']
        if ($statusProperty -and $statusProperty.Value) { $status = [int]$statusProperty.Value }
        $responseProperty = $exception.PSObject.Properties['Response']
        if ($responseProperty -and $responseProperty.Value) {
            $responseStatus = $responseProperty.Value.PSObject.Properties['StatusCode']
            if ($responseStatus -and $responseStatus.Value) { $status = [int]$responseStatus.Value }
        }
        if ($status -gt 0) { break }
        $exception = $exception.InnerException
    }
    New-WinTunerPackageUploadResult -Succeeded $false -ErrorMessage $Failure.Exception.Message `
        -ReasonCode $ReasonCode -IntuneWinPath $IntuneWinPath `
        -ErrorType $Failure.Exception.GetType().FullName -StatusCode $status
}

function Invoke-WinTunerPackageUpload {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)][ValidateNotNullOrEmpty()][string]$PackageId,
        [Parameter(Mandatory)][ValidateNotNullOrEmpty()][string]$Version,
        [Parameter(Mandatory)][ValidateNotNullOrEmpty()][string]$RootPackageFolder
    )

    try {
        $validation = Test-WinTunerUploadArtifact $RootPackageFolder $PackageId $Version
    }
    catch {
        return New-WinTunerPackageUploadFailure -Failure $_ -ReasonCode 'ValidationError'
    }

    if (-not $validation -or -not [bool]$validation.IsValid) {
        $reason = if ($validation -and -not [string]::IsNullOrWhiteSpace([string]$validation.Reason)) {
            [string]$validation.Reason
        }
        else {
            'Package artifact validation failed.'
        }
        $reasonCode = if ($validation -and -not [string]::IsNullOrWhiteSpace([string]$validation.ReasonCode)) {
            [string]$validation.ReasonCode
        }
        else {
            'InvalidArtifact'
        }

        return New-WinTunerPackageUploadResult `
            -Succeeded $false `
            -ErrorMessage $reason `
            -ReasonCode $reasonCode
    }

    try {
        $null = Publish-WinTunerUploadPackage $PackageId $Version $RootPackageFolder
    }
    catch {
        return New-WinTunerPackageUploadFailure -Failure $_ -ReasonCode 'DeploymentFailed' `
            -IntuneWinPath ([string]$validation.IntuneWinPath)
    }

    return New-WinTunerPackageUploadResult `
        -Succeeded $true `
        -ReasonCode 'Uploaded' `
        -IntuneWinPath ([string]$validation.IntuneWinPath)
}

Export-ModuleMember -Function Invoke-WinTunerPackageUpload
