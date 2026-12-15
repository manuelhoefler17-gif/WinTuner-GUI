Set-StrictMode -Version Latest
Import-Module (Join-Path $PSScriptRoot 'WinTuner.Core.psm1') -ErrorAction Stop
Import-Module (Join-Path $PSScriptRoot 'WinTuner.PackageBuild.psm1') -ErrorAction Stop
Import-Module (Join-Path $PSScriptRoot 'WinTuner.PackageUpload.psm1') -Force -ErrorAction Stop
Import-Module (Join-Path $PSScriptRoot 'WinTuner.Intune.psm1') -ErrorAction Stop

function Test-WinTunerListPackageId {
    param([string]$PackageId)
    return ($PackageId.Length -le 128 -and
        $PackageId -match '^[A-Za-z0-9][A-Za-z0-9_+-]*(?:\.[A-Za-z0-9][A-Za-z0-9_+-]*)+$' -and
        $PackageId -notmatch '^(CON|PRN|AUX|NUL|COM[1-9]|LPT[1-9])\.')
}

function Test-WinTunerListSearchName {
    param([string]$Name)
    return ($Name.Length -ge 2 -and $Name.Length -le 120 -and
        $Name -match '^[\p{L}\p{N}][\p{L}\p{N} +_()-]*$')
}
function Import-WinTunerPackageList {
    [CmdletBinding()]
    param([Parameter(Mandatory)][string]$Path)

    $file = Get-Item -LiteralPath $Path -ErrorAction Stop
    if ($file.PSIsContainer -or $file.Length -gt 1MB) { throw 'Choose a TXT or CSV file up to 1 MB.' }
    $content = [IO.File]::ReadAllText($file.FullName)
    switch ($file.Extension.ToLowerInvariant()) {
        '.txt' { $values = @($content -split '\r?\n' | Where-Object { $_.Trim() -and -not $_.Trim().StartsWith('#') }) }
        '.csv' {
            $firstLine = ($content -split '\r?\n')[0]
            $delimiter = if ($firstLine.Contains(';')) { ';' } else { ',' }
            $rows = @($content | ConvertFrom-Csv -Delimiter $delimiter -ErrorAction Stop)
            if (-not $rows.Count -or 'PackageId' -notin $rows[0].PSObject.Properties.Name) {
                throw 'CSV files require a PackageId column.'
            }
            $values = @($rows | ForEach-Object { [string]$_.PackageId })
        }
        default { throw 'Supported formats are TXT (one ID per line) and CSV (PackageId column).' }
    }
    if (-not $values.Count -or $values.Count -gt 500) { throw 'Import between 1 and 500 package IDs.' }
    $ids = [Collections.Generic.List[string]]::new()
    $seen = [Collections.Generic.HashSet[string]]::new([StringComparer]::OrdinalIgnoreCase)
    foreach ($value in $values) {
        $id = $value.Trim()
        if (-not (Test-WinTunerListPackageId $id) -and -not (Test-WinTunerListSearchName $id)) { throw "Invalid PackageId or app name '$id'. Use an ID such as 7zip.7zip or a name such as FileZilla." }
        if ($seen.Add($id)) { $ids.Add($id) }
    }
    [pscustomobject]@{ PackageIds=$ids.ToArray(); DuplicateCount=$values.Count-$ids.Count }
}

function Test-WinTunerListVersion {
    param([string]$Version)
    return ($Version -match '^[A-Za-z0-9](?:[A-Za-z0-9.+_-]{0,126}[A-Za-z0-9+_-])?$' -and
        $Version -notmatch '^(CON|PRN|AUX|NUL|COM[1-9]|LPT[1-9])(?:\.|$)')
}

function Resolve-WinTunerListPackage {
    param([string]$PackageId)
    $matches = @(Search-WtWinGetPackage -SearchQuery $PackageId -ErrorAction Stop |
        Where-Object { [string]$_.PackageID -ieq $PackageId })
    if ($matches.Count -ne 1) { throw 'The exact package ID was not uniquely resolved.' }
    $package = $matches[0]
    if (-not (Test-WinTunerListVersion ([string]$package.Version))) {
        throw 'No safe target version was returned.'
    }
    [pscustomobject]@{ PackageId=[string]$package.PackageID; Name=[string]$package.Name; Version=[string]$package.Version; Status='Ready'; Message='' }
}

function Find-WinTunerPackageListCandidates {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)][ValidateLength(2,120)][string]$Query,
        [Parameter(Mandatory)][string]$RootPackageFolder
    )
    $root = Test-WinTunerPackageRoot -RootPackageFolder $RootPackageFolder
    if (-not $root.IsValid) { throw $root.Reason }
    $results = @(Search-WtWinGetPackage -SearchQuery $Query.Trim() -ErrorAction Stop)
    $seen = [Collections.Generic.HashSet[string]]::new([StringComparer]::OrdinalIgnoreCase)
    $items = [Collections.Generic.List[object]]::new()
    foreach ($package in $results) {
        $id = [string]$package.PackageID
        $version = [string]$package.Version
        if (-not (Test-WinTunerListPackageId $id) -or -not (Test-WinTunerListVersion $version)) { continue }
        if ($seen.Add($id)) {
            $items.Add([pscustomobject]@{
                PackageId = $id
                Name = [string]$package.Name
                Version = $version
                Status = 'Ready'
                Message = ''
            })
        }
        if ($items.Count -eq 100) { break }
    }
    [pscustomobject]@{
        RootPackageFolder = $root.FullPath
        Upload = $false
        TenantId = ''
        Items = $items.ToArray()
        CanStart = $items.Count -gt 0
    }
}

function Merge-WinTunerPackageListPlan {
    [CmdletBinding()]
    param([AllowNull()]$Plan, [Parameter(Mandatory)]$AdditionalPlan)
    if ($Plan -and [string]$Plan.RootPackageFolder -ine [string]$AdditionalPlan.RootPackageFolder) {
        throw 'Search results use a different package folder. Load a new list.'
    }
    $seen = [Collections.Generic.HashSet[string]]::new([StringComparer]::OrdinalIgnoreCase)
    $items = [Collections.Generic.List[object]]::new()
    $existing = if ($Plan) { @($Plan.Items) } else { @() }
    foreach ($item in @($existing) + @($AdditionalPlan.Items)) {
        if ($seen.Add([string]$item.PackageId)) { $items.Add($item) }
    }
    if ($items.Count -gt 500) { throw 'The combined list would exceed 500 apps. Use a more specific search.' }
    [pscustomobject]@{
        RootPackageFolder = $AdditionalPlan.RootPackageFolder
        Upload = $false
        TenantId = ''
        Items = $items.ToArray()
        CanStart = @($items | Where-Object Status -eq 'Ready').Count -gt 0
    }
}

function Select-WinTunerPackageListPlan {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)]$Plan,
        [Parameter(Mandatory)][AllowEmptyCollection()][string[]]$PackageIds,
        [switch]$Upload,
        [string]$TenantId = ''
    )
    if (-not $PackageIds.Count) { throw 'Check at least one resolved app before starting.' }
    $items = [Collections.Generic.List[object]]::new()
    $seen = [Collections.Generic.HashSet[string]]::new([StringComparer]::OrdinalIgnoreCase)
    foreach ($id in $PackageIds) {
        $source = @($Plan.Items | Where-Object { $_.PackageId -ieq $id -and $_.Status -eq 'Ready' })
        if ($source.Count -ne 1 -or -not $seen.Add($id)) { throw 'A selected app is unresolved or duplicated. Review the list.' }
        $items.Add(($source[0] | Select-Object PackageId,Name,Version,Status,Message))
    }
    if ($Upload -and ([string]::IsNullOrWhiteSpace($TenantId) -or [guid]$TenantId -eq [guid]::Empty)) {
        throw 'Sign in to a verified tenant before uploading.'
    }
    [pscustomobject]@{
        RootPackageFolder = $Plan.RootPackageFolder
        Upload = [bool]$Upload
        TenantId = $TenantId
        Items = $items.ToArray()
        CanStart = $true
    }
}

function New-WinTunerPackageListPlan {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)][string[]]$PackageIds,
        [Parameter(Mandatory)][string]$RootPackageFolder,
        [switch]$Upload,
        [string]$TenantId = '',
        [string]$CancelPath = ''
    )
    $root = Test-WinTunerPackageRoot -RootPackageFolder $RootPackageFolder
    if (-not $root.IsValid) { throw $root.Reason }
    if ($Upload -and ([string]::IsNullOrWhiteSpace($TenantId) -or [guid]$TenantId -eq [guid]::Empty)) { throw 'Sign in to a verified tenant before preparing an upload.' }
    if (-not $PackageIds.Count -or $PackageIds.Count -gt 500) { throw 'Import between 1 and 500 package IDs.' }
    $items = [Collections.Generic.List[object]]::new()
    foreach ($id in $PackageIds) {
        if ($CancelPath -and (Test-Path -LiteralPath $CancelPath)) { throw [OperationCanceledException]::new('List preparation canceled.') }
        if (-not (Test-WinTunerListPackageId $id)) {
            if (-not (Test-WinTunerListSearchName $id)) { throw 'The list contains an invalid package ID or app name.' }
            try {
                $candidates = Find-WinTunerPackageListCandidates -Query $id -RootPackageFolder $root.FullPath
                if (-not @($candidates.Items).Count) { throw 'No matches.' }
                foreach ($candidate in $candidates.Items) {
                    $candidate | Add-Member -NotePropertyName RequiresSelection -NotePropertyValue $true
                    $candidate.Message = "Search match for '$id': check the desired package."
                    $items.Add($candidate)
                }
            } catch {
                $items.Add([pscustomobject]@{PackageId=$id;Name=$id;Version='';Status='Unresolved';Message='No search results could be loaded. Refine the name or retry the app search.'})
            }
            continue
        }
        try { $items.Add((Resolve-WinTunerListPackage -PackageId $id)) }
        catch { $items.Add([pscustomobject]@{PackageId=$id;Name='';Version='';Status='Unresolved';Message='Exact ID or version could not be resolved. Check the ID and source availability.'}) }
    }
    $unique = [Collections.Generic.HashSet[string]]::new([StringComparer]::OrdinalIgnoreCase)
    $resolvedItems = @($items | Where-Object { $unique.Add([string]$_.PackageId) })
    if ($resolvedItems.Count -gt 500) { throw 'Search matches exceed 500 apps. Use a smaller list or more specific names.' }
    [pscustomobject]@{
        RootPackageFolder=$root.FullPath; Upload=[bool]$Upload; TenantId=$TenantId
        Items=$resolvedItems; CanStart=(@($resolvedItems | Where-Object { $_.Status -ne 'Ready' -or ($_.PSObject.Properties['RequiresSelection'] -and $_.RequiresSelection) }).Count -eq 0)
    }
}

function Assert-WinTunerListTenant {
    param([string]$TenantId)
    $context = Get-WinTunerGraphContext
    if (-not $context -or [string]$context.TenantId -ine $TenantId) { throw 'The verified tenant changed. Close the list and sign in again.' }
}

function Invoke-WinTunerPackageListItem {
    param($Item, [string]$Root, [bool]$Upload, [string]$TenantId, [string]$CancelPath)
    $stage = 'PackageBuildFailed'
    $reused = $false
    try {
        if ($Upload) { Assert-WinTunerListTenant $TenantId }
        $validation = Test-WinTunerPackageArtifact -RootPackageFolder $Root -PackageId $Item.PackageId -Version $Item.Version
        if ($validation.IsValid) {
            $reused = $true
        } else {
            $build = Invoke-WinTunerPackageBuild -PackageId $Item.PackageId -PackageFolder $Root -DesiredVersion $Item.Version -LatestVersion $Item.Version -Mode RetrySame
            if (-not $build -or -not $build.Succeeded) {
                if ($build -and $build.ErrorMessage -match 'Hash mismatch') {
                    throw 'Installer integrity check failed (SHA256 mismatch).'
                }
                throw 'Package creation failed. Check source/installer availability before retrying.'
            }
            if ($build.EffectiveVersion -and [string]$build.EffectiveVersion -cne [string]$Item.Version) {
                throw 'The built version differs from the reviewed target version.'
            }
            $validation = Test-WinTunerPackageArtifact -RootPackageFolder $Root -PackageId $Item.PackageId -Version $Item.Version
            if (-not $validation.IsValid) { throw "Exact package validation failed: $($validation.Reason)" }
        }
        if ($Upload) {
            $stage = 'UploadFailed'
            if ($CancelPath -and (Test-Path -LiteralPath $CancelPath)) {
                throw 'Upload canceled before deployment. The validated local package was retained.'
            }
            Assert-WinTunerListTenant $TenantId
            $result = Invoke-WinTunerPackageUpload -PackageId $Item.PackageId -Version $Item.Version -RootPackageFolder $Root
            if (-not $result.Succeeded) {
                $reason = $result.PSObject.Properties['ReasonCode']
                if ($reason -and [string]$reason.Value -match '^[A-Za-z][A-Za-z0-9]{0,63}$') { $stage = [string]$reason.Value }
                $diagnostic = "Upload failed at stage $stage."
                $type = $result.PSObject.Properties['ErrorType']
                if ($type -and [string]$type.Value -match '^(System|Microsoft)\.[A-Za-z0-9_.+`]+$') { $diagnostic += " Error type: $($type.Value)." }
                $http = $result.PSObject.Properties['StatusCode']
                $code = 0
                if ($http -and [int]::TryParse([string]$http.Value,[ref]$code) -and $code -ge 100 -and $code -le 599) { $diagnostic += " HTTP $code." }
                throw $diagnostic
            }
        }
        [pscustomobject]@{PackageId=$Item.PackageId;Name=$Item.Name;Version=$Item.Version;Status=$(if($Upload){'Uploaded'}else{'Packaged'});Message=$(if($reused){'Reused a validated local package.'}else{'Package built and validated.'});Succeeded=$true}
    } catch {
        [pscustomobject]@{PackageId=$Item.PackageId;Name=$Item.Name;Version=$Item.Version;Status=$stage;Message=$_.Exception.Message;Succeeded=$false}
    }
}

function Invoke-WinTunerPackageList {
    [CmdletBinding()]
    param([Parameter(Mandatory)]$Plan, [string]$CancelPath = '', [string]$ProgressPath = '')

    $root = Test-WinTunerPackageRoot -RootPackageFolder $Plan.RootPackageFolder
    if (-not $root.IsValid) { throw $root.Reason }
    $items = @($Plan.Items)
    if (-not $Plan.CanStart -or -not $items.Count -or $items.Count -gt 500) { throw 'Review a fully resolved package list before starting.' }
    $seen = [Collections.Generic.HashSet[string]]::new([StringComparer]::OrdinalIgnoreCase)
    foreach ($item in $items) {
        if ($item.Status -ne 'Ready' -or -not (Test-WinTunerListPackageId $item.PackageId) -or
            -not (Test-WinTunerListVersion $item.Version) -or -not $seen.Add($item.PackageId)) {
            throw 'The reviewed list contains invalid or duplicate entries.'
        }
    }
    if ($Plan.Upload) {
        if ([guid]$Plan.TenantId -eq [guid]::Empty) { throw 'A verified tenant is required.' }
        Assert-WinTunerListTenant $Plan.TenantId
    }
    $results = [Collections.Generic.List[object]]::new()
    foreach ($item in $items) {
        if ($CancelPath -and (Test-Path -LiteralPath $CancelPath)) { break }
        $result = Invoke-WinTunerPackageListItem -Item $item -Root $root.FullPath -Upload $Plan.Upload -TenantId $Plan.TenantId -CancelPath $CancelPath
        $results.Add($result)
        if ($ProgressPath) {
            $temporary = "$ProgressPath.$([guid]::NewGuid().ToString('N')).tmp"
            try {
                [IO.File]::WriteAllText($temporary, ($results.ToArray() | ConvertTo-Json -Depth 5 -Compress), [Text.UTF8Encoding]::new($false))
                Move-Item -LiteralPath $temporary -Destination $ProgressPath -Force -ErrorAction Stop
            } catch {
                # The final result still reports completed uploads if interim progress cannot be written.
            } finally { Remove-Item -LiteralPath $temporary -Force -ErrorAction SilentlyContinue }
        }
    }
    [pscustomobject]@{Results=$results.ToArray();SuccessCount=@($results | Where-Object Succeeded).Count;FailureCount=@($results | Where-Object {-not $_.Succeeded}).Count;UnprocessedCount=$items.Count-$results.Count}
}

Export-ModuleMember -Function Import-WinTunerPackageList,New-WinTunerPackageListPlan,Find-WinTunerPackageListCandidates,Merge-WinTunerPackageListPlan,Select-WinTunerPackageListPlan,Invoke-WinTunerPackageList
