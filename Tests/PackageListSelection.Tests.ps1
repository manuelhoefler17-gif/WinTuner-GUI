BeforeAll {
    Import-Module (Join-Path $PSScriptRoot '..\Modules\WinTuner.PackageList.psm1') -Force
}

Describe 'Package list search and selection' {
    BeforeEach {
        $script:sourcePlan=[pscustomobject]@{
            RootPackageFolder=$TestDrive; Upload=$false; TenantId=''; CanStart=$false
            Items=@(
                [pscustomobject]@{PackageId='Vendor.First';Name='First';Version='2.0';Status='Ready';Message=''},
                [pscustomobject]@{PackageId='Vendor.Second';Name='Second';Version='3.0';Status='Ready';Message=''},
                [pscustomobject]@{PackageId='Vendor.Unknown';Name='Unknown';Version='';Status='Unresolved';Message='Missing'}
            )
        }
    }

    It 'creates a plan containing only checked, resolved apps' {
        $selected=Select-WinTunerPackageListPlan -Plan $script:sourcePlan -PackageIds @('Vendor.Second')
        $selected.CanStart|Should -BeTrue
        $selected.Items|Should -HaveCount 1
        $selected.Items[0].PackageId|Should -Be 'Vendor.Second'
        $selected.Items[0].Version|Should -Be '3.0'
        $script:sourcePlan.Items|Should -HaveCount 3
    }

    It 'switches operation modes without altering the source list or reviewed versions' {
        $upload=Select-WinTunerPackageListPlan -Plan $script:sourcePlan -PackageIds @('Vendor.Second') -Upload -TenantId 'aaaaaaaa-aaaa-aaaa-aaaa-aaaaaaaaaaaa'
        $local=Select-WinTunerPackageListPlan -Plan $script:sourcePlan -PackageIds @('Vendor.Second')
        $upload.Upload|Should -BeTrue
        $local.Upload|Should -BeFalse
        $script:sourcePlan.Upload|Should -BeFalse
        $script:sourcePlan.Items.Version|Should -Be @('2.0','3.0','')
        $upload.Items[0].Version='changed-in-copy'
        $script:sourcePlan.Items[1].Version|Should -Be '3.0'
    }

    It 'blocks empty, unresolved and duplicate selections' {
        {Select-WinTunerPackageListPlan -Plan $script:sourcePlan -PackageIds @()}|Should -Throw '*Check at least one*'
        {Select-WinTunerPackageListPlan -Plan $script:sourcePlan -PackageIds @('Vendor.Unknown')}|Should -Throw '*unresolved*'
        {Select-WinTunerPackageListPlan -Plan $script:sourcePlan -PackageIds @('Vendor.First','vendor.first')}|Should -Throw '*duplicated*'
    }

    It 'merges search results while retaining existing reviewed versions and order' {
        $additional=[pscustomobject]@{RootPackageFolder=$TestDrive;Items=@(
            [pscustomobject]@{PackageId='Vendor.First';Name='Changed name';Version='9.0';Status='Ready';Message=''},
            [pscustomobject]@{PackageId='Vendor.Third';Name='Third';Version='4.0';Status='Ready';Message=''}
        )}
        $merged=Merge-WinTunerPackageListPlan -Plan $script:sourcePlan -AdditionalPlan $additional
        $merged.Items.PackageId|Should -Be @('Vendor.First','Vendor.Second','Vendor.Unknown','Vendor.Third')
        $merged.Items[0].Version|Should -Be '2.0'
        $script:sourcePlan.Items|Should -HaveCount 3
    }

    It 'rejects search results from a different package folder' {
        $additional=[pscustomobject]@{RootPackageFolder='C:\Different';Items=@()}
        {Merge-WinTunerPackageListPlan -Plan $script:sourcePlan -AdditionalPlan $additional}|Should -Throw '*different package folder*'
    }

    It 'starts an empty list from search results' {
        $merged=Merge-WinTunerPackageListPlan -Plan $null -AdditionalPlan $script:sourcePlan
        $merged.Items|Should -HaveCount 3
        $merged.Items[0].PackageId|Should -Be 'Vendor.First'
    }

    It 'resolves name searches without selecting ambiguous matches or executing package operations' {
        & (Get-Module WinTuner.PackageList) {
            function script:Search-WtWinGetPackage {param($SearchQuery)}
        }
        Mock Search-WtWinGetPackage -ModuleName WinTuner.PackageList {
            @(
                [pscustomobject]@{PackageId='Microsoft.SQLServer.OLEDBDriver.18';Name='OLE DB Driver 18';Version='18.7.6.0'},
                [pscustomobject]@{PackageId='Microsoft.SQLServer.OLEDBDriver.19';Name='OLE DB Driver 19';Version='19.4.3.0'},
                [pscustomobject]@{PackageId='Microsoft.SQLServer.OLEDBDriver.19';Name='Duplicate';Version='19.4.3.0'},
                [pscustomobject]@{PackageId='../Invalid';Name='Unsafe';Version='1.0'}
            )
        }
        Mock Invoke-WinTunerPackageBuild -ModuleName WinTuner.PackageList {throw 'Must not build'}
        $result=Find-WinTunerPackageListCandidates -Query 'OLE DB' -RootPackageFolder $TestDrive
        $result.Items.PackageId|Should -Be @('Microsoft.SQLServer.OLEDBDriver.18','Microsoft.SQLServer.OLEDBDriver.19')
        Should -Invoke Search-WtWinGetPackage -ModuleName WinTuner.PackageList -Times 1 -Exactly -ParameterFilter {$SearchQuery -eq 'OLE DB'}
        Should -Invoke Invoke-WinTunerPackageBuild -ModuleName WinTuner.PackageList -Times 0
    }
}

Describe 'Imported app names' {
    BeforeEach {
        Mock Find-WinTunerPackageListCandidates -ModuleName WinTuner.PackageList {
            [pscustomobject]@{Items=@(
                [pscustomobject]@{PackageId='FileZilla.Client';Name='FileZilla Client';Version='3.0';Status='Ready';Message=''},
                [pscustomobject]@{PackageId='FileZilla.Server';Name='FileZilla Server';Version='1.0';Status='Ready';Message=''}
            )}
        }
    }
    It 'imports FileZilla as a search term and offers exact packages for explicit selection' {
        $path=Join-Path $TestDrive 'names.txt'
        'FileZilla'|Set-Content -LiteralPath $path
        $import=Import-WinTunerPackageList -Path $path
        $plan=New-WinTunerPackageListPlan -PackageIds $import.PackageIds -RootPackageFolder $TestDrive
        $plan.Items.PackageId|Should -Be @('FileZilla.Client','FileZilla.Server')
        $plan.Items.RequiresSelection|Should -Be @($true,$true)
        $plan.CanStart|Should -BeFalse
        {Invoke-WinTunerPackageList -Plan $plan}|Should -Throw '*Review*'
        $selected=Select-WinTunerPackageListPlan -Plan $plan -PackageIds @('FileZilla.Client')
        $selected.Items.PackageId|Should -Be @('FileZilla.Client')
        $selected.CanStart|Should -BeTrue
        Should -Invoke Find-WinTunerPackageListCandidates -ModuleName WinTuner.PackageList -Exactly -Times 1 -ParameterFilter {$Query -eq 'FileZilla'}
    }
    It 'keeps unsuccessful name searches unresolved and unselectable' {
        Mock Find-WinTunerPackageListCandidates -ModuleName WinTuner.PackageList {[pscustomobject]@{Items=@()}}
        $plan=New-WinTunerPackageListPlan -PackageIds @('Missing App') -RootPackageFolder $TestDrive
        $plan.Items[0].Status|Should -Be 'Unresolved'
        {Select-WinTunerPackageListPlan -Plan $plan -PackageIds @('Missing App')}|Should -Throw '*unresolved*'
    }
    It 'merges overlapping imported-name results without duplicate package rows' {
        $plan=New-WinTunerPackageListPlan -PackageIds @('FileZilla','FileZilla Client') -RootPackageFolder $TestDrive
        $plan.Items|Should -HaveCount 2
    }
}
Describe 'Package list dialog state' {
    BeforeAll {
        Add-Type -AssemblyName System.Windows.Forms
        $tokens=$null; $errors=$null
        $ast=[Management.Automation.Language.Parser]::ParseFile((Join-Path $PSScriptRoot '..\WinTuner_GUI.ps1'),[ref]$tokens,[ref]$errors)
        $function=$ast.Find({param($n)$n -is [Management.Automation.Language.FunctionDefinitionAst] -and $n.Name -eq 'Show-WinTunerPackageList'},$true)
        $modeEvent=$function.Find({param($n)$n -is [Management.Automation.Language.InvokeMemberExpressionAst] -and $n.Expression.Extent.Text -eq '$mode' -and $n.Member.Value -eq 'Add_SelectedIndexChanged'},$true)
        $script:modeHandler=$modeEvent.Arguments[0].Find({param($n)$n -is [Management.Automation.Language.ScriptBlockExpressionAst]},$true).ScriptBlock.GetScriptBlock()
        $resultBlock=$function.Find({param($n)$n -is [Management.Automation.Language.AssignmentStatementAst] -and $n.Left.Extent.Text -eq '$applyResults'},$true)
        $script:resultHandler=$resultBlock.Right.Find({param($n)$n -is [Management.Automation.Language.ScriptBlockExpressionAst]},$true).ScriptBlock.GetScriptBlock()
        function Write-Log {param($Message)}
    }
    BeforeEach {
        $state=@{Plan=[pscustomobject]@{Items=@('first','second')};Logged=0}
        $grid=[System.Windows.Forms.DataGridView]::new()
        $grid.AllowUserToAddRows=$false
        $checkbox=[System.Windows.Forms.DataGridViewCheckBoxColumn]::new()
        $checkbox.Name='Selected'
        [void]$grid.Columns.Add($checkbox)
        foreach($name in 'PackageId','Status','Message'){[void]$grid.Columns.Add($name,$name)}
        [void]$grid.Rows.Add($true,'Vendor.First','Ready','')
        [void]$grid.Rows.Add($true,'Vendor.Second','Ready','')
        $status=[System.Windows.Forms.Label]::new()
        $mode=[System.Windows.Forms.ComboBox]::new()
        [void]$mode.Items.AddRange(@('Package only','Package and upload to Intune'))
        $refreshControls={}
    }
    AfterEach {$grid.Dispose();$status.Dispose();$mode.Dispose()}

    It 'preserves rows, preview and checkboxes when switching modes to <Index>' -ForEach @(@{Index=0},@{Index=1}) {
        $original=$state.Plan
        $mode.SelectedIndex=$Index
        & $script:modeHandler
        $state.Plan|Should -Be $original
        $grid.Rows.Count|Should -Be 2
        $grid.Rows[0].Cells['Selected'].Value|Should -BeTrue
        $grid.Rows[1].Cells['Selected'].Value|Should -BeTrue
    }

    It 'maps subset results by package ID and unchecks only successful rows' {
        $result=[pscustomobject]@{PackageId='Vendor.Second';Name='Second';Version='3.0';Succeeded=$true;Status='Uploaded';Message='done'}
        & $script:resultHandler @($result)
        $grid.Rows[0].Cells['Status'].Value|Should -Be 'Ready'
        $grid.Rows[0].Cells['Selected'].Value|Should -BeTrue
        $grid.Rows[1].Cells['Status'].Value|Should -Be 'Uploaded'
        $grid.Rows[1].Cells['Selected'].Value|Should -BeFalse
    }
}

Describe 'Separate package search results' {
    BeforeAll {
        Add-Type -AssemblyName System.Windows.Forms
        $tokens=$null; $errors=$null
        $ast=[Management.Automation.Language.Parser]::ParseFile((Join-Path $PSScriptRoot '..\WinTuner_GUI.ps1'),[ref]$tokens,[ref]$errors)
        $function=$ast.Find({param($n)$n -is [Management.Automation.Language.FunctionDefinitionAst] -and $n.Name -eq 'Show-WinTunerPackageList'},$true)
        foreach($name in 'showSearchResults','addSearchResult') {
            $assignment=$function.Find({param($n)$n -is [Management.Automation.Language.AssignmentStatementAst] -and $n.Left.Extent.Text -eq ('$'+$name)},$true)
            $block=$assignment.Right.Find({param($n)$n -is [Management.Automation.Language.ScriptBlockExpressionAst]},$true).ScriptBlock.GetScriptBlock()
            Set-Variable -Name $name -Value $block -Scope Script
        }
        $script:mergeCommand=Get-Command Merge-WinTunerPackageListPlan
    }
    BeforeEach {
        $state=@{Plan=$null;Runner=$null}
        $grid=[System.Windows.Forms.DataGridView]::new()
        $grid.AllowUserToAddRows=$false
        $checkbox=[System.Windows.Forms.DataGridViewCheckBoxColumn]::new()
        $checkbox.Name='Selected';[void]$grid.Columns.Add($checkbox)
        foreach($name in 'PackageId','Name','Version','Status','Message'){[void]$grid.Columns.Add($name,$name)}
        $searchResults=[System.Windows.Forms.DataGridView]::new()
        $searchResults.AllowUserToAddRows=$false
        foreach($name in 'Name','PackageId','Version'){[void]$searchResults.Columns.Add($name,$name)}
        $status=[System.Windows.Forms.Label]::new()
        $refreshControls={}
        $mergeListCommand=$script:mergeCommand
        $searchPlan=[pscustomobject]@{RootPackageFolder=$TestDrive;Items=@(
            [pscustomobject]@{PackageId='Vendor.First';Name='First';Version='2.0';Status='Ready';Message=''},
            [pscustomobject]@{PackageId='Vendor.Second';Name='Second';Version='3.0';Status='Ready';Message=''}
        )}
    }
    AfterEach {$grid.Dispose();$searchResults.Dispose();$status.Dispose()}

    It 'shows matches without adding packages and adds only the clicked result' {
        & $script:showSearchResults $searchPlan
        $searchResults.Rows.Count|Should -Be 2
        $grid.Rows.Count|Should -Be 0
        $state.Plan|Should -BeNullOrEmpty
        & $script:addSearchResult 1
        $grid.Rows.Count|Should -Be 1
        $grid.Rows[0].Cells['PackageId'].Value|Should -Be 'Vendor.Second'
        $grid.Rows[0].Cells['Selected'].Value|Should -BeTrue
        $state.Plan.Items.PackageId|Should -Be @('Vendor.Second')
    }
    It 'replaces search matches without changing chosen packages or checked state' {
        & $script:showSearchResults $searchPlan
        & $script:addSearchResult 0
        $grid.Rows[0].Cells['Selected'].Value=$false
        $next=[pscustomobject]@{RootPackageFolder=$TestDrive;Items=@($searchPlan.Items[1])}
        & $script:showSearchResults $next
        $searchResults.Rows.Count|Should -Be 1
        $searchResults.Rows[0].Cells['PackageId'].Value|Should -Be 'Vendor.Second'
        $grid.Rows.Count|Should -Be 1
        $grid.Rows[0].Cells['PackageId'].Value|Should -Be 'Vendor.First'
        $grid.Rows[0].Cells['Selected'].Value|Should -BeFalse
        $state.Plan.Items[0].Version|Should -Be '2.0'
    }
    It 'ignores duplicate clicks, headers and clicks while another operation is active' {
        & $script:showSearchResults $searchPlan
        & $script:addSearchResult -1
        $grid.Rows.Count|Should -Be 0
        $state.Runner='busy'
        & $script:addSearchResult 0
        $grid.Rows.Count|Should -Be 0
        $state.Runner=$null
        & $script:addSearchResult 0
        & $script:addSearchResult 0
        $grid.Rows.Count|Should -Be 1
        $state.Plan.Items|Should -HaveCount 1
        $status.Text|Should -Match 'already in the package list'
    }
    It 'clears results for an empty search without altering the package list' {
        & $script:showSearchResults $searchPlan
        & $script:addSearchResult 0
        & $script:showSearchResults ([pscustomobject]@{RootPackageFolder=$TestDrive;Items=@()})
        $searchResults.Rows.Count|Should -Be 0
        $grid.Rows.Count|Should -Be 1
        $status.Text|Should -Match 'Found 0 matches'
    }
}