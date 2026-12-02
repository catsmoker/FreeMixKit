# Pester suite for FreeMixKit. Runs headless: no window is shown and no module
# body executes. It complements tests/Test-Fmk.ps1 (build/wiring self-tests) and
# tests/Test-FmkButtons.ps1 (real-window sweep) with a standard test runner.
#
# Windows PowerShell 5.1 ships Pester 3.4, so this file sticks to that syntax
# (Describe/It/Should Be). No Pester 5-only features.

$here = Split-Path -Parent $MyInvocation.MyCommand.Path
$root = Split-Path -Parent $here
$built = Join-Path $root 'w.ps1'
Add-Type -AssemblyName WindowsBase, PresentationFramework -ErrorAction SilentlyContinue

Describe 'FreeMixKit build' {
    It 'is present' {
        (Test-Path -LiteralPath $built) | Should Be $true
    }

    It 'passes Compile.ps1 -Verify' {
        & powershell -NoProfile -ExecutionPolicy Bypass -File (Join-Path $root 'Compile.ps1') -Verify *> $null
        $LASTEXITCODE | Should Be 0
    }

    It 'is valid PowerShell' {
        $tokens = $null
        $errors = $null
        [void][System.Management.Automation.Language.Parser]::ParseFile($built, [ref]$tokens, [ref]$errors)
        @($errors).Count | Should Be 0
    }
}

Describe 'FreeMixKit library' {
    # Dot-sourcing in library mode defines every function without the window.
    . $built -FmkLibraryMode

    It 'puts Utilities first and above System' {
        $FmkCategories[0] | Should Be 'Utilities'
        ([array]::IndexOf($FmkCategories, 'Utilities') -lt [array]::IndexOf($FmkCategories, 'System')) | Should Be $true
    }

    It 'defaults every page to List layout' {
        $sync = @{ Layouts = @{} }
        foreach ($category in $FmkCategories) {
            (Get-FmkLayoutMode -Category $category -Sync $sync) | Should Be 'List'
        }
    }

    It 'defaults Software to alphabetical order' {
        $sync = @{ SoftwareSortKey = 'NameAZ'; Layouts = @{} }
        $keys = @(Get-FmkOrderedKeys -Category 'Software' -Sync $sync)
        $labels = @($keys | ForEach-Object { [string]$ModuleMeta[$_].Label })
        $sorted = @($labels | Sort-Object)
        (($labels -join '|') -eq ($sorted -join '|')) | Should Be $true
    }

    It 'keeps WinGet upgrade on the System page only' {
        $registrations = @(Get-ChildItem -LiteralPath (Join-Path $root 'src') -Filter 'registry.ps1' -Recurse)
        $text = Get-Content -LiteralPath $registrations[0].FullName -Raw
        ([regex]::Matches($text, 'Register-Module "WingetUpgrade"').Count) | Should Be 1
        ($ModuleMeta['WingetUpgrade'].Category) | Should Be 'System'
        ($ModuleMeta['WingetUpgrade'].Group) | Should Be 'Software Updates'
    }

    It 'labels the external tools group accurately' {
        ($ModuleMeta['WinUtil'].Group) | Should Be 'Third-Party Utilities'
        ($ModuleMeta['OptimizerDuck'].Group) | Should Be 'Third-Party Utilities'
        ($ModuleMeta['Winhance'].Group) | Should Be 'Third-Party Utilities'
        ($ModuleMeta['WinUtil'].Category) | Should Be 'Utilities'
    }

    It 'gives every System and Utilities card a logo' {
        $missing = @()
        foreach ($key in @(Get-FmkModuleKeys -Category 'System') + @(Get-FmkModuleKeys -Category 'Utilities') + @(Get-FmkModuleKeys -Category 'Activation') + @(Get-FmkModuleKeys -Category 'About')) {
            $logo = [string]$ModuleMeta[$key].Logo
            if (-not $logo -or -not $FmkLogos.ContainsKey($logo)) { $missing += $key }
        }
        ($missing -join ',') | Should Be ''
    }

    It 'runs DISM before SFC in a complete repair' {
        $moduleText = Get-Content -LiteralPath (Join-Path $root 'src\modules\maintenance.ps1') -Raw
        # Look inside the default (complete) branch only: the switch above also
        # names both tools for the single-step modes.
        $defaultStart = $moduleText.IndexOf('default {')
        $dism = $moduleText.IndexOf("'DISM component-store repair'", $defaultStart)
        $sfc = $moduleText.IndexOf("'SFC integrity scan'", $defaultStart)
        ($defaultStart -ge 0 -and $dism -gt $defaultStart -and $sfc -gt $dism) | Should Be $true
    }

    It 'never targets a drive root in cleanup' {
        $moduleText = Get-Content -LiteralPath (Join-Path $root 'src\modules\maintenance.ps1') -Raw
        ($moduleText -match "Remove-Item\s+['""][A-Za-z]:\\\\?['""]") | Should Be $false
    }

    It 'persists layout and sort choices' {
        $DataRoot = Join-Path ([System.IO.Path]::GetTempPath()) ('fmk-pester-' + [guid]::NewGuid().ToString('N'))
        New-Item -ItemType Directory -Path $DataRoot -Force | Out-Null
        try {
            $statePath = Get-FmkUiStatePath
            $window = New-Object PSObject
            $window | Add-Member -MemberType NoteProperty -Name Width -Value 1000
            $window | Add-Member -MemberType NoteProperty -Name Height -Value 640
            $window | Add-Member -MemberType NoteProperty -Name WindowState -Value ([System.Windows.WindowState]::Normal)
            $sync = @{
                FmkWindow       = $window
                ActiveCategory  = 'Software'
                Layouts         = @{ Utilities = 'Grid'; Software = 'List' }
                SoftwareSortKey = 'NameZA'
            }
            Save-FmkUiState -Sync $sync
            $raw = Get-Content -LiteralPath $statePath -Raw | ConvertFrom-Json
            ($raw.layouts.Utilities) | Should Be 'Grid'
            ($raw.layouts.Software) | Should Be 'List'
            ($raw.sort) | Should Be 'NameZA'
            $loaded = Get-FmkUiState
            ($loaded['layouts']['Utilities']) | Should Be 'Grid'
            ($loaded['sort']) | Should Be 'NameZA'
        }
        finally {
            Remove-Item -LiteralPath $DataRoot -Recurse -Force -ErrorAction SilentlyContinue
        }
    }
}

Describe 'FreeMixKit static analysis' {
    It 'has no PSScriptAnalyzer Error/Warning findings under project rules' {
        $pssa = Get-Module -ListAvailable -Name PSScriptAnalyzer | Select-Object -First 1
        if (-not $pssa) { return }
        $findings = @(Invoke-ScriptAnalyzer -Path (Join-Path $root 'src') -Recurse -Settings (Join-Path $root 'PSScriptAnalyzerSettings.psd1'))
        ($findings.Count) | Should Be 0
    }
}
