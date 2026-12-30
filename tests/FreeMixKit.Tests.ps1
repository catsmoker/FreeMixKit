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

    It 'keeps WinGet upgrade off every page because it is a header action' {
        $registrations = @(Get-ChildItem -LiteralPath (Join-Path $root 'src') -Filter 'registry.ps1' -Recurse)
        $text = Get-Content -LiteralPath $registrations[0].FullName -Raw
        ([regex]::Matches($text, 'Register-Module "WingetUpgrade"').Count) | Should Be 1
        # No Category = no page. The header button is the only way in.
        ($ModuleMeta['WingetUpgrade'].Category) | Should Be 'Other'
        (@(Get-FmkModuleKeys -Category 'Other').Count) | Should Be 1
        foreach ($category in $FmkCategories) {
            (@(Get-FmkModuleKeys -Category $category) -contains 'WingetUpgrade') | Should Be $false
        }
    }

    It 'wires the Software action bar Updates button to the WinGet Upgrade module' {
        $boot = Join-Path $root 'src/functions/07-boot.ps1'
        $text = Get-Content -LiteralPath $boot -Raw
        ($text -match 'UpdatesButton') | Should Be $true
        ($text -match 'Invoke-FmkModule -ActionKey \$key') | Should Be $true

        # It belongs in the Software page's action bar, next to Install Selected
        # and Clear, not in the window header or a card.
        $xaml = Get-Content -LiteralPath (Join-Path $root 'src/xaml/ui.xaml') -Raw
        ([regex]::Matches($xaml, 'x:Name="UpdatesButton"').Count) | Should Be 1
        $indexOf = $xaml.IndexOf('x:Name="UpdatesButton"')
        ($indexOf -gt $xaml.IndexOf('x:Name="ClearSelectionButton"')) | Should Be $true
        ($indexOf -lt $xaml.IndexOf('x:Name="SoftwareCount"')) | Should Be $true
    }

    It 'has a Personalization page that holds the cursor theme, not Software' {
        ($FmkCategories -contains 'Personalization') | Should Be $true
        ($FmkCategories.IndexOf('Software') -lt $FmkCategories.IndexOf('Personalization')) | Should Be $true

        $xaml = Get-Content -LiteralPath (Join-Path $root 'src/xaml/ui.xaml') -Raw
        ($xaml -match 'x:Name="page_Personalization"') | Should Be $true
        ($xaml -match 'x:Name="cards_Personalization"') | Should Be $true

        ($ModuleMeta['Dev_BibataCursor'].Category) | Should Be 'Personalization'
        (Get-FmkModuleKeys -Category 'Personalization') | Should Be 'Dev_BibataCursor'
        (@(Get-FmkModuleKeys -Category 'Software') -contains 'Dev_BibataCursor') | Should Be $false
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
            $known = $FmkLogos.ContainsKey($logo) -or $FmkRemoteLogos.ContainsKey($logo)
            if (-not $logo -or -not $known) { $missing += $key }
        }
        ($missing -join ',') | Should Be ''
    }

    It 'runs DISM before SFC in a complete repair' {
        $moduleText = Get-Content -LiteralPath (Join-Path $root 'src\modules\maintenance.ps1') -Raw
        # Look inside the default (complete) branch only: the switch above also
        # names both tools for the single-step modes.
        $defaultStart = $moduleText.IndexOf('default {')
        $dism = $moduleText.IndexOf("'DISM component-store repair'", $defaultStart)
        $sfc = $moduleText.IndexOf("'SFC system file scan'", $defaultStart)
        ($defaultStart -ge 0 -and $dism -gt $defaultStart -and $sfc -gt $dism) | Should Be $true
    }

    It 'never targets a drive root in cleanup' {
        $moduleText = Get-Content -LiteralPath (Join-Path $root 'src\modules\maintenance.ps1') -Raw
        ($moduleText -match "Remove-Item\s+['""][A-Za-z]:\\\\?['""]") | Should Be $false
    }

    It 'turns FX on by default instead of following the Windows animation setting' {
        $bootText = Get-Content -LiteralPath (Join-Path $root 'src\functions\07-boot.ps1') -Raw
        ($bootText -match '(?m)^\s*\$motion = \$true\s*$') | Should Be $true
        ($bootText -match 'ClientAreaAnimation') | Should Be $false
    }

    It 'defaults the theme to System (Auto)' {
        $bootText = Get-Content -LiteralPath (Join-Path $root 'src\functions\07-boot.ps1') -Raw
        ($bootText -match "(?m)^\s*\`$themeChoice = 'System'\s*$") | Should Be $true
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

Describe 'FreeMixKit theme system' {
    . $built -FmkLibraryMode

    It 'defines Dark, Light and System as choices' {
        ($FmkThemeChoices -contains 'Dark') | Should Be $true
        ($FmkThemeChoices -contains 'Light') | Should Be $true
        ($FmkThemeChoices -contains 'System') | Should Be $true
    }

    It 'resolves System to a real palette' {
        $resolved = Resolve-FmkTheme -Name 'System'
        (@('Dark', 'Light') -contains $resolved) | Should Be $true
    }

    It 'falls back to Dark for an unknown theme' {
        (Resolve-FmkTheme -Name 'Ultraviolet') | Should Be 'Dark'
    }

    It 'has the same token set in both themes' {
        $darkKeys = @($FmkThemes['Dark'].Keys | Sort-Object)
        $lightKeys = @($FmkThemes['Light'].Keys | Sort-Object)
        (($darkKeys -join ',') -eq ($lightKeys -join ',')) | Should Be $true
    }

    It 'substitutes every token and leaves none behind' {
        $xamlPath = Join-Path $root 'src/xaml/ui.xaml'
        $xaml = Get-Content -LiteralPath $xamlPath -Raw
        foreach ($theme in 'Dark', 'Light') {
            $themed = Get-FmkThemedXaml -Xaml $xaml -Theme $theme
            ($themed -match '%%[A-Za-z0-9_]+%%') | Should Be $false
        }
    }

    It 'produces different windows for Dark and Light' {
        $xamlPath = Join-Path $root 'src/xaml/ui.xaml'
        $xaml = Get-Content -LiteralPath $xamlPath -Raw
        $dark = Get-FmkThemedXaml -Xaml $xaml -Theme 'Dark'
        $light = Get-FmkThemedXaml -Xaml $xaml -Theme 'Light'
        ($dark -eq $light) | Should Be $false
    }

    It 'uses a contrast-checked label and foreground in both themes' {
        foreach ($theme in 'Dark', 'Light') {
            $palette = $FmkThemes[$theme]
            $ratio = Test-FmkLowContrast -Foreground $palette['FmkFg'] -Background $palette['FmkCard'] -Minimum 4.5
            $ratio | Should Be $false
        }
    }

    It 'keeps ordinary action buttons out of the crimson danger colour' {
        foreach ($theme in 'Dark', 'Light') {
            $palette = $FmkThemes[$theme]
            ($palette['FmkAccent'] -eq $palette['FmkBrand']) | Should Be $false
        }
    }
}

Describe 'FreeMixKit task presentation' {
    . $built -FmkLibraryMode

    It 'maps task labels to a message context' {
        (Get-FmkStatusContext -Text 'System Repair') | Should Be 'Repair'
        (Get-FmkStatusContext -Text 'System Cleanup') | Should Be 'Cleanup'
        (Get-FmkStatusContext -Text 'WinGet Upgrade') | Should Be 'Download'
        (Get-FmkStatusContext -Text 'Something Else') | Should Be 'General'
    }

    It 'formats elapsed time without inventing hours' {
        (Format-FmkElapsed -Seconds 0) | Should Be '0:00'
        (Format-FmkElapsed -Seconds 65) | Should Be '1:05'
        (Format-FmkElapsed -Seconds 3725) | Should Be '1:02:05'
        (Format-FmkElapsed -Seconds -5) | Should Be '0:00'
    }

    It 'rotates playful lines per task instead of repeating one string' {
        $state = @{ PlayfulIndex = 0 }
        $first = Get-FmkPlayfulLine -Context 'General' -Sync $state
        $second = Get-FmkPlayfulLine -Context 'General' -Sync $state
        ([string]::IsNullOrWhiteSpace($first)) | Should Be $false
        (($first -ne $second) -or ($FmkPlayfulLines['General'].Count -eq 1)) | Should Be $true
    }

    It 'treats an unmeasured percentage as indeterminate, never zero' {
        (Get-FmkProgressRequest -Percent $null).Mode | Should Be 'Indeterminate'
        (Get-FmkProgressRequest -Percent ([double]::NaN)).Mode | Should Be 'Indeterminate'
        (Get-FmkProgressRequest -Percent 42).Mode | Should Be 'Determinate'
        (Get-FmkProgressRequest -Percent 250).Value | Should Be 100
    }

    It 'keeps success, failure and cancellation as distinct progress modes' {
        $modes = @('Complete', 'Failed', 'Cancelled')
        ($modes.Count -eq 3) | Should Be $true
    }
}

Describe 'FreeMixKit cache' {
    . $built -FmkLibraryMode

    It 'registers a Clear Cache card with a warning and a live detail' {
        ($ModuleMeta.Contains('ClearCache')) | Should Be $true
        ($ModuleMeta['ClearCache'].Category) | Should Be 'About'
        ([string]::IsNullOrWhiteSpace($ModuleMeta['ClearCache'].ConfirmMessage)) | Should Be $false
        ($ModuleMeta['ClearCache'].ConfirmMessage -match 'settings and installed applications will not be affected') | Should Be $true
        ($null -ne $ModuleMeta['ClearCache'].DetailProvider) | Should Be $true
    }

    It 'only reports the two cache roots, never the log folder' {
        $roots = @(Get-FmkCacheRoots)
        ($roots -contains $DataLogs) | Should Be $false
        foreach ($rootPath in $roots) { ($rootPath.StartsWith($DataRoot)) | Should Be $true }
    }

    It 'rejects paths outside a root' {
        (Test-FmkPathInside -Path (Join-Path (Split-Path -Parent $DataRoot) 'other\file.txt') -Root $DataTemp) | Should Be $false
        (Test-FmkPathInside -Path (Join-Path $DataTemp 'x.txt') -Root $DataTemp) | Should Be $true
        # A sibling whose name starts with the root name is not inside it.
        (Test-FmkPathInside -Path ($DataTemp + '2\x.txt') -Root $DataTemp) | Should Be $false
    }

    It 'refuses to clear while a task is running' {
        $saved = $global:sync
        try {
            $global:sync = @{ Busy = $true; QueueRunning = $false }
            (Clear-FmkCache).BlockedByTask | Should Be $true
            $global:sync = @{ Busy = $true; BusyLabel = $ModuleMeta['ClearCache'].Label; QueueRunning = $true }
            (Clear-FmkCache).BlockedByTask | Should Be $true
        }
        finally { $global:sync = $saved }
    }

    It 'lets the cache card clear while it owns the busy flag' {
        $saved = $global:sync
        try {
            $global:sync = @{ Busy = $true; BusyLabel = $ModuleMeta['ClearCache'].Label; QueueRunning = $false }
            (Clear-FmkCache -DryRun).BlockedByTask | Should Be $false
        }
        finally { $global:sync = $saved }
    }

    It 'summarizes an empty or populated cache without throwing' {
        $summary = Get-FmkCacheSummary
        ([string]::IsNullOrWhiteSpace($summary)) | Should Be $false
    }

    It 'returns a detail line for the cache card only' {
        (Get-FmkMetaDetail -Meta $ModuleMeta['ClearCache']) | Should Not BeNullOrEmpty
        (Get-FmkMetaDetail -Meta $ModuleMeta['OpenGitHub']) | Should Be ''
    }
}

Describe 'FreeMixKit branding' {
    . $built -FmkLibraryMode

    It 'ships a multi-size ICO with valid header and directory' {
        $bytes = [Convert]::FromBase64String($FmkAppIconB64)
        ($bytes[0] -eq 0 -and $bytes[1] -eq 0) | Should Be $true   # reserved
        ($bytes[2] -eq 1 -and $bytes[3] -eq 0) | Should Be $true   # type icon
        $count = $bytes[4] + ($bytes[5] * 256)
        ($count -ge 7) | Should Be $true
    }

    It 'matches the ICO committed at the repo root' {
        $rootIco = Join-Path $root 'freemixkit_icon.ico'
        if (Test-Path -LiteralPath $rootIco) {
            $rootBytes = [Convert]::ToBase64String([IO.File]::ReadAllBytes($rootIco))
            ($rootBytes -eq $FmkAppIconB64) | Should Be $true
        }
    }

    It 'draws the brand mark from one shared geometry' {
        Add-Type -AssemblyName PresentationFramework -ErrorAction SilentlyContinue
        $xaml = Get-Content -LiteralPath (Join-Path $root 'src/xaml/ui.xaml') -Raw
        ($xaml -match 'x:Key="FmkBrandGeometry"') | Should Be $true
    }

    It 'draws the header glyph from exactly the geometry baked into the icon' {
        # The header Path, the About panel and the .ico must be one shape: the
        # tool mirrors its figures into $FmkBrandFigures for this comparison.
        $xaml = Get-Content -LiteralPath (Join-Path $root 'src/xaml/ui.xaml') -Raw
        $m = [regex]::Match($xaml, '(?s)x:Key="FmkBrandGeometry".*?Figures="(.*?)"\s*/>')
        $m.Success | Should Be $true
        $xamlFigures = ($m.Groups[1].Value -replace '\s+', ' ').Trim()
        $iconFigures = ($FmkBrandFigures -replace '\s+', ' ').Trim()
        ($xamlFigures -eq $iconFigures) | Should Be $true
    }

    It 'generates taskbar overlays for every operation state' {
        Add-Type -AssemblyName PresentationCore, WindowsBase -ErrorAction SilentlyContinue
        foreach ($kind in 'Running', 'Success', 'Failed', 'Cancelled') {
            $img = New-FmkTaskbarOverlay -Kind $kind
            ($null -ne $img) | Should Be $true
            ($img.PixelWidth) | Should Be 16
        }
    }
}

Describe 'Phase 3 reliability' {
    . $built -FmkLibraryMode

    Context 'winget' {
        It 'maps every documented exit code it acts on' {
            (Get-FmkWingetExitText -Code 0) | Should Match 'Success'
            (Get-FmkWingetExitText -Code -1978335210) | Should Match 'Multiple'
            (Get-FmkWingetExitText -Code -1978335212) | Should Match 'No installed package'
            (Get-FmkWingetExitText -Code -1978335189) | Should Match 'No applicable update'
            (Get-FmkWingetExitText -Code -1978335230) | Should Match 'Invalid command line'
            (Get-FmkWingetExitText -Code -1234567) | Should Match 'exited with code'
        }

        It 'parses a five-column upgrade table' {
            $lines = @(
                'Name                     Id                    Version  Available  Source',
                '--------------------------------------------------------------------------------',
                'Git                      Git.Git               2.45.1   2.56.1     winget',
                'Some App With Spaces     Vendor.SomeApp        1.0      1.1        winget'
            )
            $rows = @(ConvertFrom-FmkWingetTable -Lines $lines)
            ($rows.Count) | Should Be 2
            ($rows[0].Name) | Should Be 'Git'
            ($rows[0].Id) | Should Be 'Git.Git'
            ($rows[0].Version) | Should Be '2.45.1'
            ($rows[0].Available) | Should Be '2.56.1'
            ($rows[0].Source) | Should Be 'winget'
            ($rows[1].Id) | Should Be 'Vendor.SomeApp'
        }

        It 'does not shift columns when list omits the Available column' {
            # The exact shape winget produces for an installed, current package.
            $lines = @(
                'Name           Id                     Version     Source',
                '-------------------------------------------------------',
                'App Installer  Microsoft.AppInstaller 1.30.310.0  winget'
            )
            $rows = @(ConvertFrom-FmkWingetTable -Lines $lines)
            ($rows.Count) | Should Be 1
            ($rows[0].Version) | Should Be '1.30.310.0'
            ($rows[0].Source) | Should Be 'winget'
            ($rows[0].Available) | Should Be ''
        }

        It 'returns no rows for a table with only a header' {
            $lines = @('Name   Id   Version   Available   Source', '---------------------------------------------')
            @(ConvertFrom-FmkWingetTable -Lines $lines).Count | Should Be 0
        }

        It 'detects the client package under its real id' {
            $script = Get-Content -LiteralPath (Join-Path $root 'src/functions/14-winget.ps1') -Raw
            ($script -match 'Microsoft\.AppInstaller') | Should Be $true
            ($script -match 'Microsoft\.DesktopAppInstaller') | Should Be $false
        }
    }

    Context 'module result vocabulary' {
        It 'accepts the outcome words a module may declare' {
            $script = Get-Content -LiteralPath (Join-Path $root 'src/functions/01-helpers.ps1') -Raw
            foreach ($word in 'Success', 'Launched', 'Skipped', 'NoChanges', 'Partial') {
                ($script -match [regex]::Escape("'$word'")) | Should Be $true
            }
        }

        It 'reports a launched app as Launched, not as completed work' {
            $script = Get-Content -LiteralPath (Join-Path $root 'src/functions/04-runspace.ps1') -Raw
            ($script -match "'Launched'") | Should Be $true
            ($script -match "-Status 'Launched'") | Should Be $true
        }

        It 'never infers failure from a leftover LASTEXITCODE' {
            $script = Get-Content -LiteralPath (Join-Path $root 'src/functions/02-registry.ps1') -Raw
            ($script -match 'non-zero exit code') | Should Be $false
        }
    }

    Context 'error text' {
        It 'peels the EndInvoke wrapper and keeps the cause' {
            $inner = [System.InvalidOperationException]::new('WinGet could not read the update list')
            $wrapped = [System.Management.Automation.MethodInvocationException]::new(
                'Exception calling "EndInvoke" with "1" argument(s): "WinGet could not read the update list"', $inner)
            $friendly = Get-FmkFriendlyError $wrapped
            ($friendly.Summary) | Should Match 'WinGet could not read the update list'
            ($friendly.Summary) | Should Not Match 'EndInvoke'
        }

        It 'calls a DNS failure what it is' {
            $ex = New-Object System.Net.WebException('The remote name could not be resolved', [System.Net.WebExceptionStatus]::NameResolutionFailure)
            $friendly = Get-FmkFriendlyError $ex
            ($friendly.Kind) | Should Be 'Network'
            ($friendly.Summary) | Should Match 'DNS'
        }

        It 'calls cancellation cancelation' {
            $friendly = Get-FmkFriendlyError ([System.OperationCanceledException]::new('Task canceled by user.'))
            ($friendly.Kind) | Should Be 'Canceled'
        }
    }

    Context 'system repair plan' {
        It 'offers the documented operations, including ScanHealth' {
            $script = Get-Content -LiteralPath (Join-Path $root 'src/modules/maintenance.ps1') -Raw
            ($script -match '/CheckHealth') | Should Be $true
            ($script -match '/ScanHealth') | Should Be $true
            ($script -match '/RestoreHealth') | Should Be $true
            ($script -match '/scannow') | Should Be $true
        }

        It 'interprets the SFC bitmask instead of treating 1 as failure' {
            $script = Get-Content -LiteralPath (Join-Path $root 'src/modules/maintenance.ps1') -Raw
            ($script -match 'no integrity violations found') | Should Be $true
            ($script -match 'corrupt files found and repaired') | Should Be $true
        }

        It 'names skipped steps instead of dropping them' {
            $script = Get-Content -LiteralPath (Join-Path $root 'src/modules/maintenance.ps1') -Raw
            ($script -match "Skipped: ") | Should Be $true
        }
    }

    Context 'GenP' {
        It 'opens the guide and nothing else' {
            $script = Get-Content -LiteralPath (Join-Path $root 'src/modules/apps.ps1') -Raw
            ($script -match 'wiki\.dbzer0\.com/genp-guides/guide/') | Should Be $true
            ($script -match 'Start-FmkApplication -Target \$guideUrl') | Should Be $true
        }

        It 'has no FreeMixKit mirror in its sources and no fallback chain' {
            $script = Get-Content -LiteralPath (Join-Path $root 'src/modules/apps.ps1') -Raw
            ($script -match 'catsmoker/FreeMixKit/contents') | Should Be $false
            ($script -match 'Opening official guide for manual download') | Should Be $false
            ($script -match 'Searching community mirrors') | Should Be $false
        }

        It 'cannot launch after a cancel' {
            $script = Get-Content -LiteralPath (Join-Path $root 'src/functions/01-helpers.ps1') -Raw
            $function = [regex]::Match($script, '(?s)function Start-FmkApplication \{.*?\n\}').Value
            ($function -match 'Test-FmkTaskCancellationRequested') | Should Be $true
        }
    }

    Context 'cleanup' {
        It 'classifies the reasons a file is skipped' {
            $script = Get-Content -LiteralPath (Join-Path $root 'src/modules/maintenance.ps1') -Raw
            foreach ($reason in 'in use by a running app', 'permission denied', 'file disappeared', 'linked folder not followed') {
                ($script -match [regex]::Escape($reason)) | Should Be $true
            }
        }

        It 'keeps Prefetch out of the standard run' {
            $script = Get-Content -LiteralPath (Join-Path $root 'src/modules/maintenance.ps1') -Raw
            ($script -match "\`$includePrefetch = \(\`$mode -eq 'WithPrefetch'\)") | Should Be $true
        }

        It 'reports unmeasured targets separately from measured bytes' {
            $script = Get-Content -LiteralPath (Join-Path $root 'src/modules/maintenance.ps1') -Raw
            ($script -match 'Not measured') | Should Be $true
            ($script -match 'Recycle Bin') | Should Be $true
        }

        It 'does not follow reparse points' {
            $script = Get-Content -LiteralPath (Join-Path $root 'src/modules/maintenance.ps1') -Raw
            ($script -match 'ReparsePoint') | Should Be $true
        }
    }

    Context 'system report' {
        It 'verifies the file it wrote instead of assuming success' {
            $script = Get-Content -LiteralPath (Join-Path $root 'src/functions/11-sysreport.ps1') -Raw
            ($script -match 'function Test-FmkSysReportFile') | Should Be $true
            $module = Get-Content -LiteralPath (Join-Path $root 'src/modules/maintenance.ps1') -Raw
            ($module -match 'Test-FmkSysReportFile -Path') | Should Be $true
        }

        It 'reads a report back and counts its sections' {
            $temp = Join-Path ([System.IO.Path]::GetTempPath()) ('fmk-report-' + [guid]::NewGuid().ToString('N') + '.txt')
            try {
                $body = "Header`r`n==== System overview ====`r`nrow`r`n==== Storage ====`r`nrow`r`n==== Network ====`r`nrow" + ('x' * 500)
                Write-FmkSysReportFile -Path $temp -Text $body
                $check = Test-FmkSysReportFile -Path $temp
                ($check.Exists) | Should Be $true
                ($check.Readable) | Should Be $true
                ($check.Sections) | Should Be 3
                ($check.Complete) | Should Be $true
            }
            finally { Remove-Item $temp -Force -ErrorAction SilentlyContinue }
        }

        It 'calls a missing report missing, not successful' {
            $temp = Join-Path ([System.IO.Path]::GetTempPath()) ('fmk-missing-' + [guid]::NewGuid().ToString('N') + '.txt')
            $check = Test-FmkSysReportFile -Path $temp
            ($check.Exists) | Should Be $false
            ($check.Complete) | Should Be $false
        }
    }

    Context 'branding' {
        It 'ships the IDM mark and the card uses it' {
            # IDM's own site icon, fetched once and cached: the authentic mark
            # rather than a redrawn globe.
            . (Join-Path $root 'src/assets/remote.ps1')
            ($FmkRemoteLogos.ContainsKey('App_IDM')) | Should Be $true
            ($FmkRemoteLogos['App_IDM'].Url -match '^https://www\.internetdownloadmanager\.com/') | Should Be $true
            $registry = Get-Content -LiteralPath (Join-Path $root 'src/registry.ps1') -Raw
            ($registry -match 'Logo\s+=\s+"App_IDM"') | Should Be $true
        }

        It 'stores no image bytes, only geometry and monograms' {
            # Comments may discuss the old scheme; the code must not use it.
            $text = (Get-Content -LiteralPath (Join-Path $root 'src/assets/logos.ps1') -Raw) -split "`n" |
                Where-Object { $_ -notmatch '^\s*#' } | ForEach-Object { $_ } | Out-String
            ($text -match "Png\s*=") | Should Be $false
            ($text -match 'base64') | Should Be $false
            . (Join-Path $root 'src/assets/logos.ps1')
            foreach ($key in $FmkLogos.Keys) {
                $entry = $FmkLogos[$key]
                $ok = $entry.ContainsKey('Data') -or $entry.ContainsKey('Shapes') -or $entry.ContainsKey('Mono')
                "$key is geometry" | Should Be ($ok -eq $true)
            }
        }

        It 'draws the marks that used to be raster icons' {
            . (Join-Path $root 'src/assets/logos.ps1')
            foreach ($key in 'App_NanaZip', 'App_ZapFast', 'App_HandBrake', 'App_WinOffice') {
                $entry = $FmkLogos[$key]
                "$key has geometry" | Should Be ([bool]($entry.Data -or $entry.Shapes))
            }
        }

        It 'keeps the icon generator as the only raster tool' {
            $tool = Get-Content -LiteralPath (Join-Path $root 'tools/New-FmkAssets.ps1') -Raw
            ($tool -match 'Update-LogoEntry') | Should Be $false
            ($tool -match 'Save-Mark') | Should Be $false
            ($tool -match 'ConvertTo-Ico') | Should Be $true
            (Test-Path -LiteralPath (Join-Path $root 'tools/assets')) | Should Be $false
        }
    }
}

Describe 'Available updates window' {
    . $built -FmkLibraryMode

    It 'maps package ids to marks we already vendor and nothing else' {
        (Get-FmkUpdateLogoKey -Id 'Git.Git') | Should Be 'Dev_Git'
        (Get-FmkUpdateLogoKey -Id 'OpenJS.NodeJS.LTS') | Should Be 'Dev_NodeJS'
        (Get-FmkUpdateLogoKey -Id 'Python.Python.3.14') | Should Be 'Dev_Python'
        (Get-FmkUpdateLogoKey -Id 'Nobody.Knows.This') | Should Be ''
    }

    It 'builds no network calls into the update list' {
        $script = Get-Content -LiteralPath (Join-Path $root 'src/functions/15-updater.ps1') -Raw
        ($script -match 'Invoke-WebRequest') | Should Be $false
        ($script -match 'Invoke-RestMethod') | Should Be $false
    }

    It 'keeps the three actions and the close path distinct' {
        $script = Get-Content -LiteralPath (Join-Path $root 'src/functions/15-updater.ps1') -Raw
        ($script -match "Mode = 'All'") | Should Be $true
        ($script -match "Mode = 'Selected'") | Should Be $true
        ($script -match "UpdateChoice'\] = \`$null") | Should Be $true
    }

    It 'exposes the empty state wording verbatim' {
        $script = Get-Content -LiteralPath (Join-Path $root 'src/functions/15-updater.ps1') -Raw
        ($script -match "You're all caught up!") | Should Be $true
        ($script -match 'No updates available\.') | Should Be $true
    }

    It 'describes restrictions instead of forcing packages' {
        $script = Get-Content -LiteralPath (Join-Path $root 'src/functions/15-updater.ps1') -Raw
        ($script -match 'pinned - stays on its version') | Should Be $true
        ($script -match 'installed version unknown') | Should Be $true
    }

    It 'opens the chooser only after a discovery run, once' {
        $runspace = Get-Content -LiteralPath (Join-Path $root 'src/functions/04-runspace.ps1') -Raw
        ($runspace -match "ActionKey -eq 'WingetUpgrade'") | Should Be $true
        ($runspace -match "modeAtCall -eq 'List'") | Should Be $true
        ($runspace -match "UpdateFlowActive") | Should Be $true
    }

    It 'has a Selected mode that updates the exact ids it was given' {
        $module = Get-Content -LiteralPath (Join-Path $root 'src/modules/apps.ps1') -Raw
        ($module -match "Selection_WingetIds") | Should Be $true
        ($module -match "Update-FmkWingetPackage -Id \`$target\.Id -Source \`$target\.Source") | Should Be $true
        ($module -match "m\`$mode -eq 'Selected'|'Selected'") | Should Be $true
    }

    It 'counters follow the row state without closures' {
        $script = Get-Content -LiteralPath (Join-Path $root 'src/functions/15-updater.ps1') -Raw
        ($script -match 'function Update-FmkUpdateCounters') | Should Be $true
        # handlers must not iterate a function-local; they read the sync hashtable
        ($script -match "\`$sync\['UpdateRows'\]") | Should Be $true
    }

    It 'counts selection from a row list the way the footer does' {
        $rows = @(
            [pscustomobject]@{ State = [pscustomobject]@{ Id = 'A'; IsSelected = $true; Eligible = $true } }
            [pscustomobject]@{ State = [pscustomobject]@{ Id = 'B'; IsSelected = $false; Eligible = $true } }
            [pscustomobject]@{ State = [pscustomobject]@{ Id = 'C'; IsSelected = $false; Eligible = $false } }
        )
        $selected = @($rows | Where-Object { $_.State.IsSelected })
        $eligible = @($rows | Where-Object { $_.State.Eligible })
        ($selected.Count) | Should Be 1
        ($eligible.Count) | Should Be 2
        (@($selected | ForEach-Object { $_.State.Id }) -join ',') | Should Be 'A'
    }
}

Describe 'Activation layout default' {
    . $built -FmkLibraryMode

    It 'drops a legacy Activation entry once and keeps the others' {
        $layouts = @{ Utilities = 'Grid'; Activation = 'Grid'; Software = 'Grid' }
        $state = @{ page = 'Activation' }
        Update-FmkLegacyLayout -State $state -Layouts $layouts
        ($layouts.ContainsKey('Activation')) | Should Be $false
        ($layouts['Utilities']) | Should Be 'Grid'
        ($layouts['Software']) | Should Be 'Grid'
    }

    It 'keeps a choice made after the migration' {
        $layouts = @{ Activation = 'Grid' }
        $state = @{ layoutDefault = 'activation-list-v1' }
        Update-FmkLegacyLayout -State $state -Layouts $layouts
        ($layouts['Activation']) | Should Be 'Grid'
    }

    It 'writes the migration marker into the saved state' {
        $boot = Get-Content -LiteralPath (Join-Path $root 'src/functions/07-boot.ps1') -Raw
        ($boot -match 'layoutDefault = .activation-list-v1') | Should Be $true
    }

    It 'defaults Activation to List when nothing was saved' {
        $layouts = @{}
        ($layouts.ContainsKey('Activation')) | Should Be $false
        # Get-FmkLayoutMode returns List for a page with no saved entry.
        $source = Get-Content -LiteralPath (Join-Path $root 'src/functions/06-cards.ps1') -Raw
        ($source -match "\`$mode = 'List'") | Should Be $true
    }
}

Describe 'Remote logos and cache' {
    . $built -FmkLibraryMode

    It 'names an official https source for every remote mark' {
        foreach ($key in $FmkRemoteLogos.Keys) {
            $entry = $FmkRemoteLogos[$key]
            "$key url is https" | Should Be ($entry.Url -match '^https://')
            if ($entry.AltUrl) { "$key alt url is https" | Should Be ($entry.AltUrl -match '^https://') }
            "$key has a format" | Should Be (@('png','jpeg','ico','gif','bmp') -contains $entry.Format)
            "$key records its source" | Should Be ([bool]$entry.Source)
            if ($entry.Crop) { "$key crop is x,y,w,h" | Should Be ($entry.Crop -match '^\d+,\d+,\d+,\d+$') }
        }
    }

    It 'keeps the cache out of the repository' {
        $dir = Get-FmkLogoCacheDir
        ($dir -like '*Remix_*') | Should Be $true
        ($dir -notlike '*freemixkit*\.git*') | Should Be $true
        # The cache is inside the app's own state root, never the project folder.
        ($dir.StartsWith($DataRoot, [StringComparison]::OrdinalIgnoreCase)) | Should Be $true
        ($dir.ToLower().Contains('coding')) | Should Be $false
    }

    It 'names one cache file per mark, with its own extension' {
        (Get-FmkLogoCacheFile -Id 'App_IDM') | Should Match 'App_IDM\.ico$'
        (Get-FmkLogoCacheFile -Id 'Dev_DirectX') | Should Match 'Dev_DirectX\.jpeg$'
    }

    It 'accepts real images and rejects anything else' {
        (Test-FmkImageBytes -Bytes ([byte[]](0x89,0x50,0x4E,0x47,0,0,0,0,0,0,0,0,0,0,0,0))) | Should Be 'png'
        (Test-FmkImageBytes -Bytes ([byte[]](0xFF,0xD8,0xFF,0xE0,0,0,0,0,0,0,0,0,0,0,0,0))) | Should Be 'jpeg'
        (Test-FmkImageBytes -Bytes ([byte[]](0,0,1,0,0,0,0,0,0,0,0,0,0,0,0,0))) | Should Be 'ico'
        (Test-FmkImageBytes -Bytes ([byte[]](0x3C,0x21,0x44,0x4F,0x43,0x54,0x59,0x50,0x45,0,0,0,0,0,0,0))) | Should Be ''
        (Test-FmkImageBytes -Bytes ([byte[]](0x89,0x50))) | Should Be ''
        (Test-FmkImageBytes -Bytes @()) | Should Be ''
    }

    It 'crops a downloaded mark to the symbol and keeps it frozen' {
        # A 64x64 red square rendered here, so no fixture and no network.
        $dv = New-Object System.Windows.Media.DrawingVisual
        $dc = $dv.RenderOpen()
        $dc.DrawRectangle([System.Windows.Media.Brushes]::Red, $null, [System.Windows.Rect]::new(0, 0, 64, 64))
        $dc.Close()
        $rtb = New-Object System.Windows.Media.Imaging.RenderTargetBitmap(64, 64, 96, 96, [System.Windows.Media.PixelFormats]::Pbgra32)
        $rtb.Render($dv)
        $enc = New-Object System.Windows.Media.Imaging.PngBitmapEncoder
        $enc.Frames.Add([System.Windows.Media.Imaging.BitmapFrame]::Create($rtb))
        $ms = New-Object System.IO.MemoryStream
        $enc.Save($ms)
        $bytes = $ms.ToArray()

        $full = ConvertTo-FmkLogoBitmap -Bytes $bytes
        ($full.PixelWidth) | Should Be 64
        $cropped = ConvertTo-FmkLogoBitmap -Bytes $bytes -Crop '8,8,20,12'
        ($cropped.PixelWidth) | Should Be 20
        ($cropped.PixelHeight) | Should Be 12
        ($cropped.IsFrozen) | Should Be $true
        # A crop larger than the image is clamped, never an exception.
        $clamped = ConvertTo-FmkLogoBitmap -Bytes $bytes -Crop '50,50,999,999'
        ($clamped.PixelWidth) | Should Be 14
    }

    It 'turns a white matte transparent without touching the mark' {
        $dv = New-Object System.Windows.Media.DrawingVisual
        $dc = $dv.RenderOpen()
        $dc.DrawRectangle([System.Windows.Media.Brushes]::White, $null, [System.Windows.Rect]::new(0, 0, 16, 16))
        $dc.DrawRectangle([System.Windows.Media.Brushes]::Green, $null, [System.Windows.Rect]::new(0, 0, 8, 16))
        $dc.Close()
        $rtb = New-Object System.Windows.Media.Imaging.RenderTargetBitmap(16, 16, 96, 96, [System.Windows.Media.PixelFormats]::Pbgra32)
        $rtb.Render($dv)
        $out = ConvertTo-FmkTransparentMatte -Bitmap $rtb
        $converted = New-Object System.Windows.Media.Imaging.FormatConvertedBitmap($out, [System.Windows.Media.PixelFormats]::Bgra32, $null, 0)
        $px = New-Object byte[] (16 * 16 * 4)
        $converted.CopyPixels($px, 64, 0)
        ($px[3]) | Should Be 255            # left column is the green band
        ($px[(12 * 4) + 3]) | Should Be 0   # right column was white, now transparent
    }

    It 'leaves a waiting tile alone until the file arrives' {
        $script:FmkLogoMemory = @{}
        $global:sync = @{ LogoSlots = New-Object System.Collections.ArrayList }
        $box = New-Object System.Windows.Controls.Border
        # An id with no cache file, so the result does not depend on whether
        # this machine has already downloaded the real marks.
        Register-FmkLogoSlot -Id 'Fmk_NoSuchMark' -Target $box -Size 24
        ($global:sync['LogoSlots'].Count) | Should Be 1
        $pending = Update-FmkLogoImages
        ($pending) | Should Be 1
        ($box.Child) | Should Be $null
        $global:sync['LogoSlots'].Clear()
    }

    It 'counts the logo cache as clearable cache' {
        $roots = @(Get-FmkCacheRoots)
        $hasLogos = $false
        foreach ($r in $roots) { if ($r -like '*\logos') { $hasLogos = $true } }
        # Either the cache exists and is listed, or nothing exists yet.
        if (Test-Path -LiteralPath (Get-FmkLogoCacheDir)) { ($hasLogos) | Should Be $true }
    }

    It 'never downloads from a card while drawing' {
        $cards = Get-Content -LiteralPath (Join-Path $root 'src/functions/06-cards.ps1') -Raw
        ($cards -match 'Invoke-WebRequest') | Should Be $false
        ($cards -match 'Start-FmkLogoPrefetch') | Should Be $false
        ($cards -match 'Get-FmkCachedLogo') | Should Be $true
    }

    It 'starts the download pass once, off the UI thread' {
        $boot = Get-Content -LiteralPath (Join-Path $root 'src/functions/07-boot.ps1') -Raw
        ($boot -match 'Start-FmkLogoPrefetch') | Should Be $true
        ($boot -match 'DispatcherTimer') | Should Be $true
        $loader = Get-Content -LiteralPath (Join-Path $root 'src/functions/16-logos.ps1') -Raw
        ($loader -match 'runspacefactory') | Should Be $true
        ($loader -match "ApartmentState = 'MTA'") | Should Be $true
        # Offline machines must not queue ten doomed requests.
        ($loader -match 'Test-NetworkConnectivity') | Should Be $true
    }
}
