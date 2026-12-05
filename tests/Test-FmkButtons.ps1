<#
.SYNOPSIS
    Clicks every button in the FreeMixKit window and reports what broke.

.DESCRIPTION
    Opens the real WPF window from the built w.ps1, walks every interactive
    surface, and records a pass/fail line per check. Nothing is installed.

    Module bodies are stubbed: a temp copy of w.ps1 has a recorder appended to
    its library section that replaces every $Modules body, and Get-FmkLibraryPath
    is pointed at that copy, so the full dispatch path still runs -- confirm
    dialog, network gate, background runspace, Verify post-check, result
    bookkeeping, log and status updates -- minus the winget/download work.

    Modals (confirmation dialogs, the risk explainer) are closed by a timer that
    fires inside the modal's own message loop, so a click that opens one is
    recorded as "dialog appeared" instead of hanging the run.

    Three buttons are asserted but never clicked for real, because their only
    effect is outside this process: Report an Issue (opens the browser),
    Share Logs (native Save dialog), and the window's own chrome is exercised by
    closing the window at the end. Their bodies are checked directly instead.

.PARAMETER ReportPath
    Where to write the plain-text report.

.EXAMPLE
    powershell -STA -NoProfile -ExecutionPolicy Bypass -File .\tests\Test-FmkButtons.ps1
#>
param(
    [string]$ReportPath = (Join-Path ([System.IO.Path]::GetTempPath()) 'FreeMixKit\button-test-report.txt')
)

$ErrorActionPreference = 'Stop'

# Skip the elevation/STA relaunch: this harness is launched STA already and must
# not need admin, since no module body is allowed to run.
$env:FMK_RELAUNCHED = '1'

$projectRoot = Split-Path -Parent $PSScriptRoot
$builtScript = Join-Path $projectRoot 'w.ps1'
if (-not (Test-Path -LiteralPath $builtScript)) {
    throw "Built script not found: $builtScript (run .\Compile.ps1 first)."
}

# --- 1. stub build ------------------------------------------------------------
# The appended block runs at the end of the library section, so it only rewrites
# $Modules bodies; everything above it (helpers, theme, registry) stays real.
$stubDir = Join-Path ([System.IO.Path]::GetTempPath()) 'FreeMixKit-ButtonTest'
if (-not (Test-Path -LiteralPath $stubDir)) { [void](New-Item -ItemType Directory -Path $stubDir -Force) }
$stubPath = Join-Path $stubDir 'FreeMixKit.Stub.ps1'

$stubBlock = @'


# ---- appended by tests/Test-FmkButtons.ps1 for the button sweep ----
foreach ($__fmkStubKey in @($Modules.Keys)) {
    $Modules[$__fmkStubKey] = { Write-Output "STUB: body of this module was replaced for the button test." }
}
'@

$raw = [System.IO.File]::ReadAllText($builtScript)
[System.IO.File]::WriteAllText($stubPath, ($raw + $stubBlock), (New-Object System.Text.UTF8Encoding($false)))

# XAML lives in the UI section, which library mode never reaches: pull the
# here-string out of the built text instead of re-implementing the build.
$xamlMatch = [regex]::Match($raw, "(?s)\`$FmkXaml = @'\r?\n(.*?)\r?\n'@")
if (-not $xamlMatch.Success) { throw 'Could not extract $FmkXaml from the built script.' }
$fmkXamlSource = $xamlMatch.Groups[1].Value

# --- 2. load the library ------------------------------------------------------
. $stubPath -FmkLibraryMode
# Every module invocation resolves its bootstrap through Get-FmkLibraryPath,
# which prefers $PSCommandPath: point it at the stub copy so the background
# runspaces get the stubbed modules too.
$PSCommandPath = $stubPath

Add-Type -AssemblyName PresentationFramework, PresentationCore, WindowsBase -ErrorAction SilentlyContinue

$script:rows = New-Object System.Collections.Generic.List[object]
$script:failures = 0
$script:notes = New-Object System.Collections.Generic.List[string]
$global:FmkTestDialogs = New-Object System.Collections.Generic.List[string]

function Add-Check {
    param([string]$Name, [bool]$Ok, [string]$Detail = '')
    $script:rows.Add([pscustomobject]@{ Test = $Name; Ok = $Ok; Detail = $Detail })
    if (-not $Ok) { $script:failures++ }
}

function Add-Note {
    param([string]$Text)
    $script:notes.Add($Text)
}

function Invoke-Step {
    <# Runs one click/assert block; an unexpected throw is a failed check. #>
    param([string]$Name, [scriptblock]$Body)
    try { & $Body }
    catch {
        Add-Check $Name $false "THREW: $($_.Exception.Message)"
    }
}

function Invoke-Click {
    <# Raise the Click routed event, which is what Add_Click handlers listen to. #>
    param([Parameter(Mandatory)]$Element)
    $args = New-Object System.Windows.RoutedEventArgs
    $args.RoutedEvent = [System.Windows.Controls.Primitives.ButtonBase]::ClickEvent
    $Element.RaiseEvent($args)
}

function Find-Buttons {
    <# Every Button below an element, depth first. #>
    param($Element)
    $found = @()
    if ($null -eq $Element) { return $found }
    if ($Element -is [System.Windows.Controls.Button]) { $found += $Element }
    if ($Element -is [System.Windows.Controls.Panel]) {
        foreach ($child in $Element.Children) { $found += @(Find-Buttons $child) }
    }
    elseif ($Element -is [System.Windows.Controls.Border]) {
        if ($Element.Child) { $found += @(Find-Buttons $Element.Child) }
    }
    elseif ($Element -is [System.Windows.Controls.ContentControl]) {
        if ($Element.Content -is [System.Windows.UIElement]) { $found += @(Find-Buttons $Element.Content) }
    }
    return $found
}

function Get-SoftwareTiles {
    param($Sync)
    $tiles = @()
    $sections = $Sync.CardSections['Software']
    if (-not $sections) { return $tiles }
    foreach ($section in $sections) {
        foreach ($card in $section.Body.Children) { $tiles += $card }
    }
    return $tiles
}

function Get-CardActionButton {
    <# The action button on a list-row card (right column, after the badge). #>
    param($Card, [string]$Key)
    foreach ($btn in @(Find-Buttons $Card)) {
        if ($btn.Uid -eq $Key) { return $btn }
    }
    return $null
}

function Get-ViewButton {
    # The List/Grid toggle for a page, found by Uid ("Category|Mode").
    param($Sync, [string]$Category, [string]$Mode)
    $panel = $Sync.FmkWindow.FindName("toolbar_$Category")
    if (-not $panel) { return $null }
    foreach ($btn in @(Find-Buttons $panel)) {
        if ($btn.Uid -eq "$Category|$Mode") { return $btn }
    }
    return $null
}

function Invoke-SoftwareSelect {
    # Works in both layouts: Grid tiles are buttons themselves; List rows
    # select through their own Select button.
    param($Sync, [string]$Key)
    $card = @(Get-SoftwareTiles -Sync $Sync) | Where-Object { $_.Uid -eq $Key } | Select-Object -First 1
    if (-not $card) { throw "no software card for $Key" }
    if ($card -is [System.Windows.Controls.Button]) { Invoke-Click $card; return }
    foreach ($btn in @(Find-Buttons $card)) {
        if ($btn.Uid -eq "$Key|select") { Invoke-Click $btn; return }
    }
    throw "no select button on $Key"
}

function Get-LogTail {
    param([int]$Lines = 40)
    try {
        if (Test-Path -LiteralPath $SessionLogPath) {
            return @(Get-Content -LiteralPath $SessionLogPath -Tail $Lines -ErrorAction Stop)
        }
    }
    catch { }
    return @()
}

# --- 3. drivers ---------------------------------------------------------------

function Run-FmkButtonTests {
    $sync = $global:sync
    $window = $sync.FmkWindow

    # ---- static wiring: every rendered card must resolve to a module --------
    Invoke-Step 'wiring: every card has a registered module' {
        $bad = @()
        $cards = 0
        foreach ($category in $FmkCategories) {
            $sections = $sync.CardSections[$category]
            if (-not $sections) { $bad += "no sections built for $category"; continue }
            foreach ($section in $sections) {
                foreach ($card in $section.Body.Children) {
                    $cards++
                    if (-not $Modules.Contains($card.Uid)) { $bad += "card '$($card.Uid)' has no module body" }
                    if (-not $ModuleMeta.Contains($card.Uid)) { $bad += "card '$($card.Uid)' has no metadata" }
                }
            }
        }
        Add-Check 'wiring: every card has a registered module' ($bad.Count -eq 0) "$cards cards; $($bad -join '; ')"
    }

    Invoke-Step 'wiring: every RunButton targets a module' {
        $bad = @()
        foreach ($btn in $sync.RunButtons) {
            if (-not $Modules.Contains($btn.Uid)) { $bad += $btn.Uid }
        }
        Add-Check 'wiring: every RunButton targets a module' ($bad.Count -eq 0) "$($sync.RunButtons.Count) run buttons; orphaned: $($bad -join ',')"
    }

    # ---- sidebar navigation -------------------------------------------------
    foreach ($category in $FmkCategories) {
        $nav = $null
        foreach ($b in $sync.NavPanel.Children) { if ($b.Uid -eq $category) { $nav = $b } }
        Invoke-Step "nav: $category" {
            if (-not $nav) { throw "no nav button for $category" }
            Invoke-Click $nav
            $shown = @()
            foreach ($name in $FmkCategories) {
                $page = $window.FindName("page_$name")
                if ($page -and $page.Visibility -eq [System.Windows.Visibility]::Visible) { $shown += $name }
            }
            $ok = ($shown.Count -eq 1) -and ($shown[0] -eq $category) -and
                ($sync.ActiveCategory -eq $category) -and ($nav.Tag -eq 'active')
            Add-Check "nav: $category" $ok "shown=[$($shown -join ',')] active=$($sync.ActiveCategory) tag=$($nav.Tag)"
        }
    }

    # ---- window sizing ------------------------------------------------------
    Invoke-Step 'window: resizable with a small practical minimum' {
        $window.Width = 760
        $window.Height = 520
        $window.UpdateLayout()
        $minOk = ($window.MinWidth -le 760) -and ($window.MinHeight -le 480)
        $resizeOk = ($window.ResizeMode -ne [System.Windows.ResizeMode]::NoResize)
        # Cards must stay inside the viewport at the narrow size, not push the
        # page wider than the window.
        foreach ($b in $sync.NavPanel.Children) { if ($b.Uid -eq 'Software') { Invoke-Click $b } }
        $window.UpdateLayout()
        $scroller = $window.FindName('scroll_Software')
        $cardsPanel = $window.FindName('cards_Software')
        $fitOk = ($cardsPanel.ActualWidth -le ($scroller.ViewportWidth + 2))
        Add-Check 'window: resizable with a small practical minimum' ($minOk -and $resizeOk -and $fitOk) (
            "min=$($window.MinWidth)x$($window.MinHeight) resize=$($window.ResizeMode) content=$([int]$cardsPanel.ActualWidth)/viewport=$([int]$scroller.ViewportWidth)")
        $window.Width = 1240
        $window.Height = 680
        $window.UpdateLayout()
    }

    # ---- software sort -----------------------------------------------------
    Invoke-Step 'sort: alphabetical default and Z-A reorders the page' {
        $box = $sync.SoftwareSort
        $defaultOk = ($box.SelectedIndex -eq 0) -and ($sync.SoftwareSortKey -eq 'NameAZ')
        $firstAz = (@(Get-SoftwareTiles -Sync $sync) | Select-Object -First 1).Uid
        $box.SelectedIndex = 1
        $firstZa = (@(Get-SoftwareTiles -Sync $sync) | Select-Object -First 1).Uid
        $box.SelectedIndex = 0
        $firstAzAgain = (@(Get-SoftwareTiles -Sync $sync) | Select-Object -First 1).Uid
        $ok = $defaultOk -and ($firstAz -ne $firstZa) -and ($firstAz -eq $firstAzAgain)
        Add-Check 'sort: alphabetical default and Z-A reorders the page' $ok (
            "default=$defaultOk az=$firstAz za=$firstZa back=$firstAzAgain")
    }

    # ---- search filtering ---------------------------------------------------
    Invoke-Step 'search: filter narrows, clears, notice appears' {
        foreach ($b in $sync.NavPanel.Children) { if ($b.Uid -eq 'System') { Invoke-Click $b } }

        $all = 0
        foreach ($section in $sync.CardSections['System']) { $all += @($section.Body.Children).Count }

        $sync.SearchBox.Text = 'clean'
        $visible = 0
        foreach ($section in $sync.CardSections['System']) {
            foreach ($card in $section.Body.Children) {
                if ($card.Visibility -eq [System.Windows.Visibility]::Visible) { $visible++ }
            }
        }
        $okJunk = ($visible -gt 0) -and ($visible -lt $all)

        $sync.SearchBox.Text = 'zzzz-no-such-module'
        $noneVisible = 0
        foreach ($section in $sync.CardSections['System']) {
            foreach ($card in $section.Body.Children) {
                if ($card.Visibility -eq [System.Windows.Visibility]::Visible) { $noneVisible++ }
            }
        }
        $notice = ($sync.EmptyPageNotice.Visibility -eq [System.Windows.Visibility]::Visible)

        $sync.SearchBox.Text = ''
        $restored = 0
        foreach ($section in $sync.CardSections['System']) {
            foreach ($card in $section.Body.Children) {
                if ($card.Visibility -eq [System.Windows.Visibility]::Visible) { $restored++ }
            }
        }
        $ok = $okJunk -and ($noneVisible -eq 0) -and $notice -and ($restored -eq $all)
        Add-Check 'search: filter narrows, junk clears, notice appears' $ok (
            "'clean' shows $visible of $all; no-match shows $noneVisible (notice=$notice); cleared shows $restored")
    }

    # ---- Software chips -----------------------------------------------------
    Invoke-Step 'chips: each group chip filters the grid' {
        foreach ($b in $sync.NavPanel.Children) { if ($b.Uid -eq 'Software') { Invoke-Click $b } }

        $chips = @($sync.SoftwareChips.Children)
        $bad = @()
        foreach ($chip in $chips) {
            Invoke-Click $chip
            $wanted = [string]$chip.Uid
            if ($wanted -eq '') { $wanted = $null }
            $shown = 0
            foreach ($tile in @(Get-SoftwareTiles -Sync $sync)) {
                if ($tile.Visibility -eq [System.Windows.Visibility]::Visible) { $shown++ }
            }
            $expected = @(Get-FmkModuleKeys -Category 'Software').Count
            if ($wanted) { $expected = @(Get-FmkModuleKeys -Category 'Software' | Where-Object { $ModuleMeta[$_].Group -eq $wanted }).Count }
            $selectedOk = ($sync.SoftwareGroup -eq $wanted)
            if (-not ($selectedOk -and ($shown -eq $expected))) {
                $bad += "$(if ($wanted) { $wanted } else { 'All' }): showed $shown, expected $expected"
            }
        }
        # Back to All for the remaining checks.
        foreach ($chip in $chips) { if ($chip.Uid -eq '') { Invoke-Click $chip } }
        Add-Check 'chips: each group chip filters the grid' ($bad.Count -eq 0) "$($chips.Count) chips; $($bad -join '; ')"
    }

    # ---- Software tiles: select / deselect ----------------------------------
    Invoke-Step 'layout: List is default and Grid/List toggle rebuilds the page' {
        $bad = @()
        foreach ($category in $FmkCategories) {
            $listBtn = Get-ViewButton -Sync $sync -Category $category -Mode 'List'
            $gridBtn = Get-ViewButton -Sync $sync -Category $category -Mode 'Grid'
            if (-not $listBtn -or -not $gridBtn) { $bad += "$category missing toggle"; continue }
            if ($listBtn.Tag -ne 'active') { $bad += "$category List not active by default" }
        }
        foreach ($b in $sync.NavPanel.Children) { if ($b.Uid -eq 'System') { Invoke-Click $b } }
        Invoke-Click (Get-ViewButton -Sync $sync -Category 'System' -Mode 'Grid')
        $gridCards = @()
        foreach ($section in $sync.CardSections['System']) { $gridCards += @($section.Body.Children) }
        # Non-Software grid cards are fixed-size Borders with their own action
        # button, so the layout is identified by the tile width, not by type.
        $allGrid = (@($gridCards | Where-Object { $_.Width -eq 176 }).Count -eq $gridCards.Count)
        Invoke-Click (Get-ViewButton -Sync $sync -Category 'System' -Mode 'List')
        $listCards = @()
        foreach ($section in $sync.CardSections['System']) { $listCards += @($section.Body.Children) }
        $allList = (@($listCards | Where-Object { [double]::IsNaN($_.Width) }).Count -eq $listCards.Count)
        $tagsOk = ((Get-ViewButton -Sync $sync -Category 'System' -Mode 'List').Tag -eq 'active')
        $ok = ($bad.Count -eq 0) -and $allGrid -and $allList -and $tagsOk
        Add-Check 'layout: List is default and Grid/List toggle rebuilds the page' $ok (
            "pages=$($FmkCategories.Count); gridButtons=$allGrid listRows=$allList activeTag=$tagsOk; $($bad -join '; ')")
    }

    Invoke-Step 'tiles: every tile toggles selection' {
        foreach ($b in $sync.NavPanel.Children) { if ($b.Uid -eq 'Software') { Invoke-Click $b } }
        Invoke-Click (Get-ViewButton -Sync $sync -Category 'Software' -Mode 'Grid')
        $tiles = @(Get-SoftwareTiles -Sync $sync)
        $expected = @(Get-FmkModuleKeys -Category 'Software').Count
        $bad = @()
        foreach ($tile in $tiles) {
            Invoke-Click $tile
            $key = [string]$tile.Uid
            if (-not $sync.SoftwareSelection.Contains($key)) { $bad += "select failed: $key" }
            elseif ($tile.Tag -ne 'selected') { $bad += "no selected marker: $key" }
            elseif ($tile.ToolTip -notmatch 'click to deselect') { $bad += "tooltip not updated: $key" }
            Invoke-Click $tile
            if ($sync.SoftwareSelection.Contains($key)) { $bad += "deselect failed: $key" }
            elseif ($null -ne $tile.Tag) { $bad += "marker stuck: $key" }
        }
        $ok = ($bad.Count -eq 0) -and ($tiles.Count -eq $expected) -and ($sync.SoftwareSelection.Count -eq 0)
        Add-Check 'tiles: every tile toggles selection' $ok "$($tiles.Count) tiles (expected $expected); $($bad -join '; ')"

        # Back to the default list layout, and verify the row selection path
        # (Select button + DataContext marker + retitled caption).
        Invoke-Click (Get-ViewButton -Sync $sync -Category 'Software' -Mode 'List')
        $rows = @(Get-SoftwareTiles -Sync $sync)
        $row = $rows | Where-Object { $_.Uid -eq 'Dev_Git' } | Select-Object -First 1
        Invoke-SoftwareSelect -Sync $sync -Key 'Dev_Git'
        $btn = @(Find-Buttons $row) | Where-Object { $_.Uid -eq 'Dev_Git|select' } | Select-Object -First 1
        $selectedOk = $sync.SoftwareSelection.Contains('Dev_Git') -and $row.DataContext -eq 'selected' -and $btn.Content -eq 'Selected'
        Invoke-SoftwareSelect -Sync $sync -Key 'Dev_Git'
        $clearedOk = (-not $sync.SoftwareSelection.Contains('Dev_Git')) -and ($null -eq $row.DataContext) -and $btn.Content -eq 'Select'
        Add-Check 'list rows: Select button toggles and shows state' ($selectedOk -and $clearedOk) (
            "$($rows.Count) rows; selected=$selectedOk cleared=$clearedOk")
    }

    # ---- Install Selected / Clear ------------------------------------------
    Invoke-Step 'action bar: enabled state follows the selection' {
        $okEmpty = (-not $sync.InstallSelectedButton.IsEnabled) -and (-not $sync.ClearSelectionButton.IsEnabled)
        $installText = [string]$sync.InstallSelectedButton.Content

        Invoke-SoftwareSelect -Sync $sync -Key 'Dev_Git'
        Invoke-SoftwareSelect -Sync $sync -Key 'App_Blender'
        $selText = [string]$sync.InstallSelectedButton.Content
        $okSel = $sync.InstallSelectedButton.IsEnabled -and ($sync.InstallSelectedButton.Content -match '\(2\)') -and
            ($sync.SelectionStatus.Text -match 'Git') -and ($sync.SelectionStatus.Text -match 'Blender')

        Invoke-Click $sync.ClearSelectionButton
        $okCleared = ($sync.SoftwareSelection.Count -eq 0) -and (-not $sync.InstallSelectedButton.IsEnabled)

        Add-Check 'action bar: enabled state follows the selection' ($okEmpty -and $okSel -and $okCleared) (
            "empty='$installText' disabled=$okEmpty; selected='$selText' ok=$okSel; cleared=$okCleared")
    }

    # ---- Queue: risk review cancel -----------------------------------------
    Invoke-Step 'queue: Medium items require the risk review (cancelled)' {
        foreach ($b in $sync.NavPanel.Children) { if ($b.Uid -eq 'Software') { Invoke-Click $b } }
        Invoke-SoftwareSelect -Sync $sync -Key 'Spicetify'
        Invoke-SoftwareSelect -Sync $sync -Key 'SpotX'
        $before = $ModuleResults.Count
        $dialogsBefore = $global:FmkTestDialogs.Count
        Invoke-Click $sync.InstallSelectedButton
        $reviewShown = ($global:FmkTestDialogs.Count -gt $dialogsBefore)
        $ranNothing = ($ModuleResults.Count -eq $before) -and (-not [bool]$sync.QueueRunning)
        Invoke-Click $sync.ClearSelectionButton
        Add-Check 'queue: Medium items require the risk review (cancelled)' ($reviewShown -and $ranNothing) (
            "review dialog=$reviewShown; nothing ran=$ranNothing; selected=$($sync.SoftwareSelection.Count) enabled=$($sync.InstallSelectedButton.IsEnabled) busy=$($sync.Busy)")
    }

    # ---- Queue: two unrated items complete --------------------------------
    Invoke-Step 'queue: two selected apps run in order' {
        foreach ($b in $sync.NavPanel.Children) { if ($b.Uid -eq 'Software') { Invoke-Click $b } }
        Invoke-SoftwareSelect -Sync $sync -Key 'Dev_Git'
        Invoke-SoftwareSelect -Sync $sync -Key 'App_Blender'
        Invoke-Click $sync.InstallSelectedButton
        $tail = Get-LogTail -Lines 80
        # The queue logs labels, not keys, so match the summary line only.
        $finished = @($tail | Where-Object { $_ -match 'Queue finished: 2 installed' })
        $results = @($ModuleResults | Where-Object { $_.Module -eq 'Dev_Git' -or $_.Module -eq 'App_Blender' })
        $okStates = ($results.Count -eq 2) -and (@($results | Where-Object { $_.Status -ne 'Success' }).Count -eq 0)
        $ok = $okStates -and (-not [bool]$sync.QueueRunning) -and (-not [bool]$sync.Busy) -and ($finished.Count -ge 1)
        Add-Check 'queue: two selected apps run in order' $ok (
            "results=$($results.Count) statuses=$((@($results | ForEach-Object { $_.Status })) -join ',') summary=$($finished.Count) queueRunning=$($sync.QueueRunning) busy=$($sync.Busy)")
        Invoke-Click $sync.ClearSelectionButton
    }

    # ---- Inline dropdowns --------------------------------------------------
    foreach ($key in @('GenP', 'Monkrus')) {
        Invoke-Step "dropdown: $key selection" {
            foreach ($b in $sync.NavPanel.Children) { if ($b.Uid -eq 'Activation') { Invoke-Click $b } }
            $combo = $null
            foreach ($section in $sync.CardSections['Activation']) {
                foreach ($card in $section.Body.Children) {
                    if ($card.Uid -ne $key) { continue }
                    foreach ($el in @(Find-Combo $card)) { $combo = $el }
                }
            }
            if (-not $combo) { throw "no dropdown on the $key card" }
            $count = $combo.Items.Count
            $combo.SelectedIndex = 1
            $expected = [string]$combo.Items[1].Url
            $parked = [string]$sync["Selection_$key"]
            Add-Check "dropdown: $key selection" (($count -gt 1) -and ($parked -eq $expected)) (
                "$count items; parked '$parked' expected '$expected'")
        }
    }

    # ---- Row cards on the non-grid pages -----------------------------------
    $expectedOutcomes = @{
        MAS            = 'Canceled'
        IAS            = 'Canceled'
        GenP           = 'Canceled'
        Monkrus        = 'Canceled'
        # Clear FreeMixKit Cache also asks first, so a cancelled confirm is the
        # correct result here; without this entry the check read the empty
        # result of a cancelled dialog as a wiring failure.
        ClearCache     = 'Canceled'
    }
    foreach ($category in @('System', 'Utilities', 'Activation', 'About')) {
        foreach ($section in $sync.CardSections[$category]) {
            foreach ($card in $section.Body.Children) {
                $key = [string]$card.Uid
                $label = [string]$ModuleMeta[$key].Label
                Invoke-Step "button: $key ($label)" {
                    foreach ($b in $sync.NavPanel.Children) { if ($b.Uid -eq $category) { Invoke-Click $b } }
                    $btn = Get-CardActionButton -Card $card -Key $key
                    if (-not $btn) { throw 'no action button found on the card' }
                    $before = $ModuleResults.Count
                    $dialogsBefore = $global:FmkTestDialogs.Count
                    Invoke-Click $btn
                    $new = @($ModuleResults | Where-Object { $_.Module -eq $key })
                    $status = if ($new.Count -gt 0) { [string]$new[$new.Count - 1].Status } else { '' }
                    $message = if ($new.Count -gt 0) { [string]$new[$new.Count - 1].Message } else { '' }
                    $prompted = ($global:FmkTestDialogs.Count -gt $dialogsBefore)
                    $want = $null
                    if ($expectedOutcomes.ContainsKey($key)) { $want = $expectedOutcomes[$key] }
                    $idle = (-not [bool]$sync.Busy) -and (-not [bool]$sync.QueueRunning)
                    if ($want -eq 'Canceled') {
                        # A canceled confirmation returns before the result
                        # bookkeeping, so the evidence is the prompt itself plus
                        # no new result row and an idle UI.
                        $ok = $prompted -and ($ModuleResults.Count -eq $before) -and $idle
                        Add-Check "button: $key ($label)" $ok "confirm prompt=$prompted; no run=$($ModuleResults.Count -eq $before); button='$($btn.Content)'"
                        return
                    }
                    $ok = ($new.Count -gt 0) -and $idle
                    if ($ok) {
                        # A stub run either succeeds, or fails on a post-check /
                        # network gate that has nothing to do with the wiring.
                        $ok = ($status -eq 'Success') -or
                            ($status -eq 'Failed' -and $message -match 'Post-check failed|Network is required|non-zero exit')
                    }
                    Add-Check "button: $key ($label)" $ok "status=$status message=$message button='$($btn.Content)'"
                }
            }
        }
    }

    # ---- chrome buttons ----------------------------------------------------
    Invoke-Step 'chrome: Risk ratings? opens the explainer' {
        $before = $global:FmkTestDialogs.Count
        Invoke-Click $sync.GlobalRiskHelpButton
        $opened = ($global:FmkTestDialogs.Count -gt $before)
        Add-Check 'chrome: Risk ratings? opens the explainer' $opened "dialogs=$($global:FmkTestDialogs.Count)"
    }

    Invoke-Step 'chrome: output pane toggle' {
        $row = $sync.RootGrid.RowDefinitions[2]
        $start = $row.Height.Value
        Invoke-Click $sync.LogToggle
        $afterFirst = $row.Height.Value
        Invoke-Click $sync.LogToggle
        $afterSecond = $row.Height.Value
        $ok = ($afterFirst -ne $start) -and ($afterSecond -eq $start)
        Add-Check 'chrome: output pane toggle' $ok "heights: $start -> $afterFirst -> $afterSecond"
    }

    Invoke-Step 'chrome: Stop task sets the cancel flag' {
        $sync.Busy = $true
        Set-FmkBusy -Busy $true -Text 'button test'
        $visible = $sync.TaskCancelButton.Visibility
        Invoke-Click $sync.TaskCancelButton
        $flagged = [bool]$sync.CancelRequested
        $label = [string]$sync.TaskCancelButton.Content
        Set-FmkBusy -Busy $false
        $sync.Busy = $false
        $sync.CancelRequested = $false
        $ok = ($visible -eq [System.Windows.Visibility]::Visible) -and $flagged -and ($label -eq 'Stopping...')
        Add-Check 'chrome: Stop task sets the cancel flag' $ok "visible=$visible flagged=$flagged label='$label'"
    }

    # ---- About support buttons --------------------------------------------
    Invoke-Step 'about: support buttons exist and their bodies work' {
        $buttons = @(Find-Buttons $window.FindName('cards_About'))
        $issue = $buttons | Where-Object { [string]$_.Content -eq 'Report an Issue' }
        $share = $buttons | Where-Object { [string]$_.Content -eq 'Share Logs' }
        $urlOk = (Get-FmkIssuesUrl) -eq "$FmkRepoUrl/issues"
        $tempFile = Join-Path $env:TEMP 'fmk-share-logs-selftest.txt'
        [void](Export-FmkDiagnosticLog -SessionLog @('line one') -Results @($ModuleResults | Select-Object -First 2) -SavePath $tempFile)
        $shared = (Test-Path -LiteralPath $tempFile) -and ((Get-Content -LiteralPath $tempFile -Raw) -match 'FreeMixKit diagnostic log')
        Remove-Item -LiteralPath $tempFile -Force -ErrorAction SilentlyContinue
        $ok = [bool]$issue -and [bool]$share -and $urlOk -and $shared
        Add-Check 'about: support buttons exist and their bodies work' $ok (
            "issue=$([bool]$issue) share=$([bool]$share) url=$urlOk export=$shared (clicks skipped: browser + native Save dialog)")
        Add-Note 'Report an Issue and Share Logs were not clicked: the only observable effect is a browser tab / native Save dialog.'
    }
}

function Find-Combo {
    <# Every ComboBox below an element. #>
    param($Element)
    $found = @()
    if ($null -eq $Element) { return $found }
    if ($Element -is [System.Windows.Controls.ComboBox]) { $found += $Element }
    if ($Element -is [System.Windows.Controls.Panel]) {
        foreach ($child in $Element.Children) { $found += @(Find-Combo $child) }
    }
    elseif ($Element -is [System.Windows.Controls.Border]) {
        if ($Element.Child) { $found += @(Find-Combo $Element.Child) }
    }
    elseif ($Element -is [System.Windows.Controls.ContentControl]) {
        if ($Element.Content -is [System.Windows.UIElement]) { $found += @(Find-Combo $Element.Content) }
    }
    return $found
}

# --- 4. modal auto-close ------------------------------------------------------
# Runs inside whatever message loop is active, including a modal dialog's own,
# so a click that opens a confirmation does not hang the sweep. Every dialog it
# closes is recorded: that is the evidence the click reached the prompt.
$autoClose = New-Object System.Windows.Threading.DispatcherTimer
$autoClose.Interval = [TimeSpan]::FromMilliseconds(150)
[void]$autoClose.Add_Tick({
        $s = $global:sync
        if (-not $s) { return }
        $dlg = $s.Dialog
        if ($dlg -and $dlg.IsLoaded -and $dlg.IsVisible) {
            try { $global:FmkTestDialogs.Add([string]$dlg.Title) } catch { }
            try { $s.DialogResult = $false; $dlg.Close() } catch { }
        }
    })

# --- 5. boot the window, run the sweep, close it -----------------------------
$global:FmkTestPhase = 'waiting'
$runner = New-Object System.Windows.Threading.DispatcherTimer
$runner.Interval = [TimeSpan]::FromMilliseconds(300)
[void]$runner.Add_Tick({
        if ($global:FmkTestPhase -ne 'waiting') { return }
        $s = $global:sync
        if (-not $s -or -not $s.FmkWindow -or -not $s.FmkWindow.IsLoaded) { return }
        $global:FmkTestPhase = 'running'
        $global:FmkTestRunner.Stop()
        try { Run-FmkButtonTests }
        catch { Add-Check 'harness: sweep completed' $false "THREW: $($_.Exception.Message)" }
        try { $s.FmkWindow.Close() } catch { }
        $global:FmkTestPhase = 'done'
    })
$global:FmkTestRunner = $runner

$autoClose.Start()
$runner.Start()

$bootError = ''
try {
    Initialize-FmkUi -Xaml $fmkXamlSource -Version $AppVersion -IconPath ''
}
catch {
    $bootError = $_.Exception.Message
}
finally {
    $autoClose.Stop()
    $runner.Stop()
}

Add-Check 'harness: window booted and the sweep ran' ($global:FmkTestPhase -eq 'done' -and -not $bootError) (
    "phase=$($global:FmkTestPhase) bootError=$bootError")

# --- 6. shutdown path -------------------------------------------------------
Invoke-Step 'close: window state and session results written' {
    $statePath = Join-Path $DataRoot 'ui-state.json'
    $stateOk = (Test-Path -LiteralPath $statePath)
    $csvOk = $false
    try {
        $csv = Get-ChildItem -LiteralPath $DataLogs -Filter 'FreeMixKit_ModuleResults_*.csv' -ErrorAction Stop |
            Sort-Object LastWriteTime -Descending | Select-Object -First 1
        if ($csv -and $csv.LastWriteTime -gt (Get-Date).AddMinutes(-10)) { $csvOk = $true }
    }
    catch { }
    Add-Check 'close: window state and session results written' ($stateOk -and $csvOk) "ui-state.json=$stateOk results csv=$csvOk"
}

# --- 7. report --------------------------------------------------------------
$passed = @($script:rows | Where-Object { $_.Ok }).Count
$failed = @($script:rows | Where-Object { -not $_.Ok })

$report = New-Object System.Collections.Generic.List[string]
[void]$report.Add('FreeMixKit button sweep')
[void]$report.Add("Built script: $builtScript")
[void]$report.Add("Stubbed module runspaces: $stubPath")
[void]$report.Add("Started: $((Get-Date).ToString('yyyy-MM-dd HH:mm:ss'))")
[void]$report.Add("Checks: $($script:rows.Count)   passed: $passed   failed: $($failed.Count)")
[void]$report.Add('')
[void]$report.Add('--- dialogs opened by clicks ---')
if ($global:FmkTestDialogs.Count -eq 0) { [void]$report.Add('(none)') }
foreach ($d in $global:FmkTestDialogs) { [void]$report.Add("  $d") }
[void]$report.Add('')
if ($failed.Count -gt 0) {
    [void]$report.Add('--- FAILED ---')
    foreach ($f in $failed) { [void]$report.Add("FAIL  $($f.Test) | $($f.Detail)") }
    [void]$report.Add('')
}
[void]$report.Add('--- every check ---')
foreach ($r in $script:rows) {
    $tag = if ($r.Ok) { 'PASS' } else { 'FAIL' }
    [void]$report.Add("$tag  $($r.Test) | $($r.Detail)")
}
if ($script:notes.Count -gt 0) {
    [void]$report.Add('')
    [void]$report.Add('--- notes ---')
    foreach ($n in $script:notes) { [void]$report.Add($n) }
}

$reportDir = Split-Path -Parent $ReportPath
if ($reportDir -and -not (Test-Path -LiteralPath $reportDir)) {
    [void](New-Item -ItemType Directory -Path $reportDir -Force)
}
$report | Set-Content -LiteralPath $ReportPath -Encoding UTF8

$report | ForEach-Object { Write-Host $_ }
Write-Host ''
Write-Host "Report written to $ReportPath" -ForegroundColor DarkGray

if ($failed.Count -gt 0) { exit 1 }
exit 0
