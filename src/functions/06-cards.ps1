# ==============================================================================
# NAVIGATION AND CONTENT CARDS
# ==============================================================================
# Every card is generated from $ModuleMeta, so the registry stays the single
# source of truth for what appears in the UI.
#
# A page is one or more sections. Each section is a body panel, optionally
# preceded by a group heading, and the body is either
#
#   * a WrapPanel of fixed-size cards -- Grid mode, chosen per page in the
#     toolbar and stored in $Sync.Layouts; or
#   * a StackPanel of list rows -- List mode, the default.
#
# Build-FmkCategoryCards is the only builder; the layout switch and the
# Software sort change both call it again rather than maintaining a second
# rendering path. The task pages keep one section per registry Group; Software
# is a single continuous section so the grid never ends each category with a
# partial row.
#
# Both forms carry the module key in Uid. List rows keep the search haystack in
# Tag; Software's grid tiles keep it in DataContext (Tag is the selection
# marker) and its list rows keep the marker in DataContext instead, so
# filtering treats all of them identically.
#
# Click handlers read their inputs from the sender ($this) and from
# $global:sync. They deliberately never close over function-locals, because
# PowerShell scriptblocks do not capture the scope they were created in -- a
# `$key` referenced inside Add_Click would resolve to nothing at click time.
#
# The StackPanel holding a page's cards is called $cardPanel, not $host. "Host"
# is the obvious name for it and that is exactly the problem: variable names are
# case-insensitive, so $host is $Host, the read-only automatic variable, and the
# assignment throws at runtime. Compile.ps1 now rejects assignments to automatic
# variables outright.

# Sidebar order. Utilities leads because its fixes are the everyday actions;
# System maintenance follows, then the install catalogue, then the appearance
# page. Each name must match a Category in registry.ps1 and a "page_<name>"
# element in ui.xaml; Compile.ps1 enforces this.
$FmkCategories = @('Utilities', 'System', 'Software', 'Personalization', 'Activation', 'About')

# Every card page supports List (compact rows, default) and Grid (logo tiles).
# The choice is per page and persists in ui-state.json. Software's tiles are
# selection surfaces for the install queue; the other pages' grid tiles carry
# their normal action button.
$FmkLayoutModes = @('List', 'Grid')

# Software sort orders, in the order they appear in the toolbar dropdown.
# All three are deterministic facts from the registry; installed/update sorts
# are deliberately absent because they would need a winget query per launch.
$FmkSoftwareSorts = @('NameAZ', 'NameZA', 'Category')
$FmkSoftwareSortLabels = @('Name (A-Z)', 'Name (Z-A)', 'Category')

# Tile metrics. Every tile sets its own Width/Height to these, so all tiles come
# out the same size, the columns line up regardless of how long a name or
# description is, and the WrapPanel reflows to the page width on its own (the
# page's ScrollViewer has horizontal scrolling disabled, which is what makes the
# panel wrap instead of growing a scrollbar).
#
# The size sits on the tile rather than on the panel as WrapPanel.ItemWidth /
# ItemHeight, and that is load-bearing. ItemWidth/ItemHeight are applied to every
# child unconditionally, Collapsed ones included: a tile the search has filtered
# out keeps a full-size empty slot, so the survivors stay in their original
# columns and the grid fills up with holes. A Collapsed Border measures to
# nothing, so a tile carrying its own size drops out of the layout entirely and
# the rest close up behind it. Never set ItemWidth/ItemHeight here.
#
# The margin lies outside Width/Height: it is the gutter between neighbours and
# at the panel edges.
#
# Compact launcher sizing: the tile is a single clickable surface with no inner
# button, so the height budget covers the logo, the name, and the description
# only. The mark is deliberately large against the tile (26px art in a 38px box
# on a 152px tile) so icons stay recognizable at five columns.
$FmkTileWidth = 144
$FmkTileHeight = 122
$FmkTileMargin = 5
$FmkLogoSize = 24

# Content height budget inside a tile, in device-independent pixels, with the
# TileButton template's 6px padding on each side already subtracted -- the tile
# is 122 tall, so 110 is available:
#
#     34  logo box      (24px art)
#      4  gap
#     32  name          (two lines at 12px)
#      3  gap
#     30  description   (two lines at 11px)
#    ---
#    103, against 110 available -- the remainder is slack for descenders and
#    the risk-badge overlay, which floats above the content and shifts nothing.
#
# Compact on purpose: a full Software catalogue has to be browsed with as
# little scrolling as possible, so each row is 18px shorter than the previous
# 140px tile while both text lines stay unclipped.
#
# A name longer than two lines or a description longer than two is clipped
# (with an ellipsis) rather than allowed to stretch the tile, which is what
# keeps the grid regular. Keep Software descriptions under about 48 characters
# and labels under about 24.
$FmkTileNameHeight = 32
$FmkTileDescriptionHeight = 30

function Get-FmkModuleKeys {
    <# Module keys for a category, in registration order. #>
    param([Parameter(Mandatory)][string]$Category)

    $keys = @()
    foreach ($key in $ModuleMeta.Keys) {
        if ($ModuleMeta[$key].Category -eq $Category) { $keys += $key }
    }
    return $keys
}

function Test-FmkGridCategory {
    <# True when the page is currently in Grid mode. #>
    param(
        [Parameter(Mandatory)][string]$Category,
        $Sync = $null
    )
    if (-not $Sync) { $Sync = $global:sync }
    return ((Get-FmkLayoutMode -Category $Category -Sync $Sync) -eq 'Grid')
}

function Get-FmkLayoutMode {
    <# Saved List/Grid choice for a page; List when nothing was saved. #>
    param(
        [Parameter(Mandatory)][string]$Category,
        [Parameter(Mandatory)]$Sync
    )
    $mode = 'List'
    if ($Sync.Layouts -and $Sync.Layouts.ContainsKey($Category)) {
        $mode = [string]$Sync.Layouts[$Category]
    }
    if ($FmkLayoutModes -notcontains $mode) { $mode = 'List' }
    return $mode
}

function Get-FmkOrderedKeys {
    <# Module keys for a page in display order. #>
    param(
        [Parameter(Mandatory)][string]$Category,
        [Parameter(Mandatory)]$Sync
    )

    $keys = @(Get-FmkModuleKeys -Category $Category)
    if ($Category -ne 'Software') { return $keys }

    switch ([string]$Sync.SoftwareSortKey) {
        'NameZA' { return @($keys | Sort-Object -Property @{ Expression = { [string]$ModuleMeta[$_].Label } } -Descending) }
        'Category' { return @($keys | Sort-Object -Property @{ Expression = { [string]$ModuleMeta[$_].Group } }, @{ Expression = { [string]$ModuleMeta[$_].Label } }) }
        default { return @($keys | Sort-Object -Property @{ Expression = { [string]$ModuleMeta[$_].Label } }) }
    }
}

function Test-FmkLowContrast {
    <#
        True when two colors are too close together to tell apart.

        Used to decide whether a brand mark's own colour is legible against the
        card it is drawn on. The threshold is deliberately loose: a brand colour
        is a deliberate choice and worth keeping even when it is low contrast, so
        this only fires when a mark is effectively invisible against the card.
    #>
    param(
        [Parameter(Mandatory)][string]$Foreground,
        [Parameter(Mandatory)][string]$Background,
        [double]$Minimum = 1.8
    )

    $lumA = Get-FmkLuminance -Hex $Foreground
    $lumB = Get-FmkLuminance -Hex $Background
    $high = [Math]::Max($lumA, $lumB)
    $low = [Math]::Min($lumA, $lumB)
    return ((($high + 0.05) / ($low + 0.05)) -lt $Minimum)
}

function Get-FmkLuminance {
    <# WCAG relative luminance of a #rrggbb color, 0 (black) to 1 (white). #>
    param([Parameter(Mandatory)][string]$Hex)

    $hexValue = $Hex.TrimStart('#')
    if ($hexValue.Length -ne 6) { return 0 }

    $linear = foreach ($offset in 0, 2, 4) {
        $channel = [Convert]::ToInt32($hexValue.Substring($offset, 2), 16) / 255
        if ($channel -le 0.03928) { $channel / 12.92 }
        else { [Math]::Pow((($channel + 0.055) / 1.055), 2.4) }
    }

    return (0.2126 * $linear[0]) + (0.7152 * $linear[1]) + (0.0722 * $linear[2])
}

function Get-FmkInitials {
    <# Fallback mark for a module with no logo: initials on a neutral tile. #>
    param([Parameter(Mandatory)][string]$Text)

    $words = @([regex]::Matches($Text, '[A-Za-z0-9]\S*') | ForEach-Object { $_.Value })
    if ($words.Count -eq 0) { return '?' }
    if ($words.Count -eq 1) { return $words[0].Substring(0, [Math]::Min(2, $words[0].Length)).ToUpperInvariant() }
    return (($words[0].Substring(0, 1)) + ($words[1].Substring(0, 1))).ToUpperInvariant()
}

function New-FmkLogoPath {
    <#
        One vector mark at tile-icon size. $null when the data does not parse,
        so a corrupt entry degrades to the monogram path instead of throwing
        during card construction.
    #>
    param(
        [Parameter(Mandatory)][string]$Data,
        [Parameter(Mandatory)]$Sync
    )

    try {
        $path = New-Object System.Windows.Shapes.Path
        # "F1 " is the path mini-language's fill-rule prefix (non-zero). SVG
        # defaults to non-zero and the marks are authored for it, but WPF's
        # parser defaults to even-odd -- which punches holes through the parts of
        # a mark that are meant to be solid, such as Node.js's hexagon.
        $path.Data = [System.Windows.Media.Geometry]::Parse("F1 $Data")
        # Uniform stretch scales each mark's own coordinate space to the box, so
        # an icon authored on a 24x24 grid and one on a 128x128 grid come out the
        # same size.
        $path.Stretch = [System.Windows.Media.Stretch]::Uniform
        $path.Width = $FmkLogoSize
        $path.Height = $FmkLogoSize
        $path.HorizontalAlignment = [System.Windows.HorizontalAlignment]::Center
        $path.VerticalAlignment = [System.Windows.VerticalAlignment]::Center
        return $path
    }
    catch {
        return $null
    }
}

function New-FmkLogoShapes {
    <#
        Renders a multi-part mark (several filled or stroked sub-paths on one
        shared authoring grid) into a square Viewbox, or $null when nothing
        usable came out of it.

        The sub-paths share ONE coordinate system, which is not necessarily
        24x24 (Vesktop is authored on 1024). The union of every sub-path's
        bounds becomes the canvas and each path is translated into it, so the
        layers keep their relative positions and scale together. Giving each
        sub-path its own Stretch=Uniform box used to let DirectX's cross outgrow
        its hexagon and drew a 1024-unit mark entirely outside the tile.

        Shared by the card tiles and the available-updates list.
    #>
    param($Shapes, [double]$Size)

    $geometries = New-Object System.Collections.ArrayList
    foreach ($shape in @($Shapes)) {
        try { [void]$geometries.Add([System.Windows.Media.Geometry]::Parse("F1 $([string]$shape.Data)")) }
        catch { [void]$geometries.Add($null) }
    }

    $union = [System.Windows.Rect]::Empty
    foreach ($geometry in $geometries) {
        if ($geometry) {
            if ($union.IsEmpty) { $union = $geometry.Bounds } else { $union.Union($geometry.Bounds) }
        }
    }
    if ($union.IsEmpty -or $union.Width -le 0 -or $union.Height -le 0) { return $null }

    $canvas = New-Object System.Windows.Controls.Canvas
    $canvas.Width = $union.Width
    $canvas.Height = $union.Height
    $canvas.ClipToBounds = $true
    $index = 0
    foreach ($shape in @($Shapes)) {
        $geometry = $geometries[$index]
        $index++
        if (-not $geometry) { continue }
        try {
            $sub = New-Object System.Windows.Shapes.Path
            $sub.Data = $geometry
            $sub.Stretch = [System.Windows.Media.Stretch]::None
            $sub.RenderTransform = New-Object System.Windows.Media.TranslateTransform(-$union.X, -$union.Y)
            if ($shape.ContainsKey('Fill') -and $shape.Fill) {
                $sub.Fill = (New-Object System.Windows.Media.BrushConverter).ConvertFromString([string]$shape.Fill)
            }
            else { $sub.Fill = [System.Windows.Media.Brushes]::Transparent }
            if ($shape.ContainsKey('Stroke') -and $shape.Stroke) {
                $sub.Stroke = (New-Object System.Windows.Media.BrushConverter).ConvertFromString([string]$shape.Stroke)
                $sub.StrokeThickness = [double]$shape.StrokeThickness
                $sub.StrokeStartLineCap = [System.Windows.Media.PenLineCap]::Round
                $sub.StrokeEndLineCap = [System.Windows.Media.PenLineCap]::Round
            }
            [void]$canvas.Children.Add($sub)
        }
        catch { }
    }
    if ($canvas.Children.Count -eq 0) { return $null }

    $view = New-Object System.Windows.Controls.Viewbox
    $view.Width = $Size
    $view.Height = $Size
    $view.Stretch = [System.Windows.Media.Stretch]::Uniform
    $view.ClipToBounds = $true
    $view.Child = $canvas
    $view.HorizontalAlignment = [System.Windows.HorizontalAlignment]::Center
    $view.VerticalAlignment = [System.Windows.VerticalAlignment]::Center
    return $view
}

function New-FmkLogoBox {
    <#
        The square mark at the top of a tile.

        Four cases, in order: a brand mark drawn as vector path data; a shape
        set (one Path per element, for marks that are not a single flat shape);
        a cached download of the publisher's own raster icon; and a monogram
        where nothing is available yet. No mark stores image bytes in this
        repository. A module with no entry at all falls back to the label's
        initials, so a new registry entry never breaks the grid.
    #>
    param(
        [Parameter(Mandatory)][string]$Key,
        [Parameter(Mandatory)]$Meta,
        [Parameter(Mandatory)]$Sync
    )

    $box = New-Object System.Windows.Controls.Border
    $box.Style = $Sync.FmkWindow.FindResource('LogoBox')

    $entry = $null
    $logoKey = [string]$Meta.Logo
    if ($logoKey -and $FmkLogos.ContainsKey($logoKey)) { $entry = $FmkLogos[$logoKey] }

    if ($entry -and $entry.ContainsKey('Shapes')) {
        $view = New-FmkLogoShapes -Shapes $entry.Shapes -Size $FmkLogoSize
        if ($view) {
            $box.Child = $view
            return $box
        }
    }

    # A mark whose authentic form is raster art: draw the cached copy now, or
    # keep the monogram and let the prefetch pass repaint this tile when the
    # download lands. The UI never waits for the network.
    if ($logoKey -and $FmkRemoteLogos.ContainsKey($logoKey)) {
        $cached = Get-FmkCachedLogo -Id $logoKey
        if ($cached) {
            $box.Child = (New-FmkLogoImage -Bitmap $cached -Size $FmkLogoSize)
            return $box
        }
        Register-FmkLogoSlot -Id $logoKey -Target $box -Size $FmkLogoSize
    }

    if ($entry -and $entry.ContainsKey('Data')) {
        $fill = [string]$entry.Color

        # A mark drawn in the card's own colour is invisible. Substituting the
        # theme foreground rather than a hardcoded white is what keeps the
        # fallback correct on the light theme too, where the foreground is
        # dark and a dark mark must stay dark.
        $palette = $FmkThemes[$Sync.Theme]
        if ($palette -and (Test-FmkLowContrast -Foreground $fill -Background $palette['FmkCard'])) {
            $fill = $palette['FmkFg']
        }

        $path = New-FmkLogoPath -Data ([string]$entry.Data) -Sync $Sync
        if ($path) {
            $path.Fill = (New-Object System.Windows.Media.BrushConverter).ConvertFromString($fill)
            $box.Child = $path
            return $box
        }
    }

    $text = New-Object System.Windows.Controls.TextBlock
    $text.Text = if ($entry -and $entry.ContainsKey('Mono')) {
        [string]$entry.Mono
    }
    else {
        Get-FmkInitials -Text $Meta.Label
    }
    $text.FontSize = 15
    $text.FontWeight = [System.Windows.FontWeights]::Bold
    $text.HorizontalAlignment = [System.Windows.HorizontalAlignment]::Center
    $text.VerticalAlignment = [System.Windows.VerticalAlignment]::Center
    if ($Sync.FmkWindow.Resources.Contains('FmkLabel')) {
        $text.Foreground = $Sync.FmkWindow.Resources['FmkLabel']
    }

    $box.Child = $text
    return $box
}

function Get-FmkMetaDetail {
    <#
        Optional live second line under a card's description, produced by the
        registry's DetailProvider (currently the cache card's size). Absent for
        every other module, and a provider that throws is simply skipped: a
        detail line must never stop a card from being built.
    #>
    param($Meta)

    if (-not $Meta) { return '' }
    $provider = $null
    try {
        if ($Meta.Contains('DetailProvider')) { $provider = $Meta['DetailProvider'] }
    }
    catch { $provider = $null }
    if (-not $provider) { return '' }
    try {
        $value = & $provider
        if ($null -eq $value) { return '' }
        return [string]$value
    }
    catch {
        return ''
    }
}

function Update-FmkWingetChoices {
    <#
        Rebuilds the WinGet dropdown from what the last discovery actually
        found, so upgrading a single package is a real choice instead of a
        guessed name. Runs on the UI thread (called right after a task ends).
        The current mode stays selected; "Upgrade selected package" is only
        useful once the per-package entries exist.
    #>
    param($Sync = $null)

    if (-not $Sync) { $Sync = $global:sync }
    if (-not $Sync) { return }

    $combo = $null
    try { if ($Sync.ContainsKey('Combo_WingetUpgrade')) { $combo = $Sync['Combo_WingetUpgrade'] } } catch { $combo = $null }
    if (-not $combo) { return }

    $updates = @()
    try { if ($Sync.ContainsKey('WingetUpdates')) { $updates = @($Sync['WingetUpdates']) } } catch { $updates = @() }
    if ($updates.Count -eq 0) { return }

    $currentMode = ''
    try { $currentMode = [string]$Sync['Selection_WingetUpgrade'] } catch { $currentMode = '' }

    $items = New-Object System.Collections.ArrayList
    [void]$items.Add([pscustomobject]@{ Name = 'List available updates'; Url = 'List' })
    [void]$items.Add([pscustomobject]@{ Name = 'Upgrade all available'; Url = 'All' })
    foreach ($u in $updates) {
        $label = if ($u.Available) { "$($u.Name) -> $($u.Available)" } else { [string]$u.Name }
        if ($label.Length -gt 48) { $label = $label.Substring(0, 45) + '...' }
        [void]$items.Add([pscustomobject]@{ Name = "Upgrade: $label"; Url = [string]$u.Id })
    }

    $combo.Items.Clear()
    foreach ($item in $items) { [void]$combo.Items.Add($item) }

    $index = 0
    if ($currentMode) {
        for ($i = 0; $i -lt $combo.Items.Count; $i++) {
            if ([string]$combo.Items[$i].Url -eq $currentMode) { $index = $i; break }
        }
    }
    $combo.SelectedIndex = $index
}

function Update-FmkCardDetails {
    <#
        Refreshes every DetailProvider line on a page without rebuilding it, so
        the cache size is current when About is opened and immediately after a
        cleanup, with no polling timer and no reflow of the card list.
    #>
    param([Parameter(Mandatory)][string]$Category, $Sync = $null)

    if (-not $Sync) { $Sync = $global:sync }
    if (-not $Sync -or -not $Sync.CardSections) { return }
    $sections = $Sync.CardSections[$Category]
    if (-not $sections) { return }

    foreach ($section in $sections) {
        foreach ($card in $section.Body.Children) {
            try {
                if (-not $card.Resources.Contains('FmkDetailText')) { continue }
                $textBlock = $card.Resources['FmkDetailText']
                $meta = $ModuleMeta[$card.Uid]
                $detail = Get-FmkMetaDetail -Meta $meta
                $textBlock.Text = $detail
                $textBlock.Visibility = if ($detail) {
                    [System.Windows.Visibility]::Visible
                }
                else {
                    [System.Windows.Visibility]::Collapsed
                }
            }
            catch { }
        }
    }
}

function New-FmkRiskBadge {
    <#
        Low, Medium, and High each get a badge in their own theme color; None
        (and anything unknown) gets nothing. Visibility goes through
        Test-FmkRiskBadgeVisible so the rule lives in one testable place.
    #>
    param([Parameter(Mandatory)]$Meta, [Parameter(Mandatory)]$Sync)

    if (-not (Test-FmkRiskBadgeVisible -Risk ([string]$Meta.Risk))) { return $null }

    $resources = $Sync.FmkWindow.Resources
    $badge = New-Object System.Windows.Controls.Border
    $badge.Style = $Sync.FmkWindow.FindResource('Pill')

    $riskKey = if ($Meta.Risk -eq 'High') { 'FmkRiskHigh' }
    elseif ($Meta.Risk -eq 'Medium') { 'FmkRiskMed' }
    else { 'FmkRiskLow' }
    if ($resources.Contains($riskKey)) { $badge.Background = $resources[$riskKey] }

    $badgeText = New-Object System.Windows.Controls.TextBlock
    $badgeText.Text = $Meta.Risk
    $badgeText.FontSize = 9
    $badgeText.FontWeight = [System.Windows.FontWeights]::SemiBold
    # FmkBg rather than white: the risk fills are bright in the dark theme and
    # dark in the light one, and FmkBg is the inverse of both, so one lookup
    # gives readable text either way. Hardcoded white was unreadable on the
    # dark theme's amber (#FFC83D).
    if ($resources.Contains('FmkBg')) { $badgeText.Foreground = $resources['FmkBg'] }
    $badge.Child = $badgeText

    # Tooltip carries the full breakdown (dimensions, evidence, review date).
    # Get-FmkRiskTooltip lives in 08-risk.ps1; resolved at click time, so the
    # file order does not matter.
    try {
        $tip = Get-FmkRiskTooltip -Meta $Meta
        if ($tip) { $badge.ToolTip = $tip }
    }
    catch { }

    return $badge
}

function New-FmkActionButton {
    <#
        The action button on a list-card row. (Grid tiles are buttons
        themselves and carry no inner button.) Uid holds the module key and the
        click handler lives here, so every row dispatches identically; Tag
        is left free for the search haystack on the card itself.

        Every button is added to $Sync.RunButtons, which is what Set-FmkBusy
        walks to disable the whole UI while a module is in flight -- that is the
        first of the two things stopping a repeated click from starting a second
        install. The second is the re-entrancy guard in Invoke-FmkModule.
    #>
    param(
        [Parameter(Mandatory)][string]$Key,
        [Parameter(Mandatory)]$Meta,
        [Parameter(Mandatory)]$Sync,
        [Parameter(Mandatory)][string]$Caption
    )

    $run = New-Object System.Windows.Controls.Button
    $run.Content = $Caption
    $run.Style = $Sync.FmkWindow.FindResource('RunButton')
    $run.ToolTip = "$Caption $($Meta.Label)"
    $run.Uid = $Key
    # [void]: this must not put anything on the pipeline ahead of the caller's
    # return. Both ArrayList.Add and Add_Click return values.
    [void]$run.Add_Click({
            # Named in the log so it is always clear which component a click is
            # installing, including when the click is refused as a duplicate.
            # Muted: dispatch chatter, distinct from the operation's own output.
            Write-Log "Requested: $($this.ToolTip)" "Muted"
            [void](Invoke-FmkModule -ActionKey $this.Uid -Sync $global:sync)
        })
    [void]$Sync.RunButtons.Add($run)

    return $run
}

function New-FmkCard {
    <# A row card: title and description on the left, badge and action on the right. #>
    param(
        [Parameter(Mandatory)][string]$Key,
        [Parameter(Mandatory)]$Sync
    )

    $meta = $ModuleMeta[$Key]
    $resources = $Sync.FmkWindow.Resources

    $card = New-Object System.Windows.Controls.Border
    $card.Style = $Sync.FmkWindow.FindResource('Card')
    $card.Uid = $Key
    # Search haystack. Lowercased once here so filtering stays cheap.
    $card.Tag = ("$($meta.Label) $($meta.Description)").ToLowerInvariant()

    $grid = New-Object System.Windows.Controls.Grid
    $colLogo = New-Object System.Windows.Controls.ColumnDefinition
    $colLogo.Width = [System.Windows.GridLength]::Auto
    $colText = New-Object System.Windows.Controls.ColumnDefinition
    $colText.Width = New-Object System.Windows.GridLength(1, [System.Windows.GridUnitType]::Star)
    $colActions = New-Object System.Windows.Controls.ColumnDefinition
    $colActions.Width = [System.Windows.GridLength]::Auto
    [void]$grid.ColumnDefinitions.Add($colLogo)
    [void]$grid.ColumnDefinitions.Add($colText)
    [void]$grid.ColumnDefinitions.Add($colActions)

    # --- column 0: recognizable mark ----------------------------------------
    # Every card gets one, so a user scans by icon rather than by reading every
    # label. The same helper that draws software tiles draws these; a missing
    # asset falls back to initials instead of blocking construction.
    $logo = New-FmkLogoBox -Key $Key -Meta $meta -Sync $Sync
    $logo.VerticalAlignment = [System.Windows.VerticalAlignment]::Top
    $logo.Margin = New-Object System.Windows.Thickness(0, 1, 12, 0)
    [System.Windows.Controls.Grid]::SetColumn($logo, 0)
    [void]$grid.Children.Add($logo)

    # --- left: title + description -------------------------------------------
    $left = New-Object System.Windows.Controls.StackPanel

    $title = New-Object System.Windows.Controls.TextBlock
    $title.Text = $meta.Label
    # 13 matches WinUtil's AppEntryFontSize (13.2); the base size is 12.
    $title.FontSize = 13
    $title.FontWeight = [System.Windows.FontWeights]::SemiBold
    $title.TextWrapping = [System.Windows.TextWrapping]::Wrap
    [void]$left.Children.Add($title)

    $desc = New-Object System.Windows.Controls.TextBlock
    $desc.Text = $meta.Description
    $desc.FontSize = 12
    $desc.TextWrapping = [System.Windows.TextWrapping]::Wrap
    $desc.Margin = New-Object System.Windows.Thickness(0, 3, 0, 0)
    if ($resources.Contains('FmkFgMuted')) { $desc.Foreground = $resources['FmkFgMuted'] }
    [void]$left.Children.Add($desc)

    # Live detail line (cache size on About). Parked in the card's own resource
    # dictionary so Update-FmkCardDetails can rewrite it in place.
    $detail = Get-FmkMetaDetail -Meta $meta
    $detailBlock = New-Object System.Windows.Controls.TextBlock
    $detailBlock.FontFamily = 'Cascadia Mono, Consolas'
    $detailBlock.FontSize = 11
    $detailBlock.Margin = New-Object System.Windows.Thickness(0, 5, 0, 0)
    $detailBlock.Text = $detail
    $detailBlock.Visibility = if ($detail) { [System.Windows.Visibility]::Visible } else { [System.Windows.Visibility]::Collapsed }
    if ($resources.Contains('FmkFg')) { $detailBlock.Foreground = $resources['FmkFg'] }
    $card.Resources.Add('FmkDetailText', $detailBlock)
    [void]$left.Children.Add($detailBlock)

    [System.Windows.Controls.Grid]::SetColumn($left, 1)
    [void]$grid.Children.Add($left)

    # --- right: risk badge + action ------------------------------------------
    $right = New-Object System.Windows.Controls.StackPanel
    $right.Orientation = [System.Windows.Controls.Orientation]::Horizontal
    $right.VerticalAlignment = [System.Windows.VerticalAlignment]::Top
    $right.Margin = New-Object System.Windows.Thickness(16, 0, 0, 0)

    $badge = New-FmkRiskBadge -Meta $meta -Sync $Sync
    if ($badge) { [void]$right.Children.Add($badge) }

    # Inline option dropdown, only for registry entries that carry
    # DropdownItems. The chosen entry's Url is parked on $sync under
    # "Selection_<Key>", which is the channel the module body reads on the
    # background runspace (it shares this synchronized state). The popup is a
    # separate visual tree, so its colors come from the FmkComboBox /
    # FmkComboBoxItem styles rather than from anything set here.
    $dropdownItems = Get-ModuleMetaValue -ActionKey $Key -Name "DropdownItems" -DefaultValue $null
    if ($dropdownItems) {
        $combo = New-Object System.Windows.Controls.ComboBox
        $combo.Style = $Sync.FmkWindow.FindResource('FmkComboBox')
        $combo.ItemContainerStyle = $Sync.FmkWindow.FindResource('FmkComboBoxItem')
        $combo.Width = 200
        $combo.Uid = $Key
        $combo.ToolTip = "Choose an item, then click $($meta.ActionLabel)"
        $combo.ItemTemplate = $Sync.FmkWindow.FindResource('FmkDropdownItemTemplate')
        foreach ($entry in $dropdownItems) {
            [void]$combo.Items.Add([pscustomobject]@{ Name = [string]$entry.Name; Url = [string]$entry.Url })
        }
        # Event handlers read $this/$global:sync, never function-locals.
        [void]$combo.Add_SelectionChanged({
                if ($global:sync -and $this.SelectedItem) {
                    $global:sync["Selection_$($this.Uid)"] = $this.SelectedItem.Url
                }
            })
        $combo.SelectedIndex = 0
        # Prime the sync hashtable so the module sees a selection immediately
        if ($global:sync -and $combo.SelectedItem) {
            $global:sync["Selection_$Key"] = $combo.SelectedItem.Url
        }
        [void]$right.Children.Add($combo)
        # Parked so a run can repopulate the list it discovered (WinGet does
        # exactly this with the packages it found upgradable).
        try { $Sync["Combo_$Key"] = $combo } catch { }
    }

    [System.Windows.Controls.Grid]::SetColumn($right, 2)
    [void]$grid.Children.Add($right)

    # Software rows are selection surfaces for the install queue, exactly like
    # the grid tiles. The marker rides on DataContext (Tag holds the search
    # haystack) and the card style draws the selected border from it.
    if ($meta.Category -eq 'Software') {
        $selected = [bool]($Sync.SoftwareSelection -and $Sync.SoftwareSelection.Contains($Key))
        $card.DataContext = if ($selected) { 'selected' } else { $null }

        $select = New-Object System.Windows.Controls.Button
        $select.Style = $Sync.FmkWindow.FindResource('RunButton')
        $select.Content = if ($selected) { 'Selected' } else { 'Select' }
        $select.Uid = "$Key|select"
        $select.ToolTip = if ($selected) { "Deselect $($meta.Label)" } else { "Select $($meta.Label) for the install queue" }
        [void]$select.Add_Click({
                [void](Toggle-FmkSoftwareSelection -ActionKey (($this.Uid -split '\|')[0]) -Sync $global:sync)
            })
        # Parked so Update-FmkTileSelectionVisual can retitle it without
        # walking the visual tree.
        $card.Resources.Add('FmkSelectButton', $select)
        [void]$right.Children.Add($select)
    }
    else {
        [void]$right.Children.Add((New-FmkActionButton -Key $Key -Meta $meta -Sync $Sync -Caption $meta.ActionLabel))
    }

    $card.Child = $grid
    return $card
}

function New-FmkTile {
    <#
        A grid tile: logo, name, description. The tile toggles selection -- a
        click selects, a second click deselects -- and never installs on its
        own. The shared Install Selected button runs the queue in selection
        order. No inner Install button, no checkbox; selection rides on
        Tag ("selected") so the TileButton style draws the colored rounded
        border, with the search haystack in DataContext (Tag is taken).

        Being a real Button buys the interaction states for free: hover and
        pressed come from the TileButton template, keyboard Enter/Space works
        natively, the tile participates in tab order with a visible focus ring
        (IsKeyboardFocused trigger), and the queue disables the action bar
        while running on top of its own re-entrancy guard.

        The risk badge sits in a Grid overlay rather than in the flow, so it can
        appear on a Medium or High tile without shifting the name down and making
        that one tile's contents sit differently from its neighbours'.
    #>
    param(
        [Parameter(Mandatory)][string]$Key,
        [Parameter(Mandatory)]$Sync
    )

    $meta = $ModuleMeta[$Key]
    $resources = $Sync.FmkWindow.Resources

    $tile = New-Object System.Windows.Controls.Button
    $tile.Style = $Sync.FmkWindow.FindResource('TileButton')
    # Focus adorner lives OUTSIDE the tile (TileFocusVisual): keyboard focus
    # must never recolor the tile border itself, or a deselected-but-focused
    # tile renders a stale highlight. See the TileButton trigger note in XAML.
    $tile.FocusVisualStyle = $Sync.FmkWindow.FindResource('TileFocusVisual')
    # Local values, so they win over the style's setters; kept here rather than
    # in the XAML so the tile metrics live in one file. Fixed rather than
    # content-sized so the columns and rows line up, and set on the tile rather
    # than on the panel so that filtering a tile out actually removes its slot.
    $tile.Width = $FmkTileWidth
    $tile.Height = $FmkTileHeight
    $tile.Margin = New-Object System.Windows.Thickness($FmkTileMargin)
    $tile.Uid = $Key
    # Haystack lives in DataContext so Tag stays free for the "selected" marker
    # read by the TileButton style. Lowercased once here so filtering stays cheap.
    $tile.DataContext = ("$($meta.Label) $($meta.Description)").ToLowerInvariant()
    $tile.Tag = $null
    $tile.Cursor = [System.Windows.Input.Cursors]::Hand
    Update-FmkTileTooltip -Tile $tile -Meta $meta
    # [void]: Add_Click returns a value that must not reach the pipeline ahead
    # of the caller's return.
    [void]$tile.Add_Click({
            [void](Toggle-FmkSoftwareSelection -ActionKey $this.Uid -Sync $global:sync)
        })
    # Tiles are NOT in RunButtons: Set-FmkBusy disables single-run actions, and
    # the queue manages its own busy state plus the action bar. Click handlers
    # read $this/$global:sync, never function-locals, because PowerShell
    # scriptblocks do not capture the scope they were made in.

    $root = New-Object System.Windows.Controls.Grid

    $stack = New-Object System.Windows.Controls.StackPanel
    $stack.VerticalAlignment = [System.Windows.VerticalAlignment]::Top

    [void]$stack.Children.Add((New-FmkLogoBox -Key $Key -Meta $meta -Sync $Sync))

    $name = New-Object System.Windows.Controls.TextBlock
    $name.Text = $meta.Label
    $name.FontSize = 12
    $name.FontWeight = [System.Windows.FontWeights]::SemiBold
    $name.TextWrapping = [System.Windows.TextWrapping]::Wrap
    $name.TextTrimming = [System.Windows.TextTrimming]::CharacterEllipsis
    $name.TextAlignment = [System.Windows.TextAlignment]::Center
    $name.Height = $FmkTileNameHeight
    $name.Margin = New-Object System.Windows.Thickness(0, 4, 0, 0)
    [void]$stack.Children.Add($name)

    $desc = New-Object System.Windows.Controls.TextBlock
    # A card with a live detail (cache size) shows that instead of the prose in
    # grid mode: the tile's two description lines are the only room available.
    $detail = Get-FmkMetaDetail -Meta $meta
    $desc.Text = if ($detail) { $detail } else { $meta.Description }
    $desc.FontSize = 11
    $desc.TextWrapping = [System.Windows.TextWrapping]::Wrap
    $desc.TextTrimming = [System.Windows.TextTrimming]::CharacterEllipsis
    $desc.TextAlignment = [System.Windows.TextAlignment]::Center
    $desc.Height = $FmkTileDescriptionHeight
    $desc.Margin = New-Object System.Windows.Thickness(0, 3, 0, 0)
    if ($resources.Contains('FmkFgMuted')) { $desc.Foreground = $resources['FmkFgMuted'] }
    [void]$stack.Children.Add($desc)

    [void]$root.Children.Add($stack)

    $badge = New-FmkRiskBadge -Meta $meta -Sync $Sync
    if ($badge) {
        $badge.HorizontalAlignment = [System.Windows.HorizontalAlignment]::Right
        $badge.VerticalAlignment = [System.Windows.VerticalAlignment]::Top
        # The Pill style reserves 8px on the right to separate a badge from the
        # Run button on a list card. A tile has no button there, and that 8px
        # put the pill's left edge over the centred logo box (measured: badge
        # x 81..126 vs logo x 55..89, an 8px bite out of the mark). Dropping the
        # margin in the tile only moves it clear.
        $badge.Margin = New-Object System.Windows.Thickness(0)
        [void]$root.Children.Add($badge)
    }

    $tile.Content = $root
    return $tile
}

function New-FmkGridCard {
    <#
        A fixed-size grid card for the non-Software pages: logo, name,
        description, risk badge and the card's normal action button. Software
        keeps using New-FmkTile, because there the whole tile is a selection
        surface rather than a launcher.

        The size is set on the card, never on the WrapPanel: a Collapsed card
        must drop out of the layout so a filtered grid reflows from the
        top-left instead of leaving holes.
    #>
    param(
        [Parameter(Mandatory)][string]$Key,
        [Parameter(Mandatory)]$Sync
    )

    $meta = $ModuleMeta[$Key]
    $card = New-Object System.Windows.Controls.Border
    $card.Style = $Sync.FmkWindow.FindResource('Card')
    $card.Uid = $Key
    $card.Tag = ("$($meta.Label) $($meta.Description)").ToLowerInvariant()
    $card.Width = 176
    $card.Height = 168
    $card.Margin = New-Object System.Windows.Thickness(5)
    $card.Padding = New-Object System.Windows.Thickness(8)

    $grid = New-Object System.Windows.Controls.Grid
    $r1 = New-Object System.Windows.Controls.RowDefinition
    $r1.Height = [System.Windows.GridLength]::Auto
    $r2 = New-Object System.Windows.Controls.RowDefinition
    $r2.Height = [System.Windows.GridLength]::Auto
    $r3 = New-Object System.Windows.Controls.RowDefinition
    $r3.Height = New-Object System.Windows.GridLength(1, [System.Windows.GridUnitType]::Star)
    $r4 = New-Object System.Windows.Controls.RowDefinition
    $r4.Height = [System.Windows.GridLength]::Auto
    foreach ($r in @($r1, $r2, $r3, $r4)) { [void]$grid.RowDefinitions.Add($r) }

    $logo = New-FmkLogoBox -Key $Key -Meta $meta -Sync $Sync
    $logo.HorizontalAlignment = [System.Windows.HorizontalAlignment]::Center
    [System.Windows.Controls.Grid]::SetRow($logo, 0)
    [void]$grid.Children.Add($logo)

    $name = New-Object System.Windows.Controls.TextBlock
    $name.Text = $meta.Label
    $name.FontSize = 12
    $name.FontWeight = [System.Windows.FontWeights]::SemiBold
    $name.TextWrapping = [System.Windows.TextWrapping]::Wrap
    $name.TextTrimming = [System.Windows.TextTrimming]::CharacterEllipsis
    $name.TextAlignment = [System.Windows.TextAlignment]::Center
    $name.Height = $FmkTileNameHeight
    $name.Margin = New-Object System.Windows.Thickness(0, 4, 0, 0)
    [System.Windows.Controls.Grid]::SetRow($name, 1)
    [void]$grid.Children.Add($name)

    $desc = New-Object System.Windows.Controls.TextBlock
    $detail = Get-FmkMetaDetail -Meta $meta
    $desc.Text = if ($detail) { $detail } else { $meta.Description }
    $desc.FontSize = 11
    $desc.TextWrapping = [System.Windows.TextWrapping]::Wrap
    $desc.TextTrimming = [System.Windows.TextTrimming]::CharacterEllipsis
    $desc.TextAlignment = [System.Windows.TextAlignment]::Center
    $desc.Height = $FmkTileDescriptionHeight
    $desc.Margin = New-Object System.Windows.Thickness(0, 3, 0, 0)
    if ($Sync.FmkWindow.Resources.Contains('FmkFgMuted')) {
        $desc.Foreground = $Sync.FmkWindow.Resources['FmkFgMuted']
    }
    [System.Windows.Controls.Grid]::SetRow($desc, 2)
    $desc.VerticalAlignment = [System.Windows.VerticalAlignment]::Top
    [void]$grid.Children.Add($desc)

    $actions = New-Object System.Windows.Controls.StackPanel
    $actions.Orientation = [System.Windows.Controls.Orientation]::Horizontal
    $actions.HorizontalAlignment = [System.Windows.HorizontalAlignment]::Center
    $actions.VerticalAlignment = [System.Windows.VerticalAlignment]::Bottom
    $badge = New-FmkRiskBadge -Meta $meta -Sync $Sync
    if ($badge) {
        $badge.Margin = New-Object System.Windows.Thickness(0, 0, 6, 0)
        [void]$actions.Children.Add($badge)
    }
    [void]$actions.Children.Add((New-FmkActionButton -Key $Key -Meta $meta -Sync $Sync -Caption $meta.ActionLabel))
    [System.Windows.Controls.Grid]::SetRow($actions, 3)
    [void]$grid.Children.Add($actions)

    $card.Child = $grid
    return $card
}

function New-FmkSectionBody {
    <#
        Wraps one group's entries in the panel its category calls for. Returns the
        panel; the caller pairs it with a heading.
    #>
    param([Parameter(Mandatory)][bool]$Grid)

    if ($Grid) {
        # No ItemWidth/ItemHeight: those would apply to Collapsed tiles too and
        # keep an empty slot for every filtered-out card, so a search would leave
        # the survivors in their original columns among holes. The tiles carry
        # their own size instead, which is what lets the panel close up the gaps
        # and reflow the filtered set from the top-left. See the metrics above.
        return (New-Object System.Windows.Controls.WrapPanel)
    }

    return (New-Object System.Windows.Controls.StackPanel)
}

function Get-FmkSoftwareGroups {
    <# Group names on the Software page, in first-appearance order. #>
    $groups = @()
    foreach ($key in (Get-FmkModuleKeys -Category 'Software')) {
        $group = $ModuleMeta[$key].Group
        if ($group -and ($groups -notcontains $group)) { $groups += $group }
    }
    return $groups
}

function Build-FmkSoftwareChips {
    <#
        The All + group chip bar above the Software grid. Chips are Buttons so
        they tab-focus and trigger on Enter/Space natively; selection rides on
        Tag ("active"), the same convention as the sidebar.
    #>
    param([Parameter(Mandatory)]$Sync)

    if (-not $Sync.SoftwareChips) { return }
    $Sync.SoftwareChips.Children.Clear()

    $names = @('All') + @(Get-FmkSoftwareGroups)
    foreach ($name in $names) {
        $chip = New-Object System.Windows.Controls.Button
        $chip.Content = $name
        $chip.Style = $Sync.FmkWindow.FindResource('ChipButton')
        # Empty Uid means All; Set-FmkSoftwareGroup normalises it to $null.
        $chip.Uid = if ($name -eq 'All') { '' } else { $name }
        $chip.Tag = if ((-not $Sync.SoftwareGroup -and $name -eq 'All') -or
            ($Sync.SoftwareGroup -and $Sync.SoftwareGroup -eq $name)) { 'active' } else { $null }
        [void]$chip.Add_Click({
                Set-FmkSoftwareGroup -Group $this.Uid -Sync $global:sync
            })
        [void]$Sync.SoftwareChips.Children.Add($chip)
    }
}

function Set-FmkSoftwareGroup {
    <#
        Selects a Software chip (empty means All), refreshes the chip states,
        and re-applies the filter. Search text is untouched, so chips and the
        search box combine: a card must match both.
    #>
    param(
        $Group = $null,
        [Parameter(Mandatory)]$Sync
    )

    if ([string]::IsNullOrEmpty($Group)) { $Group = $null }
    $Sync.SoftwareGroup = $Group

    foreach ($chip in $Sync.SoftwareChips.Children) {
        $chipGroup = $chip.Uid
        if ([string]::IsNullOrEmpty($chipGroup)) { $chipGroup = $null }
        $chip.Tag = if ($chipGroup -eq $Group) { 'active' } else { $null }
    }

    Apply-FmkFilter -Sync $Sync
}

function New-FmkViewControls {
    <#
        Builds the small List/Grid pair in a page toolbar. Buttons carry the
        page and mode in Uid ("Category|Mode") so the click handler needs no
        captured locals -- PowerShell scriptblocks do not close over them.
    #>
    param(
        [Parameter(Mandatory)][string]$Category,
        [Parameter(Mandatory)]$Sync
    )

    $panel = $Sync.FmkWindow.FindName("toolbar_$Category")
    if (-not $panel) { return }
    $panel.Children.Clear()

    $label = New-Object System.Windows.Controls.TextBlock
    $label.Text = 'View'
    $label.Style = $Sync.FmkWindow.FindResource('ToolLabel')
    [void]$panel.Children.Add($label)

    foreach ($mode in $FmkLayoutModes) {
        $btn = New-Object System.Windows.Controls.Button
        $btn.Style = $Sync.FmkWindow.FindResource('ViewToggleButton')
        # Segoe MDL2 Assets: E8FD bulleted list, E80A grid view. The glyph is
        # set in code because XAML entity syntax inside a PowerShell-built
        # control is error-prone and the font family comes from the style.
        $btn.Content = if ($mode -eq 'List') { [string][char]0xE8FD } else { [string][char]0xE80A }
        $btn.Uid = "$Category|$mode"
        $btn.ToolTip = if ($mode -eq 'List') { 'List view' } else { 'Grid view' }
        $btn.IsTabStop = $true
        [void]$btn.Add_Click({
                $parts = $this.Uid -split '\|', 2
                Set-FmkLayoutMode -Category $parts[0] -Mode $parts[1] -Sync $global:sync
            })
        [void]$panel.Children.Add($btn)
    }

    Update-FmkViewControls -Category $Category -Sync $Sync
}

function Update-FmkViewControls {
    <# Marks the active mode and keeps the state visible without a rebuild. #>
    param(
        [Parameter(Mandatory)][string]$Category,
        [Parameter(Mandatory)]$Sync
    )
    $panel = $Sync.FmkWindow.FindName("toolbar_$Category")
    if (-not $panel) { return }
    $active = Get-FmkLayoutMode -Category $Category -Sync $Sync
    foreach ($child in $panel.Children) {
        if ($child -isnot [System.Windows.Controls.Button]) { continue }
        $btnMode = ($child.Uid -split '\|', 2)[1]
        $child.Tag = if ($btnMode -eq $active) { 'active' } else { $null }
    }
}

function Set-FmkLayoutMode {
    <# Switches a page between List and Grid, rebuilds it and saves the choice. #>
    param(
        [Parameter(Mandatory)][string]$Category,
        [Parameter(Mandatory)][ValidateSet('List', 'Grid')][string]$Mode,
        [Parameter(Mandatory)]$Sync
    )
    if (-not $Sync.Layouts) { $Sync.Layouts = @{} }
    # Rebuilding a page while a module runs would recreate its action buttons in
    # the enabled state and could start a duplicate operation. Layout changes
    # are cosmetic, so they wait.
    if ([bool]$Sync.Busy -or [bool]$Sync.QueueRunning) {
        Write-Log 'Layout change ignored: a task is running.' 'Warn'
        Update-FmkViewControls -Category $Category -Sync $Sync
        return
    }
    $Sync.Layouts[$Category] = $Mode
    Build-FmkCategoryCards -Category $Category -Sync $Sync
    Update-FmkViewControls -Category $Category -Sync $Sync
    Apply-FmkFilter -Sync $Sync
    try { Save-FmkUiState -Sync $Sync } catch { }
}

function Build-FmkSortBox {
    <# Populates the Software sort dropdown once and wires its change handler. #>
    param([Parameter(Mandatory)]$Sync)

    $box = $Sync.SoftwareSort
    if (-not $box) { return }

    $Sync.SoftwareSortWired = $false
    $box.Items.Clear()
    foreach ($sortLabel in $FmkSoftwareSortLabels) { [void]$box.Items.Add($sortLabel) }

    $current = [array]::IndexOf($FmkSoftwareSorts, [string]$Sync.SoftwareSortKey)
    if ($current -lt 0) { $current = 0 }
    $box.SelectedIndex = $current

    [void]$box.Add_SelectionChanged({
            if (-not $global:sync -or -not $global:sync.SoftwareSortWired) { return }
            $index = $this.SelectedIndex
            if ($index -lt 0 -or $index -ge $global:sync.SoftwareSortOptions.Count) { return }
            $sort = $global:sync.SoftwareSortOptions[$index]
            if ($sort -eq $global:sync.SoftwareSortKey) { return }
            if ([bool]$global:sync.Busy -or [bool]$global:sync.QueueRunning) {
                Write-Log 'Sort change ignored: a task is running.' 'Warn'
                $old = [array]::IndexOf($global:sync.SoftwareSortOptions, [string]$global:sync.SoftwareSortKey)
                if ($old -ge 0) {
                    $global:sync.SoftwareSortWired = $false
                    $this.SelectedIndex = $old
                    $global:sync.SoftwareSortWired = $true
                }
                return
            }
            $global:sync.SoftwareSortKey = $sort
            Build-FmkCategoryCards -Category 'Software' -Sync $global:sync
            Apply-FmkFilter -Sync $global:sync
            try { Save-FmkUiState -Sync $global:sync } catch { }
        })
    $Sync.SoftwareSortOptions = $FmkSoftwareSorts
    $Sync.SoftwareSortWired = $true
}

function Build-FmkCategoryCards {
    <#
        Builds one page in its current layout. Reused by the initial build, the
        List/Grid switch and the Software sort change, so there is exactly one
        place that knows how a page is assembled.

        Software is one continuous flow body: a WrapPanel per category group
        left a partial row at every group boundary, which is what made the old
        grid look scattered. Group membership is still visible and filterable
        through the chips above; the grid itself stays evenly filled.

        The task pages keep their group headings, because there a heading is
        part of the information ("Fixes" vs "Third-Party Utilities").
    #>
    param(
        [Parameter(Mandatory)][string]$Category,
        [Parameter(Mandatory)]$Sync
    )

    $cardPanel = $Sync.FmkWindow.FindName("cards_$Category")
    if (-not $cardPanel) { return }

    $cardPanel.Children.Clear()
    if (-not $Sync.CardSections) { $Sync.CardSections = @{} }
    $sections = New-Object System.Collections.ArrayList
    $Sync.CardSections[$Category] = $sections

    if ($Category -ne 'Software') {
        $hasRated = $false
        foreach ($k in (Get-FmkModuleKeys -Category $Category)) {
            $r = [string]$ModuleMeta[$k].Risk
            if ($r -eq 'Medium' -or $r -eq 'High') { $hasRated = $true; break }
        }
        if ($hasRated) {
            $intro = New-Object System.Windows.Controls.TextBlock
            $intro.Text = 'Risk badges mark Low, Medium, and High entries. Hover a badge for the reason; see Risk ratings? for the criteria.'
            $intro.FontSize = 11
            $intro.TextWrapping = [System.Windows.TextWrapping]::Wrap
            $intro.Margin = New-Object System.Windows.Thickness(2, 0, 0, 8)
            if ($Sync.FmkWindow.Resources.Contains('FmkFgMuted')) {
                $intro.Foreground = $Sync.FmkWindow.Resources['FmkFgMuted']
            }
            [void]$cardPanel.Children.Add($intro)
        }

        if ($Category -eq 'About') {
            [void]$cardPanel.Children.Add((New-FmkAboutPanel -Sync $Sync))
        }
    }

    $isGrid = (Get-FmkLayoutMode -Category $Category -Sync $Sync) -eq 'Grid'
    $orderedKeys = @(Get-FmkOrderedKeys -Category $Category -Sync $Sync)

    if ($Category -eq 'Software') {
        $body = New-FmkSectionBody -Grid $isGrid
        if ($isGrid) { $body.Margin = New-Object System.Windows.Thickness(-5, 0, -5, 0) }
        [void]$cardPanel.Children.Add($body)
        [void]$sections.Add(@{ Heading = $null; Body = $body })

        foreach ($key in $orderedKeys) {
            $card = if ($isGrid) {
                New-FmkTile -Key $key -Sync $Sync
            }
            else {
                New-FmkCard -Key $key -Sync $Sync
            }
            [void]$body.Children.Add($card)
        }
        return
    }

    $currentGroup = $null
    $body = $null
    foreach ($key in $orderedKeys) {
        $meta = $ModuleMeta[$key]

        if ($meta.Group -and $meta.Group -ne $currentGroup) {
            $currentGroup = $meta.Group

            $heading = New-Object System.Windows.Controls.TextBlock
            $heading.Text = $currentGroup.ToUpperInvariant()
            $heading.Style = $Sync.FmkWindow.FindResource('SectionHeading')
            [void]$cardPanel.Children.Add($heading)

            $body = New-FmkSectionBody -Grid $isGrid
            if ($isGrid) { $body.Margin = New-Object System.Windows.Thickness(-5, 0, -5, 0) }
            [void]$cardPanel.Children.Add($body)
            [void]$sections.Add(@{ Heading = $heading; Body = $body })
        }

        if (-not $body) { continue }

        $card = if ($isGrid) {
            New-FmkGridCard -Key $key -Sync $Sync
        }
        else {
            New-FmkCard -Key $key -Sync $Sync
        }
        [void]$body.Children.Add($card)
    }
}

function Build-FmkCards {
    param([Parameter(Mandatory)]$Sync)

    $Sync.CardSections = @{}

    foreach ($category in $FmkCategories) {
        Build-FmkCategoryCards -Category $category -Sync $Sync
        New-FmkViewControls -Category $category -Sync $Sync
    }

    Build-FmkSoftwareChips -Sync $Sync
    Build-FmkSortBox -Sync $Sync
}

function Build-FmkNav {
    param([Parameter(Mandatory)]$Sync)

    $Sync.NavPanel.Children.Clear()

    foreach ($category in $FmkCategories) {
        # @() because Get-FmkModuleKeys unrolls on return: one key comes back as
        # a bare string, none comes back as $null.
        if (@(Get-FmkModuleKeys -Category $category).Count -eq 0) { continue }

        $btn = New-Object System.Windows.Controls.Button
        $btn.Content = $category
        $btn.Style = $Sync.FmkWindow.FindResource('NavButton')
        # Uid = which page to show; Tag = selection marker read by the style.
        $btn.Uid = $category
        $btn.Add_Click({
                Set-FmkPage -Category $this.Uid -Sync $global:sync
            })

        [void]$Sync.NavPanel.Children.Add($btn)
    }
}

function Set-FmkPage {
    param(
        [Parameter(Mandatory)][string]$Category,
        [Parameter(Mandatory)]$Sync
    )

    foreach ($name in $FmkCategories) {
        $page = $Sync.FmkWindow.FindName("page_$name")
        if ($page) {
            $page.Visibility = if ($name -eq $Category) {
                [System.Windows.Visibility]::Visible
            }
            else {
                [System.Windows.Visibility]::Collapsed
            }
        }
    }

    foreach ($btn in $Sync.NavPanel.Children) {
        $btn.Tag = if ($btn.Uid -eq $Category) { 'active' } else { $null }
    }

    $Sync.ActiveCategory = $Category
    $Sync.SearchBox.Text = ''
    # Live details (cache size) are refreshed on arrival rather than on a timer.
    try { Update-FmkCardDetails -Category $Category -Sync $Sync } catch { }
    Apply-FmkFilter -Sync $Sync
}

function Apply-FmkFilter {
    <#
        Hides entries on the active page that do not match the search box and,
        on the Software page, the selected group chip. A card must match both.

        Hiding is all this does -- the panels reflow on their own. A Collapsed
        child is not measured, so the grid closes up around it and the matches
        move up to the first free slot without any element being recreated or
        reordered. That is also why the tiles carry their own size instead of the
        panel carrying an item size; see the tile metrics at the top of this file.

        Also resets the page's scroll offset when the query or the chip changes,
        so a filtered grid starts at the top rather than at whatever offset the
        unfiltered list was left at. The Software page scrolls an inner viewer
        (the chips stay put), so that viewer is preferred when it exists.
    #>
    param([Parameter(Mandatory)]$Sync)

    $category = $Sync.ActiveCategory
    if (-not $category) { return }

    $sections = $null
    if ($Sync.CardSections) { $sections = $Sync.CardSections[$category] }
    if (-not $sections) { return }

    $term = ''
    if ($Sync.SearchBox.Text) { $term = $Sync.SearchBox.Text.Trim().ToLowerInvariant() }

    $isSoftware = $category -eq 'Software'
    $group = $null
    if ($Sync.SoftwareGroup -and $isSoftware) {
        $group = $Sync.SoftwareGroup
    }

    $visible = 0

    foreach ($section in $sections) {
        $hits = 0

        foreach ($card in $section.Body.Children) {
            $inGroup = (-not $group) -or ($ModuleMeta[$card.Uid].Group -eq $group)
            # Tiles keep the haystack in DataContext (Tag is the selection
            # marker); list cards keep it in Tag. Filtering only flips
            # Visibility, so selection survives search and chip changes.
            $haystack = $null
            try {
                if ($card -is [System.Windows.Controls.Button]) { $haystack = [string]$card.DataContext }
                else { $haystack = [string]$card.Tag }
            }
            catch { $haystack = $null }
            $match = $inGroup -and (($term -eq '') -or ($haystack -and $haystack.Contains($term)))
            $card.Visibility = if ($match) {
                [System.Windows.Visibility]::Visible
            }
            else {
                [System.Windows.Visibility]::Collapsed
            }
            if ($match) { $hits++ }
        }

        # A heading with nothing under it is noise, so it goes with its entries.
        # Collapsed rather than hidden so it takes no space in the StackPanel.
        # The Software flow body has no heading at all; guard for that.
        $showHeading = ($null -ne $section.Heading) -and ($hits -gt 0)
        if ($section.Heading) {
            $section.Heading.Visibility = if ($showHeading) {
                [System.Windows.Visibility]::Visible
            }
            else {
                [System.Windows.Visibility]::Collapsed
            }
        }

        $visible += $hits
    }

    if ($isSoftware -and $Sync.SoftwareCount) {
        $total = @(Get-FmkModuleKeys -Category $category).Count
        if (($term -eq '') -and (-not $group)) {
            $Sync.SoftwareCount.Text = "$total applications"
        }
        else {
            $Sync.SoftwareCount.Text = "$visible of $total applications"
        }
    }

    # Reset the scroll only when this page's filter state actually changed.
    # Comparing against the last applied state keeps a plain navigation click
    # from throwing away the offset a page was left at, while every keystroke,
    # every chip change -- and clearing the box -- starts the grid at the top.
    $terms = $Sync.FilterTerms
    if (-not $terms) {
        $terms = @{}
        $Sync.FilterTerms = $terms
    }

    $state = "$group`n$term"
    if (-not $terms.ContainsKey($category) -or $terms[$category] -ne $state) {
        $terms[$category] = $state
        $scroller = $Sync.FmkWindow.FindName("scroll_$category")
        if (-not $scroller -or -not $scroller.PSObject.Methods['ScrollToTop']) {
            $scroller = $Sync.FmkWindow.FindName("page_$category")
        }
        if ($scroller -and $scroller.PSObject.Methods['ScrollToTop']) {
            $scroller.ScrollToTop()
        }
    }

    if ($visible -eq 0) {
        # The Software page lists applications; the others list tasks.
        $Sync.EmptyPageNotice.Text = if ($isSoftware) {
            'No applications found'
        }
        else {
            'No modules match that filter.'
        }
        $Sync.EmptyPageNotice.Visibility = [System.Windows.Visibility]::Visible
    }
    else {
        $Sync.EmptyPageNotice.Visibility = [System.Windows.Visibility]::Collapsed
    }
}

# --- Software multi-select ----------------------------------------------------
# Selection order is the ArrayList order: entries are appended on select and
# removed on deselect, never sorted or re-derived. Filtering only flips
# Visibility, so the queue survives search and chip changes.

function Get-FmkSoftwareSelection {
    <# Ordered snapshot of selected Software keys. #>
    param([Parameter(Mandatory)]$Sync)
    if (-not $Sync.SoftwareSelection) { return @() }
    return @($Sync.SoftwareSelection)
}

function Update-FmkTileTooltip {
    param(
        [Parameter(Mandatory)]$Tile,
        [Parameter(Mandatory)]$Meta
    )
    $base = "Click to select $($Meta.Label)"
    try {
        if ($Tile.Tag -eq 'selected') { $base = "$($Meta.Label) (selected, click to deselect)" }
    }
    catch { }
    $riskTip = ''
    try { $riskTip = Get-FmkRiskTooltip -Meta $Meta } catch { $riskTip = '' }
    if ($riskTip) { $Tile.ToolTip = "$base`n$riskTip" }
    else { $Tile.ToolTip = $base }
}

function Update-FmkTileSelectionVisual {
    param(
        [Parameter(Mandatory)][string]$ActionKey,
        [Parameter(Mandatory)]$Sync
    )
    if (-not $Sync.CardSections) { return }
    $sections = $Sync.CardSections['Software']
    if (-not $sections) { return }
    $selected = $false
    if ($Sync.SoftwareSelection -and $Sync.SoftwareSelection.Contains($ActionKey)) { $selected = $true }
    foreach ($section in $sections) {
        foreach ($card in $section.Body.Children) {
            if ($card.Uid -ne $ActionKey) { continue }
            if ($card -is [System.Windows.Controls.Button]) {
                # Grid tile: Tag is the selection marker (haystack lives in
                # DataContext).
                $card.Tag = if ($selected) { 'selected' } else { $null }
                try { Update-FmkTileTooltip -Tile $card -Meta $ModuleMeta[$ActionKey] } catch { }
            }
            else {
                # List row: DataContext is the marker (Tag is the haystack),
                # and the row's Select button is retitled from the same fact.
                $card.DataContext = if ($selected) { 'selected' } else { $null }
                if ($card.Resources.Contains('FmkSelectButton')) {
                    $select = $card.Resources['FmkSelectButton']
                    $select.Content = if ($selected) { 'Selected' } else { 'Select' }
                    $label = [string]$ModuleMeta[$ActionKey].Label
                    $select.ToolTip = if ($selected) { "Deselect $label" } else { "Select $label for the install queue" }
                }
            }
        }
    }
}

function Update-FmkInstallButton {
    param([Parameter(Mandatory)]$Sync)
    $count = 0
    if ($Sync.SoftwareSelection) { $count = $Sync.SoftwareSelection.Count }
    if ($Sync.InstallSelectedButton) {
        $Sync.InstallSelectedButton.Content = if ($count -eq 0) { 'Install Selected (0)' } else { "Install Selected ($count)" }
        # Disabled when nothing is selected or a queue/single module is running.
        $busy = [bool]$Sync.Busy -or [bool]$Sync.QueueRunning
        $Sync.InstallSelectedButton.IsEnabled = ($count -gt 0) -and (-not $busy)
    }
    if ($Sync.ClearSelectionButton) {
        $busy = [bool]$Sync.Busy -or [bool]$Sync.QueueRunning
        $Sync.ClearSelectionButton.IsEnabled = ($count -gt 0) -and (-not $busy)
    }
    if ($Sync.SelectionStatus -and -not [bool]$Sync.QueueRunning) {
        if ($count -eq 0) {
            $Sync.SelectionStatus.Text = 'Click cards to select apps, then Install Selected.'
        }
        else {
            $names = @()
            foreach ($k in @(Get-FmkSoftwareSelection -Sync $Sync)) {
                if ($ModuleMeta.Contains($k)) { $names += $ModuleMeta[$k].Label }
            }
            $Sync.SelectionStatus.Text = "Selected ($count): " + ($names -join ', ')
        }
    }
}

function Toggle-FmkSoftwareSelection {
    param(
        [Parameter(Mandatory)][string]$ActionKey,
        [Parameter(Mandatory)]$Sync
    )
    if ([bool]$Sync.QueueRunning) {
        Write-Log 'A queue is already running; selection is locked until it finishes.' 'Warn'
        return $null
    }
    if ([bool]$Sync.Busy) {
        Write-Log "Already running: $($Sync.BusyLabel). Selection change ignored." 'Warn'
        return $null
    }
    if (-not $Sync.SoftwareSelection) {
        $Sync.SoftwareSelection = New-Object System.Collections.ArrayList
    }
    if ($Sync.SoftwareSelection.Contains($ActionKey)) {
        [void]$Sync.SoftwareSelection.Remove($ActionKey)
        Write-Log "Deselected: $($ModuleMeta[$ActionKey].Label)" 'Muted'
    }
    else {
        [void]$Sync.SoftwareSelection.Add($ActionKey)
        $pos = $Sync.SoftwareSelection.Count
        Write-Log "Selected (#$pos): $($ModuleMeta[$ActionKey].Label)" 'Muted'
    }
    Update-FmkTileSelectionVisual -ActionKey $ActionKey -Sync $Sync
    Update-FmkInstallButton -Sync $Sync
    return $null
}

function Clear-FmkSoftwareSelection {
    param([Parameter(Mandatory)]$Sync)
    if ([bool]$Sync.QueueRunning) { return }
    $keys = @(Get-FmkSoftwareSelection -Sync $Sync)
    if ($Sync.SoftwareSelection) { [void]$Sync.SoftwareSelection.Clear() }
    foreach ($k in $keys) { Update-FmkTileSelectionVisual -ActionKey $k -Sync $Sync }
    Update-FmkInstallButton -Sync $Sync
}
