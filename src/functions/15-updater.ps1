# ==============================================================================
# AVAILABLE UPDATES - the WinGet update chooser
# ==============================================================================
# WinGet Upgrade discovers updates and writes every line to the output panel
# (unchanged). This file adds the graphical chooser over the SAME collection:
# $global:sync['WingetUpdates'] holds one array of package objects that both the
# log and the window read, so they can never disagree.
#
# The window is built on the UI thread when a discovery run finishes. Choosing
# an action parks the choice on the sync hashtable and runs the existing
# WingetUpgrade module again in Selected/All mode, so there is one
# implementation of "update a package" and one busy/cancel path.

function Get-FmkUpdateLogoKey {
    <#
        Package id -> vendored mark we already ship for that application. Only a
        curated mapping: a logo is shown when we genuinely have the right one,
        otherwise the row gets a monogram. Nothing is downloaded during
        discovery.
    #>
    param([string]$Id)

    $map = @{
        'Git.Git'                    = 'Dev_Git'
        'Gyan.FFmpeg'                = 'Dev_FFmpeg'
        'OpenJS.NodeJS'              = 'Dev_NodeJS'
        'OpenJS.NodeJS.LTS'          = 'Dev_NodeJS'
        'Microsoft.PowerShell'       = 'Dev_PowerShell'
        'Notepad++.Notepad++'        = 'Dev_NotepadPlusPlus'
        'M2Team.NanaZip'             = 'App_NanaZip'
        'Vencord.Vesktop'            = 'App_Vesktop'
        'qBittorrent.qBittorrent'    = 'App_QBittorrent'
        'LocalSend.LocalSend'        = 'App_LocalSend'
        'Brave.Brave'                = 'App_Brave'
        'Brave.Brave.Beta'           = 'App_Brave'
        'BlenderFoundation.Blender'  = 'App_Blender'
        'HandBrake.HandBrake'        = 'App_HandBrake'
        'VideoLAN.VLC'               = 'App_VLC'
        'Google.AndroidStudio'       = 'App_AndroidStudio'
        'GodotEngine.GodotEngine'    = 'App_Godot'
        'Valve.Steam'                = 'App_Steam'
        'Telegram.TelegramDesktop'   = 'App_Telegram'
        'Unity.UnityHub'             = 'App_UnityHub'
        'AdrienAllard.FileConverter' = 'Dev_FileConverter'
        'GitHub.cli'                 = 'App_GitHub'
    }

    if ($map.ContainsKey($Id)) { return $map[$Id] }
    if ($Id -like 'Python.Python.*') { return 'Dev_Python' }
    if ($Id -like 'Microsoft.DotNet.*') { return 'Dev_DotNet' }
    if ($Id -like 'EclipseAdoptium.*') { return 'Dev_Java' }
    if ($Id -like 'Microsoft.VisualStudio.*') { return 'App_VisualStudio' }
    return ''
}

function New-FmkUpdateLogo {
    <#
        A 26 px mark for one update row: the vector brand mark, else the shape
        set, else the application's initial. Geometry only -- nothing is
        decoded and nothing is downloaded.
    #>
    param([string]$Name, [string]$Id, $Sync)

    $size = 26
    $key = Get-FmkUpdateLogoKey -Id $Id
    $entry = $null
    if ($key -and $FmkLogos.ContainsKey($key)) { $entry = $FmkLogos[$key] }

    if ($key -and $FmkRemoteLogos.ContainsKey($key)) {
        # Only the cached copy: this list is drawn inside a modal dialog, so it
        # must not start downloads of its own.
        $cached = Get-FmkCachedLogo -Id $key
        if ($cached) { return (New-FmkLogoImage -Bitmap $cached -Size $size) }
    }

    if ($entry) {
        if ($entry.ContainsKey('Shapes')) {
            $view = New-FmkLogoShapes -Shapes $entry.Shapes -Size $size
            if ($view) { return $view }
        }
        if ($entry.ContainsKey('Data')) {
            try {
                $path = New-Object System.Windows.Shapes.Path
                $path.Data = [System.Windows.Media.Geometry]::Parse("F1 $([string]$entry.Data)")
                $path.Stretch = [System.Windows.Media.Stretch]::Uniform
                $path.Width = $size
                $path.Height = $size
                # A brand colour that is invisible against the tile (GitHub's
                # near-white mark on the light theme) falls back to the theme
                # foreground, exactly like the card grid does.
                $colour = ''
                if ($entry.ContainsKey('Color')) { $colour = [string]$entry.Color }
                $surface = '#14161D'
                try { if ([string]$Sync.EffectiveTheme -eq 'Light') { $surface = '#FDFDFE' } } catch { }
                if ($colour -and (Test-FmkLowContrast -Foreground $colour -Background $surface)) { $colour = '' }

                $brush = $null
                if ($colour) {
                    try { $brush = (New-Object System.Windows.Media.BrushConverter).ConvertFromString($colour) } catch { }
                }
                if (-not $brush) { $brush = $Sync.FmkWindow.Resources['FmkFg'] }
                $path.Fill = $brush
                return $path
            }
            catch { }
        }
    }

    $initial = '?'
    if ($Name) {
        $trimmed = ([string]$Name).Trim()
        if ($trimmed.Length -gt 0) { $initial = $trimmed.Substring(0, 1).ToUpperInvariant() }
    }
    $label = New-Object System.Windows.Controls.TextBlock
    $label.Text = $initial
    $label.FontSize = 15
    $label.FontWeight = [System.Windows.FontWeights]::SemiBold
    $label.HorizontalAlignment = [System.Windows.HorizontalAlignment]::Center
    $label.VerticalAlignment = [System.Windows.VerticalAlignment]::Center
    $label.Foreground = $Sync.FmkWindow.Resources['FmkFgMuted']
    return $label
}

function New-FmkUpdateRow {
    <#
        One selectable update: checkbox, mark, application name, package id, the
        installed -> available versions, and any restriction that explains why it
        may not update. Returns the element plus its state object.
    #>
    param(
        [Parameter(Mandatory)]$Update,
        [Parameter(Mandatory)]$Sync,
        [bool]$Selected = $true,
        [string]$Note = ''
    )

    $fg = $Sync.FmkWindow.Resources['FmkFg']
    $muted = $Sync.FmkWindow.Resources['FmkFgMuted']
    $border = $Sync.FmkWindow.Resources['FmkBorder']

    $row = New-Object System.Windows.Controls.Border
    $row.BorderBrush = $border
    $row.BorderThickness = New-Object System.Windows.Thickness(0, 0, 0, 1)
    $row.Padding = New-Object System.Windows.Thickness(4, 6, 4, 6)

    $grid = New-Object System.Windows.Controls.Grid
    foreach ($width in @('Auto', 'Auto', '*', 'Auto')) {
        $col = New-Object System.Windows.Controls.ColumnDefinition
        if ($width -eq 'Auto') { $col.Width = [System.Windows.GridLength]::Auto }
        else { $col.Width = New-Object System.Windows.GridLength(1, [System.Windows.GridUnitType]::Star) }
        [void]$grid.ColumnDefinitions.Add($col)
    }

    $check = New-Object System.Windows.Controls.CheckBox
    $check.Style = $Sync.FmkWindow.FindResource('FmkCheckBox')
    $check.IsChecked = $Selected
    $check.VerticalAlignment = [System.Windows.VerticalAlignment]::Center
    $check.ToolTip = "Include $($Update.Id) in this update run"
    [System.Windows.Controls.Grid]::SetColumn($check, 0)
    [void]$grid.Children.Add($check)

    $logoBox = New-Object System.Windows.Controls.Border
    $logoBox.Width = 34
    $logoBox.Height = 34
    $logoBox.Margin = New-Object System.Windows.Thickness(10, 0, 12, 0)
    $logoBox.VerticalAlignment = [System.Windows.VerticalAlignment]::Center
    $logoBox.Background = $Sync.FmkWindow.Resources['FmkBg']
    $logoBox.BorderBrush = $border
    $logoBox.BorderThickness = New-Object System.Windows.Thickness(1)
    $logoBox.CornerRadius = New-Object System.Windows.CornerRadius(6)
    $logoBox.Child = New-FmkUpdateLogo -Name ([string]$Update.Name) -Id ([string]$Update.Id) -Sync $Sync
    [System.Windows.Controls.Grid]::SetColumn($logoBox, 1)
    [void]$grid.Children.Add($logoBox)

    $text = New-Object System.Windows.Controls.StackPanel
    $text.VerticalAlignment = [System.Windows.VerticalAlignment]::Center
    $name = New-Object System.Windows.Controls.TextBlock
    $name.Text = if ($Update.Name) { [string]$Update.Name } else { [string]$Update.Id }
    $name.FontSize = 12.5
    $name.FontWeight = [System.Windows.FontWeights]::SemiBold
    $name.Foreground = $fg
    $name.TextTrimming = [System.Windows.TextTrimming]::CharacterEllipsis
    [void]$text.Children.Add($name)

    $idText = New-Object System.Windows.Controls.TextBlock
    $idText.Text = [string]$Update.Id
    $idText.FontFamily = 'Cascadia Mono, Consolas, Courier New'
    $idText.FontSize = 10.5
    $idText.Foreground = $muted
    $idText.TextTrimming = [System.Windows.TextTrimming]::CharacterEllipsis
    [void]$text.Children.Add($idText)
    [System.Windows.Controls.Grid]::SetColumn($text, 2)
    [void]$grid.Children.Add($text)

    $versionPanel = New-Object System.Windows.Controls.StackPanel
    $versionPanel.VerticalAlignment = [System.Windows.VerticalAlignment]::Center
    $versionPanel.Margin = New-Object System.Windows.Thickness(12, 0, 0, 0)

    $versions = New-Object System.Windows.Controls.TextBlock
    $installed = if ($Update.Version) { [string]$Update.Version } else { 'unknown' }
    $available = if ($Update.Available) { [string]$Update.Available } else { 'unknown' }
    $versions.Text = "$installed  ->  $available"
    $versions.FontSize = 11.5
    $versions.Foreground = $fg
    $versions.HorizontalAlignment = [System.Windows.HorizontalAlignment]::Right
    [void]$versionPanel.Children.Add($versions)

    if ($Note) {
        $note = New-Object System.Windows.Controls.TextBlock
        $note.Text = $Note
        $note.FontSize = 10.5
        $note.Foreground = $muted
        $note.HorizontalAlignment = [System.Windows.HorizontalAlignment]::Right
        [void]$versionPanel.Children.Add($note)
    }
    [System.Windows.Controls.Grid]::SetColumn($versionPanel, 3)
    [void]$grid.Children.Add($versionPanel)

    $row.Child = $grid

    return [pscustomobject]@{
        Element = $row
        Check   = $check
        Update  = $Update
        State   = [pscustomobject]@{ Id = [string]$Update.Id; IsSelected = $Selected; Eligible = $true }
    }
}

function Update-FmkUpdateCounters {
    <#
        Recomputes the footer from the row states. A plain function, not a
        closure: click handlers in this app cannot see function locals.
    #>
    $sync = $global:sync
    if (-not $sync) { return }

    $rows = @()
    if ($sync.ContainsKey('UpdateRows')) { $rows = @($sync['UpdateRows']) }
    $selected = @($rows | Where-Object { $_.State.IsSelected })
    $eligible = @($rows | Where-Object { $_.State.Eligible })

    if ($sync.ContainsKey('UpdateCountText')) {
        $sync['UpdateCountText'].Text = "$($selected.Count) of $($eligible.Count) selected"
    }
    if ($sync.ContainsKey('UpdateSelectedButton')) {
        $sync['UpdateSelectedButton'].Content = "Update selected ($($selected.Count))"
        $sync['UpdateSelectedButton'].IsEnabled = ($selected.Count -gt 0)
    }
    if ($sync.ContainsKey('UpdateAllButton')) {
        $sync['UpdateAllButton'].IsEnabled = ($eligible.Count -gt 0)
    }
    if ($sync.ContainsKey('UpdateSelectAll')) {
        $sync['UpdateSelectAll'].IsChecked = ($eligible.Count -gt 0) -and ($selected.Count -eq $eligible.Count)
    }
}

function Show-FmkUpdatesWindow {
    <#
        The chooser. Returns $null when closed, or the choice:
        @{ Mode = 'All' } / @{ Mode = 'Selected'; Ids = @(...) }.
    #>
    param([Parameter(Mandatory)]$Sync)

    $owner = $Sync.FmkWindow
    $updates = @()
    if ($Sync.ContainsKey('WingetUpdates')) { $updates = @($Sync['WingetUpdates']) }
    $pinned = @()
    if ($Sync.ContainsKey('WingetPinnedIds')) { $pinned = @($Sync['WingetPinnedIds']) }

    $Sync['UpdateChoice'] = $null

    $dlg = New-Object System.Windows.Window
    $dlg.Title = 'FreeMixKit - Available updates'
    $dlg.Width = 780
    $dlg.Height = 560
    $dlg.MinWidth = 620
    $dlg.MinHeight = 420
    $dlg.ResizeMode = [System.Windows.ResizeMode]::CanResize
    $dlg.WindowStartupLocation = [System.Windows.WindowStartupLocation]::CenterOwner
    $dlg.ShowInTaskbar = $false
    $dlg.Owner = $owner
    $dlg.Background = $owner.Resources['FmkBgAlt']
    $dlg.Foreground = $owner.Resources['FmkFg']
    $dlg.FontFamily = 'Segoe UI'
    $dlg.FontSize = 12
    $dlg.UseLayoutRounding = $true
    $dlg.SnapsToDevicePixels = $true

    # Own window, own resource chain: copy the palette so style templates that
    # bind {DynamicResource ...} resolve (see New-FmkConfirmWindow).
    foreach ($key in @($owner.Resources.Keys)) {
        try { $dlg.Resources[$key] = $owner.Resources[$key] } catch { }
    }
    try { $dlg.Icon = $owner.Icon } catch { }
    $dlg.Add_SourceInitialized({ Set-FmkTitleBar -Window $this -Dark (-not [bool]$global:sync.IsLightTheme) })

    $root = New-Object System.Windows.Controls.Grid
    $root.Margin = New-Object System.Windows.Thickness(20, 16, 20, 16)
    foreach ($height in 'Auto', '*', 'Auto') {
        $row = New-Object System.Windows.Controls.RowDefinition
        if ($height -eq 'Auto') { $row.Height = [System.Windows.GridLength]::Auto }
        else { $row.Height = New-Object System.Windows.GridLength(1, [System.Windows.GridUnitType]::Star) }
        [void]$root.RowDefinitions.Add($row)
    }

    # --- header -------------------------------------------------------------
    $head = New-Object System.Windows.Controls.StackPanel
    $head.Margin = New-Object System.Windows.Thickness(0, 0, 0, 10)
    $titleRow = New-Object System.Windows.Controls.StackPanel
    $titleRow.Orientation = [System.Windows.Controls.Orientation]::Horizontal
    $accent = New-Object System.Windows.Controls.Border
    $accent.Width = 4
    $accent.Height = 18
    $accent.CornerRadius = New-Object System.Windows.CornerRadius(2)
    $accent.Margin = New-Object System.Windows.Thickness(0, 2, 10, 0)
    $accent.Background = $owner.Resources['FmkBrand']
    [void]$titleRow.Children.Add($accent)

    $title = New-Object System.Windows.Controls.TextBlock
    $title.Text = 'Available updates'
    $title.FontSize = 15
    $title.FontWeight = [System.Windows.FontWeights]::SemiBold
    $title.FontFamily = 'Bahnschrift, Segoe UI Semibold, Segoe UI'
    $title.Foreground = $owner.Resources['FmkFg']
    $title.VerticalAlignment = [System.Windows.VerticalAlignment]::Center
    [void]$titleRow.Children.Add($title)
    [void]$head.Children.Add($titleRow)

    $subtitle = New-Object System.Windows.Controls.TextBlock
    $subtitle.Text = "$($updates.Count) update(s) found. Clear the ones you do not want, then update."
    $subtitle.FontSize = 11.5
    $subtitle.Margin = New-Object System.Windows.Thickness(14, 3, 0, 0)
    $subtitle.Foreground = $owner.Resources['FmkFgMuted']
    [void]$head.Children.Add($subtitle)
    [System.Windows.Controls.Grid]::SetRow($head, 0)
    [void]$root.Children.Add($head)

    # --- rows ---------------------------------------------------------------
    $scroll = New-Object System.Windows.Controls.ScrollViewer
    $scroll.VerticalScrollBarVisibility = [System.Windows.Controls.ScrollBarVisibility]::Auto
    $scroll.HorizontalScrollBarVisibility = [System.Windows.Controls.ScrollBarVisibility]::Disabled
    $listPanel = New-Object System.Windows.Controls.StackPanel
    $rows = New-Object System.Collections.ArrayList

    foreach ($update in $updates) {
        $note = ''
        $eligible = $true
        if ($pinned -contains $update.Id) { $note = 'pinned - stays on its version'; $eligible = $false }
        elseif (-not $update.Version) { $note = 'installed version unknown' }
        elseif (-not $update.Available) { $note = 'no newer version known'; $eligible = $false }

        $rowInfo = New-FmkUpdateRow -Update $update -Sync $Sync -Selected $eligible -Note $note
        $rowInfo.State.Eligible = $eligible
        $rowInfo.Check.Tag = $rowInfo.State
        $rowInfo.Check.Add_Click({
                $state = $this.Tag
                if ($state) { $state.IsSelected = [bool]$this.IsChecked }
                Update-FmkUpdateCounters
            })
        [void]$rows.Add($rowInfo)
        [void]$listPanel.Children.Add($rowInfo.Element)
    }
    $scroll.Content = $listPanel
    [System.Windows.Controls.Grid]::SetRow($scroll, 1)
    [void]$root.Children.Add($scroll)

    # --- footer -------------------------------------------------------------
    $bar = New-Object System.Windows.Controls.Grid
    $bar.Margin = New-Object System.Windows.Thickness(0, 12, 0, 0)
    $colLeft = New-Object System.Windows.Controls.ColumnDefinition
    $colLeft.Width = New-Object System.Windows.GridLength(1, [System.Windows.GridUnitType]::Star)
    $colRight = New-Object System.Windows.Controls.ColumnDefinition
    $colRight.Width = [System.Windows.GridLength]::Auto
    [void]$bar.ColumnDefinitions.Add($colLeft)
    [void]$bar.ColumnDefinitions.Add($colRight)

    $left = New-Object System.Windows.Controls.StackPanel
    $left.Orientation = [System.Windows.Controls.Orientation]::Horizontal
    $left.VerticalAlignment = [System.Windows.VerticalAlignment]::Center

    $selectAll = New-Object System.Windows.Controls.CheckBox
    $selectAll.Style = $owner.FindResource('FmkCheckBox')
    $selectAll.Content = 'Select all'
    $selectAll.VerticalAlignment = [System.Windows.VerticalAlignment]::Center
    [void]$left.Children.Add($selectAll)

    $countText = New-Object System.Windows.Controls.TextBlock
    $countText.FontSize = 11.5
    $countText.Margin = New-Object System.Windows.Thickness(16, 0, 0, 0)
    $countText.VerticalAlignment = [System.Windows.VerticalAlignment]::Center
    $countText.Foreground = $owner.Resources['FmkFgMuted']
    [void]$left.Children.Add($countText)
    [System.Windows.Controls.Grid]::SetColumn($left, 0)
    [void]$bar.Children.Add($left)

    $right = New-Object System.Windows.Controls.StackPanel
    $right.Orientation = [System.Windows.Controls.Orientation]::Horizontal
    $right.HorizontalAlignment = [System.Windows.HorizontalAlignment]::Right

    $close = New-Object System.Windows.Controls.Button
    $close.Content = 'Close'
    $close.Style = $owner.FindResource('GhostButton')
    $close.MinWidth = 88
    $close.Padding = New-Object System.Windows.Thickness(14, 6, 14, 6)
    $close.Margin = New-Object System.Windows.Thickness(0, 0, 8, 0)
    $close.IsCancel = $true
    $close.ToolTip = 'Close without updating anything'
    [void]$right.Children.Add($close)

    $updateAll = New-Object System.Windows.Controls.Button
    $updateAll.Content = 'Update all'
    $updateAll.Style = $owner.FindResource('GhostButton')
    $updateAll.MinWidth = 104
    $updateAll.Padding = New-Object System.Windows.Thickness(14, 6, 14, 6)
    $updateAll.Margin = New-Object System.Windows.Thickness(0, 0, 8, 0)
    $updateAll.ToolTip = 'Update every eligible package'
    [void]$right.Children.Add($updateAll)

    $updateSelected = New-Object System.Windows.Controls.Button
    $updateSelected.Content = 'Update selected (0)'
    $updateSelected.Style = $owner.FindResource('RunButton')
    $updateSelected.MinWidth = 150
    $updateSelected.Padding = New-Object System.Windows.Thickness(14, 6, 14, 6)
    $updateSelected.IsDefault = $true
    [void]$right.Children.Add($updateSelected)

    [System.Windows.Controls.Grid]::SetColumn($right, 1)
    [void]$bar.Children.Add($right)
    [System.Windows.Controls.Grid]::SetRow($bar, 2)
    [void]$root.Children.Add($bar)

    # Handlers read these through the sync hashtable: click handlers never close
    # over function locals.
    $Sync['UpdateRows'] = $rows
    $Sync['UpdateCountText'] = $countText
    $Sync['UpdateSelectedButton'] = $updateSelected
    $Sync['UpdateAllButton'] = $updateAll
    $Sync['UpdateSelectAll'] = $selectAll
    $Sync['UpdateDialog'] = $dlg

    $selectAll.Add_Click({
            $sync = $global:sync
            $on = [bool]$this.IsChecked
            foreach ($rowInfo in @($sync['UpdateRows'])) {
                if (-not $rowInfo.State.Eligible) { continue }
                $rowInfo.State.IsSelected = $on
                $rowInfo.Check.IsChecked = $on
            }
            Update-FmkUpdateCounters
        })

    $close.Add_Click({
            $global:sync['UpdateChoice'] = $null
            $global:sync['UpdateDialog'].Close()
        })

    $updateAll.Add_Click({
            $global:sync['UpdateChoice'] = [pscustomobject]@{ Mode = 'All'; Ids = @() }
            $global:sync['UpdateDialog'].Close()
        })

    $updateSelected.Add_Click({
            $sync = $global:sync
            $ids = @(@($sync['UpdateRows']) | Where-Object { $_.State.IsSelected } | ForEach-Object { $_.State.Id })
            $sync['UpdateChoice'] = [pscustomobject]@{ Mode = 'Selected'; Ids = @($ids) }
            $sync['UpdateDialog'].Close()
        })

    $dlg.Content = $root
    Update-FmkUpdateCounters

    try { [void]$dlg.ShowDialog() }
    finally {
        foreach ($key in 'UpdateRows', 'UpdateCountText', 'UpdateSelectedButton', 'UpdateAllButton', 'UpdateSelectAll', 'UpdateDialog') {
            $Sync.Remove($key)
        }
    }

    $choice = $null
    try { $choice = $Sync['UpdateChoice'] } catch { $choice = $null }
    $Sync['UpdateChoice'] = $null
    return $choice
}

function Show-FmkUpdatesCaughtUp {
    <# The empty state, as its own small window rather than an empty list. #>
    param([Parameter(Mandatory)]$Sync)

    $owner = $Sync.FmkWindow
    $dlg = New-Object System.Windows.Window
    $dlg.Title = 'FreeMixKit - Updates'
    $dlg.Width = 420
    $dlg.SizeToContent = [System.Windows.SizeToContent]::Height
    $dlg.ResizeMode = [System.Windows.ResizeMode]::NoResize
    $dlg.WindowStartupLocation = [System.Windows.WindowStartupLocation]::CenterOwner
    $dlg.ShowInTaskbar = $false
    $dlg.Owner = $owner
    $dlg.Background = $owner.Resources['FmkBgAlt']
    $dlg.Foreground = $owner.Resources['FmkFg']
    $dlg.FontFamily = 'Segoe UI'
    $dlg.FontSize = 12
    foreach ($key in @($owner.Resources.Keys)) {
        try { $dlg.Resources[$key] = $owner.Resources[$key] } catch { }
    }
    try { $dlg.Icon = $owner.Icon } catch { }
    $dlg.Add_SourceInitialized({ Set-FmkTitleBar -Window $this -Dark (-not [bool]$global:sync.IsLightTheme) })

    $panel = New-Object System.Windows.Controls.StackPanel
    $panel.Margin = New-Object System.Windows.Thickness(24, 20, 24, 18)

    $heading = New-Object System.Windows.Controls.TextBlock
    $heading.Text = "You're all caught up!"
    $heading.FontSize = 15
    $heading.FontWeight = [System.Windows.FontWeights]::SemiBold
    $heading.FontFamily = 'Bahnschrift, Segoe UI Semibold, Segoe UI'
    [void]$panel.Children.Add($heading)

    $body = New-Object System.Windows.Controls.TextBlock
    $body.Text = 'No updates available.'
    $body.Margin = New-Object System.Windows.Thickness(0, 4, 0, 16)
    $body.Foreground = $owner.Resources['FmkFgMuted']
    [void]$panel.Children.Add($body)

    $ok = New-Object System.Windows.Controls.Button
    $ok.Content = 'Close'
    $ok.Style = $owner.FindResource('RunButton')
    $ok.MinWidth = 96
    $ok.Padding = New-Object System.Windows.Thickness(14, 6, 14, 6)
    $ok.HorizontalAlignment = [System.Windows.HorizontalAlignment]::Right
    $ok.IsDefault = $true
    $ok.IsCancel = $true
    $ok.Add_Click({ $global:sync['UpdateCaughtUpDialog'].Close() })
    [void]$panel.Children.Add($ok)

    $dlg.Content = $panel
    $Sync['UpdateCaughtUpDialog'] = $dlg
    try { [void]$dlg.ShowDialog() }
    finally { $Sync.Remove('UpdateCaughtUpDialog') }
}

function Invoke-FmkUpdateFlow {
    <#
        Called on the UI thread after a WinGet discovery run. Shows the chooser,
        runs the existing module with the chosen mode, then re-opens the chooser
        with whatever is still pending. Bounded, so a failing update cannot loop
        forever.
    #>
    param([Parameter(Mandatory)]$Sync)

    if ([bool]$Sync['UpdateFlowActive']) { return }
    $Sync['UpdateFlowActive'] = $true
    try {
        for ($round = 0; $round -lt 5; $round++) {
            $updates = @()
            if ($Sync.ContainsKey('WingetUpdates')) { $updates = @($Sync['WingetUpdates']) }
            if ($updates.Count -eq 0) {
                Show-FmkUpdatesCaughtUp -Sync $Sync
                return
            }

            $choice = Show-FmkUpdatesWindow -Sync $Sync
            if (-not $choice) { return }

            if ($choice.Mode -eq 'All') {
                $Sync['Selection_WingetUpgrade'] = 'All'
            }
            else {
                $ids = @($choice.Ids)
                if ($ids.Count -eq 0) { return }
                $Sync['Selection_WingetIds'] = $ids
                $Sync['Selection_WingetUpgrade'] = 'Selected'
            }

            # Same engine, busy overlay and cancellation as any other task.
            $result = Invoke-FmkModule -ActionKey 'WingetUpgrade' -Sync $Sync
            if (-not $result) { return }
            if ($result.Status -eq 'Canceled') { return }
        }
    }
    finally {
        $Sync.Remove('UpdateFlowActive')
    }
}
