# ==============================================================================
# BOOT
# ==============================================================================
# Loads the XAML, builds the $sync state object every other piece talks
# through, wires the chrome events, and shows the window.
#
# $sync is a [hashtable]::Synchronized() shared with the background runspaces --
# the same pattern WinUtil uses. Event handlers reach it through $global:sync,
# never through a captured local (PowerShell scriptblocks do not close over the
# scope they were created in).

function Get-FmkConsoleHandle {
    if (-not ('FmkNative.ConsoleHost' -as [type])) {
        Add-Type -Namespace FmkNative -Name ConsoleHost -MemberDefinition @'
[DllImport("kernel32.dll")] public static extern IntPtr GetConsoleWindow();
[DllImport("user32.dll")] public static extern bool ShowWindow(IntPtr hWnd, int nCmdShow);
'@
    }
    return [FmkNative.ConsoleHost]::GetConsoleWindow()
}

function Hide-FmkConsole {
    <# SW_HIDE. Called once the window is up so only the GUI is visible. #>
    try {
        $handle = Get-FmkConsoleHandle
        if ($handle -ne [IntPtr]::Zero) { [void][FmkNative.ConsoleHost]::ShowWindow($handle, 0) }
    }
    catch { }
}

function Show-FmkConsole {
    <# SW_SHOW. Restored on exit and on crash, so a failure is never silent. #>
    try {
        $handle = Get-FmkConsoleHandle
        if ($handle -ne [IntPtr]::Zero) { [void][FmkNative.ConsoleHost]::ShowWindow($handle, 5) }
    }
    catch { }
}

function New-FmkSyncState {
    <#
        Builds $sync and populates it from every x:Name in the XAML, so adding
        a named element to ui.xaml is enough to make it reachable as
        $sync.<Name> -- no second list to keep in step.
    #>
    param([Parameter(Mandatory)]$Window, [Parameter(Mandatory)][string]$Xaml)

    $sync = [hashtable]::Synchronized(@{})
    $sync.FmkWindow = $Window
    # Only ever touched on the UI thread, but the busy-state code walks it.
    $sync.RunButtons = New-Object System.Collections.ArrayList
    # Re-entrancy flag read by Invoke-FmkModule. Lives on $sync rather than in a
    # function-local because the click handlers are separate scopes.
    $sync.Busy = $false
    $sync.BusyLabel = $null
    # Filled by Build-FmkCards: category -> list of @{ Heading; Body } sections.
    $sync.CardSections = @{}
    # category -> the search term last applied to it, so Apply-FmkFilter can tell
    # a changed query (reset the scroll) from a plain page switch (keep it).
    $sync.FilterTerms = @{}
    $sync.ActiveCategory = $null
    # Selected Software group chip (unset means All). Lives on $sync so the
    # click handlers -- separate scopes that only see $global:sync -- can share
    # it with Apply-FmkFilter.
    $sync.SoftwareGroup = $null
    # Software multi-select queue. SoftwareSelection is an ArrayList whose order
    # IS the install order (append on select, remove on deselect). QueueRunning
    # plus Busy guards duplicate runs. CancelRequested stops the active child
    # process; QueueCancel also skips the rest of a selected install queue.
    $sync.SoftwareSelection = New-Object System.Collections.ArrayList
    $sync.QueueRunning = $false
    $sync.QueueCancel = $false
    $sync.CancelRequested = $false
    # Queue progress accounting, read by Update-FmkObservedProgress: totals
    # and completed counts are task facts, never estimates.
    $sync.QueueTotal = 0
    $sync.QueueDone = 0
    $sync.ObservedItemPercent = -1
    $sync.ObservedItemSent = -1
    # Shared progress state, applied by Set-FmkBusyNow. Empty mode means
    # "decide from Busy": indeterminate while busy, hidden when idle.
    $sync.PendingProgressMode = ''
    $sync.PendingProgressValue = 0
    # Which palette was baked into the XAML and, separately, the palette that is
    # actually on screen (System resolves to Dark or Light). Both are tracked so
    # a switch back to "System" knows what it is switching from.
    $sync.Theme = $null
    $sync.EffectiveTheme = $null
    $sync.IsLightTheme = $false
    # Presentation preferences: playful lines + the fader animation. Defaults to
    # the Windows animation setting and is persisted in ui-state.json.
    $sync.MotionEnabled = $true
    $sync.PlayfulIndex = 0
    $sync.PendingPlayful = ''
    # Per-task presentation state, read by Set-FmkBusyNow.
    $sync.TaskStartedAt = $null
    $sync.TaskDismissed = $false
    $sync.PendingWasBusy = $false
    $sync.PendingTerminalStatus = ''
    $sync.PendingTerminalColor = 'FmkFgMuted'
    $sync.ActivityTimer = $null
    $sync.ActivityPhase = 0
    $sync.TaskbarClearTimer = $null
    $sync.Dialog = $null
    $sync.DialogResult = $false
    # Set by module actions that want to report what they changed.
    $sync.LastResult = $null

    foreach ($match in [regex]::Matches($Xaml, 'x:Name="([^"]+)"')) {
        $name = $match.Groups[1].Value
        $element = $Window.FindName($name)
        if ($element) { $sync[$name] = $element }
    }

    # --------------------------------------------------------------------------
    # Marshalling delegates.
    #
    # These are built HERE, on the UI thread, and stored on $sync so a background
    # runspace can call $window.Dispatcher.Invoke($sync.ActLogFlush).
    #
    # Why it matters: a scriptblock created in the runspace carries the
    # runspace's own session state, and invoking that delegate from the UI thread
    # would re-enter the very runspace that is currently blocked waiting on the
    # Invoke -- PowerShell session state is not thread-safe, so that is a
    # deadlock at best. Passing a plain .NET delegate that was compiled against
    # the UI thread's session state avoids the problem entirely: the runspace
    # only ever hands over an object reference.
    #
    # The delegates take no arguments by design. Everything they need is parked
    # on $sync by the caller first, which is also what makes them reusable.
    # --------------------------------------------------------------------------
    $sync.ActLogFlush = [action]{ Add-FmkLogLine -Text $global:sync.PendingLogText -ColorKey $global:sync.PendingLogColor }
    $sync.ActStatus = [action]{ Set-FmkStatusNow }
    $sync.ActBusy = [action]{ Set-FmkBusyNow }
    $sync.ActShowDialog = [action]{ New-FmkConfirmWindow }

    return $sync
}

function Set-FmkTitleBar {
    <#
        Paints the standard window chrome to match the palette.

        WinUtil keeps the ordinary title bar rather than drawing its own, and so
        do we -- but Windows draws that bar light unless asked otherwise, which
        leaves a white strip across the top of an otherwise dark window.
    #>
    param(
        [Parameter(Mandatory)]$Window,
        [bool]$Dark = $true
    )

    try {
        if (-not ('FmkNative.Dwm' -as [type])) {
            Add-Type -Namespace FmkNative -Name Dwm -MemberDefinition @'
[DllImport("dwmapi.dll")] public static extern int DwmSetWindowAttribute(IntPtr hwnd, int attr, ref int value, int size);
'@
        }

        # Creates the HWND if it does not exist yet, which is why this can run
        # before Show.
        $handle = (New-Object System.Windows.Interop.WindowInteropHelper($Window)).Handle
        if ($handle -eq [IntPtr]::Zero) { return }

        $value = if ($Dark) { 1 } else { 0 }
        # 20 is DWMWA_USE_IMMERSIVE_DARK_MODE from Win10 20H1 on. Builds in the
        # 17763..18984 window only understood 19, and return a failure code for
        # 20, so fall back rather than guessing the build.
        $hr = [FmkNative.Dwm]::DwmSetWindowAttribute($handle, 20, [ref]$value, 4)
        if ($hr -ne 0) { [void][FmkNative.Dwm]::DwmSetWindowAttribute($handle, 19, [ref]$value, 4) }
    }
    catch {
        # Cosmetic only: a light title bar is not worth failing startup over.
    }
}

function Get-FmkUiStatePath {
    <# Where the window remembers itself. State root is the temp folder, so this
       is scratch data that a Windows clean-up may reclaim -- losing it only
       costs one launch at the default size and page. #>
    if (-not $DataRoot) { return $null }
    return (Join-Path $DataRoot 'ui-state.json')
}

function Get-FmkUiState {
    <# Saved {width,height,page}, or an empty hashtable when absent/unreadable. #>
    $path = Get-FmkUiStatePath
    if (-not $path -or -not (Test-Path -LiteralPath $path)) { return @{} }
    try {
        $data = Get-Content -LiteralPath $path -Raw -ErrorAction Stop | ConvertFrom-Json
        $state = @{}
        if ($data.width) { $state['width'] = [double]$data.width }
        if ($data.height) { $state['height'] = [double]$data.height }
        if ($data.page) { $state['page'] = [string]$data.page }
        # Per-page List/Grid choices. Unknown values are dropped rather than
        # trusted, so a hand-edited file cannot put a page in a broken mode.
        if ($data.layouts) {
            $layouts = @{}
            foreach ($prop in $data.layouts.PSObject.Properties) {
                if ($FmkLayoutModes -contains [string]$prop.Value) { $layouts[$prop.Name] = [string]$prop.Value }
            }
            $state['layouts'] = $layouts
        }
        if ($data.sort -and ($FmkSoftwareSorts -contains [string]$data.sort)) {
            $state['sort'] = [string]$data.sort
        }
        if ($data.theme -and ($FmkThemeChoices -contains [string]$data.theme)) {
            $state['theme'] = [string]$data.theme
        }
        if ($null -ne $data.motion) { $state['motion'] = [bool]$data.motion }
        if ($null -ne $data.maximized) { $state['maximized'] = [bool]$data.maximized }
        return $state
    }
    catch {
        # A corrupt file must not stop the app from opening.
        return @{}
    }
}

function Update-FmkLegacyLayout {
    <#
        Activation defaults to List. State written before that default existed
        carries "Activation": "Grid" -- a value seeded by the app, not chosen by
        the user -- so it is dropped once, marked in the state file. Every other
        page's layout, and any Activation choice made after this, is kept.
        Pure: takes the loaded state and the layouts hashtable, changes only the
        legacy entry. Separate from Initialize-FmkUi so it can be tested.
    #>
    param($State, $Layouts)

    if (-not $Layouts) { return }
    if ($State -and $State['layoutDefault']) { return }
    if ($Layouts.ContainsKey('Activation')) { $Layouts.Remove('Activation') }
}

function Save-FmkUiState {
    <# Persists the window size and the open page. Never throws: a read-only or
       full temp folder is not worth failing a shutdown over. #>
    param([Parameter(Mandatory)]$Sync)

    try {
        $path = Get-FmkUiStatePath
        if (-not $path) { return }
        $window = $Sync.FmkWindow
        $width = $window.Width
        $height = $window.Height
        # A maximized window reports the screen size; storing that would make
        # the next launch open "maximized" as a fixed window with no way back.
        if ($window.WindowState -ne [System.Windows.WindowState]::Normal) {
            if ($window.RestoreBounds.Width -gt 0) {
                $width = $window.RestoreBounds.Width
                $height = $window.RestoreBounds.Height
            }
        }
        $layouts = @{}
        if ($Sync.Layouts) {
            foreach ($name in $Sync.Layouts.Keys) { $layouts[[string]$name] = [string]$Sync.Layouts[$name] }
        }
        $payload = [ordered]@{
            width     = [int][math]::Round($width)
            height    = [int][math]::Round($height)
            page      = [string]$Sync.ActiveCategory
            layouts   = $layouts
            sort      = [string]$Sync.SoftwareSortKey
            theme     = [string]$Sync.Theme
            layoutDefault = 'activation-list-v1'
            motion    = [bool]$Sync.MotionEnabled
            maximized = ($window.WindowState -eq [System.Windows.WindowState]::Maximized)
        }
        ($payload | ConvertTo-Json -Compress) | Set-Content -LiteralPath $path -Encoding UTF8 -Force
    }
    catch { }
}

function Update-FmkThemeButtons {
    <# Marks the selected theme button. Tag="active" is the same convention the
       nav buttons and chips use, so the visual state has one implementation. #>
    param([Parameter(Mandatory)]$Sync)
    foreach ($name in 'ThemeDark', 'ThemeLight', 'ThemeSystem') {
        $btn = $null
        try { $btn = $Sync[$name] } catch { $btn = $null }
        if ($btn) { $btn.Tag = if ($btn.Uid -eq $Sync.Theme) { 'active' } else { $null } }
    }
}

function Set-FmkMotion {
    <#
        Applies the animation/playful-lines preference immediately: the activity
        timer stops when motion is off, the overlay's playful line hides, and a
        button label that already includes Effects stays truthful.
    #>
    param([Parameter(Mandatory)]$Sync, [Parameter(Mandatory)][bool]$Enabled)

    $Sync.MotionEnabled = $Enabled
    if ($Sync.MotionToggle) {
        $state = if ($Enabled) { 'on' } else { 'off' }
        $Sync.MotionToggle.ToolTip = "Playful status messages and loading animation: $state"
        $Sync.MotionToggle.Opacity = if ($Enabled) { 1.0 } else { 0.55 }
    }
    if (-not $Enabled) {
        if ($Sync.ActivityTimer) {
            try { $Sync.ActivityTimer.Stop() } catch { }
            $Sync.ActivityTimer = $null
        }
        Set-FmkActivityBars -Bar1 $Sync.OutputBar1 -Bar2 $Sync.OutputBar2 -Bar3 $Sync.OutputBar3 -Still
        Set-FmkActivityBars -Bar1 $Sync.OverlayBar1 -Bar2 $Sync.OverlayBar2 -Bar3 $Sync.OverlayBar3 -Still
        if ($Sync.BusyOverlayPlayful) { $Sync.BusyOverlayPlayful.Visibility = [System.Windows.Visibility]::Collapsed }
    }
    elseif ([bool]$Sync.PendingBusy) {
        Start-FmkActivity -Sync $Sync
    }
}

function Initialize-FmkUi {
    param(
        [Parameter(Mandatory)][string]$Xaml,
        [string]$Version = '',
        [string]$IconPath = '',
        [string]$Theme = ''
    )

    Add-Type -AssemblyName PresentationFramework, PresentationCore, WindowsBase -ErrorAction SilentlyContinue

    # The application identity has to be set before the window exists: Windows
    # snapshots it when the HWND is registered, which is what replaces the
    # generic PowerShell taskbar identity.
    Initialize-FmkAppUserModelId

    # Saved preferences are read BEFORE the XAML is themed, so the very first
    # paint is already in the user's theme (no flash, no second parse).
    $state = Get-FmkUiState
    $themeChoice = 'Dark'
    if ($state['theme'] -and ($FmkThemeChoices -contains $state['theme'])) { $themeChoice = [string]$state['theme'] }
    elseif ($Theme -and ($FmkThemeChoices -contains $Theme)) { $themeChoice = $Theme }
    $resolvedTheme = Resolve-FmkTheme -Name $themeChoice

    $themed = Get-FmkThemedXaml -Xaml $Xaml -Theme $resolvedTheme
    $window = [System.Windows.Markup.XamlReader]::Parse($themed)

    if ($IconPath -and (Test-Path -LiteralPath $IconPath)) {
        try {
            # OnLoad decodes eagerly and releases the file: the embedded icon
            # is rewritten to temp on every launch, so a lingering read lock
            # here would break the next startup. This Icon feeds the title bar
            # and the taskbar button.
            $iconUri = New-Object System.Uri($IconPath)
            $window.Icon = [System.Windows.Media.Imaging.BitmapFrame]::Create(
                $iconUri,
                [System.Windows.Media.Imaging.BitmapCreateOptions]::None,
                [System.Windows.Media.Imaging.BitmapCacheOption]::OnLoad)
        }
        catch { }
    }

    $sync = New-FmkSyncState -Window $window -Xaml $Xaml
    $sync.Theme = $themeChoice
    $sync.EffectiveTheme = $resolvedTheme
    $sync.IsLightTheme = ($resolvedTheme -eq 'Light')
    # Motion defaults to the Windows animation setting; an explicit user choice
    # in ui-state.json wins.
    $motionDefault = $true
    try { $motionDefault = [bool][System.Windows.SystemParameters]::ClientAreaAnimation } catch { $motionDefault = $true }
    $motion = $motionDefault
    if ($null -ne $state['motion']) { $motion = [bool]$state['motion'] }

    # Taskbar surface for progress and end-state overlays. Created explicitly so
    # Set-FmkTaskbarState never has to handle a null. Status bar is a real
    # TaskbarItemInfo, which is WPF's managed wrapper over ITaskbarList3.
    try { $window.TaskbarItemInfo = New-Object System.Windows.Shell.TaskbarItemInfo } catch { }
    # Layout and sort defaults, overridden by saved state below. List is the
    # default for every page; Software is alphabetical until changed.
    $sync.Layouts = @{}
    $sync.SoftwareSortKey = 'NameAZ'
    # Must be global before anything can log or marshal a call.
    $global:sync = $sync

    if ($Version -and $sync.VersionBadge) { $sync.VersionBadge.Text = "v$Version" }

    # Saved UI preferences are read before the cards are built, so the first
    # paint is already in the user's layout and sort order (no rebuild flash).
    if ($state['layouts']) {
        $sync.Layouts = $state['layouts']
        Update-FmkLegacyLayout -State $state -Layouts $sync.Layouts
    }
    $sync.LayoutDefault = 'activation-list-v1'
    if ($state['sort']) { $sync.SoftwareSortKey = $state['sort'] }

    Build-FmkNav -Sync $sync
    Build-FmkCards -Sync $sync
    Update-FmkThemeButtons -Sync $sync
    Set-FmkMotion -Sync $sync -Enabled $motion

    # Marks that are downloaded rather than committed. The fetch starts on the
    # FIRST timer tick, not here: opening the runspace and parsing the library
    # costs about a second of CPU, and doing it inline with the first paint made
    # a cold start take twice as long. 700 ms later the window is already on
    # screen, so the same work is invisible. Tiles repaint as files land; a slow
    # or missing server costs nothing but a monogram that stays put.
    $logoTimer = New-Object System.Windows.Threading.DispatcherTimer
    $logoTimer.Interval = [TimeSpan]::FromMilliseconds(700)
    $logoTimer.Add_Tick({
            $syncState = $global:sync
            if (-not $syncState) { $logoTimer.Stop(); return }
            if ($null -eq $script:FmkLogoPending -and -not (Test-FmkLogoCacheComplete)) {
                if (Start-FmkLogoPrefetch -Sync $syncState) { return }
            }
            $pending = Update-FmkLogoImages
            if ($pending -eq 0 -and (Test-FmkLogoPrefetchFinished)) { $logoTimer.Stop() }
        })
    $logoTimer.Start()

    # Restore the last window size and page. The size is clamped to the XAML
    # minimums as well as to the screen, so a state file written on a big
    # monitor cannot force a window that will not fit here.
    if ($state['width'] -and $state['height']) {
        $window.Width = [math]::Max($window.MinWidth, $state['width'])
        $window.Height = [math]::Max($window.MinHeight, $state['height'])
    }
    $startPage = $FmkCategories[0]
    if ($state['page'] -and ($FmkCategories -contains $state['page'])) { $startPage = $state['page'] }
    Set-FmkPage -Category $startPage -Sync $sync
    try { Update-FmkInstallButton -Sync $sync } catch { }
    if ($state['maximized']) {
        # Restore a maximized session. The size is left alone; the maximize
        # itself is applied by Windows, which is what keeps the frame outside
        # the work area rather than forcing a hard-coded 1366x768.
        $window.WindowState = [System.Windows.WindowState]::Maximized
    }

    # --- chrome events --------------------------------------------------------
    $sync.SearchBox.Add_TextChanged({
            Apply-FmkFilter -Sync $global:sync
        })

    # Software multi-select action bar. Handlers read $global:sync, never
    # locals, because scriptblocks do not close over the creating scope.
    try {
        if ($sync.InstallSelectedButton) {
            $sync.InstallSelectedButton.Add_Click({
                    [void](Invoke-FmkSoftwareQueue -Sync $global:sync)
                })
        }
        if ($sync.ClearSelectionButton) {
            $sync.ClearSelectionButton.Add_Click({
                    Clear-FmkSoftwareSelection -Sync $global:sync
                })
        }
        # The overlay Stop button is available for any active task. Handlers
        # read $global:sync, never locals,
        # because scriptblocks do not close over the creating scope.
        if ($sync.TaskCancelButton) {
            $sync.TaskCancelButton.Add_Click({
                    Request-FmkTaskCancel -Sync $global:sync
                })
        }
        # Dismiss the overlay without touching the task: output keeps streaming
        # in the log pane, which is outside the scrim.
        if ($sync.BusyOverlayDismissButton) {
            $sync.BusyOverlayDismissButton.Add_Click({
                    $global:sync.TaskDismissed = $true
                    if ($global:sync.BusyOverlay) {
                        $global:sync.BusyOverlay.Visibility = [System.Windows.Visibility]::Collapsed
                    }
                })
        }
        if ($sync.GlobalRiskHelpButton) {
            $sync.GlobalRiskHelpButton.Add_Click({ Show-FmkRiskHelp })
        }
        # WinGet Upgrade runs from the Software page action bar, so it has no
        # card and no dropdown: the mode is always discovery, and the graphical
        # chooser opens by itself when that run ends (04-runspace.ps1). Added to
        # RunButtons so the same busy lock that greys out the cards greys out
        # this button; the selection count does not apply to it.
        if ($sync.UpdatesButton) {
            [void]$sync.RunButtons.Add($sync.UpdatesButton)
            [void]$sync.UpdatesButton.Add_Click({
                    $state = $global:sync
                    if (-not $state) { return }
                    # Uid carries the module key, exactly like a card's run button,
                    # so the wiring test's "every RunButton targets a module" holds.
                    $key = [string]$this.Uid
                    if (-not $key) { return }
                    $state["Selection_$key"] = 'List'
                    Write-Log 'Requested: check for available updates' 'Muted'
                    [void](Invoke-FmkModule -ActionKey $key -Sync $state)
                })
        }
        if ($sync.AboutButton) {
            $sync.AboutButton.Add_Click({ Set-FmkPage -Category 'About' -Sync $global:sync })
        }
        if ($sync.MotionToggle) {
            $sync.MotionToggle.Add_Click({
                    $state = $global:sync
                    $next = -not [bool]$state.MotionEnabled
                    Set-FmkMotion -Sync $state -Enabled $next
                    try { Save-FmkUiState -Sync $state } catch { }
                    if (-not $next) { Write-Log 'Playful messages and loading animation disabled.' 'Muted' }
                })
        }
        # Theme selector. Each button carries its choice in Uid; the click
        # applies the palette to the live window and persists the choice.
        foreach ($themeButton in @($sync.ThemeDark, $sync.ThemeLight, $sync.ThemeSystem)) {
            if (-not $themeButton) { continue }
            [void]$themeButton.Add_Click({
                    $state = $global:sync
                    $choice = [string]$this.Uid
                    if (-not $choice) { return }
                    if ($choice -eq [string]$state.Theme) { return }
                    $state.Theme = $choice
                    [void](Set-FmkLiveTheme -Sync $state -Name $choice)
                    Update-FmkThemeButtons -Sync $state
                    try { Save-FmkUiState -Sync $state } catch { }
                    $shown = if ($choice -eq 'System') { "System ($($state.EffectiveTheme))" } else { $choice }
                    Write-Log "Theme switched to $shown." 'Muted'
                })
        }
    }
    catch { }

    # Title bar colour. On SourceInitialized rather than before Show: the
    # attribute is dropped if it is set on an HWND DWM has not composited yet,
    # which is the state the window is in until it is shown.
    $window.Add_SourceInitialized({
            Set-FmkTitleBar -Window $this -Dark ($global:sync.IsLightTheme -eq $false)
            # Keep the window inside the work area (taskbar excluded) at any DPI.
            # WPF units are device-independent, and WorkArea is reported in the
            # same units, so no manual DPI math is needed. Only shrink, never
            # grow: the XAML size stands on large displays, and the user can
            # still resize (ResizeMode stays CanResize).
            try {
                $area = [System.Windows.SystemParameters]::WorkArea
                # Never set MaxWidth/MaxHeight here. A maximized window is
                # deliberately wider than the work area on Windows (the resize
                # frame extends past the screen edges), so a maximum equal to
                # the work area makes WPF lay the content out smaller than the
                # frame DWM paints -- the 8px black strips on the right and
                # bottom at 1366x768. Only the normal-state size is clamped.
                if ($this.WindowState -eq [System.Windows.WindowState]::Normal) {
                    if ($this.Width -gt $area.Width) { $this.Width = $area.Width }
                    if ($this.Height -gt $area.Height) { $this.Height = $area.Height }

                    # Center explicitly AFTER the clamp. WindowStartupLocation is
                    # CenterScreen, but it is applied while showing, i.e. before (or
                    # racing with) this handler: on a screen shorter than the XAML
                    # height the window was centered as the taller size and the top
                    # ended up above the screen edge (y = -40 was observed). Placing
                    # it here is the only way the result is centered for the size it
                    # actually ends up with.
                    $left = $area.Left + (($area.Width - $this.Width) / 2)
                    $top = $area.Top + (($area.Height - $this.Height) / 2)
                    if ($left -lt $area.Left) { $left = $area.Left }
                    if ($top -lt $area.Top) { $top = $area.Top }
                    $this.Left = [math]::Round($left)
                    $this.Top = [math]::Round($top)
                }
            }
            catch { }
        })

    # Console collapse. Set-FmkConsoleExpanded owns the row height and the
    # chevron; the click flips whatever state the row is currently in.
    $sync.LogToggle.Add_Click({
            $row = $global:sync.RootGrid.RowDefinitions[2]
            $isCollapsed = $row.Height.Value -le $FmkConsoleCollapsedHeight
            Set-FmkConsoleExpanded -Sync $global:sync -Expanded $isCollapsed
        })

    $window.Add_Closing({
            try { Save-FmkUiState -Sync $global:sync } catch { }
            try { Export-SessionResults } catch { }
            try { if ($global:sync.ActivityTimer) { $global:sync.ActivityTimer.Stop() } } catch { }
            try { if ($global:sync.TaskbarClearTimer) { $global:sync.TaskbarClearTimer.Stop() } } catch { }
            try { Clear-FmkTaskbarState -Sync $global:sync } catch { }
        })

    $window.Add_Closed({
            Show-FmkConsole
        })

    Write-Log "FreeMixKit v$Version started." "Success"
    Write-Log "OS: $($SysInfo.OS) | CPU: $($SysInfo.CPU) | RAM: $($SysInfo.RAM)" "Info"

    Hide-FmkConsole
    try {
        [void]$window.ShowDialog()
    }
    finally {
        # Also covers the path where ShowDialog throws rather than closing.
        Show-FmkConsole
        $global:sync = $null
    }
}
