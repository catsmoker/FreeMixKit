# ==============================================================================
# LOGGING AND STATUS
# ==============================================================================
# Write-Log keeps its original signature and file-append behaviour, so the ~30
# call sites inside the module bodies work unchanged. The only difference is
# that output also goes to the UI log pane when a window exists.
#
# SCOPE: the UI is reached through delegates built on the UI thread at boot and
# stored on $sync (see New-FmkSyncState). Scriptblocks are never created in a
# background runspace and handed to Dispatcher.Invoke -- a scriptblock carries
# the session state it was created in, so that would re-enter the runspace that
# is currently blocked on the Invoke. Instead the caller parks its arguments on
# $sync, which is thread-safe, and the UI-thread delegate reads them back.
#
# Write-Log is reached from the UI thread *and* from background runspaces, so
# both paths exist and Invoke (not BeginInvoke) keeps log order matching
# execution order. On the UI thread it runs inline.

$FmkLogColorKeys = @{
    Info    = 'FmkFg'
    Success = 'FmkRiskLow'
    Warn    = 'FmkRiskMed'
    Error   = 'FmkRiskHigh'
    # Framework lifecycle chatter (dispatch notices, selection echoes) renders
    # muted gray so it stays structurally distinct from real tool output
    # (white/amber/red) and from result verdicts (green/amber/red).
    Muted   = 'FmkFgMuted'
}

# Bounded so a chatty module cannot grow the document without limit.
$FmkMaxLogLines = 2000

# ------------------------------------------------------------------------------
# Task presentation: playful status lines, the activity indicator and elapsed
# time. One table, one timer, one place that decides what a running task looks
# like, so every module (download, repair, cleanup, install) is presented the
# same way.
#
# The playful line is always a SEPARATE line above the technical status, never a
# replacement for it: a joke must never hide an exit code, an error or a
# percentage. Rotation is once per task, not once per second, so nothing moves
# distractingly.
# ------------------------------------------------------------------------------
$FmkPlayfulLines = @{
    General  = @(
        'Doing the boring stuff for you...',
        'Summoning PowerShell...',
        'Making Windows behave.',
        'Hold tight. Magic is happening.',
        'One less thing to do manually.',
        'Working smarter, not harder.'
    )
    Repair   = @(
        'Fixing Windows being Windows...',
        'Convincing Windows to cooperate...',
        'Repairing the digital chaos...'
    )
    Cleanup  = @(
        'Taking out the digital trash...',
        'Evicting unnecessary files...',
        'Making room for better things...'
    )
    Download = @(
        'Collecting the ingredients...',
        'Bringing in reinforcements...',
        'Fetching the good stuff...'
    )
    Cancel   = @('Stopping safely...', 'Wrapping things up...')
    Success  = @('Mission accomplished.', 'Done. You are good to go.', 'One less problem.')
    Failure  = @('Something did not go as planned.')
}

function Get-FmkStatusContext {
    <#
        Best-fit context for a task label. Keywords rather than a per-module
        table: the registry already names each task honestly ("System Repair",
        "System Cleanup", "WinGet Upgrade"), and this keeps that the single
        source of truth.
    #>
    param([string]$Text = '')
    $t = $Text.ToLowerInvariant()
    if ($t -match 'repair|dism|sfc|resolution|gamebar|game bar') { return 'Repair' }
    if ($t -match 'clean|junk|reclaim|cache|memory|ram') { return 'Cleanup' }
    if ($t -match 'install|download|fetch|launch|upgrade|patch|activate') { return 'Download' }
    return 'General'
}

function Get-FmkPlayfulLine {
    <#
        One line from a context pool. The index advances per task so two runs of
        the same module do not always show the same sentence, and no randomness
        is evaluated while idle.
    #>
    param([Parameter(Mandatory)][string]$Context, $Sync = $null)
    if (-not $Sync) { $Sync = $global:sync }
    $pool = $FmkPlayfulLines[$Context]
    if (-not $pool) { $pool = $FmkPlayfulLines['General'] }
    $index = 0
    if ($Sync) {
        try { $index = [int]$Sync.PlayfulIndex } catch { $index = 0 }
        $Sync.PlayfulIndex = $index + 1
    }
    return [string]$pool[$index % $pool.Count]
}

function Format-FmkElapsed {
    <# Seconds as m:ss, or h:mm:ss past an hour. #>
    param([double]$Seconds = 0)
    if ($Seconds -lt 0) { $Seconds = 0 }
    $span = [TimeSpan]::FromSeconds([Math]::Floor($Seconds))
    if ($span.TotalHours -ge 1) { return ('{0}:{1:00}:{2:00}' -f [int]$span.TotalHours, $span.Minutes, $span.Seconds) }
    return ('{0}:{1:00}' -f [int]$span.TotalMinutes, $span.Seconds)
}

function Set-FmkActivityBars {
    <#
        Applies one frame of the fader animation to one bar triple. Pure UI: the
        bars are three Borders whose heights are the only thing that changes, so
        no layout of the page is invalidated.
    #>
    param($Bar1, $Bar2, $Bar3, [int]$Phase = 0, [switch]$Still)

    # A hashtable of triples, not an array of arrays: PowerShell flattens
    # @(@(a,b,c)) into (a,b,c), and indexing the result returned $null for the
    # second and third bar.
    $frames = @{
        0 = @(5, 10, 15)
        1 = @(10, 15, 5)
        2 = @(15, 5, 10)
    }
    if ($Still) { $frame = @(9, 14, 6) }
    else { $frame = $frames[$Phase % 3] }
    try {
        if ($Bar1) { $Bar1.Height = $frame[0] }
        if ($Bar2) { $Bar2.Height = $frame[1] }
        if ($Bar3) { $Bar3.Height = $frame[2] }
    }
    catch { }
}

function Start-FmkActivity {
    <#
        Shows the output-strip indicator and, when motion is enabled, starts the
        single frame timer that also refreshes the elapsed clock. Called on the
        UI thread from Set-FmkBusyNow; a no-op when already running.
    #>
    param([Parameter(Mandatory)]$Sync)

    if ($Sync.OutputActivity) {
        $Sync.OutputActivity.Visibility = [System.Windows.Visibility]::Visible
    }

    $motion = $true
    try { $motion = [bool]$Sync.MotionEnabled } catch { $motion = $true }

    if (-not $motion) {
        # Reduced motion: the bars stay still, but the elapsed clock is real
        # information and keeps counting once per second.
        Set-FmkActivityBars -Bar1 $Sync.OutputBar1 -Bar2 $Sync.OutputBar2 -Bar3 $Sync.OutputBar3 -Still
        Set-FmkActivityBars -Bar1 $Sync.OverlayBar1 -Bar2 $Sync.OverlayBar2 -Bar3 $Sync.OverlayBar3 -Still
    }
    # Fill the clock immediately rather than one tick later.
    Update-FmkElapsedLabel -Sync $Sync

    if ($Sync.ActivityTimer) { return }
    $timer = New-Object System.Windows.Threading.DispatcherTimer
    $timer.Interval = [TimeSpan]::FromMilliseconds($(if ($motion) { 120 } else { 1000 }))
    [void]$timer.Add_Tick({ Update-FmkActivityFrame -Sync $global:sync })
    $Sync.ActivityTimer = $timer
    $Sync.ActivityPhase = 0
    $timer.Start()
}

function Stop-FmkActivity {
    <# Stops the timer and hides the strip indicator. The overlay is hidden
       separately, so nothing keeps ticking once an operation ends. #>
    param([Parameter(Mandatory)]$Sync)

    if ($Sync.ActivityTimer) {
        try { $Sync.ActivityTimer.Stop() } catch { }
        $Sync.ActivityTimer = $null
    }
    if ($Sync.OutputActivity) {
        $Sync.OutputActivity.Visibility = [System.Windows.Visibility]::Collapsed
    }
}

function Update-FmkActivityFrame {
    <# One timer tick: advance the faders and refresh the elapsed clock. #>
    param([Parameter(Mandatory)]$Sync)

    $phase = 0
    try { $phase = [int]$Sync.ActivityPhase + 1 } catch { $phase = 1 }
    $Sync.ActivityPhase = $phase
    if ([bool]$Sync.MotionEnabled) {
        Set-FmkActivityBars -Bar1 $Sync.OutputBar1 -Bar2 $Sync.OutputBar2 -Bar3 $Sync.OutputBar3 -Phase $phase
        if ($Sync.BusyOverlay -and $Sync.BusyOverlay.Visibility -eq [System.Windows.Visibility]::Visible) {
            Set-FmkActivityBars -Bar1 $Sync.OverlayBar1 -Bar2 $Sync.OverlayBar2 -Bar3 $Sync.OverlayBar3 -Phase $phase
        }
    }
    Update-FmkElapsedLabel -Sync $Sync
}

function Update-FmkElapsedLabel {
    <# Elapsed time from the recorded task start. Empty when nothing is running. #>
    param([Parameter(Mandatory)]$Sync)
    if (-not $Sync.BusyOverlayElapsed) { return }
    $started = $null
    try { $started = $Sync.TaskStartedAt } catch { $started = $null }
    if (-not $started -or -not [bool]$Sync.PendingBusy) {
        $Sync.BusyOverlayElapsed.Text = ''
        return
    }
    $Sync.BusyOverlayElapsed.Text = Format-FmkElapsed -Seconds ((Get-Date) - $started).TotalSeconds
}

# Console pane heights. Collapsed keeps the OUTPUT header strip (and its
# chevron) visible so the log can be re-opened; expanded restores the full pane.
$FmkConsoleExpandedHeight = 170
$FmkConsoleCollapsedHeight = 34

function Set-FmkConsoleExpanded {
    <#
        The single writer for the console pane's height and chevron. Used by the
        boot default (collapsed) and by the LogToggle click handler.

        The row height is what sizes the pane: collapsing the RichTextBox alone
        would leave the row standing there empty.
    #>
    param(
        [Parameter(Mandatory)][bool]$Expanded,
        [Parameter(Mandatory)]$Sync
    )

    $row = $Sync.RootGrid.RowDefinitions[2]
    $height = if ($Expanded) { $FmkConsoleExpandedHeight } else { $FmkConsoleCollapsedHeight }
    $row.Height = New-Object System.Windows.GridLength($height)
    # Up arrow while collapsed: the button offers to open the pane.
    $Sync.LogToggle.Content = if ($Expanded) { [string][char]0x25BC } else { [string][char]0x25B2 }
}

function Invoke-FmkUiAction {
    <#
        Runs one of the UI-thread delegates from wherever we happen to be.
        Returns quietly if the UI is not up yet, so logging during boot and in
        library mode falls through to the console path instead of throwing.
    #>
    param([Parameter(Mandatory)][string]$Name)

    $window = $null
    if ($global:sync) { $window = $global:sync.FmkWindow }
    if (-not $window) { return $false }

    $delegate = $null
    if ($global:sync.ContainsKey($Name)) { $delegate = $global:sync[$Name] }
    if (-not $delegate) { return $false }

    try {
        [void]$window.Dispatcher.Invoke($delegate)
        return $true
    }
    catch {
        # Never let a display failure break the operation being displayed.
        return $false
    }
}

function Add-FmkLogLine {
    <# Appends one colored line. Must run on the UI thread. #>
    param(
        [string]$Text,
        [string]$ColorKey = 'FmkFg'
    )

    # Not [Parameter(Mandatory)]: this is invoked from a no-argument delegate, so
    # a missing value must be a silent no-op rather than an interactive prompt.
    if (-not $Text) { return }

    $box = $global:sync.LogBox
    if (-not $box) { return }

    $para = New-Object System.Windows.Documents.Paragraph
    $para.Margin = New-Object System.Windows.Thickness(0)
    $para.LineHeight = 15

    $brush = $null
    if ($global:sync.FmkWindow -and $global:sync.FmkWindow.Resources.Contains($ColorKey)) {
        $brush = $global:sync.FmkWindow.Resources[$ColorKey]
    }
    if (-not $brush) { $brush = [System.Windows.Media.Brushes]::LightGray }

    $run = New-Object System.Windows.Documents.Run($Text)
    $run.Foreground = $brush
    [void]$para.Inlines.Add($run)
    [void]$box.Document.Blocks.Add($para)

    while ($box.Document.Blocks.Count -gt $FmkMaxLogLines) {
        $box.Document.Blocks.Remove($box.Document.Blocks.FirstBlock)
    }

    $box.ScrollToEnd()
}

function Write-Log($Message, $Type = "Info") {
    # File append first, so a crash mid-log still leaves a record on disk.
    try {
        $tag = $Type.ToUpperInvariant()
        "[{0}] [{1}] {2}" -f (Get-Date).ToString("yyyy-MM-dd HH:mm:ss"), $tag, $Message |
            Add-Content -Path $SessionLogPath -Encoding UTF8 -ErrorAction SilentlyContinue
    }
    catch { }

    $line = "[{0}] {1}" -f (Get-Date).ToString('HH:mm:ss'), $Message
    $colorKey = if ($FmkLogColorKeys.ContainsKey($Type)) { $FmkLogColorKeys[$Type] } else { 'FmkFg' }

    $window = $null
    if ($global:sync -and $global:sync.FmkWindow) { $window = $global:sync.FmkWindow }

    if ($window) {
        $global:sync.PendingLogText = $line
        $global:sync.PendingLogColor = $colorKey
        try {
            [void](Invoke-FmkUiAction -Name 'ActLogFlush')
        }
        finally {
            $global:sync.PendingLogText = $null
            $global:sync.PendingLogColor = $null
        }
    }
    else {
        $consoleColor = switch ($Type) {
            "Success" { "Cyan" }
            "Warn" { "Yellow" }
            "Error" { "Red" }
            default { "White" }
        }
        Write-Host " $line" -ForegroundColor $consoleColor
    }
}

function Set-FmkStatusNow {
    <# Applies $global:sync.PendingStatusText. Must run on the UI thread. #>
    $state = $global:sync
    if (-not $state.StatusText) { return }

    $state.StatusText.Text = $state.PendingStatusText
    if ($state.FmkWindow.Resources.Contains($state.PendingStatusColor)) {
        $state.StatusText.Foreground = $state.FmkWindow.Resources[$state.PendingStatusColor]
    }
}

function Set-FmkStatus {
    <# Updates the status line shown to the right of the progress bar. #>
    param(
        [string]$Text,
        [string]$ColorKey = 'FmkFgMuted'
    )

    if (-not ($global:sync -and $global:sync.FmkWindow -and $global:sync.StatusText)) { return }

    $global:sync.PendingStatusText = $Text
    $global:sync.PendingStatusColor = $ColorKey
    [void](Invoke-FmkUiAction -Name 'ActStatus')
}

function Get-FmkProgressRequest {
    <#
        Normalizes a caller-supplied percentage into a progress request for the
        one shared bar. A finite number is trustworthy determinate progress
        (clamped to 0..100); $null, NaN, infinity, or anything unparseable is
        indeterminate. Percentages are never invented here -- callers only pass
        numbers they actually measured.
    #>
    param($Percent)

    if ($null -eq $Percent) { return @{ Mode = 'Indeterminate'; Value = 0 } }
    try {
        $value = [double]$Percent
        if ([double]::IsNaN($value) -or [double]::IsInfinity($value)) {
            return @{ Mode = 'Indeterminate'; Value = 0 }
        }
        if ($value -lt 0) { $value = 0 }
        if ($value -gt 100) { $value = 100 }
        return @{ Mode = 'Determinate'; Value = $value }
    }
    catch {
        return @{ Mode = 'Indeterminate'; Value = 0 }
    }
}

function Set-FmkProgress {
    <#
        Progress-only update for the shared bar (busy state untouched). Rides
        the ActBusy delegate so it works from any thread without a second
        marshaller; a no-op while nothing is busy, since the bar is hidden.
    #>
    param(
        $Percent = $null,
        [switch]$Indeterminate,
        [string]$Text = ''
    )

    if (-not ($global:sync -and $global:sync.FmkWindow)) { return }

    if ($Indeterminate -or ($null -eq $Percent)) {
        $global:sync.PendingProgressMode = 'Indeterminate'
        $global:sync.PendingProgressValue = 0
    }
    else {
        $req = Get-FmkProgressRequest -Percent $Percent
        $global:sync.PendingProgressMode = $req.Mode
        $global:sync.PendingProgressValue = $req.Value
    }
    if ($Text) {
        $global:sync.PendingBusyText = $Text
        $global:sync.PendingStatusText = $Text
        $global:sync.PendingStatusColor = 'FmkFgMuted'
    }
    [void](Invoke-FmkUiAction -Name 'ActBusy')
}

function Get-FmkQueueOverallPercent {
    <#
        Queue-wide percentage from completed tasks plus the current task's
        measured fraction -- the only honest determinate number available when
        installers emit no progress of their own. Pure math, unit tested.
    #>
    param(
        [int]$Done = 0,
        [int]$Total = 0,
        [double]$ItemPercent = 0
    )
    if ($Total -le 0) { return 0 }
    if ($Done -lt 0) { $Done = 0 }
    if ($Done -gt $Total) { $Done = $Total }
    if ($ItemPercent -lt 0) { $ItemPercent = 0 }
    if ($ItemPercent -gt 100) { $ItemPercent = 100 }
    return ($Done + ($ItemPercent / 100)) / $Total * 100
}

function Update-FmkObservedProgress {
    <#
        Forwards an installer-observed percentage (parsed from real output
        text, never estimated) to the shared bar. Inside a queue it is folded
        into the overall completed/total math; for a lone task it is the task
        percentage. Forwards only on integer change. Safe to call from the
        background runspace or with no window at all (then a no-op).
    #>
    param([int]$ItemPercent)

    $st = $global:sync
    if (-not ($st -and $st.FmkWindow)) { return }
    if ($ItemPercent -lt 0) { $ItemPercent = 0 }
    if ($ItemPercent -gt 100) { $ItemPercent = 100 }

    $overall = $ItemPercent
    if ([bool]$st.QueueRunning) {
        $total = 0
        $done = 0
        try { $total = [int]$st.QueueTotal } catch { $total = 0 }
        try { $done = [int]$st.QueueDone } catch { $done = 0 }
        if ($total -gt 0) {
            $overall = Get-FmkQueueOverallPercent -Done $done -Total $total -ItemPercent $ItemPercent
        }
    }
    $rounded = [int][Math]::Round($overall)
    $sent = -1
    try { $sent = [int]$st.ObservedItemSent } catch { $sent = -1 }
    if ($rounded -ne $sent) {
        $st.ObservedItemSent = $rounded
        Set-FmkProgress -Percent $overall
    }
}

function Set-FmkBusyNow {
    <#
        Applies PendingBusy / PendingBusyText / PendingProgressMode /
        PendingProgressValue. UI thread only. This is the single place that
        locks and unlocks the interface, and every task path reaches it from a
        finally block -- so success, failure, and cancellation all restore.
        Terminal modes (Complete/Failed/Cancelled) keep a truthful end state
        on the bar after the overlay lifts, until the next task starts.
    #>
    $state = $global:sync
    $busy = [bool]$state.PendingBusy
    $text = [string]$state.PendingBusyText
    $mode = [string]$state.PendingProgressMode
    if (-not $mode) { $mode = if ($busy) { 'Indeterminate' } else { 'None' } }
    $value = 0
    try { $value = [double]$state.PendingProgressValue } catch { $value = 0 }

    # Loading overlay: dims the body, swallows its mouse input, keeps the
    # current operation, its playful line, the technical status, the elapsed
    # clock and a stop action visible. The log pane is outside the overlay, so
    # output keeps streaming and the shared bar stays in view. The overlay can
    # also be dismissed without touching the task (BusyOverlayDismissButton),
    # in which case "TaskDismissed" keeps it hidden until the next task starts.
    if ($state.BusyOverlay) {
        $showOverlay = $busy -and -not [bool]$state.TaskDismissed
        $state.BusyOverlay.Visibility = if ($showOverlay) {
            [System.Windows.Visibility]::Visible
        }
        else {
            [System.Windows.Visibility]::Collapsed
        }
    }
    if ($busy -and $text) {
        $title = ''
        try { $title = [string]$state.PendingTaskTitle } catch { $title = '' }
        if (-not $title) { $title = $text -replace '^Running:\s*', '' }
        if ($state.BusyOverlayTitle) { $state.BusyOverlayTitle.Text = $title }
        if ($state.BusyOverlayPlayful) {
            $showPlayful = $true
            try { $showPlayful = [bool]$state.MotionEnabled -and [bool]$state.PendingPlayful } catch { $showPlayful = $false }
            $state.BusyOverlayPlayful.Text = [string]$state.PendingPlayful
            $state.BusyOverlayPlayful.Visibility = if ($showPlayful) {
                [System.Windows.Visibility]::Visible
            }
            else {
                [System.Windows.Visibility]::Collapsed
            }
        }
    }
    # Indeterminate means no measured percentage exists (winget, for example,
    # emits phase lines but never a number on a redirected pipe), so the overlay
    # says so explicitly instead of implying measurable progress.
    if ($state.BusyOverlayText -and $text) {
        $state.BusyOverlayText.Text = if ($busy -and ($mode -eq 'Indeterminate')) {
            "$text -- waiting for progress information from the tool"
        }
        else {
            $text
        }
    }
    if ($state.BusyOverlaySpinner) {
        # The overlay bar is determinate only; activity is the fader strip.
        $showDetail = $busy -and ($mode -eq 'Determinate') -and ($value -gt 0)
        $state.BusyOverlaySpinner.Visibility = if ($showDetail) {
            [System.Windows.Visibility]::Visible
        }
        else {
            [System.Windows.Visibility]::Collapsed
        }
        try { $state.BusyOverlaySpinner.Value = $value } catch { }
    }
    if ($state.BusyOverlayDismissButton) {
        $state.BusyOverlayDismissButton.Visibility = if ($busy) {
            [System.Windows.Visibility]::Visible
        }
        else {
            [System.Windows.Visibility]::Collapsed
        }
    }
    # Every active task can be stopped; queued installs also skip pending items.
    if ($state.TaskCancelButton) {
        $showCancel = $busy
        $state.TaskCancelButton.Visibility = if ($showCancel) {
            [System.Windows.Visibility]::Visible
        }
        else {
            [System.Windows.Visibility]::Collapsed
        }
        $state.TaskCancelButton.Content = if ($state.CancelRequested) { 'Stopping...' } else { 'Stop task' }
        $state.TaskCancelButton.IsEnabled = -not [bool]$state.CancelRequested
    }

    if ($state.ProgressBar) {
        # Terminal states stay visible after the task ends (green 100 on true
        # success, red/amber frozen at the last measured value otherwise), so
        # failure never masquerades as completion. The next task start resets.
        $showBar = ($mode -eq 'Determinate') -or ($mode -eq 'Complete') -or ($mode -eq 'Failed') -or ($mode -eq 'Cancelled')
        $state.ProgressBar.Visibility = if ($showBar) {
            [System.Windows.Visibility]::Visible
        }
        else {
            [System.Windows.Visibility]::Collapsed
        }
        $barBrush = $null
        try {
            if ($mode -eq 'Failed') { $barBrush = $state.FmkWindow.Resources['FmkRiskHigh'] }
            elseif ($mode -eq 'Cancelled') { $barBrush = $state.FmkWindow.Resources['FmkRiskMed'] }
            else { $barBrush = $state.FmkWindow.Resources['FmkRiskLow'] }
            if ($barBrush) { $state.ProgressBar.Foreground = $barBrush }
        }
        catch { }
        if ($mode -eq 'Determinate' -or $mode -eq 'Failed' -or $mode -eq 'Cancelled') {
            try { $state.ProgressBar.Value = $value } catch { }
        }
        elseif ($mode -eq 'Complete') {
            try { $state.ProgressBar.Value = 100 } catch { }
        }
        else {
            try { $state.ProgressBar.Value = 0 } catch { }
        }
    }

    # Activity indicator: on only while busy, so an idle window runs no timer.
    if ($busy) { Start-FmkActivity -Sync $state } else { Stop-FmkActivity -Sync $state }

    # Taskbar button mirrors the same genuine state: a measured percentage when
    # one exists, indeterminate otherwise, and a short-lived end badge. Nothing
    # stale is left behind (Clear-FmkTaskbarState + the delayed clear timer).
    if ($busy) {
        $taskbarPercent = if ($mode -eq 'Determinate') { $value } else { $null }
        Set-FmkTaskbarState -Sync $state -Kind 'Running' -Percent $taskbarPercent
    }
    elseif ($mode -eq 'Complete') { Set-FmkTaskbarState -Sync $state -Kind 'Success'; Start-FmkTaskbarClearTimer -Sync $state }
    elseif ($mode -eq 'Failed') { Set-FmkTaskbarState -Sync $state -Kind 'Failed'; Start-FmkTaskbarClearTimer -Sync $state }
    elseif ($mode -eq 'Cancelled') { Set-FmkTaskbarState -Sync $state -Kind 'Cancelled'; Start-FmkTaskbarClearTimer -Sync $state }
    elseif ($mode -eq 'None') { Clear-FmkTaskbarState -Sync $state }

    # Numeric percentage beside the bar. Set only from measured values; empty
    # (not zero) whenever none exists, so indeterminate never fakes a number.
    if ($state.ProgressPercent) {
        $pctText = ''
        if ($mode -eq 'Complete') { $pctText = '100%' }
        elseif ($mode -eq 'Determinate' -or $mode -eq 'Failed' -or $mode -eq 'Cancelled') {
            $pctText = "$([int][Math]::Round($value))%"
        }
        $state.ProgressPercent.Text = $pctText
    }

    foreach ($btn in $state.RunButtons) { $btn.IsEnabled = -not $busy }

    # Keep the Software queue action bar in step with single-module runs without
    # adding it to RunButtons (the queue owns its enabled state).
    try {
        if ($state.InstallSelectedButton -or $state.ClearSelectionButton) {
            $count = 0
            if ($state.SoftwareSelection) { $count = $state.SoftwareSelection.Count }
            $queueBusy = [bool]$state.QueueRunning
            if ($state.InstallSelectedButton) {
                $state.InstallSelectedButton.IsEnabled = ($count -gt 0) -and (-not $busy) -and (-not $queueBusy)
            }
            if ($state.ClearSelectionButton) {
                $state.ClearSelectionButton.IsEnabled = ($count -gt 0) -and (-not $busy) -and (-not $queueBusy)
            }
        }
    }
    catch { }

    # Interaction lock: the overlay above swallows mouse input over the body,
    # and disabling these containers also drops their keyboard tab stops, so
    # tabs, cards, and page buttons are unreachable while exclusive work runs.
    # Header search, risk help, and the log toggle stay live on purpose:
    # filtering and log inspection never conflict with a running task.
    try {
        if ($state.SideBar) { $state.SideBar.IsEnabled = -not $busy }
        if ($state.MainContent) { $state.MainContent.IsEnabled = -not $busy }
    }
    catch { }

    if (-not $state.StatusText) { return }
    if ($busy -and $text) {
        $state.StatusText.Text = $text
        $state.StatusText.Foreground = $state.FmkWindow.Resources['FmkFgMuted']
    }
    elseif (-not $busy) {
        # A terminal message parked by Set-FmkTaskComplete wins over "Ready".
        $terminal = ''
        $terminalColor = 'FmkFgMuted'
        try { $terminal = [string]$state.PendingTerminalStatus } catch { $terminal = '' }
        try { $terminalColor = [string]$state.PendingTerminalColor } catch { $terminalColor = 'FmkFgMuted' }
        $state.StatusText.Text = if ($terminal) { $terminal } else { 'Ready' }
        if ($state.FmkWindow.Resources.Contains($terminalColor)) {
            $state.StatusText.Foreground = $state.FmkWindow.Resources[$terminalColor]
        }
        $state.PendingTerminalStatus = ''
        $state.PendingTerminalColor = ''
    }
}

function Set-FmkBusy {
    <#
        The single authoritative task-state switch: overlay, shared progress
        bar, status text, activity indicator, interaction lock, and action
        buttons. Busy without an explicit percentage is indeterminate -- a
        percentage is only shown when the caller measured one. Quick
        interactions (selecting cards, filtering, navigating) never call this,
        so they never lock.
    #>
    param(
        [Parameter(Mandatory)][bool]$Busy,
        [string]$Text = '',
        $Percent = $null
    )

    if (-not ($global:sync -and $global:sync.FmkWindow)) { return }

    $global:sync.PendingBusy = $Busy
    $global:sync.PendingBusyText = $Text
    if ($Busy) {
        # A new task: reset the per-task presentation state.
        if (-not ($global:sync.TaskStartedAt -and $global:sync.PendingWasBusy)) {
            $global:sync.TaskStartedAt = Get-Date
            $global:sync.TaskDismissed = $false
            $global:sync.ObservedItemSent = -1
            # The overlay title is the task name, captured once. Later progress
            # updates replace PendingBusyText (the technical detail line) and
            # must not rename the operation in the middle of it.
            $global:sync.PendingTaskTitle = ($Text -replace '^Running:\s*', '')
        }
        $global:sync.PendingWasBusy = $true
        $context = Get-FmkStatusContext -Text ($Text -replace '^Running:\s*', '')
        $global:sync.PendingPlayful = Get-FmkPlayfulLine -Context $context -Sync $global:sync
        if ($null -eq $Percent) {
            $global:sync.PendingProgressMode = 'Indeterminate'
            $global:sync.PendingProgressValue = 0
        }
        else {
            $req = Get-FmkProgressRequest -Percent $Percent
            $global:sync.PendingProgressMode = $req.Mode
            $global:sync.PendingProgressValue = $req.Value
        }
    }
    else {
        $global:sync.PendingProgressMode = 'None'
        $global:sync.PendingProgressValue = 0
        $global:sync.PendingWasBusy = $false
        $global:sync.PendingPlayful = ''
    }
    [void](Invoke-FmkUiAction -Name 'ActBusy')
}

function Set-FmkTaskComplete {
    <#
        Parks the truthful end state after a task finishes: 100% green only on
        real success, red/amber frozen at the last measured value on failure
        or cancellation, and an explicit label on the status line so success,
        failure and cancellation are told apart in words as well as colour.
        The overlay is already down (Busy=$false); this only sets what the
        output strip keeps showing until the next task starts.
    #>
    param(
        # Launched / NoChanges / Skipped / Partial are not variations of
        # success: the bar and the wording have to say which one happened.
        [Parameter(Mandatory)][ValidateSet('Success', 'Launched', 'NoChanges', 'Skipped', 'Partial', 'Failed', 'Cancelled')][string]$Status,
        [string]$Label = ''
    )

    if (-not ($global:sync -and $global:sync.FmkWindow)) { return }

    $elapsed = ''
    try {
        if ($global:sync.TaskStartedAt) {
            $elapsed = ' after ' + (Format-FmkElapsed -Seconds ((Get-Date) - $global:sync.TaskStartedAt).TotalSeconds)
        }
    }
    catch { }

    $name = if ($Label) { $Label } else { 'Task' }
    switch ($Status) {
        'Success' { $global:sync.PendingTerminalStatus = "Done: $name$elapsed" ; $global:sync.PendingTerminalColor = 'FmkRiskLow' }
        'Launched' { $global:sync.PendingTerminalStatus = "Launched: $name$elapsed" ; $global:sync.PendingTerminalColor = 'FmkRiskLow' }
        'NoChanges' { $global:sync.PendingTerminalStatus = "No changes: $name$elapsed" ; $global:sync.PendingTerminalColor = 'FmkRiskLow' }
        'Skipped' { $global:sync.PendingTerminalStatus = "Skipped: $name$elapsed" ; $global:sync.PendingTerminalColor = 'FmkRiskMed' }
        'Partial' { $global:sync.PendingTerminalStatus = "Partially done: $name$elapsed -- see output" ; $global:sync.PendingTerminalColor = 'FmkRiskMed' }
        'Failed' { $global:sync.PendingTerminalStatus = "Failed: $name$elapsed -- see output" ; $global:sync.PendingTerminalColor = 'FmkRiskHigh' }
        default { $global:sync.PendingTerminalStatus = "Cancelled: $name$elapsed" ; $global:sync.PendingTerminalColor = 'FmkRiskMed' }
    }
    if ($Status -eq 'Success') {
        $line = Get-FmkPlayfulLine -Context 'Success' -Sync $global:sync
        Write-Log $line 'Success'
    }
    elseif ($Status -eq 'Failed') {
        Write-Log (Get-FmkPlayfulLine -Context 'Failure' -Sync $global:sync) 'Warn'
    }

    $global:sync.PendingBusy = $false
    $global:sync.TaskStartedAt = $null
    # Only a real completion fills the bar. A launch or a no-op did not do
    # measurable work, so the bar keeps whatever was measured and the label
    # carries the meaning.
    # Launched / NoChanges / Skipped did not do measurable work, so the bar is
    # hidden rather than filled; a partial run keeps the amber frozen state the
    # way a cancellation does, because it did stop early.
    $global:sync.PendingProgressMode = switch ($Status) {
        'Success' { 'Complete' }
        'Failed' { 'Failed' }
        'Cancelled' { 'Cancelled' }
        'Partial' { 'Cancelled' }
        default { 'None' }
    }
    if ($Status -eq 'Success') { $global:sync.PendingProgressValue = 100 }
    [void](Invoke-FmkUiAction -Name 'ActBusy')
}
