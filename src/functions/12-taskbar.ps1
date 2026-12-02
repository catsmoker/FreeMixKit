# ==============================================================================
# APPLICATION IDENTITY AND TASKBAR INTEGRATION
# ==============================================================================
# A PowerShell script hosted by powershell.exe normally shows up as "Windows
# PowerShell" in the taskbar and in Alt+Tab. Two supported settings change that
# for THIS process only (no global registry, no PowerShell resource edits, no
# launcher wrapper):
#
#   * SetCurrentProcessExplicitAppUserModelID gives the process its own
#     application identity, so Windows groups its windows under FreeMixKit
#     instead of under the PowerShell host, and a Desktop shortcut whose
#     AppUserModelID matches will pin to the right button.
#   * Window.Icon supplies the title-bar icon, which is also what Alt+Tab and
#     the taskbar button render when no shortcut icon overrides them.
#
# Taskbar progress and overlays use WPF's own TaskbarItemInfo, which is the
# managed surface over ITaskbarList3. Overlays are generated from the same
# palette as the rest of the UI, so they never look imported.
#
# Everything here applies to windows and the process FreeMixKit owns. Nothing is
# written to disk or to the registry.

function Initialize-FmkAppUserModelId {
    <#
        Call once, before the window is created: Windows snapshots the identity
        when the HWND is registered, so setting it afterwards changes grouping
        only after a restart.
    #>
    param([string]$Id = 'catsmoker.FreeMixKit')

    try {
        if (-not ('FmkNative.ShellIdentity' -as [type])) {
            Add-Type -Namespace FmkNative -Name ShellIdentity -MemberDefinition @'
[DllImport("shell32.dll", CharSet = CharSet.Unicode, SetLastError = true)]
public static extern int SetCurrentProcessExplicitAppUserModelID(string appID);
'@
        }
        # S_OK (0) means the identity was accepted. A failure is cosmetic, so the
        # return code is deliberately not thrown on.
        [void][FmkNative.ShellIdentity]::SetCurrentProcessExplicitAppUserModelID($Id)
    }
    catch { }
}

function New-FmkTaskbarOverlay {
    <#
        Draws a 16x16 overlay badge: a filled disc plus a glyph, using the
        current palette. Returns a frozen ImageSource, or $null when WPF cannot
        render here (which is a silent cosmetic loss, never a task failure).
    #>
    param(
        [Parameter(Mandatory)][ValidateSet('Running', 'Success', 'Failed', 'Cancelled')][string]$Kind,
        [string]$Brand = '#FF5964',
        [string]$Ok = '#4CC38A',
        [string]$Warn = '#E3A008',
        [string]$Err = '#F0646C'
    )

    try {
        $size = 16
        $dv = New-Object System.Windows.Media.DrawingVisual
        $dc = $dv.RenderOpen()

        $fill = switch ($Kind) {
            'Success' { $Ok }
            'Failed' { $Err }
            'Cancelled' { $Warn }
            default { $Brand }
        }
        $bg = (New-Object System.Windows.Media.BrushConverter).ConvertFromString($fill)
        if ($Kind -eq 'Running') { $bg = (New-Object System.Windows.Media.BrushConverter).ConvertFromString('#171921') }

        $dc.DrawEllipse($bg, $null, [System.Windows.Point]::new(8, 8), 8, 8)

        $white = [System.Windows.Media.Brushes]::White
        $pen = New-Object System.Windows.Media.Pen($white, 2)
        $pen.StartLineCap = [System.Windows.Media.PenLineCap]::Round
        $pen.EndLineCap = [System.Windows.Media.PenLineCap]::Round

        switch ($Kind) {
            'Success' {
                $geo = [System.Windows.Media.Geometry]::Parse('M4,8.5 L7,11.5 L12,5.5')
                $dc.DrawGeometry($null, $pen, $geo)
            }
            'Failed' {
                $geo = [System.Windows.Media.Geometry]::Parse('M5,5 L11,11 M11,5 L5,11')
                $dc.DrawGeometry($null, $pen, $geo)
            }
            'Cancelled' {
                $geo = [System.Windows.Media.Geometry]::Parse('M5,8 L11,8')
                $dc.DrawGeometry($null, $pen, $geo)
            }
            default {
                # The four panes of the brand mark, which is the one part of it
                # that survives 16 px. The cog itself turns to mush at this size.
                $brandBrush = (New-Object System.Windows.Media.BrushConverter).ConvertFromString($Brand)
                foreach ($xy in @(@(4.0, 4.0), @(8.6, 4.0), @(4.0, 8.6), @(8.6, 8.6))) {
                    $dc.DrawRoundedRectangle($brandBrush, $null, [System.Windows.Rect]::new($xy[0], $xy[1], 3.4, 3.4), 0.6, 0.6)
                }
            }
        }

        $dc.Close()
        $rtb = New-Object System.Windows.Media.Imaging.RenderTargetBitmap($size, $size, 96, 96, [System.Windows.Media.PixelFormats]::Pbgra32)
        $rtb.Render($dv)
        $frame = [System.Windows.Media.Imaging.BitmapFrame]::Create($rtb)
        $frame.Freeze()
        return $frame
    }
    catch {
        return $null
    }
}

function Clear-FmkTaskbarState {
    <#
        Removes progress and overlay. Called when a task ends and by the delayed
        clear timer, so no stale percentage or badge survives an operation.
    #>
    param($Sync)

    try {
        $window = $Sync.FmkWindow
        if (-not $window -or -not $window.TaskbarItemInfo) { return }
        $window.TaskbarItemInfo.Overlay = $null
        $window.TaskbarItemInfo.ProgressState = [System.Windows.Shell.TaskbarItemProgressState]::None
        $window.TaskbarItemInfo.ProgressValue = 0
    }
    catch { }
}

function Set-FmkTaskbarState {
    <#
        Mirrors a genuine operation state onto the taskbar button:
          Running   indeterminate (no honest number) or the measured percentage
          Success   full green progress plus a check overlay
          Failed    red progress plus an X overlay
          Cancelled amber pause marker
          Idle      cleared, after a short delay, so the end state is visible
    #>
    param(
        [Parameter(Mandatory)]$Sync,
        [Parameter(Mandatory)][ValidateSet('Idle', 'Running', 'Success', 'Failed', 'Cancelled')][string]$Kind,
        $Percent = $null
    )

    try {
        $window = $Sync.FmkWindow
        if (-not $window) { return }
        if (-not $window.TaskbarItemInfo) {
            $window.TaskbarItemInfo = New-Object System.Windows.Shell.TaskbarItemInfo
        }

        $palette = $FmkThemes[(Resolve-FmkTheme -Name ([string]$Sync.Theme))]
        $overlay = $null
        if ($Kind -ne 'Idle') {
            $overlay = New-FmkTaskbarOverlay -Kind $Kind -Brand $palette['FmkBrand'] `
                -Ok $palette['FmkRiskLow'] -Warn $palette['FmkRiskMed'] -Err $palette['FmkRiskHigh']
        }
        $window.TaskbarItemInfo.Overlay = $overlay

        switch ($Kind) {
            'Running' {
                if ($null -ne $Percent) {
                    $window.TaskbarItemInfo.ProgressState = [System.Windows.Shell.TaskbarItemProgressState]::Normal
                    $window.TaskbarItemInfo.ProgressValue = [Math]::Max(0, [Math]::Min(1, ([double]$Percent / 100)))
                }
                else {
                    $window.TaskbarItemInfo.ProgressState = [System.Windows.Shell.TaskbarItemProgressState]::Indeterminate
                }
            }
            'Success' {
                $window.TaskbarItemInfo.ProgressState = [System.Windows.Shell.TaskbarItemProgressState]::Normal
                $window.TaskbarItemInfo.ProgressValue = 1
            }
            'Failed' {
                $window.TaskbarItemInfo.ProgressState = [System.Windows.Shell.TaskbarItemProgressState]::Error
            }
            'Cancelled' {
                $window.TaskbarItemInfo.ProgressState = [System.Windows.Shell.TaskbarItemProgressState]::Paused
            }
            default {
                $window.TaskbarItemInfo.ProgressState = [System.Windows.Shell.TaskbarItemProgressState]::None
                $window.TaskbarItemInfo.Overlay = $null
            }
        }
    }
    catch { }
}

function Start-FmkTaskbarClearTimer {
    <#
        One-shot timer that clears the end-state badge a few seconds after a task
        finishes. Held on $sync so a second task can restart it; nothing ticks
        while the app is idle.
    #>
    param([Parameter(Mandatory)]$Sync)

    try {
        if ($Sync.TaskbarClearTimer) { return }
        $timer = New-Object System.Windows.Threading.DispatcherTimer
        $timer.Interval = [TimeSpan]::FromSeconds(6)
        [void]$timer.Add_Tick({
                $timer = $global:sync.TaskbarClearTimer
                if ($timer) { $timer.Stop() }
                $global:sync.TaskbarClearTimer = $null
                Clear-FmkTaskbarState -Sync $global:sync
            })
        $Sync.TaskbarClearTimer = $timer
        $timer.Start()
    }
    catch { }
}
