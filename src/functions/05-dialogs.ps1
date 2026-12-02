# ==============================================================================
# DIALOGS
# ==============================================================================
# Confirm-Action keeps its original signature so Invoke-ModuleAction's
# ConfirmMessage path works unchanged -- it just renders a real modal instead of
# a console prompt.
#
# SCOPE: Confirm-Action is reached from a *background runspace* (a module body
# calls it), so the dialog has to be built on the UI thread. The runspace cannot
# do that itself, and it must not hand Dispatcher.Invoke a scriptblock of its
# own -- that scriptblock would carry the runspace's session state and re-enter
# the runspace that is currently blocked on the Invoke. So the arguments travel
# through $global:sync and the work happens in New-FmkConfirmWindow, reached via
# the ActShowDialog delegate built on the UI thread at boot.

function New-FmkConfirmWindow {
    <#
        Builds and shows the modal. Runs on the UI thread. Reads everything it
        needs out of $global:sync -- see the scope note above.
    #>
    $state = $global:sync
    $owner = $state.FmkWindow

    try {
        $dlg = New-Object System.Windows.Window
        $dlg.Title = $state.DlgTitle
        $dlg.Width = 520
        $dlg.MaxWidth = 640
        $dlg.SizeToContent = [System.Windows.SizeToContent]::Height
        $dlg.ResizeMode = [System.Windows.ResizeMode]::NoResize
        $dlg.WindowStartupLocation = [System.Windows.WindowStartupLocation]::CenterOwner
        $dlg.ShowInTaskbar = $false
        $dlg.Owner = $owner
        $dlg.Background = $owner.Resources['FmkBgAlt']
        $dlg.Foreground = $owner.Resources['FmkFg']
        $dlg.FontFamily = 'Segoe UI'
        $dlg.FontSize = 13
        # The dialog is its own Window, so its resource lookup chain does not
        # include the owner's window resources: a style whose template binds
        # {DynamicResource FmkAccent} would resolve to nothing there and the
        # buttons rendered as bare text. Copy the palette (same brush instances,
        # not copies) before any styled control is created.
        foreach ($key in @($owner.Resources.Keys)) {
            try { $dlg.Resources[$key] = $owner.Resources[$key] } catch { }
        }
        # Same icon and dark title bar as the main window, so the modal does not
        # revert to the generic PowerShell chrome.
        try { $dlg.Icon = $owner.Icon } catch { }
        $dlg.Add_SourceInitialized({ Set-FmkTitleBar -Window $this -Dark (-not [bool]$global:sync.IsLightTheme) })

        $root = New-Object System.Windows.Controls.Grid
        $root.Margin = New-Object System.Windows.Thickness(24, 20, 24, 20)

        $rowHead = New-Object System.Windows.Controls.RowDefinition
        $rowHead.Height = [System.Windows.GridLength]::Auto
        $rowText = New-Object System.Windows.Controls.RowDefinition
        $rowText.Height = [System.Windows.GridLength]::Auto
        $rowBar = New-Object System.Windows.Controls.RowDefinition
        $rowBar.Height = [System.Windows.GridLength]::Auto
        [void]$root.RowDefinitions.Add($rowHead)
        [void]$root.RowDefinitions.Add($rowText)
        [void]$root.RowDefinitions.Add($rowBar)

        # Heading row: a small brand bar plus the dialog's own title, so a
        # confirmation is identifiable as FreeMixKit's before it is read.
        $head = New-Object System.Windows.Controls.StackPanel
        $head.Orientation = [System.Windows.Controls.Orientation]::Horizontal
        $head.Margin = New-Object System.Windows.Thickness(0, 0, 0, 12)
        $accent = New-Object System.Windows.Controls.Border
        $accent.Width = 4
        $accent.Height = 18
        $accent.CornerRadius = New-Object System.Windows.CornerRadius(2)
        $accent.Margin = New-Object System.Windows.Thickness(0, 1, 10, 0)
        if ($owner.Resources.Contains('FmkBrand')) { $accent.Background = $owner.Resources['FmkBrand'] }
        [void]$head.Children.Add($accent)
        $heading = New-Object System.Windows.Controls.TextBlock
        $heading.Text = [string]$state.DlgTitle
        $heading.FontFamily = 'Bahnschrift, Segoe UI Semibold, Segoe UI'
        $heading.FontSize = 15
        $heading.FontWeight = [System.Windows.FontWeights]::SemiBold
        $heading.TextWrapping = [System.Windows.TextWrapping]::Wrap
        $heading.VerticalAlignment = [System.Windows.VerticalAlignment]::Center
        [void]$head.Children.Add($heading)
        [System.Windows.Controls.Grid]::SetRow($head, 0)
        [void]$root.Children.Add($head)

        $text = New-Object System.Windows.Controls.TextBlock
        $text.Text = $state.DlgMessage
        $text.TextWrapping = [System.Windows.TextWrapping]::Wrap
        $text.Margin = New-Object System.Windows.Thickness(0, 0, 0, 20)
        $text.LineHeight = 19
        if ($owner.Resources.Contains('FmkFgMuted')) { $text.Foreground = $owner.Resources['FmkFgMuted'] }
        [System.Windows.Controls.Grid]::SetRow($text, 1)
        [void]$root.Children.Add($text)

        $bar = New-Object System.Windows.Controls.StackPanel
        $bar.Orientation = [System.Windows.Controls.Orientation]::Horizontal
        $bar.HorizontalAlignment = [System.Windows.HorizontalAlignment]::Right
        [System.Windows.Controls.Grid]::SetRow($bar, 2)

        $cancel = New-Object System.Windows.Controls.Button
        $cancel.Content = $state.DlgCancel
        $cancel.Style = $owner.FindResource('GhostButton')
        $cancel.MinWidth = 104
        $cancel.Padding = New-Object System.Windows.Thickness(16, 6, 16, 6)
        $cancel.Margin = New-Object System.Windows.Thickness(0, 0, 8, 0)
        $cancel.IsCancel = $true
        $cancel.Add_Click({
                $global:sync.DialogResult = $false
                if ($global:sync.Dialog) { $global:sync.Dialog.Close() }
            })

        $ok = New-Object System.Windows.Controls.Button
        $ok.Content = $state.DlgConfirm
        $ok.Style = $owner.FindResource('RunButton')
        $ok.MinWidth = 104
        $ok.Padding = New-Object System.Windows.Thickness(16, 6, 16, 6)
        $ok.IsDefault = $true
        $ok.Add_Click({
                $global:sync.DialogResult = $true
                if ($global:sync.Dialog) { $global:sync.Dialog.Close() }
            })

        [void]$bar.Children.Add($cancel)
        [void]$bar.Children.Add($ok)
        [void]$root.Children.Add($bar)

        $dlg.Content = $root
        $state.Dialog = $dlg

        [void]$dlg.ShowDialog()
    }
    finally {
        # Cleared even if ShowDialog throws, so a later Confirm-Action is not
        # left holding a dead window.
        $global:sync.Dialog = $null
    }
}

function Show-FmkConfirmDialog {
    param(
        [Parameter(Mandatory)][string]$Message,
        [string]$Title = 'FreeMixKit',
        [string]$ConfirmText = 'Continue',
        [string]$CancelText = 'Cancel'
    )

    $state = $global:sync
    if (-not $state) { return $false }

    $state.DialogResult = $false
    $state.Dialog = $null
    $state.DlgMessage = $Message
    $state.DlgTitle = $Title
    $state.DlgConfirm = $ConfirmText
    $state.DlgCancel = $CancelText

    try {
        [void](Invoke-FmkUiAction -Name 'ActShowDialog')
    }
    finally {
        foreach ($key in 'DlgMessage', 'DlgTitle', 'DlgConfirm', 'DlgCancel') {
            $state.Remove($key)
        }
    }

    return [bool]$state.DialogResult
}

function Confirm-Action([string]$Prompt) {
    # No window (library mode, or called before the UI is up): fall back to the
    # console so modules stay usable outside the GUI.
    if (-not ($global:sync -and $global:sync.FmkWindow)) {
        $response = Read-Host "$Prompt (Y/N)"
        return $response -match '^[Yy]$'
    }

    # ConfirmMessage strings already carry real newlines -- they were written as
    # double-quoted PowerShell literals, so `n was expanded at parse time. No
    # unescaping needed here.
    return Show-FmkConfirmDialog -Message $Prompt
}

function Show-FmkError {
    param([Parameter(Mandatory)][string]$Message, [string]$Title = 'FreeMixKit - Error')
    if (-not ($global:sync -and $global:sync.FmkWindow)) {
        Write-Host $Message -ForegroundColor Red
        return
    }
    [void](Show-FmkConfirmDialog -Message $Message -Title $Title -ConfirmText 'OK' -CancelText 'Close')
}
