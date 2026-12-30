# ==============================================================================
# BACKGROUND EXECUTION
# ==============================================================================
# Modules block for minutes (sfc, DISM, winget). Running them on the UI thread
# would freeze the window, so each one runs on its own runspace.
#
# A fresh runspace has an empty session state -- none of our functions or
# modules exist in it. Rather than marshalling every function and variable
# across by hand, the runspace re-runs this script in "library mode"
# (-FmkLibraryMode), which defines everything and returns before touching the
# UI. That keeps a single source of truth for all module code.
#
# One runspace per invocation, not a pool: modules mutate process-wide state
# (scheduled tasks, registry, services) and reusing a runspace risks leaking
# that between runs. The ~1s startup cost is acceptable for operations that
# take minutes.

function Get-FmkLibraryPath {
    <#
        A path to a copy of this script that a runspace can dot-source.
        Running from a file we already have one; running from `irm | iex` we do
        not, so fetch a copy into the ephemeral workspace temp dir (that is what
        $ScriptUrl is for).

        The temp copy MUST be refreshed when it belongs to a different build.
        It used to be downloaded only when missing, which pinned the very first
        version a user ever ran: the UI ran the new script while every
        background module executed the old one, producing failures that looked
        impossible ("Unknown action 'Monkrus'", no MAS fallbacks, a second
        confirmation dialog from a runspace that predated -SkipConfirm).
    #>
    if ($PSCommandPath -and (Test-Path -LiteralPath $PSCommandPath)) {
        return $PSCommandPath
    }

    # Recorded so the cache cleaner never deletes the copy this session is
    # executing from. Purely informational for everything else.
    $global:FmkLibraryInUsePath = $null

    $libPath = Join-Path $DataTemp 'FreeMixKit.Library.ps1'
    $stampPath = Join-Path $DataTemp 'FreeMixKit.Library.build'

    # $FmkBuildStamp is emitted by Compile.ps1. Get-Variable keeps this working
    # if an older build ever reaches this function.
    $currentStamp = [string](Get-Variable -Name FmkBuildStamp -ValueOnly -ErrorAction SilentlyContinue)
    $cachedStamp = ''
    if (Test-Path -LiteralPath $stampPath) {
        $cachedStamp = [string](Get-Content -LiteralPath $stampPath -Raw -ErrorAction SilentlyContinue)
        $cachedStamp = $cachedStamp.Trim()
    }

    # Reuse the copy when it is this build, or when this same session already
    # accepted a slightly different one (see the mismatch note below). The
    # second condition stops a CDN refresh mid-session from re-downloading the
    # bootstrap on every single action.
    if ((Test-Path -LiteralPath $libPath) -and $currentStamp -and
        ($cachedStamp -eq $currentStamp -or $global:FmkLibraryAcceptedStamp -eq $currentStamp)) {
        $global:FmkLibraryInUsePath = $libPath
        return $libPath
    }

    Write-Host "Fetching a runspace bootstrap copy..." -ForegroundColor DarkGray

    $downloadPath = "$libPath.download"
    $downloadedStamp = ''
    try {
        # Fetch the exact URL this script itself came from, so both land in the
        # same CDN cache entry. A `?v=` cache-buster would not help: Fastly
        # ignores the query when keying raw.githubusercontent.com.
        Remove-Item -LiteralPath $downloadPath -Force -ErrorAction SilentlyContinue
        Invoke-WebRequest -Uri $ScriptUrl -OutFile $downloadPath -UseBasicParsing -ErrorAction Stop

        $downloaded = [System.IO.File]::ReadAllText($downloadPath)
        $m = [regex]::Match($downloaded, '(?m)^# Build: (.+?)\s*$')
        $downloadedStamp = if ($m.Success) { $m.Groups[1].Value.Trim() } else { '' }

        Move-Item -LiteralPath $downloadPath -Destination $libPath -Force

        if ($currentStamp) {
            if ($downloadedStamp -and $downloadedStamp -ne $currentStamp) {
                Write-Log "Runspace bootstrap copy is build '$downloadedStamp', not '$currentStamp'; background modules may lag until the CDN refreshes." "Warn"
                $global:FmkLibraryAcceptedStamp = $currentStamp
            }
            else {
                $global:FmkLibraryAcceptedStamp = $null
            }

            # Record what was actually downloaded, never the running build: a
            # stale CDN edge must be retried on the next launch rather than
            # being marked as current and pinned forever.
            if ($downloadedStamp) {
                Set-Content -LiteralPath $stampPath -Value $downloadedStamp -NoNewline
            }
        }
    }
    finally {
        if (Test-Path -LiteralPath $downloadPath) {
            Remove-Item -LiteralPath $downloadPath -Force -ErrorAction SilentlyContinue
        }
    }

    $global:FmkLibraryInUsePath = $libPath
    return $libPath
}

function Wait-FmkPump {
    <#
        Runs a nested dispatcher frame for a short interval, which is what
        actually lets the UI repaint and lets background threads deliver their
        Dispatcher.Invoke calls while we are blocked waiting on a runspace.

        NOTE: this must be a real frame. Dispatcher.Invoke called *on* the
        dispatcher thread executes inline and does not drain the queue, so
        `Invoke([Background], {})` would look like a pump but process nothing.

        The frame and timer are held in globals on purpose: PowerShell
        scriptblocks do not capture the local scope they were created in, so a
        Tick handler cannot see function-local variables.
    #>
    param([int]$Milliseconds = 60)

    $global:FmkPumpFrame = New-Object System.Windows.Threading.DispatcherFrame
    $global:FmkPumpTimer = New-Object System.Windows.Threading.DispatcherTimer
    $global:FmkPumpTimer.Interval = [TimeSpan]::FromMilliseconds($Milliseconds)
    # [void]: this runs inside the wait loop in Invoke-FmkRunspace, so anything
    # that reached the pipeline here would be emitted by *that* function and turn
    # its single result object into an array.
    [void]$global:FmkPumpTimer.Add_Tick({
            # Null-checked because the globals are cleared in the finally block:
            # a tick that somehow outlives its frame must not throw inside a
            # dispatcher callback.
            if ($global:FmkPumpTimer) { $global:FmkPumpTimer.Stop() }
            if ($global:FmkPumpFrame) { $global:FmkPumpFrame.Continue = $false }
        })

    try {
        $global:FmkPumpTimer.Start()
        [System.Windows.Threading.Dispatcher]::PushFrame($global:FmkPumpFrame)
    }
    finally {
        $global:FmkPumpTimer.Stop()
        $global:FmkPumpTimer = $null
        $global:FmkPumpFrame = $null
    }
}

function Invoke-FmkRunspace {
    <#
        Runs one module on a background runspace and returns the same
        {Status, Message, Duration, ...} object Invoke-ModuleAction produces.
    #>
    param(
        [Parameter(Mandatory)][string]$ActionKey,
        [Parameter(Mandatory)]$Sync,
        [switch]$SkipConfirm
    )

    $libPath = $null
    try {
        $libPath = Get-FmkLibraryPath
    }
    catch {
        Write-Log "Could not obtain a runspace bootstrap: $($_.Exception.Message)" "Warn"
    }

    if (-not $libPath) {
        # Degrade rather than fail: the module still runs, the window just
        # blocks for the duration.
        Write-Log "No bootstrap available; running on the UI thread (window will block)." "Warn"
        return Invoke-ModuleAction -ActionKey $ActionKey -SkipConfirm:$SkipConfirm
    }

    $rs = $null
    $ps = $null
    try {
        $rs = [runspacefactory]::CreateRunspace()
        # STA, not MTA. Modules reach late-bound COM (WScript.Shell for the
        # shortcut module, Windows Installer) which the original script only ever
        # touched from PowerShell 5.1's STA thread. One module runs at a time, so
        # there is no throughput to gain from MTA and a real regression to lose.
        $rs.ApartmentState = 'STA'
        $rs.Open()

        $ps = [powershell]::Create()
        $ps.Runspace = $rs

        [void]$ps.AddScript({
                # NB: this scriptblock runs at the top (global) scope of the
                # fresh runspace, so these parameters ARE global variables --
                # and PowerShell names are case-insensitive, so `param($Sync)`
                # and `$global:sync` are the SAME variable. Dot-sourcing the
                # library would therefore wipe the argument we just bound
                # (`$global:sync = $null` in the template). Stash the sync
                # state under a name the library never touches first.
                param($FmkSyncArg, $LibraryPath, $ActionKey, $SkipConfirm)

                # Library mode defines every function and module in this
                # runspace's scope, then returns.
                . $LibraryPath -FmkLibraryMode

                # Must be set AFTER the dot-source -- library mode initialises
                # $global:sync to $null on the way through.
                $global:sync = $FmkSyncArg

                return Invoke-ModuleAction -ActionKey $ActionKey -SkipConfirm:$SkipConfirm
            }).AddArgument($Sync).AddArgument($libPath).AddArgument($ActionKey).AddArgument($SkipConfirm)

        # Exposed so Invoke-RemixCleanup can dispose a still-running module if
        # the window closes mid-task.
        $global:FmkActivePowerShell = $ps
        $global:FmkActiveRunspace = $rs
        $handle = $ps.BeginInvoke()
        $global:FmkActiveHandle = $handle

        # Keep the window alive while the module runs. Without this the UI
        # thread would sit inside EndInvoke: no repaint, no log lines, and the
        # window would be reported as "not responding".
        while (-not $handle.IsCompleted) {
            Wait-FmkPump -Milliseconds 60
        }

        # EndInvoke hands back a Collection[PSObject]. Take the last element
        # explicitly rather than relying on pipeline unrolling, so a module that
        # accidentally emits extra output cannot turn $result into an array.
        #
        # A terminating error inside the module arrives here as a
        # MethodInvocationException wrapping the module's own exception. Peel it
        # so the user reads "WinGet could not read the update list" instead of
        # 'Exception calling "EndInvoke" with "1" argument(s)'.
        try {
            $output = @($ps.EndInvoke($handle))
        }
        catch {
            $inner = $_.Exception
            while ($inner.InnerException) { $inner = $inner.InnerException }

            $streamDetail = ''
            try {
                $errs = @($ps.Streams.Error)
                if ($errs.Count -gt 0) { $streamDetail = [string]$errs[$errs.Count - 1] }
            }
            catch { }

            if ($inner -is [System.OperationCanceledException] -or ([string]$inner.Message) -match 'canceled by user') {
                return [pscustomobject]@{
                    Status        = 'Canceled'
                    Message       = 'Canceled by user.'
                    Duration      = [timespan]::Zero
                    RollbackHint  = ''
                    PreviousState = ''
                }
            }

            $friendly = Get-FmkFriendlyError $inner
            if ($friendly.Detail) { Write-Log ("Details: " + $friendly.Detail) 'Muted' }
            elseif ($streamDetail) { Write-Log ("Details: " + $streamDetail) 'Muted' }

            return [pscustomobject]@{
                Status        = 'Failed'
                Message       = [string]$friendly.Summary
                Duration      = [timespan]::Zero
                RollbackHint  = ''
                PreviousState = ''
            }
        }
        if ($output.Count -gt 0) { return $output[$output.Count - 1] }
        return $null
    }
    finally {
        if ($ps) { $ps.Dispose() }
        if ($rs) {
            $rs.Close()
            $rs.Dispose()
        }
        $global:FmkActivePowerShell = $null
        $global:FmkActiveRunspace = $null
        $global:FmkActiveHandle = $null
    }
}

function Invoke-FmkModule {
    <#
        UI-facing entry point: runs a module with busy state and result
        bookkeeping, swallowing failures into the exported result list.
    #>
    param(
        [Parameter(Mandatory)][string]$ActionKey,
        [Parameter(Mandatory)]$Sync
    )

    $label = Get-ModuleMetaValue -ActionKey $ActionKey -Name "Label" -DefaultValue $ActionKey
    $confirmMessage = Get-ModuleMetaValue -ActionKey $ActionKey -Name "ConfirmMessage" -DefaultValue $null
    $rollbackHint = Get-ModuleMetaValue -ActionKey $ActionKey -Name "RollbackHint" -DefaultValue ""

    # Handle confirmation on the UI thread BEFORE starting the background runspace.
    # The background runspace cannot show the confirmation dialog because the sync
    # state (window, delegates) is not marshaled by reference across runspace
    # boundaries. If the user cancels, return early with a Canceled result.
    if ($confirmMessage) {
        # A dialog titled with the action it is about ("Clear FreeMixKit Cache")
        # reads better than a generic window title, and matches the card the
        # user just clicked.
        if (-not (Show-FmkConfirmDialog -Message $confirmMessage -Title $label -ConfirmText 'Continue' -CancelText 'Cancel')) {
            Write-Log "Canceled by user" "Warn"
            return [pscustomobject]@{
                Status        = "Canceled"
                Message       = "Canceled by user"
                Duration      = [timespan]::Zero
                RollbackHint  = $rollbackHint
                PreviousState = ""
            }
        }
    }

    # Re-entrancy guard. Set-FmkBusy disables every action button before the
    # module starts, which is what normally stops a second click, but a queued
    # click that was already dispatched can still arrive here. Refusing it
    # explicitly is what makes "clicking the same button twice installs once"
    # true of the dispatch path rather than only of the button's enabled state.
    if ([bool]$Sync.QueueRunning) {
        Write-Log "Install queue is running; ignored the request for '$label'." "Warn"
        return $null
    }
    if ($Sync.Busy) {
        Write-Log "Already running: $($Sync.BusyLabel). Ignored the request for '$label'." "Warn"
        return $null
    }
    $Sync.Busy = $true
    $Sync.BusyLabel = $label
    $Sync.CancelRequested = $false
    # Remembered so the end-of-run hook knows whether this was a discovery run.
    $modeAtCall = ''
    try { $modeAtCall = [string]$Sync['Selection_WingetUpgrade'] } catch { $modeAtCall = '' }

    Set-FmkBusy -Busy $true -Text "Running: $label"
    Write-Log "Executing: $label" "Muted"

    try {
        # SkipConfirm=$true because we already handled confirmation on the UI thread
        $result = Invoke-FmkRunspace -ActionKey $ActionKey -Sync $Sync -SkipConfirm
    }
    catch {
        $result = [pscustomobject]@{
            Status        = "Failed"
            Message       = $_.Exception.Message
            Duration      = [timespan]::Zero
            RollbackHint  = $rollbackHint
            PreviousState = ""
        }
    }
    finally {
        $Sync.Busy = $false
        $Sync.BusyLabel = $null
        $Sync.CancelRequested = $false
        Set-FmkBusy -Busy $false
    }

    # A module that returned nothing at all still gets recorded as a failure
    # rather than crashing the result bookkeeping below.
    if (-not $result -or -not $result.PSObject.Properties['Status']) {
        $result = [pscustomobject]@{
            Status        = "Failed"
            Message       = "Module produced no result object."
            Duration      = [timespan]::Zero
            RollbackHint  = ""
            PreviousState = ""
        }
    }

    Add-ModuleResult -Module $ActionKey `
        -Status $result.Status `
        -Message $result.Message `
        -Duration $result.Duration `
        -RollbackHint $result.RollbackHint `
        -PreviousState $result.PreviousState

    $durationText = [Math]::Round($result.Duration.TotalSeconds, 2)
    switch ($result.Status) {
        'Success' {
            Write-Log "Result: $($result.Status) in ${durationText}s" "Success"
            Set-FmkTaskComplete -Status 'Success' -Label $label
            Set-FmkStatus "Completed: $label" 'FmkRiskLow'
        }
        'Launched' {
            # An application started. That is not the same claim as "the work
            # is done": Adobe's cleaner still has to remove things itself.
            $what = if ($result.Message) { $result.Message } else { "$label launched." }
            Write-Log "Result: $what" "Success"
            Set-FmkTaskComplete -Status 'Launched' -Label $label
            Set-FmkStatus $what 'FmkRiskLow'
        }
        'NoChanges' {
            $what = if ($result.Message) { $result.Message } else { 'Nothing needed changing.' }
            Write-Log "Result: $what" "Info"
            Set-FmkTaskComplete -Status 'NoChanges' -Label $label
            Set-FmkStatus $what 'FmkRiskLow'
        }
        'Skipped' {
            $what = if ($result.Message) { $result.Message } else { 'Nothing was done.' }
            Write-Log "Result: skipped - $what" "Warn"
            Set-FmkTaskComplete -Status 'Skipped' -Label $label
            Set-FmkStatus $what 'FmkRiskMed'
        }
        'Partial' {
            $what = if ($result.Message) { $result.Message } else { 'Part of the work did not complete.' }
            Write-Log "Result: partial - $what" "Warn"
            Set-FmkTaskComplete -Status 'Partial' -Label $label
            Set-FmkStatus "Partial: $what" 'FmkRiskMed'
        }
        'Canceled' {
            Write-Log "Result: canceled by user" "Warn"
            Set-FmkTaskComplete -Status 'Cancelled' -Label $label
            Set-FmkStatus 'Canceled.' 'FmkRiskMed'
        }
        default {
            Write-Log "Result: $($result.Status) - $($result.Message)" "Error"
            Set-FmkTaskComplete -Status 'Failed' -Label $label
            Set-FmkStatus "Failed: $($result.Message)" 'FmkRiskHigh'
        }
    }

    # Discovery finished: offer the graphical chooser over the same list the
    # panel just showed. Only for a listing run, and never re-entrant -- the
    # chooser starts its own module runs, which must not open it again.
    if ($ActionKey -eq 'WingetUpgrade' -and $modeAtCall -eq 'List' -and
        -not [bool]$Sync['UpdateFlowActive'] -and
        $result.Status -in @('Success', 'NoChanges')) {
        try { Invoke-FmkUpdateFlow -Sync $Sync } catch { Write-Log ("Update chooser could not open: " + (Get-FmkFriendlyError $_).Summary) 'Warn' }
    }

    # Live card details (the cache size) must reflect what the module just
    # changed, without rebuilding the page.
    try { Update-FmkCardDetails -Category $ModuleMeta[$ActionKey].Category -Sync $Sync } catch { }
    try { Update-FmkWingetChoices -Sync $Sync } catch { }

    if ($result.RollbackHint) { Write-Log "Rollback hint: $($result.RollbackHint)" "Warn" }
    if ($result.PreviousState) { Write-Log "Previous state: $($result.PreviousState)" "Info" }

    return $result
}
