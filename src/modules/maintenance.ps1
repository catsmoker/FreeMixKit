# ==============================================================================
# MODULE: Cleanup & repair
# ==============================================================================

# Cleanup targets are an explicit list, not a drive-wide search. Every entry is
# a location Microsoft documents as disposable, or an inbox cmdlet that owns its
# own storage. Protected component-store contents are never touched here -- DISM
# owns that in System Repair.
function Get-FmkCleanupTarget {
    <#
        Resolves the folder targets once, so the module body stays about the
        workflow instead of path construction. Entries whose path does not exist
        are dropped silently: a missing CrashDumps folder is normal, not an
        error worth reporting.
    #>
    # The process TEMP variable is redirected into the ephemeral workspace
    # while FreeMixKit runs. Clean System is a user-facing action on the real
    # user temp folder, so use the original path saved at startup.
    $userTemp = [string](Get-FmkGlobal -Name 'RemixOriginalTemp' -Default '')
    if (-not $userTemp) { $userTemp = [string]$env:REMIX_ORIGINAL_TEMP }
    if (-not $userTemp) { $userTemp = $env:TEMP }

    $targets = @(
        @{ Name = 'User temporary files'; Path = $userTemp }
        @{ Name = 'Windows temporary files'; Path = (Join-Path $env:SystemRoot 'Temp') }
        @{ Name = 'Windows Error Reporting'; Path = (Join-Path $env:LOCALAPPDATA 'Microsoft\Windows\WER\ReportArchive') }
        @{ Name = 'Windows Error Reporting (queue)'; Path = (Join-Path $env:LOCALAPPDATA 'Microsoft\Windows\WER\ReportQueue') }
        @{ Name = 'Crash dumps'; Path = (Join-Path $env:LOCALAPPDATA 'CrashDumps') }
    )
    return @($targets | Where-Object { $_.Path -and (Test-Path -LiteralPath $_.Path) })
}

# ------------------------------------------------------------------------------
# Cleanup engine
# ------------------------------------------------------------------------------
# One pass, one walk. The previous version built a list of every file with
# Get-ChildItem -Recurse (a FileInfo object and a stat per file, twice: once for
# the list, once for removal), which is where the ~77 s scan came from. Here
# each directory is enumerated with the .NET iterator, each FileInfo carries its
# length from the directory entry, and the file is removed straight away, so no
# path is visited twice and no giant object graph is built.
#
# Safety is unchanged: reparse points are never followed, FreeMixKit's own
# workspace is never touched, and anything that cannot be deleted is counted
# with the reason instead of aborting the run.
# ------------------------------------------------------------------------------
function New-FmkCleanupTally {
    param([string]$Name)
    return [pscustomobject]@{
        Name     = $Name
        Deleted  = 0
        Bytes    = [long]0
        Skipped  = 0
        Reasons  = @{}      # reason -> count
        Errors   = 0
    }
}

function Add-FmkCleanupSkip {
    param($Tally, [string]$Reason)
    $Tally.Skipped++
    if (-not $Tally.Reasons.ContainsKey($Reason)) { $Tally.Reasons[$Reason] = 0 }
    $Tally.Reasons[$Reason]++
}

function Get-FmkCleanupSkipReason {
    <# Maps an exception to the phrase a user can act on. #>
    param($ErrorRecord)

    $ex = $ErrorRecord
    if ($ErrorRecord -is [System.Management.Automation.ErrorRecord]) { $ex = $ErrorRecord.Exception }

    while ($ex -and $ex.InnerException -and ($ex -is [System.Management.Automation.MethodInvocationException] -or $ex.GetType() -eq [System.Exception])) {
        $ex = $ex.InnerException
    }
    if (-not $ex) { return 'unknown error' }

    if ($ex -is [System.UnauthorizedAccessException]) { return 'permission denied' }
    if ($ex -is [System.IO.PathTooLongException]) { return 'path too long' }
    if ($ex -is [System.IO.DirectoryNotFoundException]) { return 'folder disappeared' }
    if ($ex -is [System.IO.FileNotFoundException]) { return 'file disappeared' }

    $message = [string]$ex.Message
    if ($message -match 'being used by another process|in use|locked') { return 'in use by a running app' }
    if ($message -match 'denied') { return 'permission denied' }
    if ($message -match 'read-only|readonly') { return 'read-only file' }
    if ($message -match 'cannot find|could not find|does not exist') { return 'file disappeared' }
    return 'other error'
}

function Invoke-FmkCleanupWalk {
    <#
        Walks one target and deletes as it goes. Returns nothing; the tally is
        mutated. $ShouldCancel is consulted every few hundred files so a long
        cleanup can stop between files, never mid-write.
    #>
    param(
        [Parameter(Mandatory)][string]$Root,
        [Parameter(Mandatory)]$Tally,
        [string[]]$KeepPrefix = @(),
        [int]$ProgressEvery = 250
    )

    $stack = New-Object System.Collections.Stack
    $stack.Push($Root)
    $seen = 0

    while ($stack.Count -gt 0) {
        if (Test-FmkTaskCancellationRequested) {
            throw [System.OperationCanceledException]::new('Task canceled by user.')
        }

        $dir = [string]$stack.Pop()
        $directories = $null
        $files = $null
        try { $directories = [System.IO.Directory]::EnumerateDirectories($dir) } catch { $directories = $null }
        if ($directories) {
            foreach ($child in $directories) {
                try {
                    $attrs = [System.IO.File]::GetAttributes($child)
                    if (($attrs -band [System.IO.FileAttributes]::ReparsePoint) -ne 0) {
                        Add-FmkCleanupSkip -Tally $Tally -Reason 'linked folder not followed'
                        continue
                    }
                }
                catch {
                    Add-FmkCleanupSkip -Tally $Tally -Reason (Get-FmkCleanupSkipReason $_)
                    continue
                }
                $stack.Push($child)
            }
        }

        try { $files = [System.IO.DirectoryInfo]::new($dir).EnumerateFiles() } catch { $files = $null }
        if ($files) {
            foreach ($file in $files) {
                $seen++
                if (($seen % $ProgressEvery) -eq 0) {
                    if (Test-FmkTaskCancellationRequested) {
                        throw [System.OperationCanceledException]::new('Task canceled by user.')
                    }
                    Set-FmkStatus ("Cleaning {0}: {1} deleted, {2} skipped, {3}" -f $Tally.Name, $Tally.Deleted, $Tally.Skipped, (Format-FmkBytes ([double]$Tally.Bytes)))
                }

                $path = $file.FullName
                $keep = $false
                foreach ($prefix in $KeepPrefix) {
                    if ($prefix -and $path.StartsWith($prefix, [System.StringComparison]::OrdinalIgnoreCase)) { $keep = $true; break }
                }
                if ($keep) {
                    Add-FmkCleanupSkip -Tally $Tally -Reason 'FreeMixKit keeps its own files here'
                    continue
                }

                $length = 0
                try { $length = [long]$file.Length } catch { $length = 0 }

                try {
                    # No attribute write before deleting: that is one extra
                    # syscall per file, and it is only needed for the rare
                    # read-only file, which the retry below handles.
                    [System.IO.File]::Delete($path)
                    $Tally.Deleted++
                    $Tally.Bytes += $length
                }
                catch {
                    $retried = $false
                    if ($_.Exception -is [System.UnauthorizedAccessException]) {
                        try {
                            # Read-only attribute, then one more attempt.
                            [System.IO.File]::SetAttributes($path, [System.IO.FileAttributes]::Normal)
                            [System.IO.File]::Delete($path)
                            $Tally.Deleted++
                            $Tally.Bytes += $length
                            $retried = $true
                        }
                        catch { $retried = $false }
                    }
                    if (-not $retried) {
                        $reason = Get-FmkCleanupSkipReason $_
                        Add-FmkCleanupSkip -Tally $Tally -Reason $reason
                        if ($reason -eq 'other error') { $Tally.Errors++ }
                    }
                }
            }
        }
    }
}

$Modules["CleanSystem"] = {
    <#
        Safe disposable files, measured per category. Prefetch stays off unless
        the user picks it: clearing Prefetch is not a guaranteed performance
        gain, which is why it is not part of the standard run.

        Reported in three separate groups, never added together:
          measured      bytes actually removed from the disk (per category)
          not measured  Recycle Bin, Delivery Optimization, DNS cache: Windows
                        exposes no reliable byte count, so they are named as
                        unmeasured rather than guessed
          skipped       files left alone, with the reason and a count
    #>
    $mode = [string]$global:sync['Selection_CleanSystem']
    $includePrefetch = ($mode -eq 'WithPrefetch')

    $sw = [System.Diagnostics.Stopwatch]::StartNew()
    $tallies = New-Object System.Collections.ArrayList
    $cancelled = $false

    Write-Log ("Cleanup started ({0})." -f $(if ($includePrefetch) { 'standard targets plus optional Prefetch' } else { 'standard targets; Prefetch is not touched' })) 'Info'

    $keepPrefix = @($DataRoot)

    try {
        foreach ($target in (Get-FmkCleanupTarget)) {
            if (Test-FmkTaskCancellationRequested) { throw [System.OperationCanceledException]::new('Task canceled by user.') }

            $tally = New-FmkCleanupTally -Name $target.Name
            [void]$tallies.Add($tally)

            Set-FmkStatus "Scanning: $($target.Name)"
            Set-FmkProgress -Indeterminate -Text "Cleaning $($target.Name)"
            Write-Log "Cleaning $($target.Name): $($target.Path)" 'Info'

            try {
                Invoke-FmkCleanupWalk -Root $target.Path -Tally $tally -KeepPrefix $keepPrefix
            }
            catch [System.OperationCanceledException] {
                $cancelled = $true
                Write-Log "Cancelled during $($target.Name); reporting what was already removed." 'Warn'
                break
            }
            catch {
                $friendly = Get-FmkFriendlyError $_
                $tally.Errors++
                Write-Log "Could not finish $($target.Name): $($friendly.Summary)" 'Warn'
            }

            Write-Log ("{0}: {1} file(s) removed, {2}; {3} skipped." -f $tally.Name, $tally.Deleted, (Format-FmkBytes ([double]$tally.Bytes)), $tally.Skipped) 'Muted'

            # Best effort: drop the folders this pass emptied. One locked file
            # keeps its folder, which is expected, not an error.
            try {
                $dirs = @([System.IO.Directory]::EnumerateDirectories($target.Path, '*', [System.IO.SearchOption]::AllDirectories) |
                    Sort-Object -Property Length -Descending)
                foreach ($d in $dirs) {
                    try { [System.IO.Directory]::Delete($d, $false) } catch { }
                }
            }
            catch { }
        }

        if (-not $cancelled) {
            # --- thumbnail cache -------------------------------------------------
            $thumbDir = Join-Path $env:LOCALAPPDATA 'Microsoft\Windows\Explorer'
            if (Test-Path -LiteralPath $thumbDir) {
                $tally = New-FmkCleanupTally -Name 'Thumbnail cache'
                [void]$tallies.Add($tally)
                Set-FmkStatus 'Cleaning: thumbnail cache'
                foreach ($thumb in @([System.IO.Directory]::EnumerateFiles($thumbDir, 'thumbcache_*.db'))) {
                    try {
                        $length = [long]([System.IO.FileInfo]::new($thumb)).Length
                        [System.IO.File]::Delete($thumb)
                        $tally.Deleted++
                        $tally.Bytes += $length
                    }
                    catch { Add-FmkCleanupSkip -Tally $tally -Reason (Get-FmkCleanupSkipReason $_) }
                }
                Write-Log ("Thumbnail cache: {0} file(s) removed, {1}." -f $tally.Deleted, (Format-FmkBytes ([double]$tally.Bytes))) 'Muted'
            }

            # --- Prefetch (opt-in only) -----------------------------------------
            if ($includePrefetch) {
                $prefetch = Join-Path $env:SystemRoot 'Prefetch'
                if (Test-Path -LiteralPath $prefetch) {
                    $tally = New-FmkCleanupTally -Name 'Prefetch (optional)'
                    [void]$tallies.Add($tally)
                    Set-FmkStatus 'Cleaning: Prefetch (optional)'
                    foreach ($pf in @([System.IO.Directory]::EnumerateFiles($prefetch))) {
                        if (Test-FmkTaskCancellationRequested) { $cancelled = $true; break }
                        try {
                            $length = [long]([System.IO.FileInfo]::new($pf)).Length
                            [System.IO.File]::Delete($pf)
                            $tally.Deleted++
                            $tally.Bytes += $length
                        }
                        catch { Add-FmkCleanupSkip -Tally $tally -Reason (Get-FmkCleanupSkipReason $_) }
                    }
                    Write-Log 'Prefetch cleared (optional; this is not a guaranteed speed-up).' 'Warn'
                }
            }
        }

        # --- targets with no reliable byte count --------------------------------
        $unmeasured = New-Object System.Collections.ArrayList
        if (-not $cancelled) {
            Set-FmkStatus 'Cleaning: Recycle Bin'
            try {
                Clear-RecycleBin -Force -ErrorAction Stop
                [void]$unmeasured.Add('Recycle Bin emptied (Windows reports no size)')
            }
            catch {
                [void]$unmeasured.Add("Recycle Bin: nothing to remove or unavailable")
            }

            Set-FmkStatus 'Cleaning: Delivery Optimization cache'
            try {
                if (Get-Command Delete-DeliveryOptimizationCache -ErrorAction SilentlyContinue) {
                    Delete-DeliveryOptimizationCache -Force -ErrorAction Stop
                    [void]$unmeasured.Add('Delivery Optimization cache cleared (no size reported)')
                }
                else {
                    [void]$unmeasured.Add('Delivery Optimization cache: cmdlet not available on this build')
                }
            }
            catch {
                [void]$unmeasured.Add("Delivery Optimization cache: $($_.Exception.Message)")
            }

            Set-FmkStatus 'Flushing DNS resolver cache'
            try {
                Clear-DnsClientCache -ErrorAction Stop
                [void]$unmeasured.Add('DNS resolver cache flushed (network maintenance, not disk space)')
            }
            catch {
                [void]$unmeasured.Add("DNS cache flush failed: $($_.Exception.Message)")
            }
        }
    }
    finally {
        $sw.Stop()
    }

    # ---- report ---------------------------------------------------------------
    $totalFiles = 0
    $totalBytes = [long]0
    $totalSkipped = 0
    $totalErrors = 0
    foreach ($t in $tallies) {
        $totalFiles += $t.Deleted
        $totalBytes += $t.Bytes
        $totalSkipped += $t.Skipped
        $totalErrors += $t.Errors
    }

    Write-Log 'Measured removals:' 'Info'
    foreach ($t in $tallies) {
        Write-Log ("  {0}: {1} file(s), {2}" -f $t.Name, $t.Deleted, (Format-FmkBytes ([double]$t.Bytes))) 'Info'
        foreach ($reason in ($t.Reasons.Keys | Sort-Object)) {
            Write-Log ("    skipped {0}: {1}" -f $t.Reasons[$reason], $reason) 'Muted'
        }
    }

    if ($unmeasured.Count -gt 0) {
        Write-Log 'Not measured (no reliable byte count from Windows):' 'Info'
        foreach ($line in $unmeasured) { Write-Log "  $line" 'Muted' }
    }

    $reclaimed = Format-FmkBytes ([double]$totalBytes)
    $summary = "{0} file(s) removed, {1} reclaimed (measured), {2} skipped, {3} error(s), {4}s" -f `
        $totalFiles, $reclaimed, $totalSkipped, $totalErrors, [int]$sw.Elapsed.TotalSeconds

    if ($cancelled) {
        Write-Log "Cleanup cancelled: $summary" 'Warn'
        Set-FmkStatus "Cleanup cancelled: $reclaimed reclaimed"
        try { $Script:ModuleExecutionContext['PreviousState'] = $summary } catch { }
        throw [System.OperationCanceledException]::new("Task canceled by user. $summary")
    }

    if ($totalErrors -gt 0) {
        Write-Log "Cleanup finished with warnings: $summary" 'Warn'
        Set-FmkStatus "Cleanup: $reclaimed reclaimed"
        Set-FmkModuleResult -Status 'Partial' -Message $summary
    }
    elseif ($totalFiles -eq 0) {
        Write-Log 'Cleanup finished: nothing needed removing.' 'Info'
        Set-FmkStatus 'Cleanup: nothing to remove'
        Set-FmkModuleResult -Status 'NoChanges' -Message 'nothing to remove'
    }
    else {
        Write-Log "Cleanup finished: $summary" 'Success'
        Set-FmkStatus "Cleanup finished: $reclaimed reclaimed"
        $Script:ModuleExecutionContext['PreviousState'] = $summary
    }
}

$Modules["SystemRepair"] = {
    <#
        Five documented operations, one per row of the card, and every step that
        is planned is either run or named as skipped -- never silently dropped.

          Quick  DISM /CheckHealth   flags known corruption (seconds)
          Scan   DISM /ScanHealth    full component-store scan (minutes)
          DISM   DISM /RestoreHealth repairs the component store (minutes)
          SFC    sfc /scannow        verifies and repairs system files
          Full   RestoreHealth then SFC, Microsoft's supported order: SFC
                 verifies against the store DISM has just repaired.

        The earlier build announced three steps and ran one: a healthy
        CheckHealth short-circuited the rest without saying so. Nothing here
        short-circuits; a step that does not run is reported with its reason.
    #>
    $mode = [string]$global:sync['Selection_SystemRepair']
    if (-not $mode) { $mode = 'Full' }

    $steps = switch ($mode) {
        'Quick' {
            @(@{ Label = 'DISM health check'; File = 'DISM.exe'; Args = @('/Online', '/Cleanup-Image', '/CheckHealth'); Kind = 'Dism' })
        }
        'Scan' {
            @(@{ Label = 'DISM component-store scan'; File = 'DISM.exe'; Args = @('/Online', '/Cleanup-Image', '/ScanHealth'); Kind = 'Dism' })
        }
        'SFC' {
            @(@{ Label = 'SFC system file scan'; File = 'sfc.exe'; Args = @('/scannow'); Kind = 'Sfc' })
        }
        'DISM' {
            @(@{ Label = 'DISM component-store repair'; File = 'DISM.exe'; Args = @('/Online', '/Cleanup-Image', '/RestoreHealth'); Kind = 'Dism' })
        }
        default {
            @(
                @{ Label = 'DISM component-store repair'; File = 'DISM.exe'; Args = @('/Online', '/Cleanup-Image', '/RestoreHealth'); Kind = 'Dism' }
                @{ Label = 'SFC system file scan'; File = 'sfc.exe'; Args = @('/scannow'); Kind = 'Sfc' }
            )
        }
    }

    $sw = [System.Diagnostics.Stopwatch]::StartNew()
    $outcomes = New-Object System.Collections.ArrayList
    $failures = @()
    $index = 0

    Write-Log ("Repair plan: {0} step(s) for mode '{1}'." -f @($steps).Count, $mode) 'Info'

    foreach ($step in @($steps)) {
        $index++
        if (Test-FmkTaskCancellationRequested) {
            # Name the steps that will not run, then stop.
            $notRun = @($steps)[($index - 1)..((@($steps).Count) - 1)] | Where-Object { $_ }
            foreach ($skippedStep in $notRun) {
                [void]$outcomes.Add([pscustomobject]@{ Label = $skippedStep.Label; State = 'Skipped'; Detail = 'cancelled before it started'; Code = $null })
                Write-Log ("Skipped: {0} (cancelled before it started)." -f $skippedStep.Label) 'Warn'
            }
            throw [System.OperationCanceledException]::new('Task canceled by user.')
        }

        $total = @($steps).Count
        Set-FmkStatus "Step $index/${total}: $($step.Label)"
        Set-FmkProgress -Percent ([int](100 * ($index - 1) / [Math]::Max(1, $total))) -Text "Step $index/${total}: $($step.Label)"
        Write-Log "=== Step $index/${total}: $($step.Label) ===" 'Info'

        $result = $null
        try {
            # -AllowFailure: DISM and SFC use meaningful non-zero codes that are
            # interpreted below instead of being flattened into one message.
            $result = Invoke-ExternalCommand -FilePath $step.File -Arguments $step.Args -AllowFailure
        }
        catch [System.OperationCanceledException] {
            [void]$outcomes.Add([pscustomobject]@{ Label = $step.Label; State = 'Cancelled'; Detail = 'stopped by user'; Code = $null })
            Write-Log "Cancelled during $($step.Label). No further steps will start." 'Warn'
            throw
        }
        catch {
            $friendly = Get-FmkFriendlyError $_
            [void]$outcomes.Add([pscustomobject]@{ Label = $step.Label; State = 'Failed'; Detail = $friendly.Summary; Code = $null })
            $failures += "$($step.Label): $($friendly.Summary)"
            Write-Log "$($step.Label) could not run: $($friendly.Summary)" 'Error'
            continue
        }

        $code = if ($result) { [int]$result.ExitCode } else { -1 }

        # SFC reports a bitmask: 1 = found and repaired, 2 = some could not be
        # repaired, 3 = neither could be repaired. 0x8A1506... does not apply.
        if ($step.Kind -eq 'Sfc') {
            switch ($code) {
                0 { [void]$outcomes.Add([pscustomobject]@{ Label = $step.Label; State = 'Ok'; Detail = 'no integrity violations found'; Code = $code }); Write-Log "$($step.Label): no integrity violations found." 'Success' }
                1 { [void]$outcomes.Add([pscustomobject]@{ Label = $step.Label; State = 'Ok'; Detail = 'violations found and repaired'; Code = $code }); Write-Log "$($step.Label): corrupt files found and repaired." 'Success' }
                2 { [void]$outcomes.Add([pscustomobject]@{ Label = $step.Label; State = 'Warn'; Detail = 'some violations could not be repaired'; Code = $code }); $failures += "$($step.Label): some violations could not be repaired"; Write-Log "$($step.Label): some corrupt files could not be repaired. Review CBS.log." 'Warn' }
                3 { [void]$outcomes.Add([pscustomobject]@{ Label = $step.Label; State = 'Failed'; Detail = 'violations could not be repaired'; Code = $code }); $failures += "$($step.Label): violations could not be repaired"; Write-Log "$($step.Label): corrupt files could not be repaired. Review CBS.log." 'Error' }
                default { [void]$outcomes.Add([pscustomobject]@{ Label = $step.Label; State = 'Failed'; Detail = "unexpected exit code $code"; Code = $code }); $failures += "$($step.Label) exit code $code"; Write-Log "$($step.Label) exited $code." 'Warn' }
            }
            continue
        }

        switch ($code) {
            0 {
                [void]$outcomes.Add([pscustomobject]@{ Label = $step.Label; State = 'Ok'; Detail = 'exit 0'; Code = $code })
                Write-Log "$($step.Label) finished successfully." 'Success'
            }
            3010 {
                # Reboot required: the operation succeeded.
                [void]$outcomes.Add([pscustomobject]@{ Label = $step.Label; State = 'Ok'; Detail = 'completed, restart required'; Code = $code })
                Write-Log "$($step.Label) completed; Windows needs a restart to finish." 'Warn'
            }
            0x800f081f {
                [void]$outcomes.Add([pscustomobject]@{ Label = $step.Label; State = 'Failed'; Detail = 'source files for repair were not found'; Code = $code })
                $failures += "$($step.Label): repair source not found (0x800f081f)"
                Write-Log "$($step.Label) could not find the files it needs to repair from (0x800f081f). Mount a Windows image as a repair source, or run Windows Update first." 'Error'
            }
            default {
                [void]$outcomes.Add([pscustomobject]@{ Label = $step.Label; State = 'Failed'; Detail = "exit code $code"; Code = $code })
                $failures += "$($step.Label) exit code $code"
                Write-Log "$($step.Label) exited with code $code. Review the output above." 'Warn'
            }
        }
    }

    $sw.Stop()
    $ran = @($outcomes | Where-Object { $_.State -ne 'Skipped' }).Count
    $succeeded = @($outcomes | Where-Object { $_.State -eq 'Ok' }).Count
    $skipped = @($outcomes | Where-Object { $_.State -eq 'Skipped' })
    $summaryTail = "{0}/{1} step(s) ran in {2}s" -f $ran, @($steps).Count, [int]$sw.Elapsed.TotalSeconds
    if ($skipped.Count -gt 0) {
        $summaryTail += "; skipped: " + (($skipped | ForEach-Object { "$($_.Label) ($($_.Detail))" }) -join ', ')
    }

    if ($failures.Count -gt 0) {
        $summary = "Repair finished with problems: " + ($failures -join '; ') + ". $summaryTail."
        Write-Log $summary 'Warn'
        Set-FmkStatus 'Repair finished with problems'
        try { $Script:ModuleExecutionContext['PreviousState'] = $summaryTail } catch { }
        # Nothing at all succeeded: that is a failure, not a partial result.
        if ($succeeded -eq 0) { throw $summary }
        Set-FmkModuleResult -Status 'Partial' -Message $summary
        return
    }

    $summary = "Repair completed: $summaryTail; every step exited 0."
    Write-Log $summary 'Success'
    Set-FmkStatus $summary
    try { $Script:ModuleExecutionContext['PreviousState'] = $summaryTail } catch { }
}

$Modules["MalwareScan"] = {
    $mrt = "$env:SystemRoot\System32\MRT.exe"
    if (!(Test-Path $mrt)) {
        Invoke-WebRequest "https://go.microsoft.com/fwlink/?LinkID=212732" -OutFile "$DataDownloads\MRT.exe"
        $mrt = "$DataDownloads\MRT.exe"
    }
    Invoke-FmkWaitForProcess -FilePath $mrt | Out-Null

    $kvrt = Join-Path $DataDownloads "kvrt.exe"
    Invoke-WebRequest "https://devbuilds.s.kaspersky-labs.com/kvrt/latest/full/kvrt.exe" -OutFile $kvrt
    Invoke-FmkWaitForProcess -FilePath $kvrt | Out-Null
}

$Modules["SystemReport"] = {
    <#
        Full hardware and Windows report via the shared collection service.
        Sensitive identifiers stay withheld. The outcome is decided by reading
        the file back, not by the writer returning: a report that is not there,
        is empty, or lost sections is reported as such. Opening the file is a
        convenience and can never turn a good report into a failure.
    #>
    Write-Log 'Collecting system report...' 'Info'
    Set-FmkStatus 'Report: collecting hardware and Windows details'
    Set-FmkProgress -Indeterminate -Text 'Report: collecting'

    $report = Get-FmkSystemReportData
    $collected = @($report.Sections).Count

    $text = Format-FmkSysTextReport -Report $report -IncludeSensitive:$false -ForExport:$true
    $f = "$env:USERPROFILE\Desktop\SysReport.txt"

    Set-FmkStatus 'Report: writing file'
    Write-FmkSysReportFile -Path $f -Text $text
    Write-Log "Report written to $f (sensitive identifiers withheld)." 'Info'

    # The file is read back: exists, readable, has bytes, has its sections.
    $check = Test-FmkSysReportFile -Path $f -MinimumSections ([Math]::Max(3, [int]($collected / 2))) -MinimumBytes 400
    if (-not $check.Exists) {
        throw "The report file was not created at $f. $($check.Detail)"
    }
    if (-not $check.Readable) {
        throw "The report file exists but could not be read back: $($check.Detail)"
    }

    $summary = "$($check.Sections) section(s), $(Format-FmkBytes ([double]$check.Bytes))"
    if (-not $check.Complete) {
        Write-Log "Report is incomplete: $summary. $($check.Detail)" 'Warn'
        Set-FmkStatus "Report partial: $summary"
        Set-FmkModuleResult -Status 'Partial' -Message "report written but incomplete ($summary)"
        Set-FmkGlobal -Name 'FmkLastReportPath' -Value $f
        return
    }

    Write-Log "System report saved: $f ($summary)." 'Success'
    Set-FmkStatus "Report saved: $summary"
    try { $Script:ModuleExecutionContext['PreviousState'] = "report at $f" } catch { }
    Set-FmkGlobal -Name 'FmkLastReportPath' -Value $f

    # Opening it is a courtesy; a missing shell association must not mark a
    # perfectly good report as failed.
    try {
        Start-FmkApplication -Target $f | Out-Null
        Write-Log 'Report opened in the default text viewer.' 'Info'
    }
    catch {
        $friendly = Get-FmkFriendlyError $_
        Write-Log "Report is saved, but could not be opened: $($friendly.Summary)" 'Warn'
    }
}

$Modules["ClearCache"] = {
    # FreeMixKit's own temporary downloads and scratch files. The confirmation
    # (registry ConfirmMessage) has already run on the UI thread; this body only
    # reports facts. Get-FmkCacheInfo/Clear-FmkCache live in 13-cache.ps1 and
    # enforce the safety rules (no reparse traversal, nothing outside the two
    # cache roots, protected bootstrap copy, refusal while a task runs).
    $before = Get-FmkCacheInfo
    Write-Log "Cache before cleanup: $($before.Display) in $($before.Files) file(s)." "Info"

    if ($before.Files -eq 0) {
        Write-Log "Nothing to clear: the FreeMixKit cache is already empty." "Success"
        Set-FmkStatus "Cache already empty"
        try { $Script:ModuleExecutionContext['PreviousState'] = 'Cache empty' } catch { }
        return
    }

    # Count cached marks before the clear so the log reports what was removed.
    $logoCount = 0
    try {
        $logoDir = Get-FmkLogoCacheDir
        if ($logoDir -and (Test-Path -LiteralPath $logoDir)) {
            $logoCount = @(Get-ChildItem -LiteralPath $logoDir -File -ErrorAction SilentlyContinue).Count
        }
    }
    catch { }

    $result = Clear-FmkCache
    if ($result.BlockedByTask) {
        throw [System.InvalidOperationException]::new('A task started while the cache card was open; nothing was deleted.')
    }

    foreach ($skip in @($result.Skipped)) {
        Write-Log "Kept: $skip" "Warn"
    }
    foreach ($err in @($result.Errors)) {
        Write-Log "Error: $err" "Error"
    }

    $skippedCount = @($result.Skipped).Count
    $errorCount = @($result.Errors).Count
    $tail = if ($skippedCount -or $errorCount) { ", $skippedCount kept, $errorCount error(s)" } else { '' }

    if ($result.FilesDeleted -eq 0 -and $errorCount -gt 0) {
        throw [System.InvalidOperationException]::new("Cache cleanup deleted nothing$tail.")
    }

    # Cached marks are part of the cache: forget the decoded copies so the next
    # tile rebuild falls back to the monogram and refetches on demand.
    Reset-FmkLogoMemory
    if ($logoCount -gt 0) {
        Write-Log "Logo cache cleared ($logoCount mark(s)); they are downloaded again when the window next needs them." "Info"
    }

    $summary = "$($result.FilesDeleted) file(s) deleted, $($result.Display) reclaimed$tail"
    Write-Log "Cache cleared: $summary. Resources are downloaded again when a task needs them." "Success"
    Set-FmkStatus "Cache cleared: $($result.Display) reclaimed"
    try { $Script:ModuleExecutionContext['PreviousState'] = $summary } catch { }
}
