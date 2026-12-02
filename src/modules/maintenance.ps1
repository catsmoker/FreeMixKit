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
    $targets = @(
        @{ Name = 'User temporary files'; Path = $env:TEMP }
        @{ Name = 'Windows temporary files'; Path = (Join-Path $env:SystemRoot 'Temp') }
        @{ Name = 'Windows Error Reporting'; Path = (Join-Path $env:LOCALAPPDATA 'Microsoft\Windows\WER\ReportArchive') }
        @{ Name = 'Windows Error Reporting (queue)'; Path = (Join-Path $env:LOCALAPPDATA 'Microsoft\Windows\WER\ReportQueue') }
        @{ Name = 'Crash dumps'; Path = (Join-Path $env:LOCALAPPDATA 'CrashDumps') }
    )
    return @($targets | Where-Object { $_.Path -and (Test-Path -LiteralPath $_.Path) })
}

$Modules["CleanSystem"] = {
    $mode = [string]$global:sync['Selection_CleanSystem']
    $includePrefetch = ($mode -eq 'WithPrefetch')

    $sw = [System.Diagnostics.Stopwatch]::StartNew()
    $removed = 0
    $skipped = 0
    $errors = 0
    $bytes = [long]0

    Write-Log ("Cleanup started ({0}). DNS flush runs after file cleanup; it is network maintenance, not disk space." -f $(if ($includePrefetch) { 'optional Prefetch included' } else { 'standard targets' })) "Info"

    foreach ($target in (Get-FmkCleanupTarget)) {
        if (Test-FmkTaskCancellationRequested) {
            throw [System.OperationCanceledException]::new('Task canceled by user.')
        }

        Set-FmkStatus "Scanning: $($target.Name)"
        Write-Log "Scanning $($target.Name): $($target.Path)" "Info"

        $files = @()
        try {
            $files = @(Get-ChildItem -LiteralPath $target.Path -Recurse -File -Force -ErrorAction SilentlyContinue)
        }
        catch {
            $errors++
            Write-Log "Could not enumerate $($target.Name): $($_.Exception.Message)" "Warn"
        }

        foreach ($file in $files) {
            if (Test-FmkTaskCancellationRequested) {
                throw [System.OperationCanceledException]::new('Task canceled by user.')
            }
            # The application's own state, logs and downloads live under the
            # user temp folder. Removing them mid-run would delete the session
            # log and any active download, so they are skipped and counted.
            if ($DataRoot -and $file.FullName.StartsWith($DataRoot, [System.StringComparison]::OrdinalIgnoreCase)) {
                $skipped++
                continue
            }
            try {
                $length = [long]$file.Length
                Remove-Item -LiteralPath $file.FullName -Force -ErrorAction Stop
                $removed++
                $bytes += $length
            }
            catch {
                # Locked or in use: normal for browser caches and running apps.
                $skipped++
            }
        }

        # Best-effort removal of the now-empty directory tree. Failures are not
        # errors: a folder kept alive by one locked file is expected.
        try {
            Get-ChildItem -LiteralPath $target.Path -Recurse -Directory -Force -ErrorAction SilentlyContinue |
                Sort-Object -Property FullName -Descending |
                ForEach-Object { Remove-Item -LiteralPath $_.FullName -Force -Recurse -ErrorAction SilentlyContinue }
        }
        catch { }

        Write-Log "$($target.Name): $($files.Count) file(s) found." "Muted"
    }

    # --- thumbnail cache ----------------------------------------------------
    $thumbDir = Join-Path $env:LOCALAPPDATA 'Microsoft\Windows\Explorer'
    if (Test-Path -LiteralPath $thumbDir) {
        Set-FmkStatus 'Cleaning: thumbnail cache'
        foreach ($thumb in @(Get-ChildItem -LiteralPath $thumbDir -Filter 'thumbcache_*.db' -File -Force -ErrorAction SilentlyContinue)) {
            try {
                $length = [long]$thumb.Length
                Remove-Item -LiteralPath $thumb.FullName -Force -ErrorAction Stop
                $removed++
                $bytes += $length
            }
            catch { $skipped++ }
        }
    }

    # --- Prefetch (opt-in only) ---------------------------------------------
    # Prefetch is a performance mechanism. Clearing it does not reliably speed
    # Windows up, so it is off unless the user explicitly picks it.
    if ($includePrefetch) {
        $prefetch = Join-Path $env:SystemRoot 'Prefetch'
        if (Test-Path -LiteralPath $prefetch) {
            Set-FmkStatus 'Cleaning: Prefetch (optional)'
            foreach ($pf in @(Get-ChildItem -LiteralPath $prefetch -File -Force -ErrorAction SilentlyContinue)) {
                if (Test-FmkTaskCancellationRequested) {
                    throw [System.OperationCanceledException]::new('Task canceled by user.')
                }
                try {
                    $length = [long]$pf.Length
                    Remove-Item -LiteralPath $pf.FullName -Force -ErrorAction Stop
                    $removed++
                    $bytes += $length
                }
                catch { $skipped++ }
            }
            Write-Log 'Prefetch cleared (optional; this is not a guaranteed speed-up).' 'Warn'
        }
    }

    # --- Recycle Bin --------------------------------------------------------
    Set-FmkStatus 'Cleaning: Recycle Bin'
    try {
        Clear-RecycleBin -Force -ErrorAction Stop
        Write-Log 'Recycle Bin emptied. Windows does not report its size, so it is not added to the reclaimed total.' 'Info'
    }
    catch {
        # An empty bin throws; that is not a failure worth surfacing as one.
        Write-Log "Recycle Bin: nothing to remove or unavailable ($($_.Exception.Message))." 'Muted'
    }

    # --- Delivery Optimization ---------------------------------------------
    Set-FmkStatus 'Cleaning: Delivery Optimization cache'
    try {
        if (Get-Command Delete-DeliveryOptimizationCache -ErrorAction SilentlyContinue) {
            Delete-DeliveryOptimizationCache -Force -ErrorAction Stop
            Write-Log 'Delivery Optimization cache cleared through its supported cmdlet.' 'Info'
        }
        else {
            Write-Log 'Delivery Optimization cmdlet not available on this build; skipped.' 'Muted'
        }
    }
    catch {
        $errors++
        Write-Log "Delivery Optimization cache: $($_.Exception.Message)" 'Warn'
    }

    # --- DNS resolver cache -------------------------------------------------
    # Network maintenance, deliberately not counted as disk space.
    Set-FmkStatus 'Flushing DNS resolver cache'
    try {
        Clear-DnsClientCache -ErrorAction Stop
        Write-Log 'DNS resolver cache flushed.' 'Info'
    }
    catch {
        $errors++
        Write-Log "DNS cache flush failed: $($_.Exception.Message)" 'Warn'
    }

    $sw.Stop()
    $reclaimed = if ($bytes -gt 0) { Format-FmkBytes ([double]$bytes) } else { '0 B' }
    $summary = "$removed file(s) removed, $reclaimed reclaimed, $skipped skipped, $errors error(s), $([int]$sw.Elapsed.TotalSeconds)s"
    if ($errors -gt 0) {
        Write-Log "Cleanup finished with warnings: $summary" 'Warn'
    }
    else {
        Write-Log "Cleanup finished: $summary" 'Success'
    }
    Set-FmkStatus "Cleanup finished: $reclaimed reclaimed"
    try { $Script:ModuleExecutionContext['PreviousState'] = $summary } catch { }
}

$Modules["SystemRepair"] = {
    # DISM first, then SFC: Microsoft's supported order. RestoreHealth repairs
    # the component store SFC checks against, so running SFC first can surface
    # corruption DISM would have fixed.
    $mode = [string]$global:sync['Selection_SystemRepair']
    if (-not $mode) { $mode = 'Full' }

    $steps = switch ($mode) {
        'Quick' { @(@{ Label = 'DISM health check'; File = 'DISM.exe'; Args = @('/Online', '/Cleanup-Image', '/CheckHealth') }) }
        'SFC' { @(@{ Label = 'SFC integrity scan'; File = 'sfc.exe'; Args = @('/scannow') }) }
        'DISM' { @(@{ Label = 'DISM component-store repair'; File = 'DISM.exe'; Args = @('/Online', '/Cleanup-Image', '/RestoreHealth') }) }
        default {
            @(
                @{ Label = 'DISM component-store repair'; File = 'DISM.exe'; Args = @('/Online', '/Cleanup-Image', '/RestoreHealth') }
                @{ Label = 'SFC integrity scan'; File = 'sfc.exe'; Args = @('/scannow') }
            )
        }
    }

    $sw = [System.Diagnostics.Stopwatch]::StartNew()
    $failures = @()
    $index = 0
    foreach ($step in $steps) {
        $index++
        if (Test-FmkTaskCancellationRequested) {
            throw [System.OperationCanceledException]::new('Task canceled by user.')
        }

        Set-FmkStatus "Step $index/$($steps.Count): $($step.Label)"
        Write-Log "=== Step $index/$($steps.Count): $($step.Label) (elapsed $([int]$sw.Elapsed.TotalSeconds)s) ===" 'Info'

        $result = $null
        try {
            # -AllowFailure: the exit code is reported verbatim below instead of
            # being turned into a generic thrown message. DISM uses meaningful
            # non-zero codes and SFC can exit 0 after finding or fixing files.
            $result = Invoke-ExternalCommand -FilePath $step.File -Arguments $step.Args -AllowFailure
        }
        catch [System.OperationCanceledException] {
            Write-Log "Cancelled during $($step.Label). No further steps will start." 'Warn'
            throw
        }
        catch {
            $failures += "$($step.Label): $($_.Exception.Message)"
            Write-Log "$($step.Label) could not run: $($_.Exception.Message)" 'Error'
            continue
        }

        $code = if ($result) { [int]$result.ExitCode } else { -1 }
        if ($code -eq 0) {
            Write-Log "$($step.Label) finished with exit code 0 (elapsed $([int]$sw.Elapsed.TotalSeconds)s)." 'Success'
        }
        else {
            $failures += "$($step.Label) exit code $code"
            Write-Log "$($step.Label) finished with exit code $code. Windows reports this code as a problem; review the output above." 'Warn'
        }
    }

    $sw.Stop()
    if ($failures.Count -gt 0) {
        $summary = "Repair completed with problems: " + ($failures -join '; ')
        Write-Log $summary 'Warn'
        Set-FmkStatus 'Repair finished with warnings'
        try { $Script:ModuleExecutionContext['PreviousState'] = $summary } catch { }
        throw $summary
    }

    $summary = "Repair completed in $([int]$sw.Elapsed.TotalSeconds)s; all requested steps exited 0."
    Write-Log $summary 'Success'
    Set-FmkStatus $summary
    try { $Script:ModuleExecutionContext['PreviousState'] = $summary } catch { }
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
    # Full hardware and Windows report via the shared collection service.
    # Sensitive identifiers stay withheld. Desktop path is the long-standing
    # behavior: Run generates the file and opens it, nothing renders on screen.
    Write-Log "Collecting full system report..." "Info"
    $report = Get-FmkSystemReportData
    $text = Format-FmkSysTextReport -Report $report -IncludeSensitive:$false -ForExport:$true
    $f = "$env:USERPROFILE\Desktop\SysReport.txt"
    Write-FmkSysReportFile -Path $f -Text $text
    Write-Log "System report saved (sensitive identifiers withheld): $f" "Success"
    Invoke-Item $f
}
