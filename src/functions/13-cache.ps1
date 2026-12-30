# ==============================================================================
# APPLICATION CACHE
# ==============================================================================
# FreeMixKit owns three locations inside its ephemeral workspace under %TEMP%
# (see the setup block in src/w.template.ps1):
#
#   temp/       scratch copies, generated helper scripts (Run-SpotX.ps1 and
#               friends), the runspace bootstrap copy and the materialized icon
#   downloads/  installers, archives and portable tools fetched by modules
#               (Vesktop setup, KVRT, CRU, GenP builds, ...)
#   logs/       session log and exported results
#
# "Cache" means temp/, downloads/ and logos/: everything there is either
# reproducible from its source or re-downloaded on demand. logs/ is
# deliberately NOT cache while the session runs; the whole workspace is
# removed on exit anyway.
#
# Safety rules enforced below, not just promised:
#   * only files that resolve inside temp/ or downloads/ are ever touched;
#   * no directory is deleted recursively -- only individual files, and only
#     empty subdirectories are pruned afterwards;
#   * reparse points (junctions/symlinks) are never followed or deleted, so a
#     redirected folder cannot lead the cleanup outside the cache;
#   * a file that cannot be opened for deletion is reported, not forced;
#   * the script copy this session is running from is protected, so an
#     irm | iex launch cannot delete its own bootstrap;
#   * clearing is refused while a task is running, because an installer may be
#     executing from downloads/.
#
# Nothing here touches the Windows TEMP directory itself or any path outside
# the managed workspace root.

function Get-FmkCacheRoots {
    <# The cache directories that actually exist, fully resolved. #>
    $roots = @()
    if (-not $DataRoot) { return $roots }
    $rootFull = $null
    try { $rootFull = (Get-Item -LiteralPath $DataRoot -Force -ErrorAction Stop).FullName } catch { return $roots }

    foreach ($candidate in @($DataTemp, $DataDownloads, (Get-FmkLogoCacheDir))) {
        if (-not $candidate) { continue }
        try {
            if (-not (Test-Path -LiteralPath $candidate)) { continue }
            $full = (Get-Item -LiteralPath $candidate -Force -ErrorAction Stop).FullName
            # Defence in depth: the path must still live under the state root
            # after resolution.
            if ($full.StartsWith($rootFull, [StringComparison]::OrdinalIgnoreCase)) { $roots += $full }
        }
        catch { }
    }
    return $roots
}

function Test-FmkPathInside {
    <# True when $Path resolves inside $Root (prefix match on a separator boundary). #>
    param([Parameter(Mandatory)][string]$Path, [Parameter(Mandatory)][string]$Root)

    $full = [System.IO.Path]::GetFullPath($Path)
    $rootFull = [System.IO.Path]::GetFullPath($Root)
    if (-not $rootFull.EndsWith([System.IO.Path]::DirectorySeparatorChar)) {
        $rootFull += [System.IO.Path]::DirectorySeparatorChar
    }
    return $full.StartsWith($rootFull, [StringComparison]::OrdinalIgnoreCase)
}

function Get-FmkProtectedCachePaths {
    <#
        Files the running session must keep: the script being executed and the
        runspace bootstrap copy if this process is using one.
    #>
    $protected = New-Object System.Collections.ArrayList
    try { if ($PSCommandPath) { [void]$protected.Add([System.IO.Path]::GetFullPath($PSCommandPath)) } } catch { }
    try {
        $inUse = Get-Variable -Name 'FmkLibraryInUsePath' -Scope Global -ValueOnly -ErrorAction SilentlyContinue
        if ($inUse) { [void]$protected.Add([System.IO.Path]::GetFullPath([string]$inUse)) }
    }
    catch { }
    return $protected
}

function Get-FmkCacheInfo {
    <#
        Inventories the cache. Reads only: file sizes, no writes, no locking
        beyond the directory enumeration itself. Reparse points are skipped so a
        redirected folder is never counted or followed.
    #>
    $files = New-Object System.Collections.ArrayList
    $roots = @(Get-FmkCacheRoots)
    $total = [int64]0

    foreach ($root in $roots) {
        $stack = New-Object System.Collections.Stack
        $stack.Push($root)
        while ($stack.Count -gt 0) {
            $dir = $stack.Pop()
            try { $entries = @(Get-ChildItem -LiteralPath $dir -Force -ErrorAction Stop) }
            catch { continue }
            foreach ($entry in $entries) {
                try {
                    if ($entry.Attributes -band [System.IO.FileAttributes]::ReparsePoint) { continue }
                    if ($entry.PSIsContainer) { $stack.Push($entry.FullName); continue }
                    [void]$files.Add($entry.FullName)
                    $total += [int64]$entry.Length
                }
                catch { }
            }
        }
    }

    return [pscustomobject]@{
        Files   = $files.Count
        Bytes   = $total
        Display = (Format-FmkBytes -Bytes $total)
        Roots   = $roots
        Paths   = @($files)
    }
}

function Get-FmkCacheSummary {
    <#
        One-line cache description for the About card. A missing or unreadable
        cache reads as empty rather than throwing during card construction.
    #>
    try {
        $info = Get-FmkCacheInfo
        if ($info.Files -eq 0) { return 'Cache is empty.' }
        $noun = if ($info.Files -eq 1) { 'file' } else { 'files' }
        return ('Currently {0} in {1} cached {2}.' -f $info.Display, $info.Files, $noun)
    }
    catch {
        return 'Cache size unavailable.'
    }
}

function Clear-FmkCache {
    <#
        Deletes the cache, file by file, and reports exactly what happened.
        Never throws for an individual file: a locked or protected file is
        collected under Skipped with its reason, so the UI can report the truth
        instead of claiming success.
    #>
    param([switch]$DryRun)

    $result = [pscustomobject]@{
        FilesDeleted    = 0
        BytesReclaimed  = [int64]0
        Skipped         = New-Object System.Collections.ArrayList
        Errors          = New-Object System.Collections.ArrayList
        BlockedByTask   = $false
        Display         = '0 B'
        Roots           = @()
    }

    # Refuse while another task is running: a module may be executing a binary
    # from downloads/ right now, and pulling it out from under that process is
    # not a cleanup, it is a crash. The Clear Cache module itself runs with
    # $sync.Busy set by the dispatcher (BusyLabel carries its own label), so
    # that one active task is allowed through; anything else still blocks.
    $sync = $null
    if ($global:sync) { $sync = $global:sync }
    if ($sync) {
        $busy = $false
        try { $busy = [bool]$sync.Busy -or [bool]$sync.QueueRunning } catch { $busy = $false }
        if ($busy) {
            $ownTask = $false
            try {
                $ownLabel = [string](Get-ModuleMetaValue -ActionKey 'ClearCache' -Name 'Label' -DefaultValue '')
                $busyLabel = [string]$sync.BusyLabel
                if (-not [bool]$sync.QueueRunning -and $ownLabel -and $busyLabel -eq $ownLabel) {
                    $ownTask = $true
                }
            }
            catch { $ownTask = $false }
            if (-not $ownTask) {
                $result.BlockedByTask = $true
                [void]$result.Skipped.Add('A task is running; cache clearing was skipped so running files are not removed.')
                return $result
            }
        }
    }

    $roots = @(Get-FmkCacheRoots)
    $result.Roots = $roots
    $protected = @(Get-FmkProtectedCachePaths)

    foreach ($root in $roots) {
        $stack = New-Object System.Collections.Stack
        $stack.Push($root)
        while ($stack.Count -gt 0) {
            $dir = $stack.Pop()
            try { $entries = @(Get-ChildItem -LiteralPath $dir -Force -ErrorAction Stop) }
            catch {
                [void]$result.Errors.Add("Could not list ${dir}: $($_.Exception.Message)")
                continue
            }
            foreach ($entry in $entries) {
                $path = $entry.FullName
                try {
                    if ($entry.Attributes -band [System.IO.FileAttributes]::ReparsePoint) {
                        [void]$result.Skipped.Add("$path (link, not followed)")
                        continue
                    }
                    if ($entry.PSIsContainer) { $stack.Push($path); continue }

                    if (-not (Test-FmkPathInside -Path $path -Root $root)) {
                        [void]$result.Skipped.Add("$path (outside the cache)")
                        continue
                    }
                    if ($protected -contains [System.IO.Path]::GetFullPath($path)) {
                        [void]$result.Skipped.Add("$path (in use by the running session)")
                        continue
                    }
                    if (-not $DryRun) {
                        Remove-Item -LiteralPath $path -Force -ErrorAction Stop
                    }
                    $result.FilesDeleted++
                    $result.BytesReclaimed += [int64]$entry.Length
                }
                catch {
                    [void]$result.Skipped.Add("$path (locked or inaccessible: $($_.Exception.Message))")
                }
            }
        }
    }

    # Tidy up empty subdirectories, deepest first. Only inside the validated
    # roots, only when empty, and never a reparse point.
    if (-not $DryRun) {
        foreach ($root in $roots) {
            try {
                $dirs = @(Get-ChildItem -LiteralPath $root -Directory -Recurse -Force -ErrorAction SilentlyContinue |
                        Sort-Object -Property { $_.FullName.Length } -Descending)
                foreach ($dir in $dirs) {
                    if ($dir.Attributes -band [System.IO.FileAttributes]::ReparsePoint) { continue }
                    if (-not (Test-FmkPathInside -Path $dir.FullName -Root $root)) { continue }
                    if (@(Get-ChildItem -LiteralPath $dir.FullName -Force -ErrorAction SilentlyContinue).Count -eq 0) {
                        Remove-Item -LiteralPath $dir.FullName -Force -ErrorAction SilentlyContinue
                    }
                }
            }
            catch { }
        }
    }

    $result.Display = Format-FmkBytes -Bytes $result.BytesReclaimed
    return $result
}
