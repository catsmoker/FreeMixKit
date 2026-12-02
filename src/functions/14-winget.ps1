# ==============================================================================
# WINGET: CLIENT, SOURCE, DISCOVERY AND UPDATES
# ==============================================================================
# One place that knows how to talk to winget, so the module bodies stay about
# the user's task instead of argument strings.
#
# The commands here come from the documented surface only:
#   winget --version                                     client version
#   winget source update                                 refresh the index
#   winget list --upgrade-available --include-unknown     discovery
#   winget upgrade --id <id> --exact --source winget      one package
#   winget upgrade --all                                  everything
#
# `winget upgrade` with no target is NOT a listing command: without a TTY it
# answers "Multiple installed packages found matching input criteria" and exits
# 0x8A150016. `list` also rejects --accept-package-agreements, which is only
# valid on install/upgrade. Both were in the old code and produced the reported
# failures; the argument sets below are the documented ones.

# Documented in microsoft/winget-cli/doc/windows/package-manager/winget/returnCodes.md
$script:FmkWingetExitText = @{
    0            = 'Success'
    -1978335230  = 'Invalid command line arguments'                 # 0x8A150002
    -1978335217  = 'Package source data is missing; try refreshing the source' # 0x8A15000F
    -1978335215  = 'Installer hash mismatch'                        # 0x8A150011
    -1978335212  = 'No installed package found matching the criteria' # 0x8A150014
    -1978335210  = 'Multiple installed packages matched; refine the selection' # 0x8A150016
    -1978335189  = 'No applicable update found'                     # 0x8A15002B
    -1978335186  = 'Download size did not match the server content' # 0x8A15002E
}

function Get-FmkWingetExitText {
    <# Human text for a winget exit code; unknown codes are reported verbatim. #>
    param([int]$Code)
    $text = $script:FmkWingetExitText[$Code]
    if ($text) { return "$text (exit $Code)" }
    return "winget exited with code $Code"
}

function Invoke-FmkCapture {
    <#
        Runs a console tool and returns its text and exit code WITHOUT writing
        the whole output to the log. Invoke-ExternalCommand streams to the panel
        (right for installs), but discovery needs the raw table to parse it.
        Cancellation kills the process tree exactly like the streaming path.
    #>
    param(
        [Parameter(Mandatory)][string]$FilePath,
        [string[]]$Arguments = @(),
        [int]$TimeoutSeconds = 300
    )

    if (Test-FmkTaskCancellationRequested) {
        throw [System.OperationCanceledException]::new('Task canceled by user.')
    }

    $psi = New-Object System.Diagnostics.ProcessStartInfo
    $psi.FileName = $FilePath
    $psi.Arguments = ConvertTo-FmkArgumentLine -Arguments $Arguments
    $psi.UseShellExecute = $false
    $psi.CreateNoWindow = $true
    $psi.RedirectStandardOutput = $true
    $psi.RedirectStandardError = $true
    # winget emits UTF-8 on a redirected pipe; without this, non-ASCII package
    # names arrive as replacement characters.
    $psi.StandardOutputEncoding = New-Object System.Text.UTF8Encoding($false)
    $psi.StandardErrorEncoding = New-Object System.Text.UTF8Encoding($false)

    $proc = $null
    try { $proc = [System.Diagnostics.Process]::Start($psi) }
    catch {
        $friendly = Get-FmkFriendlyError $_
        throw [System.InvalidOperationException]::new("Could not start '$FilePath': $($friendly.Summary)")
    }

    $outTask = $proc.StandardOutput.ReadToEndAsync()
    $errTask = $proc.StandardError.ReadToEndAsync()
    $deadline = (Get-Date).AddSeconds($TimeoutSeconds)
    try {
        while (-not $proc.HasExited) {
            if (Test-FmkTaskCancellationRequested) {
                try { Stop-FmkProcessTree -Process $proc } catch { }
                throw [System.OperationCanceledException]::new('Task canceled by user.')
            }
            if ((Get-Date) -gt $deadline) {
                try { Stop-FmkProcessTree -Process $proc } catch { }
                throw [System.TimeoutException]::new("'$FilePath' did not finish within $TimeoutSeconds seconds.")
            }
            Start-Sleep -Milliseconds 120
        }
        $stdout = ''
        $stderr = ''
        try { $stdout = $outTask.GetAwaiter().GetResult() } catch { }
        try { $stderr = $errTask.GetAwaiter().GetResult() } catch { }
        $code = 0
        try { $code = [int]$proc.ExitCode } catch { $code = 0 }
        return [pscustomobject]@{
            ExitCode = $code
            StdOut   = [string]$stdout
            StdErr   = [string]$stderr
            Lines    = @(([string]$stdout) -split "`r?`n")
        }
    }
    finally {
        try { $proc.Dispose() } catch { }
    }
}

function Get-FmkWingetInfo {
    <#
        Availability and client version, cached per session. Separate from
        update discovery on purpose: a missing or outdated client must not look
        like "your applications cannot be updated".
    #>
    param([switch]$Refresh)

    $cached = Get-FmkGlobal -Name 'FmkWingetInfo'
    if (-not $Refresh -and $cached) { return $cached }

    $command = Get-Command winget -ErrorAction SilentlyContinue
    $info = [pscustomobject]@{
        Available = [bool]$command
        Path      = if ($command) { $command.Source } else { '' }
        Version   = ''
        VersionOk = $false
        Error     = ''
    }

    if ($info.Available) {
        try {
            $res = Invoke-FmkCapture -FilePath 'winget.exe' -Arguments @('--version') -TimeoutSeconds 30
            $first = @($res.Lines | Where-Object { $_.Trim() } | Select-Object -First 1)
            if ($res.ExitCode -eq 0 -and $first) {
                $info.Version = ([string]$first).Trim()
                $info.VersionOk = $true
            }
            else {
                $info.Error = Get-FmkWingetExitText $res.ExitCode
            }
        }
        catch {
            $info.Error = (Get-FmkFriendlyError $_).Summary
        }
    }

    Set-FmkGlobal -Name 'FmkWingetInfo' -Value $info
    return $info
}

function ConvertFrom-FmkWingetTable {
    <#
        Parses a winget list/upgrade table by column position.

        The separator under the header is one continuous run of dashes, so the
        boundaries come from the header row itself: its tokens start each
        column. That also keeps this working on a localised winget, where the
        words differ but the five-column layout does not.
    #>
    param([string[]]$Lines)

    $rows = @()
    $headerIndex = -1
    for ($i = 0; $i -lt $Lines.Count; $i++) {
        if ($Lines[$i] -match '^\s*-{10,}\s*$') { $headerIndex = $i - 1; break }
    }
    if ($headerIndex -lt 0) { return $rows }

    $header = $Lines[$headerIndex]
    $starts = @([regex]::Matches($header, '\S+') | ForEach-Object { $_.Index })
    if ($starts.Count -lt 2) { return $rows }

    # The table is Name, Id, Version, [Available], Source. `list` for a package
    # that is already current has no Available column at all -- four columns, not
    # five -- so the shape of the header decides what each cell means. That is
    # structural, and unlike matching the header words it survives a localised
    # winget.
    $columns = switch ($starts.Count) {
        2 { @('Name', 'Id') }
        3 { @('Name', 'Id', 'Version') }
        4 { @('Name', 'Id', 'Version', 'Source') }
        default { @('Name', 'Id', 'Version', 'Available', 'Source') }
    }

    for ($i = $headerIndex + 2; $i -lt $Lines.Count; $i++) {
        $line = $Lines[$i]
        if (-not $line -or -not $line.Trim()) { break }
        # winget prints notes (pinned, unknown version) as plain sentences.
        if ($line -match '^(Name|No installed|No package|The following|\s*$)') { continue }

        $cells = @()
        for ($c = 0; $c -lt $starts.Count; $c++) {
            $start = $starts[$c]
            if ($start -ge $line.Length) { $cells += ''; continue }
            $end = if ($c + 1 -lt $starts.Count) { [Math]::Min($starts[$c + 1], $line.Length) } else { $line.Length }
            $width = $end - $start
            if ($width -lt 0) { $width = 0 }
            $cells += ([string]$line.Substring($start, $width)).Trim()
        }
        if (-not $cells[0]) { continue }

        $row = [ordered]@{ Name = ''; Id = ''; Version = ''; Available = ''; Source = ''; Raw = [string]$line }
        for ($c = 0; $c -lt $columns.Count -and $c -lt $cells.Count; $c++) {
            $row[$columns[$c]] = [string]$cells[$c]
        }
        $rows += [pscustomobject]$row
    }
    return $rows
}

function Get-FmkWingetUpdates {
    <#
        Discovery only. Uses `list --upgrade-available`, which reports what is
        upgradable without changing anything, and --include-unknown for packages
        whose installed version winget could not determine.
    #>
    param([switch]$Refresh)

    $info = Get-FmkWingetInfo
    if (-not $info.Available) {
        return [pscustomobject]@{ Ok = $false; ExitCode = 0; Updates = @(); Message = 'WinGet is not installed.' }
    }

    $cache = Get-FmkGlobal -Name 'FmkWingetUpdateCache'
    if (-not $Refresh -and $cache) {
        if (((Get-Date) - $cache.Checked).TotalSeconds -lt 60) { return $cache.Result }
    }

    $result = $null
    try {
        $res = Invoke-FmkCapture -FilePath 'winget.exe' -Arguments @(
            'list', '--upgrade-available', '--include-unknown',
            '--accept-source-agreements', '--disable-interactivity'
        ) -TimeoutSeconds 240

        $updates = @()
        $message = ''
        $ok = $false
        switch ($res.ExitCode) {
            0 {
                $updates = @(ConvertFrom-FmkWingetTable -Lines $res.Lines |
                    Where-Object { $_.Id -and $_.Available -and $_.Available -ne $_.Version })
                $ok = $true
            }
            # Documented "nothing to report" codes are not failures.
            -1978335212 { $ok = $true; $message = 'No installed package matched the upgrade query.' }
            -1978335189 { $ok = $true; $message = 'No applicable updates.' }
            default {
                $message = Get-FmkWingetExitText $res.ExitCode
                # winget writes the reason on stderr for some failures.
                $detail = @($res.Lines | Where-Object { $_.Trim() } | Select-Object -First 1)
                if ($detail) { $message = "$message. $detail" }
            }
        }

        $result = [pscustomobject]@{
            Ok       = $ok
            ExitCode = [int]$res.ExitCode
            Updates  = $updates
            Message  = $message
        }
    }
    catch {
        $friendly = Get-FmkFriendlyError $_
        return [pscustomobject]@{ Ok = $false; ExitCode = -1; Updates = @(); Message = $friendly.Summary }
    }

    Set-FmkGlobal -Name 'FmkWingetUpdateCache' -Value @{ Checked = Get-Date; Result = $result }
    return $result
}

function Get-FmkWingetPinnedIds {
    <# Pinned packages are excluded from --all; knowing them explains a skip. #>
    try {
        $res = Invoke-FmkCapture -FilePath 'winget.exe' -Arguments @('pin', 'list', '--accept-source-agreements') -TimeoutSeconds 60
        if ($res.ExitCode -ne 0) { return @() }
        return @(ConvertFrom-FmkWingetTable -Lines $res.Lines | ForEach-Object { $_.Id } | Where-Object { $_ })
    }
    catch { return @() }
}

function Get-FmkWingetClientStatus {
    <#
        The WinGet client itself is package Microsoft.AppInstaller. Detection is
        read-only: a client update is reported, never forced from inside another
        task.
    #>
    $status = [pscustomobject]@{
        PackageId    = 'Microsoft.AppInstaller'
        Installed    = ''
        Available    = ''
        UpdateReady  = $false
        Checked      = $false
        Message      = ''
    }

    try {
        $res = Invoke-FmkCapture -FilePath 'winget.exe' -Arguments @(
            'list', '--id', 'Microsoft.AppInstaller', '--exact',
            '--accept-source-agreements', '--disable-interactivity'
        ) -TimeoutSeconds 90

        if ($res.ExitCode -eq 0) {
            $row = @(ConvertFrom-FmkWingetTable -Lines $res.Lines | Where-Object { $_.Id -eq 'Microsoft.AppInstaller' }) | Select-Object -First 1
            if ($row) {
                $status.Installed = [string]$row.Version
                $status.Available = [string]$row.Available
                $status.UpdateReady = [bool]($row.Available -and $row.Available -ne $row.Version)
                $status.Checked = $true
            }
        }
        elseif ($res.ExitCode -ne -1978335212 -and $res.ExitCode -ne -1978335189) {
            $status.Message = Get-FmkWingetExitText $res.ExitCode
        }
    }
    catch {
        $status.Message = (Get-FmkFriendlyError $_).Summary
    }
    return $status
}

function Update-FmkWingetPackage {
    <#
        One package, by exact id and explicit source, so "Git" cannot match the
        wrong thing. Returns the exit code; callers decide how to report it.
    #>
    param(
        [Parameter(Mandatory)][string]$Id,
        [string]$Source = 'winget'
    )

    if (Test-FmkTaskCancellationRequested) {
        throw [System.OperationCanceledException]::new('Task canceled by user.')
    }

    $arguments = @(
        'upgrade', '--id', $Id, '--exact',
        '--accept-source-agreements', '--accept-package-agreements', '--disable-interactivity'
    )
    if ($Source) { $arguments += @('--source', $Source) }

    $res = Invoke-ExternalCommand -FilePath 'winget.exe' -Arguments $arguments -AllowFailure
    return [int]$res.ExitCode
}

function Update-FmkWingetAll {
    <# Every applicable update. Pinned packages stay pinned (winget handles that). #>
    if (Test-FmkTaskCancellationRequested) {
        throw [System.OperationCanceledException]::new('Task canceled by user.')
    }
    $res = Invoke-ExternalCommand -FilePath 'winget.exe' -Arguments @(
        'upgrade', '--all', '--include-unknown',
        '--accept-source-agreements', '--accept-package-agreements', '--disable-interactivity'
    ) -AllowFailure
    return [int]$res.ExitCode
}
