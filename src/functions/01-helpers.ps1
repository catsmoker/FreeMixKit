# ==============================================================================
# CORE HELPERS
# ==============================================================================

# Write-Log  lives in 03-ui-log.ps1, Confirm-Action in 05-dialogs.ps1.
# Both are UI-aware and are defined later in the build so they win over any
# earlier definition. Everything below is UI-agnostic.

function Ensure-WingetInstalled {
    if (-not (Get-Command winget -ErrorAction SilentlyContinue)) {
        Write-Log "Winget not found. Installing Winget..." "Warn"
        $bundlePath = Join-Path $DataTemp "winget.msixbundle"
        Invoke-WebRequest -Uri "https://aka.ms/getwinget" -OutFile $bundlePath
        Add-AppxPackage -Path $bundlePath
    }

    # Refreshing the source list is one network call, so it happens at most
    # once per session (or when the caller asks). Upgrading the WinGet client
    # itself is a separate, explicit action: doing it here made every winget
    # task slower and made a client update failure look like a task failure.
    # StrictMode 1.0: reading a never-set global throws, so probe first.
    $refreshedThisProcess = $false
    if (Test-Path variable:global:FmkWingetSourceRefreshedFor) {
        $refreshedThisProcess = ([string]$global:FmkWingetSourceRefreshedFor -eq [string]$PID)
    }
    if (-not $refreshedThisProcess) {
        try {
            Write-Log "Refreshing winget source index..." "Info"
            $refresh = Invoke-ExternalCommand -FilePath 'winget.exe' -Arguments @('source', 'update', '--disable-interactivity') -AllowFailure
            if ($refresh -and [int]$refresh.ExitCode -ne 0) {
                Write-Log "Winget source refresh exited $($refresh.ExitCode); continuing with the local index." "Warn"
            }
        }
        catch {
            Write-Log ("Winget source refresh failed: " + (Get-FmkFriendlyError $_).Summary) "Warn"
        }
        $global:FmkWingetSourceRefreshedFor = $PID
    }
}

function Test-WingetPackageInstalled([string]$Id) {
    Ensure-WingetInstalled
    $listOutput = winget list --id $Id --exact --source winget --accept-source-agreements 2>$null | Out-String
    return $listOutput -match [regex]::Escape($Id)
}

function Install-WingetPackage([string]$Id) {
    if (Test-WingetPackageInstalled -Id $Id) {
        Write-Log "Already installed: $Id"
        return
    }

    Write-Log "Installing package: $Id"
    Invoke-ExternalCommand -FilePath "winget.exe" -Arguments @(
        "install", "--id", $Id, "--exact", "-s", "winget",
        "--accept-package-agreements", "--accept-source-agreements", "--disable-interactivity"
    ) | Out-Null
}

function Get-InstalledExecutablePath {
    param(
        [Parameter(Mandatory = $true)][string[]]$ExecutableNames,
        [Parameter()][string[]]$CandidatePaths = @()
    )

    foreach ($path in $CandidatePaths | Where-Object { $_ }) {
        if (Test-Path $path) { return $path }
    }

    foreach ($name in $ExecutableNames | Where-Object { $_ }) {
        $command = Get-Command $name -ErrorAction SilentlyContinue
        if ($command -and $command.Source -and (Test-Path $command.Source)) {
            return $command.Source
        }
    }

    $searchRoots = @()
    if ($env:LOCALAPPDATA) {
        $searchRoots += Join-Path $env:LOCALAPPDATA "Microsoft\WinGet\Packages"
        $searchRoots += Join-Path $env:LOCALAPPDATA "Programs"
    }
    if ($env:ProgramFiles) {
        $searchRoots += Join-Path $env:ProgramFiles "WinGet\Packages"
        $searchRoots += $env:ProgramFiles
    }
    if (${env:ProgramFiles(x86)}) {
        $searchRoots += ${env:ProgramFiles(x86)}
    }
    $searchRoots = $searchRoots | Where-Object { $_ -and (Test-Path $_) } | Select-Object -Unique

    foreach ($root in $searchRoots) {
        foreach ($name in $ExecutableNames | Where-Object { $_ }) {
            $match = Get-ChildItem -Path $root -Filter $name -File -Recurse -ErrorAction SilentlyContinue |
                Select-Object -First 1
            if ($match) { return $match.FullName }
        }
    }

    return $null
}

function Install-And-LaunchWingetPackage {
    param(
        [Parameter(Mandatory = $true)][string]$Id,
        [Parameter(Mandatory = $true)][string[]]$ExecutableNames,
        [Parameter()][string[]]$CandidatePaths = @()
    )

    Install-WingetPackage -Id $Id

    $exePath = Get-InstalledExecutablePath -ExecutableNames $ExecutableNames -CandidatePaths $CandidatePaths
    if (-not $exePath) {
        throw "Installed package '$Id', but could not locate executable: $($ExecutableNames -join ', ')"
    }

    Write-Log "Launching $exePath" "Info"
    Start-Process -FilePath $exePath
}

function Get-FmkGlobal {
    <#
        StrictMode 1.0 throws when reading a variable that was never set, so
        cached session state is read through here rather than in each caller.
        Returns $Default when the global is absent.
    #>
    param([Parameter(Mandatory)][string]$Name, $Default = $null)
    if (-not (Test-Path -LiteralPath "variable:global:$Name")) { return $Default }
    $value = Get-Variable -Name $Name -Scope Global -ValueOnly -ErrorAction SilentlyContinue
    if ($null -eq $value) { return $Default }
    return $value
}

function Set-FmkGlobal {
    param([Parameter(Mandatory)][string]$Name, $Value)
    Set-Variable -Name $Name -Scope Global -Value $Value
}

function Test-FmkTaskCancellationRequested {
    return [bool]($global:sync -and $global:sync.CancelRequested)
}

function Stop-FmkProcessTree {
    param([Parameter(Mandatory)][System.Diagnostics.Process]$Process)

    $Process.Refresh()
    if ($Process.HasExited) { return }

    $taskkillPath = Join-Path $env:SystemRoot 'System32\taskkill.exe'
    if (Test-Path -LiteralPath $taskkillPath) {
        $stopper = Start-Process -FilePath $taskkillPath -ArgumentList @(
            '/PID', [string]$Process.Id, '/T', '/F'
        ) -PassThru -WindowStyle Hidden
        if (-not $stopper.WaitForExit(10000)) {
            try { $stopper.Kill() } catch { }
            throw "Timed out stopping process tree for PID $($Process.Id)."
        }
    }

    $Process.Refresh()
    if (-not $Process.HasExited) {
        $Process.Kill()
    }
    if (-not $Process.WaitForExit(5000)) {
        throw "Process PID $($Process.Id) did not stop after cancellation."
    }
}

function Invoke-FmkWaitForProcess {
    param(
        [Parameter(Mandatory)][string]$FilePath,
        [Parameter()][string[]]$ArgumentList = @(),
        [Parameter()][switch]$NoNewWindow
    )

    if (Test-FmkTaskCancellationRequested) {
        throw [System.OperationCanceledException]::new('Task canceled by user.')
    }

    $startParams = @{
        FilePath = $FilePath
        PassThru = $true
    }
    # Start-Process rejects an empty -ArgumentList, so leave the key out entirely
    # when the caller passes none. Most callers launch a bare .exe.
    if ($ArgumentList -and $ArgumentList.Count -gt 0) {
        $startParams.ArgumentList = $ArgumentList
    }
    if ($NoNewWindow) { $startParams.NoNewWindow = $true }
    $proc = Start-Process @startParams
    try {
        while (-not $proc.WaitForExit(200)) {
            if (Test-FmkTaskCancellationRequested) {
                Stop-FmkProcessTree -Process $proc
                throw [System.OperationCanceledException]::new('Task canceled by user.')
            }
        }
        if (Test-FmkTaskCancellationRequested) {
            throw [System.OperationCanceledException]::new('Task canceled by user.')
        }
        return $proc.ExitCode
    }
    finally {
        $proc.Dispose()
    }
}

function Get-FmkNetworkStatus {
    <#
        One network probe, cached briefly, that says WHY the network is not
        usable instead of a bare false: no route at all, DNS failing, or a
        blocked HTTPS port each need a different message for the user and a
        different decision for the caller. No DNS settings are changed and no
        proxy is bypassed -- this only observes.
    #>
    param([int]$MaxAgeSeconds = 30)

    $cached = Get-FmkGlobal -Name 'FmkNetworkCache'
    if ($cached -and ((Get-Date) - $cached.Checked).TotalSeconds -lt $MaxAgeSeconds) { return $cached }

    $ping = $false
    try { $ping = [bool](Test-Connection -ComputerName '1.1.1.1' -Count 1 -Quiet -ErrorAction Stop) }
    catch { $ping = $false }

    $dns = $false
    $dnsError = ''
    try { [void][System.Net.Dns]::GetHostAddresses('www.microsoft.com'); $dns = $true }
    catch { $dnsError = $_.Exception.Message }

    $tcp = $false
    $client = $null
    try {
        $client = New-Object System.Net.Sockets.TcpClient
        $iar = $client.BeginConnect('1.1.1.1', 443, $null, $null)
        if ($iar.AsyncWaitHandle.WaitOne(2500)) {
            $client.EndConnect($iar)
            $tcp = $true
        }
    }
    catch { $tcp = $false }
    finally { if ($client) { $client.Close() } }

    $state = 'Online'
    $message = 'Network looks healthy.'
    if (-not $ping -and -not $tcp) {
        $state = 'Offline'
        $message = 'No network route: the adapter is disconnected or the connection is down.'
    }
    elseif (-not $dns) {
        $state = 'Dns'
        $message = 'Connected, but DNS lookups fail, so host names cannot be resolved.'
    }
    elseif (-not $tcp) {
        $state = 'Blocked'
        $message = 'Connected and DNS works, but HTTPS (port 443) is not reachable.'
    }

    $result = [pscustomobject]@{
        State    = $state
        Message  = $message
        Ping     = $ping
        Dns      = $dns
        Tcp443   = $tcp
        DnsError = $dnsError
        Checked  = Get-Date
    }
    Set-FmkGlobal -Name 'FmkNetworkCache' -Value $result
    return $result
}

function Test-NetworkConnectivity {
    <# True only when the network can actually reach a host: route, DNS and port 443. #>
    return ((Get-FmkNetworkStatus).State -eq 'Online')
}

function Get-FmkFriendlyError {
    <#
        Turns a PowerShell error into one line a human can act on, plus the
        technical detail for the log. This is what stops
        'Exception calling "EndInvoke" with "1" argument(s)' from reaching the
        user: invocation wrappers are peeled until the real cause is left, then
        known network and permission failures get their own wording.
    #>
    param($ErrorRecord)

    $ex = $ErrorRecord
    if ($ErrorRecord -is [System.Management.Automation.ErrorRecord]) { $ex = $ErrorRecord.Exception }
    if (-not $ex) { return [pscustomobject]@{ Kind = 'Unknown'; Summary = 'Unknown error.'; Detail = '' } }

    $detail = $ex.ToString()
    while ($ex.InnerException -and ($ex -is [System.Reflection.TargetInvocationException] -or
            $ex -is [System.Management.Automation.MethodInvocationException] -or
            $ex -is [System.AggregateException] -or
            $ex.GetType() -eq [System.Exception])) {
        $ex = $ex.InnerException
    }

    $raw = [string]$ex.Message
    # Strip the wrapper text PowerShell adds around method invocations.
    $raw = [regex]::Replace($raw, '^Exception calling "[^"]+" with "\d+" argument\(s\):\s*"?', '')
    $raw = [regex]::Replace($raw, '"\s*$', '')
    $raw = $raw.Trim()
    if (-not $raw) { $raw = 'The action failed without a message.' }

    if ($ex -is [System.OperationCanceledException] -or $raw -match 'canceled by user') {
        return [pscustomobject]@{ Kind = 'Canceled'; Summary = 'Canceled by user.'; Detail = $detail }
    }
    if ($ex -is [System.Net.WebException]) {
        $summary = switch ($ex.Status) {
            'NameResolutionFailure' { 'DNS lookup failed: the download host could not be resolved. Check the connection or try again later.' }
            'ProxyNameResolutionFailure' { 'The configured proxy could not be resolved.' }
            'ConnectFailure' { 'Could not connect to the server. The host may be blocked or offline.' }
            'Timeout' { 'The server did not answer in time. Try again, or check the connection.' }
            'TrustFailure' { 'The server certificate could not be verified.' }
            'SecureChannelFailure' { 'The secure connection could not be established (TLS).' }
            default { "The download failed ($($ex.Status)). Check the connection and try again." }
        }
        return [pscustomobject]@{ Kind = 'Network'; Summary = $summary; Detail = $detail }
    }
    if ($ex -is [System.Net.Sockets.SocketException]) {
        $summary = switch ([int]$ex.SocketErrorCode) {
            11001 { 'DNS lookup failed: the host name could not be resolved.' }
            11004 { 'DNS lookup failed: no address for that host.' }
            10060 { 'The connection timed out. The host may be blocked or offline.' }
            10061 { 'The connection was refused by the server.' }
            default { "The network connection failed ($($ex.SocketErrorCode))." }
        }
        return [pscustomobject]@{ Kind = 'Network'; Summary = $summary; Detail = $detail }
    }
    if ($ex -is [System.UnauthorizedAccessException]) {
        return [pscustomobject]@{ Kind = 'Permission'; Summary = 'Access denied. Run FreeMixKit as administrator, or close the file that is in use.'; Detail = $detail }
    }
    if ($ex -is [System.IO.IOException]) {
        return [pscustomobject]@{ Kind = 'File'; Summary = "A file was in use or could not be read: $raw"; Detail = $detail }
    }
    if ($raw.Length -gt 300) { $raw = $raw.Substring(0, 297) + '...' }
    return [pscustomobject]@{ Kind = 'Error'; Summary = $raw; Detail = $detail }
}

function Test-FmkNetworkOrThrow {
    <# Gate for modules that need the network: throws the diagnosis, not 'Failed'. #>
    $net = Get-FmkNetworkStatus
    if ($net.State -eq 'Online') { return }
    throw [System.InvalidOperationException]::new("Network unavailable: $($net.Message)")
}

function Start-FmkApplication {
    <#
        Launching something, with the cancel gate in one place. A task that has
        been cancelled must never start a process afterwards -- the old code
        checked cancellation while waiting for a process but not before
        starting one, which is how 'Launching GenP Patcher' could appear after
        'Cancel requested'.
    #>
    param(
        [Parameter(Mandatory)][string]$Target,
        [string[]]$ArgumentList = @(),
        [switch]$NoNewWindow
    )

    if (Test-FmkTaskCancellationRequested) {
        throw [System.OperationCanceledException]::new('Task canceled by user.')
    }
    if (-not $Target) { throw 'No target to start.' }

    $params = @{ FilePath = $Target; PassThru = $true }
    if ($ArgumentList -and @($ArgumentList).Count -gt 0) { $params.ArgumentList = @($ArgumentList) }
    if ($NoNewWindow) { $params.NoNewWindow = $true }

    try {
        return Start-Process @params
    }
    catch {
        $friendly = Get-FmkFriendlyError $_
        throw [System.InvalidOperationException]::new("Could not start '$Target': $($friendly.Summary)", $_.Exception)
    }
}

function Set-FmkModuleResult {
    <#
        Lets a module say what actually happened, instead of every non-throwing
        module being reported as a plain success: an app that was only launched
        is not a completed removal, and 'already up to date' is not work done.
    #>
    param(
        [Parameter(Mandatory)][ValidateSet('Success', 'Launched', 'Skipped', 'NoChanges', 'Partial')][string]$Status,
        [string]$Message = ''
    )
    if (-not $Script:ModuleExecutionContext) { $Script:ModuleExecutionContext = @{} }
    $Script:ModuleExecutionContext['ResultStatus'] = $Status
    $Script:ModuleExecutionContext['ResultMessage'] = $Message
}
function Get-WindowsBuildNumber {
    try {
        return [int](Get-ItemPropertyValue -Path "HKLM:\SOFTWARE\Microsoft\Windows NT\CurrentVersion" -Name "CurrentBuild")
    }
    catch {
        return 0
    }
}

function Test-IsWindows11 {
    if ($SysInfo.OS -match "Windows 11") {
        return $true
    }

    return (Get-WindowsBuildNumber) -ge 22000
}

function Get-SpotifyExecutablePath {
    $candidates = @(
        "$env:APPDATA\Spotify\Spotify.exe",
        "$env:LOCALAPPDATA\Microsoft\WindowsApps\Spotify.exe"
    )

    $msixRoot = Join-Path $env:LOCALAPPDATA "Microsoft\WindowsApps"
    if (Test-Path $msixRoot) {
        $msixSpotify = Get-ChildItem -Path $msixRoot -Filter "Spotify*.exe" -Recurse -ErrorAction SilentlyContinue |
            Where-Object { $_.Name -match "spotify" } |
            Select-Object -First 1
        if ($msixSpotify) { $candidates += $msixSpotify.FullName }
    }

    foreach ($p in $candidates | Select-Object -Unique) {
        if (Test-Path $p) { return $p }
    }
    return $null
}

# Lines streamed per poll tick at most: a pathological burst is paced across
# ticks instead of freezing the UI behind thousands of synchronous log writes.
$FmkStreamPollLines = 500

function ConvertTo-FmkArgumentLine {
    <#
        Joins an argv array into the one string ProcessStartInfo wants, quoting
        exactly as an argv array would: an argument containing whitespace or a
        quote is wrapped, inner quotes are escaped. Both the streaming runner and
        the capture runner use this, so the rule cannot drift between them.
    #>
    param([string[]]$Arguments = @())

    $parts = foreach ($a in @($Arguments)) {
        if ($null -eq $a -or "$a" -eq '') { continue }
        if ("$a" -match '[\s"]') { '"' + ("$a" -replace '"', '\"') + '"' }
        else { "$a" }
    }
    return (@($parts) -join ' ')
}

function Invoke-ExternalCommand {
    <#
        Runs an external tool and STREAMS its real output into the log while it
        runs -- stdout as Info, stderr as Warn -- instead of replaying it after
        exit. The console host is hidden for the life of the GUI, so without
        this the output of winget/sfc/DISM would go to a window nobody can see.

        Mechanism, and why not .NET output events: event callbacks would run on
        threadpool threads inside PowerShell scriptblocks bound to the very
        runspace that is blocked waiting -- a deadlock. Instead this thread
        polls both pipes itself with BeginRead plus a 200ms wait handle (pure
        .NET, no scriptblock callbacks, no shared locks), and each new segment
        is logged immediately, so the Output panel updates during long
        installs. Per-stream order is exact; across the two independent
        streams the order is arrival order, which the OS does not guarantee --
        and is not claimed to be reconstructable.

        Decoding is UTF-8 unless the stream proves otherwise: a BOM or a
        NUL-interleaved prefix (how UTF-16LE console output such as sfc.exe
        arrives) switches that stream to a UTF-16 decoder for the rest of the
        run. Anything undecodable degrades to replacement characters rather
        than throwing mid-stream. Carriage-return progress rewrites are split
        into segments so they cannot arrive as one enormous line. Leading
        indentation is preserved; only trailing whitespace is trimmed and empty
        segments are skipped. Success or failure comes from the exit code
        alone -- stderr text is never itself a failure.
    #>
    param(
        [Parameter(Mandatory = $true)][string]$FilePath,
        [Parameter()][string[]]$Arguments = @(),
        [Parameter()][int[]]$AllowedExitCodes = @(),
        # Long maintenance commands (DISM, SFC, winget) report useful non-zero
        # codes that the caller wants to interpret itself instead of turning
        # into a thrown exception and losing the code. Opt-in only: every
        # existing caller keeps fail-fast behaviour.
        [switch]$AllowFailure
    )

    if (Test-FmkTaskCancellationRequested) {
        throw [System.OperationCanceledException]::new('Task canceled by user.')
    }

    Write-Log "> $FilePath $($Arguments -join ' ')" "Info"

    $escapedArgs = ConvertTo-FmkArgumentLine -Arguments $Arguments

    $psi = New-Object System.Diagnostics.ProcessStartInfo
    $psi.FileName = $FilePath
    $psi.Arguments = ($escapedArgs -join ' ')
    $psi.UseShellExecute = $false
    $psi.CreateNoWindow = $true
    $psi.RedirectStandardOutput = $true
    $psi.RedirectStandardError = $true

    $proc = $null
    try {
        $proc = [System.Diagnostics.Process]::Start($psi)
    }
    catch {
        throw "Could not start '$FilePath': $($_.Exception.Message)"
    }

    # One state block per pipe. BaseStream is read directly -- never the
    # StreamReader wrappers, which would fight over the same pipe. The text
    # decoder is chosen per stream by Read-FmkStreamBytes (UTF-8 unless the
    # bytes prove UTF-16) and then kept for the whole run, so a multibyte or
    # surrogate-split character across two reads still decodes correctly.
    $streams = @(
        @{ Pipe = $proc.StandardOutput.BaseStream; Tag = 'OUT'; LogType = 'Info';
           Enc = $null; Decoder = $null; Lead = (New-Object System.Collections.Generic.List[byte]);
           Buffer = (New-Object byte[] 4096); PendingAsync = $null;
           Fragment = ''; Eof = $false },
        @{ Pipe = $proc.StandardError.BaseStream; Tag = 'ERR'; LogType = 'Warn';
           Enc = $null; Decoder = $null; Lead = (New-Object System.Collections.Generic.List[byte]);
           Buffer = (New-Object byte[] 4096); PendingAsync = $null;
           Fragment = ''; Eof = $false }
    )

    $cancelled = $false
    try {
        $openStreams = @($streams | Where-Object { -not $_.Eof })
        while ((-not $proc.HasExited) -or ($openStreams.Count -gt 0)) {
            if (-not $cancelled -and (Test-FmkTaskCancellationRequested)) {
                $cancelled = $true
                Stop-FmkProcessTree -Process $proc
            }
            foreach ($st in $streams) {
                if ($st.Eof) { continue }
                try {
                    if ($null -eq $st.PendingAsync) {
                        $st.PendingAsync = $st.Pipe.BeginRead($st.Buffer, 0, $st.Buffer.Length, $null, $null)
                    }
                    if ($st.PendingAsync.AsyncWaitHandle.WaitOne(200)) {
                        $got = $st.Pipe.EndRead($st.PendingAsync)
                        $st.PendingAsync = $null
                        if ($got -eq 0) { $st.Eof = $true; continue }
                        $text = Read-FmkStreamBytes -State $st -Buffer $st.Buffer -Count $got
                        if ($text -ne '') {
                            Write-FmkStreamText -State $st -Text $text -Final:$false
                        }
                    }
                }
                catch {
                    # A broken pipe ends that stream, not the task. The exit
                    # code below still decides success or failure.
                    $st.Eof = $true
                    $st.PendingAsync = $null
                }
            }
            $openStreams = @($streams | Where-Object { -not $_.Eof })
        }
        foreach ($st in $streams) {
            $tail = Read-FmkStreamBytes -State $st -Buffer (New-Object byte[] 0) -Count 0 -Final
            Write-FmkStreamText -State $st -Text $tail -Final:$true
        }
    }
    catch {
        if ($cancelled) { throw }
        # Capture must never stick the task: wait out our own child (waiting
        # is correct when no cancellation was requested) and let the exit code decide.
        Write-Log "Stream capture degraded, waiting for exit: $($_.Exception.Message)" "Warn"
        try { $proc.WaitForExit() } catch { }
    }

    $exitCode = 0
    try { $exitCode = $proc.ExitCode } catch { $exitCode = 0 }
    try { $proc.Dispose() } catch { }

    if ($cancelled) {
        throw [System.OperationCanceledException]::new('Task canceled by user.')
    }

    if ($exitCode -ne 0 -and $AllowedExitCodes -notcontains $exitCode -and -not $AllowFailure) {
        throw "Command failed (exit $exitCode): $FilePath $($Arguments -join ' ')"
    }

    return [pscustomobject]@{
        FilePath  = $FilePath
        Arguments = ($Arguments -join " ")
        ExitCode  = $exitCode
    }
}

function Test-FmkStreamEncoding {
    <#
        Decides a pipe's text encoding from its leading bytes. A BOM decides
        immediately (UTF-16LE, or UTF-8 with its BOM skipped). Otherwise the
        decision waits for at least 4 bytes: NUL-interleaved ASCII-range text
        means UTF-16LE, anything else means UTF-8. Short prefixes stay
        undecided ($null) until more arrive or the stream ends (-Final falls
        back to UTF-8). Pure function, unit tested.
    #>
    param([byte[]]$Lead = @(), [switch]$Final)
    $Lead = @($Lead)
    if ($Lead.Count -ge 2 -and $Lead[0] -eq 0xFF -and $Lead[1] -eq 0xFE) {
        return @{ Enc = 'utf16'; Skip = 2 }
    }
    if ($Lead.Count -ge 3 -and $Lead[0] -eq 0xEF -and $Lead[1] -eq 0xBB -and $Lead[2] -eq 0xBF) {
        return @{ Enc = 'utf8'; Skip = 3 }
    }
    if ($Lead.Count -ge 4) {
        $pairs = [Math]::Floor($Lead.Count / 2)
        $zeroOdd = 0
        $nonZeroEven = 0
        for ($i = 0; $i -lt $pairs; $i++) {
            if ($Lead[$i * 2 + 1] -eq 0) { $zeroOdd++ }
            if ($Lead[$i * 2] -ne 0) { $nonZeroEven++ }
        }
        if ($pairs -ge 2 -and $zeroOdd -eq $pairs -and $nonZeroEven -gt 0) {
            return @{ Enc = 'utf16'; Skip = 0 }
        }
        return @{ Enc = 'utf8'; Skip = 0 }
    }
    if ($Final) { return @{ Enc = 'utf8'; Skip = 0 } }
    return $null
}

function Convert-FmkBytesToText {
    <#
        Decodes bytes with a stateful decoder; never throws. Empty input is a
        legal value (end of stream), not a binding error: $Bytes is therefore
        deliberately NOT a mandatory [byte[]], because PowerShell refuses to
        bind an empty array to a mandatory typed parameter.
    #>
    param($Decoder, $Bytes, [switch]$Flush)
    try {
        $arr = @()
        if ($null -ne $Bytes) { $arr = @($Bytes) }
        $src = New-Object byte[] 0
        if ($arr.Count -gt 0) { $src = [byte[]]$arr }
        if ($src.Length -eq 0 -and -not $Flush) { return '' }
        $chars = New-Object char[] ($src.Length + 1)
        $used = $Decoder.GetChars($src, 0, $src.Length, $chars, 0, [bool]$Flush)
        if ($used -gt 0) { return (-join $chars[0..($used - 1)]) }
        return ''
    }
    catch { return '' }
}

function Read-FmkStreamBytes {
    <#
        Decodes one raw pipe read into text using the stream's sticky decoder,
        choosing it on first evidence via Test-FmkStreamEncoding. Split
        multibyte characters survive because decoder state persists across
        reads; -Final flushes a dangling tail. Returns '' when there is
        nothing decodable yet.
    #>
    param(
        [Parameter(Mandatory)]$State,
        [byte[]]$Buffer,
        [int]$Count,
        [switch]$Final
    )
    if (-not $State.Enc) {
        # Accumulate until decidable. Test-FmkStreamEncoding always decides at
        # 4 bytes, so this buffer stays tiny; nothing is dropped meanwhile.
        for ($i = 0; $i -lt $Count; $i++) { [void]$State.Lead.Add($Buffer[$i]) }
        $leadBytes = @($State.Lead.ToArray())
        $dec = Test-FmkStreamEncoding -Lead $leadBytes -Final:$Final
        if (-not $dec) { return '' }
        $State.Enc = [string]$dec.Enc
        if ($State.Enc -eq 'utf16') {
            $State.Decoder = [System.Text.Encoding]::Unicode.GetDecoder()
        }
        else {
            $State.Decoder = [System.Text.Encoding]::UTF8.GetDecoder()
        }
        $skip = [int]$dec.Skip
        $payload = @()
        if ($skip -lt $leadBytes.Length) { $payload = @($leadBytes[$skip..($leadBytes.Length - 1)]) }
        $State.Lead = (New-Object System.Collections.Generic.List[byte])
        return (Convert-FmkBytesToText -Decoder $State.Decoder -Bytes $payload -Flush:$Final)
    }
    if ($Count -le 0) {
        if ($Final) { return (Convert-FmkBytesToText -Decoder $State.Decoder -Flush:$true) }
        return ''
    }
    return (Convert-FmkBytesToText -Decoder $State.Decoder -Bytes @($Buffer[0..($Count - 1)]) -Flush:$Final)
}

function Get-FmkObservedPercent {
    <#
        Extracts a genuine percentage from real installer output text, e.g.
        "Downloading 42%" or "Progress: 42 %". Returns the LAST percentage on
        the line (later rewrites supersede earlier ones), clamped to 0..100,
        or $null when the line carries no percentage. Pure function: no
        estimation, no timers, no line counting.
    #>
    param([string]$Text)

    if ([string]::IsNullOrEmpty($Text)) { return $null }
    $hits = @([regex]::Matches($Text, '(\d{1,3})\s*%') | ForEach-Object { [int]$_.Groups[1].Value })
    if ($hits.Count -eq 0) { return $null }
    $pct = $hits[$hits.Count - 1]
    if ($pct -lt 0) { $pct = 0 }
    if ($pct -gt 100) { $pct = 100 }
    return $pct
}

function Write-FmkStreamText {
    <#
        Logs newly arrived text from one pipe. Complete segments (split on CR
        and LF, so progress rewrites cannot fuse into one giant line) stream
        immediately; a trailing fragment without a terminator is held back
        until more arrives or the process exits (-Final flushes it).
    #>
    param(
        [Parameter(Mandatory)]$State,
        [string]$Text = '',
        [switch]$Final
    )

    $text = [string]$State.Fragment + $Text
    $State.Fragment = ''
    if ($text -eq '') { return }

    $terminated = $text.EndsWith("`r") -or $text.EndsWith("`n")
    $parts = $text -split "`r`n|`n|`r"
    $complete = $parts
    if (-not $terminated -and -not $Final) {
        $State.Fragment = $parts[$parts.Count - 1]
        if ($parts.Count -gt 1) { $complete = $parts[0..($parts.Count - 2)] }
        else { $complete = @() }
    }

    $shown = 0
    for ($i = 0; $i -lt $complete.Count; $i++) {
        $segment = $complete[$i]
        if ($shown -ge $FmkStreamPollLines) {
            # Burst protection: hold THIS segment and everything after it for
            # the next tick, in order, instead of flooding the UI thread
            # behind one poll. Nothing is dropped.
            $rest = @($complete[$i..($complete.Count - 1)])
            $State.Fragment = (($rest -join "`n") + "`n" + $State.Fragment)
            break
        }
        if ($segment -eq '' -or $segment.Trim() -eq '') { continue }
        Write-Log $segment.TrimEnd() $State.LogType
        $shown++
        # A percentage observed in genuine output feeds the shared bar via the
        # queue/total math (or directly for lone tasks). Lines without one
        # change nothing -- the bar simply stays where measured evidence put it.
        $observed = Get-FmkObservedPercent -Text $segment
        if ($null -ne $observed) { Update-FmkObservedProgress -ItemPercent $observed }
    }
}
