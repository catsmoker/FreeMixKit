<#
.SYNOPSIS
    Standalone system utility suite with a WPF desktop interface.

.NOTES
    Author: catsmoker
    Privileges: Administrator Required

    THIS FILE IS A BUILD TEMPLATE. Do not run it directly.
    Edit the files under src/ and run .\Compile.ps1 to regenerate ..\w.ps1
#>
param(
    # Dot-source this file for its functions, modules, and registry only --
    # no console, no logging, no WPF. Used by the background runspaces in
    # src/functions/04-runspace.ps1 so they get a complete environment from a
    # single source of truth instead of having everything marshalled by hand.
    [switch]$FmkLibraryMode
)

#>>BUILD<<#

# ==============================================================================
# CRASH HANDLER
# ==============================================================================
trap {
    # Library mode runs inside a background runspace. An interactive prompt there
    # would hang forever with no window to show it, so rethrow instead and let
    # the caller surface the real failure.
    if ($FmkLibraryMode) { throw }

    if (Get-Command Show-FmkConsole -ErrorAction SilentlyContinue) { Show-FmkConsole }
    try { [Console]::ResetColor() } catch { }
    Write-Host ""
    Write-Host "FreeMixKit crashed." -ForegroundColor Red
    Write-Host $_.Exception.Message -ForegroundColor Yellow
    Write-Host ""
    Write-Host "Press ENTER to close..." -ForegroundColor Gray
    Read-Host | Out-Null
    Exit 1
}

# ==============================================================================
# 1. SETUP
# ==============================================================================

$ScriptUrl = "https://raw.githubusercontent.com/catsmoker/FreeMixKit/main/w.ps1"
# Single source of truth for the project repository. Issue links and the
# repository shortcut derive from this; never duplicate a guessed URL.
$FmkRepoUrl = "https://github.com/catsmoker/FreeMixKit"
$MSGameBarFixScriptUrl = "https://raw.githubusercontent.com/ajw0/ms-gamebar-fix/refs/heads/main/ms-gamebar-fix.ps1"
$WinUtilLatestScriptUrl = "https://christitus.com/win"
$WinUtilLegacyWindows10ScriptUrl = "https://github.com/ChrisTitusTech/winutil/releases/download/25.10.06/Winutil.ps1"
$AppVersion = "9"
# State, downloads, logs and scratch files live in one ephemeral workspace
# created after the relaunch (section 1c below) and removed on exit.

# ==============================================================================
# 1b. RELAUNCH (ELEVATION + STA)
# ==============================================================================
# WPF needs an elevated process AND a single-threaded apartment. Windows
# PowerShell 5.1 is STA by default; PowerShell 7 is MTA and
# [Windows.Markup.XamlReader]::Parse throws on a non-STA thread. Both conditions
# are resolved in ONE relaunch rather than one restart each.

if (-not $FmkLibraryMode) {
    $currentPrincipal = New-Object Security.Principal.WindowsPrincipal([Security.Principal.WindowsIdentity]::GetCurrent())
    $needsAdmin = -not $currentPrincipal.IsInRole([Security.Principal.WindowsBuiltInRole]::Administrator)
    $needsSta = [Threading.Thread]::CurrentThread.GetApartmentState() -ne [Threading.ApartmentState]::STA

    # The env var is the loop guard, and it is inherited by the child process.
    # That matters for the `irm | iex` path, where there is no command line left
    # to pass a switch on. Start-Process copies the current environment, so
    # setting it here is enough.
    if (($needsAdmin -or $needsSta) -and -not $env:FMK_RELAUNCHED) {

        $shellExe = if ($PSVersionTable.PSEdition -eq "Core") { "pwsh.exe" } else { "powershell.exe" }

        # Probe rather than assume that this host accepts -STA. If it does not,
        # the child would die before printing anything and the user would see
        # nothing at all. Windows PowerShell is always present and always STA,
        # so it is the fallback.
        if ($needsSta) {
            try {
                $probe = Start-Process $shellExe -ArgumentList '-NoProfile', '-STA', '-Command', 'exit 0' `
                    -PassThru -Wait -WindowStyle Hidden -ErrorAction Stop
                if ($probe.ExitCode -ne 0) { $shellExe = "powershell.exe" }
            }
            catch {
                $shellExe = "powershell.exe"
            }
        }

        $argList = @("-NoProfile", "-ExecutionPolicy", "Bypass")
        if ($needsSta) { $argList += "-STA" }
        if ($PSCommandPath) {
            $argList += @("-File", "`"$PSCommandPath`"")
        }
        else {
            # Running from `irm | iex`: there is no local file to point at.
            $argList += @("-Command", "irm $ScriptUrl | iex")
        }

        try {
            $env:FMK_RELAUNCHED = '1'
            if ($needsAdmin) {
                Start-Process $shellExe -ArgumentList $argList -Verb RunAs -ErrorAction Stop | Out-Null
            }
            else {
                Start-Process $shellExe -ArgumentList $argList -ErrorAction Stop | Out-Null
            }
            Exit
        }
        catch {
            Write-Host "Administrator rights are required to run FreeMixKit." -ForegroundColor Red
            Write-Host "Elevation was canceled or failed: $($_.Exception.Message)" -ForegroundColor Yellow
            Write-Host ""
            Write-Host "Press ENTER to close..." -ForegroundColor Gray
            Read-Host | Out-Null
            Exit 1
        }
    }

    # A relaunch already happened and we are still on the wrong apartment. Fail
    # loudly here rather than letting XamlReader::Parse throw something opaque.
    if ([Threading.Thread]::CurrentThread.GetApartmentState() -ne [Threading.ApartmentState]::STA) {
        Write-Host "FreeMixKit needs a single-threaded apartment (STA) to show its window," -ForegroundColor Red
        Write-Host "and this host could not be relaunched into one." -ForegroundColor Red
        Write-Host "Try:  powershell -STA -File .\w.ps1" -ForegroundColor Yellow
        Write-Host ""
        Write-Host "Press ENTER to close..." -ForegroundColor Gray
        Read-Host | Out-Null
        Exit 1
    }
}

# ==============================================================================
# 1c. EPHEMERAL WORKSPACE (ZERO-FOOTPRINT)
# ==============================================================================
# Everything this run writes -- downloads, scratch scripts, cached marks, logs
# and UI state -- lives inside one workspace under %TEMP%, named
# Remix_<PID>_<guid8>. It is created here (after the relaunch, so the elevated
# child never inherits a workspace the parent is about to delete) and removed
# on exit. Process TEMP/TMP are redirected into it for the duration so external
# tools (winget, curl, git, installers) cannot leave scratch files in the real
# user temp folder either.
$RemixWorkspace = $null
$existingRemixWorkspace = $env:REMIX_WORKSPACE
if ($FmkLibraryMode -and $existingRemixWorkspace -and
    (Test-Path -LiteralPath $existingRemixWorkspace -PathType Container) -and
    ((Split-Path -Leaf $existingRemixWorkspace) -like 'Remix_*')) {
    # A background runspace or a second library-mode load in the same process
    # reuses the workspace its owner created.
    $RemixWorkspace = $existingRemixWorkspace
    $remixWorkspaceCreated = $false
}
else {
    $remixTempBase = $env:TEMP
    if (-not $remixTempBase) { $remixTempBase = [System.IO.Path]::GetTempPath() }
    $RemixWorkspace = Join-Path -Path $remixTempBase -ChildPath ("Remix_" + $PID + "_" + [guid]::NewGuid().ToString("N").Substring(0, 8))
    $remixWorkspaceCreated = $true
}

if ($remixWorkspaceCreated) {
    $global:RemixOriginalTemp = $env:TEMP
    $global:RemixOriginalTmp = $env:TMP
    $global:RemixCleanupDone = $false
    $global:RemixExitHandlerRegistered = $false
    # Shared with background runspaces through the process environment: each
    # runspace has its own session state, so globals set here are not visible
    # there, and TEMP/TMP are already redirected by the time one starts.
    $env:REMIX_ORIGINAL_TEMP = [string]$global:RemixOriginalTemp
    $env:REMIX_ORIGINAL_TMP = [string]$global:RemixOriginalTmp
}
else {
    $global:RemixOriginalTemp = $env:REMIX_ORIGINAL_TEMP
    $global:RemixOriginalTmp = $env:REMIX_ORIGINAL_TMP
}

$global:RemixWorkspace = $RemixWorkspace
$global:sync = $null
$env:REMIX_WORKSPACE = $RemixWorkspace

$DataRoot = $RemixWorkspace
$DataTemp = Join-Path $DataRoot "temp"
$DataLogs = Join-Path $DataRoot "logs"
$DataDownloads = Join-Path $DataRoot "downloads"
$SessionLogPath = Join-Path $DataLogs "FreeMixKit_Session.log"

foreach ($p in @($DataRoot, $DataTemp, $DataLogs, $DataDownloads)) {
    if (-not (Test-Path -LiteralPath $p)) {
        New-Item -ItemType Directory -Path $p -Force | Out-Null
    }
}

# Redirect the process temp variables into the workspace so child processes do
# not drop scratch files elsewhere. The original values are restored on cleanup.
$env:TEMP = $DataTemp
$env:TMP = $DataTemp

# Deliberately NOT -Force. Library mode runs again for every module, and -Force
# would truncate the live session log each time.
if (-not (Test-Path -LiteralPath $SessionLogPath)) {
    New-Item -ItemType File -Path $SessionLogPath -Force | Out-Null
}
else {
    # Rotate once past 2 MB, keeping a single previous file. The log is
    # append-only by design, so without this it grows for as long as the
    # workspace is reused by library mode in the same session.
    try {
        if ((Get-Item -LiteralPath $SessionLogPath -ErrorAction Stop).Length -gt 2MB) {
            Move-Item -LiteralPath $SessionLogPath -Destination "$SessionLogPath.1" -Force -ErrorAction Stop
            New-Item -ItemType File -Path $SessionLogPath | Out-Null
            Write-Host "Session log rotated to $SessionLogPath.1" -ForegroundColor DarkGray
        }
    }
    catch { }
}

try {
    $dataItem = Get-Item -LiteralPath $DataRoot -Force -ErrorAction Stop
    if (-not ($dataItem.Attributes -band [IO.FileAttributes]::Hidden)) {
        $dataItem.Attributes = $dataItem.Attributes -bor [IO.FileAttributes]::Hidden
    }
}
catch { }

function global:Get-RemixTempPath {
    <#
        Returns a path inside the managed workspace temp folder. Every scratch
        file written by FreeMixKit or by a tool it launches goes through here
        (or one of the $Data* roots), never the real user temp folder.
    #>
    param([Parameter(Mandatory)][string]$SubPath)

    $base = $global:RemixWorkspace
    if (-not $base) { $base = $DataRoot }
    if (-not $base) {
        $rootTemp = $env:TEMP
        if (-not $rootTemp) { $rootTemp = [System.IO.Path]::GetTempPath() }
        $base = Join-Path $rootTemp ("Remix_" + $PID + "_temp")
    }
    $tempRoot = Join-Path $base 'temp'
    if (-not (Test-Path -LiteralPath $tempRoot)) {
        try { [void](New-Item -ItemType Directory -Force -Path $tempRoot -ErrorAction Stop) } catch { }
    }
    return (Join-Path $tempRoot $SubPath)
}

function global:Invoke-RemixCleanup {
    <#
        Fail-safe teardown. Idempotent: safe to call from the finally block and
        from the PowerShell.Exiting backup handler. Disposes anything that may
        still hold a file inside the workspace, lets finalizers run, restores
        TEMP/TMP, then removes the whole workspace.
    #>
    $RemixWorkspace = $null
    try { $RemixWorkspace = Get-Variable -Name RemixWorkspace -Scope Global -ValueOnly -ErrorAction SilentlyContinue } catch { }
    if (-not $RemixWorkspace) { return }
    $cleanupDone = $false
    try { $cleanupDone = [bool](Get-Variable -Name RemixCleanupDone -Scope Global -ValueOnly -ErrorAction SilentlyContinue) } catch { }
    if ($cleanupDone) { return }
    $global:RemixCleanupDone = $true

    # Stop and dispose background UI work that could still hold files open.
    try {
        if (Get-Command Stop-FmkLogoPrefetch -ErrorAction SilentlyContinue) { Stop-FmkLogoPrefetch }
    }
    catch { }
    try {
        $activePs = Get-Variable -Name FmkActivePowerShell -Scope Global -ValueOnly -ErrorAction SilentlyContinue
        if ($activePs) { try { $activePs.Dispose() } catch { } }
    }
    catch { }
    try {
        $activeRs = Get-Variable -Name FmkActiveRunspace -Scope Global -ValueOnly -ErrorAction SilentlyContinue
        if ($activeRs) {
            try { $activeRs.Close() } catch { }
            try { $activeRs.Dispose() } catch { }
        }
    }
    catch { }
    try {
        $global:FmkActivePowerShell = $null
        $global:FmkActiveRunspace = $null
        $global:FmkActiveHandle = $null
    }
    catch { }

    # Best effort: stop any process running from a downloaded executable inside
    # the workspace so its file lock is released before the folder is removed.
    try {
        foreach ($proc in @(Get-Process -ErrorAction SilentlyContinue)) {
            try {
                $exePath = [string]$proc.Path
                if ($exePath -and $exePath.StartsWith($RemixWorkspace, [System.StringComparison]::OrdinalIgnoreCase)) {
                    try { $proc.Kill() } catch { }
                }
            }
            catch { }
        }
    }
    catch { }

    $global:sync = $null

    # Let managed wrappers and file streams release their handles.
    try { [System.GC]::Collect() } catch { }
    try { [System.GC]::WaitForPendingFinalizers() } catch { }
    try { [System.GC]::Collect() } catch { }

    # Restore the caller's process environment before the workspace disappears.
    try {
        $originalTemp = Get-Variable -Name RemixOriginalTemp -Scope Global -ValueOnly -ErrorAction SilentlyContinue
        if ($null -ne $originalTemp) { $env:TEMP = [string]$originalTemp }
    }
    catch { }
    try {
        $originalTmp = Get-Variable -Name RemixOriginalTmp -Scope Global -ValueOnly -ErrorAction SilentlyContinue
        if ($null -ne $originalTmp) { $env:TMP = [string]$originalTmp }
    }
    catch { }
    try {
        if ($env:REMIX_WORKSPACE -eq $RemixWorkspace) {
            Remove-Item -Path Env:REMIX_WORKSPACE -Force -ErrorAction SilentlyContinue
        }
    }
    catch { }
    try { Remove-Item -Path Env:REMIX_ORIGINAL_TEMP -Force -ErrorAction SilentlyContinue } catch { }
    try { Remove-Item -Path Env:REMIX_ORIGINAL_TMP -Force -ErrorAction SilentlyContinue } catch { }

    for ($attempt = 0; $attempt -lt 3; $attempt++) {
        if (-not (Test-Path -LiteralPath $RemixWorkspace)) { break }
        Remove-Item -Path $RemixWorkspace -Recurse -Force -ErrorAction SilentlyContinue
        if (Test-Path -LiteralPath $RemixWorkspace) { Start-Sleep -Milliseconds 120 }
    }
    $global:RemixWorkspace = $null
}

# Register the process-exit fallback once for the session that owns the
# workspace. Background runspaces reuse an existing workspace and must not
# register (they do not own its lifetime).
if ($remixWorkspaceCreated -and -not $global:RemixExitHandlerRegistered) {
    $global:RemixExitHandlerRegistered = $true
    try {
        Register-EngineEvent -SourceIdentifier PowerShell.Exiting -Action {
            try { Invoke-RemixCleanup } catch { }
        } | Out-Null
    }
    catch { }
}

try {

# ==============================================================================
# 1d. STRICT MODE
# ==============================================================================
# Version 1.0, not Latest. Latest (2.0+) throws on property access against a
# missing key or a $null, and the UI code is full of legitimate ones:
# FindName lookups, optional ModuleMeta fields, and keys absent from $sync
# before boot finishes. 1.0 keeps the uninitialized-variable checking that is
# actually useful and drops the rest.
Set-StrictMode -Version 1.0
$ErrorActionPreference = "Stop"

# ==============================================================================
# 2. STATIC SYSTEM INFO
# ==============================================================================
$SysInfo = @{
    OS  = (Get-CimInstance Win32_OperatingSystem).Caption
    # Win32_Processor.Name and Caption come back from WMI padded to a fixed
    # field width, so the log line rendered as "...Processor              |
    # RAM:" with a dead gap before the pipe. Trim at the source: the string is
    # composed into one line in 07-boot.ps1 and into the Share Logs report, so
    # trimming here fixes both.
    CPU = "$((Get-CimInstance Win32_Processor).Name)".Trim()
    RAM = "{0:N1} GB" -f ((Get-CimInstance Win32_PhysicalMemory | Measure-Object -Property Capacity -Sum).Sum / 1GB)
}

# ==============================================================================
# 3. HELPER FUNCTIONS
# ==============================================================================

#>>FUNCTIONS<<#

# ==============================================================================
# 3b. UI THEME TOKENS
# ==============================================================================

#>>THEME<<#

# ==============================================================================
# 3c. VENDORED ASSETS
# ==============================================================================
# Brand marks for the Software grid, as SVG path data. Vendored rather than
# fetched so the built script stays a single self-contained file that draws its
# icons with no network access and no image files.

#>>ASSETS<<#

# ==============================================================================
# 4. MODULE LIBRARY
# ==============================================================================

#>>MODULES<<#

# ==============================================================================
# 5. MODULE REGISTRATION
# ==============================================================================

#>>REGISTRY<<#

# ==============================================================================
# 5b. LIBRARY BOUNDARY
# ==============================================================================
# Everything above is the library: paths, helpers, theme, modules, registry.
# Everything below is UI only, and is skipped entirely when a background
# runspace dot-sources this file with -FmkLibraryMode.
#
# This is a guard rather than an early `return` on purpose. Dot-sourcing runs a
# script in the caller's scope, so a `return` here would also exit the scope
# that did the dot-sourcing -- aborting the runspace bootstrap. The guard is
# unambiguous.

if (-not $FmkLibraryMode) {

    # ==========================================================================
    # 6. UI DEFINITION
    # ==========================================================================

    #>>XAML<<#

    # ==========================================================================
    # 7. LAUNCH
    # ==========================================================================

    try {
        # Sibling file first (normal repo launch). The `irm | iex` path has no
        # directory to look in, so fall back to the vendored icon bytes
        # (src/assets/icon.ps1), materialized to temp: the window -- and hence
        # the taskbar button -- then always shows the project logo.
        $iconPath = ''
        if ($PSCommandPath) {
            $iconCandidate = Join-Path (Split-Path -Parent $PSCommandPath) 'freemixkit_icon.ico'
            if (Test-Path -LiteralPath $iconCandidate) { $iconPath = $iconCandidate }
        }
        if (-not $iconPath) {
            $iconVar = Get-Variable -Name 'FmkAppIconB64' -ValueOnly -ErrorAction SilentlyContinue
            if ($iconVar) {
                try {
                    $embeddedIcon = Join-Path $DataTemp 'freemixkit_icon.ico'
                    [System.IO.File]::WriteAllBytes($embeddedIcon, [System.Convert]::FromBase64String([string]$iconVar))
                    $iconPath = $embeddedIcon
                }
                catch { $iconPath = '' }
            }
        }

        Initialize-FmkUi -Xaml $FmkXaml -Version $AppVersion -IconPath $iconPath
    }
    catch {
        Show-FmkConsole
        try { [Console]::ResetColor() } catch { }
        Write-Host ""
        Write-Host "FreeMixKit crashed." -ForegroundColor Red
        Write-Host $_.Exception.Message -ForegroundColor Yellow
        Write-Host $_.ScriptStackTrace -ForegroundColor DarkGray
        Write-Host ""
        Write-Host "Press ENTER to close..." -ForegroundColor Gray
        Read-Host | Out-Null
        Exit 1
    }

}

}
finally {
    # Library mode is dot-sourced into a host process or a background runspace
    # that does not own the workspace lifetime; the process-exit handler covers
    # standalone library loads. The normal entry point removes everything here.
    if (-not $FmkLibraryMode) { Invoke-RemixCleanup }
}
