# ==============================================================================
# MODULE: Third-party software (Adobe, Spotify, Windows tweaks, Discord)
# ==============================================================================

$Modules["AdobeCC"] = {
    Ensure-WingetInstalled
    Write-Log "Installing Adobe Creative Cloud via Winget..." "Info"
    Install-WingetPackage -Id "Adobe.CreativeCloud"
}

$Modules["GenP"] = {
    <#
        GenP (Adobe Patcher).

        Three sources, picked in the card's inline dropdown (registry
        DropdownItems; New-FmkCard parks the chosen entry's Url on $sync as
        "Selection_GenP", and this body runs on the background runspace that
        shares that synchronized state):

          original        - dbzer0 guide's recommended version, searched across
                            the same community mirrors this module always used
                            (catsmoker contents, Mojszli, TheMythologist).
          themythologist  - newest GitHub release of TheMythologist/GenP.
          codefloe        - newest release of RegardlessSomewhere/GenP on
                            codefloe (a Gitea instance: same API shape as
                            GitHub's, different host).

        The two release feeds are resolved at run time through their
        "latest release" endpoints, never a pinned tag, so the newest build is
        what gets downloaded. Nothing is executed before the High-risk
        confirmation on the card.
    #>
    # GitHub rejects requests without a User-Agent, and Windows PowerShell 5.1
    # can still be sitting on TLS 1.0.
    $apiHeaders = @{ 'User-Agent' = 'FreeMixKit'; 'Accept' = 'application/json' }
    try {
        $tlsNow = [Net.ServicePointManager]::SecurityProtocol
        [Net.ServicePointManager]::SecurityProtocol = $tlsNow -bor [Net.SecurityProtocolType]::Tls12
    }
    catch {
        Write-Log "Could not raise the TLS version; HTTPS to the release APIs may fail." "Warn"
    }

    $sourceKey = "original"
    if ($global:sync -and $global:sync['Selection_GenP']) {
        $sourceKey = [string]$global:sync['Selection_GenP']
    }

    # One folder per release tag under downloads\GenP so switching sources
    # keeps the builds apart instead of overwriting one another.
    function Get-GenPReleaseDir([string]$Tag) {
        $safeTag = ($Tag -replace '[^\w\.\-]', '_')
        $dir = Join-Path $DataDownloads (Join-Path "GenP" $safeTag)
        if (-not (Test-Path $dir)) { New-Item -ItemType Directory -Path $dir -Force | Out-Null }
        return $dir
    }

    function Get-GenPExeIn([string]$Dir) {
        Get-ChildItem -Path $Dir -Filter "GenP*.exe" -Recurse -File -ErrorAction SilentlyContinue |
            Sort-Object LastWriteTime -Descending | Select-Object -First 1
    }

    function Save-GenPFile([string]$Url, [string]$Path) {
        Write-Log "Downloading $(Split-Path -Leaf $Path)..." "Info"
        Invoke-WebRequest -Uri $Url -OutFile $Path -UseBasicParsing -Headers @{ 'User-Agent' = 'FreeMixKit' } -ErrorAction Stop
    }

    function Start-GenPExe([string]$Path, [string]$Tag) {
        Write-Log "Launching GenP $Tag..." "Success"
        Start-Process -FilePath $Path
        # Only present when the registry's Invoke-FmkModule set it up; a direct
        # invocation (tests, ad-hoc dot-sourcing) has no context hashtable and
        # touching it would throw under StrictMode.
        try { $Script:ModuleExecutionContext["PreviousState"] = "GenP $Tag downloaded to $(Split-Path -Parent $Path)" } catch { }
    }

    switch ($sourceKey) {

        "themythologist" {
            Write-Log "Resolving the latest GenP release from TheMythologist..." "Info"
            $release = Invoke-RestMethod -Uri "https://api.github.com/repos/TheMythologist/GenP/releases/latest" `
                -Headers $apiHeaders -ErrorAction Stop

            # Largest .exe asset: the release also carries config.ini, and a
            # future build may add smaller helper executables.
            $exeAsset = $release.assets | Where-Object { $_.name -match "^GenP-.*\.exe$" } |
                Sort-Object size -Descending | Select-Object -First 1
            if (-not $exeAsset) {
                throw "TheMythologist release $($release.tag_name) has no GenP executable attached."
            }

            Write-Log "Latest release: $($release.tag_name) - $($exeAsset.name) ($([math]::Round($exeAsset.size / 1MB, 1)) MB)" "Info"
            $releaseDir = Get-GenPReleaseDir $release.tag_name
            $exePath = Join-Path $releaseDir $exeAsset.name
            if (-not (Test-Path $exePath)) { Save-GenPFile $exeAsset.browser_download_url $exePath }

            # config.ini ships beside the exe and GenP reads it from its own
            # folder; fetching it keeps the pairing the release intends.
            $iniAsset = $release.assets | Where-Object { $_.name -eq "config.ini" } | Select-Object -First 1
            if ($iniAsset) {
                $iniPath = Join-Path $releaseDir "config.ini"
                if (-not (Test-Path $iniPath)) { Save-GenPFile $iniAsset.browser_download_url $iniPath }
            }

            Start-GenPExe $exePath $release.tag_name
        }

        "codefloe" {
            Write-Log "Resolving the latest GenP release on codefloe..." "Info"
            $release = Invoke-RestMethod -Uri "https://codefloe.com/api/v1/repos/RegardlessSomewhere/GenP/releases/latest" `
                -Headers $apiHeaders -ErrorAction Stop

            Write-Log "Latest release: $($release.tag_name)" "Info"
            $releaseDir = Get-GenPReleaseDir $release.tag_name

            # Prefer a ready executable; these builds usually ship a zip tree
            # with the compiled GenP-vX.Y.Z.exe inside it.
            $exeAsset = $release.assets | Where-Object { $_.name -match "^GenP-.*\.exe$" } |
                Sort-Object size -Descending | Select-Object -First 1
            $zipAsset = $release.assets | Where-Object { $_.name -match "^GenP-v.*\.zip$" -and $_.name -notmatch "source" } |
                Sort-Object size -Descending | Select-Object -First 1

            if ($exeAsset) {
                $exePath = Join-Path $releaseDir $exeAsset.name
                if (-not (Test-Path $exePath)) { Save-GenPFile $exeAsset.browser_download_url $exePath }
                Start-GenPExe $exePath $release.tag_name
            }
            elseif ($zipAsset) {
                $zipPath = Join-Path $DataDownloads $zipAsset.name
                if (-not (Test-Path $zipPath)) { Save-GenPFile $zipAsset.browser_download_url $zipPath }

                # The release publishes SHA256SUMS.txt; check the archive when
                # it is listed there. A mismatch aborts rather than running.
                $sumAsset = $release.assets | Where-Object { $_.name -match "^SHA256SUMS\.txt$" } | Select-Object -First 1
                if ($sumAsset) {
                    try {
                        $sumsPath = Join-Path $DataDownloads "GenP-SHA256SUMS.txt"
                        Save-GenPFile $sumAsset.browser_download_url $sumsPath
                        $expected = $null
                        foreach ($line in (Get-Content -Path $sumsPath -ErrorAction Stop)) {
                            if ($line -match "^\s*([0-9a-fA-F]{64})\s+\*?(.+?)\s*$" -and $Matches[2] -eq $zipAsset.name) {
                                $expected = $Matches[1].ToLower()
                                break
                            }
                        }
                        if ($expected) {
                            $actual = (Get-FileHash -Path $zipPath -Algorithm SHA256).Hash.ToLower()
                            if ($actual -ne $expected) {
                                throw "SHA256 mismatch for $($zipAsset.name) (expected $expected, got $actual). Refusing to run it."
                            }
                            Write-Log "SHA256 verified against the release manifest." "Success"
                        }
                        else {
                            Write-Log "No checksum listed for $($zipAsset.name); skipping verification." "Warn"
                        }
                    }
                    catch {
                        # A checksum we cannot read is not a checksum that
                        # failed: verification is best-effort, except for a
                        # real mismatch, which is thrown above.
                        if ("$($_.Exception.Message)" -like "*SHA256 mismatch*") { throw }
                        Write-Log "Could not verify the archive checksum: $($_.Exception.Message)" "Warn"
                    }
                }

                Write-Log "Extracting $($zipAsset.name)..." "Info"
                Expand-Archive -Path $zipPath -DestinationPath $releaseDir -Force -ErrorAction Stop
                $found = Get-GenPExeIn $releaseDir
                if (-not $found) {
                    throw "codefloe release $($release.tag_name) contains no prebuilt GenP executable - it has to be compiled from source with AutoIt. Opening the release page instead."
                }
                Start-GenPExe $found.FullName $release.tag_name
            }
            else {
                throw "codefloe release $($release.tag_name) has no GenP executable or archive attached."
            }
        }

        default {
            # --- Original source: dbzer0 guide version across community mirrors ---
            $guideUrl = "https://wiki.dbzer0.com/genp-guides/guide/"
            $internxtUrl = "https://wiki.dbzer0.com/genp-guides/guide/#download-directory"

            # 1. Official Guide Version (Source of Truth)
            Write-Log "Checking official GenP guide for latest recommended version..." "Info"
            $targetVersion = "unknown"
            try {
                $page = Invoke-WebRequest -Uri $guideUrl -UseBasicParsing -ErrorAction Stop
                if ($page.Content -match "GENP v([0-9\.]+)") {
                    $targetVersion = "v" + $Matches[1]
                    Write-Log "Official Recommended Version: $targetVersion" "Success"
                }
            }
            catch {
                Write-Log "Could not reach guide website. Cannot verify latest version." "Warn"
            }

            if ($targetVersion -eq "unknown") {
                Write-Log "Opening official guide for manual download..." "Info"
                Start-Process $internxtUrl
                return
            }

            # 2. Attempt automated download from community mirrors (no interactive prompt)
            # If not found, falls back to opening the official guide for manual download.
            Write-Log "Searching community mirrors for GenP $targetVersion..." "Info"

            # 3. Search Sources for matching version
            $sources = @(
                @{ Name = "catsmoker (Primary)"; Api = "https://api.github.com/repos/catsmoker/FreeMixKit/contents/"; Type = "Contents" },
                @{ Name = "Mojszli"; Api = "https://api.github.com/repos/Mojszli/GenP/releases/tags/tag1"; Type = "Release" },
                @{ Name = "TheMythologist"; Api = "https://api.github.com/repos/TheMythologist/GenP/releases"; Type = "Releases" }
            )

            $downloadUrl = $null
            $foundFileName = $null

            foreach ($source in $sources) {
                Write-Log "Searching source: $($source.Name)..." "Info"
                try {
                    $data = Invoke-RestMethod -Uri $source.Api -Headers $apiHeaders -ErrorAction Stop

                    if ($source.Type -eq "Contents") {
                        $file = $data | Where-Object { $_.name -match "GenP-$([regex]::Escape($targetVersion))\.exe$" } | Select-Object -First 1
                        if ($file) {
                            $downloadUrl = $file.download_url
                            $foundFileName = $file.name
                        }
                    }
                    elseif ($source.Type -eq "Release") {
                        $asset = $data.assets | Where-Object { $_.name -match "GenP-$([regex]::Escape($targetVersion))\.exe$" } | Select-Object -First 1
                        if ($asset) {
                            $downloadUrl = $asset.browser_download_url
                            $foundFileName = $asset.name
                        }
                    }
                    elseif ($source.Type -eq "Releases") {
                        foreach ($rel in $data) {
                            $asset = $rel.assets | Where-Object { $_.name -match "GenP-$([regex]::Escape($targetVersion))\.exe$" } | Select-Object -First 1
                            if ($asset) {
                                $downloadUrl = $asset.browser_download_url
                                $foundFileName = $asset.name
                                break
                            }
                        }
                    }

                    if ($downloadUrl) {
                        Write-Log "Found $targetVersion at $($source.Name)!" "Success"
                        break
                    }
                }
                catch {
                    Write-Log "Source $($source.Name) search failed." "Warn"
                }
            }

            # 4. Download and Run
            if ($downloadUrl) {
                $genpPath = Join-Path $DataDownloads $foundFileName
                if (-not (Test-Path $genpPath)) {
                    Write-Log "Downloading $foundFileName..." "Info"
                    Invoke-WebRequest -Uri $downloadUrl -OutFile $genpPath
                }
                Write-Log "Launching GenP Patcher..." "Success"
                Start-Process $genpPath
            }
            else {
                Write-Log "Could not find an automated download for $targetVersion in any source." "Warn"
                Write-Log "Opening official guide for manual download..." "Info"
                Start-Process $internxtUrl
            }
        }
    }
}

$Modules["AdobeUninstall"] = {
    $ccCleanerUrl = "https://swupmf.adobe.com/webfeed/CleanerTool/win/AdobeCreativeCloudCleanerTool.exe"
    $ccCleanerPath = Join-Path $DataDownloads "AdobeCreativeCloudCleanerTool.exe"

    Write-Log "Downloading Adobe Creative Cloud Cleaner Tool..." "Info"
    Invoke-WebRequest -Uri $ccCleanerUrl -OutFile $ccCleanerPath

    Write-Log "Launching Adobe Creative Cloud Cleaner Tool..." "Info"
    Start-Process $ccCleanerPath
}

$Modules["Monkrus"] = {
    <#
        Monkrus Adobe Apps - opens the Telegram page for the app picked in the
        card's inline dropdown (registry DropdownItems; see New-FmkCard, which
        parks the choice on $sync as "Selection_Monkrus"). This runs on the
        background runspace, which shares that synchronized state. All links
        point to t.me/s/real_monkrus search results for each app.
    #>
    $selectedUrl = $null
    if ($global:sync) { $selectedUrl = $global:sync['Selection_Monkrus'] }

    if (-not $selectedUrl) {
        throw "No Monkrus app selected. Pick one in the card's dropdown first."
    }

    Write-Log "Opening Telegram page: $selectedUrl" "Info"
    Start-Process $selectedUrl
    Write-Log "Opened Monkrus app page in browser." "Success"
}

$Modules["WingetUpgrade"] = {
    Ensure-WingetInstalled

    $mode = [string]$global:sync['Selection_WingetUpgrade']
    if (-not $mode) { $mode = 'List' }

    # The same call produces the list and drives the upgrade; running it once
    # and reading its real output keeps the card honest about what is
    # upgradable instead of implying that something will always be updated.
    Set-FmkStatus 'WinGet: checking for updates'
    Write-Log 'Checking available WinGet updates...' 'Info'
    $list = Invoke-ExternalCommand -FilePath 'winget.exe' -Arguments @(
        'upgrade', '--include-unknown',
        '--accept-source-agreements', '--accept-package-agreements'
    ) -AllowFailure
    $listCode = if ($list) { [int]$list.ExitCode } else { -1 }

    # 0x8A15002B is "no applicable upgrade found", not a failure.
    if ($listCode -ne 0 -and $listCode -ne -1978335212) {
        Write-Log "WinGet could not list updates (exit $listCode). Review the output above." 'Warn'
        throw "WinGet upgrade check failed (exit $listCode)."
    }
    if ($listCode -eq -1978335212) {
        Write-Log 'No applicable updates found.' 'Info'
    }

    if ($mode -ne 'All') {
        Write-Log 'Listing only. Choose "Upgrade all available" and run again to apply the updates above.' 'Info'
        Set-FmkStatus 'WinGet: update list ready'
        return
    }

    if ($listCode -eq -1978335212) {
        Set-FmkStatus 'WinGet: nothing to update'
        return
    }

    if (Test-FmkTaskCancellationRequested) {
        throw [System.OperationCanceledException]::new('Task canceled by user.')
    }

    Set-FmkStatus 'WinGet: upgrading packages'
    Write-Log 'Upgrading all available packages...' 'Info'
    $upgrade = Invoke-ExternalCommand -FilePath 'winget.exe' -Arguments @(
        'upgrade', '--all', '--include-unknown',
        '--accept-source-agreements', '--accept-package-agreements'
    ) -AllowFailure
    $code = if ($upgrade) { [int]$upgrade.ExitCode } else { -1 }
    if ($code -eq 0 -or $code -eq -1978335212) {
        Write-Log 'WinGet upgrade finished. Review the per-package lines above for anything skipped or failed.' 'Success'
        Set-FmkStatus 'WinGet: upgrade finished'
        try { $Script:ModuleExecutionContext['PreviousState'] = "WinGet upgrade exit $code" } catch { }
    }
    else {
        Write-Log "WinGet upgrade finished with exit $code; some packages may have failed. Review the output above." 'Warn'
        throw "WinGet upgrade failed (exit $code)."
    }
}

$Modules["Spicetify"] = {
    # ===============================
    # Spotify -> Spicetify Installer
    # ===============================

    Write-Log "Checking Spotify installation..." "Info"

    $spotifyExe = Get-SpotifyExecutablePath
    $currentUser = $env:USERNAME
    $asUser = {
        param([string]$Title, [string]$ScriptText)
        $runScript = Join-Path $DataTemp "RunAsUser_$Title.ps1"
        Set-Content -Path $runScript -Value $ScriptText -Force

        $action = New-ScheduledTaskAction -Execute "powershell.exe" -Argument "-NoProfile -ExecutionPolicy Bypass -File `"$runScript`""
        $trigger = New-ScheduledTaskTrigger -Once -At (Get-Date).AddSeconds(2)
        $principal = New-ScheduledTaskPrincipal -UserId $currentUser -LogonType Interactive -RunLevel Limited

        Unregister-ScheduledTask -TaskName $Title -Confirm:$false -ErrorAction SilentlyContinue
        Register-ScheduledTask -TaskName $Title -Action $action -Trigger $trigger -Principal $principal -Force | Out-Null
        try {
            Start-ScheduledTask -TaskName $Title
            for ($i = 0; $i -lt 10; $i++) {
                if (Test-FmkTaskCancellationRequested) {
                    Stop-ScheduledTask -TaskName $Title -ErrorAction SilentlyContinue
                    throw [System.OperationCanceledException]::new('Task canceled by user.')
                }
                Start-Sleep -Seconds 1
            }
        }
        finally {
            Unregister-ScheduledTask -TaskName $Title -Confirm:$false -ErrorAction SilentlyContinue
        }
    }

    if (-not (Test-Path $spotifyExe)) {

        Ensure-WingetInstalled

        if (Get-Command winget -ErrorAction SilentlyContinue) {
            Write-Log "Installing Spotify using winget (standard user)..." "Info"
            $asUser.Invoke("WingetSpotify", @"
winget install --id Spotify.Spotify --exact -s winget --scope user --accept-source-agreements --accept-package-agreements --disable-interactivity
"@)
        }
        else {
            Write-Log "Winget not found. Using direct installer (standard user)..." "Info"

            $spotifyInstaller = "$DataDownloads\SpotifySetup.exe"
            Invoke-WebRequest "https://download.scdn.co/SpotifySetup.exe" -OutFile $spotifyInstaller

            $asUser.Invoke("DirectSpotify", @"
Start-Process '$spotifyInstaller' -ArgumentList '/silent' -Wait
"@)
        }

        # Wait until Spotify exists
        for ($i = 0; $i -lt 20; $i++) {
            $spotifyExe = Get-SpotifyExecutablePath
            if ($spotifyExe) { break }
            Start-Sleep 2
        }

        if (-not $spotifyExe) {
            throw "Spotify installation failed or timed out."
        }
    }
    else {
        Write-Log "Spotify already installed." "Info"
    }

    Write-Log "Spotify detected at: $spotifyExe" "Success"

    # Run Spotify once so it initializes user data before Spicetify patches it
    Write-Log "Launching Spotify once to initialize (30s countdown)..." "Info"
    try {
        $proc = Start-Process -FilePath $spotifyExe -PassThru -WindowStyle Hidden
        for ($sec = 30; $sec -ge 1; $sec--) {
            $percent = [int](100 * (30 - $sec) / 30)
            Write-Progress -Activity "Spotify first-launch warmup" -Status "Waiting $sec s..." -PercentComplete $percent
            if ($proc.HasExited) { break }
            if (Test-FmkTaskCancellationRequested) {
                Stop-FmkProcessTree -Process $proc
                throw [System.OperationCanceledException]::new('Task canceled by user.')
            }
            Start-Sleep -Seconds 1
        }
        Write-Progress -Activity "Spotify first-launch warmup" -Completed
        if ($proc -and -not $proc.HasExited) {
            Stop-Process -Id $proc.Id -ErrorAction SilentlyContinue
        }
    }
    catch [System.OperationCanceledException] {
        throw
    }
    catch {
        Write-Log "Could not auto-launch/close Spotify: $($_.Exception.Message)" "Warn"
    }

    # ===============================
    # Prepare Spicetify Installer
    # ===============================

    Write-Log "Preparing Spicetify Installation..." "Info"

    $tempDir = $DataTemp
    $installScript = Join-Path $tempDir "Install-Spicetify.ps1"

    $scriptContent = @'
Write-Host "=== Spicetify Installer ===" -ForegroundColor Cyan
try {
    irm https://raw.githubusercontent.com/spicetify/marketplace/main/resources/install.ps1 | iex
}
catch {
    Write-Host "Error: $($_.Exception.Message)" -ForegroundColor Red
}
Write-Host "Press ENTER to close..."
Read-Host
'@

    Set-Content -Path $installScript -Value $scriptContent -Force

    # ===============================
    # Run as Standard User
    # ===============================

    $taskName = "FreeMixKit_Spicetify_User"
    $currentUser = $env:USERNAME

    Write-Log "Launching Spicetify installer as user: $currentUser..." "Info"

    $action = New-ScheduledTaskAction `
        -Execute "powershell.exe" `
        -Argument "-NoProfile -ExecutionPolicy Bypass -File `"$installScript`""

    $trigger = New-ScheduledTaskTrigger -Once -At (Get-Date).AddSeconds(2)
    $principal = New-ScheduledTaskPrincipal -UserId $currentUser -LogonType Interactive -RunLevel Limited

    try {
        Unregister-ScheduledTask -TaskName $taskName -Confirm:$false -ErrorAction SilentlyContinue
        Register-ScheduledTask -TaskName $taskName -Action $action -Trigger $trigger -Principal $principal -Force | Out-Null
        Start-ScheduledTask -TaskName $taskName

        Write-Log "Spicetify installer launched successfully." "Success"
    }
    catch {
        Write-Log "Failed to launch Spicetify installer." "Error"
    }

}

$Modules["SpotX"] = {
    $taskName = "FreeMixKit_SpotX_User"
    $currentUser = $env:USERNAME
    $spotxScript = Join-Path $DataTemp "Run-SpotX.ps1"

    $scriptContent = @'
Write-Host "=== SpotX Installer ===" -ForegroundColor Cyan
try {
    iex "& { $(iwr -useb 'https://raw.githubusercontent.com/SpotX-Official/SpotX/refs/heads/main/run.ps1') } -confirm_uninstall_ms_spoti -confirm_spoti_recomended_over -podcasts_off -block_update_on -start_spoti -new_theme -adsections_off -lyrics_stat spotify"
}
catch {
    Write-Host "SpotX failed: $($_.Exception.Message)" -ForegroundColor Red
    throw
}
Write-Host "Press ENTER to close..."
Read-Host
'@

    Set-Content -Path $spotxScript -Value $scriptContent -Force

    Write-Log "Launching SpotX as user: $currentUser..." "Info"

    $action = New-ScheduledTaskAction `
        -Execute "powershell.exe" `
        -Argument "-NoProfile -ExecutionPolicy Bypass -File `"$spotxScript`""

    $trigger = New-ScheduledTaskTrigger -Once -At (Get-Date).AddSeconds(2)
    $principal = New-ScheduledTaskPrincipal -UserId $currentUser -LogonType Interactive -RunLevel Limited

    try {
        Unregister-ScheduledTask -TaskName $taskName -Confirm:$false -ErrorAction SilentlyContinue
        Register-ScheduledTask -TaskName $taskName -Action $action -Trigger $trigger -Principal $principal -Force | Out-Null
        Start-ScheduledTask -TaskName $taskName

        Write-Log "SpotX launched successfully." "Success"
    }
    catch {
        Write-Log "Failed to launch SpotX: $($_.Exception.Message)" "Error"
        throw
    }
}

$Modules["Winhance"] = {
    $taskName = "FreeMixKit_Winhance_User"
    $currentUser = $env:USERNAME
    $winhanceScript = Join-Path $DataTemp "Run-Winhance.ps1"

    $scriptContent = @'
Write-Host "=== Winhance Launcher ===" -ForegroundColor Cyan
try {
    irm "https://get.winhance.net" | iex
}
catch {
    Write-Host "Winhance failed: $($_.Exception.Message)" -ForegroundColor Red
    throw
}
Write-Host "Press ENTER to close..."
Read-Host
'@

    Set-Content -Path $winhanceScript -Value $scriptContent -Force

    Write-Log "Launching Winhance as user: $currentUser..." "Info"

    $action = New-ScheduledTaskAction `
        -Execute "powershell.exe" `
        -Argument "-NoProfile -ExecutionPolicy Bypass -File `"$winhanceScript`""

    $trigger = New-ScheduledTaskTrigger -Once -At (Get-Date).AddSeconds(2)
    $principal = New-ScheduledTaskPrincipal -UserId $currentUser -LogonType Interactive -RunLevel Limited

    try {
        Unregister-ScheduledTask -TaskName $taskName -Confirm:$false -ErrorAction SilentlyContinue
        Register-ScheduledTask -TaskName $taskName -Action $action -Trigger $trigger -Principal $principal -Force | Out-Null
        Start-ScheduledTask -TaskName $taskName

        Write-Log "Winhance launched successfully." "Success"
    }
    catch {
        Write-Log "Failed to launch Winhance: $($_.Exception.Message)" "Error"
        throw
    }
}

$Modules["Vesktop"] = {
    try {
        $u = ((Invoke-RestMethod "https://api.github.com/repos/Vencord/Vesktop/releases/latest").assets | Where-Object name -match "Vesktop-Setup-.*\.exe$" | Select-Object -First 1).browser_download_url
        Invoke-WebRequest $u -OutFile "$DataDownloads\vesktop-setup.exe"
        Invoke-FmkWaitForProcess -FilePath "$DataDownloads\vesktop-setup.exe" | Out-Null
    }
    catch {
        Write-Log "Vesktop install failed: $($_.Exception.Message)" "Error"
        throw
    }
}
