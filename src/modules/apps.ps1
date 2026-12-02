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

        Three options, picked in the card's inline dropdown (registry
        DropdownItems; New-FmkCard parks the chosen entry's Url on $sync as
        "Selection_GenP", and this body runs on the background runspace that
        shares that synchronized state):

          original        - opens the guide in the default browser and stops.
                            Nothing is scraped, matched, downloaded or run, and
                            there is no fallback to another source.
          themythologist  - newest GitHub release of TheMythologist/GenP.
          codefloe        - newest release of RegardlessSomewhere/GenP on
                            codefloe (a Gitea instance: same API shape as
                            GitHub's, different host).

        The two release feeds are resolved at run time through their
        "latest release" endpoints, never a pinned tag, so the newest build is
        what gets downloaded. Nothing is executed before the High-risk
        confirmation on the card, and nothing is started at all once the task
        has been cancelled.

        There is no FreeMixKit-owned mirror in this list and no automatic
        fallback chain between the options: what the dropdown says is what runs.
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
            <#
                Original guide: open it and finish. The user reads the guide and
                decides what to download themselves -- no scraping, no version
                guessing, no mirror search, no automatic fallback to another
                source, and no executable started from here.
            #>
            $guideUrl = 'https://wiki.dbzer0.com/genp-guides/guide/'

            Write-Log "Opening the GenP guide in your default browser: $guideUrl" 'Info'
            Write-Log 'This option only opens the guide; it does not download or run anything.' 'Info'

            $browser = Start-FmkApplication -Target $guideUrl
            if ($browser) { try { $browser.Dispose() } catch { } }

            Write-Log 'Browser opened with the GenP guide.' 'Success'
            Set-FmkStatus 'GenP: guide opened in the browser'
            Set-FmkModuleResult -Status 'Launched' -Message 'GenP guide opened in the browser.'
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
    <#
        Four separate jobs, kept separate: is winget there, which version, what
        is upgradable, and what to change. Discovery uses `list
        --upgrade-available` (a read-only query); updates use `upgrade --all` or
        `upgrade --id <id> --exact`. Nothing is installed merely because the card
        was opened -- only the modes that say so change anything.
    #>
    $mode = [string]$global:sync['Selection_WingetUpgrade']
    if (-not $mode) { $mode = 'List' }

    $info = Get-FmkWingetInfo
    if (-not $info.Available) {
        Write-Log 'WinGet is not installed, so there is nothing to query.' 'Warn'
        Set-FmkModuleResult -Status 'Skipped' -Message 'WinGet is not installed.'
        return
    }
    if ($info.Version) { Write-Log "WinGet client $($info.Version)" 'Info' }
    if (-not $info.VersionOk -and $info.Error) {
        Write-Log "WinGet answered oddly while reporting its version: $($info.Error)" 'Warn'
    }

    Ensure-WingetInstalled

    # Client update detection (package Microsoft.AppInstaller). Reported, never
    # applied here: upgrading the client mid-task is what made a client update
    # look like a failed application update.
    $client = Get-FmkWingetClientStatus
    if ($client.UpdateReady) {
        Write-Log "WinGet client update available: $($client.Installed) -> $($client.Available) ($($client.PackageId)). Update it from Microsoft Store; this card leaves it alone." 'Info'
    }

    Set-FmkStatus 'WinGet: discovering updates'
    Set-FmkProgress -Indeterminate -Text 'WinGet: reading installed packages'
    Write-Log 'Discovering available updates...' 'Info'

    $scan = Get-FmkWingetUpdates
    if (-not $scan.Ok) {
        Write-Log "Update discovery failed: $($scan.Message)" 'Error'
        throw "WinGet could not read the update list: $($scan.Message)"
    }

    $updates = @($scan.Updates)
    # Parked for the UI, so the dropdown can offer exactly these packages.
    $global:sync['WingetUpdates'] = @($updates | ForEach-Object {
            [pscustomobject]@{
                Name = $_.Name; Id = $_.Id; Version = $_.Version
                Available = $_.Available; Source = $_.Source
            }
        })

    if ($updates.Count -eq 0) {
        Write-Log 'No updates available: every installed package is at its newest known version.' 'Success'
        Set-FmkStatus 'WinGet: nothing to update'
        Set-FmkModuleResult -Status 'NoChanges' -Message 'No updates available.'
        return
    }

    Write-Log "$($updates.Count) update(s) available:" 'Info'
    $shown = 0
    foreach ($u in $updates) {
        $shown++
        $from = if ($u.Version) { $u.Version } else { 'unknown' }
        Write-Log ("  {0,2}. {1} [{2}] {3} -> {4}" -f $shown, $u.Name, $u.Id, $from, $u.Available) 'Info'
        if ($updates.Count -gt 0) {
            Set-FmkProgress -Percent ([Math]::Min(40, [int](40 * $shown / $updates.Count))) -Text "WinGet: listed $shown of $($updates.Count)"
        }
        if (Test-FmkTaskCancellationRequested) {
            throw [System.OperationCanceledException]::new('Task canceled by user.')
        }
    }

    $pinned = @(Get-FmkWingetPinnedIds)
    $global:sync['WingetPinnedIds'] = @($pinned)
    if ($pinned.Count -gt 0) {
        Write-Log "Pinned (not updated unless unpinned): $($pinned -join ', ')" 'Muted'
    }

    if ($mode -eq 'List') {
        Write-Log 'Listing only. Pick "Upgrade all" or a specific package in the card dropdown to apply an update.' 'Info'
        Set-FmkStatus 'WinGet: update list ready'
        Set-FmkModuleResult -Status 'Success' -Message "$($updates.Count) update(s) available"
        return
    }

    if ($mode -eq 'All') {
        Set-FmkStatus 'WinGet: upgrading all packages'
        Set-FmkProgress -Percent 45 -Text 'WinGet: upgrading all packages'
        Write-Log "Upgrading $($updates.Count) package(s)..." 'Info'

        $code = Update-FmkWingetAll
        if ($code -ne 0) {
            # Non-zero after --all usually means some packages failed; the
            # re-scan below is what decides, not the code alone.
            Write-Log "winget upgrade --all exited $code ($(Get-FmkWingetExitText -Code $code))." 'Warn'
        }

        Set-FmkStatus 'WinGet: checking what remains'
        Set-FmkProgress -Percent 85 -Text 'WinGet: verifying results'
        $after = Get-FmkWingetUpdates -Refresh
        # Assignment from an if-expression unrolls a one-element array, so the
        # list is materialised explicitly: .Count on a scalar is $null.
        $remaining = @()
        if ($after.Ok) { $remaining = @($after.Updates) }
        $remainingIds = @($remaining | ForEach-Object { $_.Id })

        if ($remaining.Count -eq 0) {
            Write-Log "Upgrade finished: all $($updates.Count) package(s) are now current." 'Success'
            Set-FmkStatus 'WinGet: all packages updated'
            try { $Script:ModuleExecutionContext['PreviousState'] = "$($updates.Count) package(s) updated" } catch { }
            if ($code -ne 0) {
                # exit != 0 but nothing left to do: report success with the note
                Write-Log "The non-zero exit was not a failure of the update run (see above)." 'Info'
            }
            return
        }

        $doneCount = @($updates | Where-Object { $remainingIds -notcontains $_.Id }).Count
        Write-Log "$doneCount of $($updates.Count) package(s) updated; still pending:" 'Warn'
        foreach ($u in $remaining) {
            $why = if ($pinned -contains $u.Id) { 'pinned' } else { 'not updated' }
            Write-Log ("  - {0} [{1}] -> {2} ({3})" -f $u.Name, $u.Id, $u.Available, $why) 'Warn'
        }
        try { $Script:ModuleExecutionContext['PreviousState'] = "$doneCount of $($updates.Count) updated" } catch { }
        if ($doneCount -eq 0) {
            throw "No package was updated. $($remaining.Count) still pending (see output)."
        }
        Set-FmkModuleResult -Status 'Partial' -Message "$doneCount of $($updates.Count) updated, $($remaining.Count) still pending"
        return
    }

    if ($mode -eq 'Selected') {
        <#
            Exactly the packages the chooser handed over, one at a time, so each
            result is attributable and a cancellation stops between packages.
            The ids came from discovery, so they are exact ids and sources.
        #>
        $wanted = @()
        try { $wanted = @($global:sync['Selection_WingetIds']) } catch { $wanted = @() }
        if ($wanted.Count -eq 0) { throw 'No packages were selected for update.' }

        $targets = @($updates | Where-Object { $wanted -contains $_.Id })
        if ($targets.Count -eq 0) {
            throw 'None of the selected packages are still in the update list. Run the check again.'
        }
        if ($targets.Count -ne $wanted.Count) {
            Write-Log ("Only {0} of {1} selected package(s) are still updatable." -f $targets.Count, $wanted.Count) 'Warn'
        }

        $okCount = 0
        $failed = @()
        $index = 0
        foreach ($target in $targets) {
            $index++
            if (Test-FmkTaskCancellationRequested) {
                throw [System.OperationCanceledException]::new('Task canceled by user.')
            }
            Set-FmkStatus "Updating $index/$($targets.Count): $($target.Name)"
            Set-FmkProgress -Percent ([int](10 + 70 * ($index - 1) / $targets.Count)) -Text "Updating $($target.Id)"
            Write-Log ("({0}/{1}) {2} [{3}] -> {4}" -f $index, $targets.Count, $target.Name, $target.Id, $target.Available) 'Info'

            $code = Update-FmkWingetPackage -Id $target.Id -Source $target.Source
            if ($code -eq 0) {
                $okCount++
                Write-Log ("  updated: {0}" -f $target.Id) 'Success'
            }
            elseif ($code -eq -1978335189) {
                Write-Log ("  skipped: {0} reports no applicable update" -f $target.Id) 'Warn'
            }
            else {
                $failed += $target.Id
                Write-Log ("  failed: {0} ({1})" -f $target.Id, (Get-FmkWingetExitText -Code $code)) 'Error'
            }
        }

        # Refresh the shared collection so both the panel and the chooser show
        # what is actually left, not what was planned.
        Set-FmkStatus 'WinGet: verifying results'
        Set-FmkProgress -Percent 90 -Text 'WinGet: verifying results'
        $after = Get-FmkWingetUpdates -Refresh
        $remaining = @()
        if ($after.Ok) { $remaining = @($after.Updates) }
        $global:sync['WingetUpdates'] = @($remaining | ForEach-Object {
                [pscustomobject]@{ Name = $_.Name; Id = $_.Id; Version = $_.Version; Available = $_.Available; Source = $_.Source }
            })

        $summary = "{0} of {1} package(s) updated" -f $okCount, $targets.Count
        if ($failed.Count -gt 0) { $summary += "; failed: " + ($failed -join ', ') }
        if ($remaining.Count -gt 0) { $summary += "; still pending: $($remaining.Count)" }

        Write-Log ("Update finished: " + $summary + ".") $(if ($failed.Count -gt 0) { 'Warn' } else { 'Success' })
        try { $Script:ModuleExecutionContext['PreviousState'] = $summary } catch { }

        if ($okCount -eq 0 -and $failed.Count -gt 0) { throw "No package could be updated. $summary" }
        if ($failed.Count -gt 0) {
            Set-FmkModuleResult -Status 'Partial' -Message $summary
            return
        }
        Set-FmkModuleResult -Status 'Success' -Message $summary
        return
    }

    # Single package. The dropdown's per-package entries put the exact id in
    # the mode slot itself, so that is read first; "Upgrade selected package"
    # (Url='Single') reads the separately parked selection instead.
    $target = $null
    if ($mode -and $mode -notin @('List', 'All', 'Single')) { $target = $mode }
    if (-not $target) {
        try { $target = $global:sync['Selection_WingetPackage'] } catch { $target = $null }
    }
    if (-not $target) {
        throw "No package selected. Run 'List available updates' first, then pick a package in the dropdown."
    }
    $match = @($updates | Where-Object { $_.Id -eq $target }) | Select-Object -First 1
    if (-not $match) {
        throw "Package '$target' is not in the current update list. Run 'List available updates' again."
    }

    Set-FmkStatus "WinGet: updating $($match.Name)"
    Set-FmkProgress -Percent 50 -Text "WinGet: updating $($match.Id)"
    Write-Log "Updating $($match.Name) [$($match.Id)] to $($match.Available)..." 'Info'

    $code = Update-FmkWingetPackage -Id $match.Id -Source $match.Source
    if ($code -ne 0 -and $code -ne -1978335189) {
        Write-Log "winget upgrade --id $($match.Id) exited $code ($(Get-FmkWingetExitText -Code $code))." 'Warn'
    }

    Set-FmkStatus 'WinGet: verifying the update'
    $after = Get-FmkWingetUpdates -Refresh
    $still = if ($after.Ok) { @($after.Updates | Where-Object { $_.Id -eq $match.Id }) } else { @() }
    if ($still.Count -eq 0) {
        Write-Log "$($match.Name) is now current." 'Success'
        Set-FmkStatus "WinGet: $($match.Name) updated"
        try { $Script:ModuleExecutionContext['PreviousState'] = "$($match.Name) updated" } catch { }
        return
    }
    throw "$($match.Name) is still listed as upgradable after the update attempt (exit $code). Review the output above."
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
