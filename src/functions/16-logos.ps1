# ==============================================================================
# REMOTE MARKS AND THE LOGO CACHE
# ==============================================================================
# A mark whose authentic form is raster art is not committed to the repository.
# It is downloaded on demand from the publisher's own URL (src/assets/remote.ps1)
# into the ephemeral workspace's logos folder, and drawn from there for the
# rest of the session (online or not).
#
# Rules this file keeps:
#   * the UI never waits for a network round trip: a tile draws its monogram
#     first and is repainted when the file lands;
#   * one download per mark per session, unless the cache is cleared or the
#     file is damaged (a damaged file is deleted and re-fetched);
#   * downloaded bytes are validated (magic number and size) before they are
#     written, and never executed;
#   * nothing outside the workspace logos folder is written;
#   * failures are silent to the user -- an unreachable URL leaves the
#     monogram in place.

$script:FmkLogoMemory = @{}
$script:FmkLogoPending = $null

function Get-FmkLogoCacheDir {
    <# The logo cache directory, created on demand. Never throws. #>
    $dir = $null
    try { $dir = Join-Path $DataRoot 'logos' } catch { return $null }
    if (-not $dir) { return $null }
    if (-not (Test-Path -LiteralPath $dir)) {
        try { [void](New-Item -ItemType Directory -Force -Path $dir -ErrorAction Stop) } catch { return $null }
    }
    return $dir
}

function Get-FmkLogoCacheFile {
    <# Cache path for one mark: <logos>\<id>.<format>. #>
    param([Parameter(Mandatory)][string]$Id)

    $dir = Get-FmkLogoCacheDir
    if (-not $dir) { return $null }
    $entry = $null
    if ($FmkRemoteLogos.ContainsKey($Id)) { $entry = $FmkRemoteLogos[$Id] }
    $format = 'img'
    if ($entry -and $entry.Format) { $format = [string]$entry.Format }
    $safe = ($Id -replace '[^A-Za-z0-9_.-]', '_')
    return (Join-Path $dir ("{0}.{1}" -f $safe, $format))
}

function Test-FmkImageBytes {
    <#
        The format implied by an image's first bytes, or '' when the payload is
        not an image we can draw. Guards against an HTML error page saved with
        a .png name, and against a payload far larger than any mark needs.
    #>
    param([Parameter(Mandatory)][AllowEmptyCollection()][byte[]]$Bytes)

    if (-not $Bytes -or $Bytes.Length -lt 16) { return '' }
    if ($Bytes.Length -gt 8MB) { return '' }

    if ($Bytes[0] -eq 0x89 -and $Bytes[1] -eq 0x50 -and $Bytes[2] -eq 0x4E -and $Bytes[3] -eq 0x47) { return 'png' }
    if ($Bytes[0] -eq 0xFF -and $Bytes[1] -eq 0xD8 -and $Bytes[2] -eq 0xFF) { return 'jpeg' }
    if ($Bytes[0] -eq 0x47 -and $Bytes[1] -eq 0x49 -and $Bytes[2] -eq 0x46) { return 'gif' }
    if ($Bytes[0] -eq 0x42 -and $Bytes[1] -eq 0x4D) { return 'bmp' }
    if ($Bytes[0] -eq 0 -and $Bytes[1] -eq 0 -and $Bytes[2] -eq 1 -and $Bytes[3] -eq 0) { return 'ico' }
    return ''
}

function ConvertTo-FmkLogoBitmap {
    <#
        Decodes image bytes into a frozen BitmapSource of the largest frame (an
        .ico carries several), then applies the entry's Crop when one is set, so
        an official file that pairs the symbol with the product name contributes
        only the symbol. Returns $null when the bytes cannot be drawn.
    #>
    param(
        [Parameter(Mandatory)][AllowEmptyCollection()][byte[]]$Bytes,
        [string]$Crop = '',
        [switch]$TrimWhite
    )

    $stream = $null
    try {
        $stream = New-Object System.IO.MemoryStream($Bytes, $false)
        $decoder = [System.Windows.Media.Imaging.BitmapDecoder]::Create(
            $stream,
            [System.Windows.Media.Imaging.BitmapCreateOptions]::PreservePixelFormat,
            [System.Windows.Media.Imaging.BitmapCacheOption]::OnLoad)
        if (-not $decoder -or $decoder.Frames.Count -eq 0) { return $null }

        $best = $decoder.Frames[0]
        foreach ($frame in $decoder.Frames) {
            if ($frame.PixelWidth -gt $best.PixelWidth) { $best = $frame }
        }

        $source = $best
        if ($Crop) {
            $parts = @($Crop -split ',' | ForEach-Object { [int]$_.Trim() })
            if ($parts.Count -eq 4 -and $parts[2] -gt 0 -and $parts[3] -gt 0) {
                $x = [Math]::Max(0, $parts[0]); $y = [Math]::Max(0, $parts[1])
                $w = [Math]::Min($parts[2], $best.PixelWidth - $x)
                $h = [Math]::Min($parts[3], $best.PixelHeight - $y)
                if ($w -gt 0 -and $h -gt 0) {
                    $source = New-Object System.Windows.Media.Imaging.CroppedBitmap($best, (New-Object System.Windows.Int32Rect($x, $y, $w, $h)))
                }
            }
        }

        if ($TrimWhite) { $source = ConvertTo-FmkTransparentMatte -Bitmap $source }

        if (-not $source.IsFrozen) { $source.Freeze() }
        return $source
    }
    catch { return $null }
    finally { if ($stream) { $stream.Close() } }
}

function ConvertTo-FmkTransparentMatte {
    <#
        A publisher that only offers a JPEG leaves the mark on a white matte,
        which reads as a bright box on the dark theme. Every near-white pixel
        becomes transparent; the mark itself is untouched. Only used for entries
        that ask for it with TrimWhite.
    #>
    param([Parameter(Mandatory)]$Bitmap)

    try {
        $converted = New-Object System.Windows.Media.Imaging.FormatConvertedBitmap(
            $Bitmap, [System.Windows.Media.PixelFormats]::Bgra32, $null, 0)
        $w = $converted.PixelWidth; $h = $converted.PixelHeight; $stride = $w * 4
        $pixels = New-Object byte[] ($stride * $h)
        $converted.CopyPixels($pixels, $stride, 0)

        for ($i = 0; $i -lt $pixels.Length; $i += 4) {
            $b = $pixels[$i]; $g = $pixels[$i + 1]; $r = $pixels[$i + 2]
            if ($r -gt 235 -and $g -gt 235 -and $b -gt 235) { $pixels[$i + 3] = 0 }
        }

        $result = [System.Windows.Media.Imaging.BitmapSource]::Create(
            $w, $h, 96, 96, [System.Windows.Media.PixelFormats]::Bgra32, $null, $pixels, $stride)
        $result.Freeze()
        return $result
    }
    catch { return $Bitmap }
}

function Get-FmkCachedLogo {
    <#
        The cached bitmap for one mark, from memory when already decoded, else
        from the cache file. $null when nothing usable is cached.
    #>
    param([Parameter(Mandatory)][string]$Id)

    if ($script:FmkLogoMemory.ContainsKey($Id)) { return $script:FmkLogoMemory[$Id] }

    $path = Get-FmkLogoCacheFile -Id $Id
    if (-not $path -or -not (Test-Path -LiteralPath $path)) { return $null }

    try { $bytes = [System.IO.File]::ReadAllBytes($path) }
    catch { return $null }

    if (-not (Test-FmkImageBytes -Bytes $bytes)) {
        # A half-written or non-image file is worthless; drop it so the next
        # run fetches a fresh copy instead of retrying a broken one forever.
        try { Remove-Item -LiteralPath $path -Force -ErrorAction Stop } catch { }
        return $null
    }

    $crop = ''
    $trim = $false
    if ($FmkRemoteLogos.ContainsKey($Id)) {
        $crop = [string]$FmkRemoteLogos[$Id].Crop
        $trim = [bool]$FmkRemoteLogos[$Id].TrimWhite
    }
    $bmp = ConvertTo-FmkLogoBitmap -Bytes $bytes -Crop $crop -TrimWhite:$trim
    if (-not $bmp) { return $null }

    $script:FmkLogoMemory[$Id] = $bmp
    return $bmp
}

function Test-FmkLogoCacheComplete {
    <# True when every remote mark has a cache file on disk. #>
    foreach ($id in $FmkRemoteLogos.Keys) {
        $path = Get-FmkLogoCacheFile -Id $id
        if (-not $path -or -not (Test-Path -LiteralPath $path)) { return $false }
    }
    return $true
}

function Register-FmkLogoSlot {
    <#
        Records a tile that is waiting for a downloaded mark. Handlers cannot
        close over locals, so the registry lives on $global:sync and is read
        back by Update-FmkLogoImages.
    #>
    # NB: not $Host -- that is a read-only automatic variable, and binding a
    # parameter to it fails at run time ("Cannot overwrite variable Host").
    param(
        [Parameter(Mandatory)][string]$Id,
        [Parameter(Mandatory)]$Target,
        [Parameter(Mandatory)][double]$Size
    )

    if (-not $global:sync) { return }
    if (-not $global:sync.ContainsKey('LogoSlots')) { $global:sync['LogoSlots'] = New-Object System.Collections.ArrayList }
    [void]$global:sync['LogoSlots'].Add([pscustomobject]@{ Id = $Id; Target = $Target; Size = $Size })
}

function New-FmkLogoImage {
    <# A square Image element for a cached mark, aspect preserved. #>
    param([Parameter(Mandatory)]$Bitmap, [Parameter(Mandatory)][double]$Size)

    $img = New-Object System.Windows.Controls.Image
    $img.Source = $Bitmap
    $img.Stretch = [System.Windows.Media.Stretch]::Uniform
    $img.Width = $Size
    $img.Height = $Size
    $img.HorizontalAlignment = [System.Windows.HorizontalAlignment]::Center
    $img.VerticalAlignment = [System.Windows.VerticalAlignment]::Center
    [System.Windows.Media.RenderOptions]::SetBitmapScalingMode($img, [System.Windows.Media.BitmapScalingMode]::HighQuality)
    return $img
}

function Update-FmkLogoImages {
    <#
        Repaints every waiting tile whose mark has arrived. Called on a timer by
        the boot sequence, so the window paints immediately and fills in as files
        land. Returns the number of tiles still waiting.
    #>
    $pending = 0
    try {
        if (-not $global:sync -or -not $global:sync.ContainsKey('LogoSlots')) { return 0 }
        $slots = $global:sync['LogoSlots']
        foreach ($slot in @($slots)) {
            $bmp = Get-FmkCachedLogo -Id $slot.Id
            if (-not $bmp) { $pending++; continue }
            try {
                $slot.Target.Child = (New-FmkLogoImage -Bitmap $bmp -Size $slot.Size)
                [void]$slots.Remove($slot)
            }
            catch { $pending++ }
        }
    }
    catch { }
    return $pending
}

function Invoke-FmkLogoDownloads {
    <#
        Downloads every missing mark into the cache, one at a time. Runs on a
        background runspace: no UI objects, no logging through the sync state,
        nothing that could touch the window. Each failure is ignored; the tile
        keeps its monogram.
    #>
    param([string[]]$Ids, [int]$TimeoutSeconds = 12)

    $done = 0
    foreach ($id in $Ids) {
        $entry = $null
        if ($FmkRemoteLogos.ContainsKey($id)) { $entry = $FmkRemoteLogos[$id] }
        if (-not $entry) { continue }

        $path = Get-FmkLogoCacheFile -Id $id
        if (-not $path) { continue }
        if (Test-Path -LiteralPath $path) { $done++; continue }

        foreach ($url in @($entry.Url, $entry.AltUrl)) {
            if (-not $url) { continue }
            try {
                $response = Invoke-WebRequest -Uri $url -UseBasicParsing -TimeoutSec $TimeoutSeconds `
                    -Headers @{ 'User-Agent' = 'FreeMixKit/9 (logo cache)' } -ErrorAction Stop
                $bytes = $null
                if ($response.RawContentStream) { $bytes = $response.RawContentStream.ToArray() }
                if (-not $bytes) { $bytes = [byte[]]$response.Content }
                if (-not (Test-FmkImageBytes -Bytes $bytes)) { continue }

                # Written through a temporary file so a partly written cache
                # entry can never masquerade as a valid one.
                $temp = "$path.part"
                [System.IO.File]::WriteAllBytes($temp, $bytes)
                Move-Item -LiteralPath $temp -Destination $path -Force
                $done++
                break
            }
            catch { }
        }
    }
    return $done
}

function Start-FmkLogoPrefetch {
    <#
        Kicks off the download pass for marks that are not cached yet, on its own
        runspace. Returns immediately; the UI timer in Update-FmkLogoImages picks
        the files up as they appear. Does nothing when everything is cached or the
        machine has no network.
    #>
    param($Sync)

    try {
        if (Test-FmkLogoCacheComplete) { return $false }
        if ($script:FmkLogoPending) { return $false }
        # Offline: do not queue ten doomed attempts behind twelve-second
        # timeouts. The monogram stays and the next run tries again.
        if (-not (Test-NetworkConnectivity)) { return $false }

        $libPath = $null
        try { $libPath = Get-FmkLibraryPath } catch { }
        if (-not $libPath) { return $false }

        $ids = @($FmkRemoteLogos.Keys | Where-Object {
                $path = Get-FmkLogoCacheFile -Id $_
                $path -and -not (Test-Path -LiteralPath $path)
            })
        if ($ids.Count -eq 0) { return $false }

        $rs = [runspacefactory]::CreateRunspace()
        $rs.ApartmentState = 'MTA'
        $rs.Open()
        $ps = [powershell]::Create()
        $ps.Runspace = $rs
        [void]$ps.AddScript({
                param($LibraryPath, $Ids)
                . $LibraryPath -FmkLibraryMode
                return (Invoke-FmkLogoDownloads -Ids $Ids)
            }).AddArgument($libPath).AddArgument($ids)

        $script:FmkLogoPending = @{
            PowerShell = $ps
            Runspace   = $rs
            Handle     = $ps.BeginInvoke()
        }
        return $true
    }
    catch {
        $script:FmkLogoPending = $null
        return $false
    }
}

function Test-FmkLogoPrefetchFinished {
    <# True once the background pass has ended (and cleans up its runspace). #>
    if (-not $script:FmkLogoPending) { return $true }
    try {
        if (-not $script:FmkLogoPending.Handle.IsCompleted) { return $false }
        try { [void]$script:FmkLogoPending.PowerShell.EndInvoke($script:FmkLogoPending.Handle) } catch { }
        $script:FmkLogoPending.PowerShell.Dispose()
        $script:FmkLogoPending.Runspace.Dispose()
    }
    catch { }
    $script:FmkLogoPending = $null
    return $true
}

function Stop-FmkLogoPrefetch {
    <# Disposes an in-flight background download runspace, e.g. on shutdown. #>
    if (-not $script:FmkLogoPending) { return }
    try {
        $pending = $script:FmkLogoPending
        if ($pending.PowerShell) {
            try { if ($pending.Handle) { $pending.PowerShell.Stop() } } catch { }
            try { if ($pending.Handle) { [void]$pending.PowerShell.EndInvoke($pending.Handle) } } catch { }
            try { $pending.PowerShell.Dispose() } catch { }
        }
        if ($pending.Runspace) {
            try { $pending.Runspace.Close() } catch { }
            try { $pending.Runspace.Dispose() } catch { }
        }
    }
    catch { }
    finally {
        $script:FmkLogoPending = $null
    }
}

function Reset-FmkLogoMemory {
    <# Forgets decoded bitmaps (after the cache is cleared) so tiles reload. #>
    $script:FmkLogoMemory = @{}
    $script:FmkLogoPending = $null
}
