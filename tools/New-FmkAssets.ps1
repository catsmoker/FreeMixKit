<#
.SYNOPSIS
    Generates FreeMixKit's branding assets from one master definition.

.DESCRIPTION
    Two jobs, one source of truth:

      1. The application icon. The master mark (a ten-tooth cog around the
         four-pane Windows logo) is rendered at every size Windows asks for and
         packed into a multi-resolution PNG-compressed .ico. The .ico is written to the repo
         root and the same bytes are vendored as base64 into
         src/assets/icon.ps1, so the irm | iex launch path still gets an icon.

      2. The raster brand marks that cannot be flat vector paths: marks with
         gradients, multi-part artwork or an authoring viewbox that is not
         24x24 (ZapFast, Vesktop, the combined Windows+Office identifier, and
         WinUtil's shield). They are rendered once, at 64px with transparency,
         and vendored as base64 PNG so the UI never needs a network call.

    Run from the repo root:
        powershell -NoProfile -ExecutionPolicy Bypass -File .\tools\New-FmkAssets.ps1
    Add -ContactSheet to also write old/new previews into .tmp/contact/.

    Never edit src/assets/icon.ps1 or the generated PNG entries by hand.
#>
[CmdletBinding()]
param(
    [switch]$ContactSheet,
    [string]$RepoRoot = ''
)

$ErrorActionPreference = 'Stop'
# $PSScriptRoot is not populated when this file is invoked with -File on some
# 5.1 hosts, so resolve it in the body rather than in the param default.
if (-not $RepoRoot) {
    $RepoRoot = Split-Path -Parent (Split-Path -Parent $MyInvocation.MyCommand.Path)
}
Add-Type -AssemblyName PresentationCore, PresentationFramework, WindowsBase, System.Drawing

$IconPngSize = 64
$OutDir = Join-Path $RepoRoot '.tmp/contact'
if ($ContactSheet) { New-Item -ItemType Directory -Force -Path $OutDir | Out-Null }

# ------------------------------------------------------------------------------
# The master mark, in a 24x24 grid: a ten-tooth cog around the four-pane Windows
# logo. Same geometry as FmkBrandGeometry in src/xaml/ui.xaml; the figures string
# is mirrored into src/assets/icon.ps1 as $FmkBrandFigures so a test can catch
# the two drifting apart.
#
# The panes reach into the ring band on purpose: a moat wide enough to look cosy
# at 256 px closes up and turns the mark into a blob at 16-24 px. With the panes
# rooted in the ring, the small sizes read as a cog with a cross in it, and the
# big sizes get their separation from the 1.1 unit gap between panes.
# ------------------------------------------------------------------------------
$MarkTeeth = 10
$MarkTipR = 11.0
$MarkRootR = 8.8
$MarkInnerR = 6.3
$MarkTipHalfDeg = 8.0
$MarkRootHalfDeg = 13.0
$MarkPaneSize = 5.75
$MarkPaneGap = 1.3
$MarkPaneRadius = 0.6

function New-MarkFigures {
    <#
        Cog outline (clockwise), inner hole (counter-clockwise, which punches it
        through under the Nonzero fill rule) and the four panes, as XAML path
        figures. Rounded numbers keep the string small; two decimals are well
        under a pixel at 256 px.
    #>
    param(
        [double]$Cx = 12, [double]$Cy = 12,
        [int]$Teeth = $MarkTeeth,
        [double]$TipR = $MarkTipR, [double]$RootR = $MarkRootR, [double]$InnerR = $MarkInnerR,
        [double]$TipHalfDeg = $MarkTipHalfDeg, [double]$RootHalfDeg = $MarkRootHalfDeg,
        [double]$PaneSize = $MarkPaneSize, [double]$PaneGap = $MarkPaneGap, [double]$PaneRadius = $MarkPaneRadius
    )
    $f = New-Object System.Text.StringBuilder
    function P([double]$r, [double]$a) {
        ('{0:0.##},{1:0.##}' -f ($Cx + $r * [Math]::Cos($a)), ($Cy + $r * [Math]::Sin($a)))
    }
    function Arc([double]$r, [string]$to) {
        (' A{0:0.##},{0:0.##} 0 0,1 ' -f $r) + $to
    }
    $pitch = 2 * [Math]::PI / $Teeth
    $rh = $RootHalfDeg * [Math]::PI / 180
    $th = $TipHalfDeg * [Math]::PI / 180

    [void]$f.Append('M' + (P $RootR (-[Math]::PI / 2 - $rh)))
    for ($i = 0; $i -lt $Teeth; $i++) {
        $c = -[Math]::PI / 2 + $i * $pitch
        [void]$f.Append(' L' + (P $TipR ($c - $th)))
        [void]$f.Append((Arc $TipR (P $TipR ($c + $th))))
        [void]$f.Append(' L' + (P $RootR ($c + $rh)))
        [void]$f.Append((Arc $RootR (P $RootR ($c + $pitch - $rh))))
    }
    [void]$f.Append(' Z')

    # Hub hole, counter-clockwise. Two half arcs keep it round at any scale.
    [void]$f.Append((' M{0:0.##},{1:0.##}' -f ($Cx + $InnerR), $Cy))
    [void]$f.Append((' A{0:0.##},{0:0.##} 0 1,0 {1:0.##},{2:0.##}' -f $InnerR, ($Cx - $InnerR), $Cy))
    [void]$f.Append((' A{0:0.##},{0:0.##} 0 1,0 {1:0.##},{2:0.##}' -f $InnerR, ($Cx + $InnerR), $Cy))
    [void]$f.Append(' Z')

    # Four panes: the Windows logo, inset by half the gap and rounded slightly.
    $half = $PaneGap / 2
    foreach ($sx in -1, 1) {
        foreach ($sy in -1, 1) {
            $x0 = if ($sx -lt 0) { $Cx - $half - $PaneSize } else { $Cx + $half }
            $y0 = if ($sy -lt 0) { $Cy - $half - $PaneSize } else { $Cy + $half }
            $x1 = $x0 + $PaneSize; $y1 = $y0 + $PaneSize; $r = $PaneRadius
            [void]$f.Append((' M{0:0.##},{1:0.##}' -f ($x0 + $r), $y0))
            [void]$f.Append((' L{0:0.##},{1:0.##}' -f ($x1 - $r), $y0))
            [void]$f.Append((' A{0:0.##},{0:0.##} 0 0,1 {1:0.##},{2:0.##}' -f $r, $x1, ($y0 + $r)))
            [void]$f.Append((' L{0:0.##},{1:0.##}' -f $x1, ($y1 - $r)))
            [void]$f.Append((' A{0:0.##},{0:0.##} 0 0,1 {1:0.##},{2:0.##}' -f $r, ($x1 - $r), $y1))
            [void]$f.Append((' L{0:0.##},{1:0.##}' -f ($x0 + $r), $y1))
            [void]$f.Append((' A{0:0.##},{0:0.##} 0 0,1 {1:0.##},{2:0.##}' -f $r, $x0, ($y1 - $r)))
            [void]$f.Append((' L{0:0.##},{1:0.##}' -f $x0, ($y0 + $r)))
            [void]$f.Append((' A{0:0.##},{0:0.##} 0 0,1 {1:0.##},{2:0.##}' -f $r, ($x0 + $r), $y0))
            [void]$f.Append(' Z')
        }
    }
    return $f.ToString()
}

$MarkFigures = New-MarkFigures

function Get-BrandGeometry {
    <# The mark as one frozen 24x24 geometry, parsed once per icon build. #>
    if (-not $script:FmkBrandGeometryCache) {
        $script:FmkBrandGeometryCache = [System.Windows.Media.Geometry]::Parse("F1 $MarkFigures")
    }
    return $script:FmkBrandGeometryCache
}

function New-RoundedRectGeometry {
    param([double]$X, [double]$Y, [double]$W, [double]$H, [double]$R)
    $g = New-Object System.Windows.Media.StreamGeometry
    $ctx = $g.Open()
    $ctx.BeginFigure([System.Windows.Point]::new($X + $R, $Y), $true, $true)
    $ctx.LineTo([System.Windows.Point]::new($X + $W - $R, $Y), $true, $false)
    $ctx.ArcTo([System.Windows.Point]::new($X + $W, $Y + $R), [System.Windows.Size]::new($R, $R), 0, $false, [System.Windows.Media.SweepDirection]::Clockwise, $true, $false)
    $ctx.LineTo([System.Windows.Point]::new($X + $W, $Y + $H - $R), $true, $false)
    $ctx.ArcTo([System.Windows.Point]::new($X + $W - $R, $Y + $H), [System.Windows.Size]::new($R, $R), 0, $false, [System.Windows.Media.SweepDirection]::Clockwise, $true, $false)
    $ctx.LineTo([System.Windows.Point]::new($X + $R, $Y + $H), $true, $false)
    $ctx.ArcTo([System.Windows.Point]::new($X, $Y + $H - $R), [System.Windows.Size]::new($R, $R), 0, $false, [System.Windows.Media.SweepDirection]::Clockwise, $true, $false)
    $ctx.LineTo([System.Windows.Point]::new($X, $Y + $R), $true, $false)
    $ctx.ArcTo([System.Windows.Point]::new($X + $R, $Y), [System.Windows.Size]::new($R, $R), 0, $false, [System.Windows.Media.SweepDirection]::Clockwise, $true, $false)
    $ctx.Close()
    $g.Freeze()
    return $g
}

function Get-Geometry {
    param([Parameter(Mandatory)][string]$Data)
    return [System.Windows.Media.Geometry]::Parse("F1 $Data")
}

function New-Brush {
    param([Parameter(Mandatory)][string]$Hex)
    $b = New-Object System.Windows.Media.BrushConverter
    return $b.ConvertFromString($Hex)
}

function Save-Png {
    param(
        [Parameter(Mandatory)]$Visual,
        [Parameter(Mandatory)][string]$Path,
        [int]$Size = 64
    )
    $rtb = New-Object System.Windows.Media.Imaging.RenderTargetBitmap($Size, $Size, 96, 96, [System.Windows.Media.PixelFormats]::Pbgra32)
    $rtb.Render($Visual)
    $enc = New-Object System.Windows.Media.Imaging.PngBitmapEncoder
    $enc.Frames.Add([System.Windows.Media.Imaging.BitmapFrame]::Create($rtb))
    $fs = [System.IO.File]::Create($Path)
    try { $enc.Save($fs) } finally { $fs.Close() }
    return $rtb
}

function New-IconVisual {
    <# The master badge: rounded dark tile, the cog + Windows mark, sized to $Size. #>
    param([int]$Size)

    $dv = New-Object System.Windows.Media.DrawingVisual
    $dc = $dv.RenderOpen()
    # Work in a 24 unit grid scaled to the target size.
    $scale = $Size / 24.0
    $dc.PushTransform((New-Object System.Windows.Media.ScaleTransform($scale, $scale)))

    # Bare mark at tiny sizes (a badge there eats the pixels the teeth need);
    # on the tile the mark is inset so the teeth stay clear of the rounded edge.
    $markScale = 1.0
    if ($Size -le 24) {
        $markBrush = New-Brush '#FF5964'
    }
    else {
        $badge = New-RoundedRectGeometry -X 0.5 -Y 0.5 -W 23 -H 23 -R 5.5
        $dc.DrawGeometry((New-Brush '#14161D'), $null, $badge)
        $markBrush = New-Brush '#FF5964'
        $markScale = 0.84
    }

    if ($markScale -ne 1.0) {
        $dc.PushTransform((New-Object System.Windows.Media.ScaleTransform($markScale, $markScale, 12, 12)))
    }
    $dc.DrawGeometry($markBrush, $null, (Get-BrandGeometry -Size $Size))
    if ($markScale -ne 1.0) { $dc.Pop() }

    $dc.Pop()
    $dc.Close()
    return $dv
}

function ConvertTo-Ico {
    <#
        Pack PNG frames into a PNG-compressed ICO (Vista and later). Widths of
        256 are stored as 0, per the format.
    #>
    param([Parameter(Mandatory)][string[]]$PngPaths, [Parameter(Mandatory)][string]$OutPath)

    $images = @()
    foreach ($path in $PngPaths) {
        $bytes = [System.IO.File]::ReadAllBytes($path)
        $img = [System.Drawing.Image]::FromFile($path)
        try { $w = $img.Width } finally { $img.Dispose() }
        $images += [pscustomobject]@{ Bytes = $bytes; Width = $w }
    }

    $ms = New-Object System.IO.MemoryStream
    $bw = New-Object System.IO.BinaryWriter($ms)
    $bw.Write([uint16]0)                 # reserved
    $bw.Write([uint16]1)                 # type: icon
    $bw.Write([uint16]$images.Count)

    $offset = 6 + (16 * $images.Count)
    foreach ($img in $images) {
        $dim = if ($img.Width -ge 256) { 0 } else { [byte]$img.Width }
        $bw.Write([byte]$dim)
        $bw.Write([byte]$dim)
        $bw.Write([byte]0)               # palette
        $bw.Write([byte]0)               # reserved
        $bw.Write([uint16]1)             # planes
        $bw.Write([uint16]32)            # bpp
        $bw.Write([uint32]$img.Bytes.Length)
        $bw.Write([uint32]$offset)
        $offset += $img.Bytes.Length
    }
    foreach ($img in $images) { $bw.Write($img.Bytes) }
    $bw.Flush()
    [System.IO.File]::WriteAllBytes($OutPath, $ms.ToArray())
    $bw.Dispose()
    $ms.Dispose()
    return (Get-Item -LiteralPath $OutPath).Length
}

# ------------------------------------------------------------------------------
# 1. Application icon
# ------------------------------------------------------------------------------
$sizes = @(16, 24, 32, 48, 64, 128, 256)
$tmp = Join-Path $RepoRoot '.tmp/icon'
New-Item -ItemType Directory -Force -Path $tmp | Out-Null
$pngPaths = @()

foreach ($size in $sizes) {
    $visual = New-IconVisual -Size $size
    $path = Join-Path $tmp "icon-$size.png"
    [void](Save-Png -Visual $visual -Path $path -Size $size)
    $pngPaths += $path
    if ($ContactSheet) { Copy-Item $path (Join-Path $OutDir "brand-icon-$size.png") -Force }
}

$icoPath = Join-Path $RepoRoot 'freemixkit_icon.ico'
$icoBytes = ConvertTo-Ico -PngPaths $pngPaths -OutPath $icoPath
$base64 = [Convert]::ToBase64String([System.IO.File]::ReadAllBytes($icoPath))

$iconSource = @"
# ==============================================================================
# APPLICATION WINDOW ICON
# ==============================================================================
# The FreeMixKit master mark: a ten-tooth cog around the four-pane Windows logo,
# on a rounded dark badge, at every size Windows asks for (16, 24, 32, 48, 64,
# 128, 256), PNG compressed with alpha preserved. Vendored as base64 so the window, the taskbar button and
# Alt+Tab keep the brand even on the `irm | iex` launch path, where there is no
# sibling .ico file to read.
#
# GENERATED by tools/New-FmkAssets.ps1 from the same geometry as
# FmkBrandGeometry in src/xaml/ui.xaml and the brand mark in the header. Do not
# hand-edit; change the master mark in that tool and re-run it. The root
# freemixkit_icon.ico holds the identical bytes for shortcuts and shell use.
#
# This scalar intentionally does not match the ``$FmkLogos`` entry shape that
# Compile.ps1 validates, so no build-check change is needed.

`$FmkAppIconB64 = '$base64'

# The same mark as XAML path figures, so tests can prove the header glyph and
# the window icon are drawn from one source of truth.
`$FmkBrandFigures = '$MarkFigures'
"@
[System.IO.File]::WriteAllText((Join-Path $RepoRoot 'src/assets/icon.ps1'), $iconSource, (New-Object System.Text.UTF8Encoding($false)))
Write-Host ("icon:    {0} bytes ico, {1} base64 chars" -f $icoBytes, $base64.Length)

Write-Host 'Done.'
