# ==============================================================================
# UI THEME SYSTEM
# ==============================================================================
# One palette table, two themes, and one switcher. Every brush in ui.xaml is
# declared as Color="%%FmkToken%%"; Get-FmkThemedXaml substitutes the hex values
# into the raw XAML text before XamlReader.Parse, so a newly opened window is
# born with its final colors and no brush is ever written during layout.
#
# Switching at run time is a separate, supported path: Set-FmkLiveTheme replaces
# the brush resources in place. That works because the brushes come from
# DynamicResource, not StaticResource -- the replacement re-resolves every
# reference. Two things made this look impossible in an earlier pass and both
# were wrong:
#   * writing a *colour string* into the dictionary throws ("'#FF101116' is not a
#     valid value for property 'Background'"). Writing a SolidColorBrush object
#     is fine, which is all this does.
#   * local values assigned from PowerShell (a TextBlock's Foreground set in a
#     card factory) do not follow a resource swap, so the card pages are rebuilt
#     after a switch and the log keeps a colour map to repaint itself.
#
# Tokens are grouped by role, never by widget, so a control is never the reason
# a colour exists.
#
# Fonts are shipped by Windows on every supported build and referenced by a
# fallback chain, so the UI never needs a network call or a system-wide install:
#   headings -> Bahnschrift (a DIN-style variable face, distinctive without
#               being decorative), falling back to Segoe UI Semibold
#   body     -> Segoe UI
#   mono     -> Cascadia Mono, falling back to Consolas
# See $FmkFonts below; the same three families are used in the XAML.

$FmkThemes = @{
    Dark = [ordered]@{
        # --- surfaces ---------------------------------------------------------
        FmkBg            = '#101116'   # window canvas
        FmkBgAlt         = '#171921'   # header, sidebar, toolbars
        FmkCard          = '#1C1E27'   # card / tile surface
        FmkCardHover     = '#252833'   # hover and elevated surface
        FmkBorder        = '#303441'   # 1px separators and card edges
        FmkLogBg         = '#0B0C10'   # output pane, darker than the canvas
        FmkOverlay       = '#CC0B0C10' # task overlay scrim (~80%)
        # --- text -------------------------------------------------------------
        FmkFg            = '#F5F5F7'
        FmkFgMuted       = '#A3A3AF'
        FmkLabel         = '#8FB8FF'   # section headings
        # --- interaction ------------------------------------------------------
        FmkAccent        = '#22386B'   # primary action fill
        FmkAccentHover   = '#2C4A8A'
        FmkAccentFg      = '#F7F8FA'
        FmkSelect        = '#6E93D6'   # selection border / active outline
        FmkSelectBg      = '#26355C'   # selection fill
        FmkSelectFg      = '#F5F5F7'
        FmkFocus         = '#8FB8FF'   # keyboard focus ring
        # --- brand ------------------------------------------------------------
        # Crimson is the FreeMixKit identity, used for the wordmark accent, the
        # busy indicator and the brand mark. Deliberately NOT the general action
        # colour: an ordinary "Install" button must not look like a warning.
        FmkBrand         = '#FF5964'
        FmkBrandDeep     = '#B91C35'
        # --- chrome -----------------------------------------------------------
        FmkTipBg         = '#252833'
        FmkTipFg         = '#F5F5F7'
        FmkScrollThumb      = '#3A3F4E'
        FmkScrollThumbHover = '#4E5567'
        # --- semantic outcomes (aligned with the risk badges) -----------------
        FmkRiskLow       = '#4CC38A'   # success
        FmkRiskMed       = '#E3A008'   # warning / cancellation
        FmkRiskHigh      = '#F0646C'   # error
    }
    Light = [ordered]@{
        # A genuine light palette: soft paper surfaces, blue action colour,
        # crimson only for brand. Not an inversion of the dark theme.
        FmkBg            = '#F4F5F8'
        FmkBgAlt         = '#E9ECF2'
        FmkCard          = '#FFFFFF'
        FmkCardHover     = '#EDF1F7'
        FmkBorder        = '#D2D8E3'
        FmkLogBg         = '#FFFFFF'
        FmkOverlay       = '#C8E9ECF2'
        FmkFg            = '#171A23'
        FmkFgMuted       = '#5A6272'
        FmkLabel         = '#2F55BD'
        FmkAccent        = '#345CC7'
        FmkAccentHover   = '#294BA6'
        FmkAccentFg      = '#FFFFFF'
        FmkSelect        = '#345CC7'
        FmkSelectBg      = '#DCE5FA'
        FmkSelectFg      = '#15265C'
        FmkFocus         = '#345CC7'
        FmkBrand         = '#B91C35'
        FmkBrandDeep     = '#8E1529'
        FmkTipBg         = '#171A23'
        FmkTipFg         = '#F5F5F7'
        FmkScrollThumb      = '#B9C1CE'
        FmkScrollThumbHover = '#98A2B3'
        FmkRiskLow       = '#1A7F37'
        FmkRiskMed       = '#9A6400'
        FmkRiskHigh      = '#C22F3A'
    }
}

# Selector values, in display order. "System" follows Windows' app-mode setting
# and is resolved through Resolve-FmkTheme.
$FmkThemeChoices = @('Dark', 'Light', 'System')

# Same three families as the XAML declarations, exposed for code that builds
# controls at run time (dialogs, the busy overlay's brand mark).
$FmkFonts = @{
    Heading = 'Bahnschrift, Segoe UI Semibold, Segoe UI'
    Body    = 'Segoe UI'
    Mono    = 'Cascadia Mono, Consolas'
}

function Get-FmkSystemTheme {
    <#
        Windows' own app-mode preference. AppsUseLightTheme lives per user,
        outside any policy scope, and defaults to dark when absent (the value
        did not exist before Windows 10 1809). Any failure answers Dark, which
        is FreeMixKit's own default.
    #>
    try {
        $key = 'HKCU:\Software\Microsoft\Windows\CurrentVersion\Themes\Personalize'
        $value = Get-ItemProperty -Path $key -Name 'AppsUseLightTheme' -ErrorAction Stop
        if ($null -ne $value.AppsUseLightTheme -and [int]$value.AppsUseLightTheme -eq 1) { return 'Light' }
    }
    catch { }
    return 'Dark'
}

function Resolve-FmkTheme {
    <# Maps a stored choice (Dark/Light/System) to the palette actually used. #>
    param([string]$Name = 'Dark')
    if ($Name -eq 'System') { return (Get-FmkSystemTheme) }
    if ($FmkThemes.ContainsKey($Name)) { return $Name }
    return 'Dark'
}

function Get-FmkThemedXaml {
    <#
        Returns the window XAML with every percent-wrapped placeholder replaced
        by the hex value for the requested theme. Call this immediately before
        XamlReader.Parse; the window is then born with its final colors.

        A missing token is a build-time mistake, so this throws rather than
        letting XamlReader report it as a syntax error somewhere unrelated.
    #>
    param(
        [Parameter(Mandatory)][string]$Xaml,
        [Parameter(Mandatory)][string]$Theme
    )

    $resolved = Resolve-FmkTheme -Name $Theme
    $palette = $FmkThemes[$resolved]
    $result = $Xaml

    foreach ($key in $palette.Keys) {
        $result = $result.Replace("%%$key%%", $palette[$key])
    }

    $leftover = @([regex]::Matches($result, '%%([A-Za-z0-9_]+)%%') |
            ForEach-Object { $_.Groups[1].Value } |
            Select-Object -Unique)

    if ($leftover.Count -gt 0) {
        throw "ui.xaml uses palette token(s) the '$resolved' theme does not define: $($leftover -join ', ')"
    }

    return $result
}

function Set-FmkLiveTheme {
    <#
        Applies a palette to the running window without a restart.

        Replacing a SolidColorBrush resource re-resolves every DynamicResource
        reference, so styles, templates, popups and triggers all follow. Values
        that were copied into local properties from PowerShell do not, which is
        why the card pages are rebuilt and the log is repainted afterwards.

        Returns $true when the theme actually changed.
    #>
    param(
        [Parameter(Mandatory)]$Sync,
        [Parameter(Mandatory)][string]$Name
    )

    $window = $Sync.FmkWindow
    if (-not $window) { return $false }

    $resolved = Resolve-FmkTheme -Name $Name
    $palette = $FmkThemes[$resolved]
    $previous = $null
    if ($Sync.EffectiveTheme -and $FmkThemes.ContainsKey([string]$Sync.EffectiveTheme)) {
        $previous = $FmkThemes[[string]$Sync.EffectiveTheme]
    }

    # Build the old-colour -> new-colour map first: once the resources are
    # replaced, the log's runs still hold brushes carrying the old colours.
    $colorMap = @{}
    if ($previous) {
        foreach ($key in $palette.Keys) {
            $old = [string]$previous[$key]
            if ($old -and $old -ne [string]$palette[$key]) { $colorMap[$old.ToUpperInvariant()] = [string]$palette[$key] }
        }
    }

    foreach ($key in $palette.Keys) {
        $color = [System.Windows.Media.ColorConverter]::ConvertFromString($palette[$key])
        $window.Resources[$key] = [System.Windows.Media.SolidColorBrush]::new($color)
    }

    $Sync.Theme = $Name
    $Sync.EffectiveTheme = $resolved
    $Sync.IsLightTheme = ($resolved -eq 'Light')

    # Local values copied from the resource dictionary must be refreshed by
    # rebuilding the surfaces that own them.
    try { Repaint-FmkLogColors -Sync $Sync -ColorMap $colorMap } catch { }
    try { Build-FmkCards -Sync $Sync } catch { }
    try { Set-FmkTitleBar -Window $window -Dark (-not $Sync.IsLightTheme) } catch { }
    try { Update-FmkViewControls -Category $Sync.ActiveCategory -Sync $Sync } catch { }

    return $true
}

function Repaint-FmkLogColors {
    <#
        Rewrites the foreground of every log run whose brush colour appears in
        the palette map, so the existing output stays legible after a switch.
        Runs whose colour is not in the map (an ad-hoc brush) are left alone.
    #>
    param([Parameter(Mandatory)]$Sync, [Parameter(Mandatory)][hashtable]$ColorMap)

    if (-not $ColorMap -or $ColorMap.Count -eq 0) { return }
    $box = $Sync.LogBox
    if (-not $box) { return }

    foreach ($block in $box.Document.Blocks) {
        if (-not ($block -is [System.Windows.Documents.Paragraph])) { continue }
        foreach ($inline in $block.Inlines) {
            if (-not ($inline -is [System.Windows.Documents.Run])) { continue }
            $brush = $inline.Foreground
            if (-not ($brush -is [System.Windows.Media.SolidColorBrush])) { continue }
            $hex = '#{0:X2}{1:X2}{2:X2}' -f $brush.Color.R, $brush.Color.G, $brush.Color.B
            if ($ColorMap.ContainsKey($hex)) {
                $inline.Foreground = [System.Windows.Media.SolidColorBrush]::new(
                    [System.Windows.Media.ColorConverter]::ConvertFromString($ColorMap[$hex]))
            }
        }
    }
}

function Get-FmkBrush {
    <# Convenience lookup for colors the registry supplies at runtime (risk badges). #>
    param([Parameter(Mandatory)][string]$Key)
    $window = $null
    if ($global:sync) { $window = $global:sync.FmkWindow }
    if ($window -and $window.Resources.Contains($Key)) {
        return $window.Resources[$Key]
    }
    return [System.Windows.Media.Brushes]::Gray
}
