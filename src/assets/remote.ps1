# ==============================================================================
# REMOTE LOGO SOURCES
# ==============================================================================
# Official marks that exist only as raster art. They are not stored in the
# repository: each entry names the publisher's own stable URL, and the app
# downloads it on demand into the ephemeral workspace's logos folder for the
# rest of the session. Nothing here is a search-engine thumbnail, a hotlink
# farm or a temporary link.
#
# Fields:
#   Url      HTTPS source. Must answer with an image, not an HTML page.
#   AltUrl   A second verified source, used only when Url fails.
#   Format   png, jpeg, ico -- checked against the bytes that actually arrive.
#   Crop     Optional 'x,y,w,h' in source pixels, for an official file that
#            carries the product name next to the symbol. Only the symbol is
#            drawn.
#   TrimWhite  Turns the JPEG white matte into transparency, for a publisher
#            asset that is only published with a white background.
#   Source   Provenance, quoted in docs/ASSETS.md and the verification table.
#
# A mark with a faithful vector form belongs in src/assets/logos.ps1 instead.
# This table is the fallback for marks whose real identity is a raster icon.

$FmkRemoteLogos = @{
    'App_WinUtil' = @{
        Url    = 'https://raw.githubusercontent.com/ChrisTitusTech/winutil/main/docs/src/assets/branding/navlogo.png'
        Format = 'png'
        Crop   = '8,0,40,59'
        Source = 'ChrisTitusTech/winutil docs branding (shield emblem, cropped)'
    }
    'App_OptimizerDuck' = @{
        Url    = 'https://raw.githubusercontent.com/itsfatduck/optimizerDuck/master/optimizerDuck/Resources/Images/Duck.png'
        AltUrl = 'https://raw.githubusercontent.com/itsfatduck/optimizerDuck/master/optimizerDuck/Logo.ico'
        Format = 'png'
        Source = "optimizerDuck repository, Resources/Images/Duck.png"
    }
    'App_Spicetify' = @{
        Url    = 'https://spicetify.app/images/spicetify.png'
        AltUrl = 'https://spicetify.app/images/favicon.ico'
        Format = 'png'
        Source = 'spicetify.app, the project site (flame mark with the three arcs)'
    }
    'App_Winhance' = @{
        Url    = 'https://raw.githubusercontent.com/memstechtips/Winhance/main/src/Winhance.UI/Assets/AppIcons/winhance-rocket.png'
        Format = 'png'
        Source = 'memstechtips/Winhance, Winhance.UI/Assets/AppIcons'
    }
    'App_BCUninstaller' = @{
        Url    = 'https://raw.githubusercontent.com/Klocman/Bulk-Crap-Uninstaller/master/installer/assets/logo.ico'
        Format = 'ico'
        Source = 'Klocman/Bulk-Crap-Uninstaller, installer/assets/logo.ico'
    }
    'Dev_DirectX' = @{
        Url       = 'https://raw.githubusercontent.com/wiki/Microsoft/DirectXMath/X_jpg.jpg'
        Format    = 'jpeg'
        TrimWhite = $true
        Source = "Microsoft's own DirectXMath repository wiki (X mark)"
    }
    'Dev_FileConverter' = @{
        Url    = 'https://raw.githubusercontent.com/Tichau/FileConverter/master/Application/FileConverter/Resources/ApplicationIcon.ico'
        Format = 'ico'
        Source = 'Tichau/FileConverter, Resources/ApplicationIcon.ico'
    }
    'App_MemReduct' = @{
        Url    = 'https://raw.githubusercontent.com/henrypp/memreduct/master/src/res/100.ico'
        Format = 'ico'
        Source = 'henrypp/memreduct, src/res/100.ico'
    }
    'App_WinMemoryCleaner' = @{
        Url    = 'https://raw.githubusercontent.com/IgorMundstein/WinMemoryCleaner/main/src/Resources/Images/win-memory-cleaner.ico'
        Format = 'ico'
        Source = 'IgorMundstein/WinMemoryCleaner, src/Resources/Images'
    }
    'App_IDM' = @{
        Url    = 'https://www.internetdownloadmanager.com/favicon.ico'
        AltUrl = 'https://www.internetdownloadmanager.com/register/IDMlib/images/idman_logos.png'
        Format = 'ico'
        Source = "internetdownloadmanager.com's own site icon"
    }
    'Dev_XNA' = @{
        Url    = 'https://commons.wikimedia.org/wiki/Special:FilePath/Microsoft_XNA_logo.svg?width=512'
        Format = 'png'
        Crop   = '8,4,360,364'
        Source = 'Microsoft XNA mark, Wikimedia Commons FilePath render (wordmark cropped to the X)'
    }
}
