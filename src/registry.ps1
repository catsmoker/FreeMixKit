# ==============================================================================
# MODULE REGISTRATION
# ==============================================================================
# Single source of truth for labels, descriptions, risk, and UI placement.
# Category = sidebar entry, Group = section heading within that page.
#
# The split between Software and Utilities, applied throughout:
#   Software   - standalone applications you install and then use.
#   Utilities  - tools for managing, optimising, configuring, or maintaining
#                the system itself.
# Activation and About keep their own categories: Activation is where the
# licensing entries live, About is product info and support, not software.

# Risk ratings: None = no warning warranted (no badge). Low/Medium/High carry
# RiskReason plus dimensions; only Medium/High draw a badge. See
# src/functions/08-risk.ps1 for level criteria. Reviewed 2026-10-16 against the
# module bodies in src/modules/ and the linked publishers. No audit is claimed.

# --- System -------------------------------------------------------------------
Register-Module "CleanSystem" "System Cleanup" "Scans and removes safe disposable files, then reports what was reclaimed." $Modules["CleanSystem"] "None" @{
    Category    = "System"
    Group       = "Cleanup & Repair"
    ActionLabel = "Run"
    Logo        = "Tool_Cleanup"
    DropdownItems = @(
        @{ Name = "Standard cleanup (recommended)"; Url = "Standard" }
        @{ Name = "Standard + Prefetch (optional)"; Url = "WithPrefetch" }
    )
}

Register-Module "SystemRepair" "System Repair" "Runs DISM component-store repair and SFC integrity scan with live output." $Modules["SystemRepair"] "Low" @{
    Category       = "System"
    Group          = "Cleanup & Repair"
    ActionLabel    = "Run"
    Logo           = "Tool_Repair"
    # One card, four documented operations. The value parked on the sync
    # hashtable is the first entry's Url, read by the module body as its mode.
    DropdownItems  = @(
        @{ Name = "Complete repair (DISM + SFC)"; Url = "Full" }
        @{ Name = "DISM repair (RestoreHealth)"; Url = "DISM" }
        @{ Name = "DISM health scan (ScanHealth)"; Url = "Scan" }
        @{ Name = "SFC scan (/scannow)"; Url = "SFC" }
        @{ Name = "Quick health check (CheckHealth)"; Url = "Quick" }
    )
    RiskReason     = "Official Microsoft repair tools; slow, admin, touches system files."
    RiskTechnical  = "Low: SFC/DISM are inbox repair tools with predictable behavior."
    RiskSource     = "High confidence: inbox Windows tools, no download."
    RiskPrivacy    = "None identified."
    RiskLicense    = "None."
    RiskPrivileges = "Requires admin; modifies protected system files."
    RiskReviewed   = "2026-10-16"
}

Register-Module "MalwareScan" "Malware Scan" "Runs MRT, then downloads and runs Kaspersky Virus Removal Tool (KVRT)." $Modules["MalwareScan"] "Low" @{
    RequiresNetwork = $true
    Category        = "System"
    Group           = "Cleanup & Repair"
    ActionLabel     = "Run"
    Logo            = "Tool_Malware"
    RiskReason      = "Downloads and runs KVRT scanner with admin rights."
    RiskTechnical   = "Low: MRT is inbox; KVRT is a vendor scanner, well-understood behavior."
    RiskSource      = "Medium-high: MRT inbox; KVRT from Kaspersky dev-builds host."
    RiskPrivacy     = "Low: on-demand scanner; scan results stay local unless shared."
    RiskLicense     = "None."
    RiskPrivileges  = "Requires admin; full-system scan."
    RiskEvidence    = "https://devbuilds.s.kaspersky-labs.com/kvrt/latest/full/kvrt.exe"
    RiskReviewed    = "2026-10-16"
}

Register-Module "SystemReport" "System Report" "Collects the full hardware and Windows report and saves it on your desktop." $Modules["SystemReport"] "None" @{
    Category    = "System"
    Group       = "Cleanup & Repair"
    ActionLabel = "Run"
    Logo        = "Tool_Report"
}

# WinGet Upgrade is a header action, not a card: it updates the applications
# already installed rather than offering one to install, so it has no Category
# and no page renders it. The registration stays because the header button uses
# exactly this metadata (risk, verify hook, label) through Invoke-FmkModule.
Register-Module "WingetUpgrade" "WinGet Upgrade" "Lists available WinGet updates and installs the ones you select." $Modules["WingetUpgrade"] "Low" @{
    RequiresNetwork = $true
    ActionLabel     = "Run"
    Logo            = "Tool_Windows"
    DropdownItems   = @(
        @{ Name = "List available updates"; Url = "List" }
        @{ Name = "Upgrade all available"; Url = "All" }
        @{ Name = "Upgrade selected package"; Url = "Single" }
    )
    Verify          = { [bool](Get-Command winget -ErrorAction SilentlyContinue) }
    RiskReason      = "Applies available package updates; one bad update can break a workflow."
    RiskTechnical   = "Low-medium: official WinGet upgrade path; broad blast radius."
    RiskSource      = "High confidence: WinGet itself."
    RiskPrivacy     = "None identified."
    RiskLicense     = "None."
    RiskPrivileges  = "Requires admin for machine-scope packages."
    RiskReviewed    = "2026-10-16"
}

# --- Activation ---------------------------------------------------------------
# MAS/IAS/GenP are High because of licensing impact plus remote-code and
# provenance concerns, each documented separately below. High is never assigned
# for licensing alone; the technical and source dimensions carry the rating.
Register-Module "MAS" "Activate Windows & Office" "Runs MAS (Microsoft Activation Scripts) to activate Windows and Office." $Modules["MAS"] "High" @{
    Category       = "Activation"
    Group          = "Microsoft"
    ActionLabel    = "Run"
    Logo           = "Tool_Windows"
    ConfirmMessage = "MAS activates Windows/Office outside Microsoft licensing.`nThis may violate license terms or local law, modifies licensing state, requires admin, and runs remote code from get.activated.win.`nContinue only where legal and at your own risk."
    RiskReason     = "Bypasses Microsoft licensing; runs remote activation code as admin."
    RiskTechnical  = "High: modifies licensing/activation state; remote script execution."
    RiskSource     = "Medium: well-known open project, but fetched live over HTTPS at run time."
    RiskPrivacy    = "Low: no exfiltration identified; activation traffic to Microsoft/remote host."
    RiskLicense    = "High: use outside Microsoft terms may violate license or law."
    RiskPrivileges = "Requires admin; system-wide licensing changes."
    RiskEvidence   = "https://github.com/massgravel/Microsoft-Activation-Scripts"
    RiskReviewed   = "2026-10-16"
}

Register-Module "IAS" "Activate IDM" "Activates Internet Download Manager (IDM)." $Modules["IAS"] "High" @{
    Category       = "Activation"
    Group          = "Other"
    ActionLabel    = "Run"
    Logo           = "App_IDM"
    ConfirmMessage = "IAS activates IDM outside its license terms.`nThis may violate the IDM license or local law and runs remote code. Continue only where legal and at your own risk."
    RiskReason     = "Bypasses IDM licensing; runs remote activation code."
    RiskTechnical  = "High: modifies licensed app state; remote script execution."
    RiskSource     = "Medium-high: fetched live from hanmaoye/IDM-Activation-Script GitHub at run time."
    RiskPrivacy    = "Low: no exfiltration identified."
    RiskLicense    = "High: use outside IDM terms may violate license or law."
    RiskPrivileges = "Requires admin."
    RiskEvidence   = "https://github.com/hanmaoye/IDM-Activation-Script"
    RiskReviewed   = "2026-11-04"
}

# Moved from Software: the Adobe entries are licensing/activation work, not
# standalone applications. AdobeUninstall came along because splitting the two
# Adobe entries across two tabs would leave a one-member "Adobe" group behind in
# Software; see the session report for why that call was made.
Register-Module "AdobeCC" "Adobe Creative Cloud" "Installs Adobe Creative Cloud via Winget." $Modules["AdobeCC"] "Low" @{
    RequiresNetwork = $true
    Category        = "Activation"
    Group           = "Adobe"
    ActionLabel     = "Install"
    Logo            = "App_AdobeCC"
    RiskReason      = "Official Adobe installer via Winget; large download."
    RiskTechnical   = "Low: official vendor installer."
    RiskSource      = "High confidence: Adobe official package via Winget."
    RiskPrivacy     = "Low: standard Adobe telemetry per their privacy policy."
    RiskLicense     = "None: installs trial; requires valid subscription."
    RiskPrivileges  = "Requires admin; installs system-wide."
    RiskEvidence    = "https://creativecloud.adobe.com/apps/download/creative-cloud"
    RiskReviewed    = "2026-10-16"
}

Register-Module "GenP" "GenP (Adobe Patcher)" "Opens the original guide in your browser, or downloads and runs the latest build from a release feed you pick. Nothing is downloaded or run unless you pick a feed." $Modules["GenP"] "High" @{
    RequiresNetwork = $true
    Category        = "Activation"
    Group           = "Adobe"
    ActionLabel     = "Run"
    Logo            = "GenP"
    ConfirmMessage  = "GenP patches Adobe apps outside Adobe licensing.`nThis may violate Adobe terms or local law. Builds come from community mirrors and release feeds (unverified executables) and patching requires admin. Continue only where legal and at your own risk."
    # Drives the inline dropdown on the card (New-FmkCard). The selected
    # entry's Url is parked on $sync as "Selection_GenP" and read back by the
    # module body; the three values are source keys, not links. The two
    # release feeds resolve their latest release at run time.
    DropdownItems   = @(
        @{ Name = 'Original guide (browser)'; Url = 'original' }
        @{ Name = 'TheMythologist (GitHub)'; Url = 'themythologist' }
        @{ Name = 'codefloe (community)'; Url = 'codefloe' }
    )
    RiskReason      = "Unverified GenP executable from mirrors or release feeds; patches Adobe licensing."
    RiskTechnical   = "High: runs an unverified third-party patcher that modifies installed Adobe software."
    RiskSource      = "Low-medium: community mirrors and third-party release feeds, executable provenance varies per release."
    RiskPrivacy     = "Unknown: closed patcher; no independent audit claimed."
    RiskLicense     = "High: use outside Adobe terms may violate license or law."
    RiskPrivileges  = "Requires admin; modifies installed applications."
    RiskEvidence    = "https://wiki.dbzer0.com/genp-guides/guide/ | https://github.com/TheMythologist/GenP/releases | https://codefloe.com/RegardlessSomewhere/GenP/releases"
    RiskReviewed    = "2026-11-26"
}

Register-Module "AdobeUninstall" "Adobe Uninstall" "Downloads and launches Adobe's official Creative Cloud Cleaner Tool." $Modules["AdobeUninstall"] "Low" @{
    RequiresNetwork = $true
    Category        = "Activation"
    Group           = "Adobe"
    ActionLabel     = "Download"
    Logo            = "App_AdobeUninstall"
    RiskReason      = "Official Adobe removal tool; removes Creative Cloud components."
    RiskTechnical   = "Low: vendor cleaner with predictable removal behavior."
    RiskSource      = "High confidence: Adobe official cleaner host."
    RiskPrivacy     = "None identified."
    RiskLicense     = "None."
    RiskPrivileges  = "Requires admin; removes installed software."
    RiskEvidence    = "https://swupmf.adobe.com/webfeed/CleanerTool/win/AdobeCreativeCloudCleanerTool.exe"
    RiskReviewed    = "2026-10-16"
}

Register-Module "Monkrus" "Monkrus Adobe Apps" "Pick a Monkrus Adobe app from the card's dropdown, then opens its Telegram page." $Modules["Monkrus"] "High" @{
    RequiresNetwork = $true
    Category        = "Activation"
    Group           = "Adobe"
    ActionLabel     = "Open"
    Logo            = "Monkrus"
    ConfirmMessage  = "Monkrus provides patched Adobe applications outside Adobe licensing.`nThis may violate Adobe terms or local law. The apps are distributed via Telegram channels with unverified executables.`nContinue only where legal and at your own risk."
    # Drives the inline dropdown on the card (New-FmkCard). The selected
    # entry's Url is parked on $sync as "Selection_Monkrus" and read back by
    # the module body; links are t.me search results per app.
    DropdownItems   = @(
        @{ Name = 'Acrobat Pro'; Url = 'https://t.me/s/real_monkrus?q=acrobat' }
        @{ Name = 'After Effects'; Url = 'https://t.me/s/real_monkrus?q=after+effects' }
        @{ Name = 'Illustrator'; Url = 'https://t.me/s/real_monkrus?q=illustrator' }
        @{ Name = 'InDesign'; Url = 'https://t.me/s/real_monkrus?q=indesign' }
        @{ Name = 'Lightroom Classic'; Url = 'https://t.me/s/real_monkrus?q=lightroom+classic' }
        @{ Name = 'Media Encoder'; Url = 'https://t.me/s/real_monkrus?q=media+encoder' }
        @{ Name = 'Photoshop'; Url = 'https://t.me/s/real_monkrus?q=photoshop' }
        @{ Name = 'Photoshop Remove Tool AI'; Url = 'https://t.me/s/real_monkrus?q=remove+tool+ai' }
        @{ Name = 'Premiere Pro'; Url = 'https://t.me/s/real_monkrus?q=premiere+pro' }
        @{ Name = 'Speech to Text Add-on for Premiere Pro'; Url = 'https://t.me/s/real_monkrus?q=speech+to+text' }
        @{ Name = 'Substance 3D apps'; Url = 'https://t.me/s/real_monkrus?q=substance+3d' }
        @{ Name = 'XD'; Url = 'https://t.me/s/real_monkrus?q=xd' }
        @{ Name = 'All Apps (Master Collection)'; Url = 'https://t.me/s/real_monkrus?q=master+collection' }
    )
    RiskReason      = "Unverified patched Adobe apps from Telegram channels; licensing impact."
    RiskTechnical   = "High: runs unverified third-party patched installers that modify Adobe software."
    RiskSource      = "Low: Telegram channels; executable provenance varies per release."
    RiskPrivacy     = "Unknown: closed patched apps; no independent audit claimed."
    RiskLicense     = "High: use outside Adobe terms may violate license or law."
    RiskPrivileges  = "Requires admin for installation."
    RiskEvidence    = "https://t.me/s/real_monkrus"
    RiskReviewed    = "2026-11-06"
}

# --- Software: developer tooling ----------------------------------------------
# These were one "Dev Choice (Full)" bundle. Each entry below installs exactly
# one component, using the bundle's own command for that component.

Register-Module "Dev_VCRedist" "Visual C++ Redistributables" "Visual C++ runtimes, 2005-2022, x86 and x64." $Modules["Dev_VCRedist"] "None" @{
    RequiresNetwork = $true
    Category        = "Software"
    Group           = "Development"
    ActionLabel     = "Install"
    Logo            = "Dev_VCRedist"
}

Register-Module "Dev_DotNet" ".NET" ".NET 10 SDK plus the 8 and 9 runtimes." $Modules["Dev_DotNet"] "None" @{
    RequiresNetwork = $true
    Category        = "Software"
    Group           = "Development"
    ActionLabel     = "Install"
    Logo            = "Dev_DotNet"
}

Register-Module "Dev_NodeJS" "Node.js" "Node.js LTS runtime." $Modules["Dev_NodeJS"] "None" @{
    RequiresNetwork = $true
    Category        = "Software"
    Group           = "Development"
    ActionLabel     = "Install"
    Logo            = "Dev_NodeJS"
}

Register-Module "Dev_Python" "Python" "Latest Python 3 release." $Modules["Dev_Python"] "None" @{
    RequiresNetwork = $true
    Category        = "Software"
    Group           = "Development"
    ActionLabel     = "Install"
    Logo            = "Dev_Python"
}

Register-Module "Dev_Java" "Java" "Eclipse Temurin JDK." $Modules["Dev_Java"] "None" @{
    RequiresNetwork = $true
    Category        = "Software"
    Group           = "Development"
    ActionLabel     = "Install"
    Logo            = "Dev_Java"
}

Register-Module "Dev_PowerShell" "PowerShell" "PowerShell 7, alongside Windows PowerShell 5.1." $Modules["Dev_PowerShell"] "None" @{
    RequiresNetwork = $true
    Category        = "Software"
    Group           = "Development"
    ActionLabel     = "Install"
    Logo            = "Dev_PowerShell"
}

Register-Module "Dev_Git" "Git" "Git for Windows." $Modules["Dev_Git"] "None" @{
    RequiresNetwork = $true
    Category        = "Software"
    Group           = "Development"
    ActionLabel     = "Install"
    Logo            = "Dev_Git"
}

Register-Module "Dev_FFmpeg" "FFmpeg" "Command-line audio and video toolkit." $Modules["Dev_FFmpeg"] "None" @{
    RequiresNetwork = $true
    Category        = "Software"
    Group           = "Development"
    ActionLabel     = "Install"
    Logo            = "Dev_FFmpeg"
}

Register-Module "Dev_BibataCursor" "Bibata Cursor" "Bibata cursor theme." $Modules["Dev_BibataCursor"] "Low" @{
    RequiresNetwork = $true
    Category        = "Personalization"
    Group           = "Appearance"
    ActionLabel     = "Install"
    Logo            = "Dev_BibataCursor"
    RiskReason      = "Third-party cursor theme installed via INF; reversible."
    RiskTechnical   = "Low: INF cursor install, well-understood, no services."
    RiskSource      = "Medium-high: official ful1e5/Bibata_Cursor GitHub release asset."
    RiskPrivacy     = "None identified."
    RiskLicense     = "None; open theme release."
    RiskPrivileges  = "Requires admin for INF install."
    RiskEvidence    = "https://github.com/ful1e5/Bibata_Cursor/releases"
    RiskReviewed    = "2026-10-16"
}

Register-Module "App_VisualStudio" "Visual Studio" "Visual Studio Community IDE." $Modules["App_VisualStudio"] "None" @{
    RequiresNetwork = $true
    Category        = "Software"
    Group           = "Development"
    ActionLabel     = "Install"
    Logo            = "App_VisualStudio"
}

Register-Module "App_AndroidStudio" "Android Studio" "Official Android IDE." $Modules["App_AndroidStudio"] "None" @{
    RequiresNetwork = $true
    Category        = "Software"
    Group           = "Development"
    ActionLabel     = "Install"
    Logo            = "App_AndroidStudio"
}

Register-Module "App_Godot" "Godot Engine" "Open-source game engine." $Modules["App_Godot"] "None" @{
    RequiresNetwork = $true
    Category        = "Software"
    Group           = "Development"
    ActionLabel     = "Install"
    Logo            = "App_Godot"
}

Register-Module "App_UnityHub" "Unity Hub" "Manage Unity installs and projects." $Modules["App_UnityHub"] "None" @{
    RequiresNetwork = $true
    Category        = "Software"
    Group           = "Development"
    ActionLabel     = "Install"
    Logo            = "App_UnityHub"
}

Register-Module "App_NanaZip" "NanaZip" "Open-source file archiver for Windows." $Modules["App_NanaZip"] "None" @{
    RequiresNetwork = $true
    Category        = "Software"
    Group           = "Productivity"
    ActionLabel     = "Install"
    Logo            = "App_NanaZip"
    Verify          = { Test-WingetPackageInstalled -Id "M2Team.NanaZip" }
}

Register-Module "Dev_NotepadPlusPlus" "Notepad++" "Notepad++ text editor." $Modules["Dev_NotepadPlusPlus"] "None" @{
    RequiresNetwork = $true
    Category        = "Software"
    Group           = "Productivity"
    ActionLabel     = "Install"
    Logo            = "Dev_NotepadPlusPlus"
}

Register-Module "Dev_FileConverter" "File Converter" "Right-click file format conversion." $Modules["Dev_FileConverter"] "None" @{
    RequiresNetwork = $true
    Category        = "Software"
    Group           = "Video & Image"
    ActionLabel     = "Install"
    Logo            = "Dev_FileConverter"
}

Register-Module "App_HandBrake" "HandBrake" "Video transcoding tool." $Modules["App_HandBrake"] "None" @{
    RequiresNetwork = $true
    Category        = "Software"
    Group           = "Video & Image"
    ActionLabel     = "Install"
    Logo            = "App_HandBrake"
}

Register-Module "App_Blender" "Blender" "3D creation suite: modeling, sculpting, animation, rendering." $Modules["App_Blender"] "None" @{
    RequiresNetwork = $true
    Category        = "Software"
    Group           = "Video & Image"
    ActionLabel     = "Install"
    Logo            = "App_Blender"
}

# DirectX and XNA were part of the old bundle but belong to gaming rather than
# development, so they get their own entries instead of being folded into one of
# the component modules above. They were one "Game Runtimes" card before; the
# two runtimes install independently, so they are two cards now.
Register-Module "Dev_DirectX" "DirectX (End-User Runtime)" "DirectX end-user runtime components for older games." $Modules["Dev_DirectX"] "None" @{
    RequiresNetwork = $true
    Category        = "Software"
    Group           = "Gaming"
    ActionLabel     = "Install"
    Logo            = "Dev_DirectX"
}

Register-Module "Dev_XNA" "XNA Framework" "XNA Framework Redistributable for XNA-built games." $Modules["Dev_XNA"] "None" @{
    RequiresNetwork = $true
    Category        = "Software"
    Group           = "Gaming"
    ActionLabel     = "Install"
    Logo            = "Dev_XNA"
}

Register-Module "App_Steam" "Steam" "PC gaming platform." $Modules["App_Steam"] "None" @{
    RequiresNetwork = $true
    Category        = "Software"
    Group           = "Gaming"
    ActionLabel     = "Install"
    Logo            = "App_Steam"
}

# --- Software: memory cleaners ------------------------------------------------
# Moved from Utilities: both are standalone tray/window applications with their
# own interface, not system tooling.
Register-Module "MemReduct" "Mem Reduct" "Lightweight memory cleaner." $Modules["MemReduct"] "None" @{
    RequiresNetwork = $true
    Category        = "Software"
    Group           = "Maintenance"
    ActionLabel     = "Install"
    Logo            = "App_MemReduct"
    Verify          = { Test-WingetPackageInstalled -Id "Henry++.MemReduct" }
}

Register-Module "WinMemoryCleaner" "WinMemoryCleaner" "One-click RAM optimization." $Modules["WinMemoryCleaner"] "None" @{
    RequiresNetwork = $true
    Category        = "Software"
    Group           = "Maintenance"
    ActionLabel     = "Install"
    Logo            = "App_WinMemoryCleaner"
    Verify          = { Test-WingetPackageInstalled -Id "IgorMundstein.WinMemoryCleaner" }
}

Register-Module "App_BCUninstaller" "BCUninstaller" "Bulk program uninstaller." $Modules["App_BCUninstaller"] "Low" @{
    RequiresNetwork = $true
    Category        = "Software"
    Group           = "Maintenance"
    ActionLabel     = "Install"
    Logo            = "App_BCUninstaller"
    RiskReason      = "Install is safe; bulk use can remove much at once, review before use."
    RiskTechnical   = "Low for install; operational care needed when bulk-uninstalling."
    RiskSource      = "High confidence: Klocman Bulk-Crap-Uninstaller open project, Winget package."
    RiskPrivacy     = "None identified."
    RiskLicense     = "None."
    RiskPrivileges  = "Requires admin for install; elevated for removals."
    RiskEvidence    = "https://github.com/Klocman/Bulk-Crap-Uninstaller"
    RiskReviewed    = "2026-10-16"
}

# --- Software: Spotify / Discord ----------------------------------------------
Register-Module "Spicetify" "Spicetify" "Spotify customization and ad-blocking." $Modules["Spicetify"] "Medium" @{
    RequiresNetwork = $true
    Category        = "Software"
    Group           = "Media"
    ActionLabel     = "Install"
    Logo            = "App_Spicetify"
    RiskReason      = "Patches Spotify client; scheduled-task install; ToS risk separate."
    RiskTechnical   = "Medium: modifies Spotify install and schedules a user task."
    RiskSource      = "Medium-high: spicetify marketplace install script, fetched at run time."
    RiskPrivacy     = "Low: local theming; no exfiltration identified."
    RiskLicense     = "Medium: ad-blocking/customization may conflict with Spotify terms; not a safety verdict."
    RiskPrivileges  = "Admin to schedule; patch runs as user."
    RiskEvidence    = "https://github.com/spicetify/marketplace"
    RiskReviewed    = "2026-10-16"
}

Register-Module "SpotX" "SpotX" "Spotify ad-block patcher." $Modules["SpotX"] "Medium" @{
    RequiresNetwork = $true
    Category        = "Software"
    Group           = "Media"
    # "Run" rather than "Install": this patches an existing Spotify install.
    ActionLabel     = "Patch"
    Logo            = "App_SpotX"
    RiskReason      = "Patches the Spotify client; ad-blocking may conflict with Spotify terms."
    RiskTechnical   = "Medium: modifies the installed Spotify client; reversible via reinstall."
    RiskSource      = "Medium-high: SpotX-Official GitHub project, fetched at run time."
    RiskPrivacy     = "Low: local patch; no exfiltration identified."
    RiskLicense     = "Medium: ad-blocking may conflict with Spotify terms."
    RiskPrivileges  = "Runs as user via scheduled task; admin only to register it."
    RiskEvidence    = "https://github.com/SpotX-Official/SpotX"
    RiskReviewed    = "2026-10-16"
}

Register-Module "App_VLC" "VLC Media Player" "Plays almost any media format." $Modules["App_VLC"] "None" @{
    RequiresNetwork = $true
    Category        = "Software"
    Group           = "Media"
    ActionLabel     = "Install"
    Logo            = "App_VLC"
}

Register-Module "App_Stremio" "Stremio" "Media discovery and streaming application." $Modules["App_Stremio"] "None" @{
    RequiresNetwork = $true
    Category        = "Software"
    Group           = "Media"
    ActionLabel     = "Install"
    Logo            = "App_Stremio"
}

Register-Module "Vesktop" "Vesktop" "Vencord-powered Discord client with plugin support." $Modules["Vesktop"] "Medium" @{
    RequiresNetwork = $true
    Category        = "Software"
    Group           = "Messaging"
    ActionLabel     = "Install"
    Logo            = "App_Vesktop"
    RiskReason      = "Unofficial Discord client with plugin support; handles account tokens; ToS caveats."
    RiskTechnical   = "Medium: third-party client replacing the official app surface; Electron-based."
    RiskSource      = "Medium-high: Vencord/Vesktop GitHub releases; third party, not Discord."
    RiskPrivacy     = "Medium: chat client handles tokens/messages; use official privacy controls."
    RiskLicense     = "Medium: third-party clients may conflict with Discord terms."
    RiskPrivileges  = "Standard install."
    RiskEvidence    = "https://github.com/Vencord/Vesktop/releases"
    RiskReviewed    = "2026-11-04"
}

Register-Module "App_Telegram" "Telegram Desktop" "Desktop messaging app." $Modules["App_Telegram"] "None" @{
    RequiresNetwork = $true
    Category        = "Software"
    Group           = "Messaging"
    ActionLabel     = "Install"
    Logo            = "App_Telegram"
}

Register-Module "App_ZapFast" "ZapFast" "Unofficial WhatsApp client." $Modules["App_ZapFast"] "Medium" @{
    RequiresNetwork = $true
    Category        = "Software"
    Group           = "Messaging"
    ActionLabel     = "Install"
    Logo            = "App_ZapFast"
    RiskReason      = "Unofficial client: account-restriction, privacy, and compatibility caveats."
    RiskTechnical   = "Medium: third-party client install; SHA-256 verified against release metadata."
    RiskSource      = "Medium-high: official crmne/zapfast GitHub releases; not WhatsApp/Meta."
    RiskPrivacy     = "Medium: messaging client handles account and contacts; review repo privacy notes."
    RiskLicense     = "Medium: unofficial clients may conflict with WhatsApp terms."
    RiskPrivileges  = "Standard install."
    RiskEvidence    = "https://github.com/crmne/zapfast/releases"
    RiskReviewed    = "2026-10-16"
}

# --- Software: general catalog ------------------------------------------------
# WinGet first (every ID verified with `winget search --id <Id> --exact`
# before it was written here), official download page as fallback. ZapFast has
# no verified WinGet package and installs from its official GitHub releases.
Register-Module "App_Brave" "Brave Browser" "Privacy-focused web browser." $Modules["App_Brave"] "None" @{
    RequiresNetwork = $true
    Category        = "Software"
    Group           = "Browsers"
    ActionLabel     = "Install"
    Logo            = "App_Brave"
}

Register-Module "App_LibreWolf" "LibreWolf" "Privacy-focused Firefox fork with uBlock Origin built-in." $Modules["App_LibreWolf"] "None" @{
    RequiresNetwork = $true
    Category        = "Software"
    Group           = "Browsers"
    ActionLabel     = "Install"
    Logo            = "App_LibreWolf"
}

Register-Module "App_LocalSend" "LocalSend" "Local-network file transfer." $Modules["App_LocalSend"] "None" @{
    RequiresNetwork = $true
    Category        = "Software"
    Group           = "File Sharing"
    ActionLabel     = "Install"
    Logo            = "App_LocalSend"
}

Register-Module "App_QBittorrent" "qBittorrent" "Open-source torrent client." $Modules["App_QBittorrent"] "None" @{
    RequiresNetwork = $true
    Category        = "Software"
    Group           = "File Sharing"
    ActionLabel     = "Install"
    Logo            = "App_QBittorrent"
}

# --- Utilities ----------------------------------------------------------------
Register-Module "FixResolution" "Fix Resolution" "Uses CRU to restart the graphics driver and restore a working resolution." $Modules["FixResolution"] "Medium" @{
    RequiresNetwork = $true
    Category        = "Utilities"
    Group           = "Fixes"
    ActionLabel     = "Run"
    Logo            = "Tool_Resolution"
    RiskReason      = "Restarts graphics driver and applies custom resolution data."
    RiskTechnical   = "Medium: driver restart plus EDID override; display may go blank until revert."
    RiskSource      = "Medium-high: ToastyX CRU via monitortests host; long-standing utility."
    RiskPrivacy     = "None identified."
    RiskLicense     = "None."
    RiskPrivileges  = "Requires admin; display-driver level change."
    RiskReviewed    = "2026-10-16"
}

Register-Module "MSGameBarFix" "ms-gamebar-fix" "Downloads and runs the Game Bar popup fixer from ajw0/ms-gamebar-fix." $Modules["MSGameBarFix"] "Medium" @{
    RequiresNetwork = $true
    Category        = "Utilities"
    Group           = "Fixes"
    ActionLabel     = "Run"
    Logo            = "Tool_GameBar"
    RiskReason      = "Small-repo script that changes Game Bar behavior."
    RiskTechnical   = "Medium: registry/service-level Game Bar fix; limited verification."
    RiskSource      = "Medium: small ajw0/ms-gamebar-fix repo fetched at run time; review before use."
    RiskPrivacy     = "None identified."
    RiskLicense     = "None."
    RiskPrivileges  = "Requires admin."
    RiskEvidence    = "https://github.com/ajw0/ms-gamebar-fix"
    RiskReviewed    = "2026-10-16"
}

# Moved from Utilities: WinUtil is a third-party utility you launch, so it sits
# under Utilities > Third-Party Utilities with OptimizerDuck and Winhance.
Register-Module "WinUtil" "WinUtil" "Launches Chris Titus Tech's Windows Utility." $Modules["WinUtil"] "Low" @{
    RequiresNetwork = $true
    Category        = "Utilities"
    Group           = "Third-Party Utilities"
    ActionLabel     = "Launch"
    Logo            = "App_WinUtil"
    RiskReason      = "Established open utility; individual tweaks vary, review inside WinUtil."
    RiskTechnical   = "Low overall for launching; operations inside can make substantial Windows changes."
    RiskSource      = "High confidence: ChrisTitusTech/winutil public project; script fetched at run time."
    RiskPrivacy     = "Low: local tweaks; review each option before applying."
    RiskLicense     = "None for the launcher itself."
    RiskPrivileges  = "Requires admin; inner operations may change services, registry, features."
    RiskEvidence    = "https://github.com/ChrisTitusTech/winutil"
    RiskReviewed    = "2026-10-16"
}

Register-Module "OptimizerDuck" "optimizerDuck" "Launches itsfatduck's optimizerDuck Windows optimizer." $Modules["OptimizerDuck"] "Low" @{
    RequiresNetwork = $true
    Category        = "Utilities"
    Group           = "Third-Party Utilities"
    ActionLabel     = "Launch"
    Logo            = "App_OptimizerDuck"
    RiskReason      = "Established open utility; individual tweaks vary, review inside optimizerDuck."
    RiskTechnical   = "Low overall for launching; applied tweaks change services, registry, and scheduled tasks, with built-in revert."
    RiskSource      = "Medium-high: itsfatduck/optimizerDuck public GPL-3.0 project; release .exe fetched at run time."
    RiskPrivacy     = "Low: no telemetry; settings and backups stay in %LOCALAPPDATA%\optimizerDuck."
    RiskLicense     = "None for the launcher itself."
    RiskPrivileges  = "Requires admin; optimizations edit registry keys and service startup types."
    RiskEvidence    = "https://github.com/itsfatduck/optimizerDuck"
    RiskReviewed    = "2026-12-02"
}

Register-Module "Winhance" "Winhance" "Launches the Winhance bootstrap script from get.winhance.net." $Modules["Winhance"] "Low" @{
    RequiresNetwork = $true
    Category        = "Utilities"
    Group           = "Third-Party Utilities"
    ActionLabel     = "Launch"
    Logo            = "App_Winhance"
    RiskReason      = "Established Windows utility; review options before applying."
    RiskTechnical   = "Low: launcher applies user-selected local tweaks."
    RiskSource      = "Medium-high: get.winhance.net bootstrap, fetched at run time."
    RiskPrivacy     = "Low: local tweaks; review each option."
    RiskLicense     = "None for the launcher itself."
    RiskPrivileges  = "Requires admin for most tweaks."
    RiskEvidence    = "https://get.winhance.net"
    RiskReviewed    = "2026-10-16"
}

# --- About --------------------------------------------------------------------
# Formerly the Links tab: repository, website, and shortcut cards are
# preserved unchanged, joined by the About lead-in panel (description,
# features, Report an Issue, Share Logs) built in 10-support.ps1.
Register-Module "OpenGitHub" "GitHub Repository" "Opens the FreeMixKit GitHub page in your browser." $Modules["OpenGitHub"] "None" @{
    Category    = "About"
    Group       = "Project"
    ActionLabel = "Open"
    Logo        = "App_GitHub"
}

Register-Module "OpenWebsite" "Website" "Opens the author's website in your browser." $Modules["OpenWebsite"] "None" @{
    Category    = "About"
    Group       = "Project"
    ActionLabel = "Open"
    Logo        = "App_Website"
}


Register-Module "AddShortcut" "Add Shortcut" "Creates a shortcut for this script on the Desktop." $Modules["AddShortcut"] "None" @{
    Category    = "About"
    Group       = "Desktop"
    ActionLabel = "Create"
    Logo        = "App_Shortcut"
}

# FreeMixKit's own housekeeping. Kept on About rather than System because it
# touches nothing outside the app's own ephemeral workspace, and it is the card
# a user reaches for to clear downloads and scratch files without waiting for
# exit. DetailProvider is read by the card builders: it appends the live cache
# size and is refreshed whenever the page is shown and after every module run.
Register-Module "ClearCache" "Clear FreeMixKit Cache" "Removes temporary downloads and cached files created by FreeMixKit to reclaim disk space." $Modules["ClearCache"] "None" @{
    Category       = "About"
    Group          = "Maintenance"
    ActionLabel    = "Clear"
    Logo           = "Tool_Cache"
    DetailProvider = { Get-FmkCacheSummary }
    ConfirmMessage = "Clearing the FreeMixKit cache will remove temporarily downloaded files and resources.`nSome tasks may take longer the next time you run them because FreeMixKit will need to download these files again. Your settings and installed applications will not be affected.`n`nLogs in $DataLogs stay until FreeMixKit exits. Clearing is refused while a task is running."
}
