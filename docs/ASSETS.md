# Asset inventory

Every visual asset FreeMixKit ships, where it came from, and how it is stored.
The rule enforced throughout: one loader (`New-FmkLogoBox`), no runtime network
call, and no asset without a recorded source.

## Storage and loading

| Aspect | Decision |
|---|---|
| Location | `src/assets/logos.ps1` (vector marks), `src/assets/remote.ps1` (publisher URLs), `src/assets/icon.ps1` (window icon) |
| Formats | SVG path data, a shape set (several filled/stroked sub-paths on one grid), a monogram, or a URL to the publisher's own icon. No entry stores image bytes. |
| Loader | `New-FmkLogoBox` in `src/functions/06-cards.ps1`; the only place that turns an asset entry into a WPF element |
| Remote marks | `src/functions/16-logos.ps1`: async download, validation, cache, repaint |
| Sizes | 24 px mark inside a 34 px rounded tile, 5 px internal padding, `Stretch=Uniform` (aspect always preserved) |
| Shapes | share one authoring coordinate system; union bounds become a clipped `Canvas` inside a `Viewbox` |
| Contrast | a brand colour that is too close to the card surface falls back to the theme foreground (`Test-FmkLowContrast`) |
| Fallback | a missing/corrupt entry renders the label's initials on a neutral tile; the grid never depends on any single asset |
| Cache | `%TEMP%\Remix_<PID>_<id>\logos\<id>.<ext>`, inside the ephemeral workspace and outside the repository; cleared by the About cache card or on exit and refilled on demand |
| Offline | vector marks always draw; a cached remote mark draws from disk; an uncached one keeps its monogram and retries next run |
| Regeneration | `tools/New-FmkAssets.ps1` rebuilds the window ICO from the master mark. Marks are edited as path data in `src/assets/logos.ps1`. |

## Remote marks

Ten marks exist only as raster art published by their own vendor. Hand-drawing
those would misrepresent the brand, and committing the files would grow the
repository, so each one is named by URL in `src/assets/remote.ps1`:

| Mark | Publisher URL | Format | Transform |
|---|---|---|---|
| WinUtil | `ChrisTitusTech/winutil` docs branding `navlogo.png` | png | cropped to the shield emblem |
| optimizerDuck | `itsfatduck/optimizerDuck` `Resources/Images/Duck.png` | png | none |
| Spicetify | `spicetify.app/images/spicetify.png` (project site) | png | none; the flame mark with its three arcs |
| Winhance | `memstechtips/Winhance` `AppIcons/winhance-rocket.png` | png | none |
| BCUninstaller | `Klocman/Bulk-Crap-Uninstaller` `installer/assets/logo.ico` | ico | largest frame |
| DirectX | `microsoft/DirectXMath` repo wiki `X_jpg.jpg` | jpeg | white matte removed |
| File Converter | `Tichau/FileConverter` `Resources/ApplicationIcon.ico` | ico | largest frame |
| Mem Reduct | `henrypp/memreduct` `src/res/100.ico` | ico | largest frame |
| WinMemoryCleaner | `IgorMundstein/WinMemoryCleaner` `Resources/Images/win-memory-cleaner.ico` | ico | largest frame |
| IDM | `internetdownloadmanager.com/favicon.ico` | ico | none |
| XNA Framework | Wikimedia Commons render of the Microsoft XNA mark | png | cropped to the X |

Behaviour: on each run the missing marks are downloaded in the background while
the window is already on screen, the bytes are validated (magic number, size),
and they are written to the ephemeral workspace's `logos` folder
(`%TEMP%\Remix_<PID>_<id>\logos`), which is removed on exit. Within the run,
later redraws read from disk, online or not. A failure leaves the neutral
monogram in place and is retried on the next run; a damaged cache file is
deleted so it can be replaced. Nothing downloaded is ever executed.

## Application branding

| Asset | Source | Original | Shipped | Terms | Local |
|---|---|---|---|---|---|
| FreeMixKit mark (cog around the four-pane Windows logo) | original artwork for this project | vector, 24x24 grid | path data in `ui.xaml` (`FmkBrandGeometry`) | project licence (MIT) | `src/xaml/ui.xaml` |
| IDM mark (globe, rainbow, green arrow) | redrawn from internetdownloadmanager.com register/IDMlib/images/idman_logos.png | vector, 24x24 grid, rendered 64 px | PNG, `App_IDM` | IDM brand, used to identify the product on its card | `src/assets/logos.ps1` |
| Window / taskbar / Alt+Tab icon | rendered from the same mark by `tools/New-FmkAssets.ps1` | 16/24/32/48/64/128/256 | PNG-compressed ICO | project licence | `src/assets/icon.ps1`, `freemixkit_icon.ico` |
| Taskbar overlay badges | drawn at run time from the palette; the running badge is the mark's four panes | 16x16 | in-memory `ImageSource` | project licence | `src/functions/12-taskbar.ps1` |

## Corrected marks (Phase 2)

| Asset id | Card | Source | Original | Shipped | Terms |
|---|---|---|---|---|---|
| `Tool_GameBar` | ms-gamebar-fix | simple-icons `xbox` | SVG path | vector path | CC0 1.0 |
| `Tool_Windows` | (Windows mark reference) | simple-icons `windows` | SVG path | vector path | CC0 1.0 |
| `Tool_Winget` | WinGet Upgrade | Material Icons `drive_file_move` variant | 24x24 path | vector path | Apache 2.0 |
| `Tool_Cache` | Clear FreeMixKit Cache | Material Icons `delete_sweep` | 24x24 path | vector path | Apache 2.0 |
| `Dev_DirectX` | DirectX (End-User Runtime) | original pictogram | 24x24 | vector shapes (hexagon + cross) | project licence |
| `Dev_XNA` | XNA Framework | Material Icons `sports_esports` | 24x24 path | vector path | Apache 2.0 |
| `App_SpotX` | SpotX | simple-icons `spotify` | SVG path | vector path | CC0 1.0 |
| `App_ZapFast` | ZapFast | crmne/zapfast `packaging/icons/zapfast.svg` | SVG, two gradient discs | shape set: discs, rim and speech bubble from the original paths, gradients flattened | project repository licence |
| `App_Vesktop` | Vesktop | Vencord/Vesktop `build/icon.svg` | 1024x1024 SVG, 5 layers | vector shapes, shared coordinates | GPL-3.0 (upstream) |
| `App_WinUtil` | WinUtil | ChrisTitusTech/winutil branding (shield emblem) | PNG banner upstream | fetched from the publisher, cached locally | upstream project |
| `App_AdobeCC` | Adobe Creative Cloud | simple-icons `adobecreativecloud` | SVG path | vector path | CC0 1.0 |
| `App_AdobeUninstall` | Adobe Uninstall | Material Icons `delete` | 24x24 path | vector path, Adobe red | Apache 2.0 |
| `App_IAS` | Activate IDM | Material Icons `cloud_download` | 24x24 path | vector path | Apache 2.0 |
| `GenP` | GenP (Adobe Patcher) | Material Icons `healing` | 24x24 path | vector path | Apache 2.0 |
| `Monkrus` | Monkrus Adobe Apps | Material Icons `widgets` | 24x24 path | vector path | Apache 2.0 |
| `App_WinOffice` | Activate Windows & Office | simple-icons `windows` + `microsoftoffice` | two SVG paths | shape set, four tiles in the Office reds | CC0 1.0 |
| `App_Shortcut` | Add Shortcut | Material Icons `open_in_new` | 24x24 path | vector path | Apache 2.0 |

## Unchanged marks

The remaining catalogue entries keep their previous sources, all vendored in
`src/assets/logos.ps1`: simple-icons/devicon paths for developer tools, and the
hand-authored Bibata cursor arrow and gamepad glyph. `Dev_DotNet` is the official
".NET" wordmark, which is the brand's own form rather than a text placeholder.

The marks that used to be vendored base64 PNGs are now either path data in the
same file (NanaZip, HandBrake, Office, ZapFast) or one of the remote entries
above (Mem Reduct, WinMemoryCleaner, File Converter, Spicetify, BC Uninstaller,
optimizerDuck, Winhance, IDM, WinUtil, DirectX, XNA). Nothing in the app decodes
an image it did not fetch from the publisher itself, and `Compile.ps1` rejects a
`Png =` entry.

## Not applicable

`GIMP` was listed for replacement in the Phase 2 brief, but the registry has no
GIMP card (`grep -rn GIMP src/` returns nothing, and `git log -S GIMP` finds no
entry). Adding a card was out of scope, so no asset was invented for it.
