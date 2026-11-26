# FreeMixKit

![Platform](https://img.shields.io/badge/platform-Windows-blue)
![License: MIT](https://img.shields.io/badge/license-MIT-blue)
![PowerShell](https://img.shields.io/badge/PowerShell-5.1%2B-blue)
[![GitHub stars](https://github.com/catsmoker/FreeMixKit/stargazers)](https://github.com/catsmoker/FreeMixKit/stargazers)

A Windows toolbox in one PowerShell file: a WPF desktop app that bundles system maintenance, developer setup, everyday utilities, and activation helpers. **53 entries across 5 pages, one window, no installer.**

| Main window | Software |
|---|---|
| ![Main window](screenshot.png) | ![Software page](screenshot-software.png) |

## Highlights

- **One file to run:** `w.ps1` is self-contained — UI, modules, icons and theme included.
- **Background work:** long tasks (SFC, DISM, installs) run on a background runspace, so the window never freezes and output streams live.
- **Software queue:** click tiles to select, then **Install Selected (n)** installs them in order with per-item results and a final summary. Filtering never deselects.
- **Independent installs:** every app is its own card with a verified WinGet ID, falling back to the vendor's download page. Nothing installs another card's packages.
- **Risk ratings:** untagged for ordinary verified installs; Low/Medium/High carry the reason, dimensions, and evidence on hover.
- **Honest progress:** measured percentage when it exists, indeterminate when it does not, never a fabricated number.
- **Self-elevating:** requests admin once and relaunches with `-STA`, which the WPF UI needs.

## What's inside

| Page | Entries |
|---|---|
| **System** (4) | Disk cleanup, SFC/DISM repair, MRT + KVRT scan, hardware/Windows report |
| **Utilities** (5) | CRU resolution fix, ms-gamebar-fix, Winget upgrade, WinUtil, Winhance |
| **Software** (35) | Development, Productivity, Video & Image, Gaming, Maintenance, Media, Messaging, Browsers, File Sharing |
| **Activation** (6) | MAS, IAS, Adobe CC, GenP (3 sources), Adobe Cleaner, Monkrus picker |
| **About** (3) | Repository, website, desktop shortcut — plus Report Issue and Share Logs buttons |

## Requirements

Windows 10/11 · PowerShell 5.1 or 7 · administrator (the script self-elevates) · internet.

PowerShell 7 runs MTA, so the script relaunches itself once with `-STA` and elevation combined in a single restart.

## Quick start

```powershell
irm https://raw.githubusercontent.com/catsmoker/FreeMixKit/main/w.ps1 | iex
```

`irm | iex` executes remote code. To review first:

```powershell
irm https://raw.githubusercontent.com/catsmoker/FreeMixKit/main/w.ps1 -OutFile w.ps1
notepad w.ps1
powershell -NoProfile -ExecutionPolicy Bypass -File .\w.ps1
```

## Building

`w.ps1` is **generated** — edit `src/`, then rebuild:

```powershell
.\Compile.ps1           # rebuild w.ps1 from src/
.\Compile.ps1 -Verify   # fast wiring validation, writes nothing
.\Compile.ps1 -Tests    # build, then run tests\Test-Fmk.ps1 (283 checks)
```

`Compile.ps1` fails the build on: a source file that does not parse, an assignment to a read-only automatic variable, a `Category` with no `page_<Category>` in the XAML, a `%%Token%%` with no theme key, ill-formed XAML (e.g. a `--` inside a comment), a logo entry that is neither brand mark nor monogram, a `Logo = "X"` naming a missing asset, or a `Register-Module` pointing at a missing `$Modules` key. Output is CRLF, UTF-8 without BOM.

## Architecture, in brief

`template → elevation/STA relaunch → StrictMode 1.0 → helpers → theme → modules → registry → XAML → boot`. `src/` layout and how to add an entry: [docs/DEVELOPMENT.md](docs/DEVELOPMENT.md).

Three rules that are load-bearing:

- Never hand `Dispatcher.Invoke` a scriptblock created in a runspace (it carries that runspace's state and deadlocks). Park arguments on `$global:sync` and call the UI-thread delegates.
- Click handlers read `$this.Uid` and `$global:sync` — scriptblocks do not close over locals.
- The Software grid's tiles carry their own size; `WrapPanel.ItemWidth`/`ItemHeight` would leave holes where filtered-out tiles used to be.

**State lives in `%TEMP%\FreeMixKit`** (`temp/`, `logs/`, `downloads/`, `ui-state.json`) — the Windows temp folder, never a folder at a drive root. Window size and last page persist there; the session log is append-only and rotates at 2 MB.

## Risk ratings

Guidance, not a guarantee. Hover a badge for why; **Risk ratings?** in the header shows the full criteria.

| Badge | Meaning |
|---|---|
| *(none)* | Ordinary verified install — no warning warranted |
| **LOW** | Reputable source, predictable changes; policy caveats may still apply |
| **MEDIUM** | Meaningful caveats: significant modifications, admin operations, privacy, stability, licensing |
| **HIGH** | Serious consequences: unverified executables, disabled security controls, licensing bypass. Requires explicit confirmation |

Licensing alone never makes something High. Current **Medium**: Spicetify, SpotX, Vesktop, ZapFast, FixResolution, MSGameBarFix. **High**: MAS, IAS, GenP, Monkrus.

## Safety

- Some entries download and run third-party tools or activation scripts — read the source before running.
- Activation entries may violate license terms or local law; use only where legal, at your own risk.
- The queue never bypasses UAC, signature checks or security controls, never retries forever, and never substitutes an unrelated installer after a failure.
- Try high-risk entries on a non-production machine; keep backups before registry or security changes.
- The source is plain PowerShell. Audit it, or don't run it.

## Troubleshooting

| Symptom | Cause / fix |
|---|---|
| "Administrator rights are required" | Run PowerShell as administrator, then run the script |
| Blank window or instant exit | Not STA — `powershell -STA -File .\w.ps1` |
| "Cannot overwrite variable Host" | A local named `$host`; variable names are case-insensitive |
| XAML parse error at startup | A `--` in a comment or a bare `&`; `.\Compile.ps1 -Verify` catches it |
| Card renders, click says "Unknown action" | A `Register-Module` points at a missing `$Modules` key; `-Verify` catches it |
| Empty holes in the Software grid after filtering | `WrapPanel.ItemWidth`/`ItemHeight` was set; size belongs on the tile |
| Winget not found | The script installs it via `Add-AppxPackage`; check connectivity, try `winget --version` |

Logs: `%TEMP%\FreeMixKit\logs\FreeMixKit_Session.log` (rotated at 2 MB). The About page's **Share Logs** saves sanitized diagnostics for bug reports.

## Contributing

Edit only `src/`, then `.\Compile.ps1` → `.\Compile.ps1 -Tests`. Style: `Write-Log` for all output, `Invoke-ExternalCommand` for streaming process output, honour `Test-FmkTaskCancellationRequested` in long loops, never assign to `$host`/`$HOME`/`$PSScriptRoot`, stay StrictMode 1.0 compatible. Details: [docs/DEVELOPMENT.md](docs/DEVELOPMENT.md), [docs/BUILD.md](docs/BUILD.md), [docs/SECURITY.md](docs/SECURITY.md).

## License

MIT — see [LICENSE](LICENSE).
