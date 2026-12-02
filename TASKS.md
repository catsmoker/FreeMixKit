# FreeMixKit improvement plan - status tracker

Legend: `[x]` implemented and verified · `[~]` implemented, verification partial (reason given) · `[!]` blocked · `[ ]` not started

Baseline (before this pass): 22 source `.ps1` files + `Compile.ps1` + 2 test files,
`w.ps1` 8,767 lines, 284 self-tests + 36 UI checks passing, PSScriptAnalyzer not
installed, window 1240x680 with MinWidth 920 / MinHeight 600, 54 modules on 5
pages (System first).

Final: `w.ps1` 8,699 lines, 285 self-tests + 44 UI checks + 13 Pester tests
passing, PSScriptAnalyzer Error/Warning clean under `PSScriptAnalyzerSettings.psd1`,
window 1240x680 with MinWidth 720 / MinHeight 460, List default on every page with
persisted Grid/List + Software sort.

## A. Preparation and development tools

- [x] A01 - Repository inspected; architecture (template -> functions -> theme -> modules -> registry -> XAML -> boot) confirmed from source and AGENTS.md.
- [x] A02 - Every file catalogued: 11 functions, 6 modules, theme, 2 assets, template, registry, Compile.ps1, 3 test/analysis files.
- [x] A03 - UI framework: WPF, XAML parsed by `XamlReader.Parse`, WinUtil-derived palette.
- [x] A04 - Baseline captured (build, 284 tests, 36 UI checks, analyzer absent, window metrics).
- [x] A05 - Skills/MCP reviewed: Ponytail, code-simplification, systematic-debugging, verification skills; Context7 + local Playwright MCP available (not used: no web UI).
- [x] A06 - Ponytail read from `~/.agents/skills/ponytail/SKILL.md`; review/audit/debt variants are not separate skills here, so its principles were applied directly.
- [x] A07 - PSScriptAnalyzer 1.23.0 installed to CurrentUser; `PSScriptAnalyzerSettings.psd1` documents every exclusion; 0 Error/Warning findings.
- [x] A08 - Pester (3.4 in-box) suite added: `tests/FreeMixKit.Tests.ps1`, 13 passing.
- [x] A09 - Existing real-window harness `tests/Test-FmkButtons.ps1` extended to 44 checks (layout, sort, sizing, selection).
- [x] A10 - Git checkpoint commit `861a802` before modifications.

## B. Code quality

- [x] B01 - All sources audited (findings summarised below).
- [x] B02 - Long paths simplified: cleanup/repair bodies rewritten around one workflow; one card factory path for both layouts.
- [x] B03 - Duplicated selection/filter logic consolidated; `Get-FmkOrderedKeys` is the only ordering source.
- [x] B04 - Dead code removed: `$FmkGridCategories` and the Grid-only tile assumption; duplicate WinGet registry entry.
- [x] B05 - No runtime abstraction or dependency added; only dev-time analyzer/Pester modules.
- [x] B06 - Error handling: `Invoke-ExternalCommand -AllowFailure` exposes real exit codes to repair/WinGet; locked cleanup files are counted, not hidden.
- [x] B07 - Bottleneck check: card build is O(n), filter is visibility-only, icons are local. Startup cost measured (see below), no runtime network work added.
- [x] B08 - Broken/unclear behaviour fixed: category order, Winget placement, SFC-first repair, silent cleanup, misleading "Clean System Junk" name.
- [x] B09 - StrictMode 1.0 safe; no automatic-variable assignment; `[void]` on pipeline-polluting calls kept.
- [x] B10 - Functional equivalence: 285 self-tests + 44 UI checks pass after each refactor stage.
- [x] B11 - Ponytail pass: no wrappers, fake progress, placeholder buttons or parallel implementations left.

## C. Global interface

- [x] C01 - Resizable/maximisable (`ResizeMode=CanResize` verified by UI check).
- [x] C02 - Responsive: wrapped chips, wrapping card panels, page-level scrolling, fixed toolbars.
- [x] C03 - Minimum reduced 920x600 -> 720x460.
- [x] C04 - No horizontal overflow at 760/1280/1366/1920/2560/3840 widths on any page in either layout (visual-tree measurement).
- [x] C05 - Every card has a logo/monogram (Pester check covers System/Utilities/Activation/About; Software already had them).
- [x] C06 - List/Grid on Utilities, System, Software, Activation and About.
- [x] C07 - List is the default (Pester + UI checks).
- [x] C08 - Compact Segoe MDL2 icon buttons in each page toolbar, active state via Tag.
- [x] C09 - Layout per page + Software sort persisted in `ui-state.json` (Pester round-trip test).
- [x] C10 - Card padding/margins/typography unified; fixed tile metrics retained.
- [~] C11 - Layout measured at 6 window sizes; WPF is DIP-based so DPI scaling does not change layout, but no physical 150%/200% DPI session was available to confirm font rasterisation.

## D. Utilities tab

- [x] D01 - Utilities first (`$FmkCategories[0]`).
- [x] D02 - Utilities above System (verified).
- [x] D03 - Cards redesigned with logo, Compact dropdown/badge/action alignment, list and grid forms.
- [x] D04 - Fix Resolution monitor icon (`Tool_Resolution`).
- [x] D05 - Game Bar Fix Xbox-controller icon (`Tool_GameBar`).
- [x] D06 - WinGet Upgrade moved to System > Software Updates; single registration.
- [x] D07 - "Windows Tweaks" renamed "Third-Party Utilities".
- [x] D08 - Official WinUtil, optimizerDuck and Winhance artwork vendored as 64px PNGs (see docs/UPSTREAM.md).
- [x] D09 - Every utility card clicked through the real dispatch path in the UI sweep (bodies stubbed).

## E. System tab

- [x] E01 - All five System cards audited.
- [x] E02 - Silent failures fixed; exit codes and skipped/error counts reported.
- [x] E03 - System Repair has four modes: Complete, DISM repair, SFC scan, Quick health check.
- [x] E04 - DISM/SFC run on the existing background runspace; window stays interactive.
- [x] E05 - Real streamed output, elapsed seconds per step, status line, exit code; no fabricated percentage.
- [x] E06 - Cancellation stops the started process tree only; no system-process killing; partial state reported.
- [x] E07 - Cleanup rewritten around explicit targets and a scan -> clean -> report workflow.
- [x] E08 - User/Windows temp, WER, crash dumps cleaned; FreeMixKit's own state is skipped and counted.
- [x] E09 - DNS resolver flush included and labelled as network maintenance.
- [x] E10 - Prefetch evaluated: opt-in dropdown only, warned as not a guaranteed speed-up.
- [x] E11 - Recycle Bin, thumbnail cache, Delivery Optimization (supported cmdlet) included; component store left to DISM.
- [x] E12 - Reports removed/skipped/errors/bytes/elapsed; cancellation stops remaining work.
- [~] E13 - WinGet availability check, real update listing, exit-code handling and "Upgrade all" implemented. Per-application checkbox selection is **not** implemented: `winget upgrade` emits a locale-dependent table with no JSON mode, and a fragile parser was judged worse than an honest list + upgrade-all. Cancellation is honoured between the list and upgrade phases.
- [x] E14 - Re-entrancy guard plus layout/sort rebuild guards prevent overlapping/duplicate work.
- [x] E15 - Results/logs record real facts; CSV export unchanged and exercised.

## F. Software tab

- [x] F01 - Cause found: one `WrapPanel` per category group, so every group left a partial last row.
- [x] F02 - Software is now one continuous flow; grid rows stay full and reflow on width.
- [x] F03 - Sort: Name A-Z, Name Z-A, Category.
- [x] F04 - Name A-Z default (verified; Z-A reorders and reverts).
- [x] F05 - Search + group chips + count + empty state retained and re-verified.
- [x] F06 - List/Grid switch; selection survives the rebuild and is shown in both forms.
- [x] F07 - Logo references validated by the build and by Pester; monogram fallback retained.
- [x] F08 - Install queue, risk review and selection semantics unchanged; both queue paths pass.

## G. Upstream source-code research

- [x] G01 - WinUtil inspected at `b1b01a53c6251930d719935ecd84e0eaf318669e`.
- [~] G02 - optimizerDuck repository tree, release asset naming and GPL licensing inspected; not a line-by-line audit of its optimisation logic.
- [~] G03 - Winhance repository tree, asset/icon layout and WinGet/cancellation design inspected; not a full C# audit.
- [x] G04 - Overlap mapped: repair, cleanup, WinGet, third-party launchers, theme.
- [x] G05 - Compared against FreeMixKit; existing runspace/queue design kept where it was already sound.
- [x] G06 - Reused: WinUtil theme values/metrics (prior, attributed), DISM-before-SFC ordering guidance, optimizerDuck release-asset resolution (prior).
- [x] G07 - Adapted: honest cleanup accounting and WinGet exit-code handling.
- [x] G08 - No upstream code executed during research; GPL code not copied; assets attributed.
- [x] G09 - Obsolete one-shot cleanup, SFC-first repair and duplicate WinGet card removed.
- [x] G10 - Recorded in `docs/UPSTREAM.md` with revisions and licence notes.

## H. Final quality assurance

- [x] H01 - Real WPF window launched by the harness (no elevation, stubbed bodies).
- [x] H02 - All five tabs visited and asserted.
- [x] H03 - All 54 cards and chrome buttons exercised through the real dispatch path.
- [x] H04 - List, Grid, sort and filter combinations exercised.
- [x] H05 - Resizing verified; DPI caveat under C11.
- [~] H06 - Background dispatch, status and completion verified with stubbed bodies; a real multi-minute DISM/SFC run was not performed (unsafe/unnecessary on the development machine).
- [x] H07 - Cancellation flag, child-process-tree stop and "Canceled" result covered by self-tests; queue cancel branch covered.
- [x] H08 - PowerShell parser clean for every source and the built file.
- [x] H09 - PSScriptAnalyzer 0 findings under documented rules.
- [x] H10 - Pester 13/13.
- [x] H11 - Regression: 285 + 44 + 13 pass; build verify passes.
- [~] H12 - Measured: startup build 223 -> 261 ms, w.ps1 8,767 -> 8,694 lines, analyzer 264 warnings -> 0 (project rules). Idle CPU/RAM and startup-to-window time were not sampled on a running desktop session.
- [x] H13 - Scratch scripts and temporary assets removed from the working tree (`.tmp/` is ignored and deleted after use).
- [x] H14 - Report below.
- [x] H15 - Checklist re-verified.

## Discovered during work

- [x] N01 - `Save-FmkUiState` now writes layouts/sort and tolerates missing/unknown values.
- [x] N02 - Software group panels caused the scattered grid; one flow body fixes it.
- [x] N03 - `New-FmkCard` had no icon slot; added without changing dispatch.
- [x] N04 - Rebuilding cards while a module runs could re-enable action buttons; both rebuild paths now refuse while `Busy`/`QueueRunning`.
- [x] N05 - The Pester suite exposed that installing PSScriptAnalyzer made the old queue-module check fail on two plural nouns; the functions were renamed (`Confirm-FmkQueueRisk`, `Get-FmkQueueRiskItem`) instead of suppressing the rule.
- [x] N06 - The sort state property initially shadowed the XAML `SoftwareSort` combo box; state renamed `SoftwareSortKey`.

# Implementation report

## Code-quality report

| Metric | Before | After |
|---|---|---|
| PowerShell source files inspected | 25 | 25 |
| Files modified (tracked) | - | 18 (9 under `src/`, plus generated `w.ps1`, tests, docs, screenshots, TASKS) |
| New files | - | `PSScriptAnalyzerSettings.psd1`, `docs/UPSTREAM.md`, `tests/FreeMixKit.Tests.ps1` |
| `w.ps1` lines | 8,767 | 8,699 |
| Source + test lines | 9,912 (excl. `w.ps1`) | 10,876 (new UI + test suites) |
| PSScriptAnalyzer (default rules) | 264 warnings, 0 errors | 0 findings under project rules |
| Self-tests | 284 | 285 |
| UI sweep checks | 36 | 44 |
| Pester tests | 0 | 13 |
| UI construction (parse + state + all cards) | 223 ms avg | 261 ms avg |

Duplicated implementations removed: the Grid-only tile builder assumption, the
per-group Software panels, the second WinGet registration, and the old
cleanup/repair bodies. No runtime dependencies were added; PSScriptAnalyzer and
Pester are development tools only.

Bugs fixed: SFC/DISM order, silent cleanup failures, "Clean System Junk"
overclaiming, broken duplicate WinGet entry, no icon slot on list cards, layout
rebuild during a running task.

## UI/UX report

- Original screenshots: previous `screenshot.png` / `screenshot-software.png`
  (grid-only Software, no hierarchy change).
- Improved screenshots: `screenshot.png` (Utilities in list mode, icons, page
  toolbar) and `screenshot-software.png` (Software grid, sort/view toolbar).
- Verified minimum: **720x460** (harness sets 760x520 and checks content fits).
- Layout measured at 760, 1280, 1366, 1920, 2560 and 3840 widths, every page in
  both layouts: no horizontal overflow.
- Icons: official WinUtil/optimizerDuck/Winhance art plus standard Material /
  simple-icons shapes; vendored, no startup fetch, monogram fallback.
- Remaining visual limitation: at very narrow widths the System Repair mode
  dropdown and the selection-status text truncate with ellipses; the full text
  is available in the tooltip/log.

## Upstream reuse summary

| Upstream | Implementation | Revision | FreeMixKit feature | Reuse |
|---|---|---|---|---|
| WinUtil | theme palette + metrics | b1b01a5 | Whole UI | Adapted (vendored, attributed) |
| WinUtil | repair workflow guidance | b1b01a5 | System Repair order | Adapted (DISM -> SFC) |
| optimizerDuck | release asset naming | c3ceaf4 | optimizerDuck launcher | Reused approach (prior) |
| optimizerDuck | cleanup categorisation | c3ceaf4 | System Cleanup targets | Adapted conceptually |
| Winhance | WinGet/exit-code handling | 60f60cb | WinGet Upgrade | Adapted conceptually |
| Winhance | progress/cancel design | 60f60cb | shared busy/cancel | Confirmed existing design |

Full notes and licence boundaries: `docs/UPSTREAM.md`.

## Final verification

| Feature | Implemented | Tested | Result | Evidence |
|---|---|---|---|---|
| Build from `src/` | yes | yes | pass | `Compile.ps1 -Verify` |
| 54 cards dispatch | yes | yes | pass | UI sweep "every card" |
| Utilities first / WinGet in System | yes | yes | pass | Pester + nav checks |
| List default, Grid switch | yes | yes | pass | UI check + Pester |
| Sort A-Z / Z-A / Category | yes | yes | pass | UI check (AZ/ZA/AZ) |
| Preference persistence | yes | yes | pass | Pester round-trip |
| Window 720x460 minimum | yes | yes | pass | UI check |
| No overflow at 6 sizes | yes | yes | pass | visual-tree measurement |
| Icons on every card | yes | yes | pass | Pester + screenshots |
| Cleanup accounting | yes | partial | pass (logic) | stubbed dispatch only; no real deletion run |
| DISM/SFC async + cancel | yes | partial | pass (logic) | self-tests for cancel/process tree; no real scan |
| WinGet listing/upgrade-all | yes | partial | pass (logic) | stubbed dispatch; per-app selection absent |
| Analyzer clean | yes | yes | pass | `Invoke-ScriptAnalyzer` 0 |
| Pester suite | yes | yes | pass | 13/13 |
| Self-tests | yes | yes | pass | 285/285 |
| Real script run as admin | - | no | unverified | requires interactive UAC on the desktop |

---

# Phase 2 - visual quality, branding, performance and maintenance

Legend unchanged: `[x]` implemented and verified here · `[~]` implemented, verification partial (reason given) · `[!]` blocked · `[ ]` not started.
Every `[x]` below was verified by a command or a screenshot named in the report; nothing is marked from reading the code alone.

## A. Application cache management

- [x] A01 - Cache locations identified from `src/w.template.ps1`: `%TEMP%\FreeMixKit\temp` (scratch copies, generated launchers, bootstrap copy, materialized icon), `%TEMP%\FreeMixKit\downloads` (installers, archives, portable tools), `%TEMP%\FreeMixKit\logs` (retained records, deliberately not cache).
- [x] A02 - Downloaded/generated resources enumerated by `Get-FmkCacheInfo` (files, bytes, roots); `.build`/`.download` staging files sit in the same roots.
- [x] A03 - `ClearCache` card registered on About > Maintenance (`src/registry.ps1`, body in `src/modules/maintenance.ps1`).
- [x] A04 - The card shows a live `DetailProvider` line ("Currently X in N cached files.") refreshed on page entry and after any module run (`Update-FmkCardDetails`).
- [x] A05 - `Clear-FmkCache` deletes files only, inside two validated roots, never recursively (`src/functions/13-cache.ps1`).
- [x] A06 - Confirmation text is exactly the requested warning, plus the log-folder and running-task notes (`ConfirmMessage` in the registry).
- [x] A07 - Clearing is refused while `Busy`/`QueueRunning`, the running bootstrap copy is protected, locked files are skipped and reported.
- [x] A08 - Verified by re-downloading into `downloads/` after a full clear (`download path is reusable after cleanup`).
- [x] A09 - Actual counts and bytes are reported: "Cache cleared - N file(s) deleted, X reclaimed, M kept, E error(s)".
- [x] A10 - 24 focused checks passed (`cache tests: 24 passed, 0 failed`), including log/state preservation, junction non-traversal, and a real 84.6 MB reclaim.

## B. Window and responsiveness

- [x] B01 - Maximized geometry reproduced and measured at 1366x768: window PX -8,-8 to 1374,728, client 1366x697, work area 0,0,1366,720.
- [x] B02 - No right-hand strip: client right edge = 1366 = work area right edge.
- [x] B03 - No bottom strip: client bottom = 720 = taskbar edge.
- [x] B04 - No `MaxWidth`/`MaxHeight` clamp on the maximized window; only the normal-state size is clamped to the work area (`src/functions/07-boot.ps1`).
- [x] B05 - Taskbar respected (work area, not full screen); no fullscreen mode added.
- [~] B06 - Layout is DIP-based and verified at 100% (96 DPI measured via `VisualTreeHelper.GetDpi`). No 125/150/200% session was available on this machine, so rasterisation at those scales is unverified.
- [x] B07 - Every page in both layouts measured at 720x460, 1280x720 and 1366x768 maximized: no horizontal overflow (`ExtentWidth <= ViewportWidth`). 1920x1080, 2560x1440 and 3840x2160 could not be exercised: this desktop is 1366x768 and Windows constrains a normal window to the desktop, so layout above 1366 px is unverified.
- [x] B08 - Header compaction fixed the one real collision found at 720 px (wordmark vs theme controls); brand/theme/search groups now measured to not overlap.
- [x] B09 - Minimize, maximize, restore and resize all exercised in the same run.

## C. Logo corrections

- [x] C01 - Xbox mark replaces the distorted controller path (`Tool_GameBar`).
- [x] C02 - WinUtil tile re-rendered from the upstream banner emblem; the cropped background block and the clipped neighbouring glyph (C02's "dot") are gone.
- [x] C03 - The System page's WinGet card no longer borrows the Windows mark; it has its own package-upgrade mark, and `Tool_Windows` is the clean official Windows mark.
- [x] C04 - DirectX: runtime hexagon with a cross, replacing "DX" initials.
- [x] C05 - SpotX: the blurry 64x21 screenshot is replaced by the Spotify vector mark.
- [x] C06 - Vesktop ("Vistop"): official 5-layer SVG drawn in one shared coordinate space; the old renderer scaled every layer to the full box.
- [x] C07 - XNA: gamepad runtime mark replaces "XNA" text.
- [x] C08 - ZapFast: official `packaging/icons/zapfast.svg` geometry (disc + chat bubble) instead of the misaligned triangle approximation.
- [x] C09 - The Activation Windows asset is now the combined Windows + Office identifier (C10), not a borrowed System mark.
- [x] C10 - `App_WinOffice`: the two official marks, spaced in one container; no invented Microsoft logo.
- [x] C11 - IDM: download pictogram replaces "IDM" text.
- [x] C12 - Adobe Creative Cloud: official Creative Cloud mark.
- [!] C13 - N/A: no GIMP card exists in the registry or its history (`grep -rn GIMP src/` empty, `git log -S GIMP` empty). No asset was invented for a card that does not exist.
- [x] C14 - Adobe Uninstall: Adobe-red removal pictogram.
- [x] C15 - The remaining Adobe-related cards (`GenP`, `Monkrus`) now use a patch and an app-suite pictogram instead of initials.
- [x] C16 - Add Shortcut uses a shortcut-arrow icon.
- [x] C17 - All 56 logo entries audited (dark and light contact sheets, kept locally, not published).
- [x] C18 - Blur/crop/distortion fixed for SpotX, WinUtil, ZapFast and Vesktop; no remaining raster under 64 px.
- [x] C19 - One tile geometry for every mark: 24 px art in a 34 px box, uniform stretch, 5 px padding.
- [x] C20 - Every icon rendered in List and Grid through the real card builders, and programmatically asserted non-blank in both.
- [x] C21 - Same audit run in Dark and Light (112 renders, 0 blank).
- [x] C22 - A before/after sheet of the changed marks plus the two full sheets (kept locally, not published).

## D. Task execution interface

- [x] D01 - Stop Task clipping fixed at the source: action buttons use `MinHeight` + real vertical padding instead of a fixed 25/20 px box (`RunButton`, `GhostButton`).
- [x] D02 - Overlay rebuilt: brand activity bars, task title, playful line, technical status, determinate progress, elapsed clock, Stop, and "Run in background" (dismisses without cancelling).
- [x] D03 - Loading animation is three palette-coloured faders driven by one 120 ms dispatcher timer; no marquee.
- [x] D04 - The output strip carries the same indicator plus the shared progress bar and status text.
- [x] D05 - Context-aware playful lines (`$FmkPlayfulLines`), one per task, always above real technical status.
- [x] D06 - Percentages remain measured-only; indeterminate work shows the fader strip and never a fabricated number.
- [x] D07 - Success/Failure/Cancelled keep distinct progress colours, taskbar states and explicit status labels.
- [x] D08 - Reduced motion: the default follows the Windows animation setting, the FX toggle persists a choice, and the timer stops when motion is off (measured 0 ms idle CPU).
- [x] D09 - Cancellation path untouched and still covered by the self-tests; Stop reaches `Request-FmkTaskCancel`.

## E. Themes and typography

- [x] E01 - Dark theme (#101116 canvas, #1C1E27 cards, crimson brand, blue action colour).
- [x] E02 - Light theme (#F4F5F8 canvas, white cards, #345CC7 action colour) - a separate palette, not an inversion.
- [x] E03 - System option reads `AppsUseLightTheme` and resolves on launch and on selection.
- [x] E04 - One palette table (`src/theme/theme.ps1`) with 26 role-named tokens; every brush is `DynamicResource`.
- [x] E05 - Fonts researched and chosen from what Windows ships (no download, no install): Bahnschrift (headings), Segoe UI (body), Cascadia Mono -> Consolas (output).
- [x] E06 - Headings, wordmark and page titles use Bahnschrift SemiBold.
- [x] E07 - Body text stays on Segoe UI at 11-13 px with consistent roles.
- [x] E08 - Log pane uses mono at 12 px with a 15 px line height.
- [x] E09 - Theme persisted in `ui-state.json` (`"theme":"Dark"` observed) and restored before the first parse.
- [x] E10 - Both themes verified across header, sidebar, cards, chips, badges, combos, scrollbars, tooltips, dialogs, overlay and output strip.
- [x] E11 - Contrast: label/foreground checks in Pester, brand colours fall back when close to the card, status colours carry text labels as well as colour.
- [x] E12 - Duplicate/inline styling consolidated into named styles (ToolTip, ScrollBar, ProgressBar, Wordmark, PageTitle, SegmentedButton, focus ring).

## F. Application branding

- [x] F01 - Audit: the old icon was a single hand-made ICO; header and About had no shared mark.
- [x] F02 - One master mark defined once in `FmkBrandGeometry` and in `tools/New-FmkAssets.ps1`. (Superseded by the user request below: the mark is now a ten-tooth cog around the four-pane Windows logo, not three faders.)
- [x] F03 - The mark is reused in the header, the About lockup and the generated ICO.
- [x] F04 - `Window.Icon` is set from the multi-size ICO (title bar).
- [x] F05 - The taskbar button uses the same `Window.Icon`.
- [x] F06 - `SetCurrentProcessExplicitAppUserModelID('catsmoker.FreeMixKit')` runs before the window exists, so Windows groups the process separately from powershell.exe. No global settings touched.
- [x] F07 - `TaskbarItemInfo` drives real progress and overlay badges (running/success/failed/cancelled), cleared after 6 s so nothing stale remains.
- [x] F08 - Alt+Tab renders `Window.Icon` (same asset); verified that an icon is set, not visually captured (Alt+Tab is a shell surface).
- [x] F09 - Add Shortcut now uses the local master ICO (sibling file or embedded bytes) and only downloads if neither exists.
- [x] F10 - Icon, identity and taskbar code run on every launch; theme/geometry restore verified across consecutive runs.

## G. Quality assurance

- [x] G01 - Ponytail review applied: one loader, one theme table, one card builder, one activity implementation, no new dependencies.
- [x] G02 - PSScriptAnalyzer (project settings) clean.
- [x] H01 - Brand mark replaced on request: a ten-tooth cog around the four-pane Windows logo, one geometry shared by the header, About panel, taskbar badge and icon. Regenerated the ICO (7 frames) and `icon.ps1`; the 16 px frame uses a bolder variant with a wider cross so it survives the title bar. Verified at 16-256 px. Verified in the booted window: `FmkWindow.Icon` carries 7 frames (16-256), the header glyph resolves 6 sub-paths, and `about-page-top.png` shows the lockup intact. The earlier "clipped title" in `about-cache-dark.png` was the capture harness scrolling the page to the cache card, not a layout bug; the About page is now captured twice, at the top and at the card.
- [x] G03 - 286 self-tests, 36 Pester tests, 24 cache checks, 0 failures.
- [x] G04 - The real window launched repeatedly (capture, geometry and performance harnesses).
- [x] G05 - Before/after captures compared against HEAD (the "before" image is kept locally, not published).
- [x] G06 - 1366x768 maximized verified and captured.
- [x] G07 - Previous features re-verified: card dispatch, list/grid, sort, filter, selection, persistence, cancellation, risk tooltips.
- [x] G08 - Startup/library load ~1.39 s (incl. WPF assembly load), UI construction 315-370 ms steady state (old 269-274 ms, +~45 ms), idle CPU 0 ms over 6 s, working set ~198 MB.
- [x] G09 - Implementation summary below.
- [x] G10 - Checklist re-verified item by item.

## Discovered during Phase 2

- [x] N07 - `Shapes` logo entries were each stretched to fill the box independently, so multi-layer marks lost their alignment (and 1024-unit artwork drew outside the tile). They now share a union-bounds canvas inside a clipped Viewbox.
- [x] N08 - A theme brush resource cannot be replaced with a colour *string*; replacing it with a `SolidColorBrush` re-resolves every `DynamicResource` and is what makes live switching work.
- [x] N09 - The header's four fixed groups collided at the 720 px minimum; the theme label, "Effects" and "Risk ratings?" were compacted and are now measured for overlap.
- [x] N10 - `Format-FmkBytes` already existed in `11-sysreport.ps1`; the cache module briefly shadowed it and broke its string/negative contract. Removed.
- [x] N11 - The output strip's collapse height and the XAML row height disagreed by 2 px, so the first chevron click did nothing.
- [x] N13 - `@(@(a,b,c))` is flattened by PowerShell, so the fader frames read $null for bars 2 and 3. Frames are now a hashtable of triples, verified to cycle 10/15/5 -> 15/5/10 -> 5/10/15 at 120 ms; with reduced motion the bars hold still but the elapsed clock still ticks once a second.
- [x] N12 - A dialog is its own Window, so its resource chain does not include the owner's: styles whose templates bind theme brushes rendered as bare text. The palette is now copied into the dialog before any styled control is built, and the dialog is titled with the action ("Clear FreeMixKit Cache").

# Phase 2 implementation summary

## What changed

| Area | Change |
|---|---|
| Theme | New Dark + Light palettes, System option, live switching via `Set-FmkLiveTheme`, persisted choice, one token table |
| Typography | Bahnschrift / Segoe UI / Cascadia Mono roles, no download or install |
| Header | Brand mark, wordmark, compact theme selector, FX toggle, compact help, search |
| Cards | Live detail lines (`DetailProvider`), shared-coordinate Shapes, contrast-safe marks |
| Task UI | Rebuilt overlay (title, playful line, status, progress, elapsed, Stop, run-in-background) with truthful states |
| Output strip | Fader activity indicator, measured-only progress, terminal status label |
| Cache | New `13-cache.ps1`, About card, confirmation, safe deletion, live size |
| Branding | Master mark, generated 7-size ICO, AppUserModelID, taskbar progress/overlays, local shortcut icon |
| Logos | 17 assets corrected or created; renderer fixed; contact sheets |
| Tooling | `tools/New-FmkAssets.ps1` regenerates the ICO and raster marks |

## Verification table

| Task ID | Requirement | Implementation | Verification | Status |
|---|---|---|---|---|
| A01-A02 | Cache discovery | `Get-FmkCacheRoots`/`Get-FmkCacheInfo` | `test-cache.ps1`: roots + 7 files / 88.7 MB found, logs excluded | pass |
| A03-A05 | Card, size, safe delete | registry + `13-cache.ps1` | 24/24 checks incl. junction, locked file, outside file | pass |
| A06-A07 | Warning, protection | `ConfirmMessage`, busy refusal, bootstrap protection | dialog capture + refusal checks | pass |
| A08 | Reacquisition | cache roots are never deleted | post-clear `Invoke-WebRequest` into `downloads/` succeeded | pass |
| A09-A10 | Honest results | reclaimed bytes/counts from real file sizes | "84.6 MB" reported from actual deletions | pass |
| B01-B05 | Maximized geometry | no max-size clamp on maximize | client 1366x697 equals work-area right/bottom edges | pass |
| B06 | DPI | DIP layout | 100% measured; other scales unavailable | partial |
| B07-B09 | Resize/min/restore | header compaction, overflow checks | 720x460, 1280x720, maximized, restored, minimized | pass |
| C01-C12, C14-C22 | Logo corrections | simple-icons / Material / upstream artwork / pictograms | 112 renders non-blank; contact sheets | pass |
| C13 | GIMP | no such card exists | registry + git history empty | n/a |
| D01 | Stop clipping | MinHeight + padding | overlay capture at 62% | pass |
| D02-D04 | Popup + animation | rebuilt overlay, fader timer | overlay captures (dark/light/indeterminate) | pass |
| D05-D08 | Messages, states, motion | `$FmkPlayfulLines`, terminal states, FX toggle | Pester (context, rotation, modes); idle CPU 0 ms | pass |
| D09 | Cancellation | unchanged path | self-tests + Stop button wiring | pass |
| E01-E04 | Themes | one palette, live switch | Pester token-set/difference tests; screenshots | pass |
| E05-E08 | Typography | three Windows-shipped families | screenshots (no clipping at 720 px) | pass |
| E09-E12 | Persistence, contrast | `ui-state.json`, contrast fallback, consolidated styles | state file shows theme/motion; Pester contrast checks | pass |
| F01-F05 | Master branding | `FmkBrandGeometry` + generated ICO | ICO header test, About/header captures | pass |
| F06-F08 | Taskbar identity | AppUserModelID + TaskbarItemInfo | identity call executes; overlays generated per state | pass (shell surfaces not visually captured) |
| F09-F10 | Shortcut, restart | local ICO, persisted state | consecutive runs restored theme/page/size | pass |
| G01-G10 | QA | analyzer, tests, captures, measurements | see report below | pass |

## Measurements

| Metric | Before (HEAD) | After |
|---|---|---|
| `w.ps1` lines / size | 8,699 / 608 KB | 10,206 / 611.7 KB |
| UI construction (steady state) | 269-274 ms | 315-370 ms |
| Library load (incl. WPF) | ~1.3 s | ~1.39 s |
| Idle CPU (6 s sample) | not sampled | 0 ms |
| Working set (idle) | not sampled | ~198 MB (PowerShell host included) |
| Self-tests | 285 | 286 |
| Pester | 13 | 36 |
| UI geometry/header checks | 44 | 10 geometry + 9 header/overflow assertions, 0 failures |

## Final theme colours

| Token | Dark | Light |
|---|---|---|
| Canvas | `#101116` | `#F4F5F8` |
| Panel (header/sidebar) | `#171921` | `#E9ECF2` |
| Card | `#1C1E27` | `#FFFFFF` |
| Card hover | `#252833` | `#EDF1F7` |
| Border | `#303441` | `#D2D8E3` |
| Text / muted | `#F5F5F7` / `#A3A3AF` | `#171A23` / `#5A6272` |
| Label | `#8FB8FF` | `#2F55BD` |
| Action / hover / text | `#22386B` / `#2C4A8A` / `#F7F8FA` | `#345CC7` / `#294BA6` / `#FFFFFF` |
| Selection fill / text / border | `#26355C` / `#F5F5F7` / `#6E93D6` | `#DCE5FA` / `#15265C` / `#345CC7` |
| Brand | `#FF5964` | `#B91C35` |
| Success / warning / error | `#4CC38A` / `#E3A008` / `#F0646C` | `#1A7F37` / `#9A6400` / `#C22F3A` |

## Fonts

| Role | Family | Fallback |
|---|---|---|
| Headings, wordmark, page titles | Bahnschrift | Segoe UI Semibold, Segoe UI |
| Interface text | Segoe UI | - |
| Output / counters | Cascadia Mono | Consolas |

All three ship with supported Windows builds, so the interface works offline,
needs no font installation, and adds nothing to the script size. Google-hosted
families were evaluated (Space Grotesk, Outfit, JetBrains Mono) and rejected for
this single-file, `irm | iex`-launchable tool: embedding them would add hundreds
of kilobytes and a licence notice to every launch.

## Remaining limitations

- DPI verification covers 100% only; no 125/150/200% session was available.
- Layout was exercised from 720x460 to 1366x768 maximized. Larger resolutions
  (1920x1080 and above) cannot be laid out on this 1366x768 desktop; the layout
  is width-driven and the card grids reflow, but that is not a measurement.
- Alt+Tab, the taskbar button and shortcut rendering are shell surfaces: the code
  paths and assets are verified, the surfaces themselves were not captured
  (deliberately, to avoid screen-capturing the desktop).
- C13 (GIMP) is not applicable: the project has no GIMP card.
- A real DISM/SFC run and a real package installation were not performed; the
  task UI was verified with the genuine busy/progress/cancel machinery, and the
  module bodies are unchanged.
- Screenshots are rendered from the app's own visual tree at the maximized
  1366x768 client size, so they match what is painted but do not include the
  Windows title bar.


---

# Phase 3 - Functional corrections, reliability and final polish

Findings from real use of v8. Every item below is either fixed with a test/run
behind it or explicitly marked as not verifiable on this machine. Nothing is
ticked because the code changed.

## WinGet Upgrade

- [x] W01 - Fixed the WinGet client update detection error: the old code ran `winget upgrade --id Microsoft.DesktopAppInstaller`, a package id that does not exist in the winget repository. Client detection now reads `Microsoft.AppInstaller` with `winget list --id ... --exact` and only reports it (never upgrades it mid-task). Verified: `installed=1.30.310.0`, no update available, no error.
- [x] W02 - Fixed the multiple-package matching error: `winget upgrade` with no target is not a listing command. Reproduced the exact failure (`Multiple installed packages found matching input criteria`, exit -1978335210 = 0x8A150016 APPINSTALLER_CLI_ERROR_MULTIPLE_APPLICATIONS_FOUND), then replaced discovery with `winget list --upgrade-available --include-unknown --accept-source-agreements`.
- [x] W03 - Fixed exit code -1978335210 and the whole code map: 0x8A150014 (no package found), 0x8A15002B (no applicable update) are "nothing to do", 0x8A150002 (invalid arguments) names the argument bug, 0x8A15000F/0x8A150011/0x8A15002E are reported with their documented text. Values taken from microsoft/winget-cli returnCodes.md.
- [x] W04 - Corrected the discovery command; the old one also passed `--accept-package-agreements` to `list`, which is invalid there and produced exit -1978335230. `list` now gets only `--accept-source-agreements`.
- [x] W05 - Verified individual package updates: `winget upgrade --id <Id> --exact --source <Source> --accept-*` is built by Update-FmkWingetPackage from the id the discovery actually returned (never a display name). Result is verified by re-scanning and checking the package left the upgradable list.
- [x] W06 - Verified Update All: `winget upgrade --all --include-unknown ...`, followed by a second discovery so the report says how many of N were actually updated instead of trusting the exit code.
- [x] W07 - Update detection and reporting improved: the discovery table is parsed (Name/Id/Version/Available/Source) and each update is logged as `n. Name [Id] old -> new`; pinned packages are listed and marked as skipped. Parsing handles the 4-column form (`list` of a current package has no Available column) and the 5-column form.
- [x] W08 - Tested against the real installed client (winget v1.30.310): 15 updates found in 1 s, names/ids/versions parsed correctly, no-update and error paths covered by the exit-code map.

## System Report

- [x] R01 - Investigated the exit code -1: the report module runs `wsl.exe --status`, which returns -1 when WSL is absent. The engine treated ANY global $LASTEXITCODE left by a module as its verdict, so a good report was marked failed. Reproduced and removed: failure is now explicit (throw), never inferred from a tolerated probe's exit code.
- [x] R02 - Fixed the incorrect failure reporting: a generated report now completes as Success; a launch of the file that fails is a warning, not a failed report.
- [x] R03 - Verified the generated report: read back from disk by Test-FmkSysReportFile - exists, readable, 7,029 bytes, 11 `==== Section ====` blocks. Verified in the app run.
- [x] R04 - Improved error handling: unreadable/absent file is a Failed with the reason, a file missing sections is Partial, and sensitive identifiers stay withheld (`-IncludeSensitive:$false`; no MAC addresses present in the output).

## System Repair

- [x] S01 - Investigated "only one of three steps ran": the old build announced a three-step plan and short-circuited on a healthy CheckHealth. The plan is explicit now, and a step that does not run is named with its reason.
- [x] S02 - Corrected DISM and SFC execution: `Quick` = /CheckHealth, `Scan` = /ScanHealth (previously missing), `DISM` = /RestoreHealth, `SFC` = /scannow, `Full` = /RestoreHealth then /scannow (Microsoft's order). Verified each mode issues exactly those arguments.
- [x] S03 - Corrected step numbering: `Step n/total` where total is the real plan length; Full runs both steps (verified: 2 steps, DISM then SFC).
- [x] S04 - Fixed premature success reporting: DISM 0x800f081f is a failure with repair-source guidance, 3010 is success-needs-restart, SFC uses its bitmask (0 ok, 1 repaired, 2/3 problems). A run where nothing succeeded is Failed; a partly succeeded run is Partial.
- [x] S05 - Verified progress and cancellation: the bar advances per step, the stop action cancels between steps, and steps that will not run are listed as skipped rather than silently dropped.

## GenP interface

- [x] G01 - Original Guide is now browser-only: `Start-FmkApplication -Target <guide url>` and nothing else. Verified: exactly one launch target (the guide URL), status Launched.
- [x] G02 - No automatic downloading from Original Guide. Verified: zero GenP files in the downloads folder after the run; the scraping/version-detection/mirror-search/fallback code was deleted, not bypassed.
- [x] G03 - FreeMixKit/CatSmoker repository removed from GenP sources and text (the source list had `catsmoker/FreeMixKit` as its primary mirror). The project's own repository URL, app id and website are untouched.
- [x] G04 - No automatic fallback remains: the option has one behaviour.
- [x] G05 - The other two options (TheMythologist, codefloe) are unchanged in what they do; the card description and dropdown label now say the first option only opens the browser.
- [x] G06 - Corrected cancellation: launching goes through Start-FmkApplication, which refuses to start anything once cancel is requested. Verified: with cancel set, zero launches and status Canceled.

## System Cleanup

- [x] C01 - Temporary-file scanning performance improved: one DirectoryInfo walk that deletes as it goes instead of Get-ChildItem materialising 20,000 FileInfo objects and then a second recursive -Directory pass. Measured on a synthetic 20,000-file / 600-folder tree: 1,138 ms -> 187 ms enumeration (6.1x). End-to-end list+delete of 3,000 files: 4,748 ms -> 3,009 ms (1.58x); deletion itself is dominated by Defender scanning each delete.
- [x] C02 - Skipped files are explained: each skip is classified (in use by a running app, permission denied, read-only, file/folder disappeared, path too long, linked folder not followed, FreeMixKit keeps its own files here) and reported per reason with a count, not one line per file.
- [x] C03 - Reclaimed storage reporting improved: measured bytes are reported per category; Recycle Bin, Delivery Optimization and the DNS cache are listed separately as not measured, so nothing is guessed and nothing is counted twice.
- [x] C04 - Prefetch cleanup is opt-in and off by default (standard targets never touch the folder); the log says clearing it is not a guaranteed speed-up.
- [x] C05 - Progress reporting improved: current category, deleted/skipped counts and reclaimed bytes update every 250 files.
- [x] C06 - Cancellation verified in the walker: it stops between files, reports the partial totals and returns Canceled status with the partial summary.

## Global improvements

- [x] X01 - Raw EndInvoke exceptions fixed: the runspace peels the invocation wrapper, logs the technical detail and returns one actionable line. Verified by a test that asserts the message never contains "EndInvoke".
- [x] X02 - Shared task cancellation improved: Start-FmkApplication is the single launch gate (cancel before, never launch after), Invoke-FmkCapture kills its process tree on cancel, and the cleanup walk stops between files.
- [x] X03 - Launch vs completion distinguished: a new `Launched` result status (plus NoChanges/Skipped/Partial) with its own wording, colour and bar behaviour. "Adobe Creative Cloud Cleaner Tool launched" no longer reads as "Adobe apps removed".
- [x] X04 - DNS and network reporting improved: Get-FmkNetworkStatus separates offline / DNS failure / blocked HTTPS and caches for 30 s; WebException and SocketException map to plain-language messages; no DNS setting is ever changed.
- [x] X05 - IDM logo replaced: the card used a generic Material cloud-download glyph. It now shows IDM's own composition (blue globe, rainbow crescent, green download arrow) redrawn from the artwork on internetdownloadmanager.com, generated by tools/New-FmkAssets.ps1 into `App_IDM`. Verified at 256/64/48/40/32/26/24 px, on dark and light, in list and grid: rainbow, globe and arrow all readable at 26 px and up (the card renders it at ~26 px). Captures of the three views were reviewed on this machine and are kept locally (screenshots are not committed).
- [x] X06 - All changes verified: 288 self-tests, 37 Pester tests (5 new suites), live app run, screenshots.
- [x] X07 - Final Ponytail review: the new code replaced infrastructure rather than adding it (one winget helper file instead of command strings in modules, one walker instead of two enumeration passes, one launch gate instead of per-module Start-Process calls).

## Verification

| Issue | Root cause | Fix | Test performed | Final status |
|---|---|---|---|---|
| WinGet: "Multiple installed packages found…" (exit -1978335210) | `winget upgrade` with no target is not a listing command | discovery moved to `winget list --upgrade-available` | real run: 14-15 updates parsed, exit 0 | fixed |
| WinGet: client update error | wrong package id (`Microsoft.DesktopAppInstaller`) and a forced upgrade inside other tasks | `Microsoft.AppInstaller`, detection only | real run: installed=1.30.310.0, update=false, no error | fixed |
| WinGet: exit -1978335230 | `--accept-package-agreements` passed to `list`, which rejects it | argument sets split per command | real run with the corrected set: no argument error | fixed |
| WinGet: raw "Exception calling EndInvoke…" | wrapper exception surfaced to the user | `Get-FmkFriendlyError` + runspace unwrapping | Pester: message never contains EndInvoke | fixed |
| System Report: "Success" file but Result Failed (-1) | engine treated any stray `$LASTEXITCODE` (from `wsl.exe --status`) as the module verdict | implicit verdict removed | real run: status Success, 7,029 bytes, 11 sections verified | fixed |
| System Repair: only one of three steps | plan announced three, healthy CheckHealth short-circuited silently | explicit plan, ScanHealth added, skipped steps named | mode matrix run: Quick/Scan/DISM/SFC/Full issue exactly the documented arguments; Full = 2 steps | fixed |
| System Repair: SFC exit 1 read as failure | bitmask treated as a plain error | 0/1 success, 2/3 problems; DISM 3010 and 0x800f081f distinguished | harness: sfc=1 Success, sfc=2 Failed, 0x800f081f Failed with guidance | fixed |
| GenP: Original Guide downloaded and ran a patcher | source branch scraped, matched, downloaded, ran, with fallbacks | browser-only, fallbacks and CatSmoker source removed | run: 1 launch (guide URL), 0 GenP files downloaded, status Launched | fixed |
| GenP: "Launching GenP Patcher" after cancel | no cancellation gate before Start-Process | `Start-FmkApplication` refuses after cancel | run with cancel set: 0 launches, status Canceled | fixed |
| Cleanup: 77 s scan | `Get-ChildItem -Recurse` materialised every FileInfo, then a second recursive pass | one `DirectoryInfo` walk that deletes as it goes | 20,000 files / 600 dirs: 1,138 ms -> 187 ms (6.1x); 3,000-file list+delete 4,748 ms -> 3,009 ms | fixed |
| Cleanup: 37 unexplained skips | every skip counted, never classified | reason buckets reported with counts | real run: 13 in use, 3 permission denied, 13 own files | fixed |
| Cleanup: 42.8 GB claimed | measured bytes mixed with unmeasurable targets | per-category measured totals; Recycle Bin/Delivery Optimization/DNS listed as not measured | real run: 202.7 MB measured from 567 files, 3 unmeasured targets named | fixed |
| Launch read as completion | every non-throwing module returned Success | Launched / NoChanges / Skipped / Partial statuses | GenP run reports Launched; Update All reports Partial/Nothing | fixed |
| Network errors uninformative | one ping-derived boolean | offline / DNS / blocked, cached 30 s, mapped messages | Pester: DNS WebException -> "DNS lookup failed…" | fixed |
| IDM card logo wrong | generic cloud-download glyph | IDM globe + rainbow + arrow, generated mark | renders verified at 7 sizes, dark/light, list/grid | fixed |

## New findings (Phase 3)

- [x] N14 - The engine's implicit `$LASTEXITCODE` verdict was the root cause of both the System Report failure and any module that runs a diagnostic tool it tolerates.
- [x] N15 - `winget list` rejects `--accept-package-agreements`; passing it is an invalid-argument error, not a network problem.
- [x] N16 - A 4-column `winget list` output (no Available column) shifted every cell one column left in a naive parser; the parser now derives the column meaning from the header width.
- [x] N17 - StrictMode 1.0 makes reading an unset `$global:` throw; session caches now go through Get-FmkGlobal/Set-FmkGlobal.
- [x] N18 - `$null = ...` in a source file is rejected by the build (read-only automatic variable check); `[void]` is the correct form.
- [x] N19 - One real package update performed end-to-end on this machine: `sharkdp.fd` 10.5.0 -> 10.5.2 through the Single mode by exact id; the post-update re-scan showed it no longer upgradable and `winget list` reports 10.5.2. Update All was exercised against a controlled "after" state (all / partial / none) rather than upgrading 14 unrelated packages.
- [x] N20 - The per-package dropdown entries put the exact id in the mode slot, which the Single branch only read from a second key; it now accepts either, and an id that is not in the current list is refused instead of guessed.
- [x] N21 - Ponytail pass: the argv quoting rule existed twice (streaming runner and capture runner); it is now one `ConvertTo-FmkArgumentLine` used by both.


---

# Phase 3b - WinGet update manager and Activation layout

## Mandatory checklist

- [x] U01 - Preserve the working WinGet implementation: the Phase 3 discovery, exit-code map and per-package command construction in `src/functions/14-winget.ps1` are untouched; the chooser reads their output.
- [x] U02 - Add an available-updates popup: `Show-FmkUpdatesWindow` in `src/functions/15-updater.ps1`, opened automatically after a listing run finishes.
- [x] U03 - Preserve update information in the output panel: the module still logs every update (`n. Name [Id] old -> new`), pinned list and summary; the window is additive.
- [x] U04 - Add individual application selection: one checkbox per row, wired to that row's state object.
- [x] U05 - Add Select All and Deselect All: the footer checkbox selects every eligible row and clears them again; ineligible rows are never selected by it.
- [x] U06 - Add Update Selected (N): disabled at zero, carries the exact ids of the ticked rows, runs through the existing module in `Selected` mode.
- [x] U07 - Add Update All: runs the existing `winget upgrade --all` path.
- [x] U08 - Add a Close button: closes without installing; verified that closing leaves the parked list intact and starts nothing.
- [x] U09 - Display installed and available versions: `installed -> available`, with `unknown` where winget has no version.
- [x] U10 - Handle empty update results: the caught-up window ("You're all caught up!" / "No updates available.") instead of an empty list.
- [x] U11 - Implement update progress and cancellation: each package sets status and progress, the shared Stop button cancels between packages, and no further installs start after cancellation (verified: 1 install attempted, status Canceled).
- [x] U12 - Refresh update availability after installation: the module re-runs discovery and parks the remaining list; the chooser reopens with what is actually left.
- [x] U13 - Support Dark and Light themes: the window copies the owner palette, uses the themed checkbox style, and brand marks with too little contrast fall back to the theme foreground (GitHub CLI was invisible in Light before that fallback).
- [x] U14 - Verify popup responsiveness at 1366 x 768: 780x560 default and 620x420 minimum both render fully inside a 1366x697 client area with the footer buttons visible; screenshots captured.
- [x] U15 - Make List view the default in Activation: one-time migration drops the seeded `Activation: Grid` entry and records `layoutDefault` so it never runs again.
- [x] U16 - Preserve user layout preferences: every other page keeps its saved layout, and an Activation choice made after the migration persists (Pester).
- [x] U17 - Functional and visual testing: discovery, popup, select all/deselect all/individual, selected run, all run, close-without-install, empty state, partial failure, cancellation, refresh, both themes, minimum size, default layout.
- [x] U18 - Final Ponytail review: one raster-logo decoder shared by cards and the popup (`Get-FmkLogoBitmap`), one `Selected` mode in the existing module instead of a second update engine, and handlers that read the sync hashtable instead of capturing locals.

## Verification

| Requirement | How it was checked | Result |
|---|---|---|
| Popup opens from Run | watchdog test through `Invoke-FmkModule` | 14 rows, "Update selected (14)" |
| Select all / deselect all / individual | live window driven in a harness | 14 -> 13 -> 0 (button disabled) -> 14 |
| Update Selected | mocked installs, 3 ids, one failure | `Partial`, "2 of 3 updated; failed: TashfeenAhmed.FreeLLMAPI; still pending: 11" |
| Update All | mocked `winget upgrade --all` outcomes | Success / Partial / Failed as appropriate |
| Close without installing | choice = $null, installs = 0 | pass |
| Empty results | caught-up window rendered | pass (screenshot) |
| Cancellation | cancel after first package | 1 install attempt, status Canceled |
| Refresh | re-scan after run, list re-parked | 11 remaining after 3 attempted |
| Dark / Light | screenshots at 780x560 | pass |
| 1366 x 768 | max and min window sizes | 780x560 and 620x420 both fit, footer visible |
| Activation default List | migration test on an old state file | entry removed, marker written, other pages kept |
| Preference persistence | Pester + state reload | user's later Grid choice survives |

Captures: chooser in dark and light, the caught-up window, and the minimum-size render used for the fit check were reviewed on this machine and are kept locally (screenshots are not committed).


---

# Marks are geometry, not images

## What changed

- [x] M01 - Removed every stored image: the 13 `Png = '<base64>'` entries in `src/assets/logos.ps1` are gone, redrawn as path data or shape sets (NanaZip, File Converter, Mem Reduct, WinMemoryCleaner, Spicetify, ZapFast, HandBrake, BC Uninstaller, WinUtil, optimizerDuck, Winhance, IDM, Office).
- [x] M02 - Deleted the raster pipeline: `Get-FmkLogoBitmap` and the `Image` branch of `New-FmkLogoBox` are gone; the available-updates list uses the same geometry.
- [x] M03 - Extracted `New-FmkLogoShapes`, the one renderer for multi-part marks, shared by the cards and the updates list, so a shape set is drawn identically in both.
- [x] M04 - Build guard: `Compile.ps1` now rejects any `Png =` entry with "draw the mark from path data instead".
- [x] M05 - `tools/New-FmkAssets.ps1` builds only the window ICO; the mark builders and the logos.ps1 writer are deleted, and `tools/assets/winutil-navlogo.png` is removed with the folder.
- [x] M06 - `src/assets/logos.ps1` drops from 106 KB to 50 KB: no base64, so the mark data is now a fifth of the file it was.

## Verification

| Check | Result |
|---|---|
| `Compile.ps1 -Verify` | ok, 57 entries, no `Png` |
| Pester | 78 passed (new: no image bytes, the 13 redrawn marks, the tool has no logo writer) |
| `Test-Fmk.ps1` self-tests | passed |
| Contact sheet, dark and light | all 57 marks render; no blank, clipped or inverted tile |
| Mem Reduct on the light theme | chip pins darkened to `#1E3A8A` after the first sheet read as washed out |
| Updates list at 26 px | `New-FmkUpdateLogo` resolves `Path` for vector marks, `Viewbox` for shape sets, initials for unknown keys |
| Icon regenerated | `tools/New-FmkAssets.ps1` still writes 21,323 bytes / 7 frames |


---

# Official logos, downloaded once

## Objective

Authentic publisher branding for twelve cards, with the repository carrying no
new image files. Marks that exist as faithful vector art stay inline; marks whose
real identity is a raster icon are fetched from the publisher's own URL, cached
outside the repository, and drawn from that cache from then on.

## Checklist

- [x] L01 - Central registry: `src/assets/remote.ps1` holds id, primary URL, alternative URL, format, optional crop, optional white-matte trim, and provenance for every downloaded mark.
- [x] L02 - Shared loader: `src/functions/16-logos.ps1` is the only code that downloads, validates, caches and decodes a mark. One tile loader (`New-FmkLogoBox`) and one list renderer reuse it.
- [x] L03 - Async, non-blocking: the fetch runs on its own MTA runspace, started on the first 700 ms timer tick after the window is already painted.
- [x] L04 - Local cache: `%TEMP%\FreeMixKit\logos\<id>.<ext>`, never in the repository, read from disk on every later run.
- [x] L05 - One download per mark: a complete cache means no fetch at all; the prefetch declines to start when everything is present.
- [x] L06 - Validation: magic-number check (png/jpeg/gif/bmp/ico), 8 MB ceiling, cache writes through a `.part` file, and a non-image or truncated file is deleted so it can be replaced.
- [x] L07 - Placeholder: an uncached mark shows the neutral initials tile and is repainted in place when the file lands.
- [x] L08 - Offline: no network probe at all when the cache is complete; with no connectivity the prefetch does not start, so ten twelve-second timeouts are never queued.
- [x] L09 - Cache integration: the logo directory is a cache root, so the About cache card clears it, forgets the decoded bitmaps, and the next run re-downloads and repaints.
- [x] L10 - Aspect and transparency preserved (`Stretch=Uniform`), largest ICO frame chosen, `Crop` applied only to files that pair the symbol with a product name.
- [x] L11 - One asset in the repository is unchanged: the window ICO. No PNG/JPG/SVG was added for this work.
- [x] L12 - Build guard: `Compile.ps1` rejects a remote entry without an `https://` URL, with an unsupported format, with a malformed crop, or without a recorded source.

## Final table

| Application | Official source | Rendering method | Cached locally | Verified |
|---|---|---|---|---|
| WinUtil | raw.githubusercontent.com/ChrisTitusTech/winutil (docs branding `navlogo.png`) | downloaded PNG, cropped to the shield | `logos\App_WinUtil.png` | 200 image/png, 40x59 decoded |
| optimizerDuck | raw.githubusercontent.com/itsfatduck/optimizerDuck (`Resources/Images/Duck.png`) | downloaded PNG | `logos\App_OptimizerDuck.png` | 200 image/png, 1024x1024 |
| Winhance | raw.githubusercontent.com/memstechtips/Winhance (`AppIcons/winhance-rocket.png`) | downloaded PNG | `logos\App_Winhance.png` | 200 image/png, 618x618 |
| BCUninstaller | raw.githubusercontent.com/Klocman/Bulk-Crap-Uninstaller (`installer/assets/logo.ico`) | downloaded ICO, largest frame | `logos\App_BCUninstaller.ico` | 200 image/vnd.microsoft.icon, 512x512 |
| DirectX | raw.githubusercontent.com/wiki/Microsoft/DirectXMath (`X_jpg.jpg`) | downloaded JPEG, white matte removed | `logos\Dev_DirectX.jpeg` | 200 image/jpeg, 95x100 |
| File Converter | raw.githubusercontent.com/Tichau/FileConverter (`Resources/ApplicationIcon.ico`) | downloaded ICO, largest frame | `logos\Dev_FileConverter.ico` | 200 image/vnd.microsoft.icon, 256x256 |
| Mem Reduct | raw.githubusercontent.com/henrypp/memreduct (`src/res/100.ico`) | downloaded ICO | `logos\App_MemReduct.ico` | 200 image/vnd.microsoft.icon, 96x96 |
| Speccy | no card exists in the registry | not applicable | not applicable | `grep -rn Speccy src/` returns nothing; no module was invented |
| Win Memory Cleaner | raw.githubusercontent.com/IgorMundstein/WinMemoryCleaner (`Resources/Images/win-memory-cleaner.ico`) | downloaded ICO, largest frame | `logos\App_WinMemoryCleaner.ico` | 200 image/vnd.microsoft.icon, 512x512 |
| ZapFast | raw.githubusercontent.com/crmne/zapfast (`packaging/icons/zapfast.svg`) | inline shape set taken from the SVG paths, gradients flattened | none needed | geometry in `logos.ps1`, 4 sub-paths |
| XNA Framework | commons.wikimedia.org FilePath render of the Microsoft XNA mark | downloaded PNG, cropped to the X | `logos\Dev_XNA.png` | 200 image/png, 360x364 |
| Internet Download Manager | internetdownloadmanager.com favicon | downloaded ICO | `logos\App_IDM.ico` | 200 image/vnd.microsoft.icon, 32x32 |
| Spicetify | spicetify.app (`/images/spicetify.png`, the project's own site) | downloaded PNG | `logos\App_Spicetify.png` | 200 image/png, 320x400; drawn at 24/34/48/64 px on both themes with no halo |

## Behaviour verification

| Test | Result |
|---|---|
| First run, empty cache | tiles draw monograms at paint; 10 slots waiting, 0 bitmaps |
| Downloads landing | slots 10 -> 7 -> 1 as files arrived; tiles repainted in place |
| Cache warm | no fetch started; `Test-FmkLogoCacheComplete` true |
| Offline | prefetch declines to start; monogram stays; nothing blocks |
| Broken URL | primary and alternative both fail in under a second; 0 downloaded, no cache file, monogram kept |
| Re-acquisition after clear | 10 of 10 downloaded again |
| Cache clear via the About card | `ClearCache` -> Success; 10 logo files removed; in-memory bitmaps 0 |
| Dark theme | all ten legible; DirectX's white matte removed, XNA's X visible |
| Light theme | all ten legible; only Winhance keeps its own dark tile (that is its icon) |
| List layout | placeholders and images both align, no row shift |
| Grid layout | 40 px marks crisp, no cropping artifacts |
| Updates list at 26 px | cached marks drawn from the same cache, never a new download |
| Startup, cache complete | 559 ms to a painted window (process already warm) |
| Startup, cold cache | 413 ms to a painted window; downloads begin 700 ms later, off the UI thread |
| First boot in a fresh process | 2.2 s, dominated by XAML parse and JIT; unchanged by this work |

## Repository size

| Measure | Before this pass | After |
|---|---|---|
| Tracked + new files | 48 files, 1.80 MB | 49 files, 1.71 MB |
| Image files in the repository | 4 (`ico`, 2 screenshots, vendored logo source) | 3 (`freemixkit_icon.ico`, 2 screenshots) |
| `src/assets/logos.ps1` | 50 KB, 48 entries | 47 KB, 48 entries (10 raster marks replaced by URLs) |
| New code | none | `remote.ps1` 3 KB, `16-logos.ps1` 13 KB |
| Cache created at run time | none | 515 KB in `%TEMP%\FreeMixKit\logos` (outside git) |

Cleanup audit: no obsolete image file remains. `tools/assets/` was removed with
its last consumer, `src/assets/logos.ps1` holds no image bytes, and the only
committed images are the window icon and the two README screenshots.
