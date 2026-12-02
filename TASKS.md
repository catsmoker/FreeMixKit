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
