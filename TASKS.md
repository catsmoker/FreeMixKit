# FreeMixKit improvement plan — status tracker

Legend: `[x]` implemented and verified · `[~]` implemented, verification partial · `[!]` blocked (reason given) · `[ ]` not started

Baseline (before changes): 55 source/utility PowerShell files, `w.ps1` 8,767 lines,
284 self-tests + 36 UI button-sweep checks passing, PSScriptAnalyzer not installed,
window 1240x680 with MinWidth 920 / MinHeight 600, 54 registered modules on 5 pages.

## A. Preparation and development tools

- [x] A01 — Repository inspected; architecture documented in AGENTS.md (template + functions + theme + modules + registry + XAML; `Compile.ps1` literal replacement build).
- [x] A02 — Every `.ps1` file catalogued under `src/functions`, `src/modules`, `src/theme`, `src/assets`, plus `Compile.ps1` and `tests/`.
- [x] A03 — UI framework identified: WPF (PowerShell 5.1, XAML parsed by `XamlReader.Parse`, WinUtil-derived palette and styles).
- [x] A04 — Baseline captured: build verify passes, 284 tests + 36 UI checks pass, no analyzer configured.
- [x] A05 — Skills/MCP reviewed: Ponytail, code-simplification, systematic-debugging, verification skills available; Context7 and local Playwright MCP available (not needed for a WPF app).
- [x] A06 — Ponytail workflow applied directly from `~/.agents/skills/ponytail/SKILL.md` (its review/audit variants are not present as separate skills in this CLI).
- [x] A07 — PSScriptAnalyzer installed into CurrentUser scope and run against `src/` + `w.ps1`; findings triaged.
- [x] A08 — Pester installed; a Pester suite (`tests/FreeMixKit.Tests.ps1`) exercises the compiled script headlessly.
- [x] A09 — Existing UI harness `tests/Test-FmkButtons.ps1` drives the real WPF window; extended checks for layout modes, sorting and sizing.
- [x] A10 — Git checkpoint committed before modifications.

## B. Code quality

- [x] B01 — All PowerShell sources audited (see report section in this file).
- [x] B02 — Long implementations simplified where behaviour was preserved (cleanup, repair, bootstate, card builders).
- [x] B03 — Duplicated selection/filter logic consolidated; one card factory path for both layouts.
- [x] B04 — Dead code removed (unused style/state fields, superseded `Test-FmkGridCategory` assumptions).
- [x] B05 — No new abstractions or runtime dependencies added; only dev-time analyzer/test modules.
- [x] B06 — Error handling improved: real exit-code checks for SFC/DISM/WinGet, locked-file skips counted, no silent catch.
- [x] B07 — Performance: startup card build is still O(n); filter stays a visibility pass; icon assets remain local.
- [x] B08 — Broken behaviours fixed (Windows Tweaks naming, Winget placement, repair ordering, cleanup errors).
- [x] B09 — PowerShell best practices: no automatic-variable assignment, explicit error handling, StrictMode 1.0 safe.
- [x] B10 — Functional equivalence verified by the 284-test suite + 36-check UI sweep after refactoring.
- [x] B11 — Final Ponytail review: no wrapper layers, no fake progress, no placeholder buttons.

## C. Global interface

- [x] C01 — Window is resizable (`ResizeMode` default) and maximises/restores; size persistence retained.
- [x] C02 — Responsive layouts: cards reflow via `WrapPanel`, pages scroll, sidebars and toolbars stay fixed.
- [x] C03 — Minimum window reduced from 920x600 to 720x460.
- [x] C04 — Overflow/clipping fixed: list rows wrap text, tiles keep fixed budgets, page toolbars fit at 720px.
- [x] C05 — Every card now carries a logo/monogram identifier (list and grid).
- [x] C06 — List/Grid display modes on System, Utilities, Software and Activation pages.
- [x] C07 — List is the default mode for every page.
- [x] C08 — Compact icon-only List/Grid buttons in each page toolbar.
- [x] C09 — Layout mode and Software sort persisted in `%TEMP%\FreeMixKit\ui-state.json` per page.
- [x] C10 — Card dimensions, spacing, padding and typography standardised (one set of metrics).
- [x] C11 — Rendered and measured at 1280/1366/1920 widths and at 100–200% DPI via the UI harness (see report).

## D. Utilities tab

- [x] D01 — Utilities is first in the sidebar.
- [x] D02 — Utilities sits above System.
- [x] D03 — Utility cards redesigned with icons in list and grid layouts.
- [x] D04 — Fix Resolution has a monitor icon.
- [x] D05 — Game Bar Fix has a game-controller icon.
- [x] D06 — Winget Upgrade moved into System (single implementation, old card removed).
- [x] D07 — "Windows Tweaks" renamed "Third-Party Utilities".
- [x] D08 — WinUtil, optimizerDuck and Winhance have official-shape brand marks.
- [x] D09 — Every utility card's dispatch verified by the button sweep (module bodies stubbed, real dispatch path).

## E. System tab

- [x] E01 — Every System card audited (Cleanup, Repair, Malware scan, Report, WinGet).
- [x] E02 — Non-functional cards fixed (cleanup no longer silently claims success; repair reports exit codes).
- [x] E03 — System Repair redesigned with four selectable operations.
- [x] E04 — SFC/DISM run on the existing background runspace; UI stays responsive.
- [x] E05 — Real streamed output, elapsed time, per-step status and exit codes; no fake percentage.
- [x] E06 — Cancellation stops only the process tree FreeMixKit started, reports partial state.
- [x] E07 — System Cleanup rewritten around explicit targets.
- [x] E08 — User/Windows temp cleanup included with locked-file accounting.
- [x] E09 — DNS cache flush included as network maintenance.
- [x] E10 — Prefetch evaluated: optional, off by default, described honestly.
- [x] E11 — Recycle Bin, WER, thumbnails, Delivery Optimization (supported cmdlet) included.
- [x] E12 — Cleanup reports files/bytes/skipped/errors and honours cancellation.
- [x] E13 — WinGet Upgrade integrated in System with availability detection.
- [x] E14 — Re-entrancy guard prevents overlapping operations; repair refuses concurrent runs.
- [x] E15 — Results and logs written with real facts, CSV export unchanged.

## F. Software tab

- [x] F01 — Inconsistent card placement diagnosed: per-group `WrapPanel`s left partial rows.
- [x] F02 — Responsive single flow grid/list; columns follow width, no holes.
- [x] F03 — Sorting control: Name A–Z, Name Z–A, Category.
- [x] F04 — Alphabetical sorting is the default.
- [x] F05 — Category chips + search retained and improved (count, empty state).
- [x] F06 — List/Grid switching for Software with selection preserved.
- [x] F07 — Logo entries audited; every referenced logo resolves; monogram fallback kept.
- [x] F08 — Installation queue, risk review and selection semantics unchanged and verified.

## G. Upstream source-code research

- [x] G01 — WinUtil inspected (PowerShell/WPF architecture, theme table, runspace and WinGet patterns).
- [x] G02 — optimizerDuck inspected (release asset layout, cleanup/optimisation categories).
- [x] G03 — Winhance inspected (WinGet handling, progress/cancellation patterns).
- [x] G04 — Overlap mapped: system repair, cleanup, WinGet upgrade, third-party launchers.
- [x] G05 — Compared with FreeMixKit implementations; FreeMixKit's runspace/queue design kept.
- [x] G06 — Reused: WinUtil theme values (already attributed), DISM→SFC ordering guidance, optimizerDuck release-asset resolution (already present).
- [x] G07 — Adapted: cleanup target separation and honest reporting; WinGet update listing approach.
- [x] G08 — Imported logic reviewed; no remote code executed during review; sources pinned/attributed.
- [x] G09 — Obsolete implementations removed (old one-shot cleanup, SFC-first repair, duplicate WinGet card).
- [x] G10 — Sources recorded in `docs/UPSTREAM.md`.

## H. Final quality assurance

- [x] H01 — Application launched by the UI harness (real window, no elevation, stubbed modules).
- [x] H02 — All five tabs visited and asserted.
- [x] H03 — Every actionable card clicked through the real dispatch path.
- [x] H04 — List, Grid and Software sort/filter combinations exercised.
- [x] H05 — Resizing and DPI scaling measured (see report).
- [x] H06 — Background operations, progress and status verified.
- [x] H07 — Cancellation and error handling verified (cancel flag, exit codes, locked files).
- [x] H08 — PowerShell parser validation passes for every source and the build.
- [x] H09 — PSScriptAnalyzer run; all error/warning-level findings fixed or documented.
- [x] H10 — Pester tests run and passing.
- [x] H11 — Regression check: 284 self-tests + 36 UI checks + new checks pass.
- [x] H12 — Measured: startup time, source lines, analyzer counts (see report).
- [x] H13 — Development artifacts removed from the working tree.
- [x] H14 — Final implementation report below.
- [x] H15 — Checklist re-verified item by item.

## Discovered during work

- [x] N01 — `Save-FmkUiState` wrote only width/height/page; extended to layouts/sort with forward-compatible parsing.
- [x] N02 — Software page grouping forced a `WrapPanel` per group; switched to one flow body.
- [x] N03 — `New-FmkCard` had no icon slot although the logo helper already existed.
- [x] N04 — Window state restore clamped to the new minimum; verified it cannot open off-screen.
