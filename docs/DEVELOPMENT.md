# Development

Source of truth is `src/`; root `w.ps1` is generated. Never edit `w.ps1` directly.

```
src/
├── w.template.ps1     entry point: setup, elevation/STA relaunch, boot
├── xaml/ui.xaml       the WPF window
├── theme/theme.ps1    Dark/Light palettes, Get-FmkThemedXaml, Set-FmkLiveTheme
├── assets/logos.ps1   vendored logo path data / PNGs for every card
├── assets/icon.ps1    the window icon (generated, multi-size ICO bytes)
├── functions/         UI plumbing, numbered by load order:
│   ├── 01-helpers.ps1 registry-free helpers (winget, network, external commands)
│   ├── 02-registry.ps1 Register-Module plus risk-metadata defaults
│   ├── 03-ui-log.ps1  logging, status, busy state
│   ├── 04-runspace.ps1 background runspace plus single-module guard
│   ├── 05-dialogs.ps1 confirm dialogs (UI-thread delegates)
│   ├── 06-cards.ps1   nav, cards, tiles, filter, multi-select state
│   ├── 07-boot.ps1    sync state, wiring, work-area clamp, launch
│   ├── 08-risk.ps1    risk criteria text, tooltips, help dialog
│   ├── 09-queue.ps1   Software installation queue
│   ├── 10-support.ps1 About actions, Share Logs
│   ├── 11-sysreport.ps1 hardware and Windows report
│   ├── 12-taskbar.ps1 AppUserModelID, taskbar progress and overlay badges
│   └── 13-cache.ps1   cache inventory, safe clear, card detail line
├── modules/           module bodies grouped by area (one key per app)
└── registry.ps1       registration: label, risk + dimensions, Category/Group
```

## Adding software

1. Add the install body as `$Modules["Key"] = { ... }` in the matching file
   under `src/modules/` (Winget ID verified with
   `winget search --id <Id> --exact` first).
2. Register it in `src/registry.ps1` with `Category = "Software"` and one of the
   consolidated groups: Browsers, Messaging, Media, File Sharing, Development,
   Video & Image, Gaming, Maintenance, Productivity. Keep labels short: they
   are also the Software page's chips, and an over-long one wraps the chip row.
3. Add `Logo = "Key"` plus a vendored entry in `src/assets/logos.ps1`
   (brand mark `Color` + `Data`, raster `Png`, `Shapes`, or `Mono` last resort).
4. Risk: leave `Risk = "None"` for ordinary verified installs. Only set
   Low/Medium/High with `RiskReason` plus dimensions and `RiskReviewed`; High
   also needs `ConfirmMessage`.
5. Run `.\Compile.ps1 -Tests` — rebuilds `w.ps1` and runs the full suite.

## Adding a page

A sidebar page needs three things, and `Compile.ps1` fails the build if the first
two disagree:

1. `Category = "<Name>"` on at least one registration in `src/registry.ps1`.
2. A `page_<Name>` Grid in `src/xaml/ui.xaml`, holding `toolbar_<Name>` (a
   StackPanel `New-FmkViewControls` fills with the List/Grid toggle) and a plain
   `ScrollViewer x:Name="scroll_<Name>"` around `cards_<Name>`. Never give that
   scroller `Style="PageScroll"`: visibility is toggled on the outer page, and
   the style's `Visibility=Collapsed` would hide the cards for good.
3. `<Name>` in `$FmkCategories` (`src/functions/06-cards.ps1`) — that one list is
   the sidebar order, and `Compile.ps1` cannot check it.

A card that should be reachable without a page (an action, like the WinGet
updater) simply has no `Category`: the registry defaults it to `Other`, which no
page renders, and the action bar button calls `Invoke-FmkModule` with the key in
its `Uid` just like a card's run button.

## Task results

Modules do not decide success by returning: they either throw (failure) or
declare an outcome with `Set-FmkModuleResult` (`Success`, `Launched`,
`NoChanges`, `Skipped`, `Partial`). `Launched` exists because an app that was
started is not a completed removal, and the output strip must say so. Nothing is
inferred from `$LASTEXITCODE` any more: a module may run a diagnostic that is
allowed to fail without failing the task.

## Available updates chooser

`src/functions/15-updater.ps1` owns the window, not a second update engine.
Discovery parks one array on `$global:sync['WingetUpdates']`; the output panel
and the window both read it. Choosing an action sets `Selection_WingetUpgrade`
to `All`, or to `Selected` with `Selection_WingetIds`, and calls the existing
module again, so progress, cancellation and reporting stay in one place. The
chooser reopens with the refreshed list, at most five rounds. Click handlers in
it read `$global:sync` rather than closing over locals, which is the same rule
the cards follow.

Activation opens in List: `Update-FmkLegacyLayout` drops the old seeded
`Activation: Grid` entry once and marks the state file, so every later choice is
the user's.

## WinGet

`src/functions/14-winget.ps1` owns every winget call. Discovery is
`winget list --upgrade-available --include-unknown --accept-source-agreements`;
`list` rejects `--accept-package-agreements`, and `winget upgrade` with no
target is not a listing command (it exits 0x8A150016 with "multiple packages
matched"). Exit codes are translated from the documented table, "nothing to do"
codes are not failures, and the client package is `Microsoft.AppInstaller`.

## Theming

`src/theme/theme.ps1` is the only place colours live. Each palette key is
substituted into the XAML text before `XamlReader.Parse`, and `Set-FmkLiveTheme`
swaps the same keys as `SolidColorBrush` resources for an instant switch (never
a colour string; see the note in that file). Typography roles are in the XAML
(`Wordmark`, `SectionHeading`, `PageTitle`, `LogBox`): Bahnschrift for headings,
Segoe UI for text, Cascadia Mono for output, all shipped with Windows.

## Branding assets

`tools/New-FmkAssets.ps1` renders the master mark into the multi-size
`freemixkit_icon.ico`, writes the same bytes to `src/assets/icon.ps1`, and
regenerates the raster logo tiles (ZapFast, Windows + Office, WinUtil). Run it
after changing the mark; never hand-edit the generated entries.
`docs/ASSETS.md` is the inventory of where every mark came from.

## Threading rules (load-bearing)

- Never hand `Dispatcher.Invoke` a runspace scriptblock; park args on
  `$global:sync` and invoke the UI-thread delegates from `New-FmkSyncState`.
- Click handlers read `$this.Uid` and `$global:sync` only.
- Prefix pipeline-polluting calls with `[void]`; take the last `EndInvoke` item.
