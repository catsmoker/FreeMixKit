# Upstream research and reuse record

FreeMixKit is a Windows PowerShell + WPF toolbox. The three reference projects
below solve overlapping problems; this file records what was inspected, at which
revision, and what (if anything) was reused. Research was read-only: no upstream
installer or script was executed while investigating.

| Project | Repository | Revision inspected | Licence |
|---|---|---|---|
| WinUtil | https://github.com/ChrisTitusTech/winutil | `b1b01a53c6251930d719935ecd84e0eaf318669e` | MIT |
| optimizerDuck | https://github.com/itsfatduck/optimizerDuck | `c3ceaf4a186d4df8c527a807c1555b575df682e8` | GPL-3.0 |
| Winhance | https://github.com/memstechtips/Winhance | `60f60cbf0cce10b10344cc04db96eeba3823d50b` | GPL-3.0 |

## WinUtil (primary reference)

Inspected: `pester/`, `functions/`, `config/themes.json`, the WPF window and
runspace bootstrapping, WinGet install/uninstall handling, and the
system-maintenance links.

Adopted earlier and retained:

- **Theme palette and metrics** (`config/themes.json`): colours and the
  Consolas/Arial type scale are already vendored in `src/theme/theme.ps1` with
  per-key attribution, and the corner radii/row heights in `src/xaml/ui.xaml`.
- **WPF + background-runspace architecture** and the elevation/STA relaunch
  pattern were already the project's design before this pass; the button sweep
  confirms it still works.

Adapted in this pass:

- **Repair ordering**: DISM `/RestoreHealth` before `sfc /scannow`, matching
  Microsoft's supported order rather than running SFC first.
- **Honest maintenance reporting**: no silent `-ErrorAction SilentlyContinue`
  success claims; cleanup counts removed/skipped files and bytes.

Not reused: WinUtil's single-window "install queue" UI is more elaborate than
FreeMixKit needs; the existing Software queue was kept and verified instead.

## optimizerDuck

Inspected: release asset layout (`optimizerDuck-Windows-<arch>-*.exe`), category
model for cleanup/optimisation, and its local backup/restore approach.

Adapted:

- **Release asset resolution** (already present before this pass): the launcher
  resolves the architecture-specific `.exe` from the latest GitHub release
  instead of pinning a versioned URL.
- **Cleanup target separation**: explicit, documented targets rather than a
  single "clean everything" switch.

Not reused: no GPL source code was copied into FreeMixKit. The launcher only
starts the official signed release binary; GPL obligations stay with that
binary's distributor.

## Winhance

Inspected: C#/WPF architecture, WinGet catalog resolution, progress and
cancellation patterns, and its icon/catalog manifest approach.

Adapted conceptually (no code copied):

- WinGet operations surface availability, list results, and report the real exit
  code; a "no upgrades" code is treated as a fact, not a failure.
- Long operations keep the UI responsive and expose a single cancellation path
  that stops only the process tree FreeMixKit started.

Not reused: Winhance's .NET application shell and its catalog icon downloader.
FreeMixKit stays a single PowerShell file with vendored icons.

## Assets

Official project artwork is vendored at small sizes so startup never depends on
the network:

- `App_WinUtil` - WinUtil mark cropped from `docs/src/assets/branding/navlogo.png`
- `App_OptimizerDuck` - `optimizerDuck/Logo.ico`
- `App_Winhance` - `src/Winhance.UI/Assets/AppIcons/winhance-rocket.png`

Tool icons are Material Icons (Apache-2.0) / simple-icons (CC0) path data in
`src/assets/logos.ps1`; every one is a shape, not generated artwork.

## Verification boundary

Upstream comparisons were static source review plus API metadata (release asset
names, commit revisions). No upstream command was executed on the development
machine, and no destructive Windows operation was run to test FreeMixKit:
maintenance modules were exercised through the stubbed UI sweep, which validates
dispatch, guards and reporting but not the system changes themselves.
