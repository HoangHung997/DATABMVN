# H2 Ver2

## Active development branch

The current H2 Ver2 application is developed on:

- GitHub repository: `HoangHung997/DATABMVN`
- Branch: `main`
- Worktree: `D:\VSstudio\DataBMVN\H2.Ver2-nera-avalonia`
- NeraSpreadSheet source: `vendor/NeraSpreadSheet`, pinned as a Git submodule
- Nera branch: `feature/avalonia-001-host`
- Previous GitHub main backup: `backup/main-before-nera-20260909`

Continue new H2 work on `main`. Do not continue the replacement on
`feature/nera-avalonia-viewport` or `ver2-phase38`; those names describe the
migration line and the pre-Nera behavior reference respectively.

After cloning, initialize the pinned spreadsheet source before building:

```powershell
git submodule update --init --recursive
dotnet build H2.Ver2.slnx -c Release
```

The integration contract and progress are tracked in `VER2_TASK_PHASES.md`
under Phase 39.

## Document UI contract

The Document tab uses one live NeraSpreadSheet Avalonia session for the full
spreadsheet experience: ribbon, formula bar, grid, scrollbars and sheet tabs.
H2 adds only the live text filter for column B above that surface. Do not
reintroduce the deleted `VirtualSpreadsheetViewport` or duplicate H2 document
ribbon, formula bar, sheet strip or scrollbars around Nera.

The final Document layout is intentionally compact. Keep only the Home ribbon
tab; hide the Nera workbook title, File/QAT top bar, backstage, extra tabs,
customization/minimize controls, theme picker and Nera footer. `Ctrl+S` on
Windows and `Cmd+S` on macOS remain the visible-free save workflow. Do not
restore the earlier full reference shell unless the user explicitly changes
this contract. The column-B search and chevron expand/collapse button share the
Home tab header row; do not add a separate search row. Collapse through Nera's
`IsMinimized` state so the grid receives the released height without replacing
the live session.

Main and Document share the same in-memory workbook session. Tab changes must
not reopen the source file, rebuild the workbook or access a NAS path. Nera
change events update only affected H2 cells and the targeted OpenXML save queue.
Keep Nera OpenXML import in unknown-part preservation mode: production DLDA
files can contain Excel features such as `duplicateValues` conditional
formatting that Nera does not render yet but must not reject or remove.

## Phase 39 runnable builds

- Windows x64: `dist/phase39-nera/win/H2.Desktop.exe`
- macOS Apple Silicon: `dist/phase39-nera/mac-arm64/H2.Desktop`
- macOS Intel: `dist/phase39-nera/mac-x64/H2.Desktop`

Each folder contains exactly one self-contained executable. The macOS outputs
are cross-published on Windows; run them on matching Mac hardware for runtime
validation. `dist/` is generated locally and intentionally excluded from Git;
rebuild it from `main` when a runnable package is needed.
