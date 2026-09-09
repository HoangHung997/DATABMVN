# H2 Ver2 Task Phases

## Phase 39 - NeraSpreadsheetControl Avalonia replacement
- [x] Create isolated branch `feature/nera-avalonia-viewport` from repository base branch `master` and a separate worktree at `D:\VSstudio\DataBMVN\H2.Ver2-nera-avalonia`.
- [x] Pin `HoangHung997/NeraSpreadSheet` as a submodule on `feature/avalonia-001-host`; verify the Avalonia project builds from source.
- [x] Replace the Document tab `VirtualSpreadsheetViewport` with `NeraSpreadsheetControl` and remove the old custom drawing control from the runtime path.
- [x] Load one Nera `SpreadsheetSession` from the already-read DLDA bytes and keep it alive until another workbook is selected or the app closes.
- [x] Mirror only changed cells, formula results, formats, row heights, column widths and freeze state into H2's Main projection and targeted OpenXML save queue.
- [x] Replace the complete Document spreadsheet surface with Nera's ribbon, formula bar, grid, scrollbars and sheet tabs; retain only H2's live filter for column B outside the Nera shell.
- [x] After validating the full reference shell, compact Document to the final user-approved layout: keep only the Home ribbon tab and hide the Nera title, File/QAT chrome, backstage, minimize/customize buttons and theme footer. Keep DLDA save available through `Ctrl/Cmd+S`.
- [x] Route formula editing, ribbon formatting, clipboard, scrolling, zoom, sheet switching and freeze commands through Nera APIs.
- [x] Preserve Main/Document live synchronization without a workbook reload or NAS access during tab changes.
- [x] Replace old viewport-specific tests with Nera integration tests, run the full test suite, and publish Windows/macOS artifacts.

Phase 39 verification (2026-09-08): H2 Release passed 151/151 tests; Nera Avalonia passed 125/125, OpenXML passed 153/153 and Formulas passed 535/535. The packaged Windows executable opened `Nera_UI_Smoke.dlda`, remained responsive and used about 235 MB working-set memory. Direct mouse automation could not run because the Computer Use helper failed to initialize (`failed to write kernel assets`, OS error 3).

Phase 39 compatibility fix (2026-09-08): `Excel_CV_ThachBich - Copy.dlda` contains Excel conditional formatting of type `duplicateValues`. Strict Nera OpenXML import rejected that unsupported rule, H2 fell back to its calculation engine, and Document consequently received a null session and displayed a blank surface. The H2 Nera host now enables unknown-part preservation so unsupported Excel markup is retained and skipped by the renderer. Both the direct Nera-load regression and the live transitive-formula regression pass on the real Thach Bich workbook. The final packaged Windows app loaded the same workbook and returned responsive with about 794 MB working-set memory.

Phase 39 full-shell correction (2026-09-08): the first H2 host incorrectly used Nera's compact `RibbonProductionCommandCatalog.CreateDefaultDefinition()` audit layout, which is not the polished reference UI. Document now projects the full reference ribbon definition through `NeraRibbonControl`, uses real session command handlers, shows the workbook title, formula bar, Nera grid, sheet strip and footer controls, and leaves only the H2 column-B search outside the shell. Scoped styles prevent H2's 15 px main-tab styling from enlarging Nera's 12 px ribbon. A regression asserts all eight ribbon tabs, three QAT commands and the DLDA save backstage entry. H2 Release passed 151/151 tests with zero warnings/errors; the packaged Windows build opened the real Thach Bich workbook and remained responsive. Computer Use still could not initialize (`failed to write kernel assets`, OS error 3), so no direct mouse claim is recorded for this correction.

Phase 39 compact-shell correction (2026-09-08): the full reference shell above was intentionally superseded after user review. Document now contains only the column-B search, the Home command area, formula bar, Nera grid and sheet tabs. The workbook title, File/QAT row, extra ribbon tabs, backstage, customization/minimize controls, theme picker and Nera footer were removed from the visible UI. Nera Avalonia commit `f890ae26` adds the tested `ShowTopBar` host option instead of relying on visual-tree hiding. The hidden save command and H2 window shortcut both retain `Ctrl+S`/`Cmd+S` DLDA saving. H2 Release passed 151/151 tests and Nera Avalonia passed 126/126; the packaged Windows executable opened the real Thach Bich workbook and remained responsive.

Phase 39 compact-header refinement (2026-09-08): the column-B search and a chevron-only Home expand/collapse button now share the same visual row as the `Trang đầu` tab. The old dedicated search row was removed. Collapsing uses Nera's native `IsMinimized` state, so only the tab/header line remains and the spreadsheet receives the released vertical space without recreating the workbook session.

Phase 39 Ctrl+S save correction (2026-09-08): the window now captures `Ctrl+S`/`Cmd+S` during routed-key tunneling, including when focus is inside Nera's grid, formula bar, or cell editor. Every Document save path commits the active editor before writing targeted OpenXML changes to the source DLDA, and an invalid editor commit prevents a misleading partial save. A regression edits the live Nera RAM session, confirms the Main projection changes in place, saves, and reads the persisted value back from the DLDA without rebuilding the grid. H2 Release passed 152/152 tests.

Phase 39 main promotion (2026-09-09): the completed Nera/Avalonia application is promoted to `main` in `HoangHung997/DATABMVN`. The former remote `main` tip `3ec57cd6a207b7c05f1f04ac0bc96d8abda5c5d0` is preserved as `backup/main-before-nera-20260909`; `ver2-phase38` remains the local pre-Nera behavior reference. The required Nera commit `f890ae2610e0e08175e45ea1b0d8bb7650a24754` is published on `HoangHung997/NeraSpreadSheet` branch `feature/avalonia-001-host`.

Phase 39 one-file artifacts:
- Windows x64: `dist/phase39-nera/win/H2.Desktop.exe` (`AE79668EB974DDCCC92503D48B55956B38815AD7AC90A301D7270AEA7162D42E`).
- macOS Apple Silicon: `dist/phase39-nera/mac-arm64/H2.Desktop` (`02FB5B5BC8AA36050739F016E9173A8A392A55C4FFB957CC8266A41D127C1EFB`).
- macOS Intel: `dist/phase39-nera/mac-x64/H2.Desktop` (`28A850EEDA5C7000016213EC33C2051A7373D4E22F2EC29638020A4B05950146`).

Branch rule: continue H2 development on `main`. Keep `ver2-phase38` unchanged
as the behavior reference and rollback point; the former GitHub main is kept in
`backup/main-before-nera-20260909`.

## Phase 0 - Doc app cu
- [x] Doc workflow chinh cua WinForms cu.
- [x] Ghi lai luong: mo DLDA, chon sheet, sua bang truc tiep, chon Word cung thu muc, update field.
- [x] Xac dinh edit DLDA cu ghi nguoc vao workbook qua cell value.

## Phase 1 - Core logic
- [x] Tach parser MERGEFIELD, formatter va FieldValueMap sang H2.Core.
- [x] Ho tro alias field cu/khac ten nhu NhaThau_Ten -> DVTC_Ten, TVKS_Ten.
- [x] Kiem thu core parser/formatter/alias.

## Phase 2 - Document engine
- [x] Doc workbook .dlda/.xlsx bang OpenXML.
- [x] Doc va update MERGEFIELD trong .docx offline.
- [x] Update .doc/.docx bang Word COM tren Windows.
- [x] Them IWorkbookEditor de doc bang truc quan va luu edit nguoc vao DLDA.

## Phase 3 - UI Ver2 giong app cu
- [x] Man hinh chinh hien duong dan DLDA, list Word, list sheet, output.
- [x] Main tab hien bang field read-only theo sheet, tao cot dong theo header.
- [x] Double-click tren Main tab chen MERGEFIELD vao Word dang active tren Windows.
- [x] Document tab la noi sua DLDA, Ctrl+S/Luu DLDA ghi lai file.
- [x] Document tab co nut mo bang spreadsheet app cua he dieu hanh de dung day du ham Excel khi can.
- [x] Chon Word tu list file cung thu muc DLDA, doc merge fields de xem ngay.
- [x] Update tu sheet dang chon sang Word dang chon, tu dong save DLDA neu co sua.

## Phase 4 - Verification
- [x] Unit test cho doc workbook va update Word.
- [x] Unit test edit/save DLDA: sua cell, luu, doc lai.
- [x] Real-file verifier doc file trong D:\VSstudio\DataBMVN\Test.
- [x] Real-file verifier test edit/save DLDA tren ban copy artifact.
- [x] Real-file verifier update toan bo Word that trong thu muc Test.
- [x] Real-file verifier bo qua file tam Office `~$...` va verify Word tren ban copy artifact de tranh khoa file dang mo.

## Phase 5 - Build run folders
- [x] Build thu muc dist/win de chay truc tiep.
- [x] Them thu muc dist/win-devexpress-legacy de chay logic app cu gan nhu nguyen ban tren Windows.
- [x] Build thu muc dist/mac/arm64 de chay truc tiep tren Apple Silicon.
- [x] Build thu muc dist/mac/x64 de chay truc tiep tren Intel Mac.
- [x] Smoke test ban Windows voi file Test.

## Phase 6 - Mac Native Equivalent
- [x] Dung icon app cu `H2_icon_clean.ico` cho Ver2.
- [x] Dong goi mac thanh mot file chay self-contained/single-file.
- [x] Nhung Spreadsheet Web UI mien phi/khong license thuong mai vao Document tab.
- [x] Dung Luckysheet MIT, khong dung SpreadJS license va tranh HyperFormula GPL/commercial.
- [x] App nhung web assets va tu ghi Word Office.js add-in manifest vao thu muc user/WEF khi chay.
- [x] App tu chay local HTTP/WebSocket bridge de noi Main/Document voi Word add-in.
- [x] App tu mo Word khi chon file Word.
- [x] Word add-in xu ly chen MERGEFIELD tren macOS.
- [x] Word add-in xu ly `updateMergeFields` de cap nhat truc tiep MERGEFIELD trong file Word dang mo tren macOS.
- [x] Bridge Word co request/response `commandId` de app nhan ket qua update field tu add-in.
- [x] Logic chon Word/list Word/update linked document ap dung chung cho Windows va macOS; Windows dung COM, macOS dung Office.js add-in.
- [x] Ghi ro lan dau Word co the can nguoi dung bam Home > Add-ins > H2 do co che bao mat cua Microsoft.
- [x] Document tab co sheet-bar noi bo hien tat ca sheet va doi sheet bang `luckysheet.setSheetActive` cho ca Windows/macOS.
- [x] Windows linked Word update dung lai Word document dang mo, khong mo trung file gay `File In Use`.

## Phase 7 - Old-app parity and formula safety
- [x] Main grid double-click uses the exact clicked row/cell and inserts into the linked Word document on Windows/macOS.
- [x] Restore old insertion variants: default, Rut gon, VIET HOA, dd/MM/yyyy, Ngay dd thang MM nam yyyy, dd, MM, yyyy and combined Rut gon formats.
- [x] Restore field-result color selection and apply the selected color during insert/update.
- [x] Replace Word list with an editable, keyboard-searchable ComboBox and auto-open/link the chosen document.
- [x] Preserve Excel formulas, cached values, styles, shared formulas and array formulas when loading/saving DLDA.
- [x] Send formulas to the embedded spreadsheet and save formula edits back on both Windows and macOS.
- [x] Save DLDA when leaving Document for Main or on explicit Save/Ctrl+S; keep the active spreadsheet cell focused while editing.
- [x] Restore UpdateVerNew legacy-field-name migration and Show/Hide field-code toggle.
- [x] Compact the UI and add PerMonitorV2 DPI awareness for Windows; keep density/responsive sizing shared with macOS.
- [x] Remove duplicate outer Document sheet controls; the embedded spreadsheet owns and synchronizes all workbook sheets.

## Phase 8 - Document session and Word field control
- [x] Remember the Main sheet, open `TTC` by default in Document, then restore the previous Main sheet after a successful save.
- [x] Remove per-cell and blur autosave; preserve the active spreadsheet cell and save all values/formulas only when returning to Main or explicitly requested.
- [x] Add a shared Windows/macOS `List Field` tab that lists every MERGEFIELD occurrence and edits its name and format.
- [x] Synchronize the List Field row with the MERGEFIELD at the current Word selection (exact index on Windows; Office.js index/field signature on macOS).
- [x] Limit Update to MERGEFIELDs inside a non-collapsed Word selection; update the whole linked document when the selection is collapsed.
- [x] Make the spreadsheet bridge wait for physical DLDA save completion before Main restores its previous sheet.
- [x] Run regression tests, real-file verification, direct Windows mouse test and republish Windows/macOS runnable artifacts.

## Phase 9 - Main/Document performance
- [x] Profile the complete tab switch path: sheet read, bridge snapshot, NativeWebView navigation, Luckysheet create/destroy and DLDA save.
- [x] Keep a stable NativeWebView URL and reuse the live Luckysheet workbook instead of navigating/recreating it on every sheet or tab change.
- [x] Activate `TTC` with `luckysheet.setSheetActive` and restore the prior Main sheet without republishing the workbook.
- [x] Track Spreadsheet dirty state; skip JSON serialization, HTTP save and polling when returning to Main without edits.
- [x] Cache all workbook sheets in memory and update the cache after Main save or Document save; explicit `Reload` invalidates the cache and rereads the DLDA file.
- [x] Read shared strings once per package and batch-read all sheets through one `SpreadsheetDocument` session.
- [x] Batch-save all edited sheets through one writable `SpreadsheetDocument` session while preserving formulas, cached values and styles.
- [x] Remove the unbound `DocxFields` refresh path that repeatedly scanned every Word MERGEFIELD on sheet changes.
- [x] Fix dirty Main data being written to the newly selected sheet instead of the sheet that was actually edited.
- [x] Add regression tests for multi-sheet batch save, cached web-save refresh, sheet-targeted autosave and clean/dirty Spreadsheet sessions.
- [x] Run direct Windows mouse verification with the real Test workbook and republish Windows/macOS runnable artifacts.

## Phase 10 - Merge-field format normalization
- [x] Normalize every format token to uppercase at parser, editor, List Field and insertion boundaries while accepting old mixed/lowercase field codes.
- [x] Keep smart comma parsing so composite formats and numeric patterns such as `RUTGON0,#,##0EN` are both handled correctly.
- [x] Fix date formats `DD/MM/YYYY`, `DD_MM_YYYY`, `DD`, `MM`, `YYYY`, including zero-padded month/day and Excel serial dates.
- [x] Fix number grouping: `#.###` and `#.###VN` use Vietnamese dots; `#.###EN` uses English commas; `VI` remains a compatible alias for `VN`.
- [x] Apply the same normalization and number/date behavior in the macOS Word Office.js add-in.
- [x] Add number-format choices to the Main cell context menu for both Windows and macOS.
- [x] Add C# and JavaScript regression coverage plus a format matrix injected into a copy of a real Test DOCX.
- [x] Mouse-test manual lowercase format editing and live Word COM update, then republish every Windows/macOS runnable artifact.

## Phase 11 - Adaptive rows and Word navigation
- [x] Replace fixed Main/Document/List Field row heights with wrapped, content-sized rows that reflow after column resizing.
- [x] Enable Luckysheet wrap mode and recalculate row heights after cell edits and column-width changes while retaining formulas and the active cell.
- [x] Mark every List Field occurrence whose Update result failed or had no data with a red row background.
- [x] Make the List Field STT cell navigate Word to the exact MERGEFIELD occurrence on Windows COM and macOS Office.js.
- [x] Add a compact shared pin toggle that keeps the H2 window always on top on Windows and macOS.
- [x] Add the Word Section ComboBox beside List Docx, populate it from the linked document, navigate on selection and support mouse-wheel selection.
- [x] Implement shared Word navigation interfaces with Windows COM and macOS Office.js adapters for sections and fields.
- [x] Add bridge, ViewModel, JavaScript and real-file regression coverage; mouse-test the final Windows package and republish all Windows/macOS artifacts.

## Phase 12 - Word line-break boundary normalization
- [x] Trace formula-cache values containing `_x000D__x000A_` through workbook, Spreadsheet web, RUTGON formatting and Word update paths.
- [x] Normalize leaked OpenXML line-break tokens at the shared C# Word formatter boundary for Windows COM, insertion and offline DOCX updates.
- [x] Normalize formula results during Spreadsheet web load/save and in the macOS Office.js Word bridge.
- [x] Add C# and JavaScript regression coverage for CR/LF escape pairs, lone LF tokens, escaped underscores and RUTGON values.
- [x] Verify the real Test workbook and generated Word documents contain no visible `_x000A_` or `_x000D_` tokens.
- [x] Mouse-test the packaged Windows app with the real DLDA/Word copies: Update reports 115/115 and Word Find reports no `_x000` matches.

## Phase 13 - Persistent spreadsheet, progress and DLDA fidelity
- [x] Keep the Spreadsheet NativeWebView attached and warm for the whole app session instead of recreating its native surface on every tab switch.
- [x] Preserve the active sheet, selected cell, selection range and scroll position when leaving and returning to Document.
- [x] Add a bottom Update progress bar with percentage and disable duplicate Update actions while work is running.
- [x] Draw full cell grid lines in Main and reduce the STT column width without breaking wrapped row height.
- [x] Carry DLDA cell formats, number formats, row heights and column widths through OpenXML -> bridge -> Luckysheet while preserving them on save.
- [x] Add regression tests, verify against the real Test DLDA/Word files, mouse-test Windows and republish Windows/macOS artifacts.

## Phase 14 - LibreOfficeKit trial and Word document picker
- [x] Replace the Document WebView path with an embedded LibreOfficeKit host when a bundled or installed LibreOffice runtime is available.
- [x] Use the existing native spreadsheet grid as the offline fallback so large workbooks never fall back to the slow web spreadsheet.
- [x] Preserve the selected sheet/cell and save changes when switching between Document and Main in both host modes.
- [x] Replace List Docx with an editable autocomplete picker that opens filtered suggestions while typing.
- [x] Let the mouse wheel change List Docx while its suggestion list is closed.
- [x] Open or activate the selected document and bring its exact Word window to the foreground on Windows; use the platform open/activate route on macOS.
- [x] Add runtime-locator, picker, ViewModel, cell-edit persistence and Word activation regression coverage.
- [x] Build, test with the real Test DLDA/Word files, smoke-launch Windows and republish the Windows/macOS artifacts.
- [ ] Repeat the direct Windows mouse walkthrough when Computer Use stops assigning H2's HWND to the unrelated NERA executable.

## Phase 15 - Complete LibreOfficeKit sheet navigation
- [x] Prevent LibreOfficeKit's workbook-default sheet from overwriting the required first Document sheet `TTC` during background startup.
- [x] Add a compact, horizontally scrollable Document sheet bar generated from every workbook sheet, including all auxiliary sheets.
- [x] Keep the Document sheet selection separate from Main and restore the last Document sheet after the first `TTC` visit.
- [x] Synchronize sheet changes from LibreOfficeKit callbacks, sheet buttons and the native fallback on both Windows and macOS.
- [x] Run the full regression suite, real Test workbook verification and republish Windows/macOS runnable artifacts.

## Phase 16 - Direct cell editing and compact Home formatting
- [x] Repair LibreOfficeKit pointer double-click, direct keyboard input, F2, Delete, navigation keys and the formula input bar.
- [x] Add a compact shared Home toolbar for font family/size, bold, italic, underline, text color, fill color, alignment and wrap on Windows/macOS.
- [x] Persist Home formatting with targeted OpenXML cell-style edits so formulas and untouched styles remain intact and DLDA files do not expand through full LibreOffice export.
- [x] Add regression and LibreOfficeKit integration coverage for direct cell editing, live keyboard formatting, all six Test sheets, formula preservation and Home-style round trips.
- [x] Run final real-file verification, publish Windows/macOS artifacts and attempt the direct Windows mouse walkthrough; record the external Computer Use window-owner blocker.

## Phase 17 - DPI-accurate selection and Excel-like active cell
- [x] Render LibreOfficeKit tiles with Avalonia device-independent bitmap dimensions instead of physical pixel dimensions, keeping content, pointer input and cursor rectangles aligned at 100%, 125%, 150% and macOS Retina scaling.
- [x] Preserve the formula callback when the cell-address callback arrives later so a single click updates the cell name and `fx` value instead of clearing it.
- [x] Draw an Excel-like green whole-cell selection border and lower-right fill handle; retain double-click for in-cell editing.
- [x] Extend the real LibreOfficeKit verifier to require the reported cursor rectangle to contain the exact posted mouse point.
- [x] Pass the full Release suite, republish Windows/macOS artifacts and retry the direct Windows Computer Use walkthrough.

## Phase 18 - Native Grid, OpenXML and headless calculation
- [x] Remove LibreOfficeKit workbook loading/rendering from Document and always use the shared Avalonia native grid on Windows/macOS.
- [x] Use real native cells for Excel-like selection, direct editing, formula-bar input, keyboard navigation and DPI-independent green active-cell borders.
- [x] Render OpenXML font, size, text/fill color, bold/italic/underline, alignment and wrap state in every Document cell.
- [x] Make Home formatting edit the selected native cell and persist the final absolute style state without replacing untouched style/number-format data.
- [x] Load OpenXML column widths and row heights; support native column dragging and row resizing from the lower edge of the STT cell.
- [x] Keep edits for all Document sheets in memory, preserve the last selected cell per sheet and avoid disk writes while changing cells/sheets.
- [x] Save changed values/formulas/styles/layout once on Document -> Main or Ctrl+S using targeted OpenXML operations.
- [x] Run LibreOffice headless only after Save, in an isolated profile, and merge calculated formula caches back while preserving the original formulas and workbook formatting.
- [x] Add regression coverage for deferred multi-sheet save, formula inputs, absolute Home formatting, row/column layout and formula-cache synchronization.
- [x] Update Windows/macOS run guides, verify real DLDA/Word files, publish all runnable aliases and smoke-launch the final Windows package.

## Phase 19 - Virtual spreadsheet viewport and formula commands
- [x] Replace the Document DataGrid with a continuously scrolling viewport that draws only visible cells and keeps one native editor overlay.
- [x] Add a renderer-independent spreadsheet command state for selection, navigation, value editing, formula editing, commit and cancel.
- [x] Keep formula results in cells while the full formula appears in the `fx` bar and only appears in-cell during edit mode.
- [x] Add Excel-like single-click selection, double-click/F2 editing, direct typing replacement and Enter/Tab/arrow navigation.
- [x] Add formula reference pointing by mouse, colored reference borders and A1/current-sheet formula token parsing.
- [x] Add formula function autocomplete and signature hints without requiring LibreOffice during typing.
- [x] Preserve OpenXML cell styles, variable row heights, column widths and per-sheet selection/scroll state.
- [x] Add focused core/viewport tests, run the full Release suite and verify performance and editing with the real Test workbook.
- [x] Publish Windows/macOS trial artifacts only after the virtual viewport passes the real-file workflow.

## Phase 20 - Excel coordinates, formula ranges and live values
- [x] Show Excel column letters (`A`, `B`, `C`...) in the viewport header and render the workbook header row as row `1`.
- [x] Support mouse-drag formula references such as `C5:C10`, including live formula text and colored range borders.
- [x] Recalculate a committed formula in memory and immediately replace the stale displayed value while keeping the formula in `fx`.
- [x] Append blank workbook columns when keyboard navigation moves beyond the current last column.
- [x] Add regression coverage for row/column coordinates, range insertion, live formula values and dynamic columns.
- [x] Run the complete Release/real-file workflow, publish Windows/macOS builds and mouse-test the Windows package.

## Phase 21 - Excel-compatible clipboard and range selection
- [x] Add normal multi-cell selection with mouse drag and Shift+arrow navigation.
- [x] Implement Windows `Ctrl+C`/`Ctrl+V` and macOS `Cmd+C`/`Cmd+V` with Excel-compatible tab/newline clipboard text.
- [x] Preserve formulas and cell formatting for internal copy/paste, translating relative A1 references at the destination.
- [x] Implement `Ctrl/Cmd+Shift+V` Paste Special for all, values, formulas and formatting.
- [x] Grow the native sheet by rows/columns when a paste destination extends beyond the current workbook area.
- [x] Add regression tests, run the full real-file workflow, publish Windows/macOS builds and mouse-test the Windows package.

## Phase 22 - Freeze panes, interactive scrollbars and copy mode
- [x] Read existing Excel Freeze Panes metadata from every DLDA sheet and preserve it through deferred saves.
- [x] Render frozen rows/columns in the native viewport while scrolling the remaining cells on Windows/macOS.
- [x] Support direct thumb dragging and track clicking on both vertical and horizontal scrollbars.
- [x] Show an Excel-like animated dashed border around the copied range independently of the active selection.
- [x] Cancel copy mode and remove its border with `Esc`.
- [x] Add regression coverage, verify the real Test workbook, mouse-test Windows and republish Windows/macOS builds.

## Phase 23 - User-controlled Freeze Panes
- [x] Add a compact Freeze toggle to the shared Windows/macOS Document toolbar.
- [x] Restore a sheet's previous Freeze Pane when toggled back on; use the active cell for sheets without a saved pane.
- [x] Keep Freeze changes deferred in memory and persist them through the existing autosave path.
- [x] Add OpenXML/ViewModel regression coverage and mouse-test the toggle with the real Test workbook.
- [x] Run the complete verification workflow and republish Windows/macOS builds.

## Phase 24 - Excel-style zoom and bottom navigation
- [x] Add 50%-200% native-grid zoom without changing saved row/column dimensions.
- [x] Support `Ctrl` + mouse wheel zoom while keeping the selected cell visible.
- [x] Add compact minus/slider/plus/percentage controls at the bottom-right.
- [x] Place sheet tabs and a real horizontal scrollbar on the same bottom navigation row.
- [x] Add regression coverage, mouse-test the real workbook and republish Windows/macOS builds.

## Phase 25 - Reliable Document save and LastEdit title
- [x] Commit the active native cell before Document loses focus or changes sheets.
- [x] Use one save path for Document autosave and `Ctrl/Cmd+S` on Windows/macOS.
- [x] Reopen the saved DLDA and rebuild Main from disk after returning from Document.
- [x] Show `DLDA - file.dlda - LastEdit - dd/MM/yyyy HH:mm` from the file timestamp.
- [x] Add regression coverage and run full real-file, mouse and publish verification.

## Phase 26 - Main grid state, delta refresh and zoom
- [x] Highlight only the exact Main data cell selected by mouse or context action.
- [x] Draw complete borders around every Main cell, including custom cell backgrounds.
- [x] Replace post-save grid reload with in-place updates for changed calculation results.
- [x] Preserve Main sheet, selected cell, horizontal/vertical scroll offsets and zoom across Document round trips.
- [x] Add 50%-200% Main zoom with buttons, slider and `Ctrl/Cmd` + mouse wheel.
- [x] Run regression, real-file, direct mouse and Windows/macOS publish verification.

## Phase 27 - Fast Document startup and lightweight calculation
- [x] Prepare the preferred Document sheet in the background after loading a DLDA.
- [x] Cache and reuse each sheet's live row/cell model instead of recreating every cell on tab switches.
- [x] Add built-in formula-cache calculation with optional LibreOffice fallback.
- [x] Verify all real workbook formula caches and a live TTC-to-HSHC dependency edit.
- [x] Remove the 1.5 GB LibreOffice bundle from primary distribution and republish Win/macOS.
- [x] Run final real-file, mouse and packaged-build verification.

## Phase 28 - Excel-style editor, ribbon and live filtering
- [x] Expand the native in-cell editor for long and multiline text while preserving Excel-like commit/cancel behavior.
- [x] Remove visible zoom controls from Main and Document; keep `Ctrl/Cmd` + mouse wheel zoom on both grids.
- [x] Add a compact Excel-style Document ribbon backed by real clipboard, font, alignment, number-format and Freeze commands.
- [x] Add a live display-only filter that keeps rows whose column B contains the typed text and preserves original workbook coordinates.
- [x] Add regression coverage for filtering, formatting and editor behavior.
- [x] Run the complete .NET/JavaScript and real-file workflow, mouse-test Windows, then republish Windows/macOS builds.

## Phase 29 - Cell-sized multiline editor
- [x] Keep the edit border exactly aligned with the selected cell instead of expanding over neighboring cells.
- [x] Wrap long edit text within the cell and scroll it internally with caret/arrow navigation without showing a scrollbar.
- [x] Run regression tests and direct Windows mouse QA with a long TTC cell.
- [x] Republish and smoke-test Windows and both macOS runtime builds.

## Phase 30 - Excel-style ribbon icons
- [x] Replace improvised Unicode ribbon symbols with DPI-independent Microsoft Fluent UI vector icons.
- [x] Cover Clipboard, Font, Alignment, Number, Search and Freeze Panes commands with function-specific icons.
- [x] Refine ribbon hover and checked states with a compact Excel-green visual treatment.
- [x] Record the Microsoft Fluent UI System Icons MIT license and source attribution.
- [x] Run the full regression suite and direct Windows mouse QA, then republish Windows and both macOS runtimes.

## Phase 31 - Excel sheet strip and color palettes
- [x] Restyle worksheet tabs as a compact Excel-like strip at the lower-left with active-tab underline and sheet navigation arrows.
- [x] Add an all-sheets `...` menu that marks the active sheet and switches the live native grid without rebuilding the workbook session.
- [x] Add a real `+` worksheet command that creates a unique blank OpenXML sheet and selects it immediately.
- [x] Put the horizontal scrollbar to the right and add a draggable vertical three-dot divider between the sheet area and scrollbar.
- [x] Replace the simple text/fill color pickers with Excel-like split buttons containing Theme, Standard and Recent color palettes plus Automatic/No Fill.
- [x] Add OpenXML worksheet-creation regression coverage and run direct Windows mouse QA for the complete sheet strip and palette flyouts.

## Phase 32 - Zoom-aware cell editor
- [x] Scale the in-cell editor font by the same zoom factor used to draw the selected spreadsheet cell.
- [x] Refresh the editor font immediately when zoom changes while the cell is already in edit mode.
- [x] Keep the workbook font size unchanged so zoom remains display-only and never alters the saved DLDA format.
- [x] Add regression coverage for 150% and 200% editor zoom and run the complete Release suite.

## Phase 33 - DLDA session working copy
- [x] Load `.dlda` files into a temporary session copy under `%TEMP%` on each open and keep all edits (Main/Document/grid state, formulas, formatting, layout) inside that session copy.
- [x] Redirect all workbook operations (read, edit, recalculation, sheet cache, bridge publish/save, autosave paths) to the active session file and auto-activate Document immediately after load.
- [x] Save session back to the source `.dlda` only on explicit actions (`Save`, `Ctrl/Cmd+S`) or app-exit confirmation, matching Excel-like deferred write behavior.
- [x] Ensure no data-loss on workbook close by prompting when session has unsaved changes and keeping `LastEdit` window title aligned to source file save time.
- [x] Build/verify the release branch with the current Phase 32+33 logic and re-run direct Windows smoke workflow.

## Phase 34 - Shared in-memory workbook session (redo after checkpoint)
- [x] Remove the `%TEMP%` working-copy lifecycle. Read the selected source workbook once, keep all sheet/table/grid state in RAM, and release the session only when the workbook changes or the app closes.
- [x] Make Main and Document share the same cell objects and update only the changed cell/formula/style/layout records in memory; sheet and tab switches must not read, write, recalculate or rebuild the workbook.
- [x] Persist all pending cell, format, row/column and Freeze Pane deltas to the source workbook through one OpenXML write session on explicit `Save` / `Ctrl+S` / `Cmd+S` only.
- [x] Keep every tab view alive for the application session and preserve Main selection/scroll/zoom plus Document sheet/cell/range/scroll/edit state across tab switches.
- [x] Restore Excel keyboard behavior in the Document editor: `Enter` commits and exits edit mode; `Alt+Enter` inserts a real line break without exposing `_x000D_` / `_x000A_` text.
- [x] Restore List Docx mouse dropdown selection, keyboard autocomplete and wheel selection; selecting an already-open Word file must activate its window.
- [x] Prompt to save unsaved RAM changes when closing the app and keep `LastEdit` based only on the source file's actual successful save time.
- [x] Add regression coverage for shared Main/Document identity, no source write on tab switch, delta save, Freeze/formula/style preservation, Enter/Alt+Enter and repeated-save stability.
- [x] Run the full automated suite, direct Windows mouse workflow and timing/RAM checks with `Z:\1_TCT319\2026\22_CV Thach Bich\Excel_CV_ThachBich - Copy.dlda`.
- [x] Publish and synchronize runnable one-file artifacts for Windows x64, macOS Intel and macOS Apple Silicon.

## Phase 35 - Incremental cross-sheet formula recalculation
- [x] Keep one ClosedXML calculation workbook in RAM and use its dependency invalidation so an edited source cell recalculates transitive formula dependents across every worksheet.
- [x] Synchronize only formula cells whose calculated value changed into the existing Main/Document cell objects and table cache; never reload a workbook, rebuild a sheet grid or lose selection during live recalculation.
- [x] Track changed formula caches separately from user-entered formulas and persist both through the existing streaming OpenXML delta save on explicit `Save` / `Ctrl+S` / `Cmd+S`.
- [x] Preserve the previous cached value for formulas unsupported by the built-in engine and keep LibreOffice as the explicit fallback calculation path.
- [x] Add regression coverage for direct references, cross-sheet lookup/range formulas and recursive dependent chains before and after save.
- [x] Run the full automated suite, perform direct Windows mouse QA on a safe copy of the Thach Bich DLDA workbook, measure edit/recalculation time and RAM, then publish Windows/macOS one-file artifacts.

## Phase 36 - User-managed UpdateVerNew field mappings
- [x] Replace the immediate `UpdateVerNew` action with a compact management window containing an editable two-column `Field cu` / `Field moi` table.
- [x] Support adding and removing mapping rows, plus JSON import/export with validation for empty and duplicate legacy field names.
- [x] Persist the mapping list in the current user's cross-platform local app-data folder and restore it on every app start.
- [x] Seed the first configuration from the old app rules, including concrete `TC_*` fields found in the selected Word document, then treat the saved JSON as the user's source of truth.
- [x] Pass the exact same user mappings through Windows Word COM and the macOS Office.js bridge while preserving MERGEFIELD formats.
- [x] Add automated persistence, import/export validation and migration regression coverage; run direct Windows mouse QA for in-cell editing, add/remove, save/reopen persistence and packaged smoke.
- [x] Publish and synchronize one-file artifacts for Windows x64, macOS Apple Silicon and macOS Intel.

## Phase 37 - Activate the exact selected Word window
- [x] Trace every List Docx selection route and keep mouse selection, keyboard autocomplete, Enter and wheel navigation on one activation path.
- [x] When the selected document is already open on Windows, activate its exact Word document window, restore it if minimized and bring it to the foreground without opening a duplicate copy.
- [x] Keep the macOS Office.js launch path activating Microsoft Word for the selected document while preserving the current linked-document context.
- [x] Add regression coverage for changed and already-selected documents, then run direct Windows mouse QA with multiple Word files already open.
- [x] Run the full automated suite and publish synchronized one-file artifacts for Windows x64, macOS Apple Silicon and macOS Intel.

## Validation Log
- 2026-08-20: Phase 37 resolves the selected Word document to its exact `Document.ActiveWindow.Hwnd`, restores only minimized windows and brings that handle to the foreground. The application-level Word handle remains a fallback for older Word versions that do not expose a document window handle.
- 2026-08-20: List Docx now uses a dedicated full-list popup for mouse selection while retaining AutoCompleteBox filtering for typed search. Direct Windows QA repeatedly switched between `A3_HS Khao sat.doc` and `A3_HS Khao sat_updated.docx`, reselected the current row, restored a minimized document, and verified the selected Word title became the top window without opening duplicates.
- 2026-08-20: Phase 37 passed 149/149 Release .NET tests and both JavaScript bridge suites. The exact packaged Win64 executable smoke-launched as `DLDA`, remained responsive and used about 267 MB at empty startup. Synchronized one-file executables and ZIPs are in `dist/phase37-final` and the primary `dist/win` / `dist/mac` aliases; SHA-256: Win `B5794D4253006C275131E6BBED9319B29A8550A2E89825FD4DF401D3C1BFFDB5`, macOS ARM64 `8623AA12BFF8E5CB842C45652E7AA553B8A76B3F2F63C99F07A7EFFBDE097602`, macOS x64 `27DF17F041277F1B4DD8ECDD7804222F7C3B82FC499CD7F8523CACD52A2BD11B`.
- 2026-08-20: Phase 36 replaces the immediate legacy rename action with a compact two-column mapping manager. Both columns edit in-place; add starts in `Field cu`, remove works on the selected row, and import/export use a versioned JSON document while accepting a bare mapping array for interchange.
- 2026-08-20: mappings persist per user at `%LOCALAPPDATA%\H2.Ver2\UpdateVerNew.field-mappings.json` on Windows and the equivalent local application-data folder on macOS. First use keeps the two special old-app mappings and discovers concrete `TC_*` fields from the selected Word document; after creation, the saved JSON is the user's source of truth.
- 2026-08-20: Windows COM and macOS Office.js now receive the same exact, case-insensitive mapping list and replace only the MERGEFIELD name, preserving every existing format switch. Direct Windows mouse QA covered opening, in-cell editing, add/remove, save, close and reopen persistence; the exact packaged Win64 executable smoke-launched as `DLDA` and remained responsive.
- 2026-08-20: Phase 36 passed 149/149 Release .NET tests and both JavaScript bridge suites with zero final build warnings/errors. One-file executables and ZIPs are in `dist/phase36-final`; SHA-256: Win `361DB52E4F18C13A6BF7B4156B3C46779C8E20C3D7449625DFFA87DDA455F499`, macOS ARM64 `566C3F708F1E2A7BCD5A232C66A0394BFFE3883E6E9A80341218F97637A81AEA`, macOS x64 `1BF2973A1C4FB343E0ABD9D0124CDE29B6BAFC8CC278B90C6F7F3D34DF63077C`.
- 2026-08-20: Phase 35 keeps ClosedXML's calculation dependency state in the shared RAM session. Each edit snapshots formula cells marked `NeedsRecalculation`, evaluates the transitive dirty chain, and applies only changed results to existing Main/Document cell objects and table caches. Unsupported `#NAME?` formulas retain their previous cache for the explicit LibreOffice fallback path.
- 2026-08-20: real-workbook regression with more than 1,200 cross-sheet formulas measured 130.4 ms for the first edit that settles the initial calculation state and 20.2 ms for the next dependency-only edit. The 2.7 MB Thach Bich QA workbook measured 127.6/19.8 ms. Vietnamese decimal input such as `13,95` is parsed as 13.95 for calculations while text concatenation retains Vietnamese display semantics.
- 2026-08-20: direct Windows mouse QA edited `TTC!C3`; Enter responded in 103 ms and recalculated 33 formula cells. `HSHC!B3` displayed the new value immediately while its `VLOOKUP` formula remained intact, and Main showed the same RAM value before save. Main/Document input transitions were 107-163 ms. `Ctrl+S` persisted the dependent formula cache, a second unchanged save left RAM stable at about 347 MB, and the source QA hash remained `BB7881D2BFE737B44DEEA3DD6C485161AAC5B073FF3E6145BC7D7CF58FED29D2`.
- 2026-08-20: Phase 35 passed 140/140 Release .NET tests and both JavaScript bridge suites with zero final build warnings/errors. One-file executables are in `dist/phase35-final/win` and `dist/phase35-final/mac`; SHA-256: Win `CA4985729698F551EF945C4761D4C0C774B214CFE0AE68476EE305BAB4EA31DB`, macOS ARM64 `0EE92EBF8249C127826AA2E1497C65B91C93CC65C102979E6CAFB924C60D0704`, macOS x64 `21F716D7CCF6990CA7BBD6A505BE1628B22FB57FA96E7A37627C88EFF2F0A7D4`.
- 2026-08-20: Phase 34 redo starts from Git checkpoint `dfbb6af`; the rejected post-branch implementation is preserved as stash `backup-broken-post-branch-2026-08-20`. The `%TEMP%` workbook session was removed and Main/Document now share one RAM workbook model for the application session.
- 2026-08-20: the OpenXML reader/writer now streams rows and ignores value-less XFD style cells when materializing the native grid while preserving those cells in the source package. The real Thach Bich workbook dropped from 650-940 MB to about 247-309 MB during normal use; two Main/Document round trips responded in 123-181 ms.
- 2026-08-20: direct Windows mouse QA on a safe copy of `Z:\1_TCT319\2026\22_CV Thach Bich\Excel_CV_ThachBich - Copy.dlda` verified Enter commit/exit, Alt+Enter multiline input, immediate Main/Document RAM synchronization before save, List Docx mouse dropdown/autocomplete, Ctrl+S and the close-save prompt. Streaming Ctrl+S changed only the two dirty cells, peaked at 306 MB from a 271 MB baseline and remained responsive.
- 2026-08-20: Phase 34 passed 138/138 Release .NET tests and both JavaScript bridge suites with zero build warnings/errors. One-file self-contained releases are in `dist/phase34-final/win` and `dist/phase34-final/mac`; SHA-256: Win `9FA65B3D4F0DF98B2AA8E5B97B93A2D4F515358858611F91A53561B26269A4EE`, macOS ARM64 `8CBFC26D14DDC5D54B8B6166DE230B64449FEC6F9B24ED1FEE2893BA121FD9A6`, macOS x64 `20277B67DFB422EEA4E48FA1C74C83DF653B955E69FEE11C4A208C05F669AB30`.
- 2026-08-17: implemented Session Working Copy behavior for DLDA in `MainViewModel`, including `_workbookSessionRoot`, `_workbookSessionPath`, deferred source save, and `ActiveWorkbookPath` routing for all Document/Main read/write paths.
- 2026-08-17: `dotnet build -c Release` completed successfully with 0 warnings and 0 errors after session changes.
- 2026-08-17: added runtime session copy + deferred source save logic to `MainViewModel`; no `.dlda` source write occurs during tab switching, and `Ctrl/Cmd+S` writes back to source only.
- 2026-08-16: published Phase 32 one-file builds to `dist/phase32-trial` and refreshed primary/compatibility folders. SHA-256: Win `76BC81D4...F3C418`, macOS ARM64 `61B9C0F7...44FCE5`, macOS x64 `7D528526...EA33EE`.
- 2026-08-16: Phase 32 fixes the edit-mode size jump: a 12 pt cell opens at 18 px under 150% zoom and changes live to 24 px at 200%, while the persisted cell font remains 12 pt. All 134/134 Release tests passed with 0 build warnings/errors.
- 2026-08-16: final `dist/win/H2.Desktop.exe` opened the clean real-workbook copy `artifacts/phase31-final-smoke.dlda`, displayed its `LastEdit` title and remained responsive; the app was left open for user testing.
- 2026-08-16: published Phase 31 self-contained one-file builds to `dist/phase31-trial` and refreshed primary/compatibility Win/macOS folders. SHA-256: Win `F8849E7B...E93899`, macOS ARM64 `E4AE7195...3F647F`, macOS x64 `7EB8EFF7...DAA2F2`.
- 2026-08-16: Phase 31 passed all 133/133 Release tests. Real Test verification preserved 296 formulas, styles, dimensions and Freeze Panes; Word updates completed 115/115, 115/115 and 34/34 with 0 errors/0 warnings. Report: `artifacts/real-file-verification/20260816-181709/real-file-report.md`.
- 2026-08-16: Phase 31 rebuilt the Document footer as an Excel-like sheet strip. Direct Windows mouse QA dragged the three-dot divider from 482 px to 650 px and confirmed that the sheet area grows while the horizontal scrollbar shrinks.
- 2026-08-16: the all-sheets menu listed all six source sheets, marked `TTC`, and switched the live grid to `HSGS`. The `+` command created and selected the real OpenXML worksheet `Sheet1`; the title/status timestamp updated without restarting Document.
- 2026-08-16: fill and text color split buttons now expose 60 Office-theme shades, 10 standard colors and a 10-entry recent-color list, with `No Fill` and `Automatic` commands. The palettes and command icons are shared by Windows and macOS.
- 2026-08-16: Phase 30 replaced every improvised Document ribbon symbol with Microsoft Fluent UI System Icons 1.1.337 vector geometry. The icon resources are shared by Windows/macOS, remain sharp at arbitrary DPI and add no runtime icon package; attribution is recorded in `THIRD_PARTY_NOTICES.md`.
- 2026-08-16: direct Windows mouse QA opened the TTC sheet at the default 1100x700 window, verified that all ribbon groups fit without overflow, all icons render, the search glyph aligns inside the filter box, formatting buttons remain clickable, and active Freeze Panes uses a white table icon on Excel green.
- 2026-08-16: Phase 30 passed all 132/132 .NET tests and published self-contained one-file builds for `win-x64`, `osx-arm64` and `osx-x64`. SHA-256: Win `E2742E98...AAB84EC3`, macOS ARM64 `6842AC17...0B68C3B0`, macOS x64 `6A07CDF4...851F9810`.
- 2026-08-16: Phase 29 keeps the multiline editor exactly inside the selected cell, hides both editor scrollbars and follows the caret through wrapped visual lines. Direct Windows mouse QA used a 36-segment TTC value: the end of the value was visible at the final caret position, Up moved within the editor, Ctrl+Home returned to the first lines, and Esc restored the original value.
- 2026-08-16: Phase 29 passed all 132/132 .NET tests and published matching self-contained one-file builds for `win-x64`, `osx-arm64` and `osx-x64`. SHA-256: Win `81FC60E5...C9A5CFEB`, macOS ARM64 `667E0D3C...39A05475`, macOS x64 `595435B4...423382B`.
- 2026-08-16: Phase 28 replaced the flat Document toolbar with an Excel-positioned ribbon: Clipboard, Font, Alignment, Number and Freeze Panes. Commands operate on the current range; vertical alignment, strike and number formats now round-trip through OpenXML.
- 2026-08-16: Phase 28 initially expanded the long-text editor across the viewport; direct Windows mouse QA verified editing and cancel behavior. Phase 29 subsequently replaced that layout with the cell-sized, scrollbar-free editor recorded above.
- 2026-08-16: live column-B filtering collapses nonmatching rows without modifying data or renumbering coordinates. Automated coverage verifies that text found only in column A does not match; mouse QA uses a field name from column B and confirms that clearing the filter restores all rows.
- 2026-08-16: visible zoom bars were removed from Main and Document. `Ctrl/Cmd` + wheel remains wired in both viewports, with Main using a tunneling handler so DataGrid cannot consume the wheel event first.
- 2026-08-16: final verification passed all 132/132 .NET tests and both JavaScript bridge suites. Real Test files preserved 296 formulas, styles, sizes and Freeze metadata; Word updates completed 115/115, 115/115 and 34/34 with 0 errors/0 warnings. Report: `artifacts/phase28-real-files-final/real-file-report.md`.
- 2026-08-16: published self-contained one-file builds for `win-x64`, `osx-arm64` and `osx-x64` to `dist/phase28-trial` and refreshed primary aliases after correcting the live filter to column B. SHA-256: Win `BCD407D4...73C56A`, macOS ARM64 `5EEE7B60...4C83B`, macOS x64 `C44CC6CA...127C7`. Final `dist/win/H2.Desktop.exe` opened the real-workbook copy and remained responsive.
- 2026-08-15: Phase 27 primary Windows distribution now contains only `H2.Desktop.exe` plus its run guide (111.7 MB total, 2 files); the old 11,015-file/1.5 GB LibreOffice tree moved to `dist/optional-libreoffice-win` and is no longer required for the supplied workbook. Published matching `win-x64`, `osx-arm64` and `osx-x64` one-file builds to `dist/phase27-trial` and refreshed all aliases. Runtime SHA-256 values: Win `D849DF73...D87EE2`, macOS ARM64 `2C2FF9D4...C7EF7`, macOS x64 `27FBBCA9...1B266`.
- 2026-08-15: the Phase 27 packaged Windows app launched the real Test workbook without bundled LibreOffice and remained responsive. A cold run of the newly hashed one-file package took about 15.4 seconds because .NET extracted its native payload; the second run loaded the workbook in about 1.5 seconds. The app was left open. Real-file verification again completed 115/115, 115/115 and 34/34 Word fields with 0 errors/0 warnings; report: `artifacts/phase27-real-files-final/real-file-report.md`.
- 2026-08-15: Phase 27 moved TTC cell-model construction off the UI thread and caches models per sheet. Direct Windows mouse timing on the real Test workbook was 459 ms for the first Document transition and 434 ms for the next transition, including Computer Use screenshot/state capture; app window startup was 2.7 seconds.
- 2026-08-15: the built-in calculation engine recalculated at least 1,200 formula cells in the real workbook without LibreOffice. All cached results matched the source cell-for-cell, and editing `TTC!C3` propagated `MANAGED_REAL_EDIT` into the dependent HSHC VLOOKUP result. All 130/130 .NET tests and both JavaScript bridge suites passed.
- 2026-08-15: final `dist/win/H2.Desktop.exe` launched the real `Test/Excel_Thuan Thanh 6789.dlda`, displayed its `LastEdit` title and remained responsive; it was left open for user testing. The packaged HWND still reports the pre-existing NERA owner mismatch to Computer Use after the required refresh/retry, while the identical Release implementation was fully mouse-tested through the controllable dotnet host.
- 2026-08-15: published Phase 26 one-file builds for `win-x64`, `osx-arm64` and `osx-x64` to `dist/phase26-trial`, refreshed all primary/compatibility aliases and updated their run guides. SHA-256 is identical inside each runtime group: Win `7E693163...CF2D74`, macOS ARM64 `5AFA3DB5...FEEA`, macOS x64 `BB1261DD...141E`.
- 2026-08-15: Phase 26 direct Windows mouse QA selected an exact Main cell, zoomed Main from 100% to 110%, preserved the TTC sheet/cell/scroll/zoom across a Document round trip, edited `TTC!C4` to `PHASE26_DELTA` without pressing Enter, and saw the changed value immediately in the same Main row without rebuilding the grid. Complete cell borders remained aligned at 110%.
- 2026-08-15: Phase 26 regression passed all 128/128 .NET tests and both JavaScript bridge suites. Real-file verification preserved 296 formulas, styles, sizes and Freeze metadata; Word updates completed 115/115, 115/115 and 34/34 with 0 errors/0 warnings. Report: `artifacts/phase26-real-files-final/real-file-report.md`.
- 2026-08-15: Phase 25 now commits an active cell/formula-bar edit before Document loses focus, uses the same save path for autosave and `Ctrl+S`/`Cmd+S`, clears the workbook cache, and rebuilds Main from the saved DLDA. The window title follows `DLDA - file.dlda - LastEdit - dd/MM/yyyy HH:mm` using the real file timestamp.
- 2026-08-15: direct Windows mouse QA edited `TTC!C3` without pressing Enter and changed directly to Main; `PHASE25_AUTOSAVE` appeared immediately in Main and in `sheet4.xml`. A second edit saved with `Ctrl+S` wrote `PHASE25_CTRL_S`; returning to Main showed both values and the title changed from `11:07` to `14:29`.
- 2026-08-15: the Release build completed with 0 warnings/0 errors; all 126/126 .NET tests and both JavaScript bridge suites passed. Real-file verification preserved 296 formulas, styles, dimensions and Freeze metadata; Word updates completed 115/115, 115/115 and 34/34 with 0 errors/0 warnings. Report: `artifacts/phase25-real-files-final/real-file-report.md`.
- 2026-08-15: published matching one-file `win-x64`, `osx-arm64` and `osx-x64` builds to `dist/phase25-trial` and refreshed every primary/compatibility alias; SHA-256 matches inside each runtime group. The final Windows package loaded the real Test workbook and remains responsive. Direct package capture still hit the known NERA HWND-owner mismatch after refresh/retry, while the same Release code was fully mouse-tested through the controllable dotnet host.
- 2026-08-15: Phase 24 added 50%-200% zoom to the shared native grid. `Ctrl` + mouse wheel, the bottom-right slider and compact `-`/`+` buttons update cell geometry, text and headers in 10% steps while keeping the active cell visible; base row heights and column widths remain unchanged for OpenXML saves.
- 2026-08-15: the Document bottom area now follows the Excel arrangement: sheet tabs with left/right navigation at the lower-left, a real horizontal scrollbar to their right on the same row, and zoom controls on a separate row at the bottom-right. Direct Windows mouse QA confirmed sheet navigation, scrollbar arrow/track/thumb movement, Freeze stability, plus-button zoom and direct slider zoom to 170%.
- 2026-08-15: all 125/125 Release tests and both JavaScript bridge tests passed. SHA-256 proved the real QA DLDA remained byte-identical after zoom/scroll only. Real-file verification preserved 296 formulas, styles, dimensions and Freeze metadata; Word updates completed 115/115, 115/115 and 34/34 with 0 errors/0 warnings. Report: `artifacts/phase24-real-files-final/real-file-report.md`.
- 2026-08-15: published matching one-file `win-x64`, `osx-arm64` and `osx-x64` builds to `dist/phase24-trial` and refreshed every primary/compatibility alias; each runtime group has one SHA-256. The final Windows package loaded the QA workbook and remained responsive. Direct package capture still hit the known NERA HWND-owner mismatch after refresh/retry, while the same Release code was fully mouse-tested through the controllable dotnet host.
- 2026-08-15: Phase 23 added a shared `Freeze` toggle to the Windows/macOS Document toolbar. Existing panes can be disabled and restored without losing their previous split; sheets without a pane freeze the rows above and columns left of the selected cell. Freeze edits stay in the deferred session and autosave with the workbook when returning to Main.
- 2026-08-15: direct Windows mouse QA loaded the real Test workbook, disabled/re-enabled TTC's original `C1` pane, then selected `DL!C3` and created a new 2-row/2-column pane. Horizontal and vertical thumb dragging kept rows 1:2 and columns A:B fixed; returning to Main wrote `xSplit=2`, `ySplit=2`, `topLeftCell=C3` to the DL worksheet XML.
- 2026-08-15: all 124/124 Release tests and both JavaScript bridge tests passed. Real-file verification preserved 296 formulas, styles, sizes and original Freeze metadata; Word updates completed 115/115, 115/115 and 34/34 with 0 errors/0 warnings. Report: `artifacts/phase23-real-files-final/real-file-report.md`.
- 2026-08-15: published matching one-file `win-x64`, `osx-arm64` and `osx-x64` builds to `dist/phase23-trial` and refreshed every primary/compatibility alias; SHA-256 is identical inside each runtime group. The final Windows package loaded the saved Freeze QA workbook and remained responsive. Direct package capture still hit the known NERA HWND-owner mismatch after refresh/retry, while the same Release code was fully mouse-tested through the controllable dotnet host.
- 2026-08-15: Phase 22 reads and preserves worksheet Freeze Panes through OpenXML and renders frozen rows/columns in the shared Windows/macOS native viewport. Both scrollbar thumbs support direct mouse dragging and track paging; copied ranges show an animated dashed border independent of the active selection, and `Esc` cancels copy mode.
- 2026-08-15: direct Windows mouse QA on the real Test workbook confirmed `TTC` keeps columns A:B frozen while horizontal/vertical scrollbar thumbs move the remaining cells. `Ctrl+C` marked the selected range across the freeze boundary, the border remained after selecting another cell, and `Esc` removed it.
- 2026-08-15: all 122/122 Release tests and both JavaScript bridge tests passed. Real-file verification found the expected 1-column freezes on HSHC/HSPAKTTC/HSGS and 2-column freeze on TTC, preserved 296 formulas/styles/sizes/Freeze metadata, updated Word fields 115/115, 115/115 and 34/34, with 0 errors/0 warnings. Report: `artifacts/phase22-real-files-final/real-file-report.md`.
- 2026-08-15: published matching one-file `win-x64`, `osx-arm64` and `osx-x64` builds to `dist/phase22-trial` and refreshed all primary/compatibility aliases; each runtime has one unique SHA-256 across its aliases. The final `dist/win/H2.Desktop.exe` loaded Test workbook/Word copies and remained responsive. Direct package capture still hit the known NERA HWND-owner mismatch after the required refresh/retry.
- 2026-08-15: Phase 21 added Excel-compatible multi-cell selection, Windows `Ctrl+C`/`Ctrl+V`, macOS `Cmd+C`/`Cmd+V`, and `Ctrl/Cmd+Shift+V` Paste Special for all, values, formulas and formatting. Internal paste preserves styles and translates relative A1 references; external TSV handles tabs, quotes and multiline cells.
- 2026-08-15: large paste/delete operations now run as one native batch so workbook table caching occurs once per range. Paste destinations grow the workbook by rows/columns as needed, and all new values/formulas/styles remain in the deferred OpenXML save session.
- 2026-08-15: direct Windows mouse QA dragged `D3:E4`, copied/pasted the 2x2 range, confirmed `=C3` translated to `=E4`, opened all four Paste Special choices, pasted values without formulas, accepted external 2x2 TSV, created columns `H:I`, and verified the autosaved worksheet XML contained the expected formulas and values.
- 2026-08-15: all 121/121 Release tests and both macOS bridge JavaScript tests passed. Final real-file verification preserved 296 formulas, updated Word fields 115/115, 115/115 and 34/34, with 0 errors/0 warnings. Report: `artifacts/phase21-real-files-final/real-file-report.md`.
- 2026-08-15: published matching one-file `win-x64`, `osx-arm64` and `osx-x64` builds to `dist/phase21-trial` and refreshed all primary/compatibility aliases. The final `dist/win/H2.Desktop.exe` smoke-launched with the Test workbook copy and remained responsive; direct package capture still hit the known NERA HWND-owner mismatch after the required refresh/retry.
- 2026-08-15: Phase 20 restored true Excel coordinates: the viewport header now uses `A`, `B`, `C`... and workbook header data is editable row `1`. Coordinate QA confirmed `D3` refers to the exact visible cell and formula ranges align with the selected rows.
- 2026-08-15: direct mouse QA entered `=SUM(` in `D3`, dragged a multi-row reference with a live blue range border, completed the formula and displayed its calculated value immediately after Enter. Keyboard navigation from the previous last column `G` created and selected blank `H4` without rebuilding the workbook session.
- 2026-08-15: added the MIT-licensed ClosedXML calculation engine as an in-memory preview layer. Formula/raw cached values are persisted together, while LibreOffice headless and Excel recalculation flags remain the full-workbook authority on save/open.
- 2026-08-15: all 117/117 Release tests and both macOS bridge JavaScript tests passed. Real-file verification preserved 296 formulas and updated Word fields 115/115, 115/115 and 34/34 with 0 errors/0 warnings. Report: `artifacts/phase20-real-files/real-file-report.md`.
- 2026-08-15: published matching one-file `win-x64`, `osx-arm64` and `osx-x64` builds to `dist/phase20-trial` and refreshed primary aliases. The final Windows package opened the Test copies and remained responsive; Computer Use still rejected its NERA-attributed HWND after the required refresh/retry, while the same build was fully mouse-tested through the controllable dotnet host.
- 2026-08-15: Phase 19 replaced the Document DataGrid with a visible-cell virtual viewport and one native edit overlay. Mouse QA covered exact selection, wheel scrolling, F2/formula display, function suggestions/signatures, pointed cell references, formula commit, sheet switching and Main/Document round trips with restored cell/scroll state.
- 2026-08-15: GUI editing on a copy of the real workbook saved `=C3` into `TTC!D3`; the source remained unchanged and the saved sheet formula count increased from 320 to 321. The complete Release suite passed 116/116 tests for both the .NET 8 app and the net472-compatible core, plus both macOS bridge JavaScript tests.
- 2026-08-15: final real-file verification loaded all six sheets, preserved all 296 formulas and cell styles/sizes, found no unresolved line-break escapes, and updated Word fields 115/115, 115/115 and 34/34 with 0 errors/0 warnings. Report: `artifacts/phase19-virtual-viewport-real-files-final/real-file-report.md`.
- 2026-08-15: published one-file `win-x64`, `osx-arm64` and `osx-x64` trial builds to `dist/phase19-trial`; primary/compatibility distribution aliases were refreshed and SHA-256 matched per runtime.
- 2026-08-15: the final `dist/win/H2.Desktop.exe` smoke-launched with Test workbook/Word copies, linked and opened the requested Word copy, and remained responsive. Computer Use listed both exact H2 windows but again attributed their HWNDs to NERA and rejected the initial and refreshed captures with identical owner paths, so no stale-coordinate clicks were issued against the packaged process.
- 2026-08-14 17:40: Phase 18 passed all 110/110 Release tests with 0 warnings. The native-grid regression kept formula/style/layout edits through auxiliary-sheet switches until one explicit save; the real LibreOffice headless test preserved `=UPPER(B2)` and refreshed its cached result to `NATIVE GRID`.
- 2026-08-14 17:40: real Test verification loaded all six sheets, preserved all 296 formulas and checked styles/sizes, found 0 unresolved line-break escapes, and updated Word fields 115/115, 115/115 and 34/34 with 0 errors/0 warnings. Report: `artifacts/phase18-native-grid-real-files/real-file-report.md`.
- 2026-08-14 17:40: macOS Word/add-in JavaScript syntax and both bridge suites passed. Published matching Windows aliases plus macOS arm64/x64 aliases; SHA-256 matched within each runtime. `dist/win/H2.Desktop.exe` smoke-launched with the Test copies, remained responsive and started no LibreOffice UI/render process while idle.
- 2026-08-14 17:40: direct mouse automation was attempted with the exact `H2 Data Ver2` window. Computer Use again attributed its HWND to NERA and rejected both the initial capture and the required refreshed retry even though old/current owner paths were identical, so no stale coordinates or blind clicks were used.
- 2026-08-14 16:52: Phase 17 passed all 105/105 Release tests. The packaged LibreOfficeKit verifier selected `TTC!B3`; its raw cursor `795, 825, 3479, 404, 1, 2` contained the exact click point `3000,900`, the live Bold operation changed the tile hash, and all 1,273 formulas remained unchanged.
- 2026-08-14 16:52: republished all four Windows aliases and both macOS architecture aliases. The Windows package opened the real Test workbook and remains responsive as `H2 Data Ver2`. Computer Use again returned that exact H2 title under NERA's executable and rejected both the initial capture and the required refresh/retry with identical owner paths, so no stale coordinates were used.
- 2026-08-14 16:16: Phase 16 passed all 105/105 Release tests. The real LibreOfficeKit verifier opened all six Test sheets, selected `TTC!B3` through mouse callbacks, accepted direct keyboard input and exact `fx` replacement with Vietnamese text, rendered a nonblank 3,840,000-byte tile, and preserved all 1,273 formulas.
- 2026-08-14 16:16: Home formatting round trips passed for font family/size, text/fill colors, alignment and wrapping. The live Bold shortcut changed the rendered tile and the targeted save toggled the source style without expanding the DLDA through a full LibreOffice export.
- 2026-08-14 16:16: final real-file verification preserved 296 formulas, found 0 unresolved line-break escapes, and updated Word fields 115/115, 115/115 and 34/34 with 0 errors/0 warnings. Report: `artifacts/phase16-final-real-file/real-file-report.md`.
- 2026-08-14 16:16: republished matching self-contained `win-x64`, `osx-arm64` and `osx-x64` executables to every primary/compatibility distribution folder. The final Windows executable smoke-launched as `H2 Data Ver2` and remains open. Computer Use listed that exact H2 window but attributed its HWND to NERA and rejected both attempts with an identical owner mismatch, so no blind desktop clicks were issued.
- 2026-08-14 15:03: Phase 15 passed all 104/104 Release tests. The packaged LibreOfficeKit runtime opened all six Test sheets (`HSHC`, `HSPAKTTC`, `HSGS`, `TTC`, `DL`, `TTCDTNT`), selected `TTC`, rendered a nonblank 3,840,000-byte tile with 1,278 sampled colors, edited `TTC!B3` and persisted the exact value to the DLDA copy.
- 2026-08-14 15:03: real-file verification preserved 296 formulas and all checked formatting, reported 0 unresolved line-break escapes, and updated Word fields 115/115, 115/115 and 34/34 with 0 errors/0 warnings. Report: `artifacts/phase15-final-real-file/real-file-report.md`.
- 2026-08-14 15:03: republished matching Windows, macOS Apple Silicon and macOS Intel executables to the primary and compatibility distribution folders. The packaged Windows app smoke-launched with the Test workbook and remains open. Direct mouse input was skipped after Computer Use again attributed H2's HWND to NERA and rejected it even though the reported old/current owner paths were identical.
- 2026-08-14 14:41: Phase 14 final Release suite passed 104/104 tests and both macOS bridge JavaScript syntax checks. Real-file verification preserved 296 formulas and all checked formatting, decoded every line-break escape, updated Word fields 115/115, 115/115 and 34/34, with 0 errors/0 warnings. Report: `artifacts/phase14-final-real-file/real-file-report.md`.
- 2026-08-14 14:38: the final bundled LibreOffice 25.2.6.2 runtime opened all six sheets in `Excel_Thuan Thanh 6789.dlda`, selected `TTC`, rendered a 3,840,000-byte nonblank tile with 1,278 sampled colors, edited `TTC!B3` through native callbacks, and persisted the exact value back to the DLDA copy. The package disables runtime self-upgrade and rejects affected LibreOffice 25.8/26.x versions on Windows.
- 2026-08-14 14:42: published `dist/win/H2.Desktop.exe` with its bundled LibreOfficeKit runtime plus `dist/mac/arm64/H2.Desktop` and `dist/mac/x64/H2.Desktop`. The final Windows package smoke-launched with the real Test copies and linked the exact open Word document. Direct mouse input remains blocked by a Computer Use ownership error: HWND 658258/1575762 is returned as H2 but attributed to the unrelated NERA executable, then rejected with identical old/current owner paths.
- 2026-07-30 16:30: Phase 13 passed both JavaScript suites and all 95/95 Release tests. Post-GUI real-file verification reported 0 errors/0 warnings, preserved 296 formulas plus all tested cell styles/row heights/column widths, and updated Word fields 115/115, 115/115 and 34/34. Report: `artifacts/real-file-verification/20260730-161930/real-file-report.md`.
- 2026-07-30 16:25: direct Windows mouse test loaded the real Test DLDA, confirmed full Main grid lines and wrapped rows, displayed TTC cell fonts/colors/wrap/column sizes in Document, restored `TTC` cell `D7` and its scroll position after Main -> Document in under one second, and displayed the bottom Update progress bar before completing the copied Word document at 115/115 fields with 0 requiring review.
- 2026-07-30 16:30: republished `dist/win`, all Windows one-file aliases, `dist/mac/arm64`, `dist/mac/x64` and both mac-single aliases. SHA-256 checks confirmed every alias matches its current runtime build.
- 2026-07-30 15:00: direct Windows mouse test loaded `Excel_Thuan Thanh 6789.dlda`, selected the artifact Word folder and `HSPAKTTC`, then updated `A3_HS Khao sat_source.doc` through live Word COM. H2 reported 115/115 fields updated; Word showed real multiline paragraphs and Find returned `No matches` for `_x000`.
- 2026-07-30 14:38: Phase 12 passed both JavaScript suites and all 95/95 Release tests. Real-file verification updated 115/115, 115/115 and 34/34 fields with 0 errors/0 warnings; XML inspection of generated DOCX files found 0 `_x000A_`, 0 `_x000D_` and real Word break elements. Report: `artifacts/real-file-verification/20260730-143741/real-file-report.md`.
- 2026-07-30 11:17: final Phase 11 verification passed the Spreadsheet session and Word format JavaScript suites plus all 91/91 Release tests. Republished Windows multi-file/one-file and macOS Apple Silicon/Intel packages; checksum checks confirmed every distribution alias contains the same current executable for its runtime.
- 2026-07-30 10:55: Phase 11 Release tests passed 91/91; Spreadsheet and Word Office.js JavaScript syntax checks passed. Real-file verification preserved 296 formulas, found 0 unresolved line-break escapes, updated Word fields 115/115, 115/115 and 34/34, with 0 errors and 0 warnings. Report: `artifacts/real-file-verification/20260730-104412/real-file-report.md`.
- 2026-07-30 10:55: direct Windows mouse test with `Excel_Thuan Thanh 6789.dlda` and `A3_HS Khao sat.doc` confirmed Main row reflow after column drag, Document wrap/reflow, List Field auto-height, STT-to-Word MERGEFIELD navigation, Section loading and always-on-top pin behavior. Republished `dist/win`, Windows one-file aliases, `dist/mac/arm64`, `dist/mac/x64` and both mac-single aliases.
- 2026-07-30 00:59: Phase 10 tests passed 88/88 plus the Word Office.js JavaScript format suite. Real-file verification preserved 296 formulas, updated Word fields 115/115, 115/115 and 34/34, and passed six injected format cases with 0 errors/0 warnings. Report: `artifacts/format-verification/20260730-004724/real-file-report.md`.
- 2026-07-30 00:59: direct Windows mouse test on a copy of the real Test Word file confirmed bare `#.###` produces `1.047.856.000`; manually entering `#.###en` in List Field saves as `#.###EN` and produces `1,047,856,000`, with Update completing 115/115. Republished all Windows and macOS folders as current one-file/multi-file builds.
- 2026-07-30 00:32: republished `dist/win`, `dist/win-fixed-onefile/H2.Desktop.exe`, `dist/win-current/H2.Desktop.exe`, `dist/mac/arm64/H2.Desktop`, `dist/mac/x64/H2.Desktop` and both mac-single compatibility paths. Alias hashes match and every single-file folder contains exactly one executable. The final Windows package was mouse-tested Main -> Document (`TTC`) -> Main (`HSHC`) with the Test workbook and remains open.
- 2026-07-30 00:30: Phase 9 Release tests passed 71/71; Spreadsheet JavaScript syntax and clean/dirty session tests passed. Direct Windows mouse test loaded `D:\VSstudio\DataBMVN\Test\Excel_Thuan Thanh 6789.dlda`, opened `TTC`, restored `HSHC`, and confirmed the clean return no longer waits through the old save-poll timeout.
- 2026-07-30 00:30: final real-file verification preserved 296 formulas, decoded all line breaks, updated Word fields 115/115, 115/115 and 34/34, with 0 errors and 0 warnings. Warm six-sheet batch read averaged 25.2 ms versus 38.6 ms for repeated per-sheet opens. Report: `artifacts/final-optimization-verification/20260730-003020/real-file-report.md`.
- 2026-07-29 23:34: Phase 8 Release tests passed 69/69; Word and Spreadsheet bridge JavaScript syntax checks passed. Final real-file verification preserved 296 formulas, found 0 unresolved line-break escapes, updated Word fields 115/115, 115/115 and 34/34, with 0 errors and 0 warnings. Report: `artifacts/final-verification/20260729-233001/real-file-report.md`.
- 2026-07-29 23:34: direct Windows mouse test used copies of `Excel_Thuan Thanh 6789.dlda` and `A3_HS Khao sat.doc`: Document opened `TTC` after Main had `HSPAKTTC`, editing `C3` kept focus and showed `Chua luu`, waiting and entering List Field did not write the marker to disk, List Field loaded all 115 field occurrences, and editing/saving field #1 format to `Upper` updated the linked Word document.
- 2026-07-29 23:34: republished `dist/win`, `dist/win-fixed-onefile/H2.Desktop.exe`, `dist/win-current/H2.Desktop.exe`, `dist/mac/arm64/H2.Desktop`, `dist/mac/x64/H2.Desktop` and compatibility mac-single paths. Each mac architecture folder contains exactly one file; the final Windows single-file build smoke-launched successfully with the test DLDA and Word document and was left open.
- 2026-07-29: changed the `List Docx >>>` action from selecting one Word file to selecting a folder. The shared Windows/macOS ViewModel scans and sorts `.doc/.docx`, ignores Office lock files, populates the editable ComboBox, opens/links its selected document, and clears stale links for empty folders.
- 2026-07-29 22:15: Word-folder regression tests passed with the full suite: 64/64. Real-file verification passed with 0 errors and 0 warnings; republished Windows, Windows single-file, macOS arm64/x64 and compatibility aliases; Windows single-file smoke test passed. Report: `artifacts/real-file-verification/20260729-221524/real-file-report.md`.
- 2026-07-29: fixed Excel/OpenXML escaped line breaks (`_x000D__x000A_` and `_x000D_` plus a physical newline) at the workbook reader boundary for Main, Document, Update and insertion on Windows/macOS. Literal escaped marker text remains literal, multiline saves preserve whitespace, and the macOS Word add-in emits real OOXML line breaks.
- 2026-07-29 22:02: newline regression tests passed: 62/62; macOS add-in JavaScript syntax passed. Real-file verification found 38 decoded multiline cells, 0 unresolved line-break escapes, preserved 296 formulas, updated Word fields 115/115, 115/115 and 34/34, with 0 errors and 0 warnings. Republished Windows/macOS builds and smoke-tested the Windows single-file executable successfully. Report: `artifacts/real-file-verification/20260729-220238/real-file-report.md`.
- 2026-07-29: corrected old-app cell insertion parity: left double-click inserts the exact cell's default field/Rutgon identity; right-click keeps the exact cell and exposes the legacy date/Upper insertion formats. Removed the global insertion-format selector so a double-click cannot inherit a stale format. Shared Avalonia behavior applies to Windows and macOS.
- 2026-07-29 12:23: unit tests passed: 45/45.
- 2026-07-29 12:11: real-file verification passed with 0 errors, 0 warnings.
- 2026-07-29 12:12: dist/win, dist/mac/arm64, dist/mac/x64 publish completed.
- 2026-07-29 12:12: dist/win smoke test started with Test workbook and Word document.
- 2026-07-29 12:23: real-file verification passed again with Main/Document tab workflow.
- 2026-07-29 12:24: dist/win, dist/mac/arm64, dist/mac/x64 republished and dist/win smoke test passed.
- 2026-07-29 12:32: fixed macOS white-text-on-white-background issue by forcing Light theme and explicit control foreground/background styles.
- 2026-07-29 12:32: unit tests passed: 45/45; dist/win, dist/mac/arm64, dist/mac/x64 republished; dist/win smoke test passed.
- 2026-07-29 12:40: packaged Windows DevExpress legacy build from old app output into dist/win-devexpress-legacy and smoke launched with Test DLDA.
- 2026-07-29 12:40: confirmed exact DevExpress XtraSpreadsheet + Word COM workflow is Windows-only; macOS keeps Avalonia/OpenXML equivalent workflow.
- 2026-07-29 13:45: redesigned Avalonia UI to follow old app layout more closely: Main top panel, data display group, Document spreadsheet-like editor with toolbar/formula bar/sheet tabs.
- 2026-07-29 13:45: build clean 0 warnings; unit tests 45/45; real-file verification 0 errors/0 warnings; dist/win, dist/mac/arm64, dist/mac/x64 republished; dist/win smoke test passed.
- 2026-07-29 13:54: copied old app icon into Ver2 assets and pointed app/window icon to `H2_icon_clean.ico`.
- 2026-07-29 13:54: added Mac Native Equivalent phase for single-file mac app, embedded free spreadsheet web UI, and Word Office.js add-in bridge.
- 2026-07-29 14:17: added embedded Luckysheet MIT spreadsheet UI, local HTTP/WebSocket bridge, Office.js Word add-in task pane, mac Word auto-open, and bridge save-back path.
- 2026-07-29 14:17: unit tests passed: 48/48.
- 2026-07-29 14:17: real-file verification against `D:\VSstudio\DataBMVN\Test` passed with 0 errors, 0 warnings.
- 2026-07-29 14:18: published mac single-file builds to `dist/mac-single/arm64/H2.Desktop` and `dist/mac-single/x64/H2.Desktop`; each arch folder contains exactly one runnable file.
- 2026-07-29 14:18: updated run instructions in `dist/README_RUN.md` and `dist/mac-single/README_MAC_RUN.md`.
- 2026-07-29 14:19: published current Ver2 Windows single-file exe to `dist/win-current/H2.Desktop.exe`; legacy DevExpress Windows build remains in `dist/win-devexpress-legacy`.
- 2026-07-29 14:29: fixed Windows `.doc` update File In Use dialog by updating from a temporary copy before SaveAs output; fixed OpenXML `.docx` read/update to copy with Word-compatible file sharing for macOS/Windows.
- 2026-07-29 14:33: unit tests passed: 50/50; real-file verification against `D:\VSstudio\DataBMVN\Test` passed with 0 errors, 0 warnings.
- 2026-07-29 14:30: republished fixed `dist/win`, `dist/win-fixed-onefile/H2.Desktop.exe`, `dist/mac-single/arm64/H2.Desktop`, and `dist/mac-single/x64/H2.Desktop`.
- 2026-07-29 14:41: changed Windows UI flow to old-app style linked Word documents: selecting a Word file opens/activates it and Update updates the open linked document.
- 2026-07-29 14:41: changed Main sheet selector from combo box to auto-generated sheet buttons; Document tab no longer has the duplicate outer sheet list.
- 2026-07-29 14:41: embedded spreadsheet bridge now loads/saves all workbook sheets inside Luckysheet, not only the active sheet.
- 2026-07-29 14:41: unit tests passed: 52/52; JS syntax checks passed; real-file verification against `D:\VSstudio\DataBMVN\Test` passed with 0 errors, 0 warnings.
- 2026-07-29 14:45: added WebView reload on workbook publish so Document core refreshes after selecting/loading DLDA or changing sheet buttons.
- 2026-07-29 14:45: unit tests passed: 52/52; republished `dist/win`, `dist/win-fixed-onefile/H2.Desktop.exe`, `dist/mac-single/arm64/H2.Desktop`, and `dist/mac-single/x64/H2.Desktop`.
- 2026-07-29 15:00: applied old-app linked Word update logic to both Windows and macOS. macOS now sends `updateMergeFields` through the Word Office.js add-in and updates the open document directly.
- 2026-07-29 15:00: added field/value alias export for mac bridge, Office.js direct MERGEFIELD formatting (`Rutgon`, `Upper`, date/number), and bridge command result round-trip.
- 2026-07-29 15:00: unit tests passed: 57/57; JS syntax checks passed; real-file verification against `D:\VSstudio\DataBMVN\Test` passed with 0 errors, 0 warnings.
- 2026-07-29 15:00: republished `dist/win`, `dist/win-fixed-onefile/H2.Desktop.exe`, `dist/mac/arm64/H2.Desktop`, `dist/mac/x64/H2.Desktop`, `dist/mac-single/arm64/H2.Desktop`, and `dist/mac-single/x64/H2.Desktop`.
- 2026-07-29 15:03: hardened macOS Office.js header/footer field scanning, updated mac run instructions, rechecked JS syntax, reran unit tests 57/57, and republished win/mac artifacts again.
- 2026-07-29 15:05: final real-file verification against `D:\VSstudio\DataBMVN\Test` passed with 0 errors, 0 warnings. Report: `artifacts/real-file-verification/20260729-150524/real-file-report.md`.
- 2026-07-29 16:00: mouse-tested `dist/win-fixed-onefile/H2.Desktop.exe` with `D:\VSstudio\DataBMVN\Test\Excel_Khe_hop.dlda`, `A3_HS Khao sat.doc`, and `A4_HSPA KTTCdoc.doc`: list Word opens/links current Word, sheet buttons change Main grid, `UpdateVerNew` updates linked Word without `File In Use`, Document sheet-bar switches to `DL`, and web `Luu`/`Reload` keeps the active sheet.
- 2026-07-29 16:00: fixed Document spreadsheet active-sheet save by preferring H2 sheet-bar active sheet over stale Luckysheet `status`.
- 2026-07-29 16:00: fixed real-file verifier to copy Word sources before COM verification and ignore Office lock files `~$...`.
- 2026-07-29 16:00: JS syntax check passed; unit tests passed: 57/57; verifier passed with 0 errors, 0 warnings. Report: `artifacts/real-file-verification/20260729-160022/real-file-report.md`.
- 2026-07-29 16:00: republished `dist/win`, `dist/win-fixed-onefile/H2.Desktop.exe`, `dist/mac/arm64/H2.Desktop`, and `dist/mac/x64/H2.Desktop`.
- 2026-07-29 16:48: restored old-app insertion formats, color selection, editable Word ComboBox, legacy-field migration, field-code toggle, exact linked-document targeting and reliable grid double-click insertion for Windows/macOS.
- 2026-07-29 16:48: added formula-aware OpenXML load/save and formula round-trip through the embedded spreadsheet; Document now autosaves when returning to Main.
- 2026-07-29 16:48: compacted controls and enabled Windows PerMonitorV2 DPI scaling; the same responsive Avalonia layout is used on macOS.
- 2026-07-29 16:48: JS syntax checks passed; unit tests passed: 59/59; real-file verification passed with 0 errors and 0 warnings. Workbook verification preserved 296 formulas. Report: `artifacts/real-file-verification/20260729-164853/real-file-report.md`.
- 2026-07-29 17:18: direct mouse test confirmed Main double-click inserts into the exact linked Word document, VIET HOA and red result color work, Show/Hide toggles field codes, Update completes without File In Use, UpdateVerNew migrates legacy names, and the editable Word ComboBox opens an autocompleted document.
- 2026-07-29 17:18: direct mouse test confirmed formula display in the Document formula bar, autosave on edit/Main transition, and persisted edits on the selected sheet.
- 2026-07-29 17:18: removed the duplicate custom Document sheet bar. The native spreadsheet sheet bar now shows all sheets, switches the live grid, tracks the active sheet and saves that sheet correctly.
- 2026-07-29 17:18: JS syntax checks and unit tests passed: 59/59; final Windows/macOS packages republished.
- 2026-07-29 17:24: post-GUI verification passed with 0 errors and 0 warnings: 296 formulas preserved; Word updates 116/116, 115/115 and 34/34. Report: `artifacts/gui-verification/20260729-1705/post-gui-report/real-file-report.md`.
- 2026-07-29 17:26: final `dist/win-fixed-onefile/H2.Desktop.exe` smoke-launched successfully; both macOS architecture folders contain exactly one runnable file.
