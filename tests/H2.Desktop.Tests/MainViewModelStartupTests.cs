using H2.Desktop.ViewModels;
using H2.Desktop.Services;
using H2.AppServices;
using H2.Core;
using H2.Documents;
using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Spreadsheet;
using Xunit;

namespace H2.Desktop.Tests;

public sealed class MainViewModelStartupTests
{
    [Fact]
    public async Task BuiltInCalculator_RecalculatesFormulaCacheWithoutLibreOffice()
    {
        string? previousRuntime = Environment.GetEnvironmentVariable(LibreOfficeKitRuntimeLocator.RuntimeEnvironmentVariable);
        string root = Path.Combine(Path.GetTempPath(), "h2-headless-tests-" + Guid.NewGuid().ToString("N"));
        Directory.CreateDirectory(root);
        try
        {
            Environment.SetEnvironmentVariable(LibreOfficeKitRuntimeLocator.RuntimeEnvironmentVariable, null);
            string workbookPath = Path.Combine(root, "headless.dlda");
            CreateWorkbook(workbookPath);
            var reader = new OpenXmlWorkbookReader();
            reader.ApplyCellEdits(
                workbookPath,
                [
                    new WorkbookCellEdit("TTC", "B2", "Native Grid"),
                    new WorkbookCellEdit("TTC", "C2", "=UPPER(B2)")
                ]);

            WorkbookRecalculationResult result = await new LibreOfficeHeadlessCalculator()
                .RecalculateAsync(workbookPath);
            WorkbookTableData table = reader.ReadTable(workbookPath, "TTC");

            Assert.True(result.Success, result.Message);
            Assert.Contains("built-in", result.Message, StringComparison.OrdinalIgnoreCase);
            Assert.Equal("UPPER(B2)", table.Formulas![1][2]);
            Assert.Equal("NATIVE GRID", table.Rows[0][2]);
        }
        finally
        {
            Environment.SetEnvironmentVariable(LibreOfficeKitRuntimeLocator.RuntimeEnvironmentVariable, previousRuntime);
            try { Directory.Delete(root, true); } catch { }
        }
    }

    [Fact]
    public async Task BuiltInCalculator_RecalculatesTheRealTestWorkbook()
    {
        string? repositoryRoot = FindRepositoryRoot();
        Assert.NotNull(repositoryRoot);
        string sourcePath = Path.Combine(
            Directory.GetParent(repositoryRoot!)!.FullName,
            "Test",
            "Excel_Thuan Thanh 6789.dlda");
        if (!File.Exists(sourcePath))
            return;

        string root = Path.Combine(Path.GetTempPath(), "h2-real-calculation-tests-" + Guid.NewGuid().ToString("N"));
        Directory.CreateDirectory(root);
        try
        {
            string workbookPath = Path.Combine(root, "real.dlda");
            File.Copy(sourcePath, workbookPath);
            var reader = new OpenXmlWorkbookReader();
            IReadOnlyList<string> expectedFormulaValues = ReadFormulaValues(reader.ReadTables(workbookPath));
            WorkbookRecalculationResult result = await new LibreOfficeHeadlessCalculator()
                .RecalculateAsync(workbookPath);
            IReadOnlyList<string> actualFormulaValues = ReadFormulaValues(reader.ReadTables(workbookPath));

            Assert.True(result.Success, result.Message);
            Assert.Contains("built-in", result.Message, StringComparison.OrdinalIgnoreCase);
            Assert.True(result.UpdatedFormulaCount >= 1_200, result.Message);
            Assert.Equal(expectedFormulaValues.Count, actualFormulaValues.Count);
            int mismatch = expectedFormulaValues.Zip(actualFormulaValues)
                .Select((pair, index) => (pair.First, pair.Second, index))
                .FirstOrDefault(item => !string.Equals(item.First, item.Second, StringComparison.Ordinal))
                .index;
            Assert.True(
                expectedFormulaValues.SequenceEqual(actualFormulaValues),
                $"Formula cache mismatch at {mismatch}: expected '{expectedFormulaValues[mismatch]}', actual '{actualFormulaValues[mismatch]}'.");

            reader.ApplyCellEdits(
                workbookPath,
                [new WorkbookCellEdit("TTC", "C3", "MANAGED_REAL_EDIT")]);
            WorkbookRecalculationResult editedResult = await new LibreOfficeHeadlessCalculator()
                .RecalculateAsync(workbookPath);
            WorkbookTableData hshc = reader.ReadTable(workbookPath, "HSHC");
            IReadOnlyList<string> projectRow = hshc.Rows.First(row => row.Count > 1 && row[0] == "TenDuAn");
            Assert.True(editedResult.Success, editedResult.Message);
            Assert.Equal("MANAGED_REAL_EDIT", projectRow[1]);
        }
        finally
        {
            try { Directory.Delete(root, true); } catch { }
        }
    }

    private static IReadOnlyList<string> ReadFormulaValues(IReadOnlyList<WorkbookTableData> tables)
    {
        var values = new List<string>();
        foreach (WorkbookTableData table in tables)
        {
            if (table.Formulas == null)
                continue;
            var rows = new List<IReadOnlyList<string>> { table.Headers };
            rows.AddRange(table.Rows);
            for (int rowIndex = 0; rowIndex < table.Formulas.Count; rowIndex++)
            {
                IReadOnlyList<string?> formulas = table.Formulas[rowIndex];
                IReadOnlyList<string> row = rowIndex < rows.Count ? rows[rowIndex] : [];
                for (int columnIndex = 0; columnIndex < formulas.Count; columnIndex++)
                {
                    if (!string.IsNullOrWhiteSpace(formulas[columnIndex]))
                    {
                        string value = columnIndex < row.Count ? row[columnIndex] : string.Empty;
                        values.Add($"{table.Name}!{ColumnName(columnIndex)}{rowIndex + 1}|{formulas[columnIndex]}|{value}");
                    }
                }
            }
        }
        return values;
    }

    private static string? FindRepositoryRoot()
    {
        DirectoryInfo? directory = new(AppContext.BaseDirectory);
        while (directory != null)
        {
            if (File.Exists(Path.Combine(directory.FullName, "H2.Ver2.slnx")))
                return directory.FullName;
            directory = directory.Parent;
        }

        return null;
    }

    [Fact]
    public void LoadStartupFiles_IgnoresUnsupportedArguments()
    {
        MainViewModel viewModel = new();

        viewModel.LoadStartupFiles(["--verbose"]);

        Assert.Equal("No supported startup file found.", viewModel.StatusMessage);
        Assert.Empty(viewModel.RecentFiles);
        Assert.Empty(viewModel.WorkbookPath);
        Assert.Empty(viewModel.WordPath);
    }

    [Fact]
    public void LoadStartupFiles_DoesNotAddMissingWorkbookToRecentFiles()
    {
        MainViewModel viewModel = new();
        string missingWorkbook = Path.Combine(Path.GetTempPath(), Guid.NewGuid() + ".dlda");

        viewModel.LoadStartupFiles([missingWorkbook]);

        Assert.StartsWith("Workbook error:", viewModel.StatusMessage);
        Assert.Empty(viewModel.RecentFiles);
        Assert.Empty(viewModel.WorkbookPath);
    }

    [Fact]
    public void LoadStartupFiles_DoesNotAddMissingWordDocumentToRecentFiles()
    {
        MainViewModel viewModel = new();
        string missingDocument = Path.Combine(Path.GetTempPath(), Guid.NewGuid() + ".docx");

        viewModel.LoadStartupFiles([missingDocument]);

        Assert.StartsWith("Word document error:", viewModel.StatusMessage);
        Assert.Empty(viewModel.RecentFiles);
        Assert.Empty(viewModel.WordPath);
    }

    [Fact]
    public void LoadWorkbook_ShowsEditableGridScansWordAndSavesEditedDlda()
    {
        string root = Path.Combine(Path.GetTempPath(), "h2-desktop-tests-" + Guid.NewGuid().ToString("N"));
        Directory.CreateDirectory(root);
        try
        {
            string workbookPath = Path.Combine(root, "data.dlda");
            string wordPath = Path.Combine(root, "template.docx");
            CreateWorkbook(workbookPath);
            File.WriteAllText(wordPath, string.Empty);

            MainViewModel viewModel = new(new PlatformServiceSet(
                new FakeWordIntegration(),
                new UnsupportedFileAssociationService(),
                new CommandOnlyHotkeyService(),
                new TraceAppLogger()));

            viewModel.LoadWorkbook(workbookPath);
            Assert.Equal(
                $"DLDA - data.dlda - LastEdit - {File.GetLastWriteTime(workbookPath):dd/MM/yyyy HH:mm}",
                viewModel.WindowTitle);
            viewModel.SpreadsheetRows[0].Cells[1].Value = "Edited Project";
            viewModel.SaveWorkbookCommand.Execute(null);

            WorkbookSheetData updated = new OpenXmlWorkbookReader().ReadSheet(workbookPath, "TTC");

            Assert.Equal(["template.docx"], viewModel.WordDocuments.Select(item => item.Name));
            Assert.Empty(viewModel.WordPath);
            Assert.Equal(["Field", "Value", "Short"], viewModel.SheetColumnHeaders);
            Assert.Equal(2, viewModel.SpreadsheetRows.Count);
            Assert.False(viewModel.IsWorkbookDirty);
            Assert.True(updated.FieldValues.TryGetValues("TenDuAn", out IReadOnlyList<string> values));
            Assert.Equal("Edited Project", values[0]);
            Assert.Equal(
                $"DLDA - data.dlda - LastEdit - {File.GetLastWriteTime(workbookPath):dd/MM/yyyy HH:mm}",
                viewModel.WindowTitle);
        }
        finally
        {
            try { Directory.Delete(root, true); } catch { }
        }
    }

    [Fact]
    public void LoadWordFolder_ListsSupportedDocumentsAndOpensFirstSelection()
    {
        string root = Path.Combine(Path.GetTempPath(), "h2-desktop-tests-" + Guid.NewGuid().ToString("N"));
        Directory.CreateDirectory(root);
        try
        {
            string firstWordPath = Path.Combine(root, "A-template.docx");
            File.WriteAllText(firstWordPath, string.Empty);
            File.WriteAllText(Path.Combine(root, "b-template.doc"), string.Empty);
            File.WriteAllText(Path.Combine(root, "ignore.txt"), string.Empty);
            File.WriteAllText(Path.Combine(root, "~$locked.docx"), string.Empty);

            var wordIntegration = new FakeLinkedWordIntegration();
            MainViewModel viewModel = new(new PlatformServiceSet(
                wordIntegration,
                new UnsupportedFileAssociationService(),
                new CommandOnlyHotkeyService(),
                new TraceAppLogger()));

            viewModel.LoadWordFolder(root);

            Assert.Equal(Path.GetFullPath(root), viewModel.WordFolderPath);
            Assert.Equal(["A-template.docx", "b-template.doc"], viewModel.WordDocuments.Select(item => item.Name));
            Assert.Equal(Path.GetFullPath(firstWordPath), viewModel.WordPath);
            Assert.Equal(Path.GetFullPath(firstWordPath), wordIntegration.OpenedPath);
        }
        finally
        {
            try { Directory.Delete(root, true); } catch { }
        }
    }

    [Fact]
    public void SelectAndActivateWordDocument_ActivatesChangedAndAlreadyLinkedDocument()
    {
        string root = Path.Combine(Path.GetTempPath(), "h2-desktop-tests-" + Guid.NewGuid().ToString("N"));
        Directory.CreateDirectory(root);
        try
        {
            string firstPath = Path.Combine(root, "A-template.docx");
            File.WriteAllText(firstPath, string.Empty);
            string secondPath = Path.Combine(root, "B-template.docx");
            File.WriteAllText(secondPath, string.Empty);
            var wordIntegration = new FakeLinkedWordIntegration();
            MainViewModel viewModel = new(new PlatformServiceSet(
                wordIntegration,
                new UnsupportedFileAssociationService(),
                new CommandOnlyHotkeyService(),
                new TraceAppLogger()));

            viewModel.LoadWordFolder(root);
            WordDocumentOption second = Assert.Single(
                viewModel.WordDocuments,
                item => item.Name == "B-template.docx");
            WordDocumentOption first = Assert.Single(
                viewModel.WordDocuments,
                item => item.Name == "A-template.docx");

            viewModel.SelectAndActivateWordDocument(second);
            viewModel.SelectAndActivateWordDocument(second);
            viewModel.SelectAndActivateWordDocument(first);

            Assert.Equal(Path.GetFullPath(firstPath), wordIntegration.OpenedPath);
            Assert.Equal(
                [Path.GetFullPath(firstPath), Path.GetFullPath(secondPath), Path.GetFullPath(secondPath), Path.GetFullPath(firstPath)],
                wordIntegration.OpenedPaths);
        }
        finally
        {
            try { Directory.Delete(root, true); } catch { }
        }
    }

    [Fact]
    public void LoadWorkbook_PopulatesWordListWithoutOpeningFirstDocument()
    {
        string root = Path.Combine(Path.GetTempPath(), "h2-desktop-tests-" + Guid.NewGuid().ToString("N"));
        Directory.CreateDirectory(root);
        try
        {
            string workbookPath = Path.Combine(root, "data.dlda");
            CreateWorkbook(workbookPath);
            File.WriteAllText(Path.Combine(root, "A-template.docx"), string.Empty);
            File.WriteAllText(Path.Combine(root, "B-template.docx"), string.Empty);
            var wordIntegration = new FakeLinkedWordIntegration();
            MainViewModel viewModel = new(new PlatformServiceSet(
                wordIntegration,
                new UnsupportedFileAssociationService(),
                new CommandOnlyHotkeyService(),
                new TraceAppLogger()));

            viewModel.LoadWorkbook(workbookPath);

            Assert.Equal(2, viewModel.WordDocuments.Count);
            Assert.Equal(0, wordIntegration.OpenCount);
            Assert.Equal(string.Empty, viewModel.WordPath);
        }
        finally
        {
            try { Directory.Delete(root, true); } catch { }
        }
    }

    [Fact]
    public void LoadWordFolder_EmptyFolderClearsPreviousWordLink()
    {
        string root = Path.Combine(Path.GetTempPath(), "h2-desktop-tests-" + Guid.NewGuid().ToString("N"));
        string sourceFolder = Path.Combine(root, "source");
        string emptyFolder = Path.Combine(root, "empty");
        Directory.CreateDirectory(sourceFolder);
        Directory.CreateDirectory(emptyFolder);
        try
        {
            string wordPath = Path.Combine(sourceFolder, "template.docx");
            File.WriteAllText(wordPath, string.Empty);
            var wordIntegration = new FakeLinkedWordIntegration();
            MainViewModel viewModel = new(new PlatformServiceSet(
                wordIntegration,
                new UnsupportedFileAssociationService(),
                new CommandOnlyHotkeyService(),
                new TraceAppLogger()));

            viewModel.LoadWordDocument(wordPath);
            viewModel.LoadWordFolder(emptyFolder);

            Assert.Equal(Path.GetFullPath(emptyFolder), viewModel.WordFolderPath);
            Assert.Empty(viewModel.WordDocuments);
            Assert.Null(viewModel.SelectedWordDocument);
            Assert.Empty(viewModel.WordPath);
        }
        finally
        {
            try { Directory.Delete(root, true); } catch { }
        }
    }

    [Fact]
    public void InsertMergeFieldFromCell_UsesSelectedColumnLikeOldMainGrid()
    {
        string root = Path.Combine(Path.GetTempPath(), "h2-desktop-tests-" + Guid.NewGuid().ToString("N"));
        Directory.CreateDirectory(root);
        try
        {
            string workbookPath = Path.Combine(root, "data.dlda");
            CreateWorkbook(workbookPath);
            var wordIntegration = new FakeWordIntegration();
            MainViewModel viewModel = new(new PlatformServiceSet(
                wordIntegration,
                new UnsupportedFileAssociationService(),
                new CommandOnlyHotkeyService(),
                new TraceAppLogger()));

            viewModel.LoadWorkbook(workbookPath);
            viewModel.InsertMergeFieldFromCell(viewModel.SpreadsheetRows[0], 2);

            Assert.Equal("TenDuAn \\@ \"RUTGON0\"", wordIntegration.InsertedFieldCode);
            Assert.Equal("H2", wordIntegration.InsertedDisplayText);
            Assert.Equal("#000000", wordIntegration.InsertedResultColor);
        }
        finally
        {
            try { Directory.Delete(root, true); } catch { }
        }
    }

    [Fact]
    public void InsertMergeFieldFromCell_CombinesShortColumnAndExplicitCellFormat()
    {
        string root = Path.Combine(Path.GetTempPath(), "h2-desktop-tests-" + Guid.NewGuid().ToString("N"));
        Directory.CreateDirectory(root);
        try
        {
            string workbookPath = Path.Combine(root, "data.dlda");
            CreateWorkbook(workbookPath);
            var wordIntegration = new FakeWordIntegration();
            MainViewModel viewModel = new(new PlatformServiceSet(
                wordIntegration,
                new UnsupportedFileAssociationService(),
                new CommandOnlyHotkeyService(),
                new TraceAppLogger()));

            viewModel.LoadWorkbook(workbookPath);
            viewModel.SelectedFieldColor = viewModel.FieldColors.Single(item => item.Hex == "#C00000");
            viewModel.InsertMergeFieldFromCell(viewModel.SpreadsheetRows[0], 2, "Upper");

            Assert.Equal("TenDuAn \\@ \"RUTGON0,UPPER\"", wordIntegration.InsertedFieldCode);
            Assert.Equal("H2", wordIntegration.InsertedDisplayText);
            Assert.Equal("#C00000", wordIntegration.InsertedResultColor);
        }
        finally
        {
            try { Directory.Delete(root, true); } catch { }
        }
    }

    [Fact]
    public void InsertMergeFieldFromCell_ContentColumnUsesDefaultFieldWithoutRutgon()
    {
        string root = Path.Combine(Path.GetTempPath(), "h2-desktop-tests-" + Guid.NewGuid().ToString("N"));
        Directory.CreateDirectory(root);
        try
        {
            string workbookPath = Path.Combine(root, "data.dlda");
            CreateWorkbook(workbookPath);
            var wordIntegration = new FakeWordIntegration();
            MainViewModel viewModel = new(new PlatformServiceSet(
                wordIntegration,
                new UnsupportedFileAssociationService(),
                new CommandOnlyHotkeyService(),
                new TraceAppLogger()));

            viewModel.LoadWorkbook(workbookPath);
            viewModel.InsertMergeFieldFromCell(viewModel.SpreadsheetRows[0], 1);

            Assert.Equal("TenDuAn", wordIntegration.InsertedFieldCode);
            Assert.Equal("Project H2", wordIntegration.InsertedDisplayText);
        }
        finally
        {
            try { Directory.Delete(root, true); } catch { }
        }
    }

    [Fact]
    public async Task UpdateDocument_WhenOutputEqualsSource_UsesUpdatedCopyPath()
    {
        string root = Path.Combine(Path.GetTempPath(), "h2-desktop-tests-" + Guid.NewGuid().ToString("N"));
        Directory.CreateDirectory(root);
        try
        {
            string workbookPath = Path.Combine(root, "data.dlda");
            string wordPath = Path.Combine(root, "template.docx");
            CreateWorkbook(workbookPath);
            File.WriteAllText(wordPath, string.Empty);

            var wordIntegration = new FakeWordIntegration();
            MainViewModel viewModel = new(new PlatformServiceSet(
                wordIntegration,
                new UnsupportedFileAssociationService(),
                new CommandOnlyHotkeyService(),
                new TraceAppLogger()));

            viewModel.LoadWorkbook(workbookPath);
            viewModel.LoadWordDocument(wordPath);
            viewModel.SetOutputPath(wordPath);
            await viewModel.UpdateDocumentCommand.ExecuteAsync(null);

            Assert.Equal(Path.Combine(root, "template_updated.docx"), wordIntegration.LastDestinationPath);
            Assert.Equal(wordIntegration.LastDestinationPath, viewModel.OutputPath);
        }
        finally
        {
            try { Directory.Delete(root, true); } catch { }
        }
    }

    [Fact]
    public async Task UpdateDocument_WithLinkedWord_UpdatesOpenLinkedDocument()
    {
        string root = Path.Combine(Path.GetTempPath(), "h2-desktop-tests-" + Guid.NewGuid().ToString("N"));
        Directory.CreateDirectory(root);
        try
        {
            string workbookPath = Path.Combine(root, "data.dlda");
            string wordPath = Path.Combine(root, "template.docx");
            CreateWorkbook(workbookPath);
            File.WriteAllText(wordPath, string.Empty);

            var wordIntegration = new FakeLinkedWordIntegration();
            MainViewModel viewModel = new(new PlatformServiceSet(
                wordIntegration,
                new UnsupportedFileAssociationService(),
                new CommandOnlyHotkeyService(),
                new TraceAppLogger()));

            viewModel.LoadWorkbook(workbookPath);
            viewModel.LoadWordDocument(wordPath);
            await viewModel.UpdateDocumentCommand.ExecuteAsync(null);

            Assert.Equal(Path.GetFullPath(wordPath), wordIntegration.OpenedPath);
            Assert.Equal(Path.GetFullPath(wordPath), wordIntegration.UpdatedLinkedPath);
            Assert.Empty(viewModel.OutputPath);
            Assert.Contains("linked Word", viewModel.UpdateSummary);
            Assert.Equal(100, viewModel.UpdateProgress);
            Assert.False(viewModel.IsUpdating);
        }
        finally
        {
            try { Directory.Delete(root, true); } catch { }
        }
    }

    [Fact]
    public void SelectSheet_UsesGeneratedSheetButtonsAndPublishesAllSheetsToBridge()
    {
        string root = Path.Combine(Path.GetTempPath(), "h2-desktop-tests-" + Guid.NewGuid().ToString("N"));
        Directory.CreateDirectory(root);
        try
        {
            string workbookPath = Path.Combine(root, "data.dlda");
            CreateWorkbook(workbookPath, includeExtraSheet: true);
            var bridge = new FakeOfficeBridge();
            MainViewModel viewModel = new(new PlatformServiceSet(
                new FakeWordIntegration(),
                new UnsupportedFileAssociationService(),
                new CommandOnlyHotkeyService(),
                new TraceAppLogger())
            {
                OfficeBridge = bridge
            });

            viewModel.LoadWorkbook(workbookPath);
            int publishCountAfterLoad = bridge.PublishCount;
            string webUriAfterLoad = viewModel.SpreadsheetWebUri;
            viewModel.SelectSheet("DL");

            Assert.Equal(["TTC", "DL"], viewModel.SheetButtons.Select(button => button.Name));
            Assert.Equal(["TTC", "DL"], viewModel.DocumentSheetButtons.Select(button => button.Name));
            Assert.Equal("DL", viewModel.SelectedSheet);
            Assert.True(viewModel.SheetButtons.Single(button => button.Name == "DL").IsSelected);
            Assert.True(viewModel.DocumentSheetButtons.Single(button => button.Name == "TTC").IsSelected);
            Assert.NotNull(bridge.PublishedWorkbook?.Sheets);
            Assert.Equal(["TTC", "DL"], bridge.PublishedWorkbook!.Sheets!.Select(sheet => sheet.Name));
            Assert.Equal(publishCountAfterLoad, bridge.PublishCount);
            Assert.Equal(webUriAfterLoad, viewModel.SpreadsheetWebUri);
        }
        finally
        {
            try { Directory.Delete(root, true); } catch { }
        }
    }

    [Fact]
    public void SelectSheet_CachesDirtyGridAndSavesOnlyOnExplicitSave()
    {
        string root = Path.Combine(Path.GetTempPath(), "h2-desktop-tests-" + Guid.NewGuid().ToString("N"));
        Directory.CreateDirectory(root);
        try
        {
            string workbookPath = Path.Combine(root, "data.dlda");
            CreateWorkbook(workbookPath, includeExtraSheet: true);
            MainViewModel viewModel = new(new PlatformServiceSet(
                new FakeWordIntegration(),
                new UnsupportedFileAssociationService(),
                new CommandOnlyHotkeyService(),
                new TraceAppLogger()));

            viewModel.LoadWorkbook(workbookPath);
            viewModel.SpreadsheetRows[0].Cells[1].Value = "Edited TTC only";
            viewModel.SelectSheet("DL");

            var reader = new OpenXmlWorkbookReader();
            Assert.Equal("Project H2", reader.ReadTable(workbookPath, "TTC").Rows[0][1]);
            Assert.True(viewModel.IsWorkbookDirty);

            viewModel.SaveWorkbookCommand.Execute(null);

            Assert.Equal("Edited TTC only", reader.ReadTable(workbookPath, "TTC").Rows[0][1]);
            Assert.NotEqual("Edited TTC only", reader.ReadTable(workbookPath, "DL").Rows[0][1]);
        }
        finally
        {
            try { Directory.Delete(root, true); } catch { }
        }
    }

    [Fact]
    public void NativeGridFormulaStyleAndLayout_SurviveSheetSwitchUntilSingleSave()
    {
        string root = Path.Combine(Path.GetTempPath(), "h2-desktop-tests-" + Guid.NewGuid().ToString("N"));
        Directory.CreateDirectory(root);
        try
        {
            string workbookPath = Path.Combine(root, "data.dlda");
            CreateWorkbook(workbookPath, includeExtraSheet: true);
            MainViewModel viewModel = new(new PlatformServiceSet(
                new FakeWordIntegration(),
                new UnsupportedFileAssociationService(),
                new CommandOnlyHotkeyService(),
                new TraceAppLogger()));
            viewModel.LoadWorkbook(workbookPath);

            SpreadsheetCellViewModel formulaCell = viewModel.SpreadsheetRows[0].Cells[2];
            formulaCell.Input = "=UPPER(B2)";
            viewModel.ApplyNativeCellFormat(
                formulaCell,
                new WorkbookCellFormatEdit("", "", Bold: true, WrapText: true, FontColor: "#C00000"));
            viewModel.UpdateNativeColumnWidths([90, 260, 175]);
            viewModel.SelectSheet("DL");
            viewModel.SelectSheet("TTC");

            Assert.Equal("=UPPER(B2)", viewModel.SpreadsheetRows[0].Cells[2].Input);
            Assert.True(viewModel.SpreadsheetRows[0].Cells[2].Format.Bold);
            Assert.Equal("H2", new OpenXmlWorkbookReader().ReadTable(workbookPath, "TTC").Rows[0][2]);

            viewModel.SaveWorkbookCommand.Execute(null);
            WorkbookTableData saved = new OpenXmlWorkbookReader().ReadTable(workbookPath, "TTC");
            Assert.Equal("UPPER(B2)", saved.Formulas![1][2]);
            Assert.True(saved.CellFormats![1][2]!.Bold);
            Assert.True(saved.CellFormats[1][2]!.WrapText);
            Assert.Equal("#C00000", saved.CellFormats[1][2]!.FontColor);
            Assert.Equal(260, saved.ColumnWidths![1]!.Value, 1);
        }
        finally
        {
            try { Directory.Delete(root, true); } catch { }
        }
    }

    [Fact]
    public void NativeGrid_EditRecalculatesCrossSheetAndTransitiveFormulaCachesInPlace()
    {
        string root = Path.Combine(Path.GetTempPath(), "h2-desktop-tests-" + Guid.NewGuid().ToString("N"));
        Directory.CreateDirectory(root);
        try
        {
            string workbookPath = Path.Combine(root, "formula-dependencies.dlda");
            CreateWorkbook(workbookPath, includeExtraSheet: true);
            SetFormulaCache(
                workbookPath,
                "DL",
                "B2",
                "VLOOKUP(\"TenDuAn\",TTC!A2:C3,2,FALSE)",
                "Project H2");
            SetFormulaCache(workbookPath, "DL", "C2", "B2&\" / NEXT\"", "Project H2 / NEXT");
            SetFormulaCache(workbookPath, "DL", "D2", "TTC!B2", "Project H2");
            SetFormulaCache(workbookPath, "DL", "E2", "H2_UNSUPPORTED(TTC!B2)", "Legacy cache");

            MainViewModel viewModel = new(new PlatformServiceSet(
                new FakeWordIntegration(),
                new UnsupportedFileAssociationService(),
                new CommandOnlyHotkeyService(),
                new TraceAppLogger()));
            viewModel.LoadWorkbook(workbookPath);
            viewModel.SelectSheet("DL");
            SpreadsheetCellViewModel lookupCell = viewModel.SpreadsheetRows[0].Cells[1];
            SpreadsheetCellViewModel downstreamCell = viewModel.SpreadsheetRows[0].Cells[2];
            SpreadsheetCellViewModel directCell = viewModel.SpreadsheetRows[0].Cells[3];
            SpreadsheetCellViewModel unsupportedCell = viewModel.SpreadsheetRows[0].Cells[4];

            viewModel.SelectSheet("TTC");
            viewModel.SpreadsheetRows[0].Cells[1].Input = "Updated in RAM";

            Assert.Equal("Updated in RAM", lookupCell.Value);
            Assert.Equal("Updated in RAM / NEXT", downstreamCell.Value);
            Assert.Equal("Updated in RAM", directCell.Value);
            Assert.Equal("Legacy cache", unsupportedCell.Value);
            Assert.Equal("Project H2", new OpenXmlWorkbookReader().ReadTable(workbookPath, "TTC").Rows[0][1]);
            Assert.Equal("Project H2", new OpenXmlWorkbookReader().ReadTable(workbookPath, "DL").Rows[0][1]);

            viewModel.SpreadsheetRows[0].Cells[1].Input = "13,95";
            Assert.Equal("13.95", lookupCell.Value);
            Assert.Equal("13,95 / NEXT", downstreamCell.Value);
            Assert.Equal("13.95", directCell.Value);
            Assert.Equal("Legacy cache", unsupportedCell.Value);

            viewModel.SelectSheet("DL");
            Assert.Same(lookupCell, viewModel.SpreadsheetRows[0].Cells[1]);
            Assert.Same(downstreamCell, viewModel.SpreadsheetRows[0].Cells[2]);
            Assert.Same(directCell, viewModel.SpreadsheetRows[0].Cells[3]);
            Assert.Same(unsupportedCell, viewModel.SpreadsheetRows[0].Cells[4]);
            Assert.Equal("13.95", viewModel.SpreadsheetRows[0].Cells[1].Value);

            viewModel.SaveWorkbookCommand.Execute(null);

            WorkbookTableData saved = new OpenXmlWorkbookReader().ReadTable(workbookPath, "DL");
            Assert.Equal("VLOOKUP(\"TenDuAn\",TTC!A2:C3,2,FALSE)", saved.Formulas![1][1]);
            Assert.Equal("B2&\" / NEXT\"", saved.Formulas[1][2]);
            Assert.Equal("TTC!B2", saved.Formulas[1][3]);
            Assert.Equal("H2_UNSUPPORTED(TTC!B2)", saved.Formulas[1][4]);
            Assert.Equal("13.95", saved.Rows[0][1]);
            Assert.Equal("13,95 / NEXT", saved.Rows[0][2]);
            Assert.Equal("13.95", saved.Rows[0][3]);
            Assert.Equal("Legacy cache", saved.Rows[0][4]);
            Assert.False(viewModel.IsWorkbookDirty);
        }
        finally
        {
            try { Directory.Delete(root, true); } catch { }
        }
    }

    [Fact]
    public void NativeGrid_RealWorkbookRecalculatesTtcDependentsWithoutReloading()
    {
        string? repositoryRoot = FindRepositoryRoot();
        Assert.NotNull(repositoryRoot);
        string sourcePath = Environment.GetEnvironmentVariable("H2_REAL_FORMULA_WORKBOOK")
            ?? Path.Combine(
                Directory.GetParent(repositoryRoot!)!.FullName,
                "Test",
                "Excel_Thuan Thanh 6789.dlda");
        if (!File.Exists(sourcePath))
            return;

        string root = Path.Combine(Path.GetTempPath(), "h2-real-live-formula-tests-" + Guid.NewGuid().ToString("N"));
        Directory.CreateDirectory(root);
        try
        {
            string workbookPath = Path.Combine(root, "real-live-formulas.dlda");
            File.Copy(sourcePath, workbookPath);
            MainViewModel viewModel = new(new PlatformServiceSet(
                new FakeWordIntegration(),
                new UnsupportedFileAssociationService(),
                new CommandOnlyHotkeyService(),
                new TraceAppLogger()));
            viewModel.LoadWorkbook(workbookPath);
            Assert.True(
                viewModel.DocumentSpreadsheetSession is not null,
                $"Nera Document session was not created: {viewModel.SpreadsheetEditorStatus}");
            viewModel.SelectSheet("HSHC");
            SpreadsheetCellViewModel target = viewModel.SpreadsheetRows
                .First(row => row.Cells.Count > 1 && row.Cells[0].Value == "TenDuAn")
                .Cells[1];
            string originalTargetValue = target.Value;
            viewModel.SelectSheet("TTC");
            SpreadsheetCellViewModel source = viewModel.SpreadsheetRows[1].Cells[2];

            var firstEdit = System.Diagnostics.Stopwatch.StartNew();
            source.Input = "LIVE_FORMULA_FIRST";
            firstEdit.Stop();
            Assert.Equal("LIVE_FORMULA_FIRST", target.Value);

            var secondEdit = System.Diagnostics.Stopwatch.StartNew();
            source.Input = "LIVE_FORMULA_SECOND";
            secondEdit.Stop();
            Assert.Equal("LIVE_FORMULA_SECOND", target.Value);
            Assert.Equal(originalTargetValue, new OpenXmlWorkbookReader().ReadTable(workbookPath, "HSHC")
                .Rows.First(row => row.Count > 1 && row[0] == "TenDuAn")[1]);

            viewModel.SaveWorkbookCommand.Execute(null);
            WorkbookTableData saved = new OpenXmlWorkbookReader().ReadTable(workbookPath, "HSHC");
            Assert.Equal(
                "LIVE_FORMULA_SECOND",
                saved.Rows.First(row => row.Count > 1 && row[0] == "TenDuAn")[1]);
            Assert.Contains("VLOOKUP", saved.Formulas![2][1]!, StringComparison.OrdinalIgnoreCase);
            Assert.False(viewModel.IsWorkbookDirty);
            Console.WriteLine(
                $"Real workbook formula edit: first={firstEdit.Elapsed.TotalMilliseconds:N1} ms, " +
                $"second={secondEdit.Elapsed.TotalMilliseconds:N1} ms, " +
                $"working-set={System.Diagnostics.Process.GetCurrentProcess().WorkingSet64 / 1024d / 1024d:N1} MB");
        }
        finally
        {
            try { Directory.Delete(root, true); } catch { }
        }
    }

    [Fact]
    public void OfficeBridgeSaveRequest_SavesWorkbookWithoutReloadingFocusedGrid()
    {
        string root = Path.Combine(Path.GetTempPath(), "h2-desktop-tests-" + Guid.NewGuid().ToString("N"));
        Directory.CreateDirectory(root);
        try
        {
            string workbookPath = Path.Combine(root, "data.dlda");
            CreateWorkbook(workbookPath, includeExtraSheet: true);
            var bridge = new FakeOfficeBridge();
            MainViewModel viewModel = new(new PlatformServiceSet(
                new FakeWordIntegration(),
                new UnsupportedFileAssociationService(),
                new CommandOnlyHotkeyService(),
                new TraceAppLogger())
            {
                OfficeBridge = bridge
            });

            viewModel.LoadWorkbook(workbookPath);
            bridge.RequestSave(new BridgeWorkbookSnapshot(
                workbookPath,
                "TTC",
                ["Field", "Value", "Short"],
                [
                    ["TenDuAn", "Saved from web", "H2"],
                    ["Ngay", "2026-07-29", ""]
                ],
                Formulas:
                [
                    [null, null, null],
                    [null, null, "UPPER(B2)"],
                    [null, null, null]
                ]));

            WorkbookSheetData updated = new OpenXmlWorkbookReader().ReadSheet(workbookPath, "TTC");
            WorkbookTableData updatedTable = new OpenXmlWorkbookReader().ReadTable(workbookPath, "TTC");

            Assert.False(viewModel.IsWorkbookDirty);
            Assert.Equal("Project H2", viewModel.SpreadsheetRows[0].Cells[1].Value);
            Assert.True(updated.FieldValues.TryGetValues("TenDuAn", out IReadOnlyList<string> values));
            Assert.Equal("Saved from web", values[0]);
            Assert.Equal("UPPER(B2)", updatedTable.Formulas![1][2]);

            viewModel.SelectSheet("DL");
            viewModel.SelectSheet("TTC");
            Assert.Equal("Saved from web", viewModel.SpreadsheetRows[0].Cells[1].Value);
        }
        finally
        {
            try { Directory.Delete(root, true); } catch { }
        }
    }

    [Fact]
    public void DocumentTab_UsesTtcThenRestoresPreviousMainSheet()
    {
        string root = Path.Combine(Path.GetTempPath(), "h2-desktop-tests-" + Guid.NewGuid().ToString("N"));
        Directory.CreateDirectory(root);
        try
        {
            string workbookPath = Path.Combine(root, "data.dlda");
            CreateWorkbook(workbookPath, includeExtraSheet: true);
            MainViewModel viewModel = new(new PlatformServiceSet(
                new FakeWordIntegration(),
                new UnsupportedFileAssociationService(),
                new CommandOnlyHotkeyService(),
                new TraceAppLogger()));

            viewModel.LoadWorkbook(workbookPath);
            Assert.Equal("TTC", viewModel.PreferredDocumentSheet);
            Assert.Equal(["TTC", "DL"], viewModel.DocumentSheetButtons.Select(button => button.Name));
            viewModel.SetDocumentEditorActiveSheet("TTC");
            Assert.Equal("NeraSpreadSheet + OpenXML - TTC", viewModel.SpreadsheetEditorStatus);
            viewModel.SelectSheet("DL");
            viewModel.EnterDocumentTab();
            Assert.Equal("DL", viewModel.SelectedSheet);
            Assert.Equal("TTC", viewModel.DocumentSpreadsheetSession!.ActiveWorksheet.Name);

            viewModel.RememberDocumentSheet("DL");
            Assert.True(viewModel.DocumentSheetButtons.Single(button => button.Name == "DL").IsSelected);
            viewModel.SetDocumentEditorActiveSheet("DL");
            viewModel.RestoreMainSheetAfterDocument();
            Assert.Equal("DL", viewModel.SelectedSheet);
            Assert.Equal("Other sheet", viewModel.SpreadsheetRows[0].Cells[1].Value);

            viewModel.EnterDocumentTab();
            Assert.Equal("DL", viewModel.SelectedSheet);
            Assert.Equal("DL", viewModel.DocumentSpreadsheetSession!.ActiveWorksheet.Name);
        }
        finally
        {
            try { Directory.Delete(root, true); } catch { }
        }
    }

    [Fact]
    public async Task DocumentSession_IsReadyWithoutBuildingAnotherMainGrid()
    {
        string root = Path.Combine(Path.GetTempPath(), "h2-grid-cache-tests-" + Guid.NewGuid().ToString("N"));
        Directory.CreateDirectory(root);
        try
        {
            string workbookPath = Path.Combine(root, "data.dlda");
            CreateWorkbook(workbookPath, includeExtraSheet: true);
            MainViewModel viewModel = new();
            viewModel.LoadWorkbook(workbookPath);
            viewModel.SelectSheet("DL");
            var session = viewModel.DocumentSpreadsheetSession;
            SpreadsheetRowViewModel firstMainRow = viewModel.SpreadsheetRows[0];

            await viewModel.PrepareDocumentTabAsync();
            viewModel.EnterDocumentTab();
            viewModel.RestoreMainSheetAfterDocument();
            viewModel.EnterDocumentTab();

            Assert.Equal("DL", viewModel.SelectedSheet);
            Assert.Same(firstMainRow, viewModel.SpreadsheetRows[0]);
            Assert.Same(session, viewModel.DocumentSpreadsheetSession);
            Assert.Equal("TTC", viewModel.DocumentSpreadsheetSession!.ActiveWorksheet.Name);
        }
        finally
        {
            try { Directory.Delete(root, true); } catch { }
        }
    }

    [Fact]
    public async Task SharedRamSession_TabSwitchDoesNotWriteSourceAndAsyncSaveKeepsCellIdentity()
    {
        string root = Path.Combine(Path.GetTempPath(), "h2-shared-session-tests-" + Guid.NewGuid().ToString("N"));
        Directory.CreateDirectory(root);
        try
        {
            string workbookPath = Path.Combine(root, "data.dlda");
            CreateWorkbook(workbookPath, includeExtraSheet: true);
            byte[] sourceBefore = File.ReadAllBytes(workbookPath);
            MainViewModel viewModel = new(new PlatformServiceSet(
                new FakeWordIntegration(),
                new UnsupportedFileAssociationService(),
                new CommandOnlyHotkeyService(),
                new TraceAppLogger()));

            viewModel.LoadWorkbook(workbookPath);
            SpreadsheetRowViewModel mainRow = viewModel.SpreadsheetRows[0];
            SpreadsheetCellViewModel mainCell = mainRow.Cells[1];
            viewModel.EnterDocumentTab();
            SpreadsheetCellViewModel documentCell = viewModel.DocumentSpreadsheetRows[1].Cells[1];

            Assert.Same(mainCell, documentCell);
            documentCell.Input = "RAM shared edit";
            viewModel.RestoreMainSheetAfterDocument();

            Assert.Same(mainRow, viewModel.SpreadsheetRows[0]);
            Assert.Equal("RAM shared edit", viewModel.SpreadsheetRows[0].Cells[1].Value);
            Assert.Equal(sourceBefore, File.ReadAllBytes(workbookPath));
            Assert.True(viewModel.IsWorkbookDirty);
            Assert.True(viewModel.HasUnsavedSourceChanges);

            Assert.True(await viewModel.SaveWorkbookAsync());

            Assert.Same(mainRow, viewModel.SpreadsheetRows[0]);
            Assert.False(viewModel.IsWorkbookDirty);
            Assert.False(viewModel.HasUnsavedSourceChanges);
            Assert.Equal(
                "RAM shared edit",
                new OpenXmlWorkbookReader().ReadTable(workbookPath, "TTC").Rows[0][1]);
        }
        finally
        {
            try { Directory.Delete(root, true); } catch { }
        }
    }

    [Fact]
    public async Task NeraSessionEdit_SavePipelineWritesDldaWithoutReloading()
    {
        string root = Path.Combine(Path.GetTempPath(), "h2-nera-save-tests-" + Guid.NewGuid().ToString("N"));
        Directory.CreateDirectory(root);
        try
        {
            string workbookPath = Path.Combine(root, "data.dlda");
            CreateWorkbook(workbookPath, includeExtraSheet: true);
            MainViewModel viewModel = new(new PlatformServiceSet(
                new FakeWordIntegration(),
                new UnsupportedFileAssociationService(),
                new CommandOnlyHotkeyService(),
                new TraceAppLogger()));

            viewModel.LoadWorkbook(workbookPath);
            SpreadsheetRowViewModel originalRow = viewModel.SpreadsheetRows[0];
            var session = viewModel.DocumentSpreadsheetSession!;
            session.SetValue(new NeraSpreadSheet.Core.CellAddress(1, 1), "Saved through Nera");

            Assert.True(viewModel.IsWorkbookDirty);
            Assert.Equal("Saved through Nera", originalRow.Cells[1].Value);
            Assert.True(await viewModel.SaveWorkbookAsync());

            Assert.Same(originalRow, viewModel.SpreadsheetRows[0]);
            Assert.False(viewModel.IsWorkbookDirty);
            Assert.Equal(
                "Saved through Nera",
                new OpenXmlWorkbookReader().ReadTable(workbookPath, "TTC").Rows[0][1]);
        }
        finally
        {
            try { Directory.Delete(root, true); } catch { }
        }
    }

    [Fact]
    public void DocumentSaveOnSameMainSheet_UpdatesCellsWithoutRebuildingRows()
    {
        string root = Path.Combine(Path.GetTempPath(), "h2-desktop-tests-" + Guid.NewGuid().ToString("N"));
        Directory.CreateDirectory(root);
        try
        {
            string workbookPath = Path.Combine(root, "data.dlda");
            CreateWorkbook(workbookPath, includeExtraSheet: true);
            MainViewModel viewModel = new(new PlatformServiceSet(
                new FakeWordIntegration(),
                new UnsupportedFileAssociationService(),
                new CommandOnlyHotkeyService(),
                new TraceAppLogger()));

            viewModel.LoadWorkbook(workbookPath);
            SpreadsheetRowViewModel originalRow = viewModel.SpreadsheetRows[0];
            originalRow.Cells[1].Value = "Updated in place";
            viewModel.SaveWorkbookCommand.Execute(null);
            viewModel.EnterDocumentTab();
            viewModel.RestoreMainSheetAfterDocument();

            Assert.Same(originalRow, viewModel.SpreadsheetRows[0]);
            Assert.Equal("Updated in place", viewModel.SpreadsheetRows[0].Cells[1].Value);
            Assert.Equal(
                "Updated in place",
                new OpenXmlWorkbookReader().ReadTable(workbookPath, "TTC").Rows[0][1]);
        }
        finally
        {
            try { Directory.Delete(root, true); } catch { }
        }
    }

    [Fact]
    public async Task UpdateDocument_MarksMissingWordFieldsAndNavigatesSelectedField()
    {
        string root = Path.Combine(Path.GetTempPath(), "h2-desktop-tests-" + Guid.NewGuid().ToString("N"));
        Directory.CreateDirectory(root);
        try
        {
            string workbookPath = Path.Combine(root, "data.dlda");
            string wordPath = Path.Combine(root, "template.docx");
            CreateWorkbook(workbookPath);
            File.WriteAllText(wordPath, string.Empty);
            var wordIntegration = new FakeNavigableWordIntegration();
            MainViewModel viewModel = new(new PlatformServiceSet(
                wordIntegration,
                new UnsupportedFileAssociationService(),
                new CommandOnlyHotkeyService(),
                new TraceAppLogger()));

            viewModel.LoadWorkbook(workbookPath);
            viewModel.LoadWordDocument(wordPath);
            await viewModel.RefreshWordFieldsAsync();
            await viewModel.UpdateDocumentCommand.ExecuteAsync(null);

            Assert.True(viewModel.WordFields[0].HasUpdateError);
            Assert.Equal("#FECACA", viewModel.WordFields[0].ErrorBackground);
            Assert.False(viewModel.WordFields[1].HasUpdateError);

            await viewModel.NavigateToWordFieldAsync(viewModel.WordFields[1]);
            Assert.Equal(1, wordIntegration.NavigatedFieldIndex);
        }
        finally
        {
            try { Directory.Delete(root, true); } catch { }
        }
    }

    [Fact]
    public void NativeGrid_UsesExcelRowsCalculatesCommittedFormulaAndExpandsColumns()
    {
        string root = Path.Combine(Path.GetTempPath(), "h2-desktop-tests-" + Guid.NewGuid().ToString("N"));
        Directory.CreateDirectory(root);
        try
        {
            string workbookPath = Path.Combine(root, "native-grid.dlda");
            CreateWorkbook(workbookPath);
            using (SpreadsheetDocument document = SpreadsheetDocument.Open(workbookPath, true))
            {
                Worksheet worksheet = document.WorkbookPart!.WorksheetParts.Single().Worksheet!;
                var sheetViews = new SheetViews(new SheetView(
                    new Pane
                    {
                        State = PaneStateValues.Frozen,
                        HorizontalSplit = 1D,
                        TopLeftCell = "B1",
                        ActivePane = PaneValues.TopRight
                    })
                {
                    WorkbookViewId = 0U
                });
                worksheet.InsertBefore(sheetViews, worksheet.GetFirstChild<SheetData>());
                worksheet.Save();
            }
            MainViewModel viewModel = new(new PlatformServiceSet(
                new FakeWordIntegration(),
                new UnsupportedFileAssociationService(),
                new CommandOnlyHotkeyService(),
                new TraceAppLogger()));

            viewModel.LoadWorkbook(workbookPath);

            Assert.Equal(new WorkbookFreezePane(0, 1, "B1"), viewModel.GetActiveFreezePane());
            Assert.True(viewModel.IsFreezePaneActive);

            viewModel.SetFreezePaneEnabled(false, 0, 0);
            Assert.False(viewModel.IsFreezePaneActive);
            Assert.Null(viewModel.GetActiveFreezePane());
            viewModel.SaveWorkbookCommand.Execute(null);
            Assert.Null(new OpenXmlWorkbookReader().ReadTable(workbookPath, "TTC").FreezePane);

            viewModel.SetFreezePaneEnabled(true, 8, 4);
            Assert.True(viewModel.IsFreezePaneActive);
            Assert.Equal(new WorkbookFreezePane(0, 1, "B1"), viewModel.GetActiveFreezePane());
            viewModel.SaveWorkbookCommand.Execute(null);
            Assert.Equal(
                new WorkbookFreezePane(0, 1, "B1"),
                new OpenXmlWorkbookReader().ReadTable(workbookPath, "TTC").FreezePane);

            Assert.Equal(3, viewModel.DocumentSpreadsheetRows.Count);
            Assert.Equal("Field", viewModel.DocumentSpreadsheetRows[0].Cells[0].Value);
            Assert.Equal("TenDuAn", viewModel.DocumentSpreadsheetRows[1].Cells[0].Value);

            viewModel.SpreadsheetRows[0].Cells[1].Input = "2";
            viewModel.SpreadsheetRows[1].Cells[1].Input = "3";
            viewModel.SpreadsheetRows[0].Cells[2].Input = "=SUM(B2:B3)";

            Assert.Equal("5", viewModel.SpreadsheetRows[0].Cells[2].Value);
            Assert.Equal("=SUM(B2:B3)", viewModel.SpreadsheetRows[0].Cells[2].Input);

            viewModel.SaveWorkbookCommand.Execute(null);
            WorkbookTableData saved = new OpenXmlWorkbookReader().ReadTable(workbookPath, "TTC");
            Assert.Equal("SUM(B2:B3)", saved.Formulas![1][2]);
            Assert.Equal("5", saved.Rows[0][2]);

            Assert.True(viewModel.EnsureNativeColumnCount(5));
            Assert.Equal(5, viewModel.SheetColumnHeaders.Count);
            Assert.All(viewModel.DocumentSpreadsheetRows, row => Assert.Equal(5, row.Cells.Count));
            Assert.Equal("Column 5", viewModel.SheetColumnHeaders[4]);

            Assert.True(viewModel.EnsureNativeGridSize(5, 6));
            Assert.Equal(5, viewModel.DocumentSpreadsheetRows.Count);
            Assert.Equal(4, viewModel.SpreadsheetRows.Count);
            Assert.All(viewModel.DocumentSpreadsheetRows, row => Assert.Equal(6, row.Cells.Count));

            SpreadsheetCellViewModel pastedCell = viewModel.DocumentSpreadsheetRows[4].Cells[5];
            viewModel.BeginNativeBatchEdit();
            try
            {
                pastedCell.Input = "Pasted";
                viewModel.ApplyNativeCellFormatSnapshot(
                    pastedCell,
                    new WorkbookCellFormat(0, FontName: "Arial", FontColor: "#FF0000", Bold: true));
                viewModel.DocumentSpreadsheetRows[3].Cells[5].Input = "Batch";
            }
            finally
            {
                viewModel.EndNativeBatchEdit();
            }
            Assert.Equal("Pasted spreadsheet range", viewModel.StatusMessage);
            viewModel.SaveWorkbookCommand.Execute(null);

            saved = new OpenXmlWorkbookReader().ReadTable(workbookPath, "TTC");
            Assert.Equal("Pasted", saved.Rows[3][5]);
            Assert.Equal("Batch", saved.Rows[2][5]);
            Assert.True(saved.CellFormats![4][5]!.Bold);
            Assert.Equal("#FF0000", saved.CellFormats[4][5]!.FontColor);
            Assert.Equal(new WorkbookFreezePane(0, 1, "B1"), saved.FreezePane);
        }
        finally
        {
            try { Directory.Delete(root, true); } catch { }
        }
    }

    [Fact]
    public void NativeGrid_NewFreezePaneUsesTheSelectedCellAndPersistsOnSave()
    {
        string root = Path.Combine(Path.GetTempPath(), "h2-desktop-tests-" + Guid.NewGuid().ToString("N"));
        Directory.CreateDirectory(root);
        try
        {
            string workbookPath = Path.Combine(root, "freeze-new.dlda");
            CreateWorkbook(workbookPath);
            MainViewModel viewModel = new(new PlatformServiceSet(
                new FakeWordIntegration(),
                new UnsupportedFileAssociationService(),
                new CommandOnlyHotkeyService(),
                new TraceAppLogger()));
            viewModel.LoadWorkbook(workbookPath);

            WorkbookFreezePane? freezePane = viewModel.SetFreezePaneEnabled(true, 2, 2);

            Assert.Equal(new WorkbookFreezePane(2, 2, "C3"), freezePane);
            Assert.True(viewModel.IsWorkbookDirty);
            viewModel.SaveWorkbookCommand.Execute(null);
            Assert.Equal(
                new WorkbookFreezePane(2, 2, "C3"),
                new OpenXmlWorkbookReader().ReadTable(workbookPath, "TTC").FreezePane);
        }
        finally
        {
            try { Directory.Delete(root, true); } catch { }
        }
    }


    private static void CreateWorkbook(string path, bool includeExtraSheet = false)
    {
        using SpreadsheetDocument document = SpreadsheetDocument.Create(path, SpreadsheetDocumentType.Workbook);
        WorkbookPart workbookPart = document.AddWorkbookPart();
        workbookPart.Workbook = new Workbook();

        WorksheetPart worksheetPart = AddWorksheet(workbookPart,
            CreateRow(1, "Field", "Value", "Short"),
            CreateRow(2, "TenDuAn", "Project H2", "H2"),
            CreateRow(3, "Ngay", "2026-07-29", ""));

        Sheets sheets = workbookPart.Workbook.AppendChild(new Sheets());
        sheets.Append(new Sheet
        {
            Id = workbookPart.GetIdOfPart(worksheetPart),
            SheetId = 1,
            Name = "TTC"
        });

        if (includeExtraSheet)
        {
            WorksheetPart extraPart = AddWorksheet(workbookPart,
                CreateRow(1, "Field", "Value"),
                CreateRow(2, "Other", "Other sheet"));
            sheets.Append(new Sheet
            {
                Id = workbookPart.GetIdOfPart(extraPart),
                SheetId = 2,
                Name = "DL"
            });
        }

        workbookPart.Workbook.Save();
    }

    private static WorksheetPart AddWorksheet(WorkbookPart workbookPart, params Row[] rows)
    {
        WorksheetPart worksheetPart = workbookPart.AddNewPart<WorksheetPart>();
        worksheetPart.Worksheet = new Worksheet(new SheetData(rows));
        return worksheetPart;
    }

    private static void SetFormulaCache(
        string path,
        string sheetName,
        string cellReference,
        string formula,
        string value)
    {
        using SpreadsheetDocument document = SpreadsheetDocument.Open(path, true);
        WorkbookPart workbookPart = document.WorkbookPart!;
        Workbook workbook = workbookPart.Workbook
            ?? throw new InvalidDataException("Workbook is missing.");
        Sheet sheet = workbook.Sheets!.Elements<Sheet>()
            .Single(item => string.Equals(item.Name?.Value, sheetName, StringComparison.OrdinalIgnoreCase));
        WorksheetPart worksheetPart = (WorksheetPart)workbookPart.GetPartById(sheet.Id!);
        uint rowIndex = uint.Parse(new string(cellReference.SkipWhile(char.IsLetter).ToArray()));
        Row row = worksheetPart.Worksheet!.Descendants<Row>()
            .Single(item => item.RowIndex?.Value == rowIndex);
        Cell? cell = row.Elements<Cell>().FirstOrDefault(item =>
            string.Equals(item.CellReference?.Value, cellReference, StringComparison.OrdinalIgnoreCase));
        if (cell == null)
        {
            cell = new Cell { CellReference = cellReference };
            row.Append(cell);
        }

        cell.InlineString = null;
        cell.CellFormula = new CellFormula(formula);
        cell.DataType = CellValues.String;
        cell.CellValue = new CellValue(value);
        worksheetPart.Worksheet.Save();
    }

    private static Row CreateRow(uint rowIndex, params string[] values)
    {
        var row = new Row { RowIndex = rowIndex };
        for (int i = 0; i < values.Length; i++)
        {
            row.Append(new Cell
            {
                CellReference = $"{ColumnName(i)}{rowIndex}",
                DataType = CellValues.String,
                CellValue = new CellValue(values[i])
            });
        }

        return row;
    }

    private static string ColumnName(int zeroBasedIndex)
    {
        int dividend = zeroBasedIndex + 1;
        string name = string.Empty;

        while (dividend > 0)
        {
            int modulo = (dividend - 1) % 26;
            name = Convert.ToChar('A' + modulo) + name;
            dividend = (dividend - modulo) / 26;
        }

        return name;
    }

    private sealed class FakeWordIntegration : IWordDocumentIntegration, IWordFieldInserter
    {
        public string Name => "Fake";

        public bool SupportsLiveDocumentUpdates => false;

        public bool SupportsMergeFieldInsertion => true;

        public string? InsertedFieldCode { get; private set; }

        public string? InsertedDisplayText { get; private set; }

        public string? InsertedResultColor { get; private set; }

        public string? LastDestinationPath { get; private set; }

        public bool CanReadDocument(string path)
            => Path.GetExtension(path).Equals(".docx", StringComparison.OrdinalIgnoreCase);

        public IReadOnlyList<MergeField> ReadFields(string path)
            => [];

        public DocumentUpdateResult UpdateDocument(string sourcePath, string destinationPath, FieldValueMap values)
        {
            LastDestinationPath = destinationPath;
            return new(0, 0, []);
        }

        public void InsertMergeField(string fieldCode, string? displayText, string? resultColorHex = null)
        {
            InsertedFieldCode = fieldCode;
            InsertedDisplayText = displayText;
            InsertedResultColor = resultColorHex;
        }
    }

    private sealed class FakeLinkedWordIntegration : IWordDocumentIntegration, IWordFieldInserter, IWordDocumentLinker
    {
        public string Name => "Fake linked";

        public bool SupportsLiveDocumentUpdates => true;

        public bool SupportsMergeFieldInsertion => true;

        public bool SupportsLinkedDocuments => true;

        public string? OpenedPath { get; private set; }

        public int OpenCount { get; private set; }

        public List<string> OpenedPaths { get; } = [];

        public string? UpdatedLinkedPath { get; private set; }

        public bool CanReadDocument(string path)
            => Path.GetExtension(path).Equals(".docx", StringComparison.OrdinalIgnoreCase);

        public IReadOnlyList<MergeField> ReadFields(string path)
            => [];

        public DocumentUpdateResult UpdateDocument(string sourcePath, string destinationPath, FieldValueMap values)
            => throw new InvalidOperationException("UpdateDocument should not be used for linked Word.");

        public void InsertMergeField(string fieldCode, string? displayText, string? resultColorHex = null)
        {
        }

        public void OpenOrActivateDocument(string path)
        {
            OpenedPath = Path.GetFullPath(path);
            OpenCount++;
            OpenedPaths.Add(OpenedPath);
        }

        public DocumentUpdateResult UpdateLinkedDocument(string path, FieldValueMap values)
        {
            UpdatedLinkedPath = Path.GetFullPath(path);
            return new(2, 2, []);
        }
    }

    private sealed class FakeOfficeBridge : IOfficeBridgeService
    {
        public string Name => "Fake bridge";

        public bool IsRunning => true;

        public Uri? BaseUri => new("http://127.0.0.1:19000/");

        public Uri? SpreadsheetUri => new("http://127.0.0.1:19000/spreadsheet/index.html");

        public Uri? WordTaskPaneUri => new("http://127.0.0.1:19000/word/taskpane.html");

        public int ConnectedWordClients => 0;

        public string StatusDescription => "Fake bridge running.";

        public event EventHandler<BridgeWorkbookSaveRequestedEventArgs>? WorkbookSaveRequested;

        public BridgeWorkbookSnapshot? PublishedWorkbook { get; private set; }

        public int PublishCount { get; private set; }

        public void Start()
        {
        }

        public void PublishWorkbook(BridgeWorkbookSnapshot workbook)
        {
            PublishedWorkbook = workbook;
            PublishCount++;
        }

        public void PublishContext(BridgeAppContext context)
        {
        }

        public void OpenWordDocument(string path)
        {
        }

        public Task SendWordCommandAsync(BridgeWordCommand command, CancellationToken cancellationToken = default)
            => Task.CompletedTask;

        public Task<BridgeWordCommandResult> SendWordCommandForResultAsync(
            BridgeWordCommand command,
            CancellationToken cancellationToken = default)
            => Task.FromResult(new BridgeWordCommandResult(0, 0, []));

        public void RequestSave(BridgeWorkbookSnapshot workbook)
            => WorkbookSaveRequested?.Invoke(this, new BridgeWorkbookSaveRequestedEventArgs(workbook));

        public void Dispose()
        {
        }
    }

    private sealed class FakeNavigableWordIntegration : IWordDocumentIntegration, IWordDocumentLinker, IWordFieldEditor, IWordNavigation
    {
        public string Name => "Fake navigable";

        public bool SupportsLiveDocumentUpdates => true;

        public bool SupportsLinkedDocuments => true;

        public bool SupportsFieldEditing => true;

        public bool SupportsWordNavigation => true;

        public int? NavigatedFieldIndex { get; private set; }

        public bool CanReadDocument(string path) => true;

        public IReadOnlyList<MergeField> ReadFields(string path) => [];

        public DocumentUpdateResult UpdateDocument(string sourcePath, string destinationPath, FieldValueMap values)
            => throw new InvalidOperationException();

        public void OpenOrActivateDocument(string path)
        {
        }

        public DocumentUpdateResult UpdateLinkedDocument(string path, FieldValueMap values)
            => new(2, 1,
            [
                new FieldUpdateResult(new MergeField("TenDuAn", null, " MERGEFIELD TenDuAn "), false, null, "missing_value"),
                new FieldUpdateResult(new MergeField("Ngay", null, " MERGEFIELD Ngay "), true, "2026-07-29", null)
            ]);

        public IReadOnlyList<EditableWordField> ReadEditableFields(string path)
            =>
            [
                new EditableWordField(0, "TenDuAn", null, " MERGEFIELD TenDuAn ", "body", "old"),
                new EditableWordField(1, "Ngay", null, " MERGEFIELD Ngay ", "body", "old")
            ];

        public void UpdateField(string path, int index, string name, string? format)
        {
        }

        public WordFieldSelection? GetSelectedField(string path) => null;

        public IReadOnlyList<WordSectionInfo> ReadSections(string path)
            => [new WordSectionInfo(0, "Section 1"), new WordSectionInfo(1, "Section 2")];

        public void NavigateToSection(string path, int index)
        {
        }

        public void NavigateToField(string path, int index)
            => NavigatedFieldIndex = index;
    }
}
