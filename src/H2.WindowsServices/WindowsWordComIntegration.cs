using System.Diagnostics;
using System.Runtime.InteropServices;
using System.Text.RegularExpressions;
using ComTypes = System.Runtime.InteropServices.ComTypes;
using Microsoft.CSharp.RuntimeBinder;
using Microsoft.VisualBasic;
using H2.AppServices;
using H2.Core;

namespace H2.WindowsServices;

public sealed class WindowsWordComIntegration : ILiveWordIntegration, IWordDocumentIntegration, IWordFieldInserter, IProgressWordDocumentLinker, IWordFieldColorizer, IWordFieldMaintenance, IWordFieldEditor, IWordNavigation
{
    private const string WordApplicationProgId = "Word.Application";
    private const int WdFieldMergeField = 59;
    private const int RunningObjectTableSuccess = 0;
    private readonly IAppLogger _logger;
    private readonly object _linkedWordLock = new();
    private object? _linkedWordObject;
    private string? _linkedDocumentPath;

    public WindowsWordComIntegration()
        : this(NullAppLogger.Instance)
    {
    }

    public WindowsWordComIntegration(IAppLogger logger)
    {
        _logger = logger;
    }

    public string Name => "Windows Word COM";

    public bool SupportsLiveDocumentUpdates => true;

    public bool SupportsMergeFieldInsertion => OperatingSystem.IsWindows();

    public bool SupportsLinkedDocuments => OperatingSystem.IsWindows();

    public bool SupportsFieldColoring => OperatingSystem.IsWindows();

    public bool SupportsFieldMaintenance => OperatingSystem.IsWindows();

    public bool SupportsFieldEditing => OperatingSystem.IsWindows();

    public bool SupportsWordNavigation => OperatingSystem.IsWindows();

    public bool CanReadDocument(string path)
    {
        string extension = Path.GetExtension(path);
        return extension.Equals(".doc", StringComparison.OrdinalIgnoreCase) ||
               extension.Equals(".docx", StringComparison.OrdinalIgnoreCase);
    }

    public IReadOnlyList<MergeField> ReadFields(string path)
    {
        if (!OperatingSystem.IsWindows())
            throw new PlatformNotSupportedException("Microsoft Word COM automation is only available on Windows.");

        if (!CanReadDocument(path))
            throw new NotSupportedException("Windows Word COM integration supports .doc and .docx files.");

        string fullPath = Path.GetFullPath(path);
        if (!File.Exists(fullPath))
            throw new FileNotFoundException("Source Word document was not found.", fullPath);

        Type wordType = Type.GetTypeFromProgID(WordApplicationProgId)
            ?? throw new InvalidOperationException("Microsoft Word COM automation is not registered on this machine.");

        object? wordObject = null;
        object? documentObject = null;
        string? tempDirectory = null;

        try
        {
            wordObject = Activator.CreateInstance(wordType)
                ?? throw new InvalidOperationException("Could not start Microsoft Word through COM automation.");

            dynamic word = wordObject;
            word.Visible = false;
            word.DisplayAlerts = 0;

            string openPath = CreateTemporaryCopy(fullPath, out tempDirectory);
            dynamic document = word.Documents.Open(openPath, ReadOnly: true, Visible: false, AddToRecentFiles: false);
            documentObject = document;

            return ReadDocumentObject(document);
        }
        finally
        {
            CloseDocument(documentObject);
            QuitWord(wordObject);
            ReleaseComObject(documentObject);
            ReleaseComObject(wordObject);
            TryDeleteDirectory(tempDirectory);
        }
    }

    public DocumentUpdateResult UpdateDocument(string sourcePath, string destinationPath, FieldValueMap values)
    {
        if (!OperatingSystem.IsWindows())
            throw new PlatformNotSupportedException("Microsoft Word COM automation is only available on Windows.");

        if (string.IsNullOrWhiteSpace(sourcePath))
            throw new ArgumentException("Source document path is required.", nameof(sourcePath));

        if (string.IsNullOrWhiteSpace(destinationPath))
            throw new ArgumentException("Destination document path is required.", nameof(destinationPath));

        string fullSourcePath = Path.GetFullPath(sourcePath);
        string fullDestinationPath = Path.GetFullPath(destinationPath);

        if (!File.Exists(fullSourcePath))
            throw new FileNotFoundException("Source Word document was not found.", fullSourcePath);

        Type wordType = Type.GetTypeFromProgID(WordApplicationProgId)
            ?? throw new InvalidOperationException("Microsoft Word COM automation is not registered on this machine.");

        object? wordObject = null;
        object? documentObject = null;
        string? tempDirectory = null;
        bool closeDocument = false;
        bool quitWord = false;

        try
        {
            wordObject = Activator.CreateInstance(wordType)
                ?? throw new InvalidOperationException("Could not start Microsoft Word through COM automation.");

            quitWord = true;
            dynamic word = wordObject;
            word.Visible = false;
            word.DisplayAlerts = 0;

            bool updateSourceInPlace = PathsAreSame(fullSourcePath, fullDestinationPath);
            string openPath = updateSourceInPlace
                ? fullSourcePath
                : CreateTemporaryCopy(fullSourcePath, out tempDirectory);

            dynamic document = word.Documents.Open(
                openPath,
                ReadOnly: false,
                Visible: false,
                AddToRecentFiles: false,
                Revert: true);
            documentObject = document;
            closeDocument = true;

            DocumentUpdateResult result = UpdateDocumentObject(document, values);

            if (updateSourceInPlace)
                document.Save();
            else
            {
                string? destinationDirectory = Path.GetDirectoryName(fullDestinationPath);
                if (!string.IsNullOrWhiteSpace(destinationDirectory))
                    Directory.CreateDirectory(destinationDirectory);

                SaveAs(document, fullDestinationPath);
            }

            return result;
        }
        finally
        {
            if (closeDocument && documentObject != null)
                CloseDocument(documentObject);

            if (quitWord && wordObject != null)
                QuitWord(wordObject);

            ReleaseComObject(documentObject);
            ReleaseComObject(wordObject);
            TryDeleteDirectory(tempDirectory);
        }
    }

    public DocumentUpdateResult UpdateActiveDocument(FieldValueMap values)
    {
        if (!OperatingSystem.IsWindows())
            throw new PlatformNotSupportedException("Microsoft Word COM automation is only available on Windows.");

        object? wordObject = null;
        object? documentObject = null;

        try
        {
            wordObject = GetRunningWordApplication();
            dynamic word = wordObject;
            dynamic document = word.ActiveDocument;
            documentObject = document;

            DocumentUpdateResult result = UpdateDocumentObject(document, values);
            document.Save();
            return result;
        }
        finally
        {
            ReleaseComObject(documentObject);
            ReleaseComObject(wordObject);
        }
    }

    public void OpenOrActivateDocument(string path)
    {
        if (!OperatingSystem.IsWindows())
            throw new PlatformNotSupportedException("Microsoft Word COM automation is only available on Windows.");

        string fullPath = ResolveExistingDocumentPath(path);
        object? wordObject = null;
        object? documentObject = null;

        try
        {
            RunningWordDocument? openDocument = FindOpenDocumentInRunningWordApplications(fullPath);
            if (openDocument == null)
            {
                OpenDocumentThroughShell(fullPath);
                Thread.Sleep(1200);
                openDocument = FindOpenDocumentInRunningWordApplications(fullPath);
            }

            wordObject = openDocument?.Word ?? GetLinkedWordApplication(visible: true);
            dynamic word = wordObject;
            dynamic document = openDocument?.Document ??
                               GetOpenDocument(word, fullPath) ??
                               word.Documents.Open(fullPath, ReadOnly: false, Visible: true, AddToRecentFiles: false);
            documentObject = document;
            CacheLinkedWordApplication(wordObject);
            _linkedDocumentPath = fullPath;
            word.Visible = true;
            document.Activate();
            BringWordDocumentWindowToForeground(wordObject, documentObject);
        }
        finally
        {
            ReleaseComObject(documentObject);
        }
    }

    public DocumentUpdateResult UpdateLinkedDocument(string path, FieldValueMap values)
        => UpdateLinkedDocument(path, values, null);

    public DocumentUpdateResult UpdateLinkedDocument(
        string path,
        FieldValueMap values,
        IProgress<WordUpdateProgress>? progress)
    {
        if (!OperatingSystem.IsWindows())
            throw new PlatformNotSupportedException("Microsoft Word COM automation is only available on Windows.");

        string fullPath = ResolveExistingDocumentPath(path);
        object? wordObject = null;
        object? documentObject = null;
        object? selectionObject = null;
        object? previousDisplayAlerts = null;
        bool restoreDisplayAlerts = false;

        try
        {
            RunningWordDocument? openDocument = FindOpenDocumentInRunningWordApplications(fullPath);
            if (openDocument == null)
            {
                OpenDocumentThroughShell(fullPath);
                Thread.Sleep(1200);
                openDocument = FindOpenDocumentInRunningWordApplications(fullPath);
            }

            wordObject = openDocument?.Word ?? GetLinkedWordApplication(visible: true);
            dynamic word = wordObject;
            dynamic? document = openDocument?.Document ?? GetOpenDocument(word, fullPath);
            if (document == null)
            {
                (previousDisplayAlerts, restoreDisplayAlerts) = SetDisplayAlerts(wordObject, 0);
                document = word.Documents.Open(fullPath, ReadOnly: false, Visible: true, AddToRecentFiles: false);
            }

            documentObject = document;
            CacheLinkedWordApplication(wordObject);
            _linkedDocumentPath = fullPath;

            word.Visible = true;
            document.Activate();
            dynamic selection = word.Selection;
            selectionObject = selection;
            bool hasSelectedRange = Convert.ToInt32(selection.Start) != Convert.ToInt32(selection.End);
            DocumentUpdateResult result;
            if (hasSelectedRange)
            {
                var selectedResults = new List<FieldUpdateResult>();
                int totalFields = progress == null ? 0 : CountMergeFields(selection.Range.Fields);
                progress?.Report(new WordUpdateProgress(0, totalFields));
                UpdateRangeFields(selection.Range.Fields, "selection", values, selectedResults, progress, totalFields);
                result = new DocumentUpdateResult(
                    selectedResults.Count,
                    selectedResults.Count(item => item.Updated),
                    selectedResults);
            }
            else
            {
                result = UpdateDocumentObject(document, values, progress);
            }

            document.Save();
            return result;
        }
        finally
        {
            if (restoreDisplayAlerts && wordObject != null)
                RestoreDisplayAlerts(wordObject, previousDisplayAlerts);

            ReleaseComObject(selectionObject);
            ReleaseComObject(documentObject);
        }
    }

    public IReadOnlyList<EditableWordField> ReadEditableFields(string path)
    {
        string fullPath = ResolveExistingDocumentPath(path);
        object? documentObject = null;
        try
        {
            RunningWordDocument? openDocument = FindOpenDocumentInRunningWordApplications(fullPath);
            if (openDocument == null)
            {
                OpenOrActivateDocument(fullPath);
                openDocument = FindOpenDocumentInRunningWordApplications(fullPath);
            }

            if (openDocument == null)
                throw new InvalidOperationException("The linked Word document could not be found.");

            dynamic document = openDocument.Document;
            documentObject = document;
            _linkedDocumentPath = fullPath;
            CacheLinkedWordApplication(openDocument.Word);
            return ReadEditableDocumentObject(document);
        }
        finally
        {
            ReleaseComObject(documentObject);
        }
    }

    public void UpdateField(string path, int index, string name, string? format)
    {
        if (index < 0)
            throw new ArgumentOutOfRangeException(nameof(index));

        string fullPath = ResolveExistingDocumentPath(path);
        object? documentObject = null;
        try
        {
            RunningWordDocument? openDocument = FindOpenDocumentInRunningWordApplications(fullPath);
            if (openDocument == null)
            {
                OpenOrActivateDocument(fullPath);
                openDocument = FindOpenDocumentInRunningWordApplications(fullPath);
            }

            if (openDocument == null)
                throw new InvalidOperationException("The linked Word document could not be found.");

            dynamic document = openDocument.Document;
            documentObject = document;
            _linkedDocumentPath = fullPath;
            CacheLinkedWordApplication(openDocument.Word);

            int currentIndex = 0;
            bool updated = TryUpdateEditableStoryRanges(document, index, name, format, ref currentIndex);
            if (!updated && currentIndex == 0)
                updated = TryUpdateEditableRange(document.Fields, index, name, format, "body", ref currentIndex);
            if (!updated)
                throw new ArgumentOutOfRangeException(nameof(index), "The selected MERGEFIELD no longer exists.");

            document.Save();
        }
        finally
        {
            ReleaseComObject(documentObject);
        }
    }

    public WordFieldSelection? GetSelectedField(string path)
    {
        string fullPath = ResolveExistingDocumentPath(path);
        RunningWordDocument? openDocument = FindOpenDocumentInRunningWordApplications(fullPath);
        if (openDocument == null)
            return null;

        object? documentObject = null;
        object? selectionObject = null;
        object? selectionRangeObject = null;
        try
        {
            dynamic word = openDocument.Word;
            dynamic document = openDocument.Document;
            documentObject = document;
            dynamic selection = word.Selection;
            selectionObject = selection;
            string selectedDocumentPath = Convert.ToString(selection.Document.FullName) ?? string.Empty;
            if (!PathsAreSame(selectedDocumentPath, fullPath))
                return null;

            dynamic selectionRange = selection.Range;
            selectionRangeObject = selectionRange;

            int currentIndex = 0;
            WordFieldSelection? selected = FindSelectedEditableStoryRange(document, selectionRange, ref currentIndex);
            if (selected == null && currentIndex == 0)
                selected = FindSelectedEditableRange(document.Fields, "body", selectionRange, ref currentIndex);
            return selected;
        }
        finally
        {
            ReleaseComObject(selectionRangeObject);
            ReleaseComObject(selectionObject);
            ReleaseComObject(documentObject);
        }
    }

    public IReadOnlyList<WordSectionInfo> ReadSections(string path)
    {
        string fullPath = ResolveExistingDocumentPath(path);
        object? documentObject = null;
        try
        {
            RunningWordDocument? openDocument = FindOpenDocumentInRunningWordApplications(fullPath);
            if (openDocument == null)
            {
                OpenOrActivateDocument(fullPath);
                openDocument = FindOpenDocumentInRunningWordApplications(fullPath);
            }

            if (openDocument == null)
                throw new InvalidOperationException("The linked Word document could not be found.");

            dynamic document = openDocument.Document;
            documentObject = document;
            _linkedDocumentPath = fullPath;
            CacheLinkedWordApplication(openDocument.Word);

            int count = Convert.ToInt32(document.Sections.Count);
            return Enumerable.Range(0, count)
                .Select(index => new WordSectionInfo(index, $"Section {index + 1}"))
                .ToArray();
        }
        finally
        {
            ReleaseComObject(documentObject);
        }
    }

    public void NavigateToSection(string path, int index)
    {
        if (index < 0)
            throw new ArgumentOutOfRangeException(nameof(index));

        string fullPath = ResolveExistingDocumentPath(path);
        object? documentObject = null;
        object? sectionObject = null;
        object? rangeObject = null;
        try
        {
            RunningWordDocument? openDocument = FindOpenDocumentInRunningWordApplications(fullPath);
            if (openDocument == null)
            {
                OpenOrActivateDocument(fullPath);
                openDocument = FindOpenDocumentInRunningWordApplications(fullPath);
            }

            if (openDocument == null)
                throw new InvalidOperationException("The linked Word document could not be found.");

            dynamic word = openDocument.Word;
            dynamic document = openDocument.Document;
            documentObject = document;
            int count = Convert.ToInt32(document.Sections.Count);
            if (index >= count)
                throw new ArgumentOutOfRangeException(nameof(index), "The selected Word section no longer exists.");

            document.Activate();
            dynamic section = document.Sections.Item(index + 1);
            sectionObject = section;
            dynamic range = section.Range;
            rangeObject = range;
            range.Collapse(1);
            range.Select();
            word.ActiveWindow.ScrollIntoView(range, true);
        }
        finally
        {
            ReleaseComObject(rangeObject);
            ReleaseComObject(sectionObject);
            ReleaseComObject(documentObject);
        }
    }

    public void NavigateToField(string path, int index)
    {
        if (index < 0)
            throw new ArgumentOutOfRangeException(nameof(index));

        string fullPath = ResolveExistingDocumentPath(path);
        object? documentObject = null;
        try
        {
            RunningWordDocument? openDocument = FindOpenDocumentInRunningWordApplications(fullPath);
            if (openDocument == null)
            {
                OpenOrActivateDocument(fullPath);
                openDocument = FindOpenDocumentInRunningWordApplications(fullPath);
            }

            if (openDocument == null)
                throw new InvalidOperationException("The linked Word document could not be found.");

            dynamic word = openDocument.Word;
            dynamic document = openDocument.Document;
            documentObject = document;
            document.Activate();

            int currentIndex = 0;
            bool navigated = TryNavigateEditableStoryRanges(document, word, index, ref currentIndex);
            if (!navigated && currentIndex == 0)
                navigated = TryNavigateEditableRange(document.Fields, word, index, ref currentIndex);
            if (!navigated)
                throw new ArgumentOutOfRangeException(nameof(index), "The selected MERGEFIELD no longer exists.");
        }
        finally
        {
            ReleaseComObject(documentObject);
        }
    }

    public void InsertMergeField(string fieldCode, string? displayText, string? resultColorHex = null)
    {
        if (!OperatingSystem.IsWindows())
            throw new PlatformNotSupportedException("Microsoft Word COM automation is only available on Windows.");

        if (string.IsNullOrWhiteSpace(fieldCode))
            throw new ArgumentException("Merge field code is required.", nameof(fieldCode));

        object? wordObject = null;
        object? documentObject = null;
        object? selectionObject = null;
        object? fieldObject = null;

        try
        {
            RunningWordDocument? openDocument = !string.IsNullOrWhiteSpace(_linkedDocumentPath)
                ? FindOpenDocumentInRunningWordApplications(_linkedDocumentPath)
                : null;
            wordObject = openDocument?.Word ?? GetLinkedWordApplication(visible: true);
            dynamic word = wordObject;
            dynamic? document = openDocument?.Document;
            if (document == null && !string.IsNullOrWhiteSpace(_linkedDocumentPath))
                document = GetOpenDocument(word, _linkedDocumentPath);

            if (document != null)
            {
                documentObject = document;
                document.Activate();
            }

            dynamic selection = word.Selection;
            selectionObject = selection;

            dynamic field = selection.Fields.Add(selection.Range, WdFieldMergeField, fieldCode.Trim(), true);
            fieldObject = field;

            if (!string.IsNullOrEmpty(displayText))
                field.Result.Text = displayText;

            if (!string.IsNullOrWhiteSpace(resultColorHex))
                field.Result.Font.Color = ParseWordColor(resultColorHex);
        }
        finally
        {
            ReleaseComObject(fieldObject);
            ReleaseComObject(selectionObject);
            ReleaseComObject(documentObject);
        }
    }

    public void ApplyFieldColor(string path, string colorHex)
    {
        if (!OperatingSystem.IsWindows())
            throw new PlatformNotSupportedException("Microsoft Word COM automation is only available on Windows.");

        string fullPath = ResolveExistingDocumentPath(path);
        object? documentObject = null;
        try
        {
            RunningWordDocument? openDocument = FindOpenDocumentInRunningWordApplications(fullPath);
            if (openDocument == null)
            {
                OpenOrActivateDocument(fullPath);
                openDocument = FindOpenDocumentInRunningWordApplications(fullPath);
            }

            if (openDocument == null)
                throw new InvalidOperationException("The linked Word document could not be found.");

            dynamic document = openDocument.Document;
            documentObject = document;
            _linkedDocumentPath = fullPath;
            CacheLinkedWordApplication(openDocument.Word);
            document.Activate();
            ApplyFieldColorToDocument(document, ParseWordColor(colorHex));
            document.Save();
        }
        finally
        {
            ReleaseComObject(documentObject);
        }
    }

    public int MigrateLegacyFieldNames(string path, IReadOnlyList<FieldNameMapping> mappings)
    {
        string fullPath = ResolveExistingDocumentPath(path);
        object? documentObject = null;
        try
        {
            RunningWordDocument? openDocument = FindOpenDocumentInRunningWordApplications(fullPath);
            if (openDocument == null)
            {
                OpenOrActivateDocument(fullPath);
                openDocument = FindOpenDocumentInRunningWordApplications(fullPath);
            }

            if (openDocument == null)
                throw new InvalidOperationException("The linked Word document could not be found.");

            dynamic document = openDocument.Document;
            documentObject = document;
            _linkedDocumentPath = fullPath;
            CacheLinkedWordApplication(openDocument.Word);
            document.Activate();
            int changed = MigrateLegacyFieldsInDocument(document, mappings);
            if (changed > 0)
                document.Save();
            return changed;
        }
        finally
        {
            ReleaseComObject(documentObject);
        }
    }

    public void ToggleFieldCodes(string path)
    {
        string fullPath = ResolveExistingDocumentPath(path);
        object? documentObject = null;
        try
        {
            RunningWordDocument? openDocument = FindOpenDocumentInRunningWordApplications(fullPath);
            if (openDocument == null)
            {
                OpenOrActivateDocument(fullPath);
                openDocument = FindOpenDocumentInRunningWordApplications(fullPath);
            }

            if (openDocument == null)
                throw new InvalidOperationException("The linked Word document could not be found.");

            dynamic word = openDocument.Word;
            dynamic document = openDocument.Document;
            documentObject = document;
            _linkedDocumentPath = fullPath;
            CacheLinkedWordApplication(openDocument.Word);
            document.Activate();
            dynamic view = word.ActiveWindow.View;
            view.ShowFieldCodes = !Convert.ToBoolean(view.ShowFieldCodes);
        }
        finally
        {
            ReleaseComObject(documentObject);
        }
    }

    private DocumentUpdateResult UpdateDocumentObject(dynamic document, FieldValueMap values)
        => UpdateDocumentObject(document, values, null);

    private DocumentUpdateResult UpdateDocumentObject(
        dynamic document,
        FieldValueMap values,
        IProgress<WordUpdateProgress>? progress)
    {
        List<FieldUpdateResult> results = new();
        int totalFields = progress == null ? 0 : ReadDocumentObject(document).Count;
        progress?.Report(new WordUpdateProgress(0, totalFields));
        if (!UpdateStoryRanges(document, values, results, progress, totalFields))
            UpdateRangeFields(document.Fields, "body", values, results, progress, totalFields);

        return new DocumentUpdateResult(
            results.Count,
            results.Count(result => result.Updated),
            results);
    }

    private void ApplyFieldColorToDocument(dynamic document, int wordColor)
    {
        bool processedStoryRanges = false;
        try
        {
            foreach (dynamic storyRange in document.StoryRanges)
            {
                processedStoryRanges = true;
                dynamic? current = storyRange;
                while (current != null)
                {
                    ApplyColorToFields(current.Fields, wordColor);
                    current = current.NextStoryRange;
                }
            }
        }
        catch (Exception ex) when (ex is RuntimeBinderException or COMException)
        {
            _logger.Warning("Could not color all Word story ranges; falling back to document fields.");
        }

        if (!processedStoryRanges)
            ApplyColorToFields(document.Fields, wordColor);
    }

    private static void ApplyColorToFields(dynamic fields, int wordColor)
    {
        foreach (dynamic field in fields)
        {
            string rawCode = Convert.ToString(field.Code.Text) ?? string.Empty;
            if (MergeFieldCodeParser.Parse(rawCode).IsMergeField)
                field.Result.Font.Color = wordColor;
        }
    }

    private static int ParseWordColor(string colorHex)
    {
        string value = colorHex.Trim().TrimStart('#');
        if (value.Length != 6 ||
            !int.TryParse(value.Substring(0, 2), System.Globalization.NumberStyles.HexNumber, null, out int red) ||
            !int.TryParse(value.Substring(2, 2), System.Globalization.NumberStyles.HexNumber, null, out int green) ||
            !int.TryParse(value.Substring(4, 2), System.Globalization.NumberStyles.HexNumber, null, out int blue))
        {
            throw new ArgumentException("Field color must use #RRGGBB format.", nameof(colorHex));
        }

        return red | (green << 8) | (blue << 16);
    }

    private int MigrateLegacyFieldsInDocument(
        dynamic document,
        IReadOnlyList<FieldNameMapping> mappings)
    {
        int changed = 0;
        bool processedStoryRanges = false;
        try
        {
            foreach (dynamic storyRange in document.StoryRanges)
            {
                processedStoryRanges = true;
                dynamic? current = storyRange;
                while (current != null)
                {
                    changed += MigrateLegacyFields(current.Fields, mappings);
                    current = current.NextStoryRange;
                }
            }
        }
        catch (Exception ex) when (ex is RuntimeBinderException or COMException)
        {
            _logger.Warning("Could not migrate all Word story ranges; falling back to document fields.");
        }

        if (!processedStoryRanges)
            changed += MigrateLegacyFields(document.Fields, mappings);
        return changed;
    }

    private static int MigrateLegacyFields(
        dynamic fields,
        IReadOnlyList<FieldNameMapping> mappings)
    {
        Dictionary<string, string> replacements = mappings
            .Where(mapping => !string.IsNullOrWhiteSpace(mapping.OldField) &&
                              !string.IsNullOrWhiteSpace(mapping.NewField))
            .GroupBy(mapping => mapping.OldField.Trim(), StringComparer.OrdinalIgnoreCase)
            .ToDictionary(
                group => group.Key,
                group => group.First().NewField.Trim(),
                StringComparer.OrdinalIgnoreCase);
        int changed = 0;
        foreach (dynamic field in fields)
        {
            string rawCode = Convert.ToString(field.Code.Text) ?? string.Empty;
            MergeFieldParseResult parsed = MergeFieldCodeParser.Parse(rawCode);
            if (!parsed.IsMergeField ||
                string.IsNullOrWhiteSpace(parsed.Name) ||
                !replacements.TryGetValue(parsed.Name, out string? replacement) ||
                parsed.Name.Equals(replacement, StringComparison.Ordinal))
                continue;

            field.Code.Text = new Regex(
                    @"(\bMERGEFIELD\s+)(?:""[^""]+""|[^\s\\]+)",
                    RegexOptions.IgnoreCase)
                .Replace(rawCode, match => match.Groups[1].Value + QuoteFieldName(replacement), 1);
            changed++;
        }

        return changed;
    }

    private static string QuoteFieldName(string fieldName)
        => fieldName.Any(char.IsWhiteSpace)
            ? $"\"{fieldName.Replace("\"", "\"\"")}\""
            : fieldName;

    private IReadOnlyList<EditableWordField> ReadEditableDocumentObject(dynamic document)
    {
        var fields = new List<EditableWordField>();
        if (!ReadEditableStoryRanges(document, fields))
            ReadEditableRange(document.Fields, "body", fields);
        return fields;
    }

    private bool ReadEditableStoryRanges(dynamic document, List<EditableWordField> fields)
    {
        try
        {
            foreach (dynamic storyRange in document.StoryRanges)
            {
                dynamic? current = storyRange;
                while (current != null)
                {
                    ReadEditableRange(current.Fields, GetStoryLocation(current), fields);
                    current = current.NextStoryRange;
                }
            }

            return true;
        }
        catch (Exception ex) when (ex is RuntimeBinderException or COMException)
        {
            _logger.Warning("Could not enumerate editable fields in all Word story ranges.");
            return false;
        }
    }

    private static void ReadEditableRange(dynamic fields, string location, List<EditableWordField> results)
    {
        foreach (dynamic field in fields)
        {
            string rawCode = Convert.ToString(field.Code.Text) ?? string.Empty;
            MergeFieldParseResult parsed = MergeFieldCodeParser.Parse(rawCode);
            if (!parsed.IsMergeField || string.IsNullOrWhiteSpace(parsed.Name))
                continue;

            results.Add(new EditableWordField(
                results.Count,
                parsed.Name!,
                parsed.Format,
                rawCode,
                location,
                Convert.ToString(field.Result.Text)));
        }
    }

    private bool TryUpdateEditableStoryRanges(
        dynamic document,
        int targetIndex,
        string name,
        string? format,
        ref int currentIndex)
    {
        try
        {
            foreach (dynamic storyRange in document.StoryRanges)
            {
                dynamic? current = storyRange;
                while (current != null)
                {
                    if (TryUpdateEditableRange(
                            current.Fields,
                            targetIndex,
                            name,
                            format,
                            GetStoryLocation(current),
                            ref currentIndex))
                    {
                        return true;
                    }

                    current = current.NextStoryRange;
                }
            }
        }
        catch (Exception ex) when (ex is RuntimeBinderException or COMException)
        {
            _logger.Warning("Could not update an editable field in a Word story range.");
        }

        return false;
    }

    private static bool TryUpdateEditableRange(
        dynamic fields,
        int targetIndex,
        string name,
        string? format,
        string location,
        ref int currentIndex)
    {
        foreach (dynamic field in fields)
        {
            string rawCode = Convert.ToString(field.Code.Text) ?? string.Empty;
            MergeFieldParseResult parsed = MergeFieldCodeParser.Parse(rawCode);
            if (!parsed.IsMergeField)
                continue;

            int fieldIndex = currentIndex++;
            if (fieldIndex != targetIndex)
                continue;

            field.Code.Text = MergeFieldCodeEditor.Rewrite(rawCode, name, format);
            return true;
        }

        return false;
    }

    private WordFieldSelection? FindSelectedEditableStoryRange(
        dynamic document,
        dynamic selectionRange,
        ref int currentIndex)
    {
        try
        {
            foreach (dynamic storyRange in document.StoryRanges)
            {
                dynamic? current = storyRange;
                while (current != null)
                {
                    WordFieldSelection? selected = FindSelectedEditableRange(
                        current.Fields,
                        GetStoryLocation(current),
                        selectionRange,
                        ref currentIndex);
                    if (selected != null)
                        return selected;

                    current = current.NextStoryRange;
                }
            }
        }
        catch (Exception ex) when (ex is RuntimeBinderException or COMException)
        {
            _logger.Warning("Could not match the Word selection to a MERGEFIELD.");
        }

        return null;
    }

    private static WordFieldSelection? FindSelectedEditableRange(
        dynamic fields,
        string location,
        dynamic selectionRange,
        ref int currentIndex)
    {
        foreach (dynamic field in fields)
        {
            string rawCode = Convert.ToString(field.Code.Text) ?? string.Empty;
            MergeFieldParseResult parsed = MergeFieldCodeParser.Parse(rawCode);
            if (!parsed.IsMergeField || string.IsNullOrWhiteSpace(parsed.Name))
                continue;

            int fieldIndex = currentIndex++;
            if (!SelectionIntersectsField(selectionRange, field))
                continue;

            return new WordFieldSelection(
                fieldIndex,
                parsed.Name!,
                parsed.Format,
                location,
                Convert.ToString(field.Result.Text));
        }

        return null;
    }

    private static bool SelectionIntersectsField(dynamic selectionRange, dynamic field)
    {
        try
        {
            int selectionStory = Convert.ToInt32(selectionRange.StoryType);
            int fieldStory = Convert.ToInt32(field.Code.StoryType);
            if (selectionStory != fieldStory)
                return false;

            int selectionStart = Convert.ToInt32(selectionRange.Start);
            int selectionEnd = Convert.ToInt32(selectionRange.End);
            int fieldStart = Math.Min(Convert.ToInt32(field.Code.Start), Convert.ToInt32(field.Result.Start));
            int fieldEnd = Math.Max(Convert.ToInt32(field.Code.End), Convert.ToInt32(field.Result.End));
            return selectionStart == selectionEnd
                ? selectionStart >= fieldStart && selectionStart <= fieldEnd
                : selectionStart < fieldEnd && selectionEnd > fieldStart;
        }
        catch (Exception ex) when (ex is RuntimeBinderException or COMException)
        {
            return false;
        }
    }

    private bool TryNavigateEditableStoryRanges(
        dynamic document,
        dynamic word,
        int targetIndex,
        ref int currentIndex)
    {
        try
        {
            foreach (dynamic storyRange in document.StoryRanges)
            {
                dynamic? current = storyRange;
                while (current != null)
                {
                    if (TryNavigateEditableRange(current.Fields, word, targetIndex, ref currentIndex))
                        return true;

                    current = current.NextStoryRange;
                }
            }
        }
        catch (Exception ex) when (ex is RuntimeBinderException or COMException)
        {
            _logger.Warning("Could not navigate to a MERGEFIELD in a Word story range.");
        }

        return false;
    }

    private static bool TryNavigateEditableRange(
        dynamic fields,
        dynamic word,
        int targetIndex,
        ref int currentIndex)
    {
        foreach (dynamic field in fields)
        {
            string rawCode = Convert.ToString(field.Code.Text) ?? string.Empty;
            MergeFieldParseResult parsed = MergeFieldCodeParser.Parse(rawCode);
            if (!parsed.IsMergeField || string.IsNullOrWhiteSpace(parsed.Name))
                continue;

            int fieldIndex = currentIndex++;
            if (fieldIndex != targetIndex)
                continue;

            field.Result.Select();
            try
            {
                word.ActiveWindow.ScrollIntoView(field.Result, true);
            }
            catch (Exception ex) when (ex is RuntimeBinderException or COMException)
            {
                // Selecting the result already moves the Word caret on older Word versions.
            }

            return true;
        }

        return false;
    }

    private IReadOnlyList<MergeField> ReadDocumentObject(dynamic document)
    {
        var fields = new List<MergeField>();
        if (!ReadStoryRanges(document, fields))
            ReadRangeFields(document.Fields, "body", fields);

        return fields;
    }

    private object GetRunningWordApplication()
    {
        if (!OperatingSystem.IsWindows())
            throw new PlatformNotSupportedException("Microsoft Word COM automation is only available on Windows.");

        try
        {
            return Interaction.GetObject(null, WordApplicationProgId)
                ?? throw new InvalidOperationException("No running Microsoft Word instance was found.");
        }
        catch (Exception ex) when (ex is COMException or InvalidOperationException)
        {
            throw new InvalidOperationException("No running Microsoft Word instance was found.", ex);
        }
    }

    private object GetOrCreateWordApplication(bool visible)
    {
        if (!OperatingSystem.IsWindows())
            throw new PlatformNotSupportedException("Microsoft Word COM automation is only available on Windows.");

        try
        {
            object existing = Interaction.GetObject(null, WordApplicationProgId)
                ?? throw new InvalidOperationException("No running Microsoft Word instance was found.");
            dynamic word = existing;
            word.Visible = visible;
            return existing;
        }
        catch (Exception ex) when (ex is COMException or InvalidOperationException)
        {
            Type wordType = Type.GetTypeFromProgID(WordApplicationProgId)
                ?? throw new InvalidOperationException("Microsoft Word COM automation is not registered on this machine.");

            object created = Activator.CreateInstance(wordType)
                ?? throw new InvalidOperationException("Could not start Microsoft Word through COM automation.");
            dynamic word = created;
            word.Visible = visible;
            return created;
        }
    }

    private object GetLinkedWordApplication(bool visible)
    {
        lock (_linkedWordLock)
        {
            if (_linkedWordObject != null)
            {
                try
                {
                    dynamic linkedWord = _linkedWordObject;
                    linkedWord.Visible = visible;
                    _ = linkedWord.Documents.Count;
                    return _linkedWordObject;
                }
                catch (Exception ex) when (ex is RuntimeBinderException or COMException)
                {
                    _logger.Warning("Cached Word COM application was no longer available.");
                    _linkedWordObject = null;
                }
            }

            _linkedWordObject = GetOrCreateWordApplication(visible);
            return _linkedWordObject;
        }
    }

    private void CacheLinkedWordApplication(object wordObject)
    {
        lock (_linkedWordLock)
        {
            _linkedWordObject = wordObject;
        }
    }

    private (object? PreviousValue, bool ShouldRestore) SetDisplayAlerts(object wordObject, int value)
    {
        try
        {
            dynamic word = wordObject;
            object? previous = word.DisplayAlerts;
            word.DisplayAlerts = value;
            return (previous, true);
        }
        catch (Exception ex) when (ex is RuntimeBinderException or COMException)
        {
            _logger.Warning("Could not change Word DisplayAlerts through COM automation.");
            return (null, false);
        }
    }

    private void RestoreDisplayAlerts(object wordObject, object? previousValue)
    {
        try
        {
            dynamic word = wordObject;
            word.DisplayAlerts = previousValue ?? -1;
        }
        catch (Exception ex) when (ex is RuntimeBinderException or COMException)
        {
            _logger.Warning("Could not restore Word DisplayAlerts through COM automation.");
        }
    }

    private dynamic? GetOpenDocument(dynamic word, string fullPath)
    {
        try
        {
            foreach (dynamic document in word.Documents)
            {
                string documentPath = Convert.ToString(document.FullName) ?? string.Empty;
                if (PathsAreSame(documentPath, fullPath))
                    return document;
            }
        }
        catch (Exception ex) when (ex is RuntimeBinderException or COMException)
        {
            _logger.Warning("Could not enumerate open Word documents through COM automation.");
        }

        return null;
    }

    private RunningWordDocument? FindOpenDocumentInRunningWordApplications(string fullPath)
    {
        foreach (object wordObject in GetRunningWordApplications())
        {
            object? documentObject = null;
            try
            {
                dynamic word = wordObject;
                documentObject = GetOpenDocument(word, fullPath);
                if (documentObject != null)
                    return new RunningWordDocument(wordObject, documentObject);
            }
            catch (Exception ex) when (ex is RuntimeBinderException or COMException)
            {
                _logger.Warning("Could not inspect a running Word application through COM automation.");
            }

            ReleaseComObject(documentObject);
        }

        return null;
    }

    private IReadOnlyList<object> GetRunningWordApplications()
    {
        var applications = new List<object>();
        var seenHwnds = new HashSet<int>();

        if (GetRunningObjectTable(0, out ComTypes.IRunningObjectTable? table) != RunningObjectTableSuccess ||
            table == null)
        {
            return applications;
        }

        table.EnumRunning(out ComTypes.IEnumMoniker enumerator);
        var monikers = new ComTypes.IMoniker[1];

        while (enumerator.Next(1, monikers, IntPtr.Zero) == RunningObjectTableSuccess)
        {
            object? candidate = null;
            object? wordObject = null;
            try
            {
                table.GetObject(monikers[0], out candidate);
                wordObject = TryGetWordApplication(candidate);
                if (wordObject == null)
                    continue;

                int? hwnd = TryGetWordHwnd(wordObject);
                if (hwnd.HasValue && !seenHwnds.Add(hwnd.Value))
                {
                    wordObject = null;
                    continue;
                }

                applications.Add(wordObject);
                wordObject = null;
            }
            catch (Exception ex) when (ex is RuntimeBinderException or COMException)
            {
                _logger.Warning("Could not read a running COM object while searching for Word.");
            }
            finally
            {
                monikers[0] = null!;
            }
        }

        return applications;
    }

    private object? TryGetWordApplication(object candidate)
    {
        try
        {
            dynamic applicationCandidate = candidate;
            string name = Convert.ToString(applicationCandidate.Name) ?? string.Empty;
            if (IsMicrosoftWordName(name))
                return candidate;
        }
        catch (Exception ex) when (ex is RuntimeBinderException or COMException)
        {
        }

        try
        {
            dynamic documentCandidate = candidate;
            object applicationObject = documentCandidate.Application;
            dynamic application = applicationObject;
            string name = Convert.ToString(application.Name) ?? string.Empty;
            if (IsMicrosoftWordName(name))
                return applicationObject;
        }
        catch (Exception ex) when (ex is RuntimeBinderException or COMException)
        {
        }

        return null;
    }

    private static bool IsMicrosoftWordName(string name)
        => name.Contains("Word", StringComparison.OrdinalIgnoreCase);

    private int? TryGetWordHwnd(object wordObject)
    {
        try
        {
            dynamic word = wordObject;
            return Convert.ToInt32(word.Hwnd);
        }
        catch (Exception ex) when (ex is RuntimeBinderException or COMException or FormatException or InvalidCastException)
        {
            _logger.Warning("Could not read Word window handle through COM automation.");
            return null;
        }
    }

    private int? TryGetDocumentWindowHwnd(object documentObject)
    {
        object? windowObject = null;
        try
        {
            dynamic document = documentObject;
            windowObject = document.ActiveWindow;
            dynamic window = windowObject;
            window.Activate();
            return Convert.ToInt32(window.Hwnd);
        }
        catch (Exception ex) when (ex is RuntimeBinderException or COMException or FormatException or InvalidCastException)
        {
            _logger.Warning("Could not read the selected Word document window handle through COM automation.");
            return null;
        }
        finally
        {
            ReleaseComObject(windowObject);
        }
    }

    private void BringWordDocumentWindowToForeground(object wordObject, object documentObject)
    {
        int? hwnd = TryGetDocumentWindowHwnd(documentObject) ?? TryGetWordHwnd(wordObject);
        if (!hwnd.HasValue || hwnd.Value == 0)
            return;

        try
        {
            nint window = new(hwnd.Value);
            if (IsIconic(window))
                ShowWindowAsync(window, ShowWindowRestore);

            BringWindowToTop(window);
            if (!SetForegroundWindow(window))
                _logger.Warning("Word document was activated, but Windows did not grant foreground focus.");
        }
        catch (Exception ex) when (ex is COMException or InvalidOperationException)
        {
            _logger.Warning("Word document was activated, but its window could not be brought to the foreground.");
        }
    }

    private void OpenDocumentThroughShell(string fullPath)
    {
        try
        {
            Process.Start(new ProcessStartInfo(fullPath)
            {
                UseShellExecute = true
            });
        }
        catch (Exception ex)
        {
            _logger.Warning($"Could not open Word document through shell: {ex.Message}");
        }
    }

    private bool UpdateStoryRanges(
        dynamic document,
        FieldValueMap values,
        List<FieldUpdateResult> results,
        IProgress<WordUpdateProgress>? progress,
        int totalFields)
    {
        try
        {
            foreach (dynamic storyRange in document.StoryRanges)
                UpdateLinkedStoryRange(storyRange, values, results, progress, totalFields);

            return true;
        }
        catch (RuntimeBinderException)
        {
            // Some protected documents do not expose all story ranges through automation.
            _logger.Warning("Could not enumerate Word story ranges through COM automation.");
            return false;
        }
        catch (COMException)
        {
            // Word may reject a story range depending on document protection or compatibility mode.
            _logger.Warning("Word rejected story range enumeration through COM automation.");
            return false;
        }
    }

    private void UpdateLinkedStoryRange(
        dynamic storyRange,
        FieldValueMap values,
        List<FieldUpdateResult> results,
        IProgress<WordUpdateProgress>? progress,
        int totalFields)
    {
        dynamic? current = storyRange;

        while (current != null)
        {
            UpdateRangeFields(current.Fields, GetStoryLocation(current), values, results, progress, totalFields);

            try
            {
                current = current.NextStoryRange;
            }
            catch (RuntimeBinderException)
            {
                _logger.Warning("Could not advance to the next Word story range through COM automation.");
                current = null;
            }
            catch (COMException)
            {
                _logger.Warning("Word rejected the next story range request through COM automation.");
                current = null;
            }
        }
    }

    private static void UpdateRangeFields(
        dynamic fields,
        string location,
        FieldValueMap values,
        List<FieldUpdateResult> results,
        IProgress<WordUpdateProgress>? progress = null,
        int totalFields = 0)
    {
        foreach (dynamic field in fields)
        {
            string rawCode = Convert.ToString(field.Code.Text) ?? string.Empty;
            MergeFieldParseResult parse = MergeFieldCodeParser.Parse(rawCode);
            if (!parse.IsMergeField || string.IsNullOrWhiteSpace(parse.Name))
                continue;

            MergeField mergeField = parse.ToMergeField(location);
            if (!values.TryGetValues(mergeField.Name, out IReadOnlyList<string>? fieldValues) || fieldValues.Count == 0)
            {
                results.Add(new FieldUpdateResult(mergeField, false, null, "Missing data"));
                progress?.Report(new WordUpdateProgress(results.Count, totalFields));
                continue;
            }

            string newValue = MergeFieldFormatter.Apply(fieldValues[0], mergeField.Format, fieldValues);
            field.Result.Text = newValue;
            results.Add(new FieldUpdateResult(mergeField, true, newValue, null));
            progress?.Report(new WordUpdateProgress(results.Count, totalFields));
        }
    }

    private static int CountMergeFields(dynamic fields)
    {
        int count = 0;
        foreach (dynamic field in fields)
        {
            string rawCode = Convert.ToString(field.Code.Text) ?? string.Empty;
            if (MergeFieldCodeParser.Parse(rawCode).IsMergeField)
                count++;
        }

        return count;
    }

    private bool ReadStoryRanges(dynamic document, List<MergeField> fields)
    {
        try
        {
            foreach (dynamic storyRange in document.StoryRanges)
                ReadLinkedStoryRange(storyRange, fields);

            return true;
        }
        catch (RuntimeBinderException)
        {
            _logger.Warning("Could not enumerate Word story ranges through COM automation.");
            return false;
        }
        catch (COMException)
        {
            _logger.Warning("Word rejected story range enumeration through COM automation.");
            return false;
        }
    }

    private void ReadLinkedStoryRange(dynamic storyRange, List<MergeField> fields)
    {
        dynamic? current = storyRange;

        while (current != null)
        {
            ReadRangeFields(current.Fields, GetStoryLocation(current), fields);

            try
            {
                current = current.NextStoryRange;
            }
            catch (RuntimeBinderException)
            {
                _logger.Warning("Could not advance to the next Word story range through COM automation.");
                current = null;
            }
            catch (COMException)
            {
                _logger.Warning("Word rejected the next story range request through COM automation.");
                current = null;
            }
        }
    }

    private static void ReadRangeFields(dynamic fields, string location, List<MergeField> results)
    {
        foreach (dynamic field in fields)
        {
            string rawCode = Convert.ToString(field.Code.Text) ?? string.Empty;
            MergeFieldParseResult parse = MergeFieldCodeParser.Parse(rawCode);
            if (parse.IsMergeField)
                results.Add(parse.ToMergeField(location));
        }
    }

    private string GetStoryLocation(dynamic range)
    {
        try
        {
            object storyType = range.StoryType;
            return $"story:{storyType}";
        }
        catch (RuntimeBinderException)
        {
            _logger.Warning("Could not read Word story range type through COM automation.");
            return "story";
        }
        catch (COMException)
        {
            _logger.Warning("Word rejected story range type lookup through COM automation.");
            return "story";
        }
    }

    private static bool PathsAreSame(string left, string right)
    {
        try
        {
            return string.Equals(Path.GetFullPath(left), Path.GetFullPath(right), StringComparison.OrdinalIgnoreCase);
        }
        catch
        {
            return string.Equals(left, right, StringComparison.OrdinalIgnoreCase);
        }
    }

    private static string ResolveExistingDocumentPath(string path)
    {
        if (string.IsNullOrWhiteSpace(path))
            throw new ArgumentException("Word document path is required.", nameof(path));

        string fullPath = Path.GetFullPath(path);
        if (!File.Exists(fullPath))
            throw new FileNotFoundException("Source Word document was not found.", fullPath);

        return fullPath;
    }

    private static string CreateTemporaryCopy(string sourcePath, out string tempDirectory)
    {
        string fullSourcePath = Path.GetFullPath(sourcePath);
        if (!File.Exists(fullSourcePath))
            throw new FileNotFoundException("Source Word document was not found.", fullSourcePath);

        tempDirectory = Path.Combine(Path.GetTempPath(), "H2.WordCom", Guid.NewGuid().ToString("N"));
        Directory.CreateDirectory(tempDirectory);
        string tempPath = Path.Combine(tempDirectory, Path.GetFileName(fullSourcePath));
        CopyFileAllowingWordLock(fullSourcePath, tempPath);
        return tempPath;
    }

    private static void CopyFileAllowingWordLock(string sourcePath, string destinationPath)
    {
        using FileStream source = new(
            sourcePath,
            FileMode.Open,
            FileAccess.Read,
            FileShare.ReadWrite | FileShare.Delete);
        using FileStream destination = new(
            destinationPath,
            FileMode.Create,
            FileAccess.ReadWrite,
            FileShare.None);

        source.CopyTo(destination);
    }

    private static void TryDeleteDirectory(string? path)
    {
        if (string.IsNullOrWhiteSpace(path))
            return;

        try
        {
            Directory.Delete(path, true);
        }
        catch
        {
        }
    }

    private static void SaveAs(dynamic document, string destinationPath)
    {
        int? fileFormat = GetWordFileFormat(destinationPath);
        if (fileFormat.HasValue)
            document.SaveAs2(FileName: destinationPath, FileFormat: fileFormat.Value);
        else
            document.SaveAs2(FileName: destinationPath);
    }

    private static int? GetWordFileFormat(string destinationPath)
    {
        string extension = Path.GetExtension(destinationPath);
        if (extension.Equals(".docx", StringComparison.OrdinalIgnoreCase))
            return 16;

        if (extension.Equals(".docm", StringComparison.OrdinalIgnoreCase))
            return 13;

        if (extension.Equals(".doc", StringComparison.OrdinalIgnoreCase))
            return 0;

        return null;
    }

    private void CloseDocument(object? document)
    {
        if (document == null)
            return;

        try
        {
            dynamic typedDocument = document;
            typedDocument.Close(SaveChanges: false);
        }
        catch (RuntimeBinderException)
        {
            _logger.Warning("Could not close Word document through COM automation.");
        }
        catch (COMException)
        {
            _logger.Warning("Word rejected document close through COM automation.");
        }
    }

    private void QuitWord(object? word)
    {
        if (word == null)
            return;

        try
        {
            dynamic typedWord = word;
            typedWord.Quit(SaveChanges: false);
        }
        catch (RuntimeBinderException)
        {
            _logger.Warning("Could not quit Word through COM automation.");
        }
        catch (COMException)
        {
            _logger.Warning("Word rejected application quit through COM automation.");
        }
    }

    private void ReleaseComObject(object? instance)
    {
        if (!OperatingSystem.IsWindows() || instance == null || !Marshal.IsComObject(instance))
            return;

        try
        {
            Marshal.FinalReleaseComObject(instance);
        }
        catch (COMException)
        {
            _logger.Warning("Could not release Word COM object.");
        }
    }

    [DllImport("ole32.dll")]
    private static extern int GetRunningObjectTable(
        int reserved,
        out ComTypes.IRunningObjectTable? runningObjectTable);

    private const int ShowWindowRestore = 9;

    [DllImport("user32.dll")]
    [return: MarshalAs(UnmanagedType.Bool)]
    private static extern bool ShowWindowAsync(nint window, int command);

    [DllImport("user32.dll")]
    [return: MarshalAs(UnmanagedType.Bool)]
    private static extern bool IsIconic(nint window);

    [DllImport("user32.dll")]
    [return: MarshalAs(UnmanagedType.Bool)]
    private static extern bool BringWindowToTop(nint window);

    [DllImport("user32.dll")]
    [return: MarshalAs(UnmanagedType.Bool)]
    private static extern bool SetForegroundWindow(nint window);

    private sealed record RunningWordDocument(object Word, object Document);
}
