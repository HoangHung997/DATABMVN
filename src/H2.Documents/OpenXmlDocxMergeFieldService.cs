using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Wordprocessing;
using H2.Core;

namespace H2.Documents;

public sealed class OpenXmlDocxMergeFieldService : IDocxFieldReader, IDocxMergeUpdater
{
    public IReadOnlyList<DocumentMergeField> ReadFields(string filePath)
    {
        string? tempDirectory = null;
        string readPath = CreateTemporaryCopy(filePath, out tempDirectory);

        try
        {
            using WordprocessingDocument document = WordprocessingDocument.Open(readPath, false);
            MainDocumentPart mainPart = GetMainPart(document);

            var fields = new List<DocumentMergeField>();
            if (mainPart.Document != null)
                AddFieldsFromRoot(mainPart.Document, "body", fields);

            int headerIndex = 0;
            foreach (HeaderPart headerPart in mainPart.HeaderParts)
            {
                if (headerPart.Header != null)
                    AddFieldsFromRoot(headerPart.Header, $"header:{++headerIndex}", fields);
            }

            int footerIndex = 0;
            foreach (FooterPart footerPart in mainPart.FooterParts)
            {
                if (footerPart.Footer != null)
                    AddFieldsFromRoot(footerPart.Footer, $"footer:{++footerIndex}", fields);
            }

            return fields;
        }
        finally
        {
            TryDeleteDirectory(tempDirectory);
        }
    }

    public DocumentUpdateResult UpdateFields(string sourcePath, string destinationPath, FieldValueMap values)
    {
        if (!string.Equals(Path.GetFullPath(sourcePath), Path.GetFullPath(destinationPath), StringComparison.OrdinalIgnoreCase))
        {
            string? destinationDirectory = Path.GetDirectoryName(Path.GetFullPath(destinationPath));
            if (!string.IsNullOrWhiteSpace(destinationDirectory))
                Directory.CreateDirectory(destinationDirectory);

            CopyFileAllowingWordLock(sourcePath, destinationPath);
        }

        using WordprocessingDocument document = WordprocessingDocument.Open(destinationPath, true);
        MainDocumentPart mainPart = GetMainPart(document);
        var results = new List<FieldUpdateResult>();

        if (mainPart.Document != null)
            UpdateRoot(mainPart.Document, "body", values, results);

        int headerIndex = 0;
        foreach (HeaderPart headerPart in mainPart.HeaderParts)
        {
            if (headerPart.Header == null)
                continue;

            UpdateRoot(headerPart.Header, $"header:{++headerIndex}", values, results);
            headerPart.Header.Save();
        }

        int footerIndex = 0;
        foreach (FooterPart footerPart in mainPart.FooterParts)
        {
            if (footerPart.Footer == null)
                continue;

            UpdateRoot(footerPart.Footer, $"footer:{++footerIndex}", values, results);
            footerPart.Footer.Save();
        }

        mainPart.Document?.Save();

        return new DocumentUpdateResult(
            results.Count,
            results.Count(x => x.Updated),
            results);
    }

    private static string CreateTemporaryCopy(string sourcePath, out string tempDirectory)
    {
        string fullSourcePath = Path.GetFullPath(sourcePath);
        if (!File.Exists(fullSourcePath))
            throw new FileNotFoundException("Word document was not found.", fullSourcePath);

        tempDirectory = Path.Combine(Path.GetTempPath(), "H2.Docx", Guid.NewGuid().ToString("N"));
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

    private static MainDocumentPart GetMainPart(WordprocessingDocument document)
        => document.MainDocumentPart ?? throw new InvalidDataException("Main document part is missing.");

    private static void AddFieldsFromRoot(OpenXmlElement root, string location, List<DocumentMergeField> fields)
    {
        foreach (SimpleField simpleField in root.Descendants<SimpleField>())
        {
            var parsed = MergeFieldCodeParser.Parse(simpleField.Instruction?.Value);
            if (parsed.IsMergeField)
                fields.Add(new DocumentMergeField(parsed.ToMergeField(location), location));
        }

        foreach (string code in ReadComplexFieldCodes(root))
        {
            var parsed = MergeFieldCodeParser.Parse(code);
            if (parsed.IsMergeField)
                fields.Add(new DocumentMergeField(parsed.ToMergeField(location), location));
        }
    }

    private static IEnumerable<string> ReadComplexFieldCodes(OpenXmlElement root)
    {
        bool inField = false;
        bool inResult = false;
        var code = new List<string>();

        foreach (OpenXmlElement element in root.Descendants())
        {
            if (element is FieldChar fieldChar)
            {
                FieldCharValues? type = fieldChar.FieldCharType?.Value;
                if (type == FieldCharValues.Begin)
                {
                    inField = true;
                    inResult = false;
                    code.Clear();
                }
                else if (type == FieldCharValues.Separate && inField)
                {
                    inResult = true;
                }
                else if (type == FieldCharValues.End && inField)
                {
                    yield return string.Concat(code);
                    inField = false;
                    inResult = false;
                    code.Clear();
                }

                continue;
            }

            if (inField && !inResult && element is FieldCode fieldCode)
                code.Add(fieldCode.Text ?? string.Empty);
        }
    }

    private static void UpdateRoot(OpenXmlElement root, string location, FieldValueMap values, List<FieldUpdateResult> results)
    {
        foreach (SimpleField simpleField in root.Descendants<SimpleField>())
        {
            var parsed = MergeFieldCodeParser.Parse(simpleField.Instruction?.Value);
            if (!parsed.IsMergeField)
                continue;

            MergeField field = parsed.ToMergeField(location);
            UpdateFieldText(field, values, simpleField.Descendants<Text>().ToList(), results);
        }

        UpdateComplexFields(root, location, values, results);
    }

    private static void UpdateComplexFields(OpenXmlElement root, string location, FieldValueMap values, List<FieldUpdateResult> results)
    {
        bool inField = false;
        bool inResult = false;
        var code = new List<string>();
        var resultTexts = new List<Text>();

        foreach (OpenXmlElement element in root.Descendants().ToList())
        {
            if (element is FieldChar fieldChar)
            {
                FieldCharValues? type = fieldChar.FieldCharType?.Value;
                if (type == FieldCharValues.Begin)
                {
                    inField = true;
                    inResult = false;
                    code.Clear();
                    resultTexts.Clear();
                }
                else if (type == FieldCharValues.Separate && inField)
                {
                    inResult = true;
                }
                else if (type == FieldCharValues.End && inField)
                {
                    var parsed = MergeFieldCodeParser.Parse(string.Concat(code));
                    if (parsed.IsMergeField)
                    {
                        MergeField field = parsed.ToMergeField(location);
                        UpdateFieldText(field, values, resultTexts, results);
                    }

                    inField = false;
                    inResult = false;
                    code.Clear();
                    resultTexts.Clear();
                }

                continue;
            }

            if (!inField)
                continue;

            if (!inResult && element is FieldCode fieldCode)
                code.Add(fieldCode.Text ?? string.Empty);
            else if (inResult && element is Text text)
                resultTexts.Add(text);
        }
    }

    private static void UpdateFieldText(
        MergeField field,
        FieldValueMap values,
        IReadOnlyList<Text> resultTexts,
        List<FieldUpdateResult> results)
    {
        if (!values.TryGetValues(field.Name, out IReadOnlyList<string> fieldValues) || fieldValues.Count == 0)
        {
            results.Add(new FieldUpdateResult(field, false, null, "missing_value"));
            return;
        }

        string newValue = MergeFieldFormatter.Apply(fieldValues[0], field.Format, fieldValues);
        if (resultTexts.Count == 0)
        {
            results.Add(new FieldUpdateResult(field, false, null, "missing_result_text"));
            return;
        }

        resultTexts[0].Text = newValue;
        for (int i = 1; i < resultTexts.Count; i++)
            resultTexts[i].Text = string.Empty;

        results.Add(new FieldUpdateResult(field, true, newValue, null));
    }
}
