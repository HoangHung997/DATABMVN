namespace H2.AppServices;

public enum LaunchFileKind
{
    Unknown,
    Workbook,
    WordDocument
}

public static class LaunchFileClassifier
{
    public static LaunchFileKind Classify(string? path)
    {
        if (string.IsNullOrWhiteSpace(path))
            return LaunchFileKind.Unknown;

        string extension = Path.GetExtension(path).ToLowerInvariant();
        return extension switch
        {
            ".dlda" or ".xlsx" => LaunchFileKind.Workbook,
            ".doc" or ".docx" => LaunchFileKind.WordDocument,
            _ => LaunchFileKind.Unknown
        };
    }
}
