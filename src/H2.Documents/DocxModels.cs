using H2.Core;

namespace H2.Documents;

public sealed record DocumentMergeField(MergeField Field, string Location);

public interface IDocxFieldReader
{
    IReadOnlyList<DocumentMergeField> ReadFields(string filePath);
}

public interface IDocxMergeUpdater
{
    DocumentUpdateResult UpdateFields(string sourcePath, string destinationPath, FieldValueMap values);
}
