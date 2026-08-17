namespace H2.Core;

public sealed record MergeField(
    string Name,
    string? Format,
    string RawCode,
    string? Location = null);

public sealed record MergeFieldParseResult(
    bool IsMergeField,
    string? Name,
    string? Format,
    string RawCode)
{
    public static MergeFieldParseResult NotMergeField(string rawCode)
        => new(false, null, null, rawCode);

    public MergeField ToMergeField(string? location = null)
    {
        if (!IsMergeField || string.IsNullOrWhiteSpace(Name))
            throw new InvalidOperationException("Cannot create a merge field from non-merge field code.");

        return new MergeField(Name!, Format, RawCode, location);
    }
}

public sealed class FieldValueMap
{
    private static readonly IReadOnlyDictionary<string, string[]> FieldAliases =
        new Dictionary<string, string[]>(StringComparer.OrdinalIgnoreCase)
        {
            ["NhaThau_Ten"] = ["DVTC_Ten", "TVKS_Ten"]
        };

    private readonly Dictionary<string, IReadOnlyList<string>> _values;

    public FieldValueMap(IEnumerable<KeyValuePair<string, IReadOnlyList<string>>> values)
    {
        _values = new Dictionary<string, IReadOnlyList<string>>(StringComparer.OrdinalIgnoreCase);

        foreach (var item in values)
        {
            if (!string.IsNullOrWhiteSpace(item.Key))
                _values[item.Key.Trim()] = item.Value;
        }
    }

    public bool TryGetValues(string fieldName, out IReadOnlyList<string> values)
    {
        if (_values.TryGetValue(fieldName, out values!))
            return true;

        if (FieldAliases.TryGetValue(fieldName, out string[]? aliases))
        {
            foreach (string alias in aliases)
            {
                if (_values.TryGetValue(alias, out values!))
                    return true;
            }
        }

        values = [];
        return false;
    }

    public IReadOnlyDictionary<string, IReadOnlyList<string>> ToDictionaryIncludingAliases()
    {
        var result = new Dictionary<string, IReadOnlyList<string>>(_values, StringComparer.OrdinalIgnoreCase);

        foreach (KeyValuePair<string, string[]> aliasGroup in FieldAliases)
        {
            if (result.ContainsKey(aliasGroup.Key))
                continue;

            foreach (string alias in aliasGroup.Value)
            {
                if (result.TryGetValue(alias, out IReadOnlyList<string>? aliasValues))
                {
                    result[aliasGroup.Key] = aliasValues;
                    break;
                }
            }
        }

        return result;
    }
}

public sealed record FieldUpdateResult(
    MergeField Field,
    bool Updated,
    string? NewValue,
    string? Error);

public sealed record DocumentUpdateResult(
    int TotalFields,
    int UpdatedFields,
    IReadOnlyList<FieldUpdateResult> Results)
{
    public int FailedFields => Results.Count(x => !x.Updated);
}
