using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Text.Json;
using H2.AppServices;

namespace H2.Desktop.Services;

public sealed class FieldMappingStore
{
    private const int CurrentVersion = 1;
    private static readonly JsonSerializerOptions JsonOptions = new(JsonSerializerDefaults.Web)
    {
        WriteIndented = true
    };

    public FieldMappingStore(string? configurationPath = null)
    {
        ConfigurationPath = configurationPath ?? Path.Combine(
            Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData),
            "H2.Ver2",
            "UpdateVerNew.field-mappings.json");
    }

    public string ConfigurationPath { get; }

    public bool Exists => File.Exists(ConfigurationPath);

    public IReadOnlyList<FieldNameMapping> Load()
        => ReadMappings(ConfigurationPath);

    public IReadOnlyList<FieldNameMapping> LoadOrCreate(IEnumerable<FieldNameMapping> initialMappings)
    {
        if (Exists)
            return Load();

        IReadOnlyList<FieldNameMapping> mappings = Normalize(initialMappings);
        Save(mappings);
        return mappings;
    }

    public void Save(IEnumerable<FieldNameMapping> mappings)
        => WriteMappings(ConfigurationPath, mappings);

    public IReadOnlyList<FieldNameMapping> Import(string path)
        => ReadMappings(path);

    public void Export(string path, IEnumerable<FieldNameMapping> mappings)
        => WriteMappings(path, mappings);

    public static IReadOnlyList<FieldNameMapping> Normalize(IEnumerable<FieldNameMapping> mappings)
    {
        ArgumentNullException.ThrowIfNull(mappings);
        List<FieldNameMapping> normalized = [];
        HashSet<string> oldFields = new(StringComparer.OrdinalIgnoreCase);

        foreach (FieldNameMapping? mapping in mappings)
        {
            if (mapping == null)
                throw new InvalidDataException("Danh sách mappings chứa một dòng null.");

            string oldField = mapping.OldField?.Trim() ?? string.Empty;
            string newField = mapping.NewField?.Trim() ?? string.Empty;
            if (oldField.Length == 0 && newField.Length == 0)
                continue;
            if (oldField.Length == 0 || newField.Length == 0)
                throw new InvalidDataException("Mỗi dòng phải có cả Field cũ và Field mới.");
            if (!oldFields.Add(oldField))
                throw new InvalidDataException($"Field cũ bị trùng: {oldField}");

            normalized.Add(new FieldNameMapping(oldField, newField));
        }

        return normalized;
    }

    private static IReadOnlyList<FieldNameMapping> ReadMappings(string path)
    {
        if (!File.Exists(path))
            throw new FileNotFoundException("Khong tim thay file anh xa Field.", path);

        try
        {
            using JsonDocument json = JsonDocument.Parse(File.ReadAllText(path));
            IReadOnlyList<FieldNameMapping>? mappings;
            if (json.RootElement.ValueKind == JsonValueKind.Array)
            {
                mappings = json.RootElement.Deserialize<List<FieldNameMapping>>(JsonOptions);
            }
            else
            {
                FieldMappingDocument? document = json.RootElement.Deserialize<FieldMappingDocument>(JsonOptions);
                if (document == null || document.Version != CurrentVersion)
                    throw new InvalidDataException("Phien ban file anh xa Field khong duoc ho tro.");
                mappings = document.Mappings;
            }

            return Normalize(mappings ?? throw new InvalidDataException("File JSON khong co danh sach mappings."));
        }
        catch (JsonException ex)
        {
            throw new InvalidDataException("File anh xa Field khong phai JSON hop le.", ex);
        }
    }

    private static void WriteMappings(string path, IEnumerable<FieldNameMapping> mappings)
    {
        IReadOnlyList<FieldNameMapping> normalized = Normalize(mappings);
        string fullPath = Path.GetFullPath(path);
        string? directory = Path.GetDirectoryName(fullPath);
        if (!string.IsNullOrWhiteSpace(directory))
            Directory.CreateDirectory(directory);

        var document = new FieldMappingDocument(CurrentVersion, normalized);
        string temporaryPath = fullPath + ".tmp";
        File.WriteAllText(temporaryPath, JsonSerializer.Serialize(document, JsonOptions));
        File.Move(temporaryPath, fullPath, true);
    }

    private sealed record FieldMappingDocument(
        int Version,
        IReadOnlyList<FieldNameMapping> Mappings);
}
