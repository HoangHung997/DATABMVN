using System;
using System.Collections.Generic;
using System.Collections.ObjectModel;
using System.Collections.Specialized;
using System.ComponentModel;
using System.Linq;
using CommunityToolkit.Mvvm.ComponentModel;
using H2.AppServices;

namespace H2.Desktop.ViewModels;

public sealed partial class FieldMappingRowViewModel : ViewModelBase
{
    public FieldMappingRowViewModel(string oldField = "", string newField = "")
    {
        _oldField = oldField;
        _newField = newField;
    }

    [ObservableProperty]
    private string _oldField;

    [ObservableProperty]
    private string _newField;
}

public sealed partial class FieldMappingDialogViewModel : ViewModelBase
{
    public FieldMappingDialogViewModel(
        IEnumerable<FieldNameMapping> mappings,
        string configurationPath)
    {
        ConfigurationPath = configurationPath;
        Rows.CollectionChanged += Rows_CollectionChanged;
        ReplaceRows(mappings, markDirty: false);
    }

    public ObservableCollection<FieldMappingRowViewModel> Rows { get; } = [];

    public string ConfigurationPath { get; }

    public string MappingCountText => $"{Rows.Count} ánh xạ";

    [ObservableProperty]
    private FieldMappingRowViewModel? _selectedRow;

    [ObservableProperty]
    private string _statusMessage = "Đã tải cấu hình.";

    [ObservableProperty]
    private bool _isDirty;

    public void AddRow()
    {
        var row = new FieldMappingRowViewModel();
        Rows.Add(row);
        SelectedRow = row;
    }

    public void RemoveSelectedRow()
    {
        if (SelectedRow == null)
            return;

        int index = Rows.IndexOf(SelectedRow);
        Rows.Remove(SelectedRow);
        SelectedRow = Rows.Count == 0 ? null : Rows[Math.Min(index, Rows.Count - 1)];
    }

    public void ReplaceRows(IEnumerable<FieldNameMapping> mappings, bool markDirty = true)
    {
        foreach (FieldMappingRowViewModel row in Rows)
            row.PropertyChanged -= Row_PropertyChanged;

        Rows.Clear();
        foreach (FieldNameMapping mapping in mappings)
            Rows.Add(new FieldMappingRowViewModel(mapping.OldField, mapping.NewField));

        SelectedRow = Rows.FirstOrDefault();
        IsDirty = markDirty;
        OnPropertyChanged(nameof(MappingCountText));
    }

    public IReadOnlyList<FieldNameMapping> GetMappings()
        => Rows.Select(row => new FieldNameMapping(row.OldField, row.NewField)).ToArray();

    public void MarkSaved(string message)
    {
        IsDirty = false;
        StatusMessage = message;
    }

    private void Rows_CollectionChanged(object? sender, NotifyCollectionChangedEventArgs e)
    {
        if (e.OldItems != null)
        {
            foreach (FieldMappingRowViewModel row in e.OldItems)
                row.PropertyChanged -= Row_PropertyChanged;
        }

        if (e.NewItems != null)
        {
            foreach (FieldMappingRowViewModel row in e.NewItems)
                row.PropertyChanged += Row_PropertyChanged;
        }

        IsDirty = true;
        OnPropertyChanged(nameof(MappingCountText));
    }

    private void Row_PropertyChanged(object? sender, PropertyChangedEventArgs e)
        => IsDirty = true;
}
