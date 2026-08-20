using System;
using System.Collections.Generic;
using System.IO;
using System.Threading.Tasks;
using Avalonia.Controls;
using Avalonia.Interactivity;
using Avalonia.Platform.Storage;
using Avalonia.Threading;
using H2.AppServices;
using H2.Desktop.Services;
using H2.Desktop.ViewModels;

namespace H2.Desktop.Views;

public sealed record FieldMappingDialogResult(IReadOnlyList<FieldNameMapping> Mappings);

public partial class FieldMappingDialog : Window
{
    private readonly FieldMappingStore _store;
    private readonly FieldMappingDialogViewModel _viewModel;
    private bool _allowClose;

    public FieldMappingDialog()
        : this(new FieldMappingStore(), [])
    {
    }

    public FieldMappingDialog(
        FieldMappingStore store,
        IReadOnlyList<FieldNameMapping> initialMappings)
    {
        InitializeComponent();
        _store = store;

        IReadOnlyList<FieldNameMapping> mappings;
        string? loadError = null;
        try
        {
            mappings = _store.LoadOrCreate(initialMappings);
        }
        catch (Exception ex) when (ex is IOException or UnauthorizedAccessException)
        {
            mappings = FieldMappingStore.Normalize(initialMappings);
            loadError = ex.Message;
        }

        _viewModel = new FieldMappingDialogViewModel(mappings, _store.ConfigurationPath);
        if (loadError != null)
            _viewModel.StatusMessage = $"Không đọc được cấu hình: {loadError}";
        DataContext = _viewModel;
        Closing += FieldMappingDialog_Closing;
    }

    private void AddRow_Click(object? sender, RoutedEventArgs e)
    {
        _viewModel.AddRow();
        Dispatcher.UIThread.Post(() =>
        {
            if (_viewModel.SelectedRow != null)
            {
                FieldMappingsGrid.ScrollIntoView(_viewModel.SelectedRow, null);
                FieldMappingsGrid.CurrentColumn = FieldMappingsGrid.Columns[0];
                FieldMappingsGrid.BeginEdit();
            }
        });
    }

    private void RemoveRow_Click(object? sender, RoutedEventArgs e)
        => _viewModel.RemoveSelectedRow();

    private async void ImportJson_Click(object? sender, RoutedEventArgs e)
    {
        IReadOnlyList<IStorageFile> files = await StorageProvider.OpenFilePickerAsync(new FilePickerOpenOptions
        {
            Title = "Import ánh xạ Field",
            AllowMultiple = false,
            FileTypeFilter = [JsonFileType]
        });
        if (files.Count == 0)
            return;

        try
        {
            IReadOnlyList<FieldNameMapping> mappings = _store.Import(files[0].Path.LocalPath);
            _viewModel.ReplaceRows(mappings);
            _viewModel.StatusMessage = $"Đã import {mappings.Count} ánh xạ.";
        }
        catch (Exception ex) when (ex is IOException or UnauthorizedAccessException)
        {
            _viewModel.StatusMessage = $"Import lỗi: {ex.Message}";
        }
    }

    private async void ExportJson_Click(object? sender, RoutedEventArgs e)
    {
        IStorageFile? file = await StorageProvider.SaveFilePickerAsync(new FilePickerSaveOptions
        {
            Title = "Export ánh xạ Field",
            SuggestedFileName = "UpdateVerNew.field-mappings.json",
            DefaultExtension = "json",
            FileTypeChoices = [JsonFileType]
        });
        if (file == null)
            return;

        try
        {
            IReadOnlyList<FieldNameMapping> mappings = FieldMappingStore.Normalize(_viewModel.GetMappings());
            _store.Export(file.Path.LocalPath, mappings);
            _viewModel.StatusMessage = $"Đã export {mappings.Count} ánh xạ.";
        }
        catch (Exception ex) when (ex is IOException or UnauthorizedAccessException)
        {
            _viewModel.StatusMessage = $"Export lỗi: {ex.Message}";
        }
    }

    private void Save_Click(object? sender, RoutedEventArgs e)
        => TrySave(out _);

    private void Close_Click(object? sender, RoutedEventArgs e)
    {
        if (!TrySave(out _))
            return;

        _allowClose = true;
        Close();
    }

    private void RunUpdate_Click(object? sender, RoutedEventArgs e)
    {
        if (!TrySave(out IReadOnlyList<FieldNameMapping>? mappings))
            return;

        _allowClose = true;
        Close(new FieldMappingDialogResult(mappings));
    }

    private void FieldMappingDialog_Closing(object? sender, WindowClosingEventArgs e)
    {
        if (_allowClose || !_viewModel.IsDirty)
            return;

        if (!TrySave(out _))
        {
            e.Cancel = true;
            return;
        }

        _allowClose = true;
    }

    private bool TrySave(out IReadOnlyList<FieldNameMapping> mappings)
    {
        try
        {
            mappings = FieldMappingStore.Normalize(_viewModel.GetMappings());
            _store.Save(mappings);
            if (mappings.Count != _viewModel.Rows.Count)
                _viewModel.ReplaceRows(mappings, markDirty: false);
            _viewModel.MarkSaved($"Đã lưu {mappings.Count} ánh xạ.");
            return true;
        }
        catch (Exception ex) when (ex is IOException or UnauthorizedAccessException)
        {
            mappings = [];
            _viewModel.StatusMessage = $"Không thể lưu: {ex.Message}";
            return false;
        }
    }

    private static FilePickerFileType JsonFileType { get; } = new("JSON")
    {
        Patterns = ["*.json"],
        MimeTypes = ["application/json"]
    };
}
