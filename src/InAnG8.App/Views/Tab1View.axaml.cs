using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Linq;
using System.Threading.Tasks;
using Avalonia.Controls;
using Avalonia.Data.Converters;
using Avalonia.Input;
using Avalonia.Interactivity;
using Avalonia.Platform.Storage;
using InAnG8.App.Services;
using InAnG8.App.ViewModels;

namespace InAnG8.App.Views;

public partial class Tab1View : UserControl
{
    public static readonly FuncValueConverter<string?, bool> ShowStatusConverter =
        new(s => !string.IsNullOrEmpty(s) && s != "Sẵn sàng");

    public static readonly FuncValueConverter<bool, double> RowOpacityConverter =
        new(on => on ? 1.0 : 0.5);

    Tab1ViewModel? _subscribedVm;
    bool _syncingTree;

    public Tab1View()
    {
        InitializeComponent();
        DataContextChanged += OnDataContextChanged;
    }

    Tab1ViewModel? Vm => DataContext as Tab1ViewModel;

    void OnDataContextChanged(object? sender, EventArgs e)
    {
        if (_subscribedVm != null) _subscribedVm.PropertyChanged -= OnVmPropertyChanged;
        _subscribedVm = Vm;
        if (_subscribedVm != null) _subscribedVm.PropertyChanged += OnVmPropertyChanged;
    }

    void OnVmPropertyChanged(object? sender, PropertyChangedEventArgs e)
    {
        if (e.PropertyName != nameof(Tab1ViewModel.Selected) || _syncingTree || Vm == null) return;
        var sel = Vm.Selected;
        if (sel == null)
        {
            if (FileTree.SelectedItem != null) FileTree.SelectedItem = null;
            return;
        }
        if (FileTree.SelectedItem is FileEntry fe && fe == sel) return;
        if (FileTree.SelectedItem is HmEntry hm && sel.Hms.Contains(hm)) return;
        FileTree.SelectedItem = sel;
    }

    void OnFileTreeSelectionChanged(object? sender, SelectionChangedEventArgs e)
    {
        if (Vm == null) return;
        _syncingTree = true;
        try
        {
            if (FileTree.SelectedItem is FileEntry fe)
                Vm.Selected = fe;
            else if (FileTree.SelectedItem is HmEntry hm)
                Vm.Selected = Vm.Files.FirstOrDefault(f => f.Hms.Contains(hm));
            else
                Vm.Selected = null;
        }
        finally
        {
            _syncingTree = false;
        }
    }

    async void OnAddFilesClick(object? sender, RoutedEventArgs e) => await OpenAddFilesAsync();

    public async Task OpenAddFilesAsync()
    {
        if (Vm == null) return;
        var top = TopLevel.GetTopLevel(this);
        if (top == null) return;

        var files = await top.StorageProvider.OpenFilePickerAsync(new FilePickerOpenOptions
        {
            Title = "Chọn file dự toán Excel",
            AllowMultiple = true,
            FileTypeFilter = new[]
            {
                new FilePickerFileType("File Excel") { Patterns = new[] { "*.xls", "*.xlsx", "*.xlsm" } }
            }
        });
        var paths = files.Select(f => f.TryGetLocalPath()).Where(p => !string.IsNullOrEmpty(p)).Cast<string>().ToList();
        if (paths.Count > 0) await Vm.AddPathsAsync(paths);
    }

    async void OnAddFolderClick(object? sender, RoutedEventArgs e)
    {
        if (Vm == null) return;
        var top = TopLevel.GetTopLevel(this);
        if (top == null) return;

        var folders = await top.StorageProvider.OpenFolderPickerAsync(new FolderPickerOpenOptions
        {
            Title = "Chọn thư mục chứa file dự toán",
            AllowMultiple = true
        });
        var paths = folders.Select(f => f.TryGetLocalPath()).Where(p => !string.IsNullOrEmpty(p)).Cast<string>().ToList();
        if (paths.Count > 0) await Vm.AddPathsAsync(paths);
    }

    async void OnBrowseOutFolderClick(object? sender, RoutedEventArgs e)
    {
        if (Vm == null) return;
        var top = TopLevel.GetTopLevel(this);
        if (top == null) return;

        var folders = await top.StorageProvider.OpenFolderPickerAsync(new FolderPickerOpenOptions
        {
            Title = "Chọn thư mục lưu PDF",
            AllowMultiple = false
        });
        var path = folders.FirstOrDefault()?.TryGetLocalPath();
        if (!string.IsNullOrEmpty(path)) Vm.OutFolder = path;
    }

    void OnTreeDragOver(object? sender, DragEventArgs e)
    {
        e.DragEffects = e.DataTransfer.Contains(DataFormat.File)
            ? DragDropEffects.Copy
            : DragDropEffects.None;
    }

    async void OnTreeDrop(object? sender, DragEventArgs e)
    {
        if (Vm == null) return;
        var items = e.DataTransfer.TryGetFiles();
        if (items == null) return;
        var paths = new List<string>();
        foreach (var item in items)
        {
            var p = item.TryGetLocalPath();
            if (!string.IsNullOrEmpty(p)) paths.Add(p);
        }
        if (paths.Count > 0) await Vm.AddPathsAsync(paths);
    }

    void OnMove1UpClick(object? sender, RoutedEventArgs e)
    {
        if (Vm?.Selected is { } fe && (sender as Control)?.DataContext is SheetOption s)
            fe.Move1(s, -1);
    }

    void OnMove1DownClick(object? sender, RoutedEventArgs e)
    {
        if (Vm?.Selected is { } fe && (sender as Control)?.DataContext is SheetOption s)
            fe.Move1(s, 1);
    }

    void OnMoveNUpClick(object? sender, RoutedEventArgs e)
    {
        if (Vm?.Selected is { } fe && (sender as Control)?.DataContext is SheetOption s)
            fe.MoveN(s, -1);
    }

    void OnMoveNDownClick(object? sender, RoutedEventArgs e)
    {
        if (Vm?.Selected is { } fe && (sender as Control)?.DataContext is SheetOption s)
            fe.MoveN(s, 1);
    }

    void OnToggleColumnClick(object? sender, RoutedEventArgs e)
    {
        if (Vm?.Selected is { } fe && sender is Control { Tag: string tag } && int.TryParse(tag, out int code))
            fe.ToggleColumn(code);
    }

    public void LoadLayout(UiPrefs prefs)
    {
        if (prefs.Get("tab1.c0") is { } c0 && c0 > 0 &&
            prefs.Get("tab1.c2") is { } c2 && c2 > 0 &&
            prefs.Get("tab1.c4") is { } c4 && c4 > 0)
        {
            SplitGrid.ColumnDefinitions[0].Width = new GridLength(c0, GridUnitType.Star);
            SplitGrid.ColumnDefinitions[2].Width = new GridLength(c2, GridUnitType.Star);
            SplitGrid.ColumnDefinitions[4].Width = new GridLength(c4, GridUnitType.Star);
        }
    }

    public void SaveLayout(UiPrefs prefs)
    {
        var c0 = SplitGrid.ColumnDefinitions[0].Width;
        var c2 = SplitGrid.ColumnDefinitions[2].Width;
        var c4 = SplitGrid.ColumnDefinitions[4].Width;
        if (c0.IsStar && c0.Value > 0 && c2.IsStar && c2.Value > 0 && c4.IsStar && c4.Value > 0)
        {
            prefs.Set("tab1.c0", c0.Value);
            prefs.Set("tab1.c2", c2.Value);
            prefs.Set("tab1.c4", c4.Value);
        }
    }

    public void ResetSplitters()
    {
        SplitGrid.ColumnDefinitions[0].Width = new GridLength(0.9, GridUnitType.Star);
        SplitGrid.ColumnDefinitions[2].Width = new GridLength(1.2, GridUnitType.Star);
        SplitGrid.ColumnDefinitions[4].Width = new GridLength(1.3, GridUnitType.Star);
    }

    void OnSplitterDoubleTapped(object? sender, TappedEventArgs e) => ResetSplitters();
}
