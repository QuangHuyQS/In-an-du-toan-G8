using System.Linq;
using System.Threading.Tasks;
using Avalonia.Controls;
using Avalonia.Input;
using Avalonia.Interactivity;
using Avalonia.Platform.Storage;
using InAnG8.App.Services;
using InAnG8.App.ViewModels;

namespace InAnG8.App.Views;

public partial class Tab2View : UserControl
{
    public Tab2View()
    {
        InitializeComponent();
    }

    Tab2ViewModel? Vm => DataContext as Tab2ViewModel;

    async void OnBrowseSumFileClick(object? sender, RoutedEventArgs e) => await OpenBrowseSumFileAsync();

    public async Task OpenBrowseSumFileAsync()
    {
        if (Vm == null) return;
        var top = TopLevel.GetTopLevel(this);
        if (top == null) return;

        var files = await top.StorageProvider.OpenFilePickerAsync(new FilePickerOpenOptions
        {
            Title = "Chọn file tổng hợp Excel",
            AllowMultiple = false,
            FileTypeFilter = new[]
            {
                new FilePickerFileType("File Excel") { Patterns = new[] { "*.xls", "*.xlsx", "*.xlsm" } }
            }
        });
        var path = files.FirstOrDefault()?.TryGetLocalPath();
        if (!string.IsNullOrEmpty(path)) await Vm.LoadSumAsync(path);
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

    void OnCheckAllClick(object? sender, RoutedEventArgs e) => Vm?.CheckAll(true);
    void OnUncheckAllClick(object? sender, RoutedEventArgs e) => Vm?.CheckAll(false);
    void OnExpandAllClick(object? sender, RoutedEventArgs e) => Vm?.ExpandAll(true);
    void OnCollapseAllClick(object? sender, RoutedEventArgs e) => Vm?.ExpandAll(false);

    void OnToggleOriClick(object? sender, RoutedEventArgs e)
    {
        if ((sender as Control)?.DataContext is SheetOption s)
            s.ToggleOri();
    }

    void OnMoveItemSheetUpClick(object? sender, RoutedEventArgs e)
    {
        if (Vm != null && (sender as Control)?.DataContext is SheetOption s)
            Vm.MoveItemSheet(s, -1);
    }

    void OnMoveItemSheetDownClick(object? sender, RoutedEventArgs e)
    {
        if (Vm != null && (sender as Control)?.DataContext is SheetOption s)
            Vm.MoveItemSheet(s, 1);
    }

    public void LoadLayout(UiPrefs prefs)
    {
        if (prefs.Get("tab2.c0") is { } c0 && c0 > 0 &&
            prefs.Get("tab2.c2") is { } c2 && c2 > 0 &&
            prefs.Get("tab2.c4") is { } c4 && c4 > 0)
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
            prefs.Set("tab2.c0", c0.Value);
            prefs.Set("tab2.c2", c2.Value);
            prefs.Set("tab2.c4", c4.Value);
        }
    }

    public void ResetSplitters()
    {
        SplitGrid.ColumnDefinitions[0].Width = new GridLength(1.6, GridUnitType.Star);
        SplitGrid.ColumnDefinitions[2].Width = new GridLength(1.05, GridUnitType.Star);
        SplitGrid.ColumnDefinitions[4].Width = new GridLength(1.35, GridUnitType.Star);
    }

    void OnSplitterDoubleTapped(object? sender, TappedEventArgs e) => ResetSplitters();
}
