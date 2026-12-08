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

    async void OnBrowseXlsFolderClick(object? sender, RoutedEventArgs e)
    {
        if (Vm == null) return;
        var top = TopLevel.GetTopLevel(this);
        if (top == null) return;
        var folders = await top.StorageProvider.OpenFolderPickerAsync(new FolderPickerOpenOptions
        {
            Title = "Chọn thư mục lưu file Excel đã sửa khi in",
            AllowMultiple = false
        });
        var path = folders.FirstOrDefault()?.TryGetLocalPath();
        if (!string.IsNullOrEmpty(path)) Vm.SaveXls.Folder = path;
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

    // ================= Bố cục vùng (P6: tách / thu gọn / co kéo như 7.1) =================
    ZoneLayout? _zones;
    public ZoneLayout Zones => _zones ??= BuildZones();

    /// <summary>Nút ⧉ / F9 trên xem trước → MainWindow tách xem trước dùng chung 2 tab.</summary>
    public event System.Action? PreviewFloatRequested;

    ZoneLayout BuildZones()
    {
        var z = new ZoneLayout(SplitGrid, new[] { SplitterA, SplitterB }, "tab2", "In theo file tổng");
        z.Add("L", "Cây liên kết", ZoneL, new Avalonia.Size(800, 850), "F6");
        z.Add("M", "Chi tiết mục", ZoneM, new Avalonia.Size(560, 850), "F7");
        z.Add("P", "Xem trước", PreviewPane, new Avalonia.Size(900, 800), "F8");
        z.PreviewFloat = () => PreviewFloatRequested?.Invoke();
        z.Changed += UpdateZoneButtons;
        PreviewPane.FloatRequested += () => PreviewFloatRequested?.Invoke();
        PreviewPane.CollapseRequested += () => Zones.ToggleCollapse("P");
        return z;
    }

    void UpdateZoneButtons()
    {
        if (_zones == null) return;
        foreach (var (key, fl, co) in new[] { ("L", Tab2FloatL, Tab2CollapseL), ("M", Tab2FloatM, Tab2CollapseM) })
        {
            bool f = _zones.IsFloating(key);
            fl.Content = f ? "⇲" : "⧉";
            ToolTip.SetTip(fl, f ? "Gắn lại vào cửa sổ chính" : "Tách ra cửa sổ riêng – kéo to, đưa sang màn hình 2");
            co.IsVisible = !f;
        }
        PreviewPane.SetFloating(_zones.IsFloating("P"));
    }

    public void ToggleFloat(string zone) => Zones.ToggleFloat(zone);
    public void ToggleCollapse(string zone) => Zones.ToggleCollapse(zone);

    void OnFloatLClick(object? sender, RoutedEventArgs e) => Zones.ToggleFloat("L");
    void OnFloatMClick(object? sender, RoutedEventArgs e) => Zones.ToggleFloat("M");
    void OnCollapseLClick(object? sender, RoutedEventArgs e) => Zones.ToggleCollapse("L");
    void OnCollapseMClick(object? sender, RoutedEventArgs e) => Zones.ToggleCollapse("M");

    public void LoadLayout(UiPrefs prefs) => Zones.Load(prefs);
    public void SaveLayout(UiPrefs prefs) => Zones.Save(prefs);
    public void RestoreFloats() => Zones.RestoreFloats();
    public void ResetSplitters() => Zones.Reset();

    void OnSplitterDoubleTapped(object? sender, TappedEventArgs e) => Zones.ResetStars();
}
