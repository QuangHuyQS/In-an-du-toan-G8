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

    async void OnRecheckClick(object? sender, Avalonia.Interactivity.RoutedEventArgs e)
    {
        if (DataContext is Tab1ViewModel vm) await vm.RecheckSelectedAsync();
    }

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
        if (_subscribedVm != null)
        {
            _subscribedVm.PropertyChanged -= OnVmPropertyChanged;
            _subscribedVm.Files.CollectionChanged -= OnFilesChanged;
        }
        _subscribedVm = Vm;
        if (_subscribedVm != null)
        {
            _subscribedVm.PropertyChanged += OnVmPropertyChanged;
            _subscribedVm.Files.CollectionChanged += OnFilesChanged;
        }
    }

    void OnFilesChanged(object? sender, System.Collections.Specialized.NotifyCollectionChangedEventArgs e) => _zones?.RefreshStrips();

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

    // ================= Bố cục vùng (P6: tách / thu gọn / co kéo như 7.1) =================
    ZoneLayout? _zones;
    public ZoneLayout Zones => _zones ??= BuildZones();

    /// <summary>Nút ⧉ / F9 trên xem trước → MainWindow tách xem trước dùng chung 2 tab.</summary>
    public event Action? PreviewFloatRequested;

    ZoneLayout BuildZones()
    {
        var z = new ZoneLayout(SplitGrid, new[] { SplitterA, SplitterB }, "tab1", "In file / thư mục");
        z.Add("L", "Danh sách file", ZoneL, new Avalonia.Size(700, 800), "F6",
              () => Vm is { } v && v.Files.Count > 0 ? $"  ({v.Files.Count} file)" : "");
        z.Add("M", "Tùy chọn in", ZoneM, new Avalonia.Size(760, 900), "F7");
        z.Add("P", "Xem trước", PreviewPane, new Avalonia.Size(900, 800), "F8");
        z.PreviewFloat = () => PreviewFloatRequested?.Invoke();
        z.Changed += UpdateZoneButtons;
        PreviewPane.FloatRequested += () => PreviewFloatRequested?.Invoke();
        PreviewPane.CollapseRequested += () => Zones.ToggleCollapse("P");
        MidGrid.RowDefinitions[1].MinHeight = 110;
        MidGrid.RowDefinitions[3].MinHeight = 96;
        // kéo thanh chia thì bỏ giới hạn cao mặc định của «Tùy chọn chung»
        Tab1MidSplitter.DragStarted += (_, _) => OptionsPart.MaxHeight = double.PositiveInfinity;
        return z;
    }

    void UpdateZoneButtons()
    {
        if (_zones == null) return;
        foreach (var (key, fl, co) in new[] { ("L", Tab1FloatL, Tab1CollapseL), ("M", Tab1FloatM, Tab1CollapseM) })
        {
            bool f = _zones.IsFloating(key);
            fl.Content = f ? "⇲" : "⧉";
            ToolTip.SetTip(fl, f ? "Gắn lại vào cửa sổ chính" : "Tách ra cửa sổ riêng – kéo to, đưa sang màn hình 2");
            co.IsVisible = !f;
        }
        PreviewPane.SetFloating(_zones.IsFloating("P"));
        ApplyOptionsCap();
    }

    /// <summary>Giới hạn cao «Tùy chọn chung» chỉ khi vùng giữa nằm trong cửa sổ chính, chưa kéo, chưa thu; tách ra cửa sổ riêng thì hiện hết.</summary>
    void ApplyOptionsCap()
    {
        bool floating = _zones?.IsFloating("M") == true;
        OptionsPart.MaxHeight = !_optCollapsed && _optHeight == null && !floating ? OptDefaultMax : double.PositiveInfinity;
    }

    public void ToggleFloat(string zone) => Zones.ToggleFloat(zone);
    public void ToggleCollapse(string zone) => Zones.ToggleCollapse(zone);

    void OnFloatLClick(object? sender, RoutedEventArgs e) => Zones.ToggleFloat("L");
    void OnFloatMClick(object? sender, RoutedEventArgs e) => Zones.ToggleFloat("M");
    void OnCollapseLClick(object? sender, RoutedEventArgs e) => Zones.ToggleCollapse("L");
    void OnCollapseMClick(object? sender, RoutedEventArgs e) => Zones.ToggleCollapse("M");

    // ---- vùng giữa: thanh kéo giữa lưới hạng mục và «Tùy chọn chung»
    bool _optCollapsed;
    double? _optHeight;

    void OnOptionsToggleClick(object? sender, RoutedEventArgs e) => SetOptionsCollapsed(!_optCollapsed);

    void SetOptionsCollapsed(bool collapsed)
    {
        var row = MidGrid.RowDefinitions[3];
        if (collapsed && !_optCollapsed && row.Height.IsAbsolute) _optHeight = row.Height.Value;
        _optCollapsed = collapsed;
        OptionsBody.IsVisible = !collapsed;
        Tab1MidSplitter.IsVisible = !collapsed;
        Tab1OptionsToggle.Content = collapsed ? "▸" : "▾";
        ToolTip.SetTip(Tab1OptionsToggle, collapsed ? "Mở tùy chọn chung" : "Thu gọn tùy chọn chung (để lưới hạng mục rộng hơn)");
        row.Height = !collapsed && _optHeight is { } h ? new GridLength(h, GridUnitType.Pixel) : GridLength.Auto;
        // mặc định (chưa kéo): «Tùy chọn chung» cao tối đa OptDefaultMax, phần còn lại cho lưới hạng mục; tùy chọn cuộn bên trong
        ApplyOptionsCap();
    }

    const double OptDefaultMax = 240;

    void OnMidSplitterDoubleTapped(object? sender, TappedEventArgs e)
    {
        _optHeight = null;
        MidGrid.RowDefinitions[3].Height = GridLength.Auto;
        ApplyOptionsCap();
    }

    public void LoadLayout(UiPrefs prefs)
    {
        Zones.Load(prefs);
        if (prefs.Get("tab1.mid.split") is { } h && h >= 96) _optHeight = h;
        SetOptionsCollapsed(prefs.Get("tab1.mid.optcollapsed") >= 0.5);
    }

    public void SaveLayout(UiPrefs prefs)
    {
        Zones.Save(prefs);
        var row = MidGrid.RowDefinitions[3];
        if (!_optCollapsed && row.Height.IsAbsolute) _optHeight = row.Height.Value;
        if (_optHeight is { } h) prefs.Set("tab1.mid.split", h); else prefs.Remove("tab1.mid.split");
        prefs.Set("tab1.mid.optcollapsed", _optCollapsed ? 1 : 0);
    }

    /// <summary>Mở lại các vùng đã tách ở lần trước (khi cửa sổ chính đã hiện).</summary>
    public void RestoreFloats() => Zones.RestoreFloats();

    /// <summary>«Bố cục mặc định».</summary>
    public void ResetSplitters()
    {
        Zones.Reset();
        _optHeight = null;
        SetOptionsCollapsed(false);
    }

    void OnSplitterDoubleTapped(object? sender, TappedEventArgs e) => Zones.ResetStars();
}
