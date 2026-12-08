using System;
using System.Collections.Generic;
using System.Linq;
using Avalonia;
using Avalonia.Controls;
using Avalonia.Input;
using Avalonia.Layout;
using Avalonia.Media;
using InAnG8.App.Services;

namespace InAnG8.App.Views;

/// <summary>Một vùng của tab: L (trái), M (giữa – thao tác), P (xem trước).</summary>
public sealed class Zone
{
    public string Key = "", Title = "", FKey = "";
    public Control Content = null!;
    public Border Strip = null!;
    public TextBlock StripText = null!;
    public bool Collapsed, Floating, InGrid = true;
    public ZoneWindow? Win;
    public (int X, int Y, double W, double H, bool Max)? Rect;
    public double Star, Min, DefStar;
    public Size DefFloat;
    public Func<string>? Extra;
}

/// <summary>Bố cục 3 vùng của một tab (như 7.1 LayoutUi.cs): tách vùng ra cửa sổ riêng, thu gọn thành dải hẹp,
/// co kéo bằng thanh chia, nhớ bố cục. Dải thu gọn của vùng trái nằm mép trái, của vùng giữa / xem trước nằm mép phải,
/// để thanh chia luôn nằm giữa hai vùng đang mở.</summary>
public sealed class ZoneLayout
{
    const double StripCol = 38;
    const double SplitCol = 6;

    readonly Grid _grid;
    readonly GridSplitter[] _splitters;
    readonly string _prefix, _tabName;
    readonly Dictionary<string, Zone> _z = new();
    readonly Dictionary<Zone, int> _colOf = new();
    static readonly string[] Order = { "L", "M", "P" };

    /// <summary>Ghi thanh trạng thái.</summary>
    public Action<string>? Status;
    /// <summary>Phím bấm trong cửa sổ con → chuyển về cửa sổ chính.</summary>
    public Action<object?, KeyEventArgs>? Keys;
    /// <summary>Tách / gắn xem trước (do MainWindow lo – dùng chung 2 tab).</summary>
    public Action? PreviewFloat;
    /// <summary>Trạng thái vùng đổi → View cập nhật nút ⧉/⇲.</summary>
    public event Action? Changed;

    readonly List<string> _pendingFloats = new();

    public ZoneLayout(Grid grid, GridSplitter[] splitters, string prefix, string tabName)
    {
        _grid = grid;
        _splitters = splitters;
        _prefix = prefix;
        _tabName = tabName;
    }

    public Zone this[string key] => _z[key];

    public Zone Add(string key, string title, Control content, Size defFloat, string fkey, Func<string>? extra = null)
    {
        var col = _grid.ColumnDefinitions[Grid.GetColumn(content)];
        var z = new Zone
        {
            Key = key, Title = title, FKey = fkey, Content = content, DefFloat = defFloat, Extra = extra,
            Star = col.Width.IsStar ? col.Width.Value : 1, Min = col.MinWidth,
        };
        z.DefStar = z.Star;

        bool left = key == "L";
        var arrow = new TextBlock { Text = left ? "»" : "«", FontWeight = FontWeight.Bold, HorizontalAlignment = HorizontalAlignment.Center };
        z.StripText = new TextBlock { Text = title.ToUpperInvariant(), FontWeight = FontWeight.SemiBold, FontSize = 12, LetterSpacing = 1 };
        var lt = new LayoutTransformControl { LayoutTransform = new RotateTransform(90), Child = z.StripText, HorizontalAlignment = HorizontalAlignment.Center };
        var sp = new StackPanel { Spacing = 8, Margin = new Thickness(0, 8) };
        sp.Children.Add(arrow);
        sp.Children.Add(lt);
        z.Strip = new Border
        {
            Name = _prefix == "tab1" ? "Tab1Strip" + key : "Tab2Strip" + key,
            Child = sp,
            CornerRadius = new CornerRadius(6),
            BorderThickness = new Thickness(1),
            Cursor = new Cursor(StandardCursorType.Hand),
            Margin = left ? new Thickness(0, 0, 6, 0) : new Thickness(6, 0, 0, 0),
            IsVisible = false,
        };
        z.Strip.Bind(Border.BackgroundProperty, z.Strip.GetResourceObservable("PanelHeaderBrush"));
        z.Strip.Bind(Border.BorderBrushProperty, z.Strip.GetResourceObservable("PanelBorderBrush"));
        ToolTip.SetTip(z.Strip, $"Bấm để mở lại vùng «{title}» ({fkey})");
        z.Strip.PointerPressed += (_, e) => { ToggleCollapse(key); e.Handled = true; };
        _grid.Children.Add(z.Strip);
        _z[key] = z;
        return z;
    }

    static bool Normal(Zone z) => !z.Collapsed && !z.Floating;
    int NormalCount => _z.Values.Count(Normal);

    public bool IsFloating(string key) => _z[key].Floating;
    public bool IsCollapsed(string key) => _z[key].Collapsed;

    /// <summary>Lấy tỉ lệ sao hiện tại (sau khi người dùng kéo thanh chia) trước khi đổi bố cục.</summary>
    void Harvest()
    {
        var cols = _grid.ColumnDefinitions;
        foreach (var (z, idx) in _colOf)
            if (Normal(z) && idx < cols.Count && cols[idx].Width.IsStar && cols[idx].Width.Value > 0)
                z.Star = cols[idx].Width.Value;
    }

    public void Apply()
    {
        var cols = new ColumnDefinitions();
        var newCol = new Dictionary<Zone, int>();
        foreach (var s in _splitters) s.IsVisible = false;

        void Strip(Zone z)
        {
            Grid.SetColumn(z.Strip, cols.Count);
            cols.Add(new ColumnDefinition(StripCol, GridUnitType.Pixel));
        }

        var L = _z["L"];
        if (L.Collapsed && !L.Floating) Strip(L);
        int si = 0;
        bool first = true;
        foreach (var k in Order)
        {
            var z = _z[k];
            if (!Normal(z)) continue;
            if (!first && si < _splitters.Length)
            {
                var sp = _splitters[si++];
                Grid.SetColumn(sp, cols.Count);
                sp.IsVisible = true;
                cols.Add(new ColumnDefinition(SplitCol, GridUnitType.Pixel));
            }
            first = false;
            Grid.SetColumn(z.Content, cols.Count);
            newCol[z] = cols.Count;
            cols.Add(new ColumnDefinition(z.Star, GridUnitType.Star) { MinWidth = z.Min });
        }
        foreach (var k in new[] { "M", "P" })
        {
            var z = _z[k];
            if (z.Collapsed && !z.Floating) Strip(z);
        }
        if (cols.Count == 0) cols.Add(new ColumnDefinition(1, GridUnitType.Star));
        _grid.ColumnDefinitions = cols;
        _colOf.Clear();
        foreach (var kv in newCol) _colOf[kv.Key] = kv.Value;

        foreach (var z in _z.Values)
        {
            if (z.InGrid) z.Content.IsVisible = Normal(z);
            z.Strip.IsVisible = z.Collapsed && !z.Floating;
            if (z.Strip.IsVisible) z.StripText.Text = (z.Title + (z.Extra?.Invoke() ?? "")).ToUpperInvariant();
        }
        Changed?.Invoke();
    }

    /// <summary>Cập nhật chữ trên dải thu gọn (vd số file).</summary>
    public void RefreshStrips()
    {
        foreach (var z in _z.Values)
            if (z.Strip.IsVisible) z.StripText.Text = (z.Title + (z.Extra?.Invoke() ?? "")).ToUpperInvariant();
    }

    public void ToggleCollapse(string key)
    {
        var z = _z[key];
        if (z.Floating)
        {
            if (key == "P") PreviewFloat?.Invoke();
            else z.Win?.Close();
            return;
        }
        if (!z.Collapsed && NormalCount <= 1)
        {
            Status?.Invoke("Phải giữ lại ít nhất một vùng trong cửa sổ chính.");
            return;
        }
        Harvest();
        z.Collapsed = !z.Collapsed;
        Apply();
    }

    public void ToggleFloat(string key)
    {
        if (key == "P") { PreviewFloat?.Invoke(); return; }
        var z = _z[key];
        if (z.Floating) { z.Win?.Close(); return; }
        if (Normal(z) && NormalCount <= 1)
        {
            Status?.Invoke("Phải giữ lại ít nhất một vùng trong cửa sổ chính.");
            return;
        }
        if (TopLevel.GetTopLevel(_grid) is not Window owner) return;

        Harvest();
        var c = TakeContent(z);
        z.Floating = true;
        z.Collapsed = false;
        var w = new ZoneWindow($"G8 – {z.Title} – {_tabName}", c, Keys, _grid.DataContext) { Icon = owner.Icon };
        w.Place(owner, z.Rect, z.DefFloat, false);
        w.Closing += (_, _) => z.Rect = w.Rect;
        w.Closed += (_, _) =>
        {
            w.Release();
            z.Win = null;
            Harvest();
            ReturnContent(z);
            z.Floating = false;
            Apply();
            Status?.Invoke($"Đã gắn «{z.Title}» về cửa sổ chính.");
        };
        z.Win = w;
        Apply();
        w.Show(owner);
        Status?.Invoke($"Đã tách «{z.Title}» ra cửa sổ riêng – kéo, co giãn hoặc đưa sang màn hình 2 tuỳ ý. Bấm «⇲ Gắn lại» hoặc đóng cửa sổ đó để gắn về.");
    }

    /// <summary>Gỡ control của vùng khỏi lưới (giữ DataContext) để đặt vào cửa sổ con.</summary>
    public Control TakeContent(string key) => TakeContent(_z[key]);

    /// <summary>DataContext của lưới vùng (VM của tab) – cửa sổ con mang nó để binding kiểu
    /// DataContext="{Binding Preview}" của vùng vẫn đúng khi vùng sang cửa sổ con (không thì khung trắng).</summary>
    public object? HostDataContext => _grid.DataContext;

    Control TakeContent(Zone z)
    {
        if (!z.InGrid) return z.Content;
        _grid.Children.Remove(z.Content);
        z.InGrid = false;
        z.Content.IsVisible = true;
        return z.Content;
    }

    public void ReturnContent(string key) => ReturnContent(_z[key]);

    void ReturnContent(Zone z)
    {
        if (z.InGrid) return;
        _grid.Children.Add(z.Content);
        z.InGrid = true;
    }

    /// <summary>Đánh dấu xem trước đang nổi (cửa sổ nổi do MainWindow giữ, dùng chung 2 tab).</summary>
    public void SetPreviewFloating(bool on)
    {
        Harvest();
        var p = _z["P"];
        p.Floating = on;
        if (on)
        {
            p.Collapsed = false;
            if (NormalCount == 0) { _z["L"].Collapsed = false; _z["M"].Collapsed = false; }
        }
        Apply();
    }

    /// <summary>Gắn lại mọi vùng đang tách (trừ xem trước – MainWindow lo).</summary>
    public void DockAll()
    {
        foreach (var z in _z.Values.ToList())
            if (z.Key != "P") z.Win?.Close();
    }

    /// <summary>Tỉ lệ 3 vùng về mặc định (nháy đúp thanh chia).</summary>
    public void ResetStars()
    {
        foreach (var z in _z.Values) z.Star = z.DefStar;
        Apply();
    }

    /// <summary>«Bố cục mặc định»: gắn lại, mở hết, quên vị trí cửa sổ con.</summary>
    public void Reset()
    {
        DockAll();
        foreach (var z in _z.Values) { z.Collapsed = false; z.Rect = null; z.Star = z.DefStar; }
        _pendingFloats.Clear();
        Apply();
    }

    // ---------------- nhớ bố cục ----------------
    static readonly Dictionary<string, string> StarKey = new() { ["L"] = "c0", ["M"] = "c2", ["P"] = "c4" };

    public void Save(UiPrefs prefs)
    {
        Harvest();
        foreach (var z in _z.Values)
        {
            string k = $"{_prefix}.{z.Key}";
            prefs.Set($"{_prefix}.{StarKey[z.Key]}", z.Star);
            prefs.Set(k + ".collapsed", z.Collapsed ? 1 : 0);
            if (z.Key != "P") prefs.Set(k + ".float", z.Floating ? 1 : 0);
            var r = z.Win?.Rect ?? z.Rect;
            SaveRect(prefs, k, r);
        }
    }

    public void Load(UiPrefs prefs)
    {
        double? s0 = prefs.Get($"{_prefix}.c0"), s2 = prefs.Get($"{_prefix}.c2"), s4 = prefs.Get($"{_prefix}.c4");
        if (s0 > 0 && s2 > 0 && s4 > 0) { _z["L"].Star = s0.Value; _z["M"].Star = s2.Value; _z["P"].Star = s4.Value; }
        _pendingFloats.Clear();
        foreach (var z in _z.Values)
        {
            string k = $"{_prefix}.{z.Key}";
            z.Collapsed = prefs.Get(k + ".collapsed") >= 0.5;
            z.Rect = LoadRect(prefs, k);
            if (z.Key != "P" && prefs.Get(k + ".float") >= 0.5) _pendingFloats.Add(z.Key);
        }
        if (NormalCount == 0) _z["M"].Collapsed = false;
        Apply();
    }

    /// <summary>Mở lại các vùng đã tách ở lần trước (gọi khi cửa sổ chính đã hiện).</summary>
    public void RestoreFloats()
    {
        foreach (var k in _pendingFloats.ToList())
            if (!_z[k].Floating) ToggleFloat(k);
        _pendingFloats.Clear();
    }

    public static void SaveRect(UiPrefs prefs, string k, (int X, int Y, double W, double H, bool Max)? r)
    {
        if (r is not { } v || v.W < 100 || v.H < 100) return;
        prefs.Set(k + ".x", v.X);
        prefs.Set(k + ".y", v.Y);
        prefs.Set(k + ".w", v.W);
        prefs.Set(k + ".h", v.H);
        prefs.Set(k + ".max", v.Max ? 1 : 0);
    }

    public static (int X, int Y, double W, double H, bool Max)? LoadRect(UiPrefs prefs, string k)
    {
        if (prefs.Get(k + ".x") is { } x && prefs.Get(k + ".y") is { } y && prefs.Get(k + ".w") is { } w && prefs.Get(k + ".h") is { } h)
            return ((int)Math.Round(x), (int)Math.Round(y), w, h, prefs.Get(k + ".max") >= 0.5);
        return null;
    }
}
