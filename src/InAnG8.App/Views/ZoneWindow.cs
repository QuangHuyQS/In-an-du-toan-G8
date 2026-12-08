using System;
using Avalonia;
using Avalonia.Controls;
using Avalonia.Input;
using Avalonia.Interactivity;
using Avalonia.Layout;
using Avalonia.Platform;

namespace InAnG8.App.Views;

/// <summary>Cửa sổ con chứa một vùng đã tách khỏi cửa sổ chính (như 7.1 ⧉). Đóng = gắn lại.</summary>
public sealed class ZoneWindow : Window
{
    readonly ContentControl _host = new() { HorizontalContentAlignment = HorizontalAlignment.Stretch, VerticalContentAlignment = VerticalAlignment.Stretch };

    public ZoneWindow(string title, Control content, Action<object?, KeyEventArgs>? keys, object? hostDataContext = null)
    {
        Title = title;
        ShowInTaskbar = false;
        MinWidth = 320;
        MinHeight = 300;
        WindowStartupLocation = WindowStartupLocation.Manual;

        var dock = new Button
        {
            Name = "ZoneDockButton",
            Content = "⇲ Gắn lại vào cửa sổ chính",
            Padding = new Thickness(10, 4),
        };
        dock.Classes.Add("secondary");
        ToolTip.SetTip(dock, "Đưa vùng này về chỗ cũ trong cửa sổ chính (hoặc đóng cửa sổ này)");
        dock.Click += (_, _) => Close();

        var bar = new Border
        {
            Padding = new Thickness(8, 6),
            BorderThickness = new Thickness(0, 0, 0, 1),
            Child = dock,
        };
        bar.Bind(Border.BackgroundProperty, bar.GetResourceObservable("PanelHeaderBrush"));
        bar.Bind(Border.BorderBrushProperty, bar.GetResourceObservable("PanelBorderBrush"));

        var root = new Grid { RowDefinitions = new RowDefinitions("Auto,*") };
        Grid.SetRow(bar, 0);
        Grid.SetRow(_host, 1);
        _host.Margin = new Thickness(6);
        root.Children.Add(bar);
        root.Children.Add(_host);
        Content = root;

        SetContent(content, hostDataContext);
        if (keys != null) AddHandler(KeyDownEvent, (s, e) => keys(s, e), RoutingStrategies.Tunnel);
    }

    /// <summary>Đặt vùng vào cửa sổ; hostDataContext = VM của tab chứa vùng (để binding của vùng tính lại đúng).</summary>
    public void SetContent(Control? c, object? hostDataContext = null)
    {
        _host.Content = null;
        _host.DataContext = hostDataContext;
        _host.Content = c;
    }

    /// <summary>Lấy vùng ra khỏi cửa sổ con (trước khi gắn về cửa sổ chính).</summary>
    public Control? Release()
    {
        var c = _host.Content as Control;
        _host.Content = null;
        return c;
    }

    /// <summary>Vị trí (pixel) + kích thước (DIP) + phóng to hiện tại, để nhớ bố cục.</summary>
    public (int X, int Y, double W, double H, bool Max) Rect =>
        (_normX, _normY, _normW, _normH, WindowState == WindowState.Maximized);

    int _normX, _normY;
    double _normW, _normH;

    protected override void OnOpened(EventArgs e)
    {
        base.OnOpened(e);
        Remember();
        PositionChanged += (_, _) => Remember();
        SizeChanged += (_, _) => Remember();
    }

    void Remember()
    {
        if (WindowState != WindowState.Normal) return;
        _normX = Position.X;
        _normY = Position.Y;
        if (Bounds.Width > 0) _normW = Bounds.Width;
        if (Bounds.Height > 0) _normH = Bounds.Height;
    }

    /// <summary>Đặt vị trí trước khi Show: dùng chỗ đã nhớ nếu còn trên màn hình; không thì màn hình 2 (nếu có) hoặc cạnh phải cửa sổ chính.</summary>
    public void Place(Window owner, (int X, int Y, double W, double H, bool Max)? saved, Size def, bool maxOnSecond)
    {
        var screens = owner.Screens;
        if (saved is { } s && s.W >= 100 && s.H >= 100 && OnScreen(screens, s.X, s.Y, s.W, s.H))
        {
            Position = new PixelPoint(s.X, s.Y);
            Width = s.W;
            Height = s.H;
            _normX = s.X; _normY = s.Y; _normW = s.W; _normH = s.H;
            if (s.Max) WindowState = WindowState.Maximized;
            return;
        }

        var cur = screens.ScreenFromWindow(owner) ?? screens.Primary;
        Screen? other = null;
        foreach (var sc in screens.All)
            if (cur == null || !sc.WorkingArea.Equals(cur.WorkingArea)) { other = sc; break; }
        var target = other ?? cur;
        if (target == null) { Width = def.Width; Height = def.Height; return; }

        var wa = target.WorkingArea;
        double sc2 = target.Scaling > 0 ? target.Scaling : 1;
        double w = Math.Min(def.Width, wa.Width / sc2 - 40);
        double h = Math.Min(def.Height, wa.Height / sc2 - 40);
        Width = w;
        Height = h;
        int pw = (int)(w * sc2), ph = (int)(h * sc2);
        if (other != null)
        {
            Position = new PixelPoint(wa.X + (wa.Width - pw) / 2, wa.Y + (wa.Height - ph) / 2);
            if (maxOnSecond) WindowState = WindowState.Maximized;
        }
        else
        {
            // cạnh phải cửa sổ chính, không vượt vùng làm việc
            int ownerRight = owner.Position.X + (int)(owner.Bounds.Width * sc2);
            int x = Math.Max(wa.X, Math.Min(ownerRight - pw / 2, wa.X + wa.Width - pw));
            Position = new PixelPoint(x, wa.Y + 40);
        }
        _normX = Position.X; _normY = Position.Y; _normW = w; _normH = h;
    }

    static bool OnScreen(Screens screens, int x, int y, double w, double h)
    {
        foreach (var s in screens.All)
        {
            var wa = s.WorkingArea;
            int pw = (int)(w * s.Scaling), ph = (int)(h * s.Scaling);
            int ox = Math.Min(x + pw, wa.X + wa.Width) - Math.Max(x, wa.X);
            int oy = Math.Min(y + ph, wa.Y + wa.Height) - Math.Max(y, wa.Y);
            if (ox >= 100 && oy >= 50) return true;
        }
        return false;
    }
}
