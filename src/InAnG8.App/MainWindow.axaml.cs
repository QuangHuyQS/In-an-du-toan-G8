using System;
using System.Collections.Generic;
using System.Collections.Specialized;
using System.ComponentModel;
using System.Linq;
using Avalonia;
using Avalonia.Controls;
using Avalonia.Input;
using Avalonia.Interactivity;
using Avalonia.Platform;
using Avalonia.Threading;
using Avalonia.VisualTree;
using InAnG8.App.ViewModels;

namespace InAnG8.App;

public partial class MainWindow : Window
{
    const double DefaultWidth = 1400;
    const double DefaultHeight = 850;
    const double DefaultLogHeight = 150;
    const double MinMainHeight = 440;
    const double MinLogHeight = 80;

    readonly MainViewModel _vm;
    double _logHeight = DefaultLogHeight;
    double _normalW = DefaultWidth;
    double _normalH = DefaultHeight;
    int? _normalX;
    int? _normalY;

    public MainWindow()
    {
        InitializeComponent();
        _vm = new MainViewModel();
        DataContext = _vm;

        LoadLayout();

        _vm.Log.CollectionChanged += OnLogChanged;
        _vm.PropertyChanged += OnVmPropertyChanged;
        _vm.Names.PropertyChanged += OnNamesPropertyChanged;
        NamesBarControl.ConflictRequested += OpenConflictOverlay;
        RootGrid.SizeChanged += OnRootGridSizeChanged;
        PositionChanged += OnWindowPositionChanged;
        SizeChanged += OnWindowSizeChanged;
        Closed += OnWindowClosed;
        AddHandler(KeyDownEvent, OnWindowKeyDown, RoutingStrategies.Tunnel);
    }

    void OnToggleGuideClick(object? sender, RoutedEventArgs e)
    {
        var show = !LibreGuideDetail.IsVisible;
        LibreGuideDetail.IsVisible = show;
        ToggleGuideBtn.Content = show ? "Thu gọn" : "Xem hướng dẫn";
    }

    void OnLogSplitterDoubleTapped(object? sender, TappedEventArgs e)
    {
        if (!_vm.LogVisible) return;
        _logHeight = DefaultLogHeight;
        UpdateLogBounds();
        RootGrid.RowDefinitions[2].Height = new GridLength(_logHeight, GridUnitType.Pixel);
    }

    void OnResetLayoutClick(object? sender, RoutedEventArgs e)
    {
        _vm.ResetLayout();
        WindowState = WindowState.Normal;
        Width = DefaultWidth;
        Height = DefaultHeight;
        _normalW = DefaultWidth;
        _normalH = DefaultHeight;

        NamesBarControl.ResetLayout();
        Tab1ViewControl.ResetSplitters();
        Tab2ViewControl.ResetSplitters();

        _logHeight = DefaultLogHeight;
        if (_vm.LogVisible)
        {
            UpdateLogBounds();
            RootGrid.RowDefinitions[2].Height = new GridLength(_logHeight, GridUnitType.Pixel);
        }
    }

    void LoadLayout()
    {
        var prefs = _vm.Layout;

        if (prefs.Get("win.w") is { } w && w >= MinWidth) _normalW = w;
        if (prefs.Get("win.h") is { } h && h >= MinHeight) _normalH = h;
        Width = _normalW;
        Height = _normalH;

        if (prefs.Get("win.x") is { } x && prefs.Get("win.y") is { } y)
        {
            int ix = (int)Math.Round(x);
            int iy = (int)Math.Round(y);
            int iw = (int)Math.Round(_normalW);
            int ih = (int)Math.Round(_normalH);
            if (IsRectOnAnyScreen(Screens.All, ix, iy, iw, ih))
            {
                WindowStartupLocation = WindowStartupLocation.Manual;
                Position = new PixelPoint(ix, iy);
                _normalX = ix;
                _normalY = iy;
            }
            else
            {
                WindowStartupLocation = WindowStartupLocation.CenterScreen;
            }
        }

        if (prefs.Get("win.max") is { } max && max >= 0.5)
            WindowState = WindowState.Maximized;

        if (prefs.Get("log.h") is { } lh && lh >= MinLogHeight)
            _logHeight = lh;

        if (prefs.Get("tab") is { } tab)
            _vm.TabIndex = (int)Math.Round(tab);

        NamesBarControl.LoadLayout(prefs);
        Tab1ViewControl.LoadLayout(prefs);
        Tab2ViewControl.LoadLayout(prefs);
    }

    void SaveLayout()
    {
        var prefs = _vm.Layout;
        bool isMax = WindowState == WindowState.Maximized;
        prefs.Set("win.max", isMax ? 1 : 0);
        prefs.Set("win.w", Math.Max(MinWidth, _normalW));
        prefs.Set("win.h", Math.Max(MinHeight, _normalH));
        if (_normalX.HasValue && _normalY.HasValue)
        {
            prefs.Set("win.x", _normalX.Value);
            prefs.Set("win.y", _normalY.Value);
        }

        if (_vm.LogVisible)
        {
            var logRow = RootGrid.RowDefinitions[2];
            if (logRow.Height.IsAbsolute && logRow.Height.Value >= MinLogHeight)
                _logHeight = logRow.Height.Value;
        }
        prefs.Set("log.h", Math.Max(MinLogHeight, _logHeight));
        prefs.Set("tab", _vm.TabIndex);

        NamesBarControl.SaveLayout(prefs);
        Tab1ViewControl.SaveLayout(prefs);
        Tab2ViewControl.SaveLayout(prefs);
    }

    static bool IsRectOnAnyScreen(IReadOnlyList<Screen> screens, int x, int y, int w, int h)
    {
        foreach (var s in screens)
        {
            var wa = s.WorkingArea;
            int ox = Math.Min(x + w, wa.X + wa.Width) - Math.Max(x, wa.X);
            int oy = Math.Min(y + h, wa.Y + wa.Height) - Math.Max(y, wa.Y);
            if (ox >= 100 && oy >= 50) return true;
        }
        return false;
    }

    void OnWindowPositionChanged(object? sender, PixelPointEventArgs e)
    {
        if (WindowState == WindowState.Normal)
        {
            _normalX = e.Point.X;
            _normalY = e.Point.Y;
        }
    }

    void OnWindowSizeChanged(object? sender, SizeChangedEventArgs e)
    {
        if (WindowState == WindowState.Normal && e.NewSize.Width >= MinWidth && e.NewSize.Height >= MinHeight)
        {
            _normalW = e.NewSize.Width;
            _normalH = e.NewSize.Height;
        }
    }

    bool IsTypingOrComboOpen(object? source)
    {
        if (FocusManager?.GetFocusedElement() is Visual focused &&
            focused.FindAncestorOfType<TextBox>(includeSelf: true) is { IsReadOnly: false })
            return true;

        if (source is Visual src &&
            src.FindAncestorOfType<TextBox>(includeSelf: true) is { IsReadOnly: false })
            return true;

        return this.GetVisualDescendants().OfType<ComboBox>().Any(c => c.IsDropDownOpen);
    }

    void OnWindowKeyDown(object? sender, KeyEventArgs e)
    {
        if (_vm.ShowWelcome)
        {
            if (e.Key is Key.Escape or Key.Enter && e.KeyModifiers == KeyModifiers.None)
            {
                _vm.DismissWelcome();
                e.Handled = true;
            }
            return;
        }

        if (ConflictOverlay.IsVisible)
        {
            if (e.Key == Key.Escape && e.KeyModifiers == KeyModifiers.None)
            {
                CloseConflictOverlay();
                e.Handled = true;
            }
            return;
        }

        if (IsTypingOrComboOpen(e.Source)) return;

        if (e.KeyModifiers == KeyModifiers.Control)
        {
            switch (e.Key)
            {
                case Key.D1:
                case Key.NumPad1:
                    _vm.TabIndex = 0;
                    e.Handled = true;
                    break;
                case Key.D2:
                case Key.NumPad2:
                    _vm.TabIndex = 1;
                    e.Handled = true;
                    break;
                case Key.O:
                    if (_vm.TabIndex == 0) _ = Tab1ViewControl.OpenAddFilesAsync();
                    else _ = Tab2ViewControl.OpenBrowseSumFileAsync();
                    e.Handled = true;
                    break;
                case Key.Enter:
                    if (_vm.TabIndex == 0)
                    {
                        if (_vm.Tab1.CanExport) _ = _vm.Tab1.ExportAsync();
                    }
                    else
                    {
                        if (_vm.Tab2.CanExport) _ = _vm.Tab2.ExportAsync();
                    }
                    e.Handled = true;
                    break;
                case Key.L:
                    _vm.ToggleLog();
                    e.Handled = true;
                    break;
            }
            return;
        }

        if (e.KeyModifiers != KeyModifiers.None) return;

        switch (e.Key)
        {
            case Key.F5:
                if (_vm.TabIndex == 0)
                {
                    if (_vm.Tab1.CanPreview) _ = _vm.Tab1.PreviewSelectedAsync();
                }
                else
                {
                    if (_vm.Tab2.CanPreview) _ = _vm.Tab2.PreviewSelectedAsync();
                }
                e.Handled = true;
                break;
            case Key.Escape:
                if (_vm.TabIndex == 0 && _vm.Tab1.Exporting)
                {
                    _vm.Tab1.Stop();
                    e.Handled = true;
                }
                else if (_vm.TabIndex == 1 && _vm.Tab2.Busy)
                {
                    _vm.Tab2.Stop();
                    e.Handled = true;
                }
                break;
            case Key.Delete:
                if (_vm.TabIndex == 0 && _vm.Tab1.HasSelected && !_vm.Tab1.Exporting)
                {
                    _vm.Tab1.RemoveSelected();
                    e.Handled = true;
                }
                break;
            case Key.PageUp:
                (_vm.TabIndex == 0 ? _vm.Tab1.Preview : _vm.Tab2.Preview).PrevPage();
                e.Handled = true;
                break;
            case Key.PageDown:
                (_vm.TabIndex == 0 ? _vm.Tab1.Preview : _vm.Tab2.Preview).NextPage();
                e.Handled = true;
                break;
            case Key.F1:
                _vm.OpenWelcome();
                e.Handled = true;
                break;
        }
    }

    void OnRootGridSizeChanged(object? sender, SizeChangedEventArgs e)
    {
        UpdateLogBounds();
    }

    void UpdateLogBounds()
    {
        if (!_vm.LogVisible) return;
        if (RootGrid.Bounds.Height <= 0) return;

        var logRow = RootGrid.RowDefinitions[2];
        var statusH = StatusBorder.Bounds.Height > 0 ? StatusBorder.Bounds.Height : 38;
        const double splitterH = 6;
        var maxLog = Math.Max(MinLogHeight, RootGrid.Bounds.Height - MinMainHeight - splitterH - statusH);
        logRow.MaxHeight = maxLog;
    }

    void OnVmPropertyChanged(object? sender, PropertyChangedEventArgs e)
    {
        if (e.PropertyName != nameof(MainViewModel.LogVisible)) return;

        var logRow = RootGrid.RowDefinitions[2];
        if (_vm.LogVisible)
        {
            logRow.MinHeight = MinLogHeight;
            UpdateLogBounds();
            logRow.Height = new GridLength(_logHeight, GridUnitType.Pixel);
        }
        else
        {
            if (logRow.Height.IsAbsolute && logRow.Height.Value >= 60)
                _logHeight = logRow.Height.Value;
            logRow.MinHeight = 0;
            logRow.MaxHeight = double.PositiveInfinity;
            logRow.Height = new GridLength(0, GridUnitType.Pixel);
        }
    }

    void OnLogChanged(object? sender, NotifyCollectionChangedEventArgs e)
    {
        if (_vm.Log.Count > 0 && _vm.LogVisible)
            Dispatcher.UIThread.Post(() => LogList.ScrollIntoView(_vm.Log[^1]));
    }

    void OpenConflictOverlay()
    {
        if (!_vm.Names.HasConflicts) return;
        ConflictOverlay.IsVisible = true;
    }

    void CloseConflictOverlay() => ConflictOverlay.IsVisible = false;

    void OnConflictCloseClick(object? sender, RoutedEventArgs e) => CloseConflictOverlay();

    void OnConflictBackdropPressed(object? sender, PointerPressedEventArgs e)
    {
        if (ReferenceEquals(e.Source, ConflictOverlay))
            CloseConflictOverlay();
    }

    void OnConflictFileClick(object? sender, RoutedEventArgs e)
    {
        if (sender is not Control { Tag: FileEntry fe } ctrl) return;
        var group = ctrl.GetVisualAncestors()
            .Select(v => v.DataContext)
            .OfType<NameGroup>()
            .FirstOrDefault();
        if (group == null) return;

        group.SelectFile(fe);
        CloseConflictOverlay();
    }

    void OnNamesPropertyChanged(object? sender, PropertyChangedEventArgs e)
    {
        if (e.PropertyName == nameof(NamesViewModel.HasConflicts) && !_vm.Names.HasConflicts)
            CloseConflictOverlay();
    }

    void OnWindowClosed(object? sender, EventArgs e)
    {
        SaveLayout();
        _vm.Log.CollectionChanged -= OnLogChanged;
        _vm.PropertyChanged -= OnVmPropertyChanged;
        _vm.Names.PropertyChanged -= OnNamesPropertyChanged;
        NamesBarControl.ConflictRequested -= OpenConflictOverlay;
        RootGrid.SizeChanged -= OnRootGridSizeChanged;
        PositionChanged -= OnWindowPositionChanged;
        SizeChanged -= OnWindowSizeChanged;
        RemoveHandler(KeyDownEvent, OnWindowKeyDown);
        _vm.Dispose();
    }
}
