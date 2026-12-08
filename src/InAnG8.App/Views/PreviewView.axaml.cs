using System;
using Avalonia.Controls;
using Avalonia.Controls.Primitives;
using Avalonia.Input;
using Avalonia.Interactivity;
using InAnG8.App.ViewModels;

namespace InAnG8.App.Views;

public partial class PreviewView : UserControl
{
    double _zoom = 1.0;
    bool _fit = true;

    public PreviewView()
    {
        InitializeComponent();
        DataContextChanged += OnDataContextChanged;
    }

    PreviewViewModel? Vm => DataContext as PreviewViewModel;

    /// <summary>Nút ⧉ / ⇲ (tách / gắn xem trước, dùng chung 2 tab – MainWindow lo).</summary>
    public event Action? FloatRequested;
    /// <summary>Nút » thu gọn vùng xem trước.</summary>
    public event Action? CollapseRequested;

    void OnFloatClick(object? sender, RoutedEventArgs e) => FloatRequested?.Invoke();
    void OnCollapseClick(object? sender, RoutedEventArgs e) => CollapseRequested?.Invoke();

    /// <summary>Đổi chữ nút khi xem trước đang nổi / đang gắn.</summary>
    public void SetFloating(bool floating)
    {
        PreviewFloatButton.Content = floating ? "⇲" : "⧉";
        ToolTip.SetTip(PreviewFloatButton, floating ? "Gắn xem trước lại vào cửa sổ chính (F9)" : "Tách xem trước ra cửa sổ riêng / màn hình 2 (F9)");
        PreviewCollapseButton.IsVisible = !floating;
    }

    void OnDataContextChanged(object? sender, EventArgs e)
    {
        ApplyZoom();
    }

    void OnZoomInClick(object? sender, RoutedEventArgs e)
    {
        if (Vm?.Page == null) return;
        _fit = false;
        _zoom = Math.Min(3.0, _zoom + 0.2);
        ApplyZoom();
    }

    void OnZoomOutClick(object? sender, RoutedEventArgs e)
    {
        if (Vm?.Page == null) return;
        _fit = false;
        _zoom = Math.Max(0.4, _zoom - 0.2);
        ApplyZoom();
    }

    void OnZoomFitClick(object? sender, RoutedEventArgs e)
    {
        _fit = true;
        _zoom = 1.0;
        ApplyZoom();
    }

    void ApplyZoom()
    {
        if (_fit || Vm?.Page == null)
        {
            PageScroll.HorizontalScrollBarVisibility = ScrollBarVisibility.Disabled;
            PageScroll.VerticalScrollBarVisibility = ScrollBarVisibility.Disabled;
            PageImage.Width = double.NaN;
            FitButton.Content = "Vừa";
            return;
        }

        PageScroll.HorizontalScrollBarVisibility = ScrollBarVisibility.Auto;
        PageScroll.VerticalScrollBarVisibility = ScrollBarVisibility.Auto;
        PageImage.Width = Vm.Page.Size.Width * _zoom;
        FitButton.Content = $"{Math.Round(_zoom * 100)}%";
    }

    void OnPreviewKeyDown(object? sender, KeyEventArgs e)
    {
        if (Vm == null) return;
        if (e.Key is Key.Left or Key.PageUp)
        {
            Vm.PrevPage();
            e.Handled = true;
        }
        else if (e.Key is Key.Right or Key.PageDown)
        {
            Vm.NextPage();
            e.Handled = true;
        }
    }
}
