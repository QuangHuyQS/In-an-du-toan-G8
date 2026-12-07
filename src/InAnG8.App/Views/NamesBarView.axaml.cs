using System;
using System.Linq;
using Avalonia;
using Avalonia.Controls;
using Avalonia.Data.Converters;
using Avalonia.Interactivity;
using Avalonia.VisualTree;
using InAnG8.App.Services;
using InAnG8.App.ViewModels;

namespace InAnG8.App.Views;

public partial class NamesBarView : UserControl
{
    const double WideThreshold = 1200;

    public static readonly IMultiValueConverter NameTipConverter =
        new FuncMultiValueConverter<string?, string?>(vals =>
        {
            string? val = null;
            string? hint = null;
            int idx = 0;
            foreach (var v in vals)
            {
                if (idx == 0) val = v;
                else if (idx == 1) hint = v;
                idx++;
            }
            return !string.IsNullOrWhiteSpace(val) ? val : hint;
        });

    bool _collapsed;
    bool _isNarrow;
    UiPrefs? _prefs;

    public event Action? ConflictRequested;

    public NamesBarView()
    {
        InitializeComponent();
        SizeChanged += OnBarSizeChanged;
    }

    public void LoadLayout(UiPrefs prefs)
    {
        _prefs = prefs;
        _collapsed = prefs.Get("names.collapsed") is { } v && v >= 0.5;
        ApplyCollapsedState();
    }

    public void SaveLayout(UiPrefs prefs)
    {
        _prefs = prefs;
        prefs.Set("names.collapsed", _collapsed ? 1 : 0);
    }

    public void ResetLayout()
    {
        _collapsed = false;
        ApplyCollapsedState();
        _prefs?.Set("names.collapsed", 0);
    }

    void OnToggleCollapseClick(object? sender, RoutedEventArgs e)
    {
        _collapsed = !_collapsed;
        ApplyCollapsedState();
        _prefs?.Set("names.collapsed", _collapsed ? 1 : 0);
    }

    void ApplyCollapsedState()
    {
        bool expanded = !_collapsed;
        CollapseGlyph.Text = expanded ? "▾" : "▸";
        InputsGrid.IsVisible = expanded;
        NameTakeButton.IsVisible = expanded;
        NameClearButton.IsVisible = expanded;
        NoteLine.IsVisible = expanded;
        ApplyResponsiveLayout();
    }

    void OnBarSizeChanged(object? sender, SizeChangedEventArgs e)
    {
        bool narrow = e.NewSize.Width > 0 && e.NewSize.Width < WideThreshold;
        if (narrow == _isNarrow) return;
        _isNarrow = narrow;
        ApplyResponsiveLayout();
    }

    void ApplyResponsiveLayout()
    {
        if (_collapsed || !_isNarrow)
        {
            Grid.SetRow(InputsGrid, 0);
            Grid.SetColumn(InputsGrid, 1);
            Grid.SetColumnSpan(InputsGrid, 1);
            InputsGrid.Margin = new Thickness(10, 0, 10, 0);
        }
        else
        {
            Grid.SetRow(InputsGrid, 1);
            Grid.SetColumn(InputsGrid, 0);
            Grid.SetColumnSpan(InputsGrid, 3);
            InputsGrid.Margin = new Thickness(0, 6, 0, 0);
        }
    }

    void OnConflictButtonClick(object? sender, RoutedEventArgs e) => ConflictRequested?.Invoke();
}
