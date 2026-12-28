using Avalonia;
using Avalonia.Controls.ApplicationLifetimes;
using Avalonia.Markup.Xaml;

namespace InAnG8.App;

public partial class App : Application
{
    public override void Initialize()
    {
        AvaloniaXamlLoader.Load(this);
    }

    public override void OnFrameworkInitializationCompleted()
    {
        if (ApplicationLifetime is IClassicDesktopStyleApplicationLifetime desktop)
        {
            // INAN-F30: lỗi trên luồng giao diện → ghi nhật ký, app chạy tiếp
            Avalonia.Threading.Dispatcher.UIThread.UnhandledException += (_, e) => { Services.NhatKyFile.Ghi("!! Lỗi giao diện: " + e.Exception); e.Handled = true; };
            desktop.MainWindow = new MainWindow();
        }

        base.OnFrameworkInitializationCompleted();
    }
}