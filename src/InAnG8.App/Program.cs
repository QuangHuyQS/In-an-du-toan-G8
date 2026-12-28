using Avalonia;
using System;
using InAnG8.App.Services;

namespace InAnG8.App;

class Program
{
    // Initialization code. Don't use any Avalonia, third-party APIs or any
    // SynchronizationContext-reliant code before AppMain is called: things aren't initialized
    // yet and stuff might break.
    [STAThread]
    public static void Main(string[] args)
    {
        NhatKyFile.BatDau(DungCard ? "card màn hình" : "CPU");
        BuildAvaloniaApp().StartWithClassicDesktopLifetime(args);
        NhatKyFile.KetThuc();
    }

    /// <summary>INAN-F30: mặc định vẽ bằng CPU – không đụng driver card màn hình (có máy driver sập lúc đang in: nháy màn hình,
    /// sai độ phân giải). Đặt biến môi trường INAN_GPU=1 để vẽ bằng card như trước.</summary>
    static bool DungCard => Environment.GetEnvironmentVariable("INAN_GPU") == "1";

    // Avalonia configuration, don't remove; also used by visual designer.
    public static AppBuilder BuildAvaloniaApp()
        => AppBuilder.Configure<App>()
            .UsePlatformDetect()
            .With(DungCard ? new Win32PlatformOptions() : new Win32PlatformOptions
            {
                RenderingMode = new[] { Win32RenderingMode.Software },
                CompositionMode = new[] { Win32CompositionMode.RedirectionSurface },
            })
#if DEBUG
            .WithDeveloperTools()
#endif
            .WithInterFont()
            .LogToTrace();
}
