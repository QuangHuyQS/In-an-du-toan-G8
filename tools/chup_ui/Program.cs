// Chụp nhanh các trạng thái giao diện (nền sáng + tối) để soát tương phản – không in, không đụng máy in nền.
// dotnet run --project tools\chup_ui -- <thư mục ảnh> <thư mục test5> <file tổng>
using Avalonia;
using Avalonia.Controls;
using Avalonia.Headless;
using Avalonia.Styling;
using Avalonia.Threading;
using Avalonia.VisualTree;
using InAnG8.App;
using InAnG8.App.ViewModels;

var outDir = args[0]; Directory.CreateDirectory(outDir);
var test5 = Path.GetFullPath(args[1]); var thc = Path.GetFullPath(args[2]);
AppBuilder.Configure<App>().UseSkia().UseHeadless(new AvaloniaHeadlessPlatformOptions { UseHeadlessDrawing = false }).SetupWithoutStarting();
var appData = Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.ApplicationData), "InAnG8");
var keep = new[] { "da_chao.txt", "bo_cuc.txt", "may_in_nen.txt", "ten_tren_ban_in.txt" }.ToDictionary(f => f, f => File.Exists(Path.Combine(appData, f)) ? File.ReadAllBytes(Path.Combine(appData, f)) : null);
void Pump(int ms = 300) { var e = DateTime.Now.AddMilliseconds(ms); while (DateTime.Now < e) { Dispatcher.UIThread.RunJobs(); Thread.Sleep(15); } }
void WaitT(Task t) { while (!t.IsCompleted) { Dispatcher.UIThread.RunJobs(); Thread.Sleep(20); } Pump(); }
try
{
    foreach (var theme in new[] { "sang", "toi" })
    {
        foreach (var f in new[] { "da_chao.txt", "bo_cuc.txt", "ten_tren_ban_in.txt" }) try { File.Delete(Path.Combine(appData, f)); } catch { }
        Application.Current!.RequestedThemeVariant = theme == "toi" ? ThemeVariant.Dark : ThemeVariant.Light;
        var w = new MainWindow { Width = 1400, Height = 850 }; w.Show(); Pump(600);
        var vm = (MainViewModel)w.DataContext!;
        void Shot(string name) { Pump(); w.CaptureRenderedFrame()!.Save(Path.Combine(outDir, $"{theme}_{name}.png")); Console.WriteLine($"{theme}_{name}"); }
        Shot("01_man_chao");
        vm.DismissWelcome(); Pump();
        Shot("02_tab1_trong");
        WaitT(vm.Tab1.AddPathsAsync(new[] { test5 }));
        vm.Tab1.Selected = vm.Tab1.Files.First(f => f.Name.StartsWith("1d")); Pump();
        Shot("03_tab1_co_file");
        vm.LogVisible = true; Pump();
        Shot("04_tab1_nhat_ky");
        vm.LogVisible = false;
        // ---- P5: tên trên bản in ----
        T Find<T>(string name) where T : Control => w.GetVisualDescendants().OfType<T>().First(c => c.Name == name);
        var conf = Find<Button>("NameConflictButton");
        conf.RaiseEvent(new Avalonia.Interactivity.RoutedEventArgs(Button.ClickEvent)); Pump(500);
        Shot("07_lech_ten");
        Find<Button>("ConflictCloseButton").RaiseEvent(new Avalonia.Interactivity.RoutedEventArgs(Button.ClickEvent)); Pump();
        var txl = vm.Tab1.Files.First(f => f.Name.StartsWith("1. DT"));
        vm.Tab1.Selected = txl; Pump();
        txl.Hms[1].TenMoi = "Nhà để xe (tên mới)"; Pump();
        Shot("08_tab1_doi_ten_hm");
        var exp = w.GetVisualDescendants().OfType<Expander>().FirstOrDefault(c => c.Name == "FileNamesExpander");
        if (exp != null) exp.IsExpanded = true;
        txl.CongTrinhRieng = "CÔNG TRÌNH GHI ĐÈ RIÊNG FILE NÀY"; Pump();
        Shot("09_tab1_ghi_de_file");
        var f1 = vm.Tab1.Files.First(f => f.Name.StartsWith("9.2b"));
        vm.Tab1.Selected = f1; Pump();
        f1.HmTen1 = "Thoát nước mưa (tên mới)"; Pump();
        Shot("10_tab1_1hm_doi_ten");
        if (Environment.GetEnvironmentVariable("INAN_CHUP_IN") == "1" && theme == "sang")
        {
            // in thật qua giao diện (máy in nền đang chọn): tên chung + đổi tên HM file 1 HM → bản xem trước
            vm.Names.DuAn = "DỰ ÁN THỬ GIAO DIỆN"; f1.DuAnRieng = ""; Pump();
            WaitT(vm.Tab1.PreviewSelectedAsync());
            Console.WriteLine("XEM_TRUOC " + vm.HostText + " | " + string.Join(" | ", (List<string>)f1.GetType().GetProperty("PreviewPdfs", System.Reflection.BindingFlags.NonPublic | System.Reflection.BindingFlags.Instance)!.GetValue(f1)!));
        }
        vm.Names.CongTrinh = "HẠ TẦNG KỸ THUẬT KHU TÁI ĐỊNH CƯ (TÊN CHUNG THỬ)"; Pump();
        Shot("11_ten_chung");
        w.Width = 1000; Pump(600);
        Shot("12_ten_chung_1000px");
        w.Width = 1400; Pump(600);
        vm.TabIndex = 1; Pump();
        Shot("05_tab2_trong");
        var t2 = vm.Tab2; t2.CanOpen = p => p.StartsWith(Path.GetDirectoryName(thc)!, StringComparison.OrdinalIgnoreCase);
        WaitT(t2.LoadSumAsync(thc));
        var end = DateTime.Now.AddSeconds(300); while (t2.Busy && DateTime.Now < end) { Dispatcher.UIThread.RunJobs(); Thread.Sleep(30); }
        Pump(500);
        Shot("06_tab2_da_quet");
        w.Close(); Pump(500);
    }
}
finally
{
    foreach (var (f, data) in keep)
        try { var fp = Path.Combine(appData, f); if (data != null) File.WriteAllBytes(fp, data); else File.Delete(fp); } catch { }
}
Console.WriteLine("xong");
