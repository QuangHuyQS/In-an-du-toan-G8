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
var keep = new[] { "da_chao.txt", "bo_cuc.txt", "may_in_nen.txt", "ten_tren_ban_in.txt", "luu_excel.txt" }.ToDictionary(f => f, f => File.Exists(Path.Combine(appData, f)) ? File.ReadAllBytes(Path.Combine(appData, f)) : null);
void Pump(int ms = 300) { var e = DateTime.Now.AddMilliseconds(ms); while (DateTime.Now < e) { Dispatcher.UIThread.RunJobs(); Thread.Sleep(15); } }
void WaitT(Task t) { while (!t.IsCompleted) { Dispatcher.UIThread.RunJobs(); Thread.Sleep(20); } Pump(); }
try
{
    if (Environment.GetEnvironmentVariable("INAN_CHUP_P6") == "1") { ChupP6(); return; }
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

// ---- P6: tách vùng ra cửa sổ riêng / thu gọn / co kéo (INAN_CHUP_P6=1) ----
void ChupP6()
{
    foreach (var f in new[] { "da_chao.txt", "bo_cuc.txt", "ten_tren_ban_in.txt" }) try { File.Delete(Path.Combine(appData, f)); } catch { }
    foreach (var theme in new[] { "sang", "toi" })
    {
        Application.Current!.RequestedThemeVariant = theme == "toi" ? ThemeVariant.Dark : ThemeVariant.Light;
        var w = new MainWindow { Width = 1400, Height = 850 }; w.Show(); Pump(600);
        var vm = (MainViewModel)w.DataContext!;
        vm.DismissWelcome(); Pump();
        void ShotW(Window win, string name) { Pump(); win.CaptureRenderedFrame()!.Save(Path.Combine(outDir, $"{theme}_{name}.png")); Console.WriteLine($"{theme}_{name} {win.Bounds.Width}x{win.Bounds.Height}"); }
        void Shot(string name) => ShotW(w, name);
        T Find<T>(Visual root, string name) where T : Control => root.GetVisualDescendants().OfType<T>().First(c => c.Name == name);
        void Key(Avalonia.Input.Key k) { w.RaiseEvent(new Avalonia.Input.KeyEventArgs { RoutedEvent = Avalonia.Input.InputElement.KeyDownEvent, Key = k, Source = w }); Pump(); }
        void Click(Visual root, string name) { Find<Button>(root, name).RaiseEvent(new Avalonia.Interactivity.RoutedEventArgs(Button.ClickEvent)); Pump(400); }
        var tab1 = w.GetVisualDescendants().OfType<InAnG8.App.Views.Tab1View>().First();
        WaitT(vm.Tab1.AddPathsAsync(new[] { test5 }));
        vm.Tab1.Selected = vm.Tab1.Files.First(f => f.Name.StartsWith("1. DT")); Pump();
        Shot("p6_01_mac_dinh");
        if (theme == "sang")
        {
            Click(w, "Tab1OptionsToggle");
            Shot("p6_02_thu_tuy_chon_chung");
            Click(w, "Tab1OptionsToggle");
        }
        // tách vùng giữa (thao tác)
        Click(w, "Tab1FloatM");
        var child = w.OwnedWindows.OfType<Window>().Last();
        Shot("p6_03_tach_giua_cua_so_chinh");
        ShotW(child, "p6_04_cua_so_giua");
        if (theme == "sang")
        {
            // «Lưu file Excel đã sửa khi in» – tab 1 (cửa sổ tách) + tab 2
            vm.Tab1.SaveXls.On = true; Pump();
            ShotW(child, "p6_13_luu_excel_tab1");
            vm.Tab1.SaveXls.Folder = @"D:\DU_TOAN\Excel da sua"; Pump();
            ShotW(child, "p6_14_luu_excel_tab1_chon_thu_muc");
            vm.Tab1.SaveXls.On = false; vm.Tab1.SaveXls.Folder = "";
            vm.TabIndex = 1; vm.Tab2.SaveXls.On = true; Pump(500);
            Shot("p6_15_luu_excel_tab2");
            vm.Tab2.SaveXls.On = false; vm.TabIndex = 0; Pump(400);
        }
        if (theme == "sang")
        {
            Key(Avalonia.Input.Key.F6);
            Shot("p6_05_thu_trai_F6");
            Key(Avalonia.Input.Key.F6);
            // thử giữ ≥ 1 vùng: thu trái + thu xem trước khi giữa đang tách
            Key(Avalonia.Input.Key.F6); Key(Avalonia.Input.Key.F8);
            Console.WriteLine("TRANG_THAI " + vm.Status);
            Key(Avalonia.Input.Key.F6);
            w.Width = 1000; Pump(600);
            Shot("p6_06_1000px_giua_dang_tach");
            w.Width = 1400; Pump(600);
            // phím trong cửa sổ con chuyển về cửa sổ chính (F7 trên vùng đang tách = gắn lại)
            child.RaiseEvent(new Avalonia.Input.KeyEventArgs { RoutedEvent = Avalonia.Input.InputElement.KeyDownEvent, Key = Avalonia.Input.Key.F7, Source = child }); Pump(500);
            Console.WriteLine("SAU_F7_TRONG_CUA_SO_CON con_mo=" + w.OwnedWindows.Count);
            Shot("p6_07_gan_lai");
            // xem trước nổi, đi theo tab
            Key(Avalonia.Input.Key.F9);
            var pw = w.OwnedWindows.OfType<Window>().Last();
            Shot("p6_08_xem_truoc_noi_cua_so_chinh");
            ShotW(pw, "p6_09_xem_truoc_noi_tab1");
            vm.TabIndex = 1; Pump(500);
            ShotW(pw, "p6_10_xem_truoc_noi_tab2");
            Shot("p6_11_tab2_khi_xem_truoc_noi");
            vm.TabIndex = 0; Pump(500);
            Key(Avalonia.Input.Key.F9);
            Console.WriteLine("SAU_F9 con_mo=" + w.OwnedWindows.Count);
            Key(Avalonia.Input.Key.F7);
            Shot("p6_12_thu_giua_F7");
            Key(Avalonia.Input.Key.F7);
            // nhớ bố cục: tách giữa rồi đóng app, mở lại phải tự tách
            Click(w, "Tab1FloatM");
            w.Close(); Pump(600);
            var w2 = new MainWindow { Width = 1400, Height = 850 }; w2.Show(); Pump(1200);
            Console.WriteLine("MO_LAI con_mo=" + w2.OwnedWindows.Count + " tieu_de=" + string.Join(" | ", w2.OwnedWindows.Select(o => o.Title)));
            w2.Close(); Pump(600);
            try { File.Delete(Path.Combine(appData, "bo_cuc.txt")); } catch { }
        }
        else { w.Close(); Pump(500); }
    }
}
