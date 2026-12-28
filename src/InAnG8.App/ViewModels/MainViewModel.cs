using System;
using System.Collections.ObjectModel;
using System.Diagnostics;
using System.Linq;
using InAnG8.App.Services;
using InAnG8.Core.Hosts;

namespace InAnG8.App.ViewModels;

/// <summary>Cửa sổ chính: 2 tab + thanh trạng thái + tiến độ + nhật ký. Giữ 1 luồng in (Excel) dùng chung.</summary>
public sealed class MainViewModel : VmBase, IDisposable
{
    string _status = "Sẵn sàng.";
    bool _progressVisible;
    double _progress, _progressMax = 1;
    bool _logVisible;

    public MainViewModel()
    {
        _hostChoice = LoadHostChoice();
        Worker = new PrintWorker(() => throw new InvalidOperationException("Chưa có máy in nền."));
        RecheckHosts();
        Tab1 = new Tab1ViewModel(this);
        Tab2 = new Tab2ViewModel(this);
        Names = new NamesViewModel(this);
    }

    /// <summary>«Tên trên bản in» dùng chung 2 tab (dự án / công trình chung, bảng tên lệch).</summary>
    public NamesViewModel Names { get; }

    public Tab1ViewModel Tab1 { get; }
    public Tab2ViewModel Tab2 { get; }
    internal PrintWorker Worker { get; }

    // ---------------- P2: màn chào, video, bố cục, phiên bản ----------------
    static readonly string AppDataDir = System.IO.Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.ApplicationData), "InAnG8");
    static string WelcomeFlag => System.IO.Path.Combine(AppDataDir, "da_chao.txt");
    bool _showWelcome = !System.IO.File.Exists(WelcomeFlag);
    int _tabIndex;

    /// <summary>Bố cục đã lưu (cửa sổ, thanh chia, cột). View đọc khi mở, ghi khi đóng; MainViewModel.Dispose lưu tệp.</summary>
    public UiPrefs Layout { get; } = new();

    /// <summary>Hiện màn chào (lần đầu mở app; hoặc khi bấm «Giới thiệu / Hướng dẫn»).</summary>
    public bool ShowWelcome { get => _showWelcome; set => Set(ref _showWelcome, value); }
    /// <summary>Đóng màn chào; lần sau mở app không hiện nữa.</summary>
    public void DismissWelcome()
    {
        ShowWelcome = false;
        try { System.IO.Directory.CreateDirectory(AppDataDir); System.IO.File.WriteAllText(WelcomeFlag, DateTime.Now.ToString("s")); } catch { }
    }
    public void OpenWelcome() => ShowWelcome = true;

    /// <summary>Video hướng dẫn cài kèm (thư mục Video cạnh app), null nếu không có.</summary>
    public string? VideoPath
    {
        get
        {
            try
            {
                var d = System.IO.Path.Combine(AppContext.BaseDirectory, "Video");
                return System.IO.Directory.Exists(d) ? System.IO.Directory.GetFiles(d, "*.mp4").OrderBy(f => f).FirstOrDefault() : null;
            }
            catch { return null; }
        }
    }
    public bool HasVideo => VideoPath != null;
    public void OpenVideo() { if (VideoPath is { } p) OpenFile(p); }

    /// <summary>"Bản 8.26.1204" (theo phiên bản tệp của bộ cài; chạy từ mã nguồn thì "Bản 8 (dev)").</summary>
    public string AppVersion
    {
        get
        {
            var v = typeof(MainViewModel).Assembly.GetName().Version;
            return v is { Major: 8, Minor: > 0 } ? $"Bản {v.Major}.{v.Minor}.{v.Build}" + (v.Revision > 0 ? "." + v.Revision : "") : "Bản 8 (dev)";
        }
    }

    /// <summary>Dòng bản quyền (màn chào, menu «?», bộ cài, LICENSE).</summary>
    public const string Copyright = "Bản quyền © 2026 Nguyễn Quang Huy – ĐT 0969087360";
    public string CopyrightText => Copyright;

    /// <summary>Tab đang mở: 0 = Theo file dự toán, 1 = Theo file tổng (phím tắt Ctrl+1 / Ctrl+2).</summary>
    public int TabIndex { get => _tabIndex; set { if (Set(ref _tabIndex, Math.Clamp(value, 0, 1))) Names?.RefreshHint(); } }

    /// <summary>Bố cục mặc định: xóa bố cục đã lưu (View tự đặt lại kích thước gốc).</summary>
    public void ResetLayout() { Layout.Clear(); Layout.Save(); }

    // ---------------- máy in nền (T042) ----------------
    int _hostChoice;
    string _hostText = "";
    bool _hostAvailable, _showLibreGuide;
    string _hostNote = "", _fontWarning = "";
    HostInfo _excel = new(HostKind.Excel, false, null, ""), _libre = new(HostKind.LibreOffice, false, null, "");

    /// <summary>Danh sách chọn máy in nền (ComboBox).</summary>
    public string[] HostChoices { get; } = { "Tự chọn (Excel nếu có, không thì LibreOffice)", "Microsoft Excel", "LibreOffice" };
    /// <summary>0 = tự chọn, 1 = Excel, 2 = LibreOffice. Đổi → tắt máy cũ, lưu lựa chọn.</summary>
    public int HostChoice
    {
        get => _hostChoice;
        set { if (value < 0 || value > 2 || value == _hostChoice) return; _hostChoice = value; Raise(); SaveHostChoice(value); ApplyHost(); }
    }
    /// <summary>"Đang dùng: Microsoft Excel" (góc thanh trạng thái).</summary>
    public string HostText { get => _hostText; private set => Set(ref _hostText, value); }
    /// <summary>Có máy in nền dùng được (Excel hoặc LO theo lựa chọn).</summary>
    public bool HostAvailable { get => _hostAvailable; private set => Set(ref _hostAvailable, value); }
    /// <summary>Tình trạng từng máy in nền, vd "Excel: có · LibreOffice: không thấy".</summary>
    public string HostNote { get => _hostNote; private set => Set(ref _hostNote, value); }
    /// <summary>Hiện khung hướng dẫn cài LibreOffice (không có máy in nền, hoặc chọn LO mà máy chưa cài).</summary>
    public bool ShowLibreGuide { get => _showLibreGuide; private set => Set(ref _showLibreGuide, value); }
    /// <summary>Cảnh báo thiếu phông (rỗng = đủ).</summary>
    public string FontWarning { get => _fontWarning; private set => Set(ref _fontWarning, value); }
    public bool HasFontWarning => _fontWarning.Length > 0;

    public const string LibreDownloadUrl = "https://www.libreoffice.org/download/download-libreoffice/";
    public string LibreGuideText { get; } =
        "Máy chưa có Microsoft Excel hoặc LibreOffice để in.\n" +
        "Cài LibreOffice (miễn phí):\n" +
        "  1. Bấm «Tải LibreOffice» → tải bản «LibreOffice» mới nhất cho máy (Windows x86-64 / macOS / Linux).\n" +
        "  2. Chạy tệp cài, chọn «Typical / Thông thường», bấm Next đến hết.\n" +
        "  3. Quay lại đây bấm «Kiểm tra lại».\n" +
        "macOS: kéo LibreOffice vào thư mục Applications. Linux: sudo apt install libreoffice-calc (hoặc dnf).\n" +
        "Bản in dùng phông Times New Roman – máy Mac / Linux cần cài phông này để bản in giống Excel.";

    public void OpenLibreDownload() => OpenFile(LibreDownloadUrl);

    /// <summary>Dò lại Excel / LibreOffice / phông (nút «Kiểm tra lại»).</summary>
    public void RecheckHosts()
    {
        _excel = HostDetector.DetectExcel();
        _libre = HostDetector.DetectLibre();
        HostNote = "Excel: " + (_excel.Available ? "có" : "không thấy") + " · LibreOffice: " + (_libre.Available ? "có" : "không thấy");
        FontWarning = CheckFonts();
        Raise(nameof(HasFontWarning));
        ApplyHost();
    }

    /// <summary>Máy in nền sẽ dùng theo lựa chọn + máy có gì.</summary>
    internal HostKind? ResolveHost() => _hostChoice switch
    {
        1 => _excel.Available ? HostKind.Excel : null,
        2 => _libre.Available ? HostKind.LibreOffice : null,
        _ => _excel.Available ? HostKind.Excel : _libre.Available ? HostKind.LibreOffice : null,
    };

    void ApplyHost()
    {
        var k = ResolveHost();
        HostAvailable = k is not null;
        ShowLibreGuide = k is null && (_hostChoice != 1 || !_excel.Available);
        if (k == HostKind.Excel)
        {
#if WINDOWS
            Worker.SwitchHost(() => new InAnG8.Hosts.Excel.ExcelHost(), "Excel");
#endif
            HostText = "Đang dùng: Microsoft Excel";
        }
        else if (k == HostKind.LibreOffice)
        {
            var path = _libre.Path;
            Worker.SwitchHost(() => new InAnG8.Hosts.Libre.LibreHost(path), "LibreOffice");
            HostText = "Đang dùng: LibreOffice";
        }
        else
        {
            Worker.SwitchHost(() => throw new InvalidOperationException(_hostChoice == 1
                ? "Không thấy Microsoft Excel. Chọn LibreOffice hoặc «Tự chọn»."
                : "Không thấy Excel hay LibreOffice. Cài LibreOffice rồi bấm «Kiểm tra lại»."), "(không có)");
            HostText = _hostChoice == 1 ? "Không thấy Microsoft Excel" : _hostChoice == 2 ? "Không thấy LibreOffice" : "Chưa có máy in nền";
        }
    }

    /// <summary>Phông bản in cần (Times New Roman). Không dò được thì coi như đủ.</summary>
    static string CheckFonts()
    {
        try
        {
            var fm = Avalonia.Media.FontManager.Current;
            if (fm is null) return "";
            var names = fm.SystemFonts.Select(f => f.Name).ToHashSet(StringComparer.OrdinalIgnoreCase);
            if (names.Count == 0 || names.Contains("Times New Roman")) return "";
            return "Máy chưa có phông Times New Roman – bản in sẽ lệch chữ so với Excel. Cài phông rồi bấm «Kiểm tra lại».";
        }
        catch { return ""; }
    }

    static string HostChoiceFile => System.IO.Path.Combine(
        Environment.GetFolderPath(Environment.SpecialFolder.ApplicationData), "InAnG8", "may_in_nen.txt");
    static int LoadHostChoice()
    {
        try { return int.TryParse(System.IO.File.ReadAllText(HostChoiceFile).Trim(), out var v) && v is >= 0 and <= 2 ? v : 0; }
        catch { return 0; }
    }
    static void SaveHostChoice(int v)
    {
        try
        {
            System.IO.Directory.CreateDirectory(System.IO.Path.GetDirectoryName(HostChoiceFile)!);
            System.IO.File.WriteAllText(HostChoiceFile, v.ToString());
        }
        catch { }
    }

    /// <summary>Dòng trạng thái dưới cùng.</summary>
    public string Status { get => _status; private set => Set(ref _status, value); }
    public bool ProgressVisible { get => _progressVisible; private set => Set(ref _progressVisible, value); }
    public double Progress { get => _progress; private set => Set(ref _progress, value); }
    public double ProgressMax { get => _progressMax; private set => Set(ref _progressMax, value); }

    /// <summary>Nhật ký (mỗi dòng 1 phần tử, mới nhất ở cuối).</summary>
    public ObservableCollection<string> Log { get; } = new();
    /// <summary>Khung nhật ký đang mở.</summary>
    public bool LogVisible { get => _logVisible; set => Set(ref _logVisible, value); }
    public void ToggleLog() => LogVisible = !LogVisible;
    public void ClearLog() => Log.Clear();

    internal void SetStatus(string s) { Status = s; AddLog(s); }
    internal void SetStatusOnly(string s) { Status = s; Services.NhatKyFile.Ghi(s); }
    /// <summary>Menu «?»: mở thư mục nhật ký lỗi để gửi khi cần xem lỗi.</summary>
    public void OpenLogFolder() { Services.NhatKyFile.Ghi("Mở thư mục nhật ký"); OpenFolder(Services.NhatKyFile.Dir); }
    internal void AddLog(string s)
    {
        foreach (var line in s.Replace("\r", "").Split('\n')) { Log.Add(DateTime.Now.ToString("HH:mm:ss ") + line); Services.NhatKyFile.Ghi(line); }
        while (Log.Count > 5000) Log.RemoveAt(0);
    }
    internal void BeginProgress(int max) { ProgressMax = Math.Max(1, max); Progress = 0; ProgressVisible = true; LogVisible = true; }
    internal void StepProgress(int v) => Progress = Math.Min(_progressMax, v);
    internal void EndProgress() => ProgressVisible = false;

    public static void OpenFolder(string dir)
    {
        try { Process.Start(new ProcessStartInfo(dir) { UseShellExecute = true }); } catch { }
    }
    public static void OpenFile(string path)
    {
        try { Process.Start(new ProcessStartInfo(path) { UseShellExecute = true }); } catch { }
    }

    /// <summary>Đóng app: dừng việc đang chạy, tắt êm máy in nền.</summary>
    public void Dispose()
    {
        Tab1.Stop(); Tab2.Stop();
        Layout.Save();
        Worker.Dispose();
    }
}
