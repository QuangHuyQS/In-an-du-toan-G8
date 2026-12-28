using System.Diagnostics;
using System.Net;
using System.Net.Sockets;
using System.Reflection;
using System.Text;
using System.Text.Json;
using System.Text.Json.Nodes;
using InAnG8.Core.Hosts;
using InAnG8.Core.Plan;
using NPOI.SS.UserModel;

namespace InAnG8.Hosts.Libre;

/// <summary>
/// Máy in nền LibreOffice (INAN-T040/T041): 1 soffice chạy ngầm (hồ sơ tạm, cổng ngẫu nhiên) dùng suốt phiên;
/// mỗi PrintPlan → script <c>inan_lo.py</c> (Python đi kèm LibreOffice) chạy các thao tác trên bản chép file nguồn rồi xuất PDF.
/// Script chạy TRONG soffice (script provider) cho nhanh; không được thì tự nối socket chạy ngoài.
/// Windows: soffice gắn vào Job Object → app tắt / chết thì soffice tắt theo.
/// </summary>
public sealed class LibreHost : IPrintHost
{
    readonly string _soffice;
    readonly string _python;
    string? _profile;
    Process? _proc;
    int _port;
    IntPtr _job;

    public string Name => "LibreOffice";
    /// <summary>Thời gian tối đa cho 1 file (giây).</summary>
    public int TimeoutSec { get; init; } = 900;

    public LibreHost(string? soffice = null)
    {
        _soffice = soffice ?? HostDetector.DetectLibre().Path ?? throw new InvalidOperationException("Không thấy LibreOffice trên máy.");
        _python = FindPython(_soffice);
    }

    static string FindPython(string soffice)
    {
        var dir = Path.GetDirectoryName(soffice)!;
        if (OperatingSystem.IsWindows()) return Path.Combine(dir, "python.exe");
        if (OperatingSystem.IsMacOS())
        {
            var p = Path.GetFullPath(Path.Combine(dir, "..", "Resources", "python"));
            if (File.Exists(p)) return p;
        }
        var bundled = Path.Combine(dir, "python");
        return File.Exists(bundled) ? bundled : "python3";
    }

    // ---------------- khởi động / tắt soffice ----------------
    void EnsureStarted()
    {
        if (_proc is { HasExited: false }) return;
        StopOffice();
        SweepOldProfiles();
        _profile = Path.Combine(Path.GetTempPath(), "InAnG8", "lo_" + Guid.NewGuid().ToString("N")[..8]);
        var user = Path.Combine(_profile, "user");
        Directory.CreateDirectory(Path.Combine(user, "Scripts", "python"));
        // ngôn ngữ phải có TRƯỚC khi soffice khởi động (định dạng số .xls lấy theo ngôn ngữ lúc nhập file)
        File.WriteAllText(Path.Combine(user, "registrymodifications.xcu"),
            "<?xml version=\"1.0\" encoding=\"UTF-8\"?>\n<oor:items xmlns:oor=\"http://openoffice.org/2001/registry\" " +
            "xmlns:xs=\"http://www.w3.org/2001/XMLSchema\" xmlns:xsi=\"http://www.w3.org/2001/XMLSchema-instance\">\n" +
            "<item oor:path=\"/org.openoffice.Setup/L10N\"><prop oor:name=\"ooSetupSystemLocale\" oor:op=\"fuse\"><value>vi-VN</value></prop></item>\n" +
            "<item oor:path=\"/org.openoffice.Office.Common/Security/Scripting\"><prop oor:name=\"MacroSecurityLevel\" oor:op=\"fuse\"><value>3</value></prop></item>\n" +
            NarrowFontXcu(user) +
            "</oor:items>\n", new UTF8Encoding(false));
        File.WriteAllText(ScriptPath, ReadScript(), new UTF8Encoding(false));
        _port = FreePort();
        var psi = new ProcessStartInfo(_soffice)
        {
            UseShellExecute = false, CreateNoWindow = true,
            RedirectStandardOutput = true, RedirectStandardError = true,
        };
        // INAN-F30: không dùng card màn hình (Vulkan / OpenCL) – driver yếu có thể sập lúc đang in
        psi.Environment["SAL_SKIA"] = "raster"; psi.Environment["SAL_DISABLE_OPENCL"] = "1";
        psi.Environment["INAN_LO_FONTDIR"] = Path.Combine(user, "fonts");
        foreach (var a in new[] { "--headless", "--invisible", "--nologo", "--norestore", "--nodefault", "--nolockcheck",
                     "-env:UserInstallation=" + new Uri(_profile).AbsoluteUri,
                     $"--accept=socket,host=127.0.0.1,port={_port};urp;" })
            psi.ArgumentList.Add(a);
        _proc = Process.Start(psi) ?? throw new InvalidOperationException("Không khởi động được LibreOffice.");
        _proc.OutputDataReceived += (_, _) => { }; _proc.ErrorDataReceived += (_, _) => { };
        _proc.BeginOutputReadLine(); _proc.BeginErrorReadLine();
        if (OperatingSystem.IsWindows()) AttachJob(_proc);
        var end = DateTime.Now.AddSeconds(60);
        while (DateTime.Now < end)
        {
            if (_proc.HasExited) throw new InvalidOperationException("LibreOffice thoát ngay khi khởi động (mã " + _proc.ExitCode + ").");
            try { using var c = new TcpClient(); c.Connect(IPAddress.Loopback, _port); return; }
            catch { Thread.Sleep(300); }
        }
        throw new TimeoutException("LibreOffice không mở cổng sau 60 s.");
    }

    // Arial Narrow không có «ả ổ ợ ệ…»: LO vẽ các chữ đó bằng phông khác và lớp chữ PDF bị tách
    // ("B ng giá t ng h p", không tìm / chép được). Thay Arial Narrow bằng «InAnG8 Narrow» (Liberation Sans
    // co ngang, cùng độ rộng từng chữ với Arial Narrow, đủ dấu tiếng Việt) – chỉ trong hồ sơ tạm này.
    public const string NarrowFamily = "InAnG8 Narrow";

    // Hồ sơ tạm phiên trước (soffice bị giết / app tắt ngang) không xóa được lúc đó → dọn cái cũ hơn 2 giờ.
    static void SweepOldProfiles()
    {
        try
        {
            var root = Path.Combine(Path.GetTempPath(), "InAnG8");
            if (!Directory.Exists(root)) return;
            foreach (var d in Directory.GetDirectories(root, "lo_*"))
                if (Directory.GetLastWriteTimeUtc(d) < DateTime.UtcNow.AddHours(-2))
                    try { Directory.Delete(d, true); } catch { }
        }
        catch { }
    }
    const string FontRes = "InAnG8.Hosts.Libre.fonts.";

    static string NarrowFontXcu(string user)
    {
        if (Environment.GetEnvironmentVariable("INAN_LO_NOFONT") == "1") return "";
        var dir = Path.Combine(user, "fonts");
        Directory.CreateDirectory(dir);
        var asm = Assembly.GetExecutingAssembly();
        foreach (var n in asm.GetManifestResourceNames().Where(n => n.StartsWith(FontRes)))
        {
            using var s = asm.GetManifestResourceStream(n)!;
            using var f = File.Create(Path.Combine(dir, n[FontRes.Length..]));
            s.CopyTo(f);
        }
        return "<item oor:path=\"/org.openoffice.Office.Common/Font/Substitution\"><prop oor:name=\"Replacement\" oor:op=\"fuse\"><value>true</value></prop></item>\n" +
               "<item oor:path=\"/org.openoffice.Office.Common/Font/Substitution/FontPairs\"><node oor:name=\"_0\" oor:op=\"replace\">" +
               "<prop oor:name=\"Always\" oor:op=\"fuse\"><value>true</value></prop>" +
               "<prop oor:name=\"OnScreenOnly\" oor:op=\"fuse\"><value>false</value></prop>" +
               "<prop oor:name=\"ReplaceFont\" oor:op=\"fuse\"><value>Arial Narrow</value></prop>" +
               "<prop oor:name=\"SubstituteFont\" oor:op=\"fuse\"><value>" + (Environment.GetEnvironmentVariable("INAN_LO_SUBST") ?? NarrowFamily) + "</value></prop></node></item>\n";
    }

    string ScriptPath => Path.Combine(_profile!, "user", "Scripts", "python", "inan_lo.py");

    static string ReadScript()
    {
        using var s = Assembly.GetExecutingAssembly().GetManifestResourceStream("InAnG8.Hosts.Libre.inan_lo.py")
            ?? throw new InvalidOperationException("Thiếu script inan_lo.py trong gói.");
        using var r = new StreamReader(s, Encoding.UTF8);
        return r.ReadToEnd();
    }

    static int FreePort()
    {
        var l = new TcpListener(IPAddress.Loopback, 0); l.Start();
        int p = ((IPEndPoint)l.LocalEndpoint).Port; l.Stop(); return p;
    }

    void StopOffice()
    {
        try { if (_proc is { HasExited: false }) { _proc.Kill(true); _proc.WaitForExit(10000); } } catch { }
        _proc?.Dispose(); _proc = null;
        if (_job != IntPtr.Zero) { Win.CloseHandle(_job); _job = IntPtr.Zero; }
        if (_profile != null) { try { Directory.Delete(_profile, true); } catch { } _profile = null; }
    }

    public void Dispose() => StopOffice();

    // ---------------- in ----------------
    public HostResult Print(PrintPlan plan, PrintOptions? opt = null, CancellationToken ct = default)
    {
        // INAN-F24: in → soát PDF → còn ô bị cắt thì in lại, báo script giãn đúng các dòng đó (tối đa 2 lần nữa)
        var sw = Stopwatch.StartNew();
        var grow = new JsonArray();
        bool on = Environment.GetEnvironmentVariable("INAN_GIANDONG") != "0";
        for (int lan = 0; ; lan++)
        {
            var r = PrintOnce(plan, opt, ct, grow);
            if (!r.Ok || !on) return r;
            var warn = new List<string>(r.Warnings);
            var clipped = new List<(string Pdf, List<ClippedCell> Cells)>();
            foreach (var p in r.Pdfs)
                try { var c = PdfClipAudit.Scan(p); if (c.Count > 0) clipped.Add((p, c)); }
                catch (Exception e) { warn.Add("Không soát được chữ bị cắt trong " + Path.GetFileName(p) + ": " + e.Message); }
            if (clipped.Count == 0 || lan == 2)
            {
                foreach (var (p, c) in clipped) warn.Add(HostLog.ClipWarning(p, c)!);
                return r with { Warnings = warn, Elapsed = sw.Elapsed };
            }
            foreach (var c in clipped.SelectMany(x => x.Cells))
                grow.Add(new JsonObject { ["key"] = PdfClipAudit.Key(c.Text), ["w"] = c.W, ["h"] = c.H, ["need"] = c.NeedH });
        }
    }

    HostResult PrintOnce(PrintPlan plan, PrintOptions? opt, CancellationToken ct, JsonArray grow)
    {
        var sw = Stopwatch.StartNew();
        var warn = new List<string>();
        try
        {
            EnsureStarted();
            var work = Path.Combine(_profile!, "viec_" + Guid.NewGuid().ToString("N")[..8]);
            Directory.CreateDirectory(work);
            var planPath = Path.Combine(work, "plan.json");
            var resPath = Path.Combine(work, "ket_qua.json");
            var node = JsonNode.Parse(plan.ToJson())!.AsObject();
            var (cw, rh) = XlsGeometry(plan.Source);
            node["growCells"] = grow.DeepClone();
            node["xlsColWidths"] = cw; node["xlsRowHeights"] = rh;
            if (opt?.SaveXls == true && node["pdfs"] is JsonArray jobs)
                for (int i = 0; i < jobs.Count && i < plan.Pdfs.Count; i++)
                    if (jobs[i] is JsonObject jo) jo["saveXls"] = XlsCopy.PathFor(plan.Pdfs[i].Output, plan.Source, opt.SaveXlsDir);
            File.WriteAllText(planPath, node.ToJsonString(PrintPlan.Json), new UTF8Encoding(false));

            var psi = new ProcessStartInfo(_python) { UseShellExecute = false, CreateNoWindow = true, RedirectStandardError = true, RedirectStandardOutput = true };
            psi.ArgumentList.Add(ScriptPath); psi.ArgumentList.Add(_port.ToString()); psi.ArgumentList.Add(planPath); psi.ArgumentList.Add(resPath);
            psi.Environment["PYTHONIOENCODING"] = "utf-8";
            using var py = Process.Start(psi) ?? throw new InvalidOperationException("Không chạy được Python của LibreOffice.");
            var err = new StringBuilder();
            py.ErrorDataReceived += (_, e) => { if (e.Data != null) lock (err) err.AppendLine(e.Data); };
            py.OutputDataReceived += (_, _) => { };
            py.BeginErrorReadLine(); py.BeginOutputReadLine();
            var end = DateTime.Now.AddSeconds(TimeoutSec);
            bool stopAsked = false; DateTime stopAt = default;
            while (!py.WaitForExit(200))
            {
                if (ct.IsCancellationRequested && !stopAsked) { File.WriteAllText(planPath + ".stop", "1"); stopAsked = true; stopAt = DateTime.Now; }
                if ((stopAsked && DateTime.Now - stopAt > TimeSpan.FromSeconds(15)) || DateTime.Now > end)
                {
                    try { py.Kill(true); } catch { }
                    StopOffice();   // thao tác UNO đang dở – bỏ phiên, lần sau khởi động lại
                    return new HostResult(false, Array.Empty<string>(), warn, stopAsked ? "Đã hủy." : "LibreOffice quá thời gian.", sw.Elapsed);
                }
            }
            py.WaitForExit();
            lock (err) if (err.Length > 0) warn.Add("python: " + err.ToString().Trim());
            if (!File.Exists(resPath))
                return new HostResult(false, Array.Empty<string>(), warn, "LibreOffice không trả kết quả (mã " + py.ExitCode + ").", sw.Elapsed);
            using var doc = JsonDocument.Parse(File.ReadAllText(resPath));
            var r = doc.RootElement;
            var pdfs = r.GetProperty("pdfs").EnumerateArray().Select(x => x.GetString()!).ToList();
            var xls = r.TryGetProperty("xls", out var xe) ? xe.EnumerateArray().Select(x => x.GetString()!).ToList() : new List<string>();
            warn.AddRange(r.GetProperty("warnings").EnumerateArray().Select(x => x.GetString()!));
            bool ok = r.GetProperty("ok").GetBoolean();
            string? msg = r.GetProperty("error").ValueKind == JsonValueKind.String ? r.GetProperty("error").GetString() : null;
            try { Directory.Delete(work, true); } catch { }
            if (ct.IsCancellationRequested) return new HostResult(false, pdfs, warn, "Đã hủy.", sw.Elapsed, xls);
            return new HostResult(ok, pdfs, warn, msg, sw.Elapsed, xls);
        }
        catch (OperationCanceledException) { return new HostResult(false, Array.Empty<string>(), warn, "Đã hủy.", sw.Elapsed); }
        catch (Exception e)
        {
            warn.Add(e.ToString());
            return new HostResult(false, Array.Empty<string>(), warn, "LibreOffice báo lỗi khi in: " + e.Message, sw.Elapsed);
        }
    }

    /// <summary>
    /// Hình học gốc đọc bằng NPOI: độ rộng 40 cột đầu (đơn vị ký tự Excel – script quy đổi theo tỉ lệ đo được) và
    /// chiều cao dòng (pt) theo đoạn liền nhau cùng chiều cao [đầu, cuối, pt]. LibreOffice tự tính lại chiều cao dòng
    /// khi nhập .xls (dòng chữ xuống dòng cao hơn Excel) → đặt lại đúng chiều cao Excel đã lưu.
    /// </summary>
    static (JsonObject Cols, JsonObject Rows) XlsGeometry(string src)
    {
        var cw = new JsonObject(); var rh = new JsonObject();
        try
        {
            using var fs = new FileStream(src, FileMode.Open, FileAccess.Read, FileShare.ReadWrite);
            using var wb = WorkbookFactory.Create(fs);
            for (int i = 0; i < wb.NumberOfSheets; i++)
            {
                var ws = wb.GetSheetAt(i);
                var cols = new JsonObject();
                for (int c = 0; c < 40; c++)
                {
                    if (ws.IsColumnHidden(c)) continue;
                    double w = ws.GetColumnWidth(c) / 256.0;
                    if (w > 0) cols[(c + 1).ToString()] = Math.Round(w, 4);
                }
                cw[ws.SheetName] = cols;
                var runs = new JsonArray();
                double def = ws.DefaultRowHeightInPoints;
                int start = -1; double cur = -1;
                for (int r = 0; r <= ws.LastRowNum + 1; r++)
                {
                    var row = r <= ws.LastRowNum ? ws.GetRow(r) : null;
                    double h = r > ws.LastRowNum ? -2 : row == null ? def : row.HeightInPoints;
                    if (h != cur)
                    {
                        if (start >= 0 && cur > 0) runs.Add(new JsonArray(start + 1, r, Math.Round(cur, 2)));
                        start = r; cur = h;
                    }
                }
                rh[ws.SheetName] = runs;
            }
        }
        catch { }
        return (cw, rh);
    }

    // ---------------- Job Object (Windows) ----------------
    void AttachJob(Process p)
    {
        try
        {
            _job = Win.CreateJobObject(IntPtr.Zero, null);
            var info = new Win.JOBOBJECT_EXTENDED_LIMIT_INFORMATION();
            info.BasicLimitInformation.LimitFlags = 0x2000;   // JOB_OBJECT_LIMIT_KILL_ON_JOB_CLOSE
            int len = System.Runtime.InteropServices.Marshal.SizeOf(info);
            var ptr = System.Runtime.InteropServices.Marshal.AllocHGlobal(len);
            try
            {
                System.Runtime.InteropServices.Marshal.StructureToPtr(info, ptr, false);
                Win.SetInformationJobObject(_job, 9, ptr, (uint)len);
            }
            finally { System.Runtime.InteropServices.Marshal.FreeHGlobal(ptr); }
            Win.AssignProcessToJobObject(_job, p.Handle);
        }
        catch { }
    }
}

static class Win
{
    [System.Runtime.InteropServices.DllImport("kernel32.dll", CharSet = System.Runtime.InteropServices.CharSet.Unicode)]
    public static extern IntPtr CreateJobObject(IntPtr a, string? name);
    [System.Runtime.InteropServices.DllImport("kernel32.dll")]
    public static extern bool SetInformationJobObject(IntPtr job, int cls, IntPtr info, uint len);
    [System.Runtime.InteropServices.DllImport("kernel32.dll")]
    public static extern bool AssignProcessToJobObject(IntPtr job, IntPtr proc);
    [System.Runtime.InteropServices.DllImport("kernel32.dll")]
    public static extern bool CloseHandle(IntPtr h);

    [System.Runtime.InteropServices.StructLayout(System.Runtime.InteropServices.LayoutKind.Sequential)]
    public struct JOBOBJECT_BASIC_LIMIT_INFORMATION
    {
        public long PerProcessUserTimeLimit, PerJobUserTimeLimit;
        public uint LimitFlags;
        public UIntPtr MinimumWorkingSetSize, MaximumWorkingSetSize;
        public uint ActiveProcessLimit;
        public UIntPtr Affinity;
        public uint PriorityClass, SchedulingClass;
    }
    [System.Runtime.InteropServices.StructLayout(System.Runtime.InteropServices.LayoutKind.Sequential)]
    public struct IO_COUNTERS { public ulong a, b, c, d, e, f; }
    [System.Runtime.InteropServices.StructLayout(System.Runtime.InteropServices.LayoutKind.Sequential)]
    public struct JOBOBJECT_EXTENDED_LIMIT_INFORMATION
    {
        public JOBOBJECT_BASIC_LIMIT_INFORMATION BasicLimitInformation;
        public IO_COUNTERS IoInfo;
        public UIntPtr ProcessMemoryLimit, JobMemoryLimit, PeakProcessMemoryUsed, PeakJobMemoryUsed;
    }
}
