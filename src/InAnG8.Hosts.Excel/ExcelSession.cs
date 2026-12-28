using System.Runtime.InteropServices;

namespace InAnG8.Hosts.Excel;

/// <summary>
/// Một phiên Excel RIÊNG (không bao giờ bám vào Excel người dùng đang mở): tạo bằng Activator, chạy trên luồng STA,
/// gắn vào Job Object (KILL_ON_JOB_CLOSE) → app chết / bị tắt cưỡng bức thì Excel cũng tắt theo (nguyên tắc II).
/// </summary>
internal sealed class ExcelSession : IDisposable
{
    readonly Thread _thread;
    readonly System.Collections.Concurrent.BlockingCollection<Action> _queue = new();
    dynamic? _app;
    int _pid;
    IntPtr _job;

    public int Pid => _pid;
    /// <summary>Excel của phiên này đã thoát / sập (chờ tối đa 2 s vì trình báo lỗi giữ tiến trình một lúc).</summary>
    public bool DaChet
    {
        get
        {
            try { using var p = System.Diagnostics.Process.GetProcessById(_pid); return p.WaitForExit(2000); }
            catch (ArgumentException) { return true; }
            catch { return false; }
        }
    }

    public ExcelSession()
    {
        var ready = new ManualResetEventSlim();
        Exception? err = null;
        _thread = new Thread(() =>
        {
            // LCID gửi kèm mỗi lời gọi IDispatch lấy theo CurrentCulture: để en-US như VBA (máy vi-VN → Excel hiểu
            // NumberFormat "#,##0" thành dạng địa phương, địa chỉ nhiều vùng "A1,B2" sai dấu ngăn danh sách…).
            var en = System.Globalization.CultureInfo.GetCultureInfo("en-US");
            Thread.CurrentThread.CurrentCulture = en; Thread.CurrentThread.CurrentUICulture = en;
            try { Start(); } catch (Exception e) { err = e; }
            ready.Set();
            if (err != null) return;
            foreach (var a in _queue.GetConsumingEnumerable()) a();
        }) { IsBackground = true, Name = "ExcelSTA" };
        _thread.SetApartmentState(ApartmentState.STA);
        _thread.Start();
        ready.Wait();
        if (err != null) throw new InvalidOperationException("Không khởi động được Excel: " + err.Message, err);
    }

    void Start()
    {
        var t = Type.GetTypeFromProgID("Excel.Application") ?? throw new InvalidOperationException("Máy chưa cài Microsoft Excel.");
        _app = Activator.CreateInstance(t)!;
        GetWindowThreadProcessId(new IntPtr((long)_app.Hwnd), out _pid);
        _job = CreateJobObject(IntPtr.Zero, null);
        var info = new JOBOBJECT_EXTENDED_LIMIT_INFORMATION();
        info.BasicLimitInformation.LimitFlags = 0x2000; // JOB_OBJECT_LIMIT_KILL_ON_JOB_CLOSE
        int len = Marshal.SizeOf(info);
        var p = Marshal.AllocHGlobal(len);
        try { Marshal.StructureToPtr(info, p, false); SetInformationJobObject(_job, 9, p, (uint)len); }
        finally { Marshal.FreeHGlobal(p); }
        using var proc = System.Diagnostics.Process.GetProcessById(_pid);
        AssignProcessToJobObject(_job, proc.Handle);
        _app.Visible = false;
        _app.DisplayAlerts = false;
        _app.AskToUpdateLinks = false;
        _app.AutomationSecurity = 3;   // msoAutomationSecurityForceDisable: không chạy macro của file dự toán
        _app.ScreenUpdating = false;
        _app.EnableEvents = false;
        SetVnSeparators();
        Log($"pid {_pid}: khởi động");
    }

    // Số trên bản in luôn dạng Việt "." nghìn, "," thập phân (người dùng 05/12/2026), kể cả máy để dấu hệ thống kiểu Mỹ.
    // Tuỳ chọn dấu là của Excel (ghi lại khi Quit) → lưu giá trị cũ, trả lại trước khi Quit.
    (bool Use, string Dec, string Thou)? _sepOld;

    void SetVnSeparators()
    {
        try
        {
            bool use = _app!.UseSystemSeparators; string dec = _app.DecimalSeparator, thou = _app.ThousandsSeparator;
            if (!use && dec == "," && thou == ".") return;
            _sepOld = (use, dec, thou);
            _app.DecimalSeparator = ","; _app.ThousandsSeparator = "."; _app.UseSystemSeparators = false;
            Log($"pid {_pid}: đặt dấu số Việt (cũ: hệ thống={use}, thập phân '{dec}', nghìn '{thou}')");
        }
        catch (Exception e) { Log($"pid {_pid}: lỗi đặt dấu số {e.Message}"); }
    }

    void RestoreSeparators(dynamic app)
    {
        if (_sepOld is not { } o) return;
        try { app.DecimalSeparator = o.Dec; app.ThousandsSeparator = o.Thou; app.UseSystemSeparators = o.Use; _sepOld = null; }
        catch (Exception e) { Log($"pid {_pid}: lỗi trả dấu số {e.Message}"); }
    }

    /// <summary>Chạy f trên luồng STA của Excel, chờ kết quả.</summary>
    public T Run<T>(Func<dynamic, T> f)
    {
        T? res = default; Exception? err = null;
        using var done = new ManualResetEventSlim();
        _queue.Add(() => { try { res = f(_app!); } catch (Exception e) { err = e; } finally { done.Set(); } });
        done.Wait();
        if (err != null) System.Runtime.ExceptionServices.ExceptionDispatchInfo.Capture(err).Throw();
        return res!;
    }

    /// <summary>Nhật ký vòng đời phiên Excel (%TEMP%\InAnG8\excel_session.log) – để dò lỗi sổ BookN lọt sang Excel người dùng.</summary>
    internal static void Log(string s)
    {
        try
        {
            var d = Path.Combine(Path.GetTempPath(), "InAnG8"); Directory.CreateDirectory(d);
            File.AppendAllText(Path.Combine(d, "excel_session.log"), $"{DateTime.Now:HH:mm:ss.fff} {s}{Environment.NewLine}");
        }
        catch { }
    }

    public void Dispose()
    {
        Log($"pid {_pid}: bắt đầu tắt");
        try
        {
            Run<int>(app =>
            {
                int n = 0;
                try { foreach (dynamic wb in app.Workbooks) { wb.Close(false); n++; } } catch (Exception e) { Log($"pid {_pid}: lỗi đóng sổ {e.Message}"); }
                RestoreSeparators(app);
                Log($"pid {_pid}: đã đóng {n} sổ, gọi Quit");
                try { app.Quit(); } catch (Exception e) { Log($"pid {_pid}: lỗi Quit {e.Message}"); }
                Marshal.FinalReleaseComObject(app);
                _app = null;
                GC.Collect(); GC.WaitForPendingFinalizers();
                return 0;
            });
        }
        catch (Exception e) { Log($"pid {_pid}: lỗi tắt {e.Message}"); }
        _queue.CompleteAdding();
        _thread.Join(5000);
        try
        {
            using var p = System.Diagnostics.Process.GetProcessById(_pid);
            var sw = System.Diagnostics.Stopwatch.StartNew();
            // Cho Excel tự thoát êm (Quit) đủ lâu; chỉ giết khi treo – giết giữa chừng có thể làm Office tạo sổ mới bên phiên khác
            if (!p.WaitForExit(20000)) { p.Kill(); Log($"pid {_pid}: KHÔNG tự thoát sau 20 s → đã giết"); }
            else Log($"pid {_pid}: tự thoát sau {sw.ElapsedMilliseconds} ms");
        }
        catch (ArgumentException) { Log($"pid {_pid}: đã thoát trước khi chờ"); }
        catch (Exception e) { Log($"pid {_pid}: lỗi chờ thoát {e.Message}"); }
        if (_job != IntPtr.Zero) CloseHandle(_job);
    }

    [DllImport("user32.dll")] static extern int GetWindowThreadProcessId(IntPtr h, out int pid);
    [DllImport("kernel32.dll", CharSet = CharSet.Unicode)] static extern IntPtr CreateJobObject(IntPtr a, string? n);
    [DllImport("kernel32.dll")] static extern bool SetInformationJobObject(IntPtr j, int cls, IntPtr info, uint len);
    [DllImport("kernel32.dll")] static extern bool AssignProcessToJobObject(IntPtr j, IntPtr p);
    [DllImport("kernel32.dll")] static extern bool CloseHandle(IntPtr h);

    [StructLayout(LayoutKind.Sequential)]
    struct JOBOBJECT_BASIC_LIMIT_INFORMATION
    {
        public long PerProcessUserTimeLimit, PerJobUserTimeLimit;
        public uint LimitFlags;
        public UIntPtr MinimumWorkingSetSize, MaximumWorkingSetSize;
        public uint ActiveProcessLimit;
        public UIntPtr Affinity;
        public uint PriorityClass, SchedulingClass;
    }
    [StructLayout(LayoutKind.Sequential)]
    struct IO_COUNTERS { public ulong a, b, c, d, e, f; }
    [StructLayout(LayoutKind.Sequential)]
    struct JOBOBJECT_EXTENDED_LIMIT_INFORMATION
    {
        public JOBOBJECT_BASIC_LIMIT_INFORMATION BasicLimitInformation;
        public IO_COUNTERS IoInfo;
        public UIntPtr ProcessMemoryLimit, JobMemoryLimit, PeakProcessMemoryUsed, PeakJobMemoryUsed;
    }
}
