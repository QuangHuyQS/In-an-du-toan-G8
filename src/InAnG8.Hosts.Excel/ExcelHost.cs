using System.Diagnostics;
using InAnG8.Core.Plan;

namespace InAnG8.Hosts.Excel;

/// <summary>
/// Máy in nền Excel (Windows): mở file nguồn CHỈ ĐỌC trong 1 phiên Excel riêng, chạy các thao tác của PrintPlan
/// theo đúng thứ tự, xuất PDF bằng ExportAsFixedFormat (y như 7.1), đóng không lưu.
/// Thủ tục cần đo (HostProc / HostFixHash / HostAutoFit…) là bản chuyển 1:1 từ inanDTG8_V6.bas.
/// </summary>
public sealed class ExcelHost : IPrintHost
{
    ExcelSession? _s;
    public string Name => "Excel";
    ExcelSession S => _s ??= new ExcelSession();

    public HostResult Print(PrintPlan plan, PrintOptions? opt = null, CancellationToken ct = default)
    {
        opt ??= new PrintOptions();
        var sw = Stopwatch.StartNew();
        var warn = new List<string>();
        var pdfs = new List<string>();
        var xls = new List<string>();
        try
        {
            S.Run<int>(app =>
            {
                // 7.1 (API_ProcessFile) mở file khi ScreenUpdating còn True rồi mới tắt + chuyển tính tay
                app.ScreenUpdating = plan.OpenScreenUpdating;
                dynamic wb = app.Workbooks.Open(plan.Source, 0, true, Type.Missing, Type.Missing, Type.Missing, true,
                                                Type.Missing, Type.Missing, false, false, Type.Missing, false);
                try
                {
                    app.ScreenUpdating = false;
                    app.Calculation = -4135; // xlCalculationManual (như 7.1)
                    var ex = new OpRunner(app, wb, warn);
                    foreach (var op in plan.Steps) { ct.ThrowIfCancellationRequested(); ex.Run(op); }
                    foreach (var job in plan.Pdfs)
                    {
                        foreach (var op in job.Steps) { ct.ThrowIfCancellationRequested(); ex.Run(op); }
                        ex.ExportNoClip(job.Sheets, job.Output, job.MoveToFront, ct);
                        pdfs.Add(job.Output);
                        if (opt.DumpLaidOut)
                            wb.SaveCopyAs(job.Output + ".laidout" + Path.GetExtension(plan.Source));
                        if (opt.SaveXls)
                        {
                            // bản chép đúng như lúc in PDF này; file gốc mở chỉ đọc, đóng không lưu
                            var xp = XlsCopy.PathFor(job.Output, plan.Source, opt.SaveXlsDir);
                            try
                            {
                                Directory.CreateDirectory(Path.GetDirectoryName(xp)!);
                                if (File.Exists(xp)) File.Delete(xp);
                                wb.SaveCopyAs(xp);
                                xls.Add(xp);
                            }
                            catch (Exception e) { warn.Add("Không lưu được file Excel " + xp + ": " + e.Message); }
                        }
                        foreach (var op in job.After) ex.Run(op);
                    }
                }
                finally { try { wb.Close(false); } catch { } }
                return 0;
            });
            return new HostResult(true, pdfs, warn, null, sw.Elapsed, xls);
        }
        catch (OperationCanceledException) { return new HostResult(false, pdfs, warn, "Đã hủy.", sw.Elapsed, xls); }
        catch (Exception e)
        {
            warn.Add(e.ToString());
            if (_s is { DaChet: true })   // INAN-F30: Excel ngầm sập → bỏ phiên hỏng, file sau mở Excel mới
            {
                try { _s.Dispose(); } catch { }
                _s = null;
                return new HostResult(false, pdfs, warn, "Excel chạy ngầm bị sập giữa lúc in. In lại file này, hoặc đổi sang LibreOffice ở nút «Đang dùng».", sw.Elapsed, xls);
            }
            return new HostResult(false, pdfs, warn, "Excel báo lỗi khi in: " + e.Message, sw.Elapsed, xls);
        }
    }

    public void Dispose() { _s?.Dispose(); _s = null; }
}
