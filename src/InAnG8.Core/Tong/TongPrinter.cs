using System.Diagnostics;
using System.Text;
using InAnG8.Core.Detect;
using InAnG8.Core.Plan;

namespace InAnG8.Core.Tong;

/// <summary>
/// Tham số xuất theo file tổng – các biến toàn cục 7.1 mà <c>TongDoFile</c> dùng
/// (gTongSel1 / gTongSelN / inclTongCong / gTongTenDuAn / gTongNoUpper / gTongShowZeros / gTongKeepBangChu / gTongNoDGCT / gGTShowMaSo).
/// Mặc định = mặc định phần mềm 7.1 tab 2.
/// </summary>
public sealed record TongPrintSettings
{
    /// <summary>Sheet file 1 HM "8,1,2,3,5" (1 THKP,2 GTH,3 ĐGCT,4 CT,5 GT,6 THVT,7 THXD,8 TB).</summary>
    public string Sel1 { get; init; } = "8,1,2,3,5";
    /// <summary>Sheet file nhiều HM "6,1,2,3,5" (1 THKP,2 GTH,3 ĐGCT,4 CT,5 GT,6 TB).</summary>
    public string SelN { get; init; } = "6,1,2,3,5";
    /// <summary>Giá tổng hợp in cột Tổng cộng (inclTongCong).</summary>
    public bool TongCot { get; init; }
    public string TenDuAn { get; init; } = "";
    public string TenCongTrinh { get; init; } = "";
    /// <summary>INAN-F23: ẩn dòng tên dự án / công trình.</summary>
    public bool AnDuAn { get; init; }
    public bool AnCongTrinh { get; init; }
    /// <summary>INAN-F25: tiêu đề "BẢNG KHỐI LƯỢNG…" / ẩn số dòng HM ở sheet Công trình.</summary>
    public bool TieuDeKL { get; init; }
    public bool AnSoHM { get; init; }
    /// <summary>INAN-F28: như <see cref="PlanSettings.CotThemCT"/> / <see cref="PlanSettings.AnMaHieuCT"/>.</summary>
    public bool CotThemCT { get; init; }
    public bool AnMaHieuCT { get; init; }
    public bool ShowZeros { get; init; }
    public bool KeepBangChu { get; init; }
    public bool NoUpper { get; init; }
    public bool GtShowMaSo { get; init; }
    /// <summary>gTongNoDGCT: không in Đơn giá chi tiết.</summary>
    public bool NoDGCT { get; init; }
    /// <summary>Khổ giấy "A4" (mặc định) / "A3".</summary>
    public string Paper { get; init; } = "A4";

    /// <summary>Tham số chung cho planner 1 HM / nhiều HM (sheet chọn riêng do TongPrinter tính).</summary>
    public PlanSettings ToPlanSettings() => new()
    {
        CotThemCT = CotThemCT, AnMaHieuCT = AnMaHieuCT, Sel1 = Sel1, SelN = SelN, TongCot = TongCot, TenDuAn = TenDuAn, TenCongTrinh = TenCongTrinh, AnDuAn = AnDuAn, AnCongTrinh = AnCongTrinh, TieuDeKL = TieuDeKL, AnSoHM = AnSoHM,
        ShowZeros = ShowZeros, KeepBangChu = KeepBangChu, NoUpper = NoUpper, GtShowMaSo = GtShowMaSo, Paper = Paper,
    };
}

/// <summary>Tiến độ xuất (cho UI): file thứ <see cref="Index"/>/<see cref="Count"/>, dòng nhật ký như TongLog của 7.1.</summary>
public sealed record TongProgress(int Index, int Count, string File, string Message);

/// <summary>Một PDF trong kế hoạch của 1 file chi tiết và các mục được đánh "đã xuất" khi PDF ra được.</summary>
public sealed record TongPdfMark(string Pdf, int Job);

/// <summary>
/// Kế hoạch in 1 file chi tiết (phần ĐỌC của <c>TongDoFile</c>): PrintPlan cho host + cách ghi kết quả vào mục.
/// </summary>
public sealed class TongFileWork
{
    public required TongFilePlan File { get; init; }
    /// <summary>null = không có gì để in (không mở được / mọi mục chung PDF với mục khác / không có sheet).</summary>
    public PrintPlan? Plan { get; set; }
    /// <summary>Mục TB / RAW: PDF → mục (theo thứ tự xuất).</summary>
    public List<TongPdfMark> SheetMarks { get; } = new();
    /// <summary>File nhiều HM: các PDF theo HM (lstPdf / lstJ của 7.1) – null = không có nhánh nhiều HM.</summary>
    public List<TongPdfMark>? HmMarks { get; set; }
    /// <summary>gLastErr2 khi planner nhiều HM trả False ("Khong co sheet nao de in." &amp; warn) – lỗi trước khi in.</summary>
    public string? NhmPlanError { get; set; }
    /// <summary>Cảnh báo nhiều HM (warn) – gLastErr2 = "Bo qua:" &amp; warn khi xuất được.</summary>
    public string NhmWarn { get; set; } = "";
    /// <summary>File 1 HM: PDF chung (mục SingleJob) – null = không có nhánh 1 HM.</summary>
    public TongPdfMark? SingleMark { get; set; }
    /// <summary>Planner 1 HM trả False (không có sheet nào được chọn) – không có PDF.</summary>
    public bool SinglePlanFailed { get; set; }
    /// <summary>Mục in nguyên sheet không thấy sheet: mục → ghi chú (Done = False).</summary>
    public Dictionary<int, string> SheetNotes { get; } = new();
}

/// <summary>Kết quả 1 lần xuất theo file tổng.</summary>
public sealed class TongRunResult
{
    public required TongScanResult Scan { get; init; }
    public List<TongFilePlan> Plans { get; init; } = new();
    public List<TongFileWork> Works { get; init; } = new();
    /// <summary>Số mục đã xuất (TongRun trả về nOK).</summary>
    public int Exported { get; set; }
    /// <summary>Báo cáo 7.1 (_THU_TU_XUAT.txt).</summary>
    public string Report { get; set; } = "";
    /// <summary>Nhật ký xử lý ô ### (API_HashLog 7.1), mỗi dòng "sổ | sheet | việc".</summary>
    public List<string> HashLog { get; } = new();
    /// <summary>Cảnh báo của host (không gồm nhật ký ###) theo file.</summary>
    public List<string> Warnings { get; } = new();
    /// <summary>File Excel đã lưu kèm PDF (PrintOptions.SaveXls).</summary>
    public List<string> Xls { get; } = new();
    /// <summary>Đường dẫn BAO_CAO_XUAT_*.txt đã ghi ("" = không ghi).</summary>
    public string ReportFile { get; set; } = "";
    public bool Canceled { get; set; }
    public TimeSpan Elapsed { get; set; }
}

/// <summary>
/// XUẤT PDF THEO FILE TỔNG – chuyển 1:1 phần xuất thật của <c>TongRun</c> (phần 3) + <c>TongDoFile</c> +
/// <c>TongExportSheetJob</c> của 7.1: với từng file chi tiết (thứ tự gặp trong file tổng) lập 1 <see cref="PrintPlan"/>
/// gồm các PDF đúng thứ tự 7.1 xuất (mục TB / in nguyên sheet trước, rồi file 1 HM hoặc các HM của file nhiều HM),
/// trạng thái sổ dồn qua các PDF như khi 7.1 xử lý trên cùng 1 workbook đang mở.
/// </summary>
public static class TongPrinter
{
    const int N1 = DtWorkbook.SheetCount, NH = DtWorkbook.HmSheetCount, MaxHm = DtWorkbook.MaxHm;

    // ================================================================
    //  API cho UI (tab 2)
    // ================================================================

    /// <summary>
    /// Chạy trọn: quét → lập kế hoạch → in → báo cáo (_THU_TU_XUAT.txt + BAO_CAO_XUAT_*.txt).
    /// <paramref name="opt"/>.FromLeaf = ToLeaf = seq là "xem trước 1 mục" (APP_TongOne).
    /// </summary>
    public static TongRunResult Run(string sumPath, TongOptions opt, TongPrintSettings s, IPrintHost host,
        PrintOptions? popt = null, IProgress<TongProgress>? progress = null, CancellationToken ct = default)
    {
        var sw = Stopwatch.StartNew();
        var cache = new TongBookCache(opt.CanOpen, opt.Locale);
        var r = TongScanner.Scan(sumPath, opt, cache);
        if (r.Error != null) return new TongRunResult { Scan = r, Report = r.Error, Elapsed = sw.Elapsed };
        var plans = TongFilePlanner.PlanAll(r, cache);
        var res = Export(r, plans, s, host, popt, progress, ct);
        res.Elapsed = sw.Elapsed;
        res.ReportFile = WriteBaoCao(res, sw.Elapsed);
        return res;
    }

    /// <summary>Xem trước 1 mục (VBA <c>APP_TongOne</c>): chạy đúng như xuất thật nhưng chỉ mục số <paramref name="seq"/>.</summary>
    public static TongRunResult RunOne(string sumPath, int seq, TongOptions opt, TongPrintSettings s, IPrintHost host,
        PrintOptions? popt = null, IProgress<TongProgress>? progress = null, CancellationToken ct = default)
    {
        if (seq < 1) seq = 1;
        var o = new TongOptions
        {
            SheetName = opt.SheetName, OutFolder = opt.OutFolder, FromLeaf = seq, ToLeaf = seq, Filter = "",
            RowSel = opt.RowSel, CanOpen = opt.CanOpen, Locale = opt.Locale,
        };
        return Run(sumPath, o, s, host, popt, progress, ct);
    }

    /// <summary>
    /// Phần xuất (TongRun phần 3–4) từ kết quả quét + kế hoạch từng file: tạo thư mục, in từng file, ghi Done / Note vào mục,
    /// lập báo cáo và ghi <c>_THU_TU_XUAT.txt</c>. Hủy (<paramref name="ct"/>) → dừng sau file đang in, vẫn ghi báo cáo.
    /// </summary>
    public static TongRunResult Export(TongScanResult r, List<TongFilePlan> plans, TongPrintSettings s, IPrintHost host,
        PrintOptions? popt = null, IProgress<TongProgress>? progress = null, CancellationToken ct = default)
    {
        var sw = Stopwatch.StartNew();
        var res = new TongRunResult { Scan = r, Plans = plans };
        // TongRun: thư mục PDF + thư mục con giống nguồn được tạo khi đặt tên PDF (trước khi xuất)
        Directory.CreateDirectory(r.OutFolder);
        foreach (var sd in TongFilePlanner.SubDirsToCreate(r)) Directory.CreateDirectory(r.OutFolder + sd);
        progress?.Report(new TongProgress(0, plans.Count, "", r.NTop + " muc trong file tong -> " + r.Jobs.Count + " muc in, "
            + r.Files.Count + " file chi tiet can xu ly."));

        int nF = plans.Count;
        for (int f = 0; f < nF; f++)
        {
            if (ct.IsCancellationRequested) { res.Canceled = true; break; }
            var fp = plans[f];
            progress?.Report(new TongProgress(f + 1, nF, fp.Path, "[" + (f + 1) + "/" + nF + "] " + TongUtil.GetFileName2(fp.Path)
                + "  (" + fp.Jobs.Count + " muc)"));
            var w = BuildWork(r, fp, s);
            res.Works.Add(w);
            HostResult? hr = null;
            if (w.Plan != null && w.Plan.Pdfs.Count > 0)
            {
                hr = host.Print(w.Plan, popt, ct);
                foreach (var x in hr.Warnings)
                {
                    if (x.StartsWith(HostLog.HashPrefix, StringComparison.Ordinal)) res.HashLog.Add(x[HostLog.HashPrefix.Length..]);
                    else res.Warnings.Add(TongUtil.GetFileName2(fp.Path) + ": " + x);
                }
                if (hr.Xls != null) res.Xls.AddRange(hr.Xls);
                if (!hr.Ok && hr.UserMessage == "Đã hủy.") res.Canceled = true;
            }
            ApplyResult(r, w, hr);
            foreach (var j in fp.Jobs)
                if (r.Jobs[j].Done)
                    progress?.Report(new TongProgress(f + 1, nF, fp.Path, "     OK  " + TongReport.Rel(r.Jobs[j].OutPdf, r.OutFolder)));
            if (res.Canceled) break;
        }

        res.Exported = r.Jobs.Count(j => j.Done);
        res.Report = TongReport.Build(r, false, DateTime.Now);
        TongReport.WriteOutputs(r, res.Report);
        res.Elapsed = sw.Elapsed;
        return res;
    }

    /// <summary>
    /// Ghi <c>BAO_CAO_XUAT_yyyyMMdd_HHmmss.txt</c> như phần mềm 7.1 (TongExport): báo cáo + phần "XỬ LÝ Ô ###" (nếu có)
    /// + "Thời gian thực hiện", UTF-8 có BOM. Trả đường dẫn ("" nếu thư mục không có / lỗi ghi).
    /// </summary>
    public static string WriteBaoCao(TongRunResult res, TimeSpan elapsed)
    {
        var r = res.Scan;
        if (r.Error != null || r.OutFolder.Length == 0) return "";
        var sb = new StringBuilder(res.Report);
        var hls = HashLogLines(res.HashLog);
        if (hls.Count > 0) sb.Append("\r\n\r\nXỬ LÝ Ô ### (số dài hơn cột) – ").Append(hls.Count).Append(" chỗ:\r\n").Append(string.Join("\r\n", hls));
        sb.Append("\r\nThời gian thực hiện: ").Append((int)elapsed.TotalMinutes).Append(" phút ").Append(elapsed.Seconds).Append(" giây");
        try
        {
            if (!Directory.Exists(r.OutFolder)) return "";
            var p = Path.Combine(r.OutFolder, "BAO_CAO_XUAT_" + DateTime.Now.ToString("yyyyMMdd_HHmmss") + ".txt");
            File.WriteAllText(p, sb.ToString(), new UTF8Encoding(true));
            return p;
        }
        catch { return ""; }
    }

    /// <summary>Phần mềm 7.1 <c>HashLogLines</c>: dòng nhật ký ### (ASCII) → tiếng Việt để hiện.</summary>
    public static List<string> HashLogLines(IEnumerable<string> raw)
    {
        var res = new List<string>();
        foreach (var line in raw)
        {
            var s = line.Trim();
            if (s.Length == 0) continue;
            s = s.Replace(" noi them ", " nới thêm ").Replace("(chua hao font khi in: ", "(chừa hao phông chữ khi in: ")
                 .Replace(" thu chu cho vua (so qua dai: ", " thu nhỏ chữ riêng ô này cho vừa (số quá dài: ")
                 .Replace(" noi ", " nới ").Replace("| cot ", "| cột ").Replace("| o ", "| ô ").Replace("(o ", "(ô ");
            res.Add(s);
        }
        return res;
    }

    // ================================================================
    //  TongDoFile – phần lập kế hoạch
    // ================================================================

    /// <summary>
    /// Lập PrintPlan cho 1 file chi tiết theo đúng trình tự <c>TongDoFile</c>. Không đụng tới host.
    /// Trạng thái DupOf / Hm / Note đã do <see cref="TongFilePlanner.PlanFile"/> ghi.
    /// </summary>
    public static TongFileWork BuildWork(TongScanResult r, TongFilePlan fp, TongPrintSettings s)
    {
        var w = new TongFileWork { File = fp };
        if (fp.Error != null) return w;
        var J = r.Jobs;
        DtWorkbook dt;
        try { dt = DtWorkbook.Open(fp.Path); }
        catch
        {
            // NPOI đọc được lúc lập kế hoạch nhưng không mở lại được – coi như Workbooks.Open lỗi
            fp.Error = "Khong mo duoc file: " + fp.Path;
            foreach (var i in fp.Jobs) J[i].Note = fp.Error;
            return w;
        }
        var ps = s.ToPlanSettings();
        var m = new PlanModel(dt);
        // TongOpenWb: UHCapture ngay khi mở ; TongDoFile: tên dự án / công trình, viết HOA THKP, ẩn số 0, ẩn "Bằng chữ"
        var uh = Proc71.UHCapture(m);
        var pending = new List<PlanOp>();
        m.Sink = pending;
        Proc71.TongApplyNames(m, s.TenDuAn, s.TenCongTrinh);
        if (!s.NoUpper) Proc71.TongUpperTHKP(m);
        if (!s.ShowZeros) Proc71.TongSetDisplayZeros(m, false);
        Proc71.TongHideBangChu(m, s.KeepBangChu);
        Proc71.TongHideNames(m, s.AnDuAn, s.AnCongTrinh);
        // ResetOriOrd: hướng / thứ tự riêng của file trước không lan sang (mảng tạo mới cho từng file)

        var pdfs = new List<PdfJob>();
        void Take(PdfJob job)
        {
            pdfs.Add(job with { Steps = pending.Concat(job.Steps).ToList() });
            pending = new List<PlanOp>();
            m.Sink = pending;
        }

        // ---- mục TB / RAW: mỗi sheet 1 PDF (TongExportSheetJob) ----
        foreach (var jx in fp.SheetJobs)
        {
            var j = J[jx];
            if (j.Kind == TongKind.Tb)
            {
                // gSelSheet chỉ có 8 (TH chi phí TB) → AlignAndExportOneWorkbook
                var sel = new bool[N1 + 1]; var ord = Enumerable.Repeat(99, N1 + 1).ToArray();
                sel[8] = true; ord[8] = 1;
                var (job, _) = new OneHmPlanner(m, ps, sel, ord, new int[N1 + 1]).Build(uh, j.OutPdf);
                if (job != null) { Take(job); w.SheetMarks.Add(new TongPdfMark(j.OutPdf, jx)); continue; }
                // không nhận được sheet TB chuẩn → in nguyên sheet
            }
            var ws = m.Sheets.FirstOrDefault(x => string.Equals(x.SheetName, j.SheetNm, StringComparison.OrdinalIgnoreCase));
            if (ws == null) { w.SheetNotes[jx] = "Khong thay sheet '" + j.SheetNm + "'"; continue; }
            const string F = "TongExportSheetJob";
            m.MakeVisible(ws, F);
            m.Emit(new HostProc { Sheet = ws.SheetName, Name = "FixIntDecimalsWs", From = "FixIntDecimals" });
            m.Emit(new HostFixHash { Sheet = ws.SheetName, From = "FixHashCells" });   // ô số / ngày hiện ### → nới cột / thu chữ
            Proc71.UHReapply(m, uh, ws);                                            // ẩn lại dòng người dùng đã ẩn
            Take(new PdfJob { Output = j.OutPdf, Sheets = new() { ws.SheetName }, MoveToFront = false });
            w.SheetMarks.Add(new TongPdfMark(j.OutPdf, jx));
        }

        if (fp.MultiHm && fp.HmPdfs.Count > 0) BuildMulti(r, fp, s, ps, m, dt, uh, w, pdfs, ref pending);
        else if (!fp.MultiHm && fp.SingleJob >= 0)
        {
            var first = J[fp.SingleJob];
            var sel = new bool[N1 + 1]; var ord = Enumerable.Repeat(99, N1 + 1).ToArray(); var ori = new int[N1 + 1];
            var sel1 = Vba71.TongParseSel(s.Sel1, "8,1,2,3,5", N1);
            if (first.Sel.Length > 0)
            {
                // TongSel1FromRow: mã theo HM (6 = TB) → mã file 1 HM (8 = TB) ; hướng riêng TongParseOri
                sel1 = Vba71.TongParseSel(first.Sel, "", NH).Select(k => k == 6 ? 8 : k).ToList();
                var o6 = Vba71.TongParseOri(first.Sel, NH);
                for (int kk = 1; kk <= NH; kk++)
                    if (kk == 6) ori[8] = o6[kk]; else ori[kk] = o6[kk];
            }
            for (int k = 0; k < sel1.Count; k++) { sel[sel1[k]] = true; ord[sel1[k]] = k + 1; }
            if (sel[8] && first.Sel.Length == 0)
            {
                // mặc định: TH chi phí TB chỉ in khi tên hạng mục có "Lắp đặt" / "Thiết bị"
                var hn1 = dt.HmName1();
                if (hn1.Length == 0) hn1 = first.Nm;
                if (!DtWorkbook.HmIsTB(hn1)) sel[8] = false;
            }
            if (sel[8]) sel[8] = Proc71.TongTBHasData(dt.FindSheet1(8));
            m.SyncVisibility("FindSheetByMarkerOrName");
            if (s.NoDGCT) sel[3] = false;
            var (job, _) = new OneHmPlanner(m, ps, sel, ord, ori).Build(uh, first.OutPdf);
            if (job != null) { Take(job); w.SingleMark = new TongPdfMark(first.OutPdf, fp.SingleJob); }
            else w.SinglePlanFailed = true;
        }

        if (pdfs.Count > 0) w.Plan = new PrintPlan { Source = Path.GetFullPath(fp.Path), Steps = new(), Pdfs = pdfs, OpenScreenUpdating = false };
        return w;
    }

    /// <summary>Nhánh file nhiều hạng mục của TongDoFile: gSelN / gOrderN / gOrdNH / gOriN / gForcePdf → ProcessWorkbookNHM.</summary>
    static void BuildMulti(TongScanResult r, TongFilePlan fp, TongPrintSettings s, PlanSettings ps, PlanModel m, DtWorkbook dt,
        Dictionary<string, List<int[]>> uh, TongFileWork w, List<PdfJob> pdfs, ref List<PlanOp> pending)
    {
        var J = r.Jobs;
        var names = fp.HmNames;
        var sel = new NHmSel();
        var lst = fp.HmPdfs;
        w.HmMarks = lst.Select(h => new TongPdfMark(h.Pdf, h.Job)).ToList();

        // sheet + thứ tự theo cấu hình; sheet chỉ có ở lựa chọn riêng của mục nào đó → xếp sau cùng
        var selIds = Vba71.TongParseSel(s.SelN, "6,1,2,3,5", NH);
        var ordIds = new List<int>(selIds);
        foreach (var h in lst)
            if (J[h.Job].Sel.Length > 0)
                foreach (var id in Vba71.TongParseSel(J[h.Job].Sel, "", NH))
                    if (!ordIds.Contains(id)) ordIds.Add(id);
        for (int sp = 0; sp < ordIds.Count; sp++) sel.OrderN[ordIds[sp]] = sp + 1;

        int tbOk = 0;
        bool TbOk()
        {
            if (tbOk == 0)
            {
                tbOk = Proc71.TongTBHasData(dt.FindSheet1(8)) ? 1 : 2;
                m.SyncVisibility("FindSheetByMarkerOrName");
            }
            return tbOk == 1;
        }
        string HmNm(int hm) => hm >= 1 && hm <= names.Count ? names[hm - 1] : "";

        foreach (var h in lst)
        {
            int hm = h.Hm;
            var j = J[h.Job];
            if (j.Sel.Length > 0)
            {
                var jIds = Vba71.TongParseSel(j.Sel, "", NH);
                var jOri = Vba71.TongParseOri(j.Sel, NH);
                for (int sp = 0; sp < jIds.Count; sp++) sel.OrdNH[jIds[sp], hm] = sp + 1;
                for (int b = 1; b <= NH; b++) sel.OriN[b, hm] = jOri[b];
                foreach (var id in jIds)
                    switch (id)
                    {
                        case 6:
                            sel.SelN[6, hm] = TbOk();
                            // mục "cả file": TB chỉ đi hạng mục thiết bị (tên có Lắp đặt / Thiết bị)
                            if (h.Job == fp.WholeJob) sel.SelN[6, hm] = sel.SelN[6, hm] && DtWorkbook.HmIsTB(HmNm(hm));
                            break;
                        case 3: sel.SelN[3, hm] = !s.NoDGCT; break;
                        default: sel.SelN[id, hm] = true; break;
                    }
            }
            else
            {
                foreach (var id in selIds)
                    switch (id)
                    {
                        case 6: break;                                  // TH chi phí TB: xét bên dưới
                        case 3: sel.SelN[3, hm] = !s.NoDGCT; break;
                        default: sel.SelN[id, hm] = true; break;        // Giá tháng (5) → đi kèm MỌI hạng mục
                    }
            }
            sel.ForcePdf[hm] = h.Pdf;
        }
        if (selIds.Contains(6))
            foreach (var h in lst)
                if (J[h.Job].Sel.Length == 0 && DtWorkbook.HmIsTB(HmNm(h.Hm)))
                    sel.SelN[6, h.Hm] = TbOk();

        // gHM_XuatKieu = "TACH", gHM_TenTheoHM = False, thứ tự HM theo file (API_SetHmOrder "")
        var psN = ps with { Ghep = false, TenHM = false, HmOrd = "", CustN = "" };
        var nh = new NHmPlanner(m, psN, names, sel);
        var folder = Path.GetDirectoryName(Path.GetFullPath(fp.Path))!;
        var bn = Path.GetFileName(fp.Path);
        int dot = bn.LastIndexOf('.');
        var (jobs, msg) = nh.Build(uh, folder, dot > 0 ? bn[..dot] : bn);
        if (jobs == null) { w.NhmPlanError = msg; return; }
        w.NhmWarn = nh.Warn;
        // các bước chung của ProcessWorkbookNHM (và những gì còn treo) chạy trước PDF đầu tiên
        for (int i = 0; i < jobs.Count; i++)
        {
            var jb = jobs[i];
            if (i == 0) jb = jb with { Steps = pending.Concat(jb.Steps).ToList() };
            pdfs.Add(jb);
        }
        pending = new List<PlanOp>();
        m.Sink = pending;
    }

    // ================================================================
    //  TongDoFile – ghi kết quả vào mục
    // ================================================================

    /// <summary>Đánh Done / Note cho các mục của file theo PDF host đã tạo (như các nhánh sau khi xuất của TongDoFile).</summary>
    static void ApplyResult(TongScanResult r, TongFileWork w, HostResult? hr)
    {
        var J = r.Jobs;
        var made = new HashSet<string>(hr?.Pdfs ?? Array.Empty<string>(), StringComparer.OrdinalIgnoreCase);
        string hostErr = hr == null || hr.Ok ? "" : (hr.UserMessage ?? "");
        bool Made(string p) => made.Contains(p) && File.Exists(p);

        foreach (var (jx, note) in w.SheetNotes) J[jx].Note = note;
        foreach (var mk in w.SheetMarks)
        {
            var j = J[mk.Job];
            j.Done = Made(mk.Pdf);
            if (!j.Done && j.Note.Length == 0) j.Note = "Loi xuat PDF: " + (hostErr.Length > 0 ? hostErr : "khong ro");
        }

        if (w.HmMarks != null)
        {
            // gLastErr2: lỗi planner / lỗi host / cảnh báo "Bo qua:"
            string err2 = w.NhmPlanError ?? (hostErr.Length > 0 ? hostErr : (w.NhmWarn.Length > 0 ? "Bo qua:" + w.NhmWarn : ""));
            foreach (var mk in w.HmMarks)
            {
                var j = J[mk.Job];
                if (mk.Pdf == j.OutPdf) j.Done = Made(j.OutPdf);
                else if (Made(mk.Pdf)) j.Done = true;
                if (!j.Done) j.Note = "Loi xuat PDF: " + (err2.Length > 0 ? err2.Replace("\n", " ") : "khong ro");
                if (j.Done && err2.Length > 0) j.Note += (j.Note.Length > 0 ? " ; " : "") + "Canh bao: " + err2.Replace("\n", " ");
            }
        }

        if (w.SingleMark != null || w.SinglePlanFailed)
        {
            var j = J[w.File.SingleJob];
            j.Done = w.SingleMark != null && Made(w.SingleMark.Pdf);
            if (!j.Done) j.Note = "Loi xuat PDF: " + (hostErr.Length > 0 ? hostErr : "khong tim thay sheet du toan");
        }
    }
}
