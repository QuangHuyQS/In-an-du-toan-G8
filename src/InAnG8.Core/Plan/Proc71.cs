using InAnG8.Core.Detect;
using NPOI.SS.UserModel;

namespace InAnG8.Core.Plan;

/// <summary>
/// Các thủ tục 7.1 quyết định được từ giá trị ô – chuyển 1:1, chạy trên <see cref="PlanModel"/> (ghi op + áp lên mô hình).
/// Dùng chung cho file 1 HM (AlignAndExportOneWorkbook) và nhiều HM (ProcessWorkbookNHM, làm sau).
/// </summary>
public static class Proc71
{
    /// <summary>Sheet thuộc vòng "mọi sheet đang hiện hoặc tên có GIA THANG" của các hàm Tong*.</summary>
    static bool VisOrGiaThang(PlanModel m, ISheet ws) => m.IsVisible(ws) || VnText.Has(VnText.NormUp(ws.SheetName), "GIA THANG");

    // ------------------------------------------------------------
    //  UHCapture / UHReapply – dòng người dùng đã ẩn sẵn trong file
    // ------------------------------------------------------------

    /// <summary>VBA <c>UHCapture</c> (gọi ngay khi mở file): tên sheet → các khoảng dòng ẩn, bỏ khoảng chứa dòng tiêu đề hạng mục.</summary>
    public static Dictionary<string, List<int[]>> UHCapture(PlanModel m)
    {
        var d = new Dictionary<string, List<int[]>>();
        foreach (var ws in m.Sheets)
        {
            var runs = new List<int[]>();
            int lastR = PlanModel.UsedLastRow(ws), r0 = 0;
            bool inRun = false;
            for (int r = 1; r <= lastR; r++)
            {
                if (PlanModel.RowHidden(ws, r)) { if (!inRun) { r0 = r; inRun = true; } }
                else if (inRun)
                {
                    if (!UHRunHasHeader(ws, r0, r - 1)) runs.Add(new[] { r0, r - 1 });
                    inRun = false;
                }
            }
            if (inRun && !UHRunHasHeader(ws, r0, lastR)) runs.Add(new[] { r0, lastR });
            if (runs.Count > 0) d[ws.SheetName] = runs;
        }
        return d;
    }

    /// <summary>VBA <c>UHRunHasHeader</c>: đoạn dòng có ô (cột A..F) = "HM" / "THM" / chứa "HANG MUC".</summary>
    static bool UHRunHasHeader(ISheet ws, int r0, int r1)
    {
        for (int r = r0; r <= r1; r++)
            for (int c = 1; c <= 6; c++)
            {
                var up = Vba71.UpT(Vba71.SafeText2(ws, r, c));
                if (up == "HM" || up == "THM" || VnText.Has(up, "HANG MUC")) return true;
            }
        return false;
    }

    /// <summary>VBA <c>UHReapply</c>: ẩn lại đúng các khoảng đã ghi (luôn gán, như 7.1).</summary>
    public static void UHReapply(PlanModel m, Dictionary<string, List<int[]>> uh, ISheet ws)
    {
        if (!uh.TryGetValue(ws.SheetName, out var runs)) return;
        m.SetRowsHidden(ws, runs.SelectMany(x => Enumerable.Range(x[0], x[1] - x[0] + 1)), true, "UHReapply", onlyChanges: false);
    }

    // ------------------------------------------------------------
    //  Tong* (tùy chọn dùng chung)
    // ------------------------------------------------------------

    /// <summary>VBA <c>TongSetDisplayZeros</c>: mọi sheet đang hiện (hoặc tên có GIA THANG – cho hiện luôn) đặt DisplayZeros.</summary>
    public static void TongSetDisplayZeros(PlanModel m, bool show)
    {
        foreach (var ws in m.Sheets)
        {
            if (!VisOrGiaThang(m, ws)) continue;
            m.MakeVisible(ws, "TongSetDisplayZeros");
            ws.DisplayZeros = show;
            m.Emit(new DisplayZeros { Sheet = ws.SheetName, Show = show, From = "TongSetDisplayZeros" });
        }
    }

    /// <summary>VBA <c>TongHideBangChu</c>.</summary>
    public static void TongHideBangChu(PlanModel m, bool keepBangChu)
    {
        foreach (var ws in m.Sheets)
            if (VisOrGiaThang(m, ws)) TongHideBangChuWs(m, ws, keepBangChu);
    }

    /// <summary>VBA <c>TongHideBangChuWs</c>: ẩn dòng có ô chữ (A..C) bắt đầu "THOI DIEM LAP" / "BANG CHU".</summary>
    public static void TongHideBangChuWs(PlanModel m, ISheet ws, bool keepBangChu)
    {
        int lastR = Math.Min(PlanModel.UsedLastRow(ws), 6000);
        if (lastR < 2) return;
        var rows = new List<int>();
        for (int r = 1; r <= lastR; r++)
            for (int c = 1; c <= 3; c++)
            {
                if (Vba71.Value2(ws, r, c) is not string s) continue;
                var up = Vba71.UpT(s);
                if (VnText.Left(up, 13) == "THOI DIEM LAP" || (VnText.Left(up, 8) == "BANG CHU" && !keepBangChu))
                { rows.Add(r); break; }
            }
        m.SetRowsHidden(ws, rows, true, "TongHideBangChuWs");
    }

    /// <summary>VBA <c>TongApplyNames</c>: thay tên dự án / công trình ở cột A (giữ tiền tố trước dấu ":").</summary>
    public static void TongApplyNames(PlanModel m, string duAn, string congTrinh)
    {
        duAn = VnText.VbTrim(duAn); congTrinh = VnText.VbTrim(congTrinh);
        if (duAn.Length == 0 && congTrinh.Length == 0) return;
        foreach (var ws in m.Sheets)
        {
            if (!VisOrGiaThang(m, ws)) continue;
            int lastR = Math.Min(PlanModel.UsedLastRow(ws), 6000);
            for (int r = 1; r <= lastR; r++)
            {
                int kind = NameLabel(ws, r, out var t, out int p);
                string newV = "";
                if (duAn.Length > 0 && kind == 1) newV = t[..p].TrimEnd(' ') + " " + duAn;
                else if (congTrinh.Length > 0 && kind == 2) newV = t[..p].TrimEnd(' ') + " " + congTrinh;
                if (newV.Length > 0) m.SetText(ws, r, 1, newV, "TongApplyNames");
            }
        }
    }

    /// <summary>Ô A của dòng <paramref name="r"/> là nhãn tên (như TongApplyNames): 1 = "Tên dự án:" / "Dự án:",
    /// 2 = "Tên công trình:" / "Công trình:", 0 = không. <paramref name="p"/> = vị trí sau dấu ":".</summary>
    static int NameLabel(ISheet ws, int r, out string t, out int p)
    {
        p = 0; t = "";
        if (Vba71.Value2(ws, r, 1) is not string s) return 0;
        t = s;
        p = s.IndexOf(':') + 1;
        if (p <= 0 || p >= 30) return 0;
        var up = Vba71.UpT(s[..(p - 1)]);
        return up is "TEN DU AN" or "DU AN" ? 1 : up is "TEN CONG TRINH" or "CONG TRINH" ? 2 : 0;
    }

    /// <summary>INAN-F23 (mới, 7.1 không có): ẩn dòng tên dự án / công trình ở cột A mọi sheet đang hiện (hoặc Giá tháng).</summary>
    public static void TongHideNames(PlanModel m, bool anDuAn, bool anCongTrinh)
    {
        if (!anDuAn && !anCongTrinh) return;
        foreach (var ws in m.Sheets)
            if (VisOrGiaThang(m, ws)) TongHideNamesWs(m, ws, anDuAn, anCongTrinh);
    }

    /// <summary>INAN-F23: ẩn dòng tên trên 1 sheet – gọi lại ngay trước khi xuất (sau các bước hiện lại toàn bộ dòng), như TongHideBangChuWs.</summary>
    public static void TongHideNamesWs(PlanModel m, ISheet ws, bool anDuAn, bool anCongTrinh)
    {
        if (!anDuAn && !anCongTrinh) return;
        int lastR = Math.Min(PlanModel.UsedLastRow(ws), 6000);
        var rows = new List<int>();
        for (int r = 1; r <= lastR; r++)
        {
            int kind = NameLabel(ws, r, out _, out _);
            if ((kind == 1 && anDuAn) || (kind == 2 && anCongTrinh)) rows.Add(r);
        }
        m.SetRowsHidden(ws, rows, true, "TongHideNamesWs");
    }

    /// <summary>
    /// INAN-F25 (mới, 7.1 không có): sheet Công trình – tiêu đề "BẢNG DỰ TOÁN HẠNG MỤC…" → "BẢNG KHỐI LƯỢNG HẠNG MỤC…"; ẩn số ở cột O dòng "HM".
    /// Chỉ phát thao tác cho host, KHÔNG sửa mô hình: HM sau còn dò khối theo chữ tiêu đề gốc (Blocks71.TitleMarkers).
    /// </summary>
    public static void CtBangKhoiLuong(PlanModel m, ISheet ws, bool tieuDe, bool anSoHm)
    {
        const string F = "CtBangKhoiLuong";
        if (!tieuDe && !anSoHm) return;
        int lastR = Math.Min(PlanModel.UsedLastRow(ws), 6000);
        var so = new List<string>();
        for (int r = 1; r <= lastR; r++)
        {
            if (tieuDe)
                for (int c = 1; c <= 3; c++)
                    if (Vba71.Value2(ws, r, c) is string s && VnText.Left(Vba71.UpT(s), 21) == "BANG DU TOAN HANG MUC")
                    {
                        var t = s.Normalize(System.Text.NormalizationForm.FormC);
                        var moi = System.Text.RegularExpressions.Regex.Replace(t, @"dự\s+toán",
                            x => x.Value == x.Value.ToUpperInvariant() ? "KHỐI LƯỢNG" : char.IsUpper(x.Value[0]) ? "Khối lượng" : "khối lượng",
                            System.Text.RegularExpressions.RegexOptions.IgnoreCase);
                        if (moi != t) m.Emit(new SetText { Sheet = ws.SheetName, From = F, Cell = Vba71.ColL(c) + r, Text = moi });
                        break;
                    }
            if (anSoHm && Vba71.Value2(ws, r, 5) is string e && VnText.VbTrim(e).ToUpperInvariant() == "HM" && Vba71.Value2(ws, r, 15) is double)
                so.Add("O" + r);
        }
        if (so.Count > 0) m.Emit(new SetNumberFormat { Sheet = ws.SheetName, From = F, Cells = so, Format = ";;;" });
    }

    /// <summary>VBA <c>TongUpperTHKP</c>: sheet tên có "THKP" (kể cả sheet ẩn) – viết HOA dòng Tên dự án / công trình / hạng mục.</summary>
    public static void TongUpperTHKP(PlanModel m)
    {
        foreach (var ws in m.Sheets)
        {
            if (!VnText.Has(VnText.NormUp(ws.SheetName), "THKP")) continue;
            int lastR = Math.Min(PlanModel.UsedLastRow(ws), 2000);
            for (int r = 1; r <= lastR; r++)
            {
                var t = Vba71.SafeText2(ws, r, 1);
                var up = Vba71.UpT(t);
                if (VnText.Left(up, 9) == "TEN DU AN" || VnText.Left(up, 14) == "TEN CONG TRINH" || VnText.Left(up, 12) == "TEN HANG MUC")
                {
                    var u = t.ToUpperInvariant();   // UCase$
                    if (!string.Equals(t, u, StringComparison.Ordinal)) m.SetText(ws, r, 1, u, "TongUpperTHKP");
                }
            }
        }
    }

    /// <summary>VBA <c>TongTBHasData</c>: TH chi phí TB có số (dòng "TONG CONG" cột F/I, hoặc cả cột F/I từ dòng 5) khác 0.</summary>
    public static bool TongTBHasData(ISheet? ws)
    {
        if (ws == null) return false;
        int lastR = Math.Min(PlanModel.UsedLastRow(ws), 3000), totR = 0;
        for (int r = 1; r <= lastR; r++)
            if (VnText.Left(Vba71.UpT(Vba71.SafeText2(ws, r, 2)), 9) == "TONG CONG") totR = r;
        foreach (var c in new[] { 6, 9 })
        {
            if (totR > 0) { if (Big(Vba71.Value2(ws, totR, c))) return true; }
            else for (int r = 5; r <= lastR; r++) if (Big(Vba71.Value2(ws, r, c))) return true;
        }
        return false;

        // IsNumeric(v) And Not IsEmpty(v) And Abs(CDbl(v)) > 0.5
        static bool Big(object? v) => v switch
        {
            double d => Math.Abs(d) > 0.5,
            bool b => b,   // CDbl(True) = -1
            string s => double.TryParse(s, System.Globalization.NumberStyles.Any, System.Globalization.CultureInfo.CurrentCulture, out var x) && Math.Abs(x) > 0.5,
            _ => false,
        };
    }

    // ------------------------------------------------------------
    //  Định dạng
    // ------------------------------------------------------------

    /// <summary>
    /// VBA <c>RefreshTwoRowHeaderMerge</c>: bỏ gộp vùng tiêu đề 2 dòng rồi gộp lại: cột thường gộp dọc r1:r2,
    /// nhóm split (cặp cột) chỉ gộp ngang ở dòng r1.
    /// </summary>
    public static void RefreshTwoRowHeaderMerge(PlanModel m, ISheet ws, int r1, int r2, int colFrom, int colTo, int[] splitPairs)
    {
        const string F = "RefreshTwoRowHeaderMerge";
        m.UnMerge(ws, r1, colFrom, r2, colTo, F);
        for (int c = colFrom; c <= colTo; c++)
        {
            bool inSplit = false;
            for (int p = 0; p + 1 < splitPairs.Length; p += 2)
                if (c >= splitPairs[p] && c <= splitPairs[p + 1]) { inSplit = true; break; }
            if (!inSplit) m.Merge(ws, r1, c, r2, c, F);
        }
        for (int p = 0; p + 1 < splitPairs.Length; p += 2)
            if (splitPairs[p + 1] > splitPairs[p]) m.Merge(ws, r1, splitPairs[p], r1, splitPairs[p + 1], F);
    }

    /// <summary>
    /// VBA <c>FixIntDecimals</c>: ô số trong vùng in (kể cả dòng / cột ẩn) có định dạng "…​.##" mà giá trị làm tròn theo số chữ số lẻ
    /// là số nguyên → bỏ phần ".##" của định dạng (NfDropHashDecimals). Gom ô cùng định dạng mới thành vùng.
    /// </summary>
    public static void FixIntDecimals(PlanModel m, ISheet ws, (int R1, int C1, int R2, int C2) pa)
    {
        var byFmt = new Dictionary<string, List<(int, int)>>();
        var cache = new Dictionary<string, string>();
        for (int r = pa.R1; r <= pa.R2; r++)
        {
            var row = ws.GetRow(r - 1);
            if (row == null) continue;
            for (int c = pa.C1; c <= pa.C2; c++)
            {
                if (Vba71.Value2(ws, r, c) is not double x || Math.Abs(x) >= 1e15) continue;
                var nf = row.GetCell(c - 1)?.CellStyle?.GetDataFormatString() ?? "";
                if (!nf.Contains(".#")) continue;
                if (!cache.TryGetValue(nf, out var nf2)) cache[nf] = nf2 = Vba71.NfDropHashDecimals(nf);
                if (nf2.Length == 0) continue;
                if (!Vba71.RoundsToInteger(x, Vba71.NfHashDecimals(nf))) continue;
                if (!byFmt.TryGetValue(nf2, out var l)) byFmt[nf2] = l = new();
                l.Add((r, c));
            }
        }
        foreach (var (fmt, cells) in byFmt)
            m.Emit(new SetNumberFormat { Sheet = ws.SheetName, From = "FixIntDecimals", Format = fmt, Cells = PlanModel.ToAreas(cells) });
    }

    /// <summary>
    /// VBA <c>EnsureBottomBordersInPrintArea</c> (HairToThin bỏ dòng ẩn + kẻ đáy dòng cuối vùng in) tính từ viền trong file:
    /// ô (dòng đang hiện) có nét dưới "hair" → nét liền mảnh, giữ màu (gom vùng: cạnh dưới + cạnh ngang bên trong);
    /// ô dòng cuối vùng in chưa có nét dưới → nét liền mảnh màu tự động.
    /// Chỉ đúng khi mô hình biết đủ dòng ẩn (sheet không có bước ẩn dòng do host đo).
    /// </summary>
    /// <param name="lastVisible">true = VBA <c>EnsureBorders2</c> (nhiều HM): kẻ đáy dòng HIỆN cuối cùng của vùng in thay cho dòng cuối.</param>
    public static void EnsureBottomBordersInPrintArea(PlanModel m, ISheet ws, (int R1, int C1, int R2, int C2) pa, string from, bool lastVisible = false)
    {
        var hair = new List<(int, int)>();
        for (int r = pa.R1; r <= pa.R2; r++)
        {
            if (PlanModel.RowHidden(ws, r)) continue;
            for (int c = pa.C1; c <= pa.C2; c++)
                if (Vba71.EdgeStyle(ws, r, c, 'B') == BorderStyle.Hair) hair.Add((r, c));
        }
        // Gom vùng chữ nhật liền (Excel không nhận Borders trên Range nhiều vùng): cạnh ngang bên trong + cạnh dưới.
        // Khác 7.1 (gán từng ô) chỉ ở cách Excel LƯU cạnh chung 2 ô (ô đơn được ghi luôn cạnh trái thấy từ ô kề) –
        // nét in ra như nhau; WorkbookDiff so viền theo cạnh thực thấy (xem docs/lech_co_chu_y.md).
        foreach (var a in PlanModel.ToAreas(hair))
        {
            if (RowsOf(a) > 1)
                m.Emit(new SetBorder { Sheet = ws.SheetName, From = from, Range = a, Edge = "insideH", KeepColor = true });
            m.Emit(new SetBorder { Sheet = ws.SheetName, From = from, Range = a, Edge = "bottom", KeepColor = true });
        }
        int lr = pa.R2;
        if (lastVisible) while (lr > pa.R1 && PlanModel.RowHidden(ws, lr)) lr--;
        var last = new List<(int, int)>();
        for (int c = pa.C1; c <= pa.C2; c++)
            if (Vba71.EdgeStyle(ws, lr, c, 'B') == BorderStyle.None) last.Add((lr, c));
        foreach (var a in PlanModel.ToAreas(last))
            m.Emit(new SetBorder { Sheet = ws.SheetName, From = from, Range = a, Edge = "bottom" });

        static int RowsOf(string a)
        {
            if (!a.Contains(':')) return 1;
            var p = a.Split(':');
            static int Row(string x) => int.Parse(new string(x.Where(char.IsDigit).ToArray()));
            return Row(p[1]) - Row(p[0]) + 1;
        }
    }
    // ------------------------------------------------------------
    //  Giá tháng / Công trình (dùng chung 1 HM và nhiều HM)
    // ------------------------------------------------------------

    /// <summary>VBA <c>GiaThangHideMaSo</c>: ẩn cột tiêu đề "MA SO" (dòng 1..8, cột A..F).</summary>
    public static void GiaThangHideMaSo(PlanModel m, ISheet ws, bool gtShowMaSo)
    {
        if (gtShowMaSo) return;
        for (int r = 1; r <= 8; r++)
            for (int c = 1; c <= 6; c++)
                if (Vba71.UpT(Vba71.SafeText2(ws, r, c)) == "MA SO")
                {
                    m.SetColsHidden(ws, c, c, true, "GiaThangHideMaSo");
                    return;
                }
    }

    /// <summary>
    /// VBA <c>CTWrapDanhMuc</c>: pha ĐỌC chọn các ô cột F cần xét (dòng hiện trong vùng in, không gộp, có chữ) kèm độ dài chữ
    /// và cờ xuống dòng; host (biết độ rộng cột F thật sau AutoFit) quyết định bật xuống dòng, AutoFit dòng và nới 10 %.
    /// Args: "r:len:wrap" (wrap 1/0) cho từng ô; ô số (chữ hiển thị do host đo) ghi len = -1.
    /// </summary>
    public static void CTWrapDanhMuc(PlanModel m, ISheet ws, (int R1, int C1, int R2, int C2) pa)
    {
        var args = new List<string>();
        for (int r = pa.R1; r <= pa.R2; r++)
        {
            if (PlanModel.RowHidden(ws, r) || PlanModel.InMerge(ws, r, 6)) continue;
            var v = Vba71.Value2(ws, r, 6);
            int len;
            if (v is string s) { len = s.Length; if (len == 0) continue; }
            else if (v == null) continue;
            else len = -1;                              // số / lỗi / bool: .Text do host đọc
            bool wrap = ws.GetRow(r - 1)?.GetCell(5)?.CellStyle?.WrapText ?? false;
            args.Add($"{r}:{len}:{(wrap ? 1 : 0)}");
        }
        if (args.Count == 0) return;
        m.Emit(new HostProc { Sheet = ws.SheetName, Name = "CTWrapDanhMuc", From = "CTWrapDanhMuc", Args = args });
    }

    /// <summary>
    /// VBA <c>GiaThangWrapGhiChu</c>: cột "Ghi chú" rộng 38 + xuống dòng + căn giữa dọc từ dòng tiêu đề+1 tới dòng cuối UsedRange,
    /// rồi AutoFit chiều cao các dòng ĐANG HIỆN.
    /// </summary>
    public static void GiaThangWrapGhiChu(PlanModel m, ISheet ws)
    {
        const string F = "GiaThangWrapGhiChu";
        int hr = 0, gc = 0;
        for (int r = 1; r <= 8 && gc == 0; r++)
            for (int c = 1; c <= 15; c++)
                if (VnText.Left(Vba71.UpT(Vba71.SafeText2(ws, r, c)), 7) == "GHI CHU") { hr = r; gc = c; break; }
        if (gc == 0) return;
        int lastR = PlanModel.UsedLastRow(ws);
        m.SetColWidth(ws, gc, gc, 38, F);
        if (lastR <= hr) return;
        m.Emit(new SetAlign { Sheet = ws.SheetName, From = F, Range = PlanModel.Addr(hr + 1, gc, lastR, gc), Wrap = true, Vertical = "center" });
        if (ws.IsColumnHidden(0)) return;   // SpecialCells(xlCellTypeVisible) trên cột A ẩn → lỗi → bỏ qua
        var vis = Enumerable.Range(hr + 1, lastR - hr).Where(r => !PlanModel.RowHidden(ws, r)).ToList();
        if (vis.Count == 0) return;
        m.Emit(new HostAutoFitRows
        {
            Sheet = ws.SheetName, From = F,
            Rows = string.Join(",", PlanModel.ToRanges(vis).Select(x => $"{x[0]}:{x[1]}")),
        });
    }

    /// <summary>
    /// Như <see cref="EnsureBottomBordersInPrintArea"/> nhưng cho sheet có dòng do HOST ẩn (HideFullyBlankRows – mô hình không biết
    /// dòng nào): pha ĐỌC đưa sẵn các đoạn ô có nét dưới "hair" (từ viền trong file), host chỉ đọc dòng ẩn rồi kẻ – tránh đọc
    /// viền từng ô qua COM (chậm ~17 s / sheet TB 260 dòng).
    /// Args: mode ("1" dòng cuối vùng in, "2" dòng HIỆN cuối), "r1:r2:c1:c2" vùng in, rồi từng đoạn "r:c1:c2".
    /// </summary>
    public static void EnsureBottomBordersHost(PlanModel m, ISheet ws, (int R1, int C1, int R2, int C2) pa, string from, bool lastVisible)
    {
        var args = new List<string> { lastVisible ? "2" : "1", $"{pa.R1}:{pa.R2}:{pa.C1}:{pa.C2}" };
        for (int r = pa.R1; r <= pa.R2; r++)
        {
            int c0 = 0;
            for (int c = pa.C1; c <= pa.C2 + 1; c++)
            {
                bool hair = c <= pa.C2 && Vba71.EdgeStyle(ws, r, c, 'B') == BorderStyle.Hair;
                if (hair && c0 == 0) c0 = c;
                else if (!hair && c0 > 0) { args.Add($"{r}:{c0}:{c - 1}"); c0 = 0; }
            }
        }
        m.Emit(new HostProc { Sheet = ws.SheetName, Name = "EnsureBottomBordersList", Args = args, From = from });
    }

    // ------------------------------------------------------------
    //  Đổi tên hạng mục khi in
    // ------------------------------------------------------------

    static string NameKey(string s)
    {
        var t = VnText.VbTrim(s.Replace("\n", " ").Replace("\r", " ")).ToUpperInvariant();
        while (t.Contains("  ")) t = t.Replace("  ", " ");
        return t;
    }

    /// <summary>VBA <c>ApplyHmRenameSheet</c>: trong vùng in ∩ cột A:F, ô chữ (bỏ tối đa vài lớp nhãn "xxx:") trùng tên cũ → tên mới.</summary>
    public static void ApplyHmRenameSheet(PlanModel m, ISheet ws, string oldName, string newName, (int R1, int C1, int R2, int C2) pa)
    {
        newName = VnText.VbTrim(newName);
        var kOld = NameKey(oldName);
        if (newName.Length == 0 || kOld.Length == 0) return;
        if (kOld == NameKey(newName) && oldName == newName) return;
        int c2 = Math.Min(pa.C2, 6);
        for (int r = pa.R1; r <= pa.R2; r++)
            for (int c = pa.C1; c <= c2; c++)
            {
                if (Vba71.Value2(ws, r, c) is not string t || t.Length < kOld.Length) continue;
                int p = 0;   // vị trí dấu ":" (1-based), 0 = cả chuỗi
                do
                {
                    var body = p == 0 ? t : t[p..];
                    if (NameKey(body) == kOld)
                    {
                        var tb = VnText.VbTrim(body);
                        var nb = string.Equals(tb, tb.ToUpperInvariant(), StringComparison.Ordinal) ? newName.ToUpperInvariant() : newName;
                        if (p > 0) nb = t[..p].TrimEnd(' ') + " " + nb;
                        m.SetText(ws, r, c, nb, "ApplyHmRenameSheet");
                        break;
                    }
                    p = t.IndexOf(':', p) + 1;   // InStr(p + 1, t, ":")
                } while (p > 0 && p < 80);
            }
    }

    /// <summary>VBA <c>CtHmAlias</c>: tên HM thứ k ghi ở sheet Công trình (dòng cột B = "HM", tên ở cột F, bỏ nhãn "xxx:").</summary>
    public static string CtHmAlias(PlanModel m, int k)
    {
        var ws = m.Dt.FindSheet2(4) ?? m.Dt.FindSheet1(4);
        if (ws == null) return "";
        int lastR = Math.Min(PlanModel.UsedLastRow(ws), 20000), n = 0;
        if (lastR < 2) return "";
        for (int r = 1; r <= lastR; r++)
        {
            if (Vba71.Value2(ws, r, 2) is not string b || VnText.VbTrim(b).ToUpperInvariant() != "HM") continue;
            if (++n != k) continue;
            var t = Vba71.SafeText2(ws, r, 6);
            while (true)
            {
                int p = t.IndexOf(':') + 1;
                if (p > 0 && p < 30) t = t[p..]; else break;
            }
            return VnText.VbTrim(t);
        }
        return "";
    }
}
