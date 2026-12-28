using InAnG8.Core.Detect;
using NPOI.SS.UserModel;

namespace InAnG8.Core.Plan;

/// <summary>
/// INAN-F28 (mới, 7.1 không có): cột in của sheet Công trình. Mẫu G8 dừng ở cột P (Khối lượng), ngay sau là «Đơn giá (đ)».
/// File khối lượng phân khai được chèn thêm cột vào giữa (vd Q «Khối lượng phân khai…», R «Khối lượng còn lại») → nhận theo dòng tiêu đề.
/// </summary>
public static class CtCot
{
    public const int CotKL = 16;    // P

    /// <summary>Các cột chèn thêm sau cột P: có chữ tiêu đề, không bị ẩn trong file, đứng trước cột «Đơn giá». Không thấy «Đơn giá» → rỗng.</summary>
    public static IReadOnlyList<(int Col, string Ten)> Them(ISheet ws)
    {
        for (int r = 1; r <= 15; r++)
        {
            if (!Up(ws, r, 6).StartsWith("DANH MUC")) continue;
            int dg = 0;
            for (int c = CotKL + 1; c <= CotKL + 30 && dg == 0; c++) if (Up(ws, r, c).StartsWith("DON GIA")) dg = c;
            if (dg == 0) continue;
            var res = new List<(int, string)>();
            for (int c = CotKL + 1; c < dg; c++)
            {
                if (ws.IsColumnHidden(c - 1)) continue;
                var con = TieuDe(ws, r + 1, c); var cha = TieuDe(ws, r, c);
                var ten = cha.Length == 0 || cha == con ? con : con.Length == 0 ? cha : cha + " – " + con;
                if (ten.Length > 0) res.Add((c, ten));
            }
            return res;
        }
        return Array.Empty<(int, string)>();
    }

    static string Up(ISheet ws, int r, int c) => VnText.VbTrim(VnText.NormUp(DtWorkbook.ValueText(ws, r, c)));

    /// <summary>Chữ tiêu đề của cột, kể cả khi nằm trong ô gộp (lấy ô góc).</summary>
    static string TieuDe(ISheet ws, int r, int c)
    {
        for (int i = 0; i < ws.NumMergedRegions; i++)
            if (ws.GetMergedRegion(i) is { } g && g.IsInRange(r - 1, c - 1)) { r = g.FirstRow + 1; c = g.FirstColumn + 1; break; }
        return string.Join(" ", DtWorkbook.ValueText(ws, r, c).Split((char[]?)null, StringSplitOptions.RemoveEmptyEntries));
    }

    static IReadOnlyList<(int Col, string Ten)> Chon(ISheet ws, PlanSettings s) => s.CotThemCT ? Them(ws) : Array.Empty<(int, string)>();

    /// <summary>Cột cuối vùng in.</summary>
    public static int CotCuoi(ISheet ws, PlanSettings s) => Chon(ws, s) is { Count: > 0 } l ? l[^1].Col : CotKL;

    /// <summary>Hiện A, E, F:L, O:P + cột thêm (ẩn A..AM rồi mở lại như 7.1); <see cref="PlanSettings.AnMaHieuCT"/> → không hiện E.</summary>
    public static void AnHien(PlanModel m, ISheet ws, PlanSettings s, string from)
    {
        var them = Chon(ws, s);
        m.SetColsHidden(ws, 1, 39, true, from);
        m.SetColsHidden(ws, 1, 1, false, from);
        if (!s.AnMaHieuCT) m.SetColsHidden(ws, 5, 5, false, from);
        m.SetColsHidden(ws, 6, 12, false, from);
        m.SetColsHidden(ws, 15, 16, false, from);
        foreach (var (c, _) in them) m.SetColsHidden(ws, c, c, false, from);
    }

    /// <summary>INAN-F31: mã hiệu / nguồn giá dài nhất ở các file thật là 17 ký tự («CBG T5/2026-Tr189»); dài hơn 20 là ghi chú nằm lẫn.</summary>
    const int MaDaiNhat = 20;
    const double RongMa = 13;   // độ rộng cột E của mẫu G8

    static bool Dai(string s) => s.Split('\n').Any(l => l.Trim().Length > MaDaiNhat);

    /// <summary>INAN-F31: ô chữ dài nằm lẫn trong cột E «Mã hiệu công tác» làm AutoFit giãn cả cột → cho xuống dòng, cột về độ rộng thường.
    /// Gọi TRƯỚC bước giãn cột; trả các dòng cần giãn chiều cao (rỗng = không có ô nào, không phát thao tác).</summary>
    public static List<int> ThuCotMa(PlanModel m, ISheet ws, PlanSettings s)
    {
        const string F = "ThuCotMa";
        var rows = new List<int>();
        if (s.AnMaHieuCT) return rows;
        for (int r = 1; r <= ws.LastRowNum + 1; r++)
            if (Vba71.Value2(ws, r, 5) is string t && Dai(t) && !PlanModel.InMerge(ws, r, 5)) rows.Add(r);
        if (rows.Count == 0)
        {   // không có chữ dài mà cột rộng sẵn trong file (file nhiều hạng mục không có bước giãn cột E) → về độ rộng thường
            if (PlanModel.ColWidth(ws, 5) > MaDaiNhat) m.SetColWidth(ws, 5, 5, RongMa, F);
            return rows;
        }
        foreach (int r in rows)
            if (ws.GetRow(r - 1)?.GetCell(4)?.CellStyle?.WrapText != true)
                m.Emit(new SetAlign { Sheet = ws.SheetName, From = F, Range = PlanModel.Addr(r, 5, r, 5), Wrap = true });
        // chữ dài có thể dính liền không dấu cách («Th.amkhảoCBG…tháng2/2025») → AutoFit vẫn giãn theo cả chuỗi dù đã xuống dòng,
        // nên nơi gọi KHÔNG AutoFit cột E nữa; độ rộng đặt ở đây, đủ cho từ dài nhất của các ô mã bình thường
        int tu = 0;
        for (int r = 6; r <= ws.LastRowNum + 1; r++)
            if (!rows.Contains(r) && !PlanModel.InMerge(ws, r, 5) && Vba71.Value2(ws, r, 5) is string t)
                tu = Math.Max(tu, ws.GetRow(r - 1)?.GetCell(4)?.CellStyle?.WrapText == true
                    ? t.Split((char[]?)null, StringSplitOptions.RemoveEmptyEntries).Select(x => x.Length).DefaultIfEmpty(0).Max() : t.Split('\n').Max(x => x.Length));
        m.SetColWidth(ws, 5, 5, Math.Max(RongMa, tu + 1), F);
        return rows;
    }

    /// <summary>INAN-F31: giãn chiều cao các dòng của <see cref="ThuCotMa"/> (dòng đang hiện trong vùng in) – gọi sau khi mọi cột đã xong.</summary>
    public static void GianDongMa(PlanModel m, ISheet ws, List<int> rows, (int R1, int C1, int R2, int C2) pa)
    {
        var l = rows.Where(r => r >= pa.R1 && r <= pa.R2 && !PlanModel.RowHidden(ws, r)).Select(r => $"{r}:{r}").ToList();
        if (l.Count > 0) m.Emit(new HostAutoFitRows { Sheet = ws.SheetName, From = "ThuCotMa", Rows = string.Join(",", l) });
    }

    /// <summary>Tiêu đề cột P dài («Khối lượng thẩm định …») hoặc có cột thêm → không giãn P theo tiêu đề.</summary>
    public static bool GiuRongP(ISheet ws, int cotCuoi) =>
        cotCuoi > CotKL || Enumerable.Range(4, 2).Any(r => Vba71.Value2(ws, r, CotKL) is string t && Dai(t));

    /// <summary>Gộp lại tiêu đề 2 dòng cột A..P; cột thêm giữ nguyên cách gộp của file (có thể là nhóm nhiều cột, 2 tầng).</summary>
    public static void GopTieuDe(PlanModel m, ISheet ws, int r1, int r2)
    {
        int den = CotKL;
        for (int i = 0; i < ws.NumMergedRegions; i++)
            if (ws.GetMergedRegion(i) is { } g && g.FirstRow + 1 <= r2 && g.LastRow + 1 >= r1 && g.FirstColumn + 1 <= CotKL && g.LastColumn + 1 > CotKL && g.FirstRow + 1 >= r1)
                den = Math.Min(den, g.FirstColumn);     // nhóm bắt đầu từ P (hoặc trước) lấn sang cột thêm → không tách
        Proc71.RefreshTwoRowHeaderMerge(m, ws, r1, r2, 1, den, new[] { 9, 11 });
    }

    /// <summary>INAN-F32: tiêu đề cột thêm dài hơn ô → nâng chiều cao 2 dòng tiêu đề cho đủ chữ (chữ nằm hẳn ngoài ô không có trong PDF
    /// nên bước soát chữ bị cắt không thấy). Chỉ nâng, không hạ. <paramref name="rongMin"/>: độ rộng tối thiểu host sẽ đặt cho cột thêm.</summary>
    public static void CaoTieuDe(PlanModel m, ISheet ws, PlanSettings s, int r1, int r2, double rongMin = 0)
    {
        var them = Chon(ws, s);
        if (them.Count == 0 || r1 < 1 || r2 != r1 + 1) return;
        double h1 = ws.GetRow(r1 - 1)?.HeightInPoints ?? ws.DefaultRowHeightInPoints, h2 = ws.GetRow(r2 - 1)?.HeightInPoints ?? ws.DefaultRowHeightInPoints;
        double can1 = h1, can2 = h2, canGop = 0;
        double Rong(int c) => ws.IsColumnHidden(c - 1) ? 0 : Math.Max(PlanModel.ColWidth(ws, c), rongMin) * 7 * 0.75;   // điểm
        var xong = new HashSet<(int, int)>();
        foreach (int c0 in them.Select(x => x.Col).Append(CotKL))
            for (int r0 = r1; r0 <= r2; r0++)
            {
                int r = r0, c = c0, rc = r0, cc = c0;
                for (int i = 0; i < ws.NumMergedRegions; i++)
                    if (ws.GetMergedRegion(i) is { } g && g.IsInRange(r0 - 1, c0 - 1))
                    { r = g.FirstRow + 1; c = g.FirstColumn + 1; rc = g.LastRow + 1; cc = g.LastColumn + 1; break; }
                if (r < r1 || rc > r2 || !xong.Add((r, c)) || Vba71.Value2(ws, r, c) is not string t || t.Trim().Length == 0) continue;
                double w = 0; for (int k = c; k <= cc; k++) w += k <= CotKL ? ws.IsColumnHidden(k - 1) ? 0 : PlanModel.ColWidth(ws, k) * 7 * 0.75 : Rong(k);
                var st = ws.GetRow(r - 1)?.GetCell(c - 1)?.CellStyle;
                double co = st == null ? 11 : ws.Workbook.GetFontAt(st.FontIndex).FontHeightInPoints;
                double can = SoDong(t.Trim(), Math.Max(w - 5, 8), co) * co * 1.28 + 3;
                if (r == rc) { if (r == r1) can1 = Math.Max(can1, can); else can2 = Math.Max(can2, can); }
                else canGop = Math.Max(canGop, can);
            }
        can2 = Math.Max(can2, canGop - can1);
        if (can1 > h1 + 1) m.Emit(new SetRowHeight { Sheet = ws.SheetName, From = "CaoTieuDe", Row = r1, RowTo = r1, Height = Math.Min(200, Math.Ceiling(can1)) });
        if (can2 > h2 + 1) m.Emit(new SetRowHeight { Sheet = ws.SheetName, From = "CaoTieuDe", Row = r2, RowTo = r2, Height = Math.Min(300, Math.Ceiling(can2)) });
    }

    /// <summary>Số dòng khi xuống dòng theo từ trong bề rộng <paramref name="w"/> (điểm), chữ đậm cỡ <paramref name="co"/>.</summary>
    public static int SoDong(string t, double w, double co)
    {
        int n = 0;
        foreach (var doan in t.Split('\n'))
        {
            double x = 0; n++;
            foreach (var tu in doan.Split(' ', StringSplitOptions.RemoveEmptyEntries))
            {
                double l = tu.Sum(Rong1) * co;
                if (x > 0 && x + 0.25 * co + l > w) { n++; x = 0; }
                else if (x > 0) x += 0.25 * co;
                for (; l > w; l -= w) n++;      // từ dài hơn cột → ngắt giữa từ
                x += l;
            }
        }
        return n;
    }

    // bề rộng chữ Times đậm (phần của cỡ chữ), cộng ~5 % vì khi in chữ rộng hơn
    static double Rong1(char ch) => 1.05 * (ch is 'm' or 'M' or 'w' or 'W' ? 0.9 : char.IsUpper(ch) ? 0.7 : ch is 'i' or 'í' or 'ị' or 'l' or 'j' or '/' or '.' or ',' or ':' ? 0.28 : ch is 't' or 'r' or 'f' or '(' or ')' or '-' ? 0.4 : 0.52);
}
