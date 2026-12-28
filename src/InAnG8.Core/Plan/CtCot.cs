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

    /// <summary>Gộp lại tiêu đề 2 dòng cột A..P; cột thêm giữ nguyên cách gộp của file (có thể là nhóm nhiều cột, 2 tầng).</summary>
    public static void GopTieuDe(PlanModel m, ISheet ws, int r1, int r2)
    {
        int den = CotKL;
        for (int i = 0; i < ws.NumMergedRegions; i++)
            if (ws.GetMergedRegion(i) is { } g && g.FirstRow + 1 <= r2 && g.LastRow + 1 >= r1 && g.FirstColumn + 1 <= CotKL && g.LastColumn + 1 > CotKL && g.FirstRow + 1 >= r1)
                den = Math.Min(den, g.FirstColumn);     // nhóm bắt đầu từ P (hoặc trước) lấn sang cột thêm → không tách
        Proc71.RefreshTwoRowHeaderMerge(m, ws, r1, r2, 1, den, new[] { 9, 11 });
    }
}
