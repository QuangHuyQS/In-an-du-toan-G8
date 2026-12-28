using System.Globalization;
using System.Text.RegularExpressions;
using InAnG8.Core.Detect;
using InAnG8.Core.Plan;
using InAnG8.Core.Tong;
using NPOI.SS.UserModel;
using NPOI.SS.Util;

namespace InAnG8.Core.Check;

/// <summary>Loại chỗ cần xem trước khi in (INAN-F27).</summary>
public enum SoatLoai { TenDuAn = 1, TenCongTrinh = 2, TenHangMuc = 3, OLoi = 4, TongHopLech = 5, Stt = 6, LinkLech = 7 }

/// <summary>Một chỗ cần xem. <paramref name="Code"/> = mã sheet (hệ 1 HM: 1..8, nhiều HM: 1..6; 0 = file tổng);
/// <paramref name="Hm"/> = hạng mục thứ mấy (0 = không gắn hạng mục); <paramref name="Row"/> = dòng (0 = cả sheet).</summary>
public sealed record SoatMuc(SoatLoai Loai, int Code, int Hm, string Sheet, int Row, string Text);

/// <summary>
/// INAN-F27: soát file dự toán / file tổng TRƯỚC khi in (chỉ đọc, dùng giá trị đã lưu trong file – Excel chưa lưu thì chưa thấy).
/// Chỉ báo, không chặn in. Thiếu dữ liệu để so (không thấy cột, số khối hạng mục hai sheet khác nhau) → bỏ qua, không đoán.
/// </summary>
public static class Preflight
{
    const int MaxRow = 20000;
    static readonly CultureInfo Vn = VnSo.Vn;

    // ================================================================
    //  File dự toán
    // ================================================================

    public static List<SoatMuc> Run(DtWorkbook wb, DetectResult d)
    {
        var res = new List<SoatMuc>();
        if (d.Kind <= 0) return res;
        var sheets = new List<(int Code, ISheet Ws)>();
        int n = d.Kind == 2 ? DtWorkbook.HmSheetCount : DtWorkbook.SheetCount;
        for (int k = 1; k <= n; k++)
            if ((d.Kind == 2 ? wb.FindSheet2(k) : wb.FindSheet1(k)) is { } ws && !sheets.Any(x => x.Ws == ws)) sheets.Add((k, ws));
        foreach (var (k, ws) in sheets) { Ten(res, k, ws); OLoi(res, k, ws); }
        ISheet? S(int k) => sheets.FirstOrDefault(x => x.Code == k).Ws;
        if (S(1) is { } th) TongHop(res, th, S(2));
        var seen = new HashSet<(int, string, string)>(); var an = new HashSet<double>();
        foreach (int k in new[] { 4, 2 }) if (S(k) is { } ws) Stt(res, k, ws, seen, an);   // Giá TH lấy STT từ Công trình → không báo lại cùng chỗ
        return res;
    }

    /// <summary>Gộp thành từng dòng để hiện: tên trống ở nhiều sheet → 1 dòng; còn lại «Sheet: …».</summary>
    public static List<string> Lines(IEnumerable<SoatMuc> muc)
    {
        var l = muc.ToList(); var res = new List<string>();
        foreach (var g in l.Where(m => m.Loai <= SoatLoai.TenHangMuc).GroupBy(m => m.Loai).OrderBy(g => g.Key))
            res.Add((g.Key == SoatLoai.TenDuAn ? "Tên dự án" : g.Key == SoatLoai.TenCongTrinh ? "Tên công trình" : "Tên hạng mục") + " đang trống: sheet " + string.Join(", ", g.Select(m => m.Sheet).Distinct()));
        res.AddRange(l.Where(m => m.Loai > SoatLoai.TenHangMuc).Select(m => m.Sheet + ": " + m.Text));
        return res;
    }

    static double? Num(ISheet ws, int r, int c) => Vba71.Value2(ws, r, c) as double?;
    static string Up(ISheet ws, int r, int c) => VnText.VbTrim(VnText.NormUp(DtWorkbook.ValueText(ws, r, c)));
    static int Last(ISheet ws) => Math.Min(ws.LastRowNum + 1, MaxRow);
    static bool Hidden(ISheet ws, int r) => ws.GetRow(r - 1)?.ZeroHeight ?? false;

    /// <summary>Dòng tên ở cột A mà sau dấu ":" không có chữ / số nào (trống, ".", "…").</summary>
    static void Ten(List<SoatMuc> res, int code, ISheet ws)
    {
        var seen = new HashSet<SoatLoai>();
        for (int r = 1; r <= Last(ws); r++)
        {
            if (Hidden(ws, r)) continue;
            var t = DtWorkbook.ValueText(ws, r, 1);
            int p = t.IndexOf(':');
            if (p <= 0 || p >= 30) continue;
            SoatLoai? loai = VnText.VbTrim(VnText.NormUp(t[..p])) switch
            {
                "TEN DU AN" or "DU AN" => SoatLoai.TenDuAn,
                "TEN CONG TRINH" or "CONG TRINH" => SoatLoai.TenCongTrinh,
                "TEN HANG MUC" or "HANG MUC" => SoatLoai.TenHangMuc,
                _ => null,
            };
            if (loai is not { } l || t[(p + 1)..].Any(char.IsLetterOrDigit) || !seen.Add(l)) continue;
            var ten = l == SoatLoai.TenDuAn ? "Tên dự án" : l == SoatLoai.TenCongTrinh ? "Tên công trình" : "Tên hạng mục";
            res.Add(new(l, code, 0, ws.SheetName, r, $"{ten} đang trống (dòng {r}: «{VnText.VbTrim(t)}»)"));
        }
    }

    /// <summary>Cột cuối có thể in: Công trình đến P (Khối lượng) hoặc cột chèn thêm cuối cùng (F28), từ Đơn giá trở đi không in.</summary>
    static int LastPrintCol(int code, ISheet ws) => code == 4 ? CtCot.Them(ws) is { Count: > 0 } l ? l[^1].Col : CtCot.CotKL : code == 3 ? 8 : code is 1 ? 9 : code == 2 ? 12 : 20;

    static void OLoi(List<SoatMuc> res, int code, ISheet ws)
    {
        var by = new Dictionary<string, List<string>>(); var first = new Dictionary<string, int>();
        int cuoi = LastPrintCol(code, ws);
        for (int r = 1; r <= Last(ws); r++)
        {
            var row = ws.GetRow(r - 1);
            if (row == null || row.ZeroHeight) continue;
            foreach (var cell in row.Cells)
            {
                if (cell.ColumnIndex >= cuoi || ws.IsColumnHidden(cell.ColumnIndex)) continue;
                if (ErrText(cell) is not { } e) continue;
                if (!by.TryGetValue(e, out var l)) { by[e] = l = new(); first[e] = r; }
                l.Add(CellReference.ConvertNumToColString(cell.ColumnIndex) + r);
            }
        }
        foreach (var (e, l) in by)
            res.Add(new(SoatLoai.OLoi, code, 0, ws.SheetName, first[e], $"{l.Count} ô lỗi {e}: {string.Join(", ", l.Take(5))}{(l.Count > 5 ? "…" : "")}"));
    }

    static string? ErrText(ICell cell)
    {
        var t = cell.CellType == CellType.Formula ? cell.CachedFormulaResultType : cell.CellType;
        if (t == CellType.Error) return TongUtil.ErrorText(cell.ErrorCellValue);
        if (t == CellType.String && cell.StringCellValue is { Length: > 3 } s && s[0] == '#' && s.Trim() is "#REF!" or "#VALUE!" or "#NAME?" or "#DIV/0!" or "#N/A") return cell.StringCellValue.Trim();
        return null;
    }

    // ---------------- THKP: cộng theo cột Cách tính + so với Giá tổng hợp ----------------

    static void TongHop(List<SoatMuc> res, ISheet ws, ISheet? gth)
    {
        // Khối = từ dòng tiêu đề cột có «KÝ HIỆU» đến tiêu đề sau
        var heads = new List<(int Row, int Tinh, int GiaTri, int KyHieu)>();
        for (int r = 1; r <= Last(ws); r++)
        {
            int a = 0, b = 0, c = 0;
            for (int k = 1; k <= 14; k++)
            {
                var u = Up(ws, r, k);
                if (u == "CACH TINH") a = k; else if (u.StartsWith("GIA TRI")) b = k; else if (u == "KY HIEU") c = k;
            }
            if (a > 0 && b > 0 && c > 0) heads.Add((r, a, b, c));
        }
        var sums = gth == null ? null : GthSums(gth);
        for (int h = 0; h < heads.Count; h++)
        {
            var (r0, cT, cG, cK) = heads[h];
            int r1 = h + 1 < heads.Count ? heads[h + 1].Row - 1 : Last(ws);
            var val = new Dictionary<string, double>(StringComparer.Ordinal);
            var rows = new List<(int R, string Ky, string Tinh, double V)>();
            for (int r = r0 + 1; r <= r1; r++)
            {
                var ky = DtWorkbook.ValueText(ws, r, cK).Trim();
                if (ky.Length == 0 || Num(ws, r, cG) is not { } v) continue;
                val.TryAdd(ky, v);
                rows.Add((r, ky, DtWorkbook.ValueText(ws, r, cT).Trim(), v));
            }
            int hm = heads.Count > 1 ? h + 1 : 0;
            foreach (var (r, ky, tinh, v) in rows)
            {
                if (SumOf(tinh, val) is { } s && Lech(s, v))
                {
                    // Số đúng nhưng chữ «Cách tính» ghi thừa 1 ký hiệu (mẫu cũ: «(C + LT + TT)» mà LT tính ở mục V)
                    var thua = tinh.Replace("(", "").Replace(")", "").Split('+', StringSplitOptions.TrimEntries).Where(k => val[k] != 0 && !Lech(s - val[k], v)).ToList();
                    if (thua.Count == 1)
                        res.Add(new(SoatLoai.TongHopLech, 1, hm, ws.SheetName, r, $"dòng {r} «{Ten(ws, r)}» ghi cách tính {tinh} nhưng giá trị không cộng {thua[0]}"));
                    else res.Add(new(SoatLoai.TongHopLech, 1, hm, ws.SheetName, r, $"dòng {r} «{Ten(ws, r)}» ghi {So(v)}, cộng {tinh} ra {So(s)} (lệch {So(v - s)})"));
                }
                // A1 / B1 / C1 «Bảng giá tổng hợp» ↔ tổng Vật liệu / Nhân công / Máy của khối hạng mục cùng thứ tự
                int g = ky switch { "A1" => 0, "B1" => 1, "C1" => 2, _ => -1 };
                if (g < 0 || sums == null || sums.Count != heads.Count || VnText.VbTrim(VnText.NormUp(tinh)) != "BANG GIA TONG HOP") continue;
                if (Lech(sums[h][g], v))
                    res.Add(new(SoatLoai.TongHopLech, 1, hm, ws.SheetName, r,
                        $"{(g == 0 ? "Vật liệu" : g == 1 ? "Nhân công" : "Máy")} ghi {So(v)}, sheet «{gth!.SheetName}» cộng ra {So(sums[h][g])} (lệch {So(v - sums[h][g])})"));
            }
        }
        static string Ten(ISheet ws, int r) { var t = DtWorkbook.ValueText(ws, r, 2).Trim(); return t.Length > 50 ? t[..50] + "…" : t; }
    }

    /// <summary>Tổng Vật liệu / Nhân công / Máy (cột Thành tiền) các dòng có STT số, theo khối hạng mục. null = không thấy cột.</summary>
    static List<double[]>? GthSums(ISheet ws)
    {
        var res = new List<double[]>(); int col = 0;
        for (int r = 1; r <= Last(ws); r++)
        {
            int c0 = 0;
            for (int c = 4; c <= 14; c++) if (Up(ws, r, c).StartsWith("THANH TIEN")) { c0 = c; break; }
            if (c0 > 0) { col = c0; res.Add(new double[3]); continue; }
            if (col == 0 || Num(ws, r, 1) is null) continue;
            for (int k = 0; k < 3; k++) res[^1][k] += Num(ws, r, col + k) ?? 0;
        }
        return res.Count > 0 ? res : null;
    }

    /// <summary>"VL + NC + M", "(T+GT+TL)" → tổng các ký hiệu; có phép khác hoặc ký hiệu lạ → null.</summary>
    internal static double? SumOf(string expr, IReadOnlyDictionary<string, double> val)
    {
        var parts = expr.Replace("(", "").Replace(")", "").Split('+', StringSplitOptions.TrimEntries);
        if (parts.Length < 2) return null;
        double s = 0;
        foreach (var p in parts) { if (!val.TryGetValue(p, out var v)) return null; s += v; }
        return s;
    }

    /// <summary>Lệch quá 1 đồng (số nhỏ: quá 0,1 %) mới coi là lệch – bỏ sai số làm tròn.</summary>
    static bool Lech(double a, double b) => Math.Abs(a - b) > Math.Min(1.0, Math.Max(Math.Abs(a), Math.Abs(b)) * 1e-3) + 1e-6;
    static string So(double v) => v.ToString(Math.Abs(v) < 1000 ? "#,##0.###" : "#,##0", Vn);

    // ---------------- STT ----------------

    /// <summary>STT số ở cột A phải tăng từng 1; quay về 1 (hạng mục / phần mới) là bình thường.
    /// Dòng đang ẩn vẫn tính là có số (mục cố ý ẩn thì không báo nhảy số); <paramref name="an"/> = STT các dòng ẩn ở Công trình,
    /// Giá tổng hợp không có các mục đó cũng là bình thường.</summary>
    static void Stt(List<SoatMuc> res, int code, ISheet ws, HashSet<(int, string, string)> seen, HashSet<double> an)
    {
        double prev = 0; int hm = 0;
        var err = new List<(int Row, double A, double B)>();
        for (int r = 1; r <= Last(ws); r++)
        {
            if (Num(ws, r, 1) is not { } v || v != Math.Floor(v) || v <= 0) continue;
            if (code == 4 && Hidden(ws, r)) an.Add(v);
            if (v == 1) hm++;
            else if (v != prev + 1 && !Hidden(ws, r) && !(code == 2 && v > prev && v - prev < 5000 && Enumerable.Range((int)prev + 1, (int)(v - prev) - 1).All(x => an.Contains(x))) && seen.Add((hm, prev.ToString(), v.ToString()))) err.Add((r, prev, v));
            prev = v;
        }
        if (err.Count > 0) res.Add(new(SoatLoai.Stt, code, 0, ws.SheetName, err[0].Row, SttText(err.Select(e => (e.Row, e.A.ToString(), e.B.ToString())).ToList())));
    }

    static string SttText(List<(int Row, string A, string B)> e) =>
        "STT không liên tục: " + string.Join("; ", e.Take(3).Select(x => (x.A == "0" ? $"bắt đầu từ {x.B}" : x.A == x.B ? $"trùng số {x.B}" : $"{x.A} → {x.B}") + $" (dòng {x.Row})")) + (e.Count > 3 ? $"… tất cả {e.Count} chỗ" : "");

    // ================================================================
    //  File tổng
    // ================================================================

    /// <summary>Soát sheet file tổng: STT phân cấp (1.1, 1.2, 1.4), ô lỗi, số lấy từ file chi tiết có còn khớp không.</summary>
    /// <param name="mo">File được mở thêm để so (null = mọi file); file đã mở lúc quét thì luôn so.</param>
    public static List<SoatMuc> RunTong(TongBookCache cache, string sumPath, string sheetName, Func<string, bool>? mo = null)
    {
        var res = new List<SoatMuc>();
        var b = cache.Get(sumPath); var ws = b?.Sheet(sheetName);
        if (b == null || ws == null) return res;
        OLoi(res, 0, ws);
        SttTong(res, ws);
        for (int r = 1; r <= Last(ws); r++)
        {
            var row = ws.GetRow(r - 1);
            if (row == null || row.ZeroHeight) continue;
            foreach (var cell in row.Cells)
            {
                if (cell.CellType != CellType.Formula) continue;
                int c = cell.ColumnIndex + 1;
                if (Vba71.Value2(ws, r, c) is not double v) continue;
                Chain(res, cache, mo, b, ws, r, c, v, r, c, 0);
            }
        }
        return res;
    }

    static readonly Regex Ref = new(@"^=\+?(?:'(?<q>(?:[^']|'')+)'|(?<b>[^'!\s+\-*/(),]+))!\$?(?<c>[A-Z]{1,3})\$?(?<r>\d+)$", RegexOptions.Compiled);

    /// <summary>Lần theo công thức chỉ gồm 1 ô («='[file]Sheet'!$H$19»); gặp ô ở sổ khác có giá trị khác số đang lưu → báo.</summary>
    static void Chain(List<SoatMuc> res, TongBookCache cache, Func<string, bool>? mo, TongBook b, ISheet ws, int r, int c, double v, int r0, int c0, int lvl)
    {
        if (lvl > 6) return;
        var m = Ref.Match(b.Formula(ws, r, c));
        if (!m.Success) return;
        var sh = (m.Groups["q"].Success ? m.Groups["q"].Value : m.Groups["b"].Value).Replace("''", "'");
        var b2 = b; int rb = sh.IndexOf(']');
        if (rb > 0)
        {
            var f = sh[..rb].Replace("[", ""); sh = sh[(rb + 1)..];
            if (mo != null && !cache.Has(f) && !mo(f)) return;
            b2 = cache.Get(f);
        }
        var ws2 = b2?.Sheet(sh);
        if (b2 == null || ws2 == null || !int.TryParse(m.Groups["r"].Value, out int r2)) return;
        int c2 = CellReference.ConvertColStringToIndex(m.Groups["c"].Value) + 1;
        if (Vba71.Value2(ws2, r2, c2) is not double v2) return;
        if (Lech(v, v2))
        {
            res.Add(new(SoatLoai.LinkLech, 0, 0, ws.SheetName, r0, $"ô {CellReference.ConvertNumToColString(c0 - 1)}{r0} đang là {So(v)}, file «{Path.GetFileName(b2.Path)}» ({sh} {m.Groups["c"].Value}{r2}) là {So(v2)} (lệch {So(v - v2)})"));
            return;
        }
        Chain(res, cache, mo, b2, ws2, r2, c2, v, r0, c0, lvl + 1);
    }

    static void SttTong(List<SoatMuc> res, ISheet ws)
    {
        var last = new Dictionary<string, (int N, string T)>(); var err = new List<(int, string, string)>();
        for (int r = 1; r <= Last(ws); r++)
        {
            if (Hidden(ws, r)) continue;
            bool so = Vba71.Value2(ws, r, 1) is double;
            var t = DtWorkbook.ValueText(ws, r, 1).Trim();
            if (t.Length == 0) continue;
            if (!Regex.IsMatch(t, @"^\d{1,3}(\.\d{1,3})*\.?$")) { if (t.Length <= 6) last.Clear(); continue; }   // «A», «II»… = nhóm mới
            t = t.TrimEnd('.');
            int p = t.LastIndexOf('.'); var pre = p < 0 ? "" : t[..p]; int n = int.Parse(t[(p + 1)..]);
            foreach (var k in last.Keys.Where(k => k.Length > pre.Length && (pre.Length == 0 || k.StartsWith(pre + "."))).ToList()) last.Remove(k);
            if (last.TryGetValue(pre, out var q))
            {
                if (so && p > 0 && n == 1 && q.N == 9) n = 10;   // 1.10 gõ dạng số hiện thành 1.1
                if (n != q.N + 1 && n != 1) err.Add((r, q.T, t));
            }
            last[pre] = (n, t);
        }
        if (err.Count > 0) res.Add(new(SoatLoai.Stt, 0, 0, ws.SheetName, err[0].Item1, SttText(err)));
    }
}
