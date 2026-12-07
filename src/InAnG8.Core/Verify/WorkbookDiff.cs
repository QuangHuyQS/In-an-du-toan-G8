using NPOI.SS.UserModel;

namespace InAnG8.Core.Verify;

/// <summary>
/// So 2 workbook (vd bản 7.1 đã dàn trang *.golden.xls và bản 8 đã dàn trang *.laidout.xls) trên các sheet chỉ định,
/// theo từng loại thay đổi: ẩn dòng/cột, độ rộng cột, chiều cao dòng, giá trị, định dạng số, viền, font, căn lề, gộp ô, số 0.
/// Dùng làm cổng kiểm golden cho pha ĐỌC + host (P1) và để liệt kê mọi chỗ 7.1 sửa workbook.
/// </summary>
public static class WorkbookDiff
{
    public sealed record Diff(string Sheet, string Kind, string Detail);

    public static IWorkbook Open(string p)
    {
        using var fs = new FileStream(p, FileMode.Open, FileAccess.Read, FileShare.ReadWrite);
        return WorkbookFactory.Create(fs);
    }

    /// <param name="sheets">Tên sheet cần so (theo bản <paramref name="a"/>).</param>
    /// <param name="ignoreWidthTol">Bỏ qua lệch độ rộng cột / chiều cao dòng nhỏ hơn mức này (ký tự / pt).</param>
    public static List<Diff> Compare(IWorkbook a, IWorkbook b, IEnumerable<string> sheets, double ignoreWidthTol = 0)
    {
        var res = new List<Diff>();
        foreach (var name in sheets)
        {
            var sa = a.GetSheet(name); var sb = b.GetSheet(name);
            void Add(string k, string v) => res.Add(new Diff(name, k, v));
            if (sa == null || sb == null) { Add("thiếu sheet", sa == null ? "bên A" : "bên B"); continue; }
            int maxR = Math.Max(sa.LastRowNum, sb.LastRowNum), maxC = 0;
            for (int r = 0; r <= maxR; r++) maxC = Math.Max(maxC, Math.Max(sa.GetRow(r)?.LastCellNum ?? 0, sb.GetRow(r)?.LastCellNum ?? 0));
            for (int c = 0; c < maxC; c++)
            {
                if (sa.IsColumnHidden(c) != sb.IsColumnHidden(c)) Add("ẩn cột", $"{Col(c)} {(sa.IsColumnHidden(c) ? "ẩn" : "hiện")}→{(sb.IsColumnHidden(c) ? "ẩn" : "hiện")}");
                double wa = sa.GetColumnWidth(c) / 256.0, wb = sb.GetColumnWidth(c) / 256.0;
                if (!sa.IsColumnHidden(c) && Math.Abs(wa - wb) > ignoreWidthTol) Add("độ rộng cột", $"{Col(c)} {wa:0.##}→{wb:0.##}");
            }
            for (int r = 0; r <= maxR; r++)
            {
                IRow? ra = sa.GetRow(r), rb = sb.GetRow(r);
                bool ha = ra?.ZeroHeight ?? false, hb = rb?.ZeroHeight ?? false;
                if (ha != hb) Add(hb ? "ẩn dòng" : "hiện dòng", $"{r + 1}");
                double hta = (ra?.Height ?? sa.DefaultRowHeight) / 20.0, htb = (rb?.Height ?? sb.DefaultRowHeight) / 20.0;
                if (!ha && !hb && Math.Abs(hta - htb) > ignoreWidthTol) Add("chiều cao dòng", $"{r + 1} {hta}→{htb}");
                for (int c = 0; c < maxC; c++)
                {
                    ICell? ca = ra?.GetCell(c), cb = rb?.GetCell(c);
                    if (ca == null && cb == null) continue;
                    string ad = $"{Col(c)}{r + 1}";
                    string va = Val(ca), vb = Val(cb);
                    if (va != vb) Add("giá trị ô", $"{ad}: «{Cut(va)}» → «{Cut(vb)}»");
                    string fa = ca?.CellStyle?.GetDataFormatString() ?? "", fb = cb?.CellStyle?.GetDataFormatString() ?? "";
                    if (ca != null && cb != null && fa != fb) Add("định dạng số", $"{ad}: {fa} → {fb}");
                    if (ca == null || cb == null) continue;
                    var x = ca.CellStyle; var y = cb.CellStyle;
                    // Viền so theo CẠNH THỰC THẤY (như cell.Borders(edge) của Excel: cạnh chung 2 ô là một nét – ô không có nét
                    // riêng thì lấy nét cạnh đối diện của ô kề). Cách Excel lưu cạnh chung vào ô nào không ảnh hưởng bản in.
                    string ea = EffBorders(sa, r + 1, c + 1), eb = EffBorders(sb, r + 1, c + 1);
                    if (ea != eb) Add("viền ô", $"{ad} {ea}→{eb}");
                    if (x.WrapText != y.WrapText) Add("xuống dòng (wrap)", ad);
                    if (x.ShrinkToFit != y.ShrinkToFit) Add("thu chữ vừa ô", ad);
                    if (x.Alignment != y.Alignment || x.VerticalAlignment != y.VerticalAlignment) Add("căn lề", ad);
                    var fa1 = a.GetFontAt(x.FontIndex); var fb1 = b.GetFontAt(y.FontIndex);
                    if (fa1.FontHeightInPoints != fb1.FontHeightInPoints) Add("cỡ chữ", $"{ad} {fa1.FontHeightInPoints}→{fb1.FontHeightInPoints}");
                    if (fa1.IsBold != fb1.IsBold || fa1.IsItalic != fb1.IsItalic) Add("đậm/nghiêng", ad);
                }
            }
            var ma = Enumerable.Range(0, sa.NumMergedRegions).Select(k => sa.GetMergedRegion(k).FormatAsString()).ToHashSet();
            var mb = Enumerable.Range(0, sb.NumMergedRegions).Select(k => sb.GetMergedRegion(k).FormatAsString()).ToHashSet();
            foreach (var m in mb.Except(ma)) Add("gộp ô mới", m);
            foreach (var m in ma.Except(mb)) Add("bỏ gộp ô", m);
            if (sa.DisplayZeros != sb.DisplayZeros) Add("hiện số 0", $"{sa.DisplayZeros}→{sb.DisplayZeros}");
            var pa = sa.PrintSetup; var pb = sb.PrintSetup;
            if (pa.Landscape != pb.Landscape) Add("hướng giấy", $"{pa.Landscape}→{pb.Landscape}");
            if (pa.PaperSize != pb.PaperSize) Add("khổ giấy", $"{pa.PaperSize}→{pb.PaperSize}");
            if (pa.FitWidth != pb.FitWidth || pa.FitHeight != pb.FitHeight) Add("co trang", $"{pa.FitWidth}x{pa.FitHeight}→{pb.FitWidth}x{pb.FitHeight}");
            string pra = a.GetPrintArea(a.GetSheetIndex(sa)) ?? "", prb = b.GetPrintArea(b.GetSheetIndex(sb)) ?? "";
            if (StripSheet(pra) != StripSheet(prb)) Add("vùng in", $"{pra}→{prb}");
            string ta = sa.RepeatingRows?.FormatAsString() ?? "", tb = sb.RepeatingRows?.FormatAsString() ?? "";
            if (ta != tb) Add("dòng tiêu đề lặp", $"{ta}→{tb}");
        }
        return res;
    }

    /// <summary>In tóm tắt theo sheet + loại (số lượng + vài ví dụ).</summary>
    public static string Summary(IEnumerable<Diff> diffs, int examples = 6)
    {
        var sb = new System.Text.StringBuilder();
        foreach (var gs in diffs.GroupBy(d => d.Sheet))
        {
            sb.AppendLine($"  [{gs.Key}]");
            foreach (var gk in gs.GroupBy(d => d.Kind).OrderByDescending(g => g.Count()))
                sb.AppendLine($"     {gk.Key,-20} {gk.Count(),6}  {string.Join(" | ", gk.Take(examples).Select(d => d.Detail))}");
        }
        return sb.ToString();
    }

    static string EffBorders(ISheet s, int r, int c) =>
        $"T{InAnG8.Core.Plan.Vba71.EdgeStyle(s, r, c, 'T')}/B{InAnG8.Core.Plan.Vba71.EdgeStyle(s, r, c, 'B')}/L{InAnG8.Core.Plan.Vba71.EdgeStyle(s, r, c, 'L')}/R{InAnG8.Core.Plan.Vba71.EdgeStyle(s, r, c, 'R')}";

    static string StripSheet(string s) => s.Contains('!') ? s[(s.IndexOf('!') + 1)..] : s;
    public static string Col(int c) { var s = ""; c++; while (c > 0) { int m = (c - 1) % 26; s = (char)('A' + m) + s; c = (c - 1) / 26; } return s; }
    static string Cut(string s) => s.Length > 40 ? s[..40] + "…" : s;
    static string Val(ICell? c)
    {
        if (c == null) return "";
        var t = c.CellType == CellType.Formula ? c.CachedFormulaResultType : c.CellType;
        return t switch
        {
            CellType.String => c.StringCellValue,
            CellType.Numeric => c.NumericCellValue.ToString("R"),
            CellType.Boolean => c.BooleanCellValue.ToString(),
            _ => ""
        };
    }
}
