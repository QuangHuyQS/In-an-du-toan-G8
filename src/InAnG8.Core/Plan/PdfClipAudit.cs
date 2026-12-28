using System.Text;
using UglyToad.PdfPig;
using UglyToad.PdfPig.Content;
using UglyToad.PdfPig.Graphics.Operations;
using UglyToad.PdfPig.Graphics.Operations.ClippingPaths;
using UglyToad.PdfPig.Graphics.Operations.PathConstruction;
using UglyToad.PdfPig.Graphics.Operations.SpecialGraphicsState;
using UglyToad.PdfPig.Graphics.Operations.TextShowing;

namespace InAnG8.Core.Plan;

/// <summary>1 ô bị cắt chữ trên PDF. Rộng / cao / <paramref name="NeedH"/> tính bằng điểm trên trang PDF (đã theo tỉ lệ in).</summary>
/// <param name="Page">Trang (1-based).</param>
/// <param name="Text">Chữ trong ô, các dòng nối nhau.</param>
/// <param name="NeedH">Chiều cao ô cần có để đủ chữ.</param>
/// <param name="Over">Phần nét chữ lòi ra ngoài ô (bị cắt).</param>
public sealed record ClippedCell(int Page, double W, double H, string Text, double NeedH, double Over);

/// <summary>
/// INAN-F24: soát PDF vừa xuất, tìm ô có chữ bị cắt trên / dưới. Excel vẽ chữ mỗi ô trong khung cắt (re W* n) đúng bằng ô,
/// nên so nét chữ với khung là biết chắc ô nào bị cắt (không phải đoán số dòng).
/// </summary>
public static class PdfClipAudit
{
    /// <summary>Nét chữ lòi ra khỏi ô quá mức này (điểm) mới tính là bị cắt.</summary>
    public const double Tol = 0.35;

    sealed record Clip(double X0, double Y0, double X1, double Y1);

    public static List<ClippedCell> Scan(string pdf)
    {
        using var doc = PdfDocument.Open(File.ReadAllBytes(pdf));
        var res = new List<ClippedCell>();
        foreach (var page in doc.GetPages()) ScanPage(page, res);
        return res;
    }

    static void ScanPage(Page page, List<ClippedCell> res)
    {
        // chữ của từng lệnh vẽ chữ
        var bySeq = page.Letters.GroupBy(l => l.TextSequence).ToDictionary(g => g.Key, g => g.ToList());
        if (bySeq.Count == 0) return;
        var cells = new List<(Clip C, List<List<Letter>> Runs)>();
        var stack = new Stack<(Clip? C, double[] M)>();
        Clip? cur = null, path = null;
        var ctm = new double[] { 1, 0, 0, 1, 0, 0 };
        int seq = 0;
        foreach (var op in page.Operations)
            switch (op)
            {
                case Push: stack.Push((cur, ctm)); break;
                case Pop: if (stack.Count > 0) (cur, ctm) = stack.Pop(); break;
                case ModifyCurrentTransformationMatrix cm:
                {
                    var a = cm.Value; var b = ctm;
                    ctm = new[]
                    {
                        a[0] * b[0] + a[1] * b[2], a[0] * b[1] + a[1] * b[3], a[2] * b[0] + a[3] * b[2], a[2] * b[1] + a[3] * b[3],
                        a[4] * b[0] + a[5] * b[2] + b[4], a[4] * b[1] + a[5] * b[3] + b[5],
                    };
                    break;
                }
                case AppendRectangle re:
                {
                    double x0 = re.LowerLeftX * ctm[0] + ctm[4], x1 = (re.LowerLeftX + re.Width) * ctm[0] + ctm[4];
                    double y0 = re.LowerLeftY * ctm[3] + ctm[5], y1 = (re.LowerLeftY + re.Height) * ctm[3] + ctm[5];
                    path = ctm[1] != 0 || ctm[2] != 0 ? null : new Clip(Math.Min(x0, x1), Math.Min(y0, y1), Math.Max(x0, x1), Math.Max(y0, y1));
                    break;
                }
                case ModifyClippingByEvenOddIntersect or ModifyClippingByNonZeroWindingIntersect: cur = path; break;
                case ShowText or ShowTextsWithPositioning or MoveToNextLineShowText or MoveToNextLineShowTextWithSpacing:
                    seq++;
                    if (cur == null || !bySeq.TryGetValue(seq, out var ls)) break;
                    if (cells.Count == 0 || cells[^1].C != cur) cells.Add((cur, new()));
                    cells[^1].Runs.Add(ls);
                    break;
            }

        foreach (var (c, runs) in cells)
        {
            double over = 0, top = double.MinValue, bot = double.MaxValue;
            var lines = new List<double>(); double size = 0;
            var text = new StringBuilder();
            foreach (var l in runs.SelectMany(r => r))
            {
                text.Append(l.Value);
                if (string.IsNullOrWhiteSpace(l.Value)) continue;
                var g = l.GlyphRectangle;
                if (g.Height <= 0 || Math.Abs(l.StartBaseLine.Y - l.EndBaseLine.Y) > 0.5) continue;   // chữ xoay / không đo được nét
                top = Math.Max(top, g.Top); bot = Math.Min(bot, g.Bottom);
                size = Math.Max(size, l.PointSize);
                if (!lines.Any(y => Math.Abs(y - l.StartBaseLine.Y) < 1.5)) lines.Add(l.StartBaseLine.Y);
            }
            if (lines.Count == 0) continue;
            over = Math.Max(top - c.Y1, c.Y0 - bot);
            if (over <= Tol) continue;
            lines.Sort();
            double pitch = lines.Count > 1 ? (lines[^1] - lines[0]) / (lines.Count - 1) : size * 1.26;
            double h = c.Y1 - c.Y0;
            res.Add(new ClippedCell(page.Number, c.X1 - c.X0, h, text.ToString(), Math.Max(Math.Max(lines.Count * pitch, top - bot + 1), h + over), over));
        }
    }

    /// <summary>Chữ để so ô PDF với ô Excel: NFC, bỏ mọi khoảng trắng / xuống dòng.</summary>
    public static string Key(string s)
    {
        var b = new StringBuilder(s.Length);
        foreach (var ch in s.Normalize(NormalizationForm.FormC))
            if (!char.IsWhiteSpace(ch) && ch != '\u00A0' && ch != '\u00AD') b.Append(ch);
        return b.ToString();
    }
}
