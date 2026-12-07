using InAnG8.Core.Detect;
using NPOI.SS.UserModel;

namespace InAnG8.Core.Plan;

/// <summary>Một khối hạng mục trên sheet (dòng đầu, dòng cuối, loại "TB"/"XD"/"", dòng ghi tên HM) – đếm từ 1.</summary>
public sealed record HmBlock(int Top, int Bottom, string Kind, int HmRow);

/// <summary>
/// Các hàm THUẦN của nhánh nhiều hạng mục 7.1 (ScanBlocks, ClassifyBlockKind, PhysBlockForHm…) – chỉ đọc giá trị ô
/// qua NPOI, chuyển 1:1 từ inanDTG8_V6.bas. Mã sheet hệ 6: 1 THKP, 2 GTH, 3 ĐGCT, 4 CT, 5 GT, 6 TB.
/// </summary>
public static class Blocks71
{
    static string T(ISheet ws, int r, int c) => Vba71.SafeText2(ws, r, c);
    static string Up(ISheet ws, int r, int c) => VnText.NormUp(T(ws, r, c));

    // ------------------------------------------------------------
    //  Dòng cuối (LastRowAnyCol / SheetLastRow2)
    // ------------------------------------------------------------

    /// <summary>
    /// VBA <c>LastRowAnyCol</c>: <c>Columns(col).Find("*", LookIn:=xlFormulas, xlPrevious)</c> – dòng cuối có công thức /
    /// hằng không rỗng ở cột, KỂ CẢ dòng ẩn; không có → 1.
    /// </summary>
    public static int LastRowAnyCol(ISheet ws, int col)
    {
        for (int r = ws.LastRowNum + 1; r >= 1; r--)
        {
            var cell = ws.GetRow(r - 1)?.GetCell(col - 1);
            if (cell == null) continue;
            switch (cell.CellType)
            {
                case CellType.Blank: continue;
                case CellType.String: if (string.IsNullOrEmpty(cell.StringCellValue)) continue; return r;   // "*" không khớp chuỗi rỗng
                default: return r;   // số, công thức (chữ công thức luôn khác rỗng), bool, lỗi
            }
        }
        return 1;
    }

    /// <summary>VBA <c>GetMarkerCol2Letter</c>: Công trình = E, còn lại = A.</summary>
    public static int MarkerCol(int idx) => idx == 4 ? 5 : 1;

    /// <summary>VBA <c>SheetLastRow2</c>: dòng cuối theo cột A + cột đánh dấu + cột riêng từng loại sheet.</summary>
    public static int SheetLastRow2(ISheet ws, int idx)
    {
        int lastR = LastRowAnyCol(ws, 1);
        lastR = Math.Max(lastR, LastRowAnyCol(ws, MarkerCol(idx)));
        if (idx == 2)       // GTH: dòng TỔNG HẠNG MỤC / TỔNG CÔNG TRÌNH / LÀM TRÒN để trống cột A
            foreach (var c in new[] { 3, 9, 11, 12 }) lastR = Math.Max(lastR, LastRowAnyCol(ws, c));
        if (idx == 6)       // TH chi phí TB: cột A chỉ có STT ở vài dòng
            for (int c = 2; c <= 10; c++) lastR = Math.Max(lastR, LastRowAnyCol(ws, c));
        if (idx == 4)       // Công trình: dữ liệu ở cột E/F
        {
            lastR = Math.Max(lastR, LastRowAnyCol(ws, 6));
            lastR = Math.Max(lastR, LastRowAnyCol(ws, 5));
        }
        return lastR < 1 ? 1 : lastR;
    }

    // ------------------------------------------------------------
    //  Nhận dạng dòng
    // ------------------------------------------------------------

    /// <summary>VBA <c>GetTitleMarkers</c>: chữ tiêu đề tổng thể (đầu mỗi khối) theo loại sheet.</summary>
    public static string[] TitleMarkers(int idx) => idx switch
    {
        1 => new[] { "BANG TONG HOP DU TOAN", "TONG HOP DU TOAN CHI PHI" },
        2 => new[] { "GIA XAY DUNG TONG HOP" },
        3 => new[] { "DON GIA XAY DUNG CHI TIET" },
        4 => new[] { "BANG DU TOAN HANG MUC", "DU TOAN HANG MUC CONG TRINH" },
        _ => Array.Empty<string>(),
    };

    /// <summary>VBA <c>RightMatch</c>: s kết thúc bằng suffix.</summary>
    public static bool RightMatch(string s, string suffix) => s.Length >= suffix.Length && s.EndsWith(suffix, StringComparison.Ordinal);

    /// <summary>VBA <c>IsHangMucLine</c> (đầu vào đã NormUp2): "HANG MUC:" ở đầu, hoặc dòng tên trần kết thúc "- LAP DAT THIET BI" / "- XAY DUNG".</summary>
    public static bool IsHangMucLine(string up)
    {
        if (VnText.Left(up, 9) == "HANG MUC:" || VnText.Left(up, 13) == "TEN HANG MUC:"
            || VnText.Left(up, 10) == "HANG MUC :" || VnText.Left(up, 14) == "TEN HANG MUC :") return true;
        if (VnText.Has(up, "TONG HOP")) return false;
        if (VnText.Has(up, "DON GIA XAY DUNG CHI TIET")) return false;
        if (VnText.Has(up, "DU TOAN CHI PHI XAY DUNG")) return false;
        if (VnText.Left(up, 14) == "TEN CONG TRINH") return false;
        if (VnText.Left(up, 10) == "TEN DU AN") return false;
        if (VnText.Left(up, 11) == "CONG TRINH:") return false;
        return RightMatch(up, " - LAP DAT THIET BI") || RightMatch(up, "- LAP DAT THIET BI")
            || RightMatch(up, " - XAY DUNG") || RightMatch(up, "- XAY DUNG");
    }

    /// <summary>VBA <c>ClassifyBlockKind</c>: loại khối "TB" / "XD" / "" theo dòng đầu, rồi dòng có "HANG MUC", rồi dòng trần có hậu tố.</summary>
    public static string ClassifyBlockKind(ISheet ws, int r1, int r2)
    {
        for (int c = 1; c <= 6; c++)
        {
            var up = Up(ws, r1, c);
            if (up.Length == 0) continue;
            if (VnText.Has(up, "LAP DAT THIET BI")) return "TB";
            if (RightMatch(up, "XAY DUNG") && VnText.Left(up, 14) != "TEN CONG TRINH"
                && !VnText.Has(up, "TONG HOP") && !VnText.Has(up, "CHI TIET")) return "XD";
        }
        for (int r = r1; r <= r2; r++)
            for (int c = 1; c <= 6; c++)
            {
                var up = Up(ws, r, c);
                if (!VnText.Has(up, "HANG MUC")) continue;
                if (VnText.Has(up, "LAP DAT THIET BI")) return "TB";
                if (VnText.Has(up, "THIET BI")) return "TB";
                if (VnText.Has(up, "XAY DUNG")) return "XD";
            }
        for (int r = r1; r <= r2; r++)
            for (int c = 1; c <= 6; c++)
            {
                var up = Up(ws, r, c);
                if (VnText.Has(up, "TONG HOP") || VnText.Has(up, "DON GIA XAY DUNG CHI TIET")
                    || VnText.Has(up, "DU TOAN CHI PHI") || VnText.Left(up, 14) == "TEN CONG TRINH") continue;
                if (RightMatch(up, "LAP DAT THIET BI")) return "TB";
                if (RightMatch(up, "- XAY DUNG")) return "XD";
            }
        return "";
    }

    /// <summary>VBA <c>FindOverallTitleRow</c>: dòng đầu tiên trong [r1, r2] có chữ tiêu đề tổng thể ở cột A; 0 = không có.</summary>
    public static int FindOverallTitleRow(ISheet ws, int idx, int r1, int r2)
    {
        var titles = TitleMarkers(idx);
        for (int r = r1; r <= r2; r++)
        {
            var up = Up(ws, r, 1);
            foreach (var t in titles)
                if (t.Length > 0 && VnText.Has(up, t)) return r;
        }
        return 0;
    }

    // ------------------------------------------------------------
    //  ScanBlocks
    // ------------------------------------------------------------

    /// <summary>
    /// VBA <c>ScanBlocks</c>: chia sheet thành các khối hạng mục.
    /// <list type="bullet">
    /// <item>Công trình (4): khối theo dòng "HM" / "THM" ở cột E; khối 1 bắt đầu từ tiêu đề tổng thể.</item>
    /// <item>GTH / ĐGCT (2, 3): theo dòng tiêu đề lặp lại nếu ra nhiều khối hơn số dòng "HẠNG MỤC:".</item>
    /// <item>Còn lại: theo dòng "HẠNG MỤC:" (cột A); đầu khối = tiêu đề tổng thể gần nhất phía trên (≤ 6 dòng).</item>
    /// </list>
    /// </summary>
    public static List<HmBlock> ScanBlocks(ISheet ws, int idx)
    {
        int lastR = SheetLastRow2(ws, idx);
        var res = new List<HmBlock>();

        if (idx == 4)
        {
            var hmRows = new List<int>(); var thmRows = new List<int>();
            for (int r = 1; r <= lastR; r++)
            {
                var e = VnText.VbTrim(T(ws, r, 5)).ToUpperInvariant();   // UCase$(Trim(...)) cột E
                if (e == "HM") hmRows.Add(r);
                else if (e == "THM") thmRows.Add(r);
            }
            // !! 7.1 khai báo mảng 1..20: > 20 dòng HM / THM thì VBA báo lỗi (bỏ in cả file) – ở đây không giới hạn.
            int firstTitle = FindOverallTitleRow(ws, idx, 1, lastR);
            if (firstTitle == 0) firstTitle = 1;
            int nh = hmRows.Count, nt = thmRows.Count;
            for (int b = 1; b <= nh; b++)
            {
                int top = b == 1 ? firstTitle : hmRows[b - 1];
                int bottom = b <= nt ? thmRows[b - 1] : b < nh ? hmRows[b] - 1 : lastR;
                res.Add(new HmBlock(top, bottom, ClassifyBlockKind(ws, top, bottom), hmRows[b - 1]));
            }
            return res;
        }

        var hmR = new List<int>();
        for (int r = 1; r <= lastR; r++)
            if (IsHangMucLine(Up(ws, r, 1))) hmR.Add(r);

        if (idx == 2 || idx == 3)
        {
            var tk = TitleMarkers(idx);
            var tops = new List<(int Top, int HmRow, string Kind)>();
            for (int rr = 1; rr <= lastR; rr++)
            {
                var up = Up(ws, rr, 1);
                bool hit = false;
                foreach (var t in tk) if (t.Length > 0 && VnText.Has(up, t)) hit = true;
                if (!hit) continue;
                int nmRow = rr;
                for (int q = rr + 1; q <= rr + 5; q++)
                {
                    var ua = Up(ws, q, 1);
                    if (ua.Length > 2 && VnText.Left(ua, 10) != "CONG TRINH" && ua != "STT") { nmRow = q; break; }
                }
                tops.Add((rr, nmRow, ClassifyBlockKind(ws, nmRow, nmRow)));
            }
            int nBlk = tops.Count;
            if (nBlk >= 2 && (hmR.Count < 2 || nBlk > hmR.Count))
            {
                for (int i = 0; i < nBlk; i++)
                {
                    int bottom = i < nBlk - 1 ? tops[i + 1].Top - 1 : lastR;
                    if (bottom < tops[i].Top) bottom = tops[i].Top;
                    res.Add(new HmBlock(tops[i].Top, bottom, tops[i].Kind, tops[i].HmRow));
                }
                return res;
            }
        }
        if (hmR.Count == 0) return res;
        // !! 7.1 khai báo mảng dòng "HẠNG MỤC:" 1..20: > 20 dòng thì VBA báo lỗi – ở đây không giới hạn.

        var tl = new List<(int Top, int HmRow, string Kind)>();
        foreach (var h in hmR)
        {
            int top = FindOverallTitleRow(ws, idx, Math.Max(1, h - 6), h);
            if (top == 0) top = h;
            tl.Add((top, h, ClassifyBlockKind(ws, h, h)));
        }
        for (int i = 0; i < tl.Count; i++)
        {
            int bottom = i < tl.Count - 1 ? tl[i + 1].Top - 1 : lastR;
            if (bottom < tl[i].Top) bottom = tl[i].Top;
            res.Add(new HmBlock(tl[i].Top, bottom, tl[i].Kind, tl[i].HmRow));
        }
        return res;
    }

    // ------------------------------------------------------------
    //  Tên hạng mục / khối
    // ------------------------------------------------------------

    /// <summary>VBA <c>NormHmName</c>: NormUp2, bỏ tiền tố "...HANG MUC:", "-" và "," → cách, gom cách, Trim.</summary>
    public static string NormHmName(string s)
    {
        var up = VnText.NormUp(s);
        int p = up.IndexOf("HANG MUC", StringComparison.Ordinal);
        if (p >= 0)
        {
            up = up[(p + 8)..];
            while (up.Length > 0 && (up[0] == ' ' || up[0] == ':')) up = up[1..];
        }
        up = up.Replace("-", " ").Replace(",", " ");
        while (up.Contains("  ")) up = up.Replace("  ", " ");
        return VnText.VbTrim(up);
    }

    /// <summary>VBA <c>BlockHmName</c>: tên HM ở dòng tiêu đề khối (ô cột A..H có "HANG MUC"; CT: cột F..H; GTH/ĐGCT: cột A).</summary>
    public static string BlockHmName(ISheet ws, int r)
    {
        for (int c = 1; c <= 8; c++)
        {
            var t = T(ws, r, c);
            if (t.Length > 0 && VnText.Has(VnText.NormUp(t), "HANG MUC")) return NormHmName(t);
        }
        for (int c = 6; c <= 8; c++)
        {
            var t = T(ws, r, c);
            if (VnText.VbTrim(t).Length > 3) return NormHmName(t);
        }
        var a = T(ws, r, 1);
        return VnText.VbTrim(a).Length > 3 ? NormHmName(a) : "";
    }

    /// <summary>
    /// VBA <c>PhysBlockForHm</c>: khối vật lý (1..n) của hạng mục thứ <paramref name="hm"/> (tên <paramref name="hmName"/>,
    /// loại <paramref name="hmKind"/>, file có <paramref name="hmCount"/> HM); 0 = sheet không có khối này.
    /// 1) trùng tên tuyệt đối; 2) chứa tên (chỉ nhận nếu duy nhất); 3) trùng loại TB/XD duy nhất; 4) số khối = số HM → theo thứ tự.
    /// </summary>
    public static int PhysBlockForHm(ISheet ws, int idx, int hm, string hmName, string hmKind, int hmCount)
    {
        var bk = ScanBlocks(ws, idx);
        int n = bk.Count;
        if (n == 0) return 0;
        var want = NormHmName(hmName);
        if (want.Length > 0)
        {
            for (int i = 0; i < n; i++)
                if (BlockHmName(ws, bk[i].HmRow) == want) return i + 1;
            int nHit = 0, iHit = 0;
            for (int i = 0; i < n; i++)
            {
                var nm = BlockHmName(ws, bk[i].HmRow);
                if (nm.Length > 0 && (VnText.Has(nm, want) || VnText.Has(want, nm))) { nHit++; iHit = i + 1; }
            }
            if (nHit == 1) return iHit;
        }
        if (hmKind.Length > 0)
        {
            int cnt = 0, hit = 0;
            for (int i = 0; i < n; i++) if (bk[i].Kind == hmKind) { cnt++; hit = i + 1; }
            if (cnt == 1) return hit;
        }
        return n == hmCount && hm <= n ? hm : 0;
    }

    /// <summary>
    /// VBA <c>FindHeaderRowInRange</c>: dòng tiêu đề cột ("STT" ở cột A) trong [r1, r2] và dòng tiêu đề thứ 2
    /// (GTH, TB: luôn dòng dưới; CT: dòng dưới nếu cột A trống). THKP: không lặp tiêu đề → (0, 0).
    /// </summary>
    public static (int Row1, int Row2) FindHeaderRowInRange(ISheet ws, int idx, int r1, int r2)
    {
        if (idx == 1) return (0, 0);
        for (int r = r1; r <= r2; r++)
        {
            if (VnText.VbTrim(T(ws, r, 1)).ToUpperInvariant() != "STT") continue;
            int r2b = idx switch
            {
                2 or 6 => r + 1,
                4 => VnText.VbTrim(T(ws, r + 1, 1)).Length == 0 ? r + 1 : 0,
                _ => 0,
            };
            return (r, r2b);
        }
        return (0, 0);
    }

    // ------------------------------------------------------------
    //  Tên PDF
    // ------------------------------------------------------------

    /// <summary>VBA <c>CleanName2</c>: bỏ ký tự cấm trong tên file, gom cách, cắt 60 ký tự.</summary>
    public static string CleanName2(string nm, string fallback)
    {
        var s = VnText.VbTrim(nm);
        if (s.Length == 0) return fallback;
        foreach (var ch in new[] { "\\", "/", ":", "*", "?", "\"", "<", ">", "|", "\n", "\r", "\t" }) s = s.Replace(ch, " ");
        while (s.Contains("  ")) s = s.Replace("  ", " ");
        s = VnText.VbTrim(s);
        if (s.Length > 60) s = s[..60];
        return s.Length == 0 ? fallback : s;
    }

    /// <summary>
    /// VBA <c>HmSuffix</c>: hậu tố tên PDF của hạng mục (<paramref name="no"/> = số thứ tự khi in).
    /// Theo tên HM: "-&lt;tên&gt;"; mặc định: "_HMk Lắp đặt" / "_HMk Xây dựng" / "_HMk" theo loại HM.
    /// </summary>
    public static string HmSuffix(string hmName, string newName, int no, bool tenTheoHm)
    {
        if (tenTheoHm) return "-" + CleanName2(newName.Length > 0 ? newName : hmName, "HM" + no);
        return DtWorkbook.KindFromName(hmName) switch
        {
            "TB" => "_HM" + no + " Lắp đặt",
            "XD" => "_HM" + no + " Xây dựng",
            _ => "_HM" + no,
        };
    }
}
