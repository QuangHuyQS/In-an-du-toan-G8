using System.Text;
using System.Text.RegularExpressions;
using InAnG8.Core.Detect;
using NPOI.SS.UserModel;

namespace InAnG8.Core.Tong;

/// <summary>
/// Đọc FILE TỔNG của 7.1 (phần đọc thuần, không xuất PDF):
/// <list type="bullet">
/// <item><see cref="TongSheets"/> = <c>APP_TongSheets</c>: các sheet đang hiện + số công thức liên kết ngoài.</item>
/// <item><see cref="Scan"/> = phần 1–2 của <c>TongRun</c> (<c>APP_Tong</c> chạy khô): dò liên kết từng dòng lá
/// qua tối đa 6 cấp file trung gian (SUBTOTAL / SUM / cộng ô), phân loại THKP / TB / nguyên sheet / không xuất,
/// đặt tên PDF <c>NN_</c> / <c>NN.kk_</c> trong thư mục con giống vị trí nguồn, lập <c>API_TongItems</c>.</item>
/// </list>
/// Trung thành với 7.1, kể cả chỗ trông như lỗi (xem docs/lech_co_chu_y.md mục "File tổng").
/// </summary>
public static class TongScanner
{
    // 'D:\thu muc\[file.xls]Sheet'!$F$13   hoặc   [file.xls]Sheet1!F13
    static readonly Regex Rx = new(
        @"(?:'([^']*)\[([^\]]+)\]([^']+)'|\[([^\]]+)\]([A-Za-z0-9_\.]+))!\$?([A-Za-z]{1,3})\$?([0-9]+)",
        RegexOptions.IgnoreCase | RegexOptions.CultureInvariant | RegexOptions.Compiled);

    // Tham chiếu nội bộ: A1, $A$1, A1:B5 (không có tên sheet đứng trước)
    static readonly Regex IRx = new(
        @"(^|[^A-Za-z0-9_!'\]\.\$:])\$?([A-Za-z]{1,3})\$?([0-9]{1,7})(:\$?([A-Za-z]{1,3})\$?([0-9]{1,7}))?",
        RegexOptions.IgnoreCase | RegexOptions.CultureInvariant | RegexOptions.Compiled);

    // TongTraceThkpRow: 'Sheet'!A1 / Sheet!A1
    static readonly Regex SheetRx = new(
        @"(?:'([^']+)'|([A-Za-z0-9_\.]+))!\$?([A-Za-z]{1,3})\$?([0-9]+)",
        RegexOptions.IgnoreCase | RegexOptions.CultureInvariant | RegexOptions.Compiled);

    // ================================================================
    //  APP_TongSheets / TongPickSheet / TongListLinkSheets
    // ================================================================

    /// <summary>Số công thức (A1:L400, cột D..L) có "[" và "!" – cách 7.1 đếm liên kết ngoài của 1 sheet.</summary>
    public static int CountLinks(TongBook b, ISheet ws)
    {
        int n = 0;
        for (int r = 1; r <= 400; r++)
            for (int c = 4; c <= 12; c++)
            {
                var f = b.Formula(ws, r, c);
                if (f.Length > 0 && f[0] == '=' && f.Contains('[') && f.Contains('!')) n++;
            }
        return n;
    }

    /// <summary>
    /// VBA <c>APP_TongSheets</c>: (tên, số link) của các sheet đang hiện, sắp số link giảm dần
    /// (đúng thuật toán đổi chỗ của 7.1 – không ổn định với các sheet bằng nhau). Không mở được → rỗng.
    /// </summary>
    public static List<(string Name, int Links)> TongSheets(string sumPath, TongBookCache? cache = null)
    {
        var res = new List<(string, int)>();
        var b = (cache ?? new TongBookCache()).Get(sumPath);
        if (b == null) return res;
        foreach (var ws in b.Sheets)
            if (b.IsVisible(ws)) res.Add((ws.SheetName, CountLinks(b, ws)));
        for (int i = 0; i < res.Count - 1; i++)
            for (int j = i + 1; j < res.Count; j++)
                if (res[j].Item2 > res[i].Item2) (res[i], res[j]) = (res[j], res[i]);
        return res;
    }

    /// <summary>Chuỗi trả về của <c>APP_TongSheets</c>: mỗi dòng "tên⇥số link" + vbLf.</summary>
    public static string TongSheetsText(string sumPath, TongBookCache? cache = null)
    {
        var sb = new StringBuilder();
        foreach (var (n, k) in TongSheets(sumPath, cache)) sb.Append(n).Append('\t').Append(k).Append('\n');
        return sb.ToString();
    }

    /// <summary>VBA <c>TongPickSheet</c>: sheet đang hiện có nhiều link nhất (bằng nhau giữ sheet trước); không có → null.</summary>
    public static ISheet? PickSheet(TongBook b)
    {
        ISheet? best = null; int bestN = 0;
        foreach (var ws in b.Sheets)
        {
            if (!b.IsVisible(ws)) continue;
            int n = CountLinks(b, ws);
            if (n > bestN) { bestN = n; best = ws; }
        }
        return best;
    }

    /// <summary>VBA <c>TongListLinkSheets</c>.</summary>
    public static string ListLinkSheets(TongBook b)
    {
        var sb = new StringBuilder("Cac sheet co the chon:\r\n");
        foreach (var ws in b.Sheets)
            if (b.IsVisible(ws)) sb.Append("  - ").Append(ws.SheetName).Append(" (").Append(CountLinks(b, ws)).Append(" link)\r\n");
        return sb.ToString();
    }

    // ================================================================
    //  Quét (TongRun phần 1–2)
    // ================================================================

    /// <summary>
    /// Quét file tổng: dò liên kết, lập danh sách mục in + mục. Không tạo thư mục, không ghi file
    /// (xem <see cref="TongReport.WriteOutputs"/>). <paramref name="cache"/> có thể dùng lại cho bước lập kế hoạch / xuất.
    /// </summary>
    public static TongScanResult Scan(string sumPath, TongOptions? opt = null, TongBookCache? cache = null)
    {
        opt ??= new TongOptions();
        cache ??= new TongBookCache(opt.CanOpen, opt.Locale);
        if (!File.Exists(sumPath)) return Fail(sumPath, opt, "Khong thay file tong hop: " + sumPath);
        var outFolder = NormOutFolder(opt.OutFolder, sumPath);
        var sumFolder = TongUtil.GetFolder2(sumPath);

        var wbS = cache.Get(sumPath);
        if (wbS == null) return Fail(sumPath, opt, "Khong mo duoc file tong hop.");
        ISheet? ws;
        if (opt.SheetName.Trim(' ').Length > 0)
        {
            ws = wbS.Sheet(opt.SheetName.Trim(' '));
            if (ws == null) return Fail(sumPath, opt, "File tong hop khong co sheet ten: " + opt.SheetName.Trim(' ') + "\r\n" + ListLinkSheets(wbS));
        }
        else ws = PickSheet(wbS);
        if (ws == null) return Fail(sumPath, opt, "File tong hop khong co sheet nao chua cong thuc lien ket toi file khac.");

        var st = new State(cache, wbS, ws, opt);

        // ---- 1) đọc các dòng có liên kết, đi theo từng cấp ----
        int lastRow = Math.Max(ws.LastRowNum + 1, 1);     // !! xấp xỉ UsedRange
        if (lastRow > 1500) lastRow = 1500;
        // cột liên kết = cột (D..L) có nhiều công thức trỏ ra file khác nhất
        var cnt = new int[13];
        for (int r = 1; r <= lastRow; r++)
            for (int c = 4; c <= 12; c++)
            {
                var f = wbS.Formula(ws, r, c);
                if (f.Contains('[') && f.Contains('!')) cnt[c]++;
            }
        int linkCol = 7, bestCnt = 0;
        for (int c = 4; c <= 12; c++) if (cnt[c] > bestCnt) { bestCnt = cnt[c]; linkCol = c; }

        string hdr = ""; int hdrRow = 0, nTop = 0;
        var rowText = new Dictionary<int, (string, string)>();
        for (int r = 1; r <= lastRow; r++)
        {
            var fmL = wbS.Formula(ws, r, linkCol);
            bool hit = ParseRef(fmL, wbS, cache, out _, out _, out _, out _);
            var a = wbS.Text(ws, r, 1).Trim(' ').Replace(",", ".");
            if (hit)
            {
                if (opt.ToLeaf > 0 && nTop >= opt.ToLeaf) break;
                nTop++;
                var bnm = TongUtil.OneLine(wbS.Text(ws, r, 2));
                rowText[r] = (bnm, wbS.Text(ws, r, linkCol).Trim(' '));
                st.CurTop = nTop; st.CurSumRow = r;
                st.CurLabel = RowLabel(wbS, ws, r, linkCol, hdr, a);
                st.CurChain = "";
                if (nTop < opt.FromLeaf)
                {
                    st.AddJob(bnm, "", TongKind.Thkp, "", 0, "Ngoai pham vi chay");
                    st.AddItem(nTop, st.CurLabel, bnm, wbS.Text(ws, r, linkCol), st.Jobs.Count - 1);
                }
                else
                {
                    st.Vis.Clear();
                    st.WalkBudget = 5000;
                    int firstJ = st.Jobs.Count;
                    foreach (Match m in Rx.Matches(fmL))
                        if (RefFromMatch(m, wbS, cache, out var p, out var s, out var rw, out var cl))
                            st.Expand(p, s, cl, rw, 0, bnm);
                    if (st.Jobs.Count == firstJ)
                        st.AddJob(bnm, "", TongKind.Thkp, "", 0, "Khong co file du toan chi tiet (lien ket noi bo / gia tri nhap tay)");
                    int cntJ = st.Jobs.Count - firstJ;
                    for (int q = firstJ; q < st.Jobs.Count; q++)
                    {
                        var j = st.Jobs[q];
                        if (cntJ > 1) j.Tag = TongUtil.F00(nTop) + "." + TongUtil.F00(q - firstJ + 1);
                        if (opt.Filter.Length > 0 && j.DetPath.Length > 0
                            && j.DetPath.IndexOf(opt.Filter, StringComparison.OrdinalIgnoreCase) < 0)
                        { j.DetPath = ""; j.Note = "Ngoai pham vi chay"; }
                    }
                    if (opt.FromLeaf <= 1) st.CurChain = ParentChain(wbS, ws, r, linkCol, hdrRow, opt.Locale);
                    st.AddItem(nTop, st.CurLabel, bnm, CellTxt(wbS, ws, r, linkCol, true, opt.Locale), firstJ);
                }
            }
            else if (TongUtil.IsPartHdr(a)) { hdr = a; hdrRow = r; }
        }
        if (st.Jobs.Count == 0) return Fail(sumPath, opt, "Khong co dong lien ket nao trong file tong hop.");
        ApplyRowSel(st.Jobs, opt.RowSel);
        foreach (var j in st.Jobs) if (j.Sel == "0" && j.DetPath.Length > 0) j.Skip = true;

        // ---- 2) tên PDF (trong thư mục con giống nguồn) + gom theo file chi tiết ----
        var files = new List<string>();
        foreach (var j in st.Jobs)
        {
            j.OutPdf = PdfPath(j, outFolder, sumFolder);
            if (j.DetPath.Length > 0 && !files.Any(f => string.Equals(f, j.DetPath, StringComparison.OrdinalIgnoreCase)))
                files.Add(j.DetPath);
        }

        return new TongScanResult
        {
            SumPath = sumPath, SumFolder = sumFolder, OutFolder = outFolder, SheetName = ws.SheetName, LinkCol = linkCol,
            NTop = nTop, Jobs = st.Jobs, Items = st.Items, Files = files, RowText = rowText,
            OpenedBooks = cache.Count, Options = opt,
        };
    }

    static TongScanResult Fail(string sumPath, TongOptions opt, string err) =>
        new() { SumPath = sumPath, SumFolder = TongUtil.GetFolder2(sumPath), Error = err, Options = opt };

    /// <summary>Thư mục PDF như 7.1: rỗng → &lt;thư mục file tổng&gt;PDF; luôn có "\" cuối.</summary>
    public static string NormOutFolder(string outFolder, string sumPath)
    {
        var o = (outFolder ?? "").Trim(' ');
        if (o.Length == 0) o = TongUtil.GetFolder2(sumPath) + "PDF";
        if (o.EndsWith('\\')) o = o[..^1];
        return o + "\\";
    }

    /// <summary>Tên PDF đầy đủ: &lt;thư mục PDF&gt;&lt;thư mục con&gt;NN[.kk]_&lt;nhãn tên&gt;.pdf.</summary>
    public static string PdfPath(TongJob j, string outFolder, string sumFolder) =>
        outFolder + SubDir(j.DetPath, sumFolder) + j.Tag + "_" + TongUtil.CleanName2(j.Label + " " + j.Nm, "HM") + ".pdf";

    /// <summary>VBA <c>TongSubDir</c>: thư mục con (tương đối, có "\" cuối) của file nguồn so với thư mục file tổng.</summary>
    public static string SubDir(string detPath, string sumFolder)
    {
        if (detPath.Length == 0) return "";
        var d = TongUtil.GetFolder2(detPath);
        if (string.Equals(VnText.Left(d, sumFolder.Length), sumFolder, StringComparison.OrdinalIgnoreCase))
            return d[sumFolder.Length..];
        return "_NGOAI THU MUC TONG\\";
    }

    // ================================================================
    //  Tham chiếu ngoài
    // ================================================================

    /// <summary>VBA <c>TongRefFromMatch</c>.</summary>
    static bool RefFromMatch(Match m, TongBook? baseWb, TongBookCache cache, out string fullPath, out string shName, out int rw, out int col)
    {
        fullPath = ""; shName = ""; rw = 0; col = 0;
        string d, f;
        if (m.Groups[2].Value.Length > 0) { d = m.Groups[1].Value; f = m.Groups[2].Value; shName = m.Groups[3].Value; }
        else { d = ""; f = m.Groups[4].Value; shName = m.Groups[5].Value; }
        if (f.Length == 0) return false;
        if (d.Length == 0)
        {
            var w = cache.FindOpenByName(f);
            if (w != null) fullPath = w.Path;
            else if (baseWb != null) fullPath = TongUtil.GetFolder2(baseWb.Path) + f;
            else fullPath = f;
        }
        else fullPath = d + f;
        shName = shName.Replace("''", "'");
        col = TongUtil.ColNum(m.Groups[6].Value);
        rw = ToInt(m.Groups[7].Value);
        return true;
    }

    /// <summary>VBA <c>TongParseRef</c>: tham chiếu ngoài ĐẦU TIÊN trong công thức.</summary>
    static bool ParseRef(string f, TongBook? baseWb, TongBookCache cache, out string fullPath, out string shName, out int rw, out int col)
    {
        fullPath = ""; shName = ""; rw = 0; col = 0;
        if (!f.Contains('[')) return false;
        var m = Rx.Match(f);
        if (!m.Success) return false;
        return RefFromMatch(m, baseWb, cache, out fullPath, out shName, out rw, out col);
    }

    static int ToInt(string s) => long.TryParse(s, out var v) ? (int)Math.Min(v, int.MaxValue) : 0;

    // ================================================================
    //  Bảng tổng: nhãn, dòng cha
    // ================================================================

    /// <summary>VBA <c>TongCellTxt</c>: chữ của ô (bỏ xuống dòng); isNum và ô là số → Format "#,##0" (locale hệ thống).</summary>
    public static string CellTxt(TongBook b, ISheet ws, int r, int c, bool isNum, TongLocale loc)
    {
        if (isNum && TongBook.Value2(ws, r, c) is double v) return TongUtil.VbaFormatThousands(v, loc);
        return TongUtil.OneLine(b.Text(ws, r, c));
    }

    /// <summary>VBA <c>TongParentRow</c>: dòng cha gần nhất phía trên có SUBTOTAL/SUM bao quanh ô (r, c); 0 = không có.</summary>
    public static int ParentRow(TongBook b, ISheet ws, int r, int c)
    {
        int lo = Math.Max(r - 400, 1);
        for (int p = r - 1; p >= lo; p--)
        {
            var fm = b.Formula(ws, p, c).ToUpperInvariant();
            if (!(fm.Contains("SUBTOTAL(") || fm.Contains("SUM("))) continue;
            if (fm.Contains('[')) continue;
            foreach (Match m in IRx.Matches(TongUtil.StripStrings(fm)))
            {
                if (m.Groups[4].Value.Length == 0) continue;
                if (TongUtil.ColNum(m.Groups[2].Value) != c) continue;
                int r1 = ToInt(m.Groups[3].Value), r2 = ToInt(m.Groups[6].Value);
                if (r1 <= r && r <= r2 && r1 > p) return p;
            }
        }
        return 0;
    }

    /// <summary>
    /// VBA <c>TongRowLabel</c>: nhãn phân cấp "STT cha-STT con…" (STT trống → thứ tự trong nhóm);
    /// phần con chứa phần cha (2.1 → 2.1.1) thì thay; thêm tiêu đề phần (A, B.1) nếu nhãn chưa bắt đầu bằng nó.
    /// </summary>
    public static string RowLabel(TongBook b, ISheet ws, int r, int c, string hdr, string a)
    {
        var parts = new List<string>();
        int cur = r, depth = 0;
        string own = a;
        while (depth < 8)
        {
            int par = ParentRow(b, ws, cur, c);
            if (own.Length == 0) own = par > 0 ? (cur - par).ToString() : "";
            if (own.Length > 0) parts.Add(own);
            if (par == 0) break;
            cur = par;
            own = b.Text(ws, cur, 1).Trim(' ').Replace(",", ".");
            depth++;
        }
        string s = "", prev = "";
        for (int k = parts.Count - 1; k >= 0; k--)
        {
            var one = parts[k];
            if (prev.Length > 0 && VnText.Left(one, prev.Length) == prev && one.Length > prev.Length)
            {
                s = s.Length > prev.Length ? s[..(s.Length - prev.Length - 1)] : "";
                if (s.Length > 0) s += "-";
                s += one;
            }
            else s += (s.Length > 0 ? "-" : "") + one;
            prev = one;
        }
        if (hdr.Length > 0 && VnText.Left(s, hdr.Length) != hdr) s = hdr + (s.Length > 0 ? "-" : "") + s;
        return s;
    }

    /// <summary>
    /// VBA <c>TongParentChain</c>: các dòng cha (SUBTOTAL/SUM bao quanh; không có thì dòng tiêu đề phần) từ trên xuống,
    /// "dòng␟STT␟nội dung␟giá trị" nối bằng ␞ (Chr 31 / Chr 30).
    /// </summary>
    public static string ParentChain(TongBook b, ISheet ws, int r, int c, int hdrRow, TongLocale loc)
    {
        var rows = new List<int>();
        int cur = r;
        while (rows.Count < 8)
        {
            int par = ParentRow(b, ws, cur, c);
            if (par == 0) break;
            rows.Add(par); cur = par;
        }
        if (hdrRow > 0 && hdrRow < r && rows.Count == 0) rows.Add(hdrRow);
        var sb = new StringBuilder();
        for (int k = rows.Count - 1; k >= 0; k--)
        {
            if (sb.Length > 0) sb.Append('\u001e');
            sb.Append(rows[k]).Append('\u001f').Append(CellTxt(b, ws, rows[k], 1, false, loc))
              .Append('\u001f').Append(CellTxt(b, ws, rows[k], 2, false, loc))
              .Append('\u001f').Append(CellTxt(b, ws, rows[k], c, true, loc));
        }
        return sb.ToString();
    }

    // ================================================================
    //  Chọn sheet theo mục
    // ================================================================

    /// <summary>VBA <c>TongApplyRowSel</c>: "7=1,2;8=1" → Sel của mọi mục in có Seq tương ứng ("" sau "=" → "0" = bỏ tick).</summary>
    public static void ApplyRowSel(List<TongJob> jobs, string rowSel)
    {
        var rs = (rowSel ?? "").Trim(' ');
        if (rs.Length == 0) return;
        foreach (var pr in rs.Split(';'))
        {
            int p = pr.IndexOf('=');
            if (p < 1) continue;
            int sq = (int)VbaVal(pr[..p]);
            var v = pr[(p + 1)..].Trim(' ');
            foreach (var j in jobs) if (j.Seq == sq) j.Sel = v.Length == 0 ? "0" : v;
        }
    }

    /// <summary>VBA <c>Val</c>: số ở đầu chuỗi (bỏ khoảng trắng), không có → 0.</summary>
    static double VbaVal(string s)
    {
        var t = s.Replace(" ", "").Replace("\t", "");
        int i = 0;
        if (i < t.Length && (t[i] == '-' || t[i] == '+')) i++;
        while (i < t.Length && (char.IsDigit(t[i]) || t[i] == '.')) i++;
        return double.TryParse(t[..i], System.Globalization.NumberStyles.Float, System.Globalization.CultureInfo.InvariantCulture, out var v) ? v : 0;
    }

    // ================================================================
    //  Trạng thái 1 lần quét: mTJ, mItems, mVis, mWalkBudget…
    // ================================================================

    sealed class State
    {
        public readonly TongBookCache Cache;
        public readonly TongBook SumBook;
        public readonly ISheet SumSheet;
        public readonly TongOptions Opt;
        public readonly List<TongJob> Jobs = new();
        public readonly List<TongItem> Items = new();
        public readonly HashSet<string> Vis = new();
        public int WalkBudget;
        public int CurTop, CurSumRow;
        public string CurLabel = "", CurChain = "";

        public State(TongBookCache cache, TongBook sumBook, ISheet ws, TongOptions opt)
        { Cache = cache; SumBook = sumBook; SumSheet = ws; Opt = opt; }

        /// <summary>VBA <c>TongAddJob</c>; trả chỉ số (0-based).</summary>
        public int AddJob(string nm, string path, TongKind kind, string sh, int rw, string note)
        {
            Jobs.Add(new TongJob
            {
                Seq = CurTop, SumRow = CurSumRow, Label = CurLabel, Tag = TongUtil.F00(CurTop),
                Nm = nm, DetPath = path, Kind = kind, SheetNm = sh, ThkpRow = rw, Note = note,
            });
            return Jobs.Count - 1;
        }

        /// <summary>VBA <c>TongAddItem</c> (jIdx 0-based).</summary>
        public void AddItem(int seq, string lbl, string nm, string valTxt, int jIdx)
        {
            if (jIdx >= 0 && jIdx < Jobs.Count)
            {
                var j = Jobs[jIdx];
                string viTri = j.DetPath.Length == 0 ? j.Note
                    : j.Kind == TongKind.Thkp ? (j.ThkpRow > 0 ? "THKP dong " + j.ThkpRow : "ca file")
                    : j.Kind == TongKind.Tb ? "sheet " + j.SheetNm
                    : "in nguyen sheet " + j.SheetNm;
                Items.Add(new TongItem(seq, lbl, nm, valTxt.Trim(' '), true,
                    j.DetPath.Length > 0 ? TongUtil.GetFileName2(j.DetPath) : "", viTri,
                    j.Kind == TongKind.Thkp && j.DetPath.Length > 0, j.DetPath, j.ThkpRow, j.Kind, j.HmName,
                    CurSumRow, CurChain));
            }
            else
                Items.Add(new TongItem(seq, lbl, nm, valTxt.Trim(' '), false, "", "", false, "", 0, TongKind.Thkp, "", CurSumRow, CurChain));
        }

        /// <summary>VBA <c>TongIsDuToan</c>: file dự toán = có sheet tên chứa "THKP".</summary>
        static bool IsDuToan(TongBook w) => w.Sheets.Any(s => VnText.NormUp(s.SheetName).Contains("THKP", StringComparison.Ordinal));

        /// <summary>VBA <c>TongExpand</c>: đi theo 1 tham chiếu (file, sheet, dòng, cột) → thêm các mục in.</summary>
        public void Expand(string path, string sh, int col, int rw, int depth, string nm)
        {
            var shU = VnText.NormUp(sh);
            if (shU.Contains("THKP", StringComparison.Ordinal))
            {
                AddJob(nm, path, TongKind.Thkp, sh, rw, "");
                return;
            }
            if (depth > 6)
            {
                AddJob(nm, "", TongKind.Thkp, "", 0, "Lien ket qua sau (>6 cap), dung tai: " + path);
                return;
            }
            var key = ("x|" + path + "|" + sh + "|" + rw + "|" + col).ToLowerInvariant();
            if (!Vis.Add(key)) return;

            var w = Cache.Get(path);
            if (w == null)
            {
                AddJob(nm, "", TongKind.Thkp, "", 0, "Khong mo duoc file: " + path);
                return;
            }
            if (IsDuToan(w))
            {
                if (shU.Contains("TH CHI PHI TB", StringComparison.Ordinal))
                    AddJob(nm, path, TongKind.Tb, sh, 0, "");
                else
                {
                    // vd 'TH chi phi XD'!C5: cả file dự toán; tên hạng mục ở cột B của dòng đó
                    int jj = AddJob(nm, path, TongKind.Thkp, sh, 0, "");
                    var wsX = w.Sheet(sh);
                    string hmT = wsX != null ? w.Text(wsX, rw, 2).Trim(' ') : "";
                    if (hmT.StartsWith('+')) hmT = hmT[1..].Trim(' ');
                    if (VnText.NormUp(hmT).StartsWith("HANG MUC", StringComparison.Ordinal) && hmT.Contains(':'))
                        hmT = hmT[(hmT.IndexOf(':') + 1)..].Trim(' ');
                    if (VnText.NormUp(hmT).Contains("TONG CONG", StringComparison.Ordinal)) hmT = "";
                    Jobs[jj].HmName = hmT;
                    if (wsX != null) Jobs[jj].ThkpRow = TraceThkpRow(w, wsX, rw, col, 0);
                }
                return;
            }
            var ws = w.Sheet(sh);
            if (ws == null)
            {
                AddJob(nm, "", TongKind.Thkp, "", 0, "File '" + TongUtil.GetFileName2(path) + "' khong co sheet '" + sh + "'");
                return;
            }
            int n = WalkCell(w, ws, rw, col, depth, nm, 0);
            if (n == 0) AddJob(nm, path, TongKind.Raw, ws.SheetName, 0, "");    // không còn liên kết xuống → in nguyên sheet
        }

        /// <summary>VBA <c>TongWalkCell</c>: đi xuống 1 ô của file trung gian; trả số tham chiếu ngoài đã đi theo.</summary>
        int WalkCell(TongBook b, ISheet ws, int r, int c, int depth, string nm, int lvl)
        {
            if (lvl > 8) return 0;
            WalkBudget--;
            if (WalkBudget < 0) return 0;
            var key = ("c|" + b.Path + "|" + ws.SheetName + "|" + r + "|" + c).ToLowerInvariant();
            if (!Vis.Add(key)) return 0;

            var fm = b.Formula(ws, r, c);
            if (!fm.StartsWith('=')) return 0;
            var rowNm = RowName(b, ws, r, nm);
            int n = 0;

            // 1) liên kết ra file khác
            if (fm.Contains('['))
            {
                foreach (Match m in Rx.Matches(fm))
                    if (RefFromMatch(m, b, Cache, out var p, out var s, out var rr, out var cc))
                    {
                        Expand(p, s, cc, rr, depth + 1, rowNm);
                        n++;
                    }
                if (n > 0) return n;
            }

            // 2) tham chiếu cùng sheet: SUBTOTAL(9,G9:G35), SUM(...), =E11+E12 ...
            bool isSub = fm.ToUpperInvariant().Contains("SUBTOTAL");
            foreach (Match m in IRx.Matches(TongUtil.StripStrings(fm)))
            {
                int c1 = TongUtil.ColNum(m.Groups[2].Value), r1 = ToInt(m.Groups[3].Value), c2, r2;
                if (m.Groups[4].Value.Length > 0) { c2 = TongUtil.ColNum(m.Groups[5].Value); r2 = ToInt(m.Groups[6].Value); }
                else { c2 = c1; r2 = r1; }
                if (c1 < 1 || c1 > 200 || c2 > 200) continue;
                if (r2 < r1) (r1, r2) = (r2, r1);
                if (c2 < c1) (c1, c2) = (c2, c1);
                if (r2 - r1 > 500) r2 = r1 + 500;
                for (int y = r1; y <= r2; y++)
                    for (int x = c1; x <= c2; x++)
                    {
                        if (y == r && x == c) continue;
                        var f2 = b.Formula(ws, y, x);
                        if (!f2.StartsWith('=')) continue;
                        if (isSub && f2.ToUpperInvariant().Contains("SUBTOTAL")) continue;
                        n += WalkCell(b, ws, y, x, depth, rowNm, lvl + 1);
                    }
            }
            return n;
        }

        /// <summary>VBA <c>TongRowName</c>: chữ cột B của dòng (bỏ trống / số); không có thì tên cha.</summary>
        static string RowName(TongBook b, ISheet ws, int r, string fallback)
        {
            var t = TongUtil.OneLine(b.Text(ws, r, 2));
            if (t.Length == 0 || TongUtil.VbaIsNumeric(t)) t = fallback;
            return t;
        }

        /// <summary>
        /// VBA <c>TongTraceThkpRow</c>: dịch ngược 1 ô (vd 'TH chi phi XD'!C5) theo công thức nội bộ qua các sheet trung gian
        /// đến sheet THKP → số dòng THKP (0 = không thấy).
        /// </summary>
        static int TraceThkpRow(TongBook b, ISheet ws, int r, int c, int lvl)
        {
            if (lvl > 5) return 0;
            var fm = b.Formula(ws, r, c);
            if (!fm.StartsWith('=')) return 0;
            foreach (Match m in SheetRx.Matches(fm))
            {
                var nm = m.Groups[1].Value.Length > 0 ? m.Groups[1].Value : m.Groups[2].Value;
                if (nm.Contains('[') || nm.Contains('\\')) continue;
                nm = nm.Replace("''", "'");
                int rr = ToInt(m.Groups[4].Value), cc = TongUtil.ColNum(m.Groups[3].Value);
                if (VnText.NormUp(nm).Contains("THKP", StringComparison.Ordinal)) return rr;
                var w2 = b.Sheet(nm);
                if (w2 != null)
                {
                    int t = TraceThkpRow(b, w2, rr, cc, lvl + 1);
                    if (t > 0) return t;
                }
            }
            return 0;
        }
    }
}
