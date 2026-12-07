using InAnG8.Core.Detect;
using InAnG8.Core.Plan;
using NPOI.SS.UserModel;

namespace InAnG8.Core.Tong;

/// <summary>Một PDF theo hạng mục của file nhiều HM (VBA <c>lstJ / lstHm / lstPdf</c> → <c>gForcePdf(hm)</c>).</summary>
public sealed record TongHmPdf(int Job, int Hm, string Pdf);

/// <summary>
/// Kế hoạch xuất 1 file chi tiết – phần QUYẾT ĐỊNH của <c>TongDoFile</c> (chưa đụng tới bản in):
/// mục nào in sheet riêng (TB / nguyên sheet), file 1 HM in chung 1 PDF, file nhiều HM mỗi HM 1 PDF.
/// Bước xuất lấy kế hoạch này rồi gọi planner 1 HM / nhiều HM (ProcessWorkbookNHM với <c>gForcePdf</c>).
/// </summary>
public sealed class TongFilePlan
{
    public string Path { get; init; } = "";
    /// <summary>Mục của file (chỉ số 0-based trong <see cref="TongScanResult.Jobs"/>), không gồm mục bỏ tick.</summary>
    public List<int> Jobs { get; } = new();
    /// <summary>"Khong mo duoc file: …" – cả file không xuất.</summary>
    public string? Error { get; set; }
    /// <summary>Mục TB / RAW cần xuất (mỗi mục 1 sheet → 1 PDF = <see cref="TongJob.OutPdf"/>), theo thứ tự.</summary>
    public List<int> SheetJobs { get; } = new();
    /// <summary>File nhiều hạng mục (DetectTwoHangMuc).</summary>
    public bool MultiHm { get; set; }
    /// <summary>Số HM (gHMCount) và tên (gHMNames) khi <see cref="MultiHm"/>.</summary>
    public IReadOnlyList<string> HmNames { get; set; } = Array.Empty<string>();
    /// <summary>File nhiều HM: các PDF theo HM (thứ tự như 7.1), selN chung hoặc Sel riêng của mục.</summary>
    public List<TongHmPdf> HmPdfs { get; } = new();
    /// <summary>Mục "cả file" (liên kết vào dòng tổng) của file nhiều HM; -1 = không có.</summary>
    public int WholeJob { get; set; } = -1;
    /// <summary>File 1 HM: mục xuất PDF (các mục THKP khác của file trỏ chung PDF này); -1 = không có.</summary>
    public int SingleJob { get; set; } = -1;

    /// <summary>Mọi PDF sẽ tạo ra từ file này.</summary>
    public IEnumerable<string> AllPdfs(TongScanResult r)
    {
        foreach (var j in SheetJobs) yield return r.Jobs[j].OutPdf;
        foreach (var h in HmPdfs) yield return h.Pdf;
        if (SingleJob >= 0) yield return r.Jobs[SingleJob].OutPdf;
    }
}

/// <summary>
/// Lập kế hoạch từng file chi tiết sau khi quét (VBA <c>TongRun</c> phần 3 + <c>TongDoFile</c> trước lúc xuất):
/// gom mục theo file, chung PDF (cùng sheet TB/RAW, file 1 HM, cùng hạng mục), gán hạng mục (<c>TongHmOf</c> /
/// <c>TongHmByName</c>), mục "cả file" của file nhiều HM → <c>&lt;tên&gt;_HMk.pdf</c>.
/// </summary>
public static class TongFilePlanner
{
    /// <summary>Lập kế hoạch cho mọi file chi tiết (bỏ mục Skip). Ghi DupOf / Hm / Note vào <see cref="TongScanResult.Jobs"/>.</summary>
    public static List<TongFilePlan> PlanAll(TongScanResult r, TongBookCache? cache = null)
    {
        cache ??= new TongBookCache(r.Options.CanOpen, r.Options.Locale);
        var res = new List<TongFilePlan>();
        foreach (var f in r.Files)
        {
            var idx = new List<int>();
            for (int i = 0; i < r.Jobs.Count; i++)
                if (string.Equals(r.Jobs[i].DetPath, f, StringComparison.OrdinalIgnoreCase) && !r.Jobs[i].Skip) idx.Add(i);
            if (idx.Count == 0) continue;
            res.Add(PlanFile(r, f, idx, cache));
        }
        return res;
    }

    /// <summary>Phần quyết định của <c>TongDoFile</c> cho 1 file.</summary>
    public static TongFilePlan PlanFile(TongScanResult r, string path, List<int> jIdxIn, TongBookCache cache)
    {
        var plan = new TongFilePlan { Path = path };
        plan.Jobs.AddRange(jIdxIn);
        var J = r.Jobs;
        var book = cache.Get(path);
        if (book == null)
        {
            plan.Error = "Khong mo duoc file: " + path;
            foreach (var i in jIdxIn) J[i].Note = plan.Error;
            return plan;
        }

        // ---- mục TB / RAW: mỗi sheet 1 PDF ; cùng sheet → chung PDF ----
        var jIdx = new List<int>();
        for (int i = 0; i < jIdxIn.Count; i++)
        {
            var ji = J[jIdxIn[i]];
            if (ji.Kind == TongKind.Thkp) { jIdx.Add(jIdxIn[i]); continue; }
            int q;
            for (q = 0; q < i; q++)
            {
                var jq = J[jIdxIn[q]];
                if (jq.Kind == ji.Kind && string.Equals(jq.SheetNm, ji.SheetNm, StringComparison.OrdinalIgnoreCase) && jq.DupOf < 0) break;
            }
            if (q < i)
            {
                ji.DupOf = jIdxIn[q];
                ji.Note = "Trung sheet voi muc " + J[jIdxIn[q]].Tag + " - xuat chung 1 PDF";
            }
            else plan.SheetJobs.Add(jIdxIn[i]);
        }
        if (jIdx.Count == 0) return plan;

        var dt = new DtWorkbook(book.Workbook);
        var names = dt.DetectHangMucBlocks();
        if (names.Count >= 2)
        {
            // ---- file nhiều hạng mục: mỗi mục 1 PDF ----
            plan.MultiHm = true;
            plan.HmNames = names;
            var wsT = dt.FindSheet2(1);
            var owner = new int[DtWorkbook.MaxHm + 1];
            Array.Fill(owner, -1);
            int wholeJ = -1;
            foreach (var jx in jIdx)
            {
                var j = J[jx];
                int hm = HmOf(wsT, j.ThkpRow, names);
                if (hm == 0 && j.HmName.Length > 0) hm = HmByName(j.HmName, names);
                if (hm == 0 && j.ThkpRow == 0)
                {
                    if (wholeJ < 0) wholeJ = jx;
                    else { j.DupOf = wholeJ; j.Note = "Ca file - xuat chung voi muc " + J[wholeJ].Tag; }
                }
                else if (hm == 0)
                    j.Note = "Khong xac dinh duoc hang muc (THKP dong " + j.ThkpRow + ") trong file nhieu hang muc";
                else if (owner[hm] >= 0)
                {
                    j.Hm = hm; j.DupOf = owner[hm];
                    j.Note = "Trung hang muc voi muc " + J[owner[hm]].Tag + " - xuat chung 1 PDF";
                }
                else
                {
                    j.Hm = hm; owner[hm] = jx;
                    plan.HmPdfs.Add(new TongHmPdf(jx, hm, j.OutPdf));
                }
            }
            // Mục "cả file": mỗi hạng mục chưa có PDF riêng → <tên>_HMk.pdf
            if (wholeJ >= 0)
            {
                plan.WholeJob = wholeJ;
                var w = J[wholeJ];
                var baseP = w.OutPdf[..^4];
                int nW = 0;
                for (int hm = 1; hm <= names.Count; hm++)
                {
                    if (owner[hm] < 0 && plan.HmPdfs.Count < 20)
                    {
                        nW++;
                        plan.HmPdfs.Add(new TongHmPdf(wholeJ, hm, baseP + "_HM" + hm + ".pdf"));
                        owner[hm] = wholeJ;
                    }
                }
                if (nW == 0)
                {
                    w.Note = "Ca file - cac hang muc da co trong PDF cua muc khac";
                    w.DupOf = owner[1];
                }
                else
                    w.Note = "Ca file " + names.Count + " hang muc - xuat " + nW + " PDF <ten>_HMk.pdf (hang muc da co PDF o muc khac thi khong xuat lai)";
            }
        }
        else
        {
            // ---- file 1 hạng mục: mọi mục trỏ chung 1 PDF ----
            int first = jIdx[0];
            plan.SingleJob = first;
            for (int i = 1; i < jIdx.Count; i++)
            {
                J[jIdx[i]].DupOf = first;
                J[jIdx[i]].Note = "File chi co 1 hang muc - xuat chung PDF voi muc " + J[first].Tag;
            }
        }
        return plan;
    }

    /// <summary>
    /// VBA <c>TongHmOf</c>: hạng mục (1..n) chứa dòng THKP <paramref name="r"/>: khối vật lý chứa dòng
    /// (không có thì khối cuối có dòng "HẠNG MỤC:" ≤ r) rồi đổi sang số HM qua <c>PhysBlockForHm</c>.
    /// !! 7.1 bỏ ẩn mọi dòng sheet THKP trước khi quét khối (<c>EntireRow.Hidden = False</c>) – mô hình đọc file gốc, không ẩn dòng.
    /// </summary>
    public static int HmOf(ISheet? ws, int r, IReadOnlyList<string> names)
    {
        if (ws == null || r <= 0) return 0;
        var bk = Blocks71.ScanBlocks(ws, 1);
        if (bk.Count == 0) return 0;
        int phys = 0;
        for (int i = 0; i < bk.Count; i++)
            if (r >= bk[i].Top && r <= bk[i].Bottom) { phys = i + 1; break; }
        if (phys == 0)
            for (int i = 0; i < bk.Count; i++)
                if (bk[i].HmRow <= r) phys = i + 1;
        if (phys == 0) return 0;
        for (int hm = 1; hm <= names.Count; hm++)
            if (Blocks71.PhysBlockForHm(ws, 1, hm, names[hm - 1], DtWorkbook.KindFromName(names[hm - 1]), names.Count) == phys) return hm;
        return 0;
    }

    /// <summary>
    /// VBA <c>APP_HmMap</c>: hạng mục ứng với các dòng THKP <paramref name="rowsCsv"/> ("12,40,0") của 1 file dự toán;
    /// tên HM ở sheet trung gian <paramref name="names"/> ("ten1|ten2|ten3") dùng khi không có dòng THKP.
    /// Trả "nHM⇥h1,h2,h3" (0 = cả file / không rõ); file 1 HM hoặc không mở được: "0⇥".
    /// </summary>
    public static string HmMap(string path, string rowsCsv, string names, TongBookCache? cache = null)
    {
        var book = (cache ?? new TongBookCache()).Get(path);
        if (book == null) return "0\t";
        var dt = new DtWorkbook(book.Workbook);
        var hmNames = dt.DetectHangMucBlocks();
        if (hmNames.Count < 2) return "0\t";
        var wsT = dt.FindSheet2(1);
        var rr = rowsCsv.Split(',');
        var nn = names.Split('|');
        var parts = new List<string>();
        for (int i = 0; i < rr.Length; i++)
        {
            int hm = 0;
            try { hm = HmOf(wsT, (int)VbaValInt(rr[i]), hmNames); } catch { hm = 0; }
            var nm = i < nn.Length ? nn[i] : "";
            if (hm == 0 && nm.Length > 0) hm = HmByName(nm, hmNames);
            parts.Add(hm.ToString());
        }
        return hmNames.Count + "\t" + string.Join(",", parts);
    }

    static long VbaValInt(string s)
    {
        var t = s.Replace(" ", "");
        int i = 0;
        if (i < t.Length && (t[i] == '-' || t[i] == '+')) i++;
        while (i < t.Length && char.IsDigit(t[i])) i++;
        return long.TryParse(t[..i], out var v) ? v : 0;
    }

    /// <summary>VBA <c>TongHmByName</c>: trùng khớp trước, rồi chứa nhau.</summary>
    public static int HmByName(string nm, IReadOnlyList<string> names)
    {
        var a = VnText.NormUp(nm).Trim(' ');
        if (a.Length == 0) return 0;
        for (int k = 1; k <= names.Count; k++)
            if (VnText.NormUp(names[k - 1]).Trim(' ') == a) return k;
        for (int k = 1; k <= names.Count; k++)
        {
            var b = VnText.NormUp(names[k - 1]).Trim(' ');
            if (b.Length > 0 && (b.Contains(a, StringComparison.Ordinal) || a.Contains(b, StringComparison.Ordinal))) return k;
        }
        return 0;
    }

    /// <summary>
    /// Giả lập "mọi PDF xuất được" (để so báo cáo xuất thật của 7.1 khi chưa có bước xuất):
    /// mục sheet riêng, PDF theo HM, mục file 1 HM → Done.
    /// </summary>
    public static void MarkAllExported(TongScanResult r, IEnumerable<TongFilePlan> plans)
    {
        foreach (var p in plans)
        {
            foreach (var j in p.SheetJobs) r.Jobs[j].Done = true;
            foreach (var h in p.HmPdfs) r.Jobs[h.Job].Done = true;
            if (p.SingleJob >= 0) r.Jobs[p.SingleJob].Done = true;
        }
    }

    /// <summary>
    /// Thư mục con (tương đối thư mục PDF, có "\" cuối) 7.1 tạo khi đặt tên PDF (<c>TongMkDirs</c>), gồm cả thư mục cha,
    /// theo thứ tự gặp.
    /// </summary>
    public static List<string> SubDirsToCreate(TongScanResult r)
    {
        var res = new List<string>();
        foreach (var j in r.Jobs)
        {
            if (j.DetPath.Length == 0 || j.Skip) continue;   // bản 8: mục bỏ tick không tạo thư mục rỗng (7.1 tạo hết)
            var sd = TongScanner.SubDir(j.DetPath, r.SumFolder);
            if (sd.Length == 0) continue;
            int p = 0;
            while ((p = sd.IndexOf('\\', p)) >= 0)
            {
                var part = sd[..(p + 1)];
                if (!res.Contains(part, StringComparer.OrdinalIgnoreCase)) res.Add(part);
                p++;
            }
        }
        return res;
    }
}
