using System.Diagnostics;
using InAnG8.Core.Tong;
using Xunit.Abstractions;

namespace InAnG8.Core.Tests;

/// <summary>
/// INAN-T020: so phần ĐỌC FILE TỔNG (<see cref="TongScanner"/>) với đáp án do chính macro 7.1 chạy thật
/// (<c>tmp/golden_out_tong/&lt;bộ&gt;/</c>: sheets.txt, quet.txt, items.tsv, xuat.txt, PDF/…).
/// Không có thư mục tmp (máy khác / CI) → không sinh ca nào (bỏ qua, không fail).
/// </summary>
public class TongGoldenTests : IClassFixture<TongGoldenTests.Cache>
{
    static string RepoDir => Path.GetFullPath(Path.Combine(AppContext.BaseDirectory, "..", "..", "..", "..", ".."));
    static string GoldenOut => Path.Combine(RepoDir, "tmp", "golden_out_tong");
    static string GoldenIn => Path.Combine(RepoDir, "tmp", "golden_in");

    /// <summary>Quét 1 lần cho mọi test của 1 bộ (quét mất vài giây).</summary>
    public sealed class Cache
    {
        readonly Dictionary<string, (TongScanResult R, TimeSpan T)> _d = new();
        public (TongScanResult R, TimeSpan T) Get(string bo)
        {
            lock (_d)
            {
                if (_d.TryGetValue(bo, out var v)) return v;
                var p = ThamSo(bo);
                var sw = Stopwatch.StartNew();
                var r = TongScanner.Scan(p["sum"], new TongOptions
                {
                    SheetName = p["sheet"],
                    OutFolder = OutFolderOf(bo, "quet.txt"),
                    RowSel = p.GetValueOrDefault("rowSel", ""),
                    // Chỉ mở file nằm trong thư mục golden_in (không bao giờ đụng ổ mạng / M:)
                    CanOpen = path => path.StartsWith(GoldenIn, StringComparison.OrdinalIgnoreCase),
                });
                sw.Stop();
                v = (r, sw.Elapsed);
                _d[bo] = v;
                return v;
            }
        }
    }

    readonly Cache _cache;
    readonly ITestOutputHelper _out;
    public TongGoldenTests(Cache cache, ITestOutputHelper output) { _cache = cache; _out = output; }

    public static IEnumerable<object[]> Cases()
    {
        if (!Directory.Exists(GoldenOut)) yield break;
        foreach (var d in Directory.GetDirectories(GoldenOut).OrderBy(x => x, StringComparer.Ordinal))
        {
            if (!File.Exists(Path.Combine(d, "tham_so.txt"))) continue;
            var p = ThamSo(Path.GetFileName(d));
            if (!File.Exists(p["sum"])) continue;
            yield return new object[] { Path.GetFileName(d) };
        }
    }

    /// <summary>tham_so.txt: "khóa=giá trị" mỗi dòng. Đường dẫn file tổng đổi về thư mục repo hiện tại.</summary>
    static Dictionary<string, string> ThamSo(string bo)
    {
        var d = new Dictionary<string, string>();
        foreach (var ln in File.ReadAllLines(Path.Combine(GoldenOut, bo, "tham_so.txt")))
        {
            int p = ln.IndexOf('=');
            if (p > 0) d[ln[..p]] = ln[(p + 1)..];
        }
        d["sum"] = Path.Combine(GoldenIn, bo, Path.GetFileName(d["sum"]));
        return d;
    }

    static string[] Lines(string bo, string file) =>
        File.ReadAllText(Path.Combine(GoldenOut, bo, file)).Replace("\r\n", "\n").Split('\n');

    /// <summary>Dòng "Thu muc   : ..." của báo cáo 7.1.</summary>
    static string OutFolderOf(string bo, string file) =>
        Lines(bo, file).First(l => l.StartsWith("Thu muc   : ", StringComparison.Ordinal))["Thu muc   : ".Length..];

    static void AssertLines(string[] expect, string[] actual, string what)
    {
        int n = Math.Min(expect.Length, actual.Length);
        for (int i = 0; i < n; i++)
            Assert.True(expect[i] == actual[i], $"{what} dòng {i + 1}:\n  7.1: {expect[i]}\n  bản 8: {actual[i]}");
        Assert.True(expect.Length == actual.Length, $"{what}: số dòng 7.1 = {expect.Length}, bản 8 = {actual.Length}");
    }

    // ------------------------------------------------------------
    //  T021: APP_TongSheets
    // ------------------------------------------------------------

    [Theory]
    [MemberData(nameof(Cases))]
    public void TongSheets_KhopGolden71(string bo)
    {
        var expect = File.ReadAllText(Path.Combine(GoldenOut, bo, "sheets.txt"));
        var got = TongScanner.TongSheetsText(ThamSo(bo)["sum"]);
        Assert.Equal(expect, got);
    }

    // ------------------------------------------------------------
    //  T022: báo cáo quét (APP_Tong dry) + API_TongItems
    // ------------------------------------------------------------

    [Theory]
    [MemberData(nameof(Cases))]
    public void Quet_BaoCaoKhopGolden71(string bo)
    {
        var (r, t) = _cache.Get(bo);
        _out.WriteLine($"Quét {bo}: {t.TotalSeconds:0.0} s, {r.NTop} mục → {r.Jobs.Count} mục in, {r.Files.Count} file chi tiết, mở {r.OpenedBooks} sổ");
        Assert.Null(r.Error);
        var expect = Lines(bo, "quet.txt");
        var rep = "0\t" + TongReport.Build(r, dryRun: true, now: DateTime.Now);
        var got = rep.Replace("\r\n", "\n").Split('\n');
        Assert.StartsWith("0\t" + TongReport.Title + " - ", got[0]);   // 7.1 ghi "(V6.5)"
        AssertLines(expect[1..], got[1..], "quet.txt");
    }

    [Theory]
    [MemberData(nameof(Cases))]
    public void Quet_ItemsKhopGolden71(string bo)
    {
        var (r, _) = _cache.Get(bo);
        var expect = File.ReadAllText(Path.Combine(GoldenOut, bo, "items.tsv")).Replace("\r\n", "\n").TrimEnd('\n').Split('\n')
            // 7.1 viết tiền theo locale máy ("2,713,247,241"); bản 8 luôn dạng Việt (người dùng 05/12) → đổi golden trước khi so
            .Select(l => System.Text.RegularExpressions.Regex.Replace(l, @"(?<![\d.,])\d{1,3}(?:,\d{3})+(?![\d,])", m => m.Value.Replace(",", "."))).ToArray();
        var got = r.Items.Select(it => string.Join("\t", it.ToApi13().Select(s => s.Replace("\t", " ").Replace("\r", " ").Replace("\n", "\\n")))).ToArray();
        AssertLines(expect, got, "items.tsv");
    }

    // ------------------------------------------------------------
    //  T022/T023: danh sách job in sau khi lập kế hoạch từng file (chung PDF, HM) = báo cáo xuất thật
    // ------------------------------------------------------------

    [Theory]
    [MemberData(nameof(Cases))]
    public void XuatThat_BaoCaoKhopGolden71(string bo)
    {
        var (r0, _) = _cache.Get(bo);
        // Báo cáo xuất có thư mục PDF khác thư mục quét → đặt lại tên PDF theo thư mục xuất
        var r = r0.WithOutFolder(OutFolderOf(bo, "xuat.txt"));
        var plans = TongFilePlanner.PlanAll(r);
        TongFilePlanner.MarkAllExported(r, plans);       // giả định mọi PDF xuất được (golden: 0 mục lỗi)
        var expect = Lines(bo, "xuat.txt");
        int nOk = r.Jobs.Count(j => j.Done);
        var rep = nOk + "\t" + TongReport.Build(r, dryRun: false, now: DateTime.Now);
        var got = rep.Replace("\r\n", "\n").Split('\n');
        Assert.Equal(expect[0][..expect[0].IndexOf('\t')], got[0][..got[0].IndexOf('\t')]);
        // "gia tri:" của báo cáo SAU khi xuất là số Excel tính lại khi các file chi tiết đang mở (liên kết sống),
        // không phải số lưu trong file → bỏ phần đó (báo cáo quét đã so đủ). Xem lech_co_chu_y.md mục File tổng.
        AssertLines(expect[1..].Select(BoGiaTri).ToArray(), got[1..].Select(BoGiaTri).ToArray(), "xuat.txt");
    }

    [Theory]
    [MemberData(nameof(Cases))]
    public void GhiDia_ThuMucConVaThuTuXuatNhu71(string bo)
    {
        var (r0, _) = _cache.Get(bo);
        var tmp = Path.Combine(Path.GetTempPath(), "inan_tong_" + Guid.NewGuid().ToString("N"));
        try
        {
            var r = r0.WithOutFolder(tmp);
            var rep = TongReport.Build(r, dryRun: true, now: DateTime.Now);
            TongReport.WriteOutputs(r, rep);
            var q = Path.Combine(GoldenOut, bo, "_quet");
            var want = Directory.GetDirectories(q, "*", SearchOption.AllDirectories).Select(p => p[q.Length..]).Order(StringComparer.Ordinal);
            var have = Directory.GetDirectories(tmp, "*", SearchOption.AllDirectories).Select(p => p[tmp.Length..]).Order(StringComparer.Ordinal);
            Assert.Equal(want, have);
            var golden = File.ReadAllBytes(Path.Combine(q, "_THU_TU_XUAT.txt"));
            var mine = File.ReadAllBytes(Path.Combine(tmp, "_THU_TU_XUAT.txt"));
            Assert.Equal(golden[..2], mine[..2]);            // BOM UTF-16 LE như CreateTextFile(…, True, True)
        }
        finally { try { Directory.Delete(tmp, true); } catch { } }
    }

    [Theory]
    [MemberData(nameof(Cases))]
    public void HmMap_KhopHangMucCuaKeHoach(string bo)
    {
        var (r0, _) = _cache.Get(bo);
        var r = r0.WithOutFolder(OutFolderOf(bo, "xuat.txt"));
        var plans = TongFilePlanner.PlanAll(r);
        int nMulti = 0;
        foreach (var p in plans)
        {
            var thkp = p.Jobs.Where(j => r.Jobs[j].Kind == TongKind.Thkp).ToList();
            var map = TongFilePlanner.HmMap(p.Path, string.Join(",", thkp.Select(j => r.Jobs[j].ThkpRow)),
                string.Join("|", thkp.Select(j => r.Jobs[j].HmName)));
            if (!p.MultiHm) { if (thkp.Count > 0) Assert.Equal("0\t", map); continue; }
            nMulti++;
            var hs = map.Split('\t')[1].Split(',').Select(int.Parse).ToList();
            Assert.Equal(p.HmNames.Count.ToString(), map.Split('\t')[0]);
            for (int i = 0; i < thkp.Count; i++)
                if (r.Jobs[thkp[i]].Hm > 0) Assert.Equal(r.Jobs[thkp[i]].Hm, hs[i]);
        }
        _out.WriteLine($"{plans.Count} file, {nMulti} file nhiều HM");
    }

    // ------------------------------------------------------------
    //  T024: kế hoạch in theo file tổng (TongPrinter.BuildWork) – PDF + sheet in đúng như 7.1 đã xuất
    // ------------------------------------------------------------

    [Theory]
    [MemberData(nameof(Cases))]
    public void KeHoachIn_PdfVaSheetKhopGolden71(string bo)
    {
        var (r0, _) = _cache.Get(bo);
        var outDir = OutFolderOf(bo, "xuat.txt");
        var r = r0.WithOutFolder(outDir);
        var plans = TongFilePlanner.PlanAll(r);
        var s = new TongPrintSettings();
        var pdfDir = Path.Combine(GoldenOut, bo, "PDF");
        var got = new List<string>();
        int nSheetOk = 0;
        foreach (var p in plans)
        {
            var w = TongPrinter.BuildWork(r, p, s);
            if (w.Plan == null) continue;
            Assert.Equal(p.AllPdfs(r).OrderBy(x => x, StringComparer.Ordinal), w.Plan.Pdfs.Select(x => x.Output).OrderBy(x => x, StringComparer.Ordinal));
            foreach (var job in w.Plan.Pdfs)
            {
                var rel = job.Output[outDir.Length..];
                got.Add(rel);
                // sheet in: tên theo chỉ số trong <pdf>.sheets.txt của bản golden (sổ đã xếp sheet in liền nhau đúng thứ tự)
                var gp = Path.Combine(pdfDir, rel);
                var gold = Directory.GetFiles(Path.GetDirectoryName(gp)!, Path.GetFileName(gp) + ".golden.*").First();
                var gw = InAnG8.Core.Verify.WorkbookDiff.Open(gold);
                var want = File.ReadAllText(gp + ".sheets.txt").Trim().Split(',').Select(i => gw.GetSheetName(int.Parse(i) - 1)).ToList();
                Assert.True(want.SequenceEqual(job.Sheets), $"{rel}: sheet 7.1 [{string.Join(", ", want)}] / bản 8 [{string.Join(", ", job.Sheets)}]");
                nSheetOk++;
            }
        }
        var have = Directory.GetFiles(pdfDir, "*.pdf", SearchOption.AllDirectories).Select(p => p[(pdfDir.Length + 1)..]).Order(StringComparer.Ordinal);
        Assert.Equal(have, got.Order(StringComparer.Ordinal));
        _out.WriteLine($"{got.Count} PDF, {nSheetOk} PDF đúng sheet + thứ tự");
    }

    static string BoGiaTri(string ln)
    {
        int p = ln.IndexOf("  | gia tri: ", StringComparison.Ordinal);
        return p >= 0 ? ln[..p] : ln;
    }

    [Theory]
    [MemberData(nameof(Cases))]
    public void ThuMucCon_ChiTaoChoMucDuocTick(string bo)
    {
        // bản 8: mục bỏ tick không tạo thư mục rỗng (7.1 tạo thư mục cho mọi mục)
        var (r0, _) = _cache.Get(bo);
        var r = r0.WithOutFolder(Path.Combine(Path.GetTempPath(), "inan_x"));
        var giu = r.Jobs.FirstOrDefault(j => j.DetPath.Length > 0 && TongScanner.SubDir(j.DetPath, r.SumFolder).Length > 0);
        if (giu == null) return;
        foreach (var j in r.Jobs) if (j != giu && j.DetPath.Length > 0) j.Skip = true;
        var sd = TongScanner.SubDir(giu.DetPath, r.SumFolder);
        var all = TongFilePlanner.SubDirsToCreate(r);
        Assert.NotEmpty(all);
        Assert.All(all, d => Assert.StartsWith(d, sd, StringComparison.OrdinalIgnoreCase));
        foreach (var j in r.Jobs) j.Skip = true;
        Assert.Empty(TongFilePlanner.SubDirsToCreate(r));
    }

    [Theory]
    [MemberData(nameof(Cases))]
    public void XuatThat_TenPdfKhopThuMucGolden71(string bo)
    {
        var (r0, _) = _cache.Get(bo);
        var outDir = OutFolderOf(bo, "xuat.txt");
        var r = r0.WithOutFolder(outDir);
        var plans = TongFilePlanner.PlanAll(r);
        var want = plans.SelectMany(p => p.AllPdfs(r)).Select(p => p[outDir.Length..]).OrderBy(x => x, StringComparer.Ordinal).ToList();
        var pdfDir = Path.Combine(GoldenOut, bo, "PDF");
        var have = Directory.GetFiles(pdfDir, "*.pdf", SearchOption.AllDirectories)
            .Select(p => p[(pdfDir.Length + 1)..]).OrderBy(x => x, StringComparer.Ordinal).ToList();
        Assert.Equal(have, want);
        // thư mục con bản 8 sẽ tạo = thư mục con 7.1 đã tạo
        var dirs = Directory.GetDirectories(pdfDir, "*", SearchOption.AllDirectories)
            .Select(p => p[(pdfDir.Length + 1)..] + "\\").OrderBy(x => x, StringComparer.Ordinal).ToList();
        var subDirs = TongFilePlanner.SubDirsToCreate(r).OrderBy(x => x, StringComparer.Ordinal).ToList();
        Assert.Equal(dirs, subDirs);
    }
}
