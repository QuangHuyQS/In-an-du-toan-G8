// InAnG8.Cli – công cụ nội bộ P1 (không phát hành).
//   golden <bộ> [lọc]   : với mỗi file của bộ golden (tmp/golden_out/<bộ>): pha ĐỌC C# → plan.json → ExcelHost in (lưu bản đã
//                         dàn trang) → so với bản dàn trang 7.1 (WorkbookDiff) → tmp/p1_out/<bộ>/<file>/…  + bảng tổng.
//   plan <file> [tham_so.txt] : chỉ in plan JSON ra màn hình.
//   diff <bộ>           : liệt kê mọi chỗ 7.1 sửa workbook (nguồn ↔ golden).
//   ghep <bộ> <lọc>     : chạy 1 file nhiều HM ở chế độ GHÉP 1 PDF (không có golden, chỉ kiểm chạy được).
//   golden-tong <bộ> [lọc] : xuất theo file tổng (T024) rồi so với golden 7.1 tmp/golden_out_tong/<bộ> → tmp/p1_out_tong/<bộ>.
using System.Diagnostics;
using System.Text;
using InAnG8.Core.Plan;
using InAnG8.Core.Tong;
using InAnG8.Core.Verify;
using InAnG8.Hosts.Excel;
using InAnG8.Hosts.Libre;

Console.OutputEncoding = Encoding.UTF8;
string root = FindRoot();
string tmp = Path.Combine(root, "tmp");
switch (args.ElementAtOrDefault(0))
{
    case "golden": return Golden(args[1], args.ElementAtOrDefault(2));
    case "lo": return Lo(args[1], args.ElementAtOrDefault(2));
    case "an-ten": return AnTen(args[1], args[2], args.ElementAtOrDefault(3) ?? "excel");   // an-ten <file> <thư mục ra> [excel|lo]: INAN-F23 in gốc / ẩn dự án / ẩn công trình / ẩn cả hai
    case "luu-excel": return LuuExcel(args[1], args[2], args.ElementAtOrDefault(3) ?? "excel");   // luu-excel <file> <thư mục ra> [excel|lo]
    case "in":   // in <file> <thư mục ra> [excel|lo] [sel1]: in 1 file như app (F24 giãn dòng; F25 bật, INAN_F25=0 thì tắt) + lưu Excel
    {
        bool f25 = Environment.GetEnvironmentVariable("INAN_F25") != "0";
        var od = Path.GetFullPath(args[2]); Directory.CreateDirectory(od);
        var (p, m) = new DuToanPlanner().Build(Path.GetFullPath(args[1]), new PlanSettings { OutFolder = od, TieuDeKL = f25, AnSoHM = f25, CotThemCT = Environment.GetEnvironmentVariable("INAN_F28") != "0", AnMaHieuCT = Environment.GetEnvironmentVariable("INAN_ANMA") == "1", Sel1 = args.ElementAtOrDefault(4) ?? "1,2,3,4,5", SelN = "6,1,2,3,4,5" });
        if (p == null) { Console.WriteLine("KHÔNG LẬP ĐƯỢC: " + m); return 1; }
        using IPrintHost h = args.ElementAtOrDefault(3) == "lo" ? new LibreHost() : new ExcelHost();
        var r = h.Print(p, new PrintOptions(SaveXls: true));
        Console.WriteLine($"ok={r.Ok} pdf={r.Pdfs.Count} {r.Elapsed.TotalSeconds:0.0}s {r.UserMessage}");
        foreach (var w in r.Warnings) Console.WriteLine("  " + w);
        return r.Ok ? 0 : 1;
    }
    case "soat-truoc":   // soat-truoc <file dự toán | thư mục…>: INAN-F27 các chỗ cần xem trước khi in
        foreach (var f in args.Skip(1).SelectMany(a => Directory.Exists(a) ? Directory.GetFiles(a, "*.xls*", SearchOption.AllDirectories) : new[] { a }).Where(f => !Path.GetFileName(f).StartsWith("~$")))
        {
            try
            {
                var full = Path.GetFullPath(f); var sw = Stopwatch.StartNew();
                var w = InAnG8.Core.Detect.DtWorkbook.Open(full); var d = InAnG8.Core.Detect.DuToanDetector.Detect(w);
                long t0 = sw.ElapsedMilliseconds; var l = InAnG8.Core.Check.Preflight.Run(w, d);
                Console.WriteLine($"{Path.GetFileName(f)}: loai {d.Kind}, {l.Count} cho, mo {t0} ms + soat {sw.ElapsedMilliseconds - t0} ms");
                foreach (var x in l) Console.WriteLine($"   [{x.Loai}] {x.Sheet}: {x.Text}");
            }
            catch (Exception e) { Console.WriteLine($"{Path.GetFileName(f)}: LOI {e.GetType().Name} {e.Message}"); }
        }
        return 0;
    case "soat-tong":   // soat-tong <file tổng> [sheet]: INAN-F27; chỉ mở file chi tiết cùng cây thư mục với file tổng
    {
        var full = Path.GetFullPath(args[1]); var dir = Path.GetDirectoryName(full)! + Path.DirectorySeparatorChar;
        var ca = new TongBookCache(p => p.StartsWith(dir, StringComparison.OrdinalIgnoreCase));
        foreach (var sh in args.Length > 2 ? new[] { args[2] } : ca.Get(full)!.Sheets.Select(x => x.SheetName).ToArray())
            foreach (var x in InAnG8.Core.Check.Preflight.RunTong(ca, full, sh)) Console.WriteLine($"   [{x.Loai}] {x.Sheet}: {x.Text}");
        return 0;
    }
    case "soat":   // soat <pdf…>: các ô bị cắt chữ
        foreach (var f in args.Skip(1)) { var c = PdfClipAudit.Scan(f); Console.WriteLine($"{Path.GetFileName(f)}: {c.Count}"); foreach (var x in c) Console.WriteLine($"  tr {x.Page} cao {x.H:0.0} cần {x.NeedH:0.0} lòi {x.Over:0.00} «{x.Text}»"); }
        return 0;
    case "plan":
    {
        var s = args.Length > 2 ? TS(args[2], Path.GetDirectoryName(args[1])!) : new PlanSettings();
        var (p, m) = new DuToanPlanner().Build(args[1], s with { CotThemCT = Environment.GetEnvironmentVariable("INAN_F28") != "0" });
        Console.WriteLine(p?.ToJson() ?? m);
        return p == null ? 1 : 0;
    }
    case "diff": return Diff7(args[1]);
    case "pa": return PaCheck(args[1]);
    case "cell": return CellInfo(args[1], args[2], args[3]);
    case "probe": return Probe(args[1], args[2], args.ElementAtOrDefault(3) ?? "pagesetup");
    case "ghep": return Ghep(args[1], args[2]);
    case "ngam": return Ngam(args[1], int.Parse(args[2]), args.ElementAtOrDefault(3) ?? "thuong");
    case "ngam-lo": return NgamLo(args[1], int.Parse(args[2]), args.ElementAtOrDefault(3) ?? "thuong");
    case "golden-tong": return GoldenTong(args[1], args.ElementAtOrDefault(2));
    case "tong-one":   // tong-one <bộ> <seq> [goc|an_da|an_ct|an_ca2|kl]: xem trước 1 mục file tổng (APP_TongOne) → tmp/p1_out_tong/<bộ>_one[/<an>]
    {
        var gDir = Path.Combine(tmp, "golden_out_tong", args[1]);
        var ts = File.ReadAllLines(Path.Combine(gDir, "tham_so.txt")).Where(l => l.Contains('='))
            .ToDictionary(l => l[..l.IndexOf('=')], l => l[(l.IndexOf('=') + 1)..]);
        var inDir = Path.Combine(tmp, "golden_in", args[1]);
        var an = args.ElementAtOrDefault(3) ?? "";   // INAN-F23
        var od = Path.Combine(tmp, "p1_out_tong", args[1] + "_one", an);
        if (Directory.Exists(od)) Directory.Delete(od, true);
        using var host = new ExcelHost();
        var r = TongPrinter.RunOne(Path.Combine(inDir, Path.GetFileName(ts["sum"])), int.Parse(args[2]),
            new TongOptions { SheetName = ts["sheet"], OutFolder = od, CanOpen = p => p.StartsWith(inDir, StringComparison.OrdinalIgnoreCase) },
            new TongPrintSettings { Sel1 = an == "kl" ? "4" : ts["sel1"], SelN = an == "kl" ? "4" : ts["selN"], TieuDeKL = an == "kl", AnSoHM = an == "kl", AnDuAn = an is "an_da" or "an_ca2", AnCongTrinh = an is "an_ct" or "an_ca2" }, host, null, new SyncProgress(Console.WriteLine));
        Console.WriteLine($"{r.Exported} mục đã xuất, {r.Elapsed.TotalSeconds:0} s");
        foreach (var p in Directory.GetFiles(od, "*.pdf", SearchOption.AllDirectories)) Console.WriteLine("  " + Path.GetRelativePath(od, p));
        return 0;
    }
    case "col":   // col <file> <sheet> <cột chữ>: giá trị + định dạng từng ô của 1 cột (dò lệch AutoFit)
    {
        var wb = WorkbookDiff.Open(args[1]); var ws = wb.GetSheet(args[2]);
        int c = new NPOI.SS.Util.CellReference(args[3] + "1").Col;
        for (int r = 0; r <= ws.LastRowNum; r++)
        {
            var cell = ws.GetRow(r)?.GetCell(c);
            if (cell == null || cell.CellType == NPOI.SS.UserModel.CellType.Blank) continue;
            Console.WriteLine($"{r + 1}: {cell} | {cell.CellStyle?.GetDataFormatString()} | an={ws.GetRow(r).ZeroHeight} wrap={cell.CellStyle?.WrapText}");
        }
        return 0;
    }
    default: Console.WriteLine("golden <bộ> [lọc] | plan <file> [tham_so] | diff <bộ> | pa <bộ>"); return 2;
}

// Thử nhanh host trên 1 file golden: chỉ chạy các op loại chỉ định (mặc định PageSetup) + đọc lại PageSetup sau mỗi op.
int Probe(string set, string filter, string kinds)
{
    var dir = Directory.GetDirectories(Path.Combine(tmp, "golden_out", set)).First(d => Path.GetFileName(d).Contains(filter));
    var name = Path.GetFileName(dir);
    var src = Directory.GetFiles(Path.Combine(tmp, "golden_in", set)).First(f => Path.GetFileNameWithoutExtension(f) == name);
    var od = Path.Combine(tmp, "p1_probe"); Directory.CreateDirectory(od);
    var (plan, msg) = new DuToanPlanner().Build(src, TS(Path.Combine(dir, "tham_so.txt"), od));
    if (plan == null) { Console.WriteLine(msg); return 1; }
    var ks = kinds.Split(',');
    var steps = new List<PlanOp>();
    foreach (var op in plan.Steps.Where(o => ks.Contains(o.GetType().Name, StringComparer.OrdinalIgnoreCase)))
    { steps.Add(op); steps.Add(new HostProc { Sheet = op.Sheet, Name = "DumpPS" }); }
    var p2 = plan with { Steps = steps };
    using var host = new ExcelHost();
    var r = host.Print(p2);
    foreach (var w in r.Warnings) Console.WriteLine(w);
    return 0;
}

// Chạy thử 1 file nhiều HM ở chế độ GHÉP 1 PDF (không có golden – chỉ kiểm chạy được) → tmp/p1_out/ghep/<file>/.
int Ghep(string set, string filter)
{
    var dir = Directory.GetDirectories(Path.Combine(tmp, "golden_out", set)).First(d => Path.GetFileName(d).Contains(filter));
    var name = Path.GetFileName(dir);
    var src = Directory.GetFiles(Path.Combine(tmp, "golden_in", set)).First(f => Path.GetFileNameWithoutExtension(f) == name);
    var od = Path.Combine(tmp, "p1_out", "ghep", name); Directory.CreateDirectory(od);
    foreach (var f in Directory.GetFiles(od)) File.Delete(f);
    var s = TS(Path.Combine(dir, "tham_so.txt"), od) with { Ghep = true };
    var (plan, msg) = new DuToanPlanner().Build(src, s);
    Console.WriteLine(msg);
    if (plan == null) return 1;
    File.WriteAllText(Path.Combine(od, "plan.json"), plan.ToJson());
    using var host = new ExcelHost();
    var r = host.Print(plan);
    Console.WriteLine($"in {r.Elapsed.TotalSeconds:0.0}s ok={r.Ok} {r.UserMessage} → {string.Join(" | ", r.Pdfs.Select(Path.GetFileName))}");
    foreach (var w in r.Warnings) Console.WriteLine("  canh bao: " + w);
    return r.Ok ? 0 : 1;
}

// Xem nhanh 1 ô (giá trị, viền, gộp, dòng ẩn) – dò lệch.
int CellInfo(string file, string sheet, string addr)
{
    var wb = WorkbookDiff.Open(file); var ws = wb.GetSheet(sheet);
    var cr = new NPOI.SS.Util.CellReference(addr);
    var row = ws.GetRow(cr.Row); var cell = row?.GetCell(cr.Col);
    var st = cell?.CellStyle;
    Console.WriteLine($"{addr}: v={cell} type={cell?.CellType} rowHidden={row?.ZeroHeight} h={row?.HeightInPoints} " +
        $"T{st?.BorderTop}/B{st?.BorderBottom}/L{st?.BorderLeft}/R{st?.BorderRight} wrap={st?.WrapText} fmt={st?.GetDataFormatString()} colW={ws.GetColumnWidth(cr.Col) / 256.0:0.00} colHidden={ws.IsColumnHidden(cr.Col)}");
    for (int k = 0; k < ws.NumMergedRegions; k++)
        if (ws.GetMergedRegion(k).IsInRange(cr.Row, cr.Col)) Console.WriteLine("  gộp " + ws.GetMergedRegion(k).FormatAsString());
    return 0;
}

// Kiểm nhanh pha ĐỌC (không cần Excel): vùng in planner đặt ↔ vùng in trong bản golden 7.1.
int PaCheck(string set)
{
    var gRoot = Path.Combine(tmp, "golden_out", set);
    var inRoot = Path.Combine(tmp, "golden_in", set);
    int bad = 0;
    foreach (var dir in Directory.GetDirectories(gRoot).OrderBy(d => d))
    {
        var name = Path.GetFileName(dir);
        var src = Directory.GetFiles(inRoot).FirstOrDefault(f => Path.GetFileNameWithoutExtension(f) == name);
        var gold = Directory.GetFiles(dir, "*.golden.*").FirstOrDefault();
        if (src == null || gold == null) continue;
        var (plan, msg) = new DuToanPlanner().Build(src, TS(Path.Combine(dir, "tham_so.txt"), dir));
        if (plan == null) { Console.WriteLine($"{name}: {msg}"); continue; }
        // 1 HM: PageSetup ở Steps chung, so với golden duy nhất; nhiều HM: PageSetup ở Steps từng PDF, so với golden của PDF đó.
        var parts = new List<(string Gold, IEnumerable<PageSetup> Ps)> { (gold, plan.Steps.OfType<PageSetup>()) };
        foreach (var job in plan.Pdfs.Where(j => j.Steps.Count > 0))
        {
            var g1 = Path.Combine(dir, Path.GetFileName(job.Output) + ".golden" + Path.GetExtension(src));
            parts.Add((File.Exists(g1) ? g1 : "", job.Steps.OfType<PageSetup>()));
        }
        foreach (var (gf, pss) in parts)
        {
            if (gf.Length == 0) { Console.WriteLine($"!! {name}: thiếu golden"); bad++; continue; }
            var gw = WorkbookDiff.Open(gf);
            foreach (var ps in pss)
            {
                int si = gw.GetSheetIndex(ps.Sheet);
                var g = si >= 0 ? gw.GetPrintArea(si) ?? "" : "(không có sheet)";
                g = g.Contains('!') ? g[(g.IndexOf('!') + 1)..] : g;
                bool ok = g == ps.PrintArea;
                if (!ok) bad++;
                Console.WriteLine($"{(ok ? "  " : "!!")} {name} | {Path.GetFileName(gf)} | {ps.Sheet}: {ps.PrintArea} / 7.1 {g}");
            }
        }
    }
    Console.WriteLine($"lệch: {bad}");
    return 0;
}

// P3 (T043): in bộ golden bằng LibreHost → tmp/lo8_out/<bộ>/<file>/ (so PDF với 7.1 bằng tests/golden/so_pdf.py).
int Lo(string set, string? filter)
{
    var gRoot = Path.Combine(tmp, "golden_out", set);
    var inRoot = Path.Combine(tmp, "golden_in", set);
    var outRoot = Path.Combine(tmp, "lo8_out", set);
    using var host = new LibreHost();
    var tAll = Stopwatch.StartNew();
    foreach (var dir in Directory.GetDirectories(gRoot).OrderBy(d => d))
    {
        var name = Path.GetFileName(dir);
        if (filter != null && !name.Contains(filter, StringComparison.OrdinalIgnoreCase)) continue;
        var src = Directory.GetFiles(inRoot).FirstOrDefault(f => Path.GetFileNameWithoutExtension(f) == name
            && Path.GetExtension(f).ToLowerInvariant() is ".xls" or ".xlsx" or ".xlsm");
        if (src == null || Directory.GetFiles(dir, "*.pdf").Length == 0) continue;
        var od = Path.Combine(outRoot, name);
        Directory.CreateDirectory(od);
        foreach (var f in Directory.GetFiles(od)) File.Delete(f);
        var (plan, msg) = new DuToanPlanner().Build(src, TS(Path.Combine(dir, "tham_so.txt"), od));
        if (plan == null) { Console.WriteLine($"{name}: KHÔNG LẬP ĐƯỢC PLAN: {msg}"); continue; }
        var r = host.Print(plan);
        var log = new StringBuilder();
        log.AppendLine($"in {r.Elapsed.TotalSeconds:0.0}s ok={r.Ok} {r.UserMessage} → {r.Pdfs.Count} PDF");
        foreach (var w in r.Warnings) log.AppendLine("  canh bao: " + w);
        File.WriteAllText(Path.Combine(od, "lo_log.txt"), log.ToString());
        Console.WriteLine($"{log.ToString().Split('\n')[0].Trim()}  {name}  ({r.Warnings.Count} cảnh báo)");
    }
    Console.WriteLine($"Tổng {tAll.Elapsed.TotalSeconds:0} s");
    return 0;
}

int Golden(string set, string? filter)
{
    var gRoot = Path.Combine(tmp, "golden_out", set);
    var inRoot = Path.Combine(tmp, "golden_in", set);
    var outRoot = Path.Combine(tmp, "p1_out", set);
    using var host = new ExcelHost();
    var rows = new List<string>();
    foreach (var dir in Directory.GetDirectories(gRoot).OrderBy(d => d))
    {
        var name = Path.GetFileName(dir);
        if (filter != null && !name.Contains(filter, StringComparison.OrdinalIgnoreCase)) continue;
        var src = Directory.GetFiles(inRoot).FirstOrDefault(f => Path.GetFileNameWithoutExtension(f) == name);
        var golds = Directory.GetFiles(dir, "*.pdf");
        if (src == null || golds.Length == 0) continue;
        var od = Path.Combine(outRoot, name);
        Directory.CreateDirectory(od);
        foreach (var f in Directory.GetFiles(od)) File.Delete(f);
        var sw = Stopwatch.StartNew();
        var (plan, msg) = new DuToanPlanner().Build(src, TS(Path.Combine(dir, "tham_so.txt"), od));
        if (plan == null) { rows.Add($"{name}\tKHÔNG LẬP ĐƯỢC PLAN: {msg}"); continue; }
        File.WriteAllText(Path.Combine(od, "plan.json"), plan.ToJson());
        var tPlan = sw.Elapsed; sw.Restart();
        var r = host.Print(plan, new PrintOptions(DumpLaidOut: true));
        var log = new StringBuilder();
        log.AppendLine($"plan {tPlan.TotalSeconds:0.0}s, in {r.Elapsed.TotalSeconds:0.0}s, ok={r.Ok} {r.UserMessage}");
        foreach (var w in r.Warnings) log.AppendLine("  canh bao: " + w);
        var gNames = golds.Select(Path.GetFileName).ToHashSet();
        foreach (var pdf in r.Pdfs)
        {
            var pn = Path.GetFileName(pdf);
            if (!gNames.Contains(pn)) { rows.Add($"{name}\t{pn}\tPDF THỪA (7.1 không có)"); continue; }
            var gold = Directory.GetFiles(dir, pn + ".golden.*").First();
            var lay = Directory.GetFiles(od, pn + ".laidout.*").First();
            var idx = File.ReadAllText(Path.Combine(dir, pn + ".sheets.txt")).Trim().Split(',').Select(int.Parse);
            var gw = WorkbookDiff.Open(gold); var lw = WorkbookDiff.Open(lay);
            var sheets = idx.Select(i => gw.GetSheetName(i - 1)).ToList();
            var d = WorkbookDiff.Compare(gw, lw, sheets, ignoreWidthTol: 0.01);
            log.AppendLine($"#### {pn}  {d.Count} khác biệt");
            log.Append(WorkbookDiff.Summary(d));
            rows.Add($"{name}\t{pn}\t{d.Count}\t{string.Join(", ", d.GroupBy(x => x.Kind).OrderByDescending(g => g.Count()).Take(4).Select(g => $"{g.Key} {g.Count()}"))}");
        }
        foreach (var g in gNames.Where(g => !r.Pdfs.Any(p => Path.GetFileName(p) == g))) rows.Add($"{name}\t{g}\tTHIẾU PDF");
        File.WriteAllText(Path.Combine(od, "so_golden.txt"), log.ToString());
        Console.WriteLine(log.ToString().Split('\n')[0] + "  " + name);
    }
    Console.WriteLine("\n==== Bảng tổng (khác biệt bản dàn trang so với 7.1) ====");
    foreach (var r in rows) Console.WriteLine(r);
    File.WriteAllLines(Path.Combine(outRoot, "_tong.txt"), rows);
    return 0;
}

// INAN-T024: xuất theo FILE TỔNG như 7.1 rồi so với golden (tmp/golden_out_tong/<bộ>):
//   quét + lập kế hoạch + in (ExcelHost, lưu bản dàn trang) → tmp/p1_out_tong/<bộ>/PDF/… (cùng cây thư mục 7.1),
//   so từng PDF: bản dàn trang ↔ <pdf>.golden.<ext> (WorkbookDiff, đúng các sheet trong <pdf>.sheets.txt) → _tong.txt.
//   loc: chỉ mục có đường dẫn file chi tiết chứa chuỗi này (gTongFilter) – để lặp nhanh.
int GoldenTong(string setOrDir, string? loc)
{
    var gDir = Directory.Exists(setOrDir) ? Path.GetFullPath(setOrDir) : Path.Combine(tmp, "golden_out_tong", setOrDir);
    var set = Path.GetFileName(gDir.TrimEnd('\\', '/'));
    var ts = File.ReadAllLines(Path.Combine(gDir, "tham_so.txt")).Where(l => l.Contains('='))
        .ToDictionary(l => l[..l.IndexOf('=')], l => l[(l.IndexOf('=') + 1)..]);
    var inDir = Path.Combine(tmp, "golden_in", set);
    var sum = Path.Combine(inDir, Path.GetFileName(ts["sum"]));
    var useLo = Environment.GetEnvironmentVariable("INAN_HOST") == "lo";   // INAN_HOST=lo → in bằng LibreOffice
    var outRoot = Path.Combine(tmp, useLo ? "lo8_out_tong" : "p1_out_tong", set);
    var pdfDir = Path.Combine(outRoot, "PDF");
    if (Directory.Exists(pdfDir)) Directory.Delete(pdfDir, true);
    Directory.CreateDirectory(outRoot);
    var gPdf = Path.Combine(gDir, "PDF");

    var opt = new TongOptions
    {
        SheetName = ts.GetValueOrDefault("sheet", ""), OutFolder = pdfDir, RowSel = ts.GetValueOrDefault("rowSel", ""),
        Filter = loc ?? "",
        // chỉ mở file trong thư mục golden_in của bộ (không đụng ổ mạng / M:)
        CanOpen = p => p.StartsWith(inDir, StringComparison.OrdinalIgnoreCase),
    };
    var s = new TongPrintSettings
    {
        Sel1 = ts.GetValueOrDefault("sel1", "8,1,2,3,5"), SelN = ts.GetValueOrDefault("selN", "6,1,2,3,5"),
        TongCot = ts.GetValueOrDefault("tongCot", "0") == "1",
    };
    var sw = Stopwatch.StartNew();
    TongRunResult res;
    using (IPrintHost host = useLo ? new InAnG8.Hosts.Libre.LibreHost() : new ExcelHost())
        res = TongPrinter.Run(sum, opt, s, host, new PrintOptions(DumpLaidOut: !useLo), new SyncProgress(Console.WriteLine));
    var tRun = sw.Elapsed;
    File.WriteAllText(Path.Combine(outRoot, "xuat.txt"), res.Report);
    File.WriteAllLines(Path.Combine(outRoot, "canh_bao.txt"), res.Warnings);
    // kế hoạch từng file (để dò khi lệch)
    var planDir = Path.Combine(outRoot, "plan"); if (Directory.Exists(planDir)) Directory.Delete(planDir, true); Directory.CreateDirectory(planDir);
    int pi = 0;
    foreach (var w in res.Works.Where(w => w.Plan != null))
        File.WriteAllText(Path.Combine(planDir, $"{++pi:000}_{Path.GetFileNameWithoutExtension(w.File.Path)}.json"), w.Plan!.ToJson());

    // ---- so bản dàn trang ----
    var rows = new List<string>();
    int nOk = 0, nDiff = 0, nBad = 0;
    var made = Directory.GetFiles(pdfDir, "*.pdf", SearchOption.AllDirectories).Select(p => Path.GetRelativePath(pdfDir, p)).ToHashSet(StringComparer.OrdinalIgnoreCase);
    var golds = Directory.GetFiles(gPdf, "*.pdf", SearchOption.AllDirectories).Select(p => Path.GetRelativePath(gPdf, p)).ToList();
    var sbLog = new StringBuilder();
    foreach (var rel in golds.OrderBy(x => x, StringComparer.Ordinal))
    {
        if (!made.Contains(rel))
        {
            if (loc != null) continue;     // chạy có lọc: PDF ngoài phạm vi
            rows.Add($"{rel}\tTHIẾU PDF"); nBad++; continue;
        }
        var gp = Path.Combine(gPdf, rel);
        var gold = Directory.GetFiles(Path.GetDirectoryName(gp)!, Path.GetFileName(gp) + ".golden.*").First();
        var mp = Path.Combine(pdfDir, rel);
        var lay = Directory.GetFiles(Path.GetDirectoryName(mp)!, Path.GetFileName(mp) + ".laidout.*").FirstOrDefault();
        if (lay == null) { rows.Add($"{rel}\tTHIẾU BẢN DÀN TRANG"); nBad++; continue; }
        var gw = WorkbookDiff.Open(gold); var lw = WorkbookDiff.Open(lay);
        var sheets = File.ReadAllText(gp + ".sheets.txt").Trim().Split(',').Select(i => gw.GetSheetName(int.Parse(i) - 1)).ToList();
        var d = WorkbookDiff.Compare(gw, lw, sheets, ignoreWidthTol: 0.01);
        sbLog.AppendLine($"#### {rel}  [{string.Join(", ", sheets)}]  {d.Count} khác biệt");
        sbLog.Append(WorkbookDiff.Summary(d));
        if (d.Count == 0) nOk++; else nDiff++;
        rows.Add($"{rel}\t{d.Count}\t{string.Join(", ", d.GroupBy(x => x.Kind).OrderByDescending(g => g.Count()).Take(4).Select(g => $"{g.Key} {g.Count()}"))}");
    }
    foreach (var rel in made.Where(m => !golds.Contains(m, StringComparer.OrdinalIgnoreCase)).OrderBy(x => x, StringComparer.Ordinal))
    { rows.Add($"{rel}\tPDF THỪA (7.1 không có)"); nBad++; }
    File.WriteAllText(Path.Combine(outRoot, "so_golden.txt"), sbLog.ToString());

    // ---- so báo cáo (bỏ dòng giờ chạy) ----
    var gRep = File.ReadAllText(Path.Combine(gDir, "xuat.txt"));
    gRep = gRep[(gRep.IndexOf('\t') + 1)..];
    var gl = gRep.Replace("\r\n", "\n").Split('\n').Skip(1).Select(l => l.Replace(gPdf + "\\", pdfDir + "\\")).ToList();
    var ml = res.Report.Replace("\r\n", "\n").Split('\n').Skip(1).ToList();
    var repDiff = new List<string>();
    for (int i = 0; i < Math.Max(gl.Count, ml.Count); i++)
    {
        var a = i < gl.Count ? gl[i] : "(hết)"; var b = i < ml.Count ? ml[i] : "(hết)";
        if (a != b) repDiff.Add($"  dòng {i + 2}:\n    7.1: {a}\n    8  : {b}");
    }

    var head = new List<string>
    {
        $"golden-tong {set}{(loc != null ? " lọc '" + loc + "'" : "")}: {tRun.TotalSeconds:0} s (7.1 ~925 s cả bộ), {res.Exported} mục đã xuất, " +
        $"{made.Count} PDF; so golden: {nOk} khớp 0 lệch, {nDiff} có lệch, {nBad} thiếu/thừa; báo cáo lệch {repDiff.Count} dòng" +
        (loc != null ? " (có lọc → báo cáo khác 7.1 là đương nhiên)" : ""),
        $"### {res.HashLog.Count} dòng nhật ký ###, {res.Warnings.Count} cảnh báo host (canh_bao.txt)",
    };
    File.WriteAllLines(Path.Combine(outRoot, "_tong.txt"), head.Concat(rows).Concat(loc == null ? repDiff : new List<string>()));
    Console.WriteLine("\n==== Bảng tổng (khác biệt bản dàn trang so với 7.1) ====");
    foreach (var r in rows.Where(r => !r.Contains("\t0\t") || r.Contains("THIẾU") || r.Contains("THỪA"))) Console.WriteLine(r);
    foreach (var h in head) Console.WriteLine(h);
    if (loc == null) foreach (var x in repDiff.Take(20)) Console.WriteLine(x);
    Console.WriteLine("BAO_CAO: " + res.ReportFile);
    return 0;
}

int Diff7(string set)
{
    var gRoot = Path.Combine(tmp, "golden_out", set);
    var inRoot = Path.Combine(tmp, "golden_in", set);
    foreach (var gold in Directory.GetFiles(gRoot, "*.golden.*", SearchOption.AllDirectories))
    {
        var pdf = gold[..gold.IndexOf(".golden.")];
        var name = Path.GetFileName(Path.GetDirectoryName(gold)!);
        var src = Directory.GetFiles(inRoot).First(f => Path.GetFileNameWithoutExtension(f) == name);
        var gw = WorkbookDiff.Open(gold); var sw = WorkbookDiff.Open(src);
        var sheets = File.ReadAllText(pdf + ".sheets.txt").Trim().Split(',').Select(i => gw.GetSheetName(int.Parse(i) - 1)).ToList();
        Console.WriteLine($"#### {Path.GetFileName(pdf)}");
        Console.Write(WorkbookDiff.Summary(WorkbookDiff.Compare(sw, gw, sheets)));
    }
    return 0;
}

// luu-excel: in 1 file với tên dự án / công trình mới + bật «Lưu file Excel đã sửa khi in»; kiểm file gốc không đổi, file Excel lưu ra có tên mới + đủ sheet
static int LuuExcel(string src, string outDir, string hostName)
{
    src = Path.GetFullPath(src); outDir = Path.GetFullPath(outDir);
    Directory.CreateDirectory(outDir);
    string Hash(string f) { using var sh = System.Security.Cryptography.SHA256.Create(); using var fs = File.OpenRead(f); return Convert.ToHexString(sh.ComputeHash(fs)); }
    var h0 = Hash(src); var t0 = File.GetLastWriteTimeUtc(src);
    const string duAn = "DỰ ÁN THỬ LƯU EXCEL", congTrinh = "CÔNG TRÌNH THỬ LƯU EXCEL";
    var s = new PlanSettings { OutFolder = outDir, TenDuAn = duAn, TenCongTrinh = congTrinh };
    var (plan, msg) = new DuToanPlanner().Build(src, s);
    if (plan == null) { Console.WriteLine("KHÔNG LẬP ĐƯỢC KẾ HOẠCH: " + msg); return 1; }
    using IPrintHost host = hostName == "lo" ? new LibreHost() : new ExcelHost();
    var r = host.Print(plan, new PrintOptions(SaveXls: true));
    Console.WriteLine($"{host.Name}: ok={r.Ok} pdf={r.Pdfs.Count} excel={r.Xls?.Count ?? 0} {r.Elapsed.TotalSeconds:0.0}s {r.UserMessage}");
    foreach (var w in r.Warnings.Where(w => w.Contains("Excel"))) Console.WriteLine("  ! " + w);
    int bad = 0;
    bool same = Hash(src) == h0 && File.GetLastWriteTimeUtc(src) == t0;
    Console.WriteLine("File gốc không đổi: " + (same ? "ĐÚNG" : "SAI")); if (!same) bad++;
    using (var fs0 = new FileStream(src, FileMode.Open, FileAccess.Read, FileShare.ReadWrite))
    {
        var wb0 = NPOI.SS.UserModel.WorkbookFactory.Create(fs0);
        int n0 = wb0.NumberOfSheets;
        foreach (var x in r.Xls ?? Array.Empty<string>())
        {
            using var fs = new FileStream(x, FileMode.Open, FileAccess.Read, FileShare.ReadWrite);
            var wb = NPOI.SS.UserModel.WorkbookFactory.Create(fs);
            int hit = 0;
            for (int i = 0; i < wb.NumberOfSheets; i++)
                foreach (NPOI.SS.UserModel.IRow row in wb.GetSheetAt(i))
                    foreach (var c in row)
                        if (c.CellType == NPOI.SS.UserModel.CellType.String && (c.StringCellValue.Contains(duAn) || c.StringCellValue.Contains(congTrinh))) hit++;
            bool ok = hit > 0 && wb.NumberOfSheets >= n0 - 1 && !string.Equals(x, src, StringComparison.OrdinalIgnoreCase);
            if (!ok) bad++;
            Console.WriteLine($"  {(ok ? "ĐẠT" : "SAI")}  {Path.GetFileName(x)}  {new FileInfo(x).Length / 1024} KB  sheet {wb.NumberOfSheets}/{n0}  ô có tên mới {hit}");
        }
    }
    if ((r.Xls?.Count ?? 0) != r.Pdfs.Count) { bad++; Console.WriteLine("SAI: số file Excel khác số PDF"); }
    Console.WriteLine(bad == 0 ? "KẾT QUẢ: ĐẠT" : "KẾT QUẢ: " + bad + " lỗi");
    return bad == 0 ? 0 : 1;
}

/// <summary>INAN-F23: in 1 file 4 lượt (gốc, ẩn dự án, ẩn công trình, ẩn cả hai) vào 4 thư mục con – so chữ PDF bằng tools\so_an_ten.py.</summary>
static int AnTen(string src, string outDir, string hostName)
{
    src = Path.GetFullPath(src); outDir = Path.GetFullPath(outDir);
    int bad = 0;
    foreach (var (sub, da, ct) in new[] { ("goc", false, false), ("an_da", true, false), ("an_ct", false, true), ("an_ca2", true, true) })
    {
        var od = Path.Combine(outDir, sub); Directory.CreateDirectory(od);
        var s = new PlanSettings { OutFolder = od, AnDuAn = da, AnCongTrinh = ct };
        var (plan, msg) = new DuToanPlanner().Build(src, s);
        if (plan == null) { Console.WriteLine("KHÔNG LẬP ĐƯỢC KẾ HOẠCH: " + msg); return 1; }
        int nOps = plan.Steps.Concat(plan.Pdfs.SelectMany(j => j.Steps)).OfType<SetRowsHidden>().Count(o => o.From == "TongHideNamesWs");
        using IPrintHost host = hostName == "lo" ? new LibreHost() : new ExcelHost();
        var r = host.Print(plan, new PrintOptions());
        if (!r.Ok) bad++;
        Console.WriteLine($"{sub}: {host.Name} ok={r.Ok} pdf={r.Pdfs.Count} thao tác ẩn tên={nOps} {r.Elapsed.TotalSeconds:0.0}s {r.UserMessage}");
    }
    return bad == 0 ? 0 : 1;
}

static string FindRoot()
{
    var d = new DirectoryInfo(AppContext.BaseDirectory);
    while (d != null && !File.Exists(Path.Combine(d.FullName, "InAnG8.slnx"))) d = d.Parent;
    return d?.FullName ?? throw new DirectoryNotFoundException("InAnG8.slnx");
}

// T016 (SC-004): in lặp n lần, mỗi lần 1 phiên ExcelHost mới; mode "thuong" = in xong đóng, "huy" = hủy sau 3 s.
// Sau mỗi lần đếm EXCEL.EXE có dòng lệnh /automation (Excel do phần mềm tạo) – phải về 0.
int Ngam(string file, int n, string mode)
{
    var (plan, msg) = new DuToanPlanner().Build(file, new PlanSettings { OutFolder = Path.Combine(tmp, "ngam") });
    if (plan == null) { Console.WriteLine(msg); return 1; }
    int sot = 0;
    for (int i = 1; i <= n; i++)
    {
        var sw = Stopwatch.StartNew();
        using var cts = new CancellationTokenSource();
        if (mode == "huy") cts.CancelAfter(3000);
        HostResult r;
        using (var h = new ExcelHost()) r = h.Print(plan, null, cts.Token);
        Thread.Sleep(1500);
        int con = AutomationExcel();
        if (con > 0) sot++;
        Console.WriteLine($"{i,2}: {mode} ok={r.Ok} {r.UserMessage} {sw.Elapsed.TotalSeconds:0.0}s  Excel tự động còn lại = {con}");
    }
    Console.WriteLine($"==> {n} lần, sót Excel {sot} lần");
    return sot == 0 ? 0 : 3;
}

// ngam-lo <file> <n> [thuong|huy|giet]: in n lần qua LibreOffice, đếm soffice hồ sơ InAnG8 còn sót.
// giet: chạy CLI con in 1 file rồi giết cứng tiến trình con giữa chừng (Job Object phải kéo soffice theo).
int NgamLo(string file, int n, string mode)
{
    var (plan, msg) = new DuToanPlanner().Build(file, new PlanSettings { OutFolder = Path.Combine(tmp, "ngam_lo") });
    if (plan == null) { Console.WriteLine(msg); return 1; }
    int sot = 0;
    for (int i = 1; i <= n; i++)
    {
        var sw = Stopwatch.StartNew();
        string kq;
        if (mode == "giet")
        {
            var exe = Environment.ProcessPath!;
            var psi = new ProcessStartInfo(exe) { UseShellExecute = false, RedirectStandardOutput = true };
            if (exe.EndsWith("dotnet.exe", StringComparison.OrdinalIgnoreCase)) psi.ArgumentList.Add(typeof(Program).Assembly.Location);
            foreach (var a in new[] { "ngam-lo", file, "1", "thuong" }) psi.ArgumentList.Add(a);
            using var p = Process.Start(psi)!;
            // chờ tới khi soffice của con đã chạy, để thêm 1,5 s cho nó đang in dở rồi mới giết cứng
            var han = DateTime.Now.AddSeconds(30);
            while (SofficeInAn() == 0 && DateTime.Now < han && !p.HasExited) Thread.Sleep(200);
            Thread.Sleep(1500);
            int truoc = SofficeInAn();
            var t = sw.Elapsed.TotalSeconds;
            if (!p.HasExited) p.Kill(true);
            p.WaitForExit();
            kq = $"giết con lúc {t:0.0} s (lúc đó soffice = {truoc})";
        }
        else
        {
            using var cts = new CancellationTokenSource();
            if (mode == "huy") cts.CancelAfter(3000);
            HostResult r;
            using (var h = new InAnG8.Hosts.Libre.LibreHost()) r = h.Print(plan, null, cts.Token);
            kq = $"ok={r.Ok} {r.UserMessage}";
        }
        Thread.Sleep(1500);
        int con = SofficeInAn();
        if (con > 0) sot++;
        Console.WriteLine($"{i,2}: {mode} {kq} {sw.Elapsed.TotalSeconds:0.0}s  soffice còn lại = {con}");
    }
    Console.WriteLine($"==> {n} lần, sót soffice {sot} lần");
    return sot == 0 ? 0 : 3;
}

static int SofficeInAn()
{
    using var q = new System.Management.ManagementObjectSearcher("SELECT CommandLine FROM Win32_Process WHERE Name='soffice.bin' OR Name='soffice.exe'");
    return q.Get().Cast<System.Management.ManagementObject>().Count(o => ((string?)o["CommandLine"] ?? "").Contains("InAnG8", StringComparison.OrdinalIgnoreCase));
}

// tham_so.txt của bộ golden + khổ giấy theo biến môi trường INAN_PAPER (A4 mặc định / A3)
static PlanSettings TS(string path, string outFolder)
{
    var s = PlanSettings.FromThamSo(path, outFolder) with { Paper = Environment.GetEnvironmentVariable("INAN_PAPER") ?? "A4" };
    // tên trên bản in (FR-027) nếu bộ golden sinh kèm tên: ten_duan=, ten_congtrinh=, hm_rename=1=TEN|2=TEN
    var d = File.ReadAllLines(path).Where(l => l.Contains('=')).GroupBy(l => l[..l.IndexOf('=')]).ToDictionary(g => g.Key, g => g.First()[(g.Key.Length + 1)..]);
    var hm = new List<string>();
    foreach (var part in d.GetValueOrDefault("hm_rename", "").Split('|', StringSplitOptions.RemoveEmptyEntries))
    {
        int q = part.IndexOf('='); if (q < 1 || !int.TryParse(part[..q], out var k) || k < 1) continue;
        while (hm.Count < k) hm.Add("");
        hm[k - 1] = part[(q + 1)..].Trim();
    }
    return s with { TenDuAn = d.GetValueOrDefault("ten_duan", ""), TenCongTrinh = d.GetValueOrDefault("ten_congtrinh", ""), HmRename = hm };
}

static int AutomationExcel()
{
    using var q = new System.Management.ManagementObjectSearcher("SELECT CommandLine FROM Win32_Process WHERE Name='EXCEL.EXE'");
    return q.Get().Cast<System.Management.ManagementObject>().Count(o => ((string?)o["CommandLine"] ?? "").Contains("/automation", StringComparison.OrdinalIgnoreCase));
}

/// <summary>IProgress gọi ngay trên luồng đang chạy (Progress&lt;T&gt; đẩy sang thread pool → in lộn thứ tự).</summary>
sealed class SyncProgress(Action<string> f) : IProgress<TongProgress>
{
    public void Report(TongProgress p) => f($"{DateTime.Now:HH:mm:ss} {p.Message}");
}
