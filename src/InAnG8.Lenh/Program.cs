// inang8 – in dự toán G8 bằng dòng lệnh (INAN-F33). Cùng bộ in với app; không mở cửa sổ, không sửa file gốc.
using System.Text;
using System.Text.Encodings.Web;
using System.Text.Json;
using InAnG8.Core.Check;
using InAnG8.Core.Detect;
using InAnG8.Core.Hosts;
using InAnG8.Core.Plan;
using InAnG8.Core.Tong;
using InAnG8.Hosts.Libre;
#if WINDOWS
using InAnG8.Hosts.Excel;
#endif

Console.OutputEncoding = new UTF8Encoding(false);
return Lenh.Chay(args);

sealed class LoiThamSo(string s) : Exception(s);

static class Lenh
{
    const string HuongDan = """
        inang8 – in dự toán G8 ra PDF bằng dòng lệnh (không mở cửa sổ, không sửa file gốc)

          inang8 may                                  máy in nền có trên máy (Excel / LibreOffice)
          inang8 xem      <file | thư mục>...         loại file, hạng mục, sheet có, cột phân khai, chỗ cần xem trước khi in
          inang8 in       <file | thư mục>... --ra <thư mục>     in file dự toán
          inang8 xem-tong <file tổng> [--bang <sheet>]           các mục của file tổng và file nguồn
          inang8 in-tong  <file tổng> --ra <thư mục> [--bang <sheet>] [--muc 1,3-5]   in theo file tổng
          inang8 soat-pdf <file pdf>...               tìm ô còn bị cắt chữ trong PDF
          inang8 cai-skill                            chép hướng dẫn cho Claude Code vào thư mục skill của người dùng này

        Tùy chọn khi in:
          --may excel|lo          máy in nền (mặc định: Excel nếu có, không thì LibreOffice)
          --sheet <mã,...>        TB,THKP,GTH,DGCT,CT,GT,THVT,THXD  (THVT, THXD chỉ file 1 hạng mục)
                                  mặc định như app: THKP,GTH,DGCT,CT,GT (in-tong không có CT);
                                  TB chỉ hạng mục lắp đặt / thiết bị; file nhiều hạng mục: GT in 1 lần ở hạng mục cuối
          --hm 1,3                chỉ in các hạng mục này của file nhiều hạng mục (chỉ lệnh in)
          --kho A4|A3             khổ giấy (mặc định A4)
          --khong-phan-khai       không in các cột khối lượng phân khai (mặc định: file nào có thì in)
          --an-ma-hieu            không in cột «Mã hiệu công tác» ở sheet Công trình
          --tong-cot              Giá tổng hợp in cột Tổng cộng
          --ghep                  file nhiều hạng mục: gộp 1 PDF (mặc định mỗi hạng mục 1 PDF; chỉ lệnh in)
          --du-an "..."  --cong-trinh "..."    đổi tên trên bản in
          --an-du-an  --an-cong-trinh          ẩn dòng tên
          --luu-excel             lưu kèm file Excel đúng như lúc in
          --ghi-de                cho phép ghi đè PDF đã có
          --mo-ngoai-thu-muc      (tổng) cho mở cả file liên kết nằm ngoài thư mục của file tổng
        Mọi lệnh: --json  kết quả dạng JSON ở stdout (tiến độ ở stderr).
        Mã thoát: 0 xong; 1 có file lỗi / không in được; 2 sai tham số.
        """;

    static readonly HashSet<string> CoGiaTri = new() { "ra", "may", "sheet", "kho", "du-an", "cong-trinh", "bang", "muc", "hm" };
    static readonly HashSet<string> Co = new() { "json", "khong-phan-khai", "an-ma-hieu", "tong-cot", "ghep", "an-du-an", "an-cong-trinh", "luu-excel", "ghi-de", "mo-ngoai-thu-muc" };
    static readonly string[] Ma1 = { "THKP", "GTH", "DGCT", "CT", "GT", "THVT", "THXD", "TB" };   // mã 1..8 của file 1 HM
    static readonly string[] MaN = { "THKP", "GTH", "DGCT", "CT", "GT", "TB" };                     // mã 1..6 của file nhiều HM
    static readonly JsonSerializerOptions J = new() { WriteIndented = true, Encoder = JavaScriptEncoder.UnsafeRelaxedJsonEscaping };

    static readonly Dictionary<string, string> O = new();
    static readonly List<string> Vao = new();
    static bool C(string k) => O.ContainsKey(k);
    static string G(string k, string d = "") => O.GetValueOrDefault(k, d);

    public static int Chay(string[] args)
    {
        try
        {
            if (args.Length == 0 || args[0] is "-h" or "--help" or "help" or "/?") { Console.WriteLine(HuongDan); return args.Length == 0 ? 2 : 0; }
            for (int i = 1; i < args.Length; i++)
            {
                if (!args[i].StartsWith("--")) { Vao.Add(args[i]); continue; }
                var k = args[i][2..];
                if (Co.Contains(k)) O[k] = "1";
                else if (!CoGiaTri.Contains(k)) throw new LoiThamSo("Không có tùy chọn --" + k);
                else if (++i >= args.Length || args[i].StartsWith("--")) throw new LoiThamSo("Thiếu giá trị sau --" + k);
                else O[k] = args[i];
            }
            return args[0] switch
            {
                "may" => May(), "xem" => Xem(), "in" => In(), "xem-tong" => XemTong(), "in-tong" => InTong(),
                "soat-pdf" => SoatPdf(), "cai-skill" => CaiSkill(),
                _ => throw new LoiThamSo("Không có lệnh «" + args[0] + "»"),
            };
        }
        catch (LoiThamSo e) { return Loi(e.Message + "  (xem: inang8 --help)", 2); }
        catch (Exception e) { return Loi(e.Message, 1); }
    }

    static int Loi(string s, int ma)
    {
        if (C("json")) Console.WriteLine(JsonSerializer.Serialize(new { ok = false, loi = s }, J));
        Console.Error.WriteLine("LỖI: " + s);
        return ma;
    }

    static void Ra(object json, Action chu) { if (C("json")) Console.WriteLine(JsonSerializer.Serialize(json, J)); else chu(); }
    static void TienDo(string s) => Console.Error.WriteLine(s);

    // ---------------- máy in ----------------
    static int May()
    {
        var l = HostDetector.Detect();
        var v = typeof(Lenh).Assembly.GetName().Version?.ToString();
        Ra(new { ok = l.Any(x => x.Available), phien_ban = v, may = l.Select(x => new { ten = x.Kind.ToString(), co = x.Available, ghi_chu = x.Note }) },
            () => { Console.WriteLine("inang8 " + v); foreach (var x in l) Console.WriteLine($"  {(x.Available ? "có   " : "không")} {x.Note}"); });
        return l.Any(x => x.Available) ? 0 : 1;
    }

    static IPrintHost MoMay()
    {
        var may = G("may").ToLowerInvariant();
        if (may is not ("" or "excel" or "lo" or "libreoffice")) throw new LoiThamSo("--may chỉ nhận excel hoặc lo");
        bool ex = HostDetector.DetectExcel().Available, lo = HostDetector.DetectLibre().Available;
        if (may == "excel" && !ex) throw new LoiThamSo("Máy này không có Microsoft Excel; thử --may lo");
        if (may.StartsWith('l') && !lo) throw new LoiThamSo("Máy này không có LibreOffice; thử --may excel");
        if (!ex && !lo) throw new InvalidOperationException("Máy này chưa có Excel hoặc LibreOffice để in.");
#if WINDOWS
        if (may == "excel" || (may == "" && ex)) return new ExcelHost();
#endif
        return new LibreHost();
    }

    // ---------------- tham số chung ----------------
    static string ThuMucRa()
    {
        if (G("ra").Trim().Length == 0) throw new LoiThamSo("Thiếu --ra <thư mục lưu PDF>");
        return Path.GetFullPath(G("ra").Trim());
    }

    static string Kho() => G("kho", "A4").ToUpperInvariant() is "A4" or "A3" ? G("kho", "A4").ToUpperInvariant() : throw new LoiThamSo("--kho chỉ nhận A4 hoặc A3");

    /// <summary>Danh sách mã sheet người dùng chọn (null = mặc định).</summary>
    static List<string>? Sheet()
    {
        if (!C("sheet")) return null;
        var l = G("sheet").ToUpperInvariant().Replace("Đ", "D").Split(new[] { ',', ';', ' ' }, StringSplitOptions.RemoveEmptyEntries).Distinct().ToList();
        if (l.FirstOrDefault(x => !Ma1.Contains(x)) is { } sai) throw new LoiThamSo($"--sheet không có mã «{sai}» (dùng {string.Join(",", Ma1)})");
        return l.Count > 0 ? l : throw new LoiThamSo("--sheet trống");
    }

    static string MaSo(IEnumerable<string> l, string[] bang) => string.Join(",", l.Where(bang.Contains).Select(x => Array.IndexOf(bang, x) + 1));

    static IEnumerable<(string File, string Con)> LietKe()
    {
        if (Vao.Count == 0) throw new LoiThamSo("Thiếu file hoặc thư mục");
        foreach (var a in Vao)
        {
            var p = Path.GetFullPath(a);
            if (File.Exists(p)) yield return (p, "");
            else if (Directory.Exists(p))
                foreach (var f in Directory.EnumerateFiles(p, "*.xls*", SearchOption.AllDirectories).Where(f => !Path.GetFileName(f).StartsWith("~$")).OrderBy(f => f, StringComparer.CurrentCultureIgnoreCase))
                    yield return (f, Path.GetRelativePath(p, Path.GetDirectoryName(f)!) is "." ? "" : Path.GetRelativePath(p, Path.GetDirectoryName(f)!));
            else throw new LoiThamSo("Không thấy: " + p);
        }
    }

    static string FileTong()
    {
        if (Vao.Count != 1) throw new LoiThamSo("Cần đúng 1 file tổng");
        var p = Path.GetFullPath(Vao[0]);
        return File.Exists(p) ? p : throw new LoiThamSo("Không thấy: " + p);
    }

    static CancellationToken Huy()
    {
        var c = new CancellationTokenSource();
        Console.CancelKeyPress += (_, e) => { e.Cancel = true; c.Cancel(); };
        return c.Token;
    }

    static List<string> CanhBao(IEnumerable<string> w) => w.Where(x => !x.TrimStart().StartsWith("chậm ")).ToList();

    // ---------------- xem ----------------
    static int Xem()
    {
        var kq = new List<object>(); int loi = 0;
        foreach (var (f, _) in LietKe())
        {
            string ten = Path.GetFileName(f);
            DtWorkbook wb; DetectResult d;
            try { wb = DtWorkbook.Open(f); d = DuToanDetector.Detect(wb); }
            catch (Exception e) { loi++; kq.Add(new { file = f, loai = "loi", loi = e.Message }); if (!C("json")) Console.WriteLine($"{ten}: LỖI mở file – {e.Message}"); continue; }
            var sheet = d.Kind == 0 ? new List<string>() : (d.Kind == 2 ? MaN.Where((_, i) => d.Ex2[i]) : Ma1.Where((_, i) => d.Ex1[i])).ToList();
            var soat = new List<string>();
            if (d.Kind > 0) try { soat = Preflight.Run(wb, d).Select(x => (x.Sheet.Length > 0 ? x.Sheet + ": " : "") + x.Text).ToList(); } catch (Exception e) { soat.Add("Không soát được: " + e.Message); }
            var loai = d.Kind switch { 1 => "1 hạng mục", 2 => d.HangMuc.Count + " hạng mục", _ => "không phải file dự toán" };
            kq.Add(new { file = f, la_du_toan = d.Kind > 0, loai, hang_muc = d.HangMuc, du_an = d.DuAn, cong_trinh = d.CongTrinh, sheet, cot_phan_khai = d.CotThem, can_xem = soat });
            if (C("json")) continue;
            Console.WriteLine($"{ten}: {loai}");
            if (d.Kind == 0) continue;
            foreach (var (h, i) in d.HangMuc.Select((h, i) => (h, i))) Console.WriteLine($"   HM{i + 1}: {h}");
            Console.WriteLine("   Sheet: " + string.Join(",", sheet) + (d.CotThem.Count > 0 ? "   Cột phân khai: " + string.Join(" | ", d.CotThem) : ""));
            foreach (var x in soat) Console.WriteLine("   ! " + x);
        }
        if (C("json")) Console.WriteLine(JsonSerializer.Serialize(new { ok = loi == 0, file = kq }, J));
        return loi == 0 ? 0 : 1;
    }

    // ---------------- in file ----------------
    static int In()
    {
        var ra = ThuMucRa(); var kho = Kho(); var chon = Sheet(); var ds = LietKe().ToList(); var hm = DaySo("hm"); var ct = Huy();
        if (ds.Count == 0) throw new LoiThamSo("Thư mục không có file Excel nào");
        var kq = new List<object>(); int ok = 0, loi = 0, bo = 0; var daRa = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
        void Ghi(string f, string trangThai, string? tb, IEnumerable<string>? pdf = null, IEnumerable<string>? cb = null, IEnumerable<string>? xls = null)
        {
            var c = (cb ?? Array.Empty<string>()).ToList(); var p = (pdf ?? Array.Empty<string>()).ToList();
            kq.Add(new { file = f, trang_thai = trangThai, thong_bao = tb, pdf = p, con_chu_bi_cat = c.Any(x => x.StartsWith(HostLog.ClipPrefix)), canh_bao = c, excel = xls ?? Array.Empty<string>() });
            if (C("json")) return;
            Console.WriteLine($"{trangThai.ToUpperInvariant(),-6} {Path.GetFileName(f)}{(string.IsNullOrEmpty(tb) ? "" : " – " + tb)}");
            foreach (var x in p) Console.WriteLine("       " + x);
            foreach (var x in c) Console.WriteLine("     ! " + x);
        }
        using var may = MoMay();
        for (int i = 0; i < ds.Count; i++)
        {
            var (f, con) = ds[i];
            if (ct.IsCancellationRequested) { loi++; Ghi(f, "loi", "Đã hủy."); continue; }
            TienDo($"[{i + 1}/{ds.Count}] {Path.GetFileName(f)}");
            try
            {
                var d = DuToanDetector.Detect(f);
                if (d.Kind == 0)
                {   // quét thư mục thì bỏ qua file khác; chỉ đích danh mà không phải dự toán là lỗi
                    bool dich = Vao.Any(a => string.Equals(Path.GetFullPath(a), f, StringComparison.OrdinalIgnoreCase));
                    if (dich || d.Error != null) loi++; else bo++;
                    Ghi(f, dich || d.Error != null ? "loi" : "bo qua", d.Error != null ? "Không mở được file" : "Không phải file dự toán G8 (file tổng thì dùng in-tong)");
                    continue;
                }
                if (hm != null && (d.Kind != 2 || hm.Max() > d.HangMuc.Count)) { loi++; Ghi(f, "loi", d.Kind != 2 ? "File 1 hạng mục, không dùng --hm" : $"File chỉ có {d.HangMuc.Count} hạng mục"); continue; }
                var bang = d.Kind == 2 ? MaN : Ma1; var co = d.Kind == 2 ? d.Ex2 : d.Ex1;
                var muon = chon ?? new List<string> { "TB", "THKP", "GTH", "DGCT", "CT", "GT" };
                if (chon == null && d.Kind == 1 && !DtWorkbook.HmIsTB(d.HangMuc.FirstOrDefault(x => x.Length > 0) ?? Path.GetFileNameWithoutExtension(f))) muon.Remove("TB");
                var lay = muon.Where(x => Array.IndexOf(bang, x) is >= 0 and var k && co[k]).ToList();
                var thieu = chon == null ? new List<string>() : muon.Except(lay).ToList();
                if (lay.Count == 0) { loi++; Ghi(f, "loi", "File không có sheet nào trong số đã chọn: " + string.Join(",", muon)); continue; }
                // sheet từng hạng mục, mặc định như app: GT chỉ ở hạng mục cuối, TB chỉ ở hạng mục lắp đặt / thiết bị
                var rieng = d.Kind != 2 ? "" : string.Join(";", d.HangMuc.Select((ten, h) =>
                {
                    if (hm != null && !hm.Contains(h + 1)) return "0";
                    int cuoi = hm?.Max() ?? d.HangMuc.Count;
                    var l = chon != null ? lay : lay.Where(x => (x != "GT" || h + 1 == cuoi) && (x != "TB" || DtWorkbook.HmIsTB(ten))).ToList();
                    return l.Count == 0 ? "0" : MaSo(l, MaN);
                }));
                Directory.CreateDirectory(Path.Combine(ra, con));   // phải có trước khi lập kế hoạch: thư mục chưa có thì lõi 7.1 lưu cạnh file gốc
                var (plan, msg) = new DuToanPlanner().Build(f, new PlanSettings
                {
                    Sel1 = d.Kind == 1 ? MaSo(lay, Ma1) : "1", SelN = d.Kind == 2 ? MaSo(lay, MaN) : "1", CustN = rieng,
                    OutFolder = Path.Combine(ra, con), Paper = kho, Ghep = C("ghep"), TongCot = C("tong-cot"), TieuDeKL = true, AnSoHM = true,
                    CotThemCT = !C("khong-phan-khai"), AnMaHieuCT = C("an-ma-hieu"),
                    TenDuAn = G("du-an").Trim(), TenCongTrinh = G("cong-trinh").Trim(), AnDuAn = C("an-du-an"), AnCongTrinh = C("an-cong-trinh"),
                });
                if (plan == null) { loi++; Ghi(f, "loi", msg); continue; }
                if (plan.Pdfs.Any(p => !Path.GetFullPath(p.Output).StartsWith(ra.TrimEnd(Path.DirectorySeparatorChar) + Path.DirectorySeparatorChar, StringComparison.OrdinalIgnoreCase)))
                    throw new InvalidOperationException("PDF không nằm trong thư mục lưu đã chọn – không in.");
                var trung = plan.Pdfs.Select(p => Path.GetFullPath(p.Output)).ToList();
                if (trung.FirstOrDefault(daRa.Contains) is { } t1) { loi++; Ghi(f, "loi", "Trùng tên PDF với file in trước trong lần này: " + t1); continue; }
                if (!C("ghi-de") && trung.FirstOrDefault(File.Exists) is { } t2) { loi++; Ghi(f, "loi", "Đã có PDF: " + t2 + " (thêm --ghi-de để ghi đè)"); continue; }
                var r = may.Print(plan, new PrintOptions(SaveXls: C("luu-excel")), ct);
                var cb = CanhBao(r.Warnings); if (thieu.Count > 0) cb.Insert(0, "File không có sheet: " + string.Join(",", thieu));
                if (r.Ok) { ok++; foreach (var p in trung) daRa.Add(p); } else loi++;
                Ghi(f, r.Ok ? "xong" : "loi", r.UserMessage, r.Pdfs, cb, r.Xls);
            }
            catch (Exception e) { loi++; Ghi(f, "loi", e.Message); }
        }
        Ra(new { ok = loi == 0 && ok > 0, may = may.Name, xong = ok, loi, bo_qua = bo, file = kq }, () => Console.WriteLine($"Xong {ok} file, lỗi {loi}, bỏ qua {bo} ({may.Name})."));
        return loi == 0 && ok > 0 ? 0 : 1;
    }

    // ---------------- file tổng ----------------
    static Func<string, bool> DuocMo(string sum)
    {
        var dir = Path.GetDirectoryName(sum)!.TrimEnd(Path.DirectorySeparatorChar) + Path.DirectorySeparatorChar;
        return p => C("mo-ngoai-thu-muc") || Path.GetFullPath(p).StartsWith(dir, StringComparison.OrdinalIgnoreCase);
    }

    static TongScanResult Quet(string sum, string ra, out TongBookCache cache)
    {
        var mo = DuocMo(sum); cache = new TongBookCache(mo);
        if (C("bang") && cache.Get(sum) is { } b && !b.Sheets.Any(x => x.SheetName == G("bang")))
            throw new LoiThamSo($"File tổng không có sheet «{G("bang")}». Có: {string.Join(" | ", b.Sheets.Select(x => x.SheetName))}");
        var r = TongScanner.Scan(sum, new TongOptions { SheetName = G("bang"), OutFolder = ra, CanOpen = mo }, cache);
        if (r.Error != null) throw new InvalidOperationException(r.Error);
        return r;
    }

    static int XemTong()
    {
        var sum = FileTong(); var r = Quet(sum, Path.Combine(Path.GetTempPath(), "InAnG8", "xem_tong"), out var cache); var mo = DuocMo(sum);
        TongFilePlanner.PlanAll(r, cache);
        var muc = r.Items.Select(it => new
        {
            muc = it.Seq, nhan = it.Nhan, ten = it.Ten, gia_tri = it.GiaTri,
            nguon = r.Jobs.Where(j => j.Seq == it.Seq && j.DetPath.Length > 0).Select(j => new { file = j.DetPath, hang_muc = j.Hm, ghi_chu = !mo(j.DetPath) ? "Nằm ngoài thư mục file tổng – không mở" : j.Note }).ToList(),
        }).ToList();
        var pk = r.Files.Where(f => mo(f) && File.Exists(f)).Where(f => { try { return DuToanDetector.Detect(f).CotThem.Count > 0; } catch { return false; } }).ToList();
        var soat = new List<string>();
        try { soat = Preflight.RunTong(cache, sum, r.SheetName, mo).Select(x => x.Text).ToList(); } catch (Exception e) { soat.Add("Không soát được: " + e.Message); }
        Ra(new { ok = true, file = sum, bang = r.SheetName, so_muc = muc.Count, so_file = r.Files.Count, muc, file_co_phan_khai = pk, can_xem = soat }, () =>
        {
            Console.WriteLine($"{Path.GetFileName(sum)} – sheet «{r.SheetName}»: {muc.Count} mục, {r.Files.Count} file");
            foreach (var m in muc)
            {
                Console.WriteLine($"{m.muc,4}  {m.nhan}  {m.ten}  {m.gia_tri}");
                foreach (var n in m.nguon) Console.WriteLine($"        {Path.GetRelativePath(Path.GetDirectoryName(sum)!, n.file)}{(n.hang_muc > 0 ? " (HM" + n.hang_muc + ")" : "")}{(n.ghi_chu.Length > 0 ? " – " + n.ghi_chu : "")}");
            }
            foreach (var f in pk) Console.WriteLine("   Có phân khai: " + Path.GetFileName(f));
            foreach (var x in soat) Console.WriteLine("   ! " + x);
        });
        return 0;
    }

    static HashSet<int>? DaySo(string k)
    {
        if (!C(k)) return null;
        var s = new HashSet<int>();
        foreach (var p in G(k).Split(',', StringSplitOptions.RemoveEmptyEntries | StringSplitOptions.TrimEntries))
        {
            var q = p.Split('-', StringSplitOptions.TrimEntries);
            if (q.Length > 2 || !int.TryParse(q[0], out var a) || !int.TryParse(q[^1], out var b) || a < 1 || b < a || b > 100000) throw new LoiThamSo($"--{k} sai: " + p + " (vd 1,3-5)");
            for (int i = a; i <= b; i++) s.Add(i);
        }
        return s.Count > 0 ? s : throw new LoiThamSo($"--{k} trống");
    }

    static int InTong()
    {
        var sum = FileTong(); var ra = ThuMucRa(); var kho = Kho(); var muc = DaySo("muc"); var ct = Huy();
        if (C("ghep") || C("hm")) throw new LoiThamSo("--ghep, --hm chỉ dùng cho lệnh in");
        var chon = Sheet() ?? new List<string> { "TB", "THKP", "GTH", "DGCT", "GT" };
        if (!C("ghi-de") && Directory.Exists(ra) && Directory.EnumerateFiles(ra, "*.pdf", SearchOption.AllDirectories).Any())
            throw new LoiThamSo("Thư mục lưu đã có PDF: " + ra + " (chọn thư mục khác hoặc thêm --ghi-de)");
        var q = Quet(sum, ra, out _); var co = q.Jobs.Select(j => j.Seq).ToHashSet();
        if (muc != null && muc.Except(co).ToList() is { Count: > 0 } la) throw new LoiThamSo("File tổng không có mục: " + string.Join(",", la));
        var opt = new TongOptions
        {
            SheetName = q.SheetName, OutFolder = ra, CanOpen = DuocMo(sum),
            RowSel = muc == null ? "" : string.Join(";", co.Where(x => !muc.Contains(x)).Select(x => x + "=0")),
        };
        var s = new TongPrintSettings
        {
            Sel1 = MaSo(chon, Ma1), SelN = MaSo(chon, MaN), Paper = kho, TongCot = C("tong-cot"), TieuDeKL = true, AnSoHM = true,
            CotThemCT = !C("khong-phan-khai"), AnMaHieuCT = C("an-ma-hieu"),
            TenDuAn = G("du-an").Trim(), TenCongTrinh = G("cong-trinh").Trim(), AnDuAn = C("an-du-an"), AnCongTrinh = C("an-cong-trinh"),
        };
        using var may = MoMay();
        var r = TongPrinter.Run(sum, opt, s, may, new PrintOptions(SaveXls: C("luu-excel")), new Bao(), ct);
        if (r.Scan.Error != null) throw new InvalidOperationException(r.Scan.Error);
        var jobs = r.Scan.Jobs.Where(j => !j.Skip && j.Sel != "0").ToList();
        // mục chung PDF với mục khác không phải lỗi
        var hong = jobs.Where(j => !j.Done && !(j.DupOf >= 0 && r.Scan.Jobs[j.DupOf].Done)).ToList();
        var cb = CanhBao(r.Warnings);
        bool xong = hong.Count == 0 && r.Exported > 0 && !r.Canceled;
        Ra(new
        {
            ok = xong, may = may.Name, bang = q.SheetName, da_huy = r.Canceled, da_xuat = r.Exported, khong_xuat = hong.Count, giay = Math.Round(r.Elapsed.TotalSeconds),
            muc = jobs.Select(j => new { muc = j.Seq, ten = j.Nm, file = j.DetPath, xong = j.Done, pdf = j.Done ? j.OutPdf : "", ghi_chu = j.Note }),
            con_chu_bi_cat = cb.Any(x => x.Contains(HostLog.ClipPrefix)), canh_bao = cb, excel = r.Xls, bao_cao = r.ReportFile,
        }, () =>
        {
            foreach (var j in jobs) Console.WriteLine($"{(j.Done ? "XONG" : hong.Contains(j) ? "LỖI " : "CHUNG")} {j.Seq,4} {(j.Done ? Path.GetRelativePath(ra, j.OutPdf) : j.DetPath)}{(j.Note.Length > 0 ? " – " + j.Note : "")}");
            foreach (var x in cb) Console.WriteLine("   ! " + x);
            Console.WriteLine($"Đã xuất {r.Exported} mục, {hong.Count} mục không xuất được, {r.Elapsed.TotalSeconds:0} s ({may.Name}). Lưu ở {ra}");
        });
        return xong ? 0 : 1;
    }

    sealed class Bao : IProgress<TongProgress> { public void Report(TongProgress p) => TienDo(p.Message); }

    // ---------------- khác ----------------
    static int SoatPdf()
    {
        if (Vao.Count == 0) throw new LoiThamSo("Thiếu file PDF");
        var kq = Vao.Select(f => (f, l: PdfClipAudit.Scan(f))).ToList();
        Ra(new { ok = true, file = kq.Select(x => new { file = Path.GetFullPath(x.f), so_o_bi_cat = x.l.Count, o = x.l.Select(c => new { trang = c.Page, chu = c.Text }) }) }, () =>
        {
            foreach (var (f, l) in kq) { Console.WriteLine($"{Path.GetFileName(f)}: {l.Count} ô bị cắt chữ"); foreach (var c in l) Console.WriteLine($"   trang {c.Page}: {c.Text}"); }
        });
        return 0;
    }

    static int CaiSkill()
    {
        const string Ten = "in-du-toan-g8";
        var tu = Path.Combine(AppContext.BaseDirectory, "skill", Ten, "SKILL.md");
        if (!File.Exists(tu)) throw new InvalidOperationException("Bộ cài thiếu tệp " + tu);
        var goc = Environment.GetEnvironmentVariable("CLAUDE_CONFIG_DIR") is { Length: > 0 } c ? c : Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.UserProfile), ".claude");
        var den = Path.Combine(goc, "skills", Ten, "SKILL.md");
        Directory.CreateDirectory(Path.GetDirectoryName(den)!);
        // ghi đường dẫn thật của inang8 trên máy này để Claude gọi được ngay
        File.WriteAllText(den, File.ReadAllText(tu).Replace("{{INANG8}}", Environment.ProcessPath), new UTF8Encoding(false));
        Ra(new { ok = true, skill = den }, () => Console.WriteLine("Đã chép skill vào " + den + "\nMở phiên Claude Code mới để dùng."));
        return 0;
    }
}
