using System;
using System.Collections.Generic;
using System.Collections.ObjectModel;
using System.Linq;
using InAnG8.Core.Check;
using InAnG8.Core.Detect;

namespace InAnG8.App.ViewModels;

/// <summary>Một hạng mục của file nhiều HM (nút con trên cây tab 1 + 1 dòng lưới HM × sheet).</summary>
public sealed class HmEntry : VmBase
{
    readonly FileEntry _f;
    bool _on = true;

    internal HmEntry(FileEntry f, int index, string name, bool[] ex2, bool isLast)
    {
        _f = f; Index = index; Name = name;
        // InitDefaults 7.1: Giá tháng chỉ HM cuối; TH chi phí TB chỉ HM tên có "Lắp đặt" / "Thiết bị"
        for (int k = 1; k <= 6; k++)
        {
            bool on = k <= 4 || (k == 5 && isLast) || (k == 6 && DtWorkbook.HmIsTB(name));
            Cells.Add(new SheetOption(k, SheetNames.SheetN[k], SheetNames.SheetNFull[k], ex2[k - 1], on, f.Changed));
        }
    }

    /// <summary>Số thứ tự HM trong file (1-based).</summary>
    public int Index { get; }
    /// <summary>Tên GỐC trong file (luật TB, nhận diện khối HM luôn theo tên này).</summary>
    public string Name { get; }
    /// <summary>"HM 2: Phần xây dựng" (tên sẽ in: đã tính đổi tên).</summary>
    public string Text => $"HM {Index}: {TenIn}";

    // ---- đổi tên hạng mục khi in (FileItem.HmTen 7.1) ----
    string _tenMoi = "";
    /// <summary>Tên mới khi in ("" = giữ tên gốc). Dùng cho bản in và tên PDF (khi bật «Tên PDF kèm tên hạng mục»).</summary>
    public string TenMoi
    {
        get => _tenMoi;
        set
        {
            var v = FileEntry.Clean(value).Trim();
            if (string.Equals(v, Name.Trim(), StringComparison.Ordinal)) v = "";
            if (Set(ref _tenMoi, v)) { Raise(nameof(TenIn)); Raise(nameof(TenSua)); Raise(nameof(Text)); Raise(nameof(DaDoiTen)); Raise(nameof(TenGocTip)); _f.Changed(); }
        }
    }
    /// <summary>Tên sẽ in (tên mới nếu có, không thì tên gốc).</summary>
    public string TenIn => _tenMoi.Length > 0 ? _tenMoi : Name;
    /// <summary>Ô sửa tên trên lưới: hiện tên sẽ in; xoá trắng hoặc gõ lại đúng tên gốc = về tên gốc.</summary>
    public string TenSua { get => TenIn; set => TenMoi = value; }
    public bool DaDoiTen => _tenMoi.Length > 0;
    /// <summary>Tooltip: "Tên gốc: …" (khi đã đổi tên).</summary>
    public string TenGocTip => DaDoiTen ? "Tên gốc: " + Name : Name;
    /// <summary>Chuột phải / nút «Về tên gốc».</summary>
    public void VeTenGoc() => TenMoi = "";
    /// <summary>Có in HM này (ô tick nút con).</summary>
    public bool On { get => _on; set { if (Set(ref _on, value)) { _f.RaiseChecked(); _f.Changed(); } } }
    /// <summary>6 ô theo mã 1..6 (THKP, GTH, ĐGCT, CT, GT, TB) – cố định thứ tự; thứ tự in theo <see cref="FileEntry.OrderN"/>.</summary>
    public ObservableCollection<SheetOption> Cells { get; } = new();
    internal void SetOnSilently(bool v) { _on = v; Raise(nameof(On)); }
}

/// <summary>Một file dự toán trên tab 1 (chuyển từ FileItem của 7.1).</summary>
public sealed class FileEntry : VmBase
{
    string _status = "Đang nhận diện…";
    DetectResult? _det;
    bool _stale = true;

    public FileEntry(string path) { Path = path; }

    public string Path { get; }
    public string Name => System.IO.Path.GetFileName(Path);
    /// <summary>-1 chưa nhận diện, 0 không phải dự toán, 1 = 1 HM, 2 = nhiều HM.</summary>
    public int Kind => _det?.Kind ?? -1;
    public bool IsOneHm => Kind == 1;
    public bool IsNHm => Kind == 2;
    public bool IsBad => Kind == 0;
    /// <summary>"1 hạng mục" / "5 hạng mục" / "Không phải dự toán G8" / "Đang nhận diện…".</summary>
    public string KindText => Kind switch
    {
        1 => "1 hạng mục" + (HmIn1.Length > 0 ? ": " + HmIn1 : ""),
        2 => Hms.Count + " hạng mục",
        0 => "Không phải dự toán G8" + (_det?.Error is { Length: > 0 } e ? " (" + e + ")" : ""),
        _ => "Đang nhận diện…",
    };
    /// <summary>Trạng thái ngắn bên phải tên file: "Sẵn sàng", "Đã xuất", "Lỗi xuất"…</summary>
    public string Status { get => _status; set => Set(ref _status, value); }
    public string HmName1 => _det != null && _det.Kind == 1 && _det.HangMuc.Count > 0 ? _det.HangMuc[0] : "";

    // ================================================================
    //  Tên trên bản in (mục D HOP_DONG_UI 7.1) – chỉ đổi trên bản in, file gốc không đổi
    // ================================================================
    string _duAnRieng = "", _congTrinhRieng = "", _hmTen1 = "";

    /// <summary>Tên dự án đang ghi trong file (đọc lúc nhận diện, có thể "").</summary>
    public string DuAnGoc => (_det?.DuAn ?? "").Trim();
    /// <summary>Tên công trình đang ghi trong file.</summary>
    public string CongTrinhGoc => (_det?.CongTrinh ?? "").Trim();
    /// <summary>Ghi đè riêng file này ("" = theo tên chung).</summary>
    public string DuAnRieng { get => _duAnRieng; set { if (Set(ref _duAnRieng, Clean(value))) NamesChanged(); } }
    public string CongTrinhRieng { get => _congTrinhRieng; set { if (Set(ref _congTrinhRieng, Clean(value))) NamesChanged(); } }
    public bool HasDuAnRieng => _duAnRieng.Trim().Length > 0;
    public bool HasCongTrinhRieng => _congTrinhRieng.Trim().Length > 0;
    public void BoGhiDeDuAn() => DuAnRieng = "";
    public void BoGhiDeCongTrinh() => CongTrinhRieng = "";

    NamesViewModel? Names => Owner?.Names;
    /// <summary>Tên GỬI cho lõi ("" = giữ tên trong file): riêng file → tên chung.</summary>
    public string EffDuAn => HasDuAnRieng ? _duAnRieng.Trim() : (Names?.DuAn ?? "").Trim();
    public string EffCongTrinh => HasCongTrinhRieng ? _congTrinhRieng.Trim() : (Names?.CongTrinh ?? "").Trim();
    /// <summary>Tên sẽ IN RA (đã tính ghi đè / tên gốc) – để hiện.</summary>
    public string ShownDuAn => EffDuAn.Length > 0 ? EffDuAn : DuAnGoc;
    public string ShownCongTrinh => EffCongTrinh.Length > 0 ? EffCongTrinh : CongTrinhGoc;
    /// <summary>Nguồn của tên sẽ in: "riêng file này" / "theo tên chung" / "tên trong file".</summary>
    public string DuAnNguon => Nguon(HasDuAnRieng, (Names?.DuAn ?? "").Trim().Length > 0);
    public string CongTrinhNguon => Nguon(HasCongTrinhRieng, (Names?.CongTrinh ?? "").Trim().Length > 0);
    static string Nguon(bool rieng, bool chung) => rieng ? "riêng file này" : chung ? "theo tên chung" : "tên trong file";
    /// <summary>Tóm tắt 1 dòng khi khung thu gọn: "Dự án: … · Công trình: …".</summary>
    public string NamesSummary => "Dự án: " + Or(ShownDuAn) + "  ·  Công trình: " + Or(ShownCongTrinh);
    static string Or(string s) => s.Length > 0 ? s : "(trống)";

    /// <summary>File 1 HM: tên hạng mục mới khi in ("" = giữ <see cref="HmName1"/>).</summary>
    public string HmTen1
    {
        get => _hmTen1;
        set
        {
            var v = Clean(value).Trim();
            if (string.Equals(v, HmName1.Trim(), StringComparison.Ordinal)) v = "";
            if (Set(ref _hmTen1, v)) { Raise(nameof(HmTen1Sua)); Raise(nameof(HmIn1)); Raise(nameof(DaDoiTen1)); Raise(nameof(KindText)); Changed(); }
        }
    }
    /// <summary>Ô «Tên hạng mục khi in» (file 1 HM): hiện tên sẽ in; xoá trắng = về tên gốc.</summary>
    public string HmTen1Sua { get => HmIn1; set => HmTen1 = value; }
    public string HmIn1 => _hmTen1.Length > 0 ? _hmTen1 : HmName1;
    public bool DaDoiTen1 => _hmTen1.Length > 0;
    public void VeTenGoc1() => HmTen1 = "";
    /// <summary>File có HM nào đổi tên (dấu nhỏ «đã đổi tên» trên cây).</summary>
    public bool CoDoiTenHm => Kind == 2 ? Hms.Any(h => h.DaDoiTen) : DaDoiTen1;

    /// <summary>Tên HM mới theo thứ tự HM trong file ("" = giữ) → PlanSettings.HmRename.</summary>
    public IReadOnlyList<string> HmRenameList() => Kind == 2 ? Hms.Select(h => h.TenMoi).ToList() : new List<string> { _hmTen1 };

    internal static string Clean(string? s) => (s ?? "").Replace("\r", " ").Replace("\n", " ");

    void NamesChanged() { RaiseNames(); Changed(); }
    /// <summary>Báo lại các chữ tên (sau khi đổi tên chung / ghi đè).</summary>
    internal void RaiseNames()
    {
        foreach (var n in new[] { nameof(HasDuAnRieng), nameof(HasCongTrinhRieng), nameof(EffDuAn), nameof(EffCongTrinh), nameof(ShownDuAn),
                     nameof(ShownCongTrinh), nameof(DuAnNguon), nameof(CongTrinhNguon), nameof(NamesSummary), nameof(CoCotThem), nameof(CotThemText) }) Raise(n);
        RaisePhanKhai();
        RaiseSoat();
    }

    /// <summary>File 1 HM: 8 sheet theo THỨ TỰ IN (đổi bằng <see cref="Move1"/>); sheet không có trong file bị khóa.</summary>
    public ObservableCollection<SheetOption> Sheets1 { get; } = new();
    /// <summary>File nhiều HM: thứ tự 6 loại sheet trong PDF mỗi HM (đổi bằng <see cref="MoveN"/>); On = cột đang có HM nào in.</summary>
    public ObservableCollection<SheetOption> OrderN { get; } = new();
    /// <summary>File nhiều HM: các hạng mục (nút con của cây + dòng lưới).</summary>
    public ObservableCollection<HmEntry> Hms { get; } = new();

    /// <summary>Ô tick nút file: true / false / null (một phần HM). Đặt true/false = tick / bỏ mọi HM.</summary>
    public bool? IsChecked
    {
        get
        {
            if (Kind != 2) return _checked1;
            int n = Hms.Count(h => h.On);
            return n == 0 ? false : n == Hms.Count ? true : null;
        }
        set
        {
            bool v = value ?? true;   // bấm vào ô "một phần" → tick đủ (như 7.1)
            if (Kind == 2) { foreach (var h in Hms) h.SetOnSilently(v); Changed(); }
            else _checked1 = v;
            Raise();
            Owner?.Recount();
        }
    }
    bool _checked1 = true;

    /// <summary>Có xuất file này không (file hợp lệ + đang tick).</summary>
    public bool WillExport => Kind > 0 && IsChecked != false;

    /// <summary>Bản xem trước hiện đã cũ (đổi tùy chọn sau lần xem trước).</summary>
    public bool PreviewStale { get => _stale; set => Set(ref _stale, value); }
    internal List<string> PreviewPdfs { get; set; } = new();

    internal Tab1ViewModel? Owner { get; set; }

    internal void SetDetect(DetectResult d)
    {
        _det = d;
        Sheets1.Clear(); OrderN.Clear(); Hms.Clear();
        if (d.Kind == 1)
        {
            bool tb = DtWorkbook.HmIsTB(HmName1.Length > 0 ? HmName1 : System.IO.Path.GetFileNameWithoutExtension(Path));
            foreach (int k in new[] { 8, 1, 2, 3, 4, 5, 6, 7 })
            {
                bool on = k <= 5 || (k == 8 && tb);   // InitDefaults 7.1: 8,1,2,3,4,5 (TB chỉ HM lắp đặt / thiết bị)
                Sheets1.Add(new SheetOption(k, SheetNames.Short1[k], SheetNames.Sheet1[k], d.Ex1[k - 1], on, Changed));
            }
        }
        else if (d.Kind == 2)
        {
            foreach (int k in new[] { 6, 1, 2, 3, 4, 5 })
                OrderN.Add(new SheetOption(k, SheetNames.SheetN[k], SheetNames.SheetNFull[k], d.Ex2[k - 1], d.Ex2[k - 1]));
            for (int h = 0; h < d.HangMuc.Count; h++)
                Hms.Add(new HmEntry(this, h + 1, d.HangMuc[h], d.Ex2, h == d.HangMuc.Count - 1));
        }
        Status = d.Kind > 0 ? "Sẵn sàng" : "Bỏ qua";
        Raise(nameof(Kind)); Raise(nameof(IsOneHm)); Raise(nameof(IsNHm)); Raise(nameof(IsBad)); Raise(nameof(KindText));
        Raise(nameof(HmName1)); Raise(nameof(IsChecked)); Raise(nameof(WillExport));
        Raise(nameof(DuAnGoc)); Raise(nameof(CongTrinhGoc)); Raise(nameof(HmIn1)); Raise(nameof(HmTen1Sua)); RaiseNames();
    }

    // ================================================================
    //  INAN-F27: soát trước khi in (chỉ báo, không chặn in)
    // ================================================================
    List<SoatMuc> _soat = new();
    internal DateTime SoatLuc { get; private set; }
    internal DetectResult? Det => _det;
    /// <summary>Các chỗ cần xem trên những sheet đang chọn in; tên đã ghi đè / ẩn dòng thì thôi không báo.</summary>
    public IReadOnlyList<string> SoatLines
    {
        get
        {
            var on = Kind == 2 ? Hms.Where(h => h.On).SelectMany(h => h.Cells).Where(c => c.On && c.Exists).Select(c => c.Code).ToHashSet()
                               : Sheets1.Where(s => s.On && s.Exists).Select(s => s.Code).ToHashSet();
            return Preflight.Lines(_soat.Where(m => on.Contains(m.Code) && m.Loai switch
            {
                SoatLoai.TenDuAn => EffDuAn.Length == 0 && Names?.AnDuAn != true,
                SoatLoai.TenCongTrinh => EffCongTrinh.Length == 0 && Names?.AnCongTrinh != true,
                SoatLoai.TenHangMuc => !DaDoiTen1,
                _ => m.Hm == 0 || m.Hm > Hms.Count || Hms[m.Hm - 1].On,
            }));
        }
    }
    /// <summary>INAN-F28: "Công trình có 2 cột thêm (sẽ in): …".</summary>
    public bool CoCotThem => _det is { CotThem.Count: > 0 };
    public string CotThemText => !CoCotThem ? "" : $"Sheet Công trình có {_det!.CotThem.Count} cột thêm: {string.Join("; ", _det.CotThem)}";

    // ---- INAN-F29: khung «Bảng khối lượng phân khai» ngay dưới tên file ----
    const int CT = 4;
    IEnumerable<SheetOption> SheetDangXet => Kind == 2 ? Hms.SelectMany(h => h.Cells) : Sheets1;
    /// <summary>In sheet Công trình kèm cột phân khai. Tick → bật cả sheet Công trình; bỏ → chỉ bỏ các cột thêm.</summary>
    public bool InPhanKhai
    {
        get => CoCotThem && Names?.CotThemCT != false && SheetDangXet.Any(s => s.Code == CT && s.On);
        set
        {
            if (value) foreach (var s in SheetDangXet.Where(s => s.Code == CT)) s.SetOnSilently(true);
            if (Names != null) Names.CotThemCT = value;
            Changed();
        }
    }
    List<bool>? _truocChiIn;
    /// <summary>Chỉ in sheet Công trình; bỏ tick → trả lại các sheet đã chọn trước đó.</summary>
    public bool ChiInCongTrinh
    {
        get { var on = SheetDangXet.Where(s => s.On).ToList(); return on.Count > 0 && on.All(s => s.Code == CT); }
        set
        {
            if (value == ChiInCongTrinh) return;
            var l = SheetDangXet.OrderBy(s => s.Code).ToList();   // OrderBy ổn định: không đổi theo thứ tự in
            if (value)
            {
                _truocChiIn = l.Select(s => s.On).ToList();
                foreach (var s in l) s.SetOnSilently(s.Code == CT);
            }
            else for (int i = 0; i < l.Count; i++) l[i].SetOnSilently(_truocChiIn is { } t && t.Count == l.Count ? t[i] : l[i].Code <= 5);
            Changed();
        }
    }
    public bool AnMaHieu { get => Names?.AnMaHieuCT == true; set { if (Names != null) Names.AnMaHieuCT = value; } }
    void RaisePhanKhai() { Raise(nameof(InPhanKhai)); Raise(nameof(ChiInCongTrinh)); Raise(nameof(AnMaHieu)); }

    public bool HasSoat => SoatLines.Count > 0;
    public string SoatTitle => $"Soát trước khi in: {SoatLines.Count} chỗ cần xem";
    public string SoatText => string.Join("\n", SoatLines.Select(x => "• " + x));
    internal void SetSoat(List<SoatMuc> l, DateTime luc) { _soat = l; SoatLuc = luc; RaiseSoat(); }
    void RaiseSoat()
    {
        Raise(nameof(SoatLines)); Raise(nameof(HasSoat)); Raise(nameof(SoatTitle)); Raise(nameof(SoatText));
        if (Kind > 0 && (_status == "Sẵn sàng" || _status.StartsWith("Cần xem"))) Status = HasSoat ? $"Cần xem {SoatLines.Count} chỗ" : "Sẵn sàng";
    }

    /// <summary>Đổi vị trí sheet trong thứ tự in file 1 HM (d = -1 lên, +1 xuống).</summary>
    public void Move1(SheetOption s, int d) { if (Move(Sheets1, s, d)) Changed(); }
    /// <summary>Đổi vị trí loại sheet trong thứ tự in file nhiều HM.</summary>
    public void MoveN(SheetOption s, int d) { if (Move(OrderN, s, d)) Changed(); }

    static bool Move(ObservableCollection<SheetOption> c, SheetOption s, int d)
    {
        int i = c.IndexOf(s), j = i + d;
        if (i < 0 || j < 0 || j >= c.Count) return false;
        c.Move(i, j);
        return true;
    }

    /// <summary>Lưới HM × sheet: bấm tiêu đề cột → nếu mọi HM (có sheet) đang tick thì bỏ hết, ngược lại tick hết (ToggleColumn 7.1).</summary>
    public void ToggleColumn(int code)
    {
        var cells = Hms.Select(h => h.Cells[code - 1]).Where(c => c.Exists).ToList();
        bool all = cells.Count > 0 && cells.All(c => c.On);
        foreach (var c in cells) c.SetOnSilently(!all);
        Changed();
    }

    internal void Changed() { PreviewStale = true; RaiseSoat(); RaisePhanKhai(); Raise(nameof(CoDoiTenHm)); Owner?.Recount(); }
    internal void RaiseChecked() { Raise(nameof(IsChecked)); Raise(nameof(WillExport)); }

    // ---- chuỗi tham số cho lõi (như FileItem 7.1) ----
    public string Sel1String() => string.Join(",", Sheets1.Where(s => s.On).Select(s => s.Code));
    public string OrderNString() => string.Join(",", OrderN.Select(s => s.Code));
    /// <summary>"1,2,3;0;…" theo thứ tự HM trong file; HM bỏ tick → "0" (xem trước: vẫn giữ để xem đủ).</summary>
    public string CustNString(bool forPreview)
    {
        var parts = new List<string>();
        foreach (var h in Hms)
        {
            var ids = OrderN.Select(o => o.Code).Where(k => h.Cells[k - 1].On).Select(k => k.ToString()).ToList();
            parts.Add((!forPreview && !h.On) || ids.Count == 0 ? "0" : string.Join(",", ids));
        }
        return string.Join(";", parts);
    }
}
