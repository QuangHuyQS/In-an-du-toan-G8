using System;
using System.Collections.Generic;
using System.Collections.ObjectModel;
using System.IO;
using System.Linq;
using System.Threading;
using System.Threading.Tasks;
using InAnG8.Core.Check;
using InAnG8.Core.Detect;
using InAnG8.Core.Tong;

namespace InAnG8.App.ViewModels;

/// <summary>Sheet của file tổng để chọn ("THC (53 link)").</summary>
public sealed record SumSheetPick(string Name, int Links)
{
    public string Text => $"{Name}  ({Links} link)";
}

/// <summary>Một mục in của file tổng (dòng lá trên cây tab 2; chuyển từ TongItem của 7.1).</summary>
public sealed class TongItemVm : VmBase
{
    readonly Tab2ViewModel _owner;
    bool _on = true;
    string _status = "";
    bool _stale = true;

    internal TongItemVm(Tab2ViewModel owner, TongItem it) { _owner = owner; Item = it; }

    internal TongItem Item { get; }
    public int Seq => Item.Seq;
    /// <summary>Nhãn (STT trên bảng tổng).</summary>
    public string Label => Item.Nhan;
    public string Name => Item.Ten;
    /// <summary>Giá trị trên bảng tổng ("1.234.567").</summary>
    public string Value => Item.GiaTri;
    /// <summary>Có link sang file chi tiết (không có → chỉ hiện, không in).</summary>
    public bool HasLink => Item.HasJob;
    /// <summary>Tên file nguồn.</summary>
    public string Source => Item.FileNguon;
    /// <summary>Vị trí trong file nguồn: "THKP dong 19" / "ca file" / "sheet …".</summary>
    public string Pos => Item.ViTri;
    public string FullPath => Item.DuongDan;
    /// <summary>"Mục 07  A.1  ·  Phần móng".</summary>
    public string Title => "Mục " + Seq.ToString("00") + (Label.Length > 0 ? "  " + Label : "") + "  ·  " + Name;
    /// <summary>"File 1 hạng mục: …" / "Hạng mục 2/5: …" / "Cả file (5 hạng mục)" / lỗi nguồn.</summary>
    public string HmText { get; internal set; } = "";
    /// <summary>Chọn sheet riêng được (mục THKP của file dự toán nhận diện được).</summary>
    public bool CanSel { get; internal set; }
    /// <summary>Có in mục này (ô tick lá).</summary>
    public bool On { get => _on; set { if (Set(ref _on, value)) _owner.OnItemChanged(this); } }
    /// <summary>Trạng thái: "", "Đã xuất", "Lỗi: …", "Không có link".</summary>
    public string Status { get => _status; internal set => Set(ref _status, value); }
    /// <summary>Sheet của mục theo thứ tự in (TB, THKP, GTH, ĐGCT, CT, GT); Exists = file nguồn có sheet; Ori đổi được.</summary>
    public ObservableCollection<SheetOption> Sheets { get; } = new();
    public bool PreviewStale { get => _stale; internal set => Set(ref _stale, value); }
    internal List<string> PreviewPdfs { get; set; } = new();
    // ---- INAN-F29: bảng khối lượng phân khai ----
    internal IReadOnlyList<string> CotThem { get; set; } = Array.Empty<string>();
    public bool CoCotThem => CanSel && CotThem.Count > 0;
    public string CotThemText => !CoCotThem ? "" : $"Sheet Công trình có {CotThem.Count} cột thêm: {string.Join("; ", CotThem)}";
    /// <summary>Tick → bật cả sheet Công trình của mục và cột thêm; bỏ → chỉ bỏ các cột thêm.</summary>
    public bool InPhanKhai
    {
        get => CoCotThem && _owner.Names.CotThemCT && Sheets.Any(s => s.Code == 4 && s.On);
        set
        {
            if (value) foreach (var s in Sheets.Where(s => s.Code == 4)) s.SetOnSilently(true);
            _owner.Names.CotThemCT = value;
            SheetChanged();
        }
    }
    internal void RaisePhanKhai() { Raise(nameof(CoCotThem)); Raise(nameof(CotThemText)); Raise(nameof(InPhanKhai)); }
    internal void SheetChanged() { PreviewStale = true; RaisePhanKhai(); _owner.OnItemChanged(this); }
    internal void SetOnSilently(bool v) { _on = v; Raise(nameof(On)); }

    // ---- INAN-F27: soát trước khi in ----
    IReadOnlyList<string> _soat = Array.Empty<string>();
    public IReadOnlyList<string> SoatLines
    {
        get => _soat;
        internal set
        {
            _soat = value;
            Raise(); Raise(nameof(HasSoat)); Raise(nameof(SoatTitle)); Raise(nameof(SoatText));
            if (HasLink && (_status.Length == 0 || _status.StartsWith("Cần xem"))) Status = HasSoat ? $"Cần xem {_soat.Count} chỗ" : "";
        }
    }
    public bool HasSoat => _soat.Count > 0;
    public string SoatTitle => $"Soát trước khi in: {_soat.Count} chỗ cần xem";
    public string SoatText => string.Join("\n", _soat.Select(x => "• " + x));

    /// <summary>"1,4N,3D" như TongItem.SelString 7.1 ("0" = không sheet nào).</summary>
    public string SelString()
    {
        var ids = Sheets.Where(s => s.On).Select(s => s.Code + (s.Ori != 0 && s.Ori != SheetNames.DefOriN(s.Code) ? (s.Ori == 2 ? "N" : "D") : "")).ToArray();
        return ids.Length == 0 ? "0" : string.Join(",", ids);
    }
}

/// <summary>Nút cây tab 2: dòng cha (nhóm trên bảng tổng) hoặc lá (<see cref="Item"/> ≠ null).</summary>
public sealed class TongNode : VmBase
{
    bool _expanded = true;
    internal TongNode? Parent { get; init; }
    public string Stt { get; init; } = "";
    public string Name { get; init; } = "";
    public string Value { get; init; } = "";
    /// <summary>Lá: mục in; null = dòng cha.</summary>
    public TongItemVm? Item { get; init; }
    public bool IsLeaf => Item != null;
    public ObservableCollection<TongNode> Children { get; } = new();
    public bool IsExpanded { get => _expanded; set => Set(ref _expanded, value); }
    /// <summary>"A.1  Phần móng".</summary>
    public string Text => Item != null ? (Item.Label.Length > 0 ? Item.Label + "  " : "") + Item.Name : (Stt.Length > 0 ? Stt + "  " : "") + Name;

    /// <summary>Ô tick: lá = Item.On; cha = true / false / null (một phần). Đặt ở cha → tick / bỏ mọi lá con.</summary>
    public bool? IsChecked
    {
        get
        {
            if (Item != null) return Item.On;
            var leaves = Leaves().Where(l => l.HasLink).ToList();
            if (leaves.Count == 0) return false;
            int n = leaves.Count(l => l.On);
            return n == 0 ? false : n == leaves.Count ? true : null;
        }
        set
        {
            bool v = value ?? true;
            if (Item != null) Item.On = v;
            else foreach (var l in Leaves()) l.SetOnSilently(v);
            RaiseUp();
            OnCheckedAll?.Invoke();
        }
    }
    internal Action? OnCheckedAll { get; set; }

    internal IEnumerable<TongItemVm> Leaves()
    {
        if (Item != null) { yield return Item; yield break; }
        foreach (var c in Children) foreach (var l in c.Leaves()) yield return l;
    }
    internal void RaiseAll() { Raise(nameof(IsChecked)); foreach (var c in Children) c.RaiseAll(); }
    internal void RaiseUp() { Raise(nameof(IsChecked)); Parent?.RaiseUp(); }
}

/// <summary>Tab 2 "In theo file tổng" (quét link bảng THC → cây mục → chọn sheet từng mục → xem trước → xuất → báo cáo).</summary>
public sealed class Tab2ViewModel : VmBase
{
    readonly MainViewModel _main;
    string _sumPath = "", _outFolder = "", _scanSummary = "", _report = "", _reportFile = "", _selSummary = "";
    SumSheetPick? _sumSheet;
    bool _tongCot, _openFolder = true, _busy, _previewBusy;
    TongNode? _selected;
    TongScanResult? _scan;
    CancellationTokenSource? _cts;
    readonly Dictionary<string, DetectResult> _det = new(StringComparer.OrdinalIgnoreCase);
    readonly Dictionary<string, List<SoatMuc>> _soatFile = new(StringComparer.OrdinalIgnoreCase);   // INAN-F27: theo file chi tiết
    List<SoatMuc> _soatTong = new();                                                                // INAN-F27: trên bảng tổng

    internal Tab2ViewModel(MainViewModel main)
    {
        _main = main;
        // Mặc định 7.1: tick THKP, GTH, ĐGCT, GT, TB
        foreach (int k in new[] { 6, 1, 2, 3, 4, 5 })
            DefaultSheets.Add(new SheetOption(k, SheetNames.SheetN[k], SheetNames.SheetNFull[k], true, k != 4, OnDefaultsChanged));
    }

    /// <summary>Đường dẫn file tổng (đặt bằng <see cref="LoadSumAsync"/>).</summary>
    public string SumPath { get => _sumPath; private set => Set(ref _sumPath, value); }
    public ObservableCollection<SumSheetPick> SumSheets { get; } = new();
    /// <summary>Sheet dò link (mặc định sheet nhiều link nhất).</summary>
    public SumSheetPick? SumSheet { get => _sumSheet; set => Set(ref _sumSheet, value); }
    /// <summary>Sheet in mặc định cho mọi mục (thứ tự TB, THKP, GTH, ĐGCT, CT, GT). Đổi → áp lại cho mọi mục chưa sửa riêng? – P1: áp lại cho mọi mục.</summary>
    public ObservableCollection<SheetOption> DefaultSheets { get; } = new();
    public bool TongCot { get => _tongCot; set { if (Set(ref _tongCot, value)) MarkAllStale(); } }
    int _paperIndex;
    /// <summary>Khổ giấy cho ComboBox: "A4" (mặc định, như 7.1) / "A3".</summary>
    public string[] PaperChoices { get; } = { "A4", "A3" };
    /// <summary>0 = A4, 1 = A3. Đổi → bản xem trước cũ hết hiệu lực.</summary>
    public int PaperIndex { get => _paperIndex; set { if (value is 0 or 1 && Set(ref _paperIndex, value)) { Raise(nameof(Paper)); MarkAllStale(); } } }
    /// <summary>Khổ giấy đang chọn ("A4" / "A3").</summary>
    public string Paper => _paperIndex == 1 ? "A3" : "A4";
    /// <summary>Thư mục lưu PDF ("" = &lt;thư mục file tổng&gt;\PDF).</summary>
    public string OutFolder { get => _outFolder; set => Set(ref _outFolder, value ?? ""); }
    public bool OpenFolderAfter { get => _openFolder; set => Set(ref _openFolder, value); }
    /// <summary>Tên trên bản in + tùy chọn sheet Công trình, dùng chung 2 tab.</summary>
    public NamesViewModel Names => _main.Names;
    /// <summary>Lưu file Excel đã sửa khi in + nơi lưu.</summary>
    public XlsSaveOption SaveXls { get; } = new("tab2");

    /// <summary>"53 mục trong bảng · 102 mục in · 38 file chi tiết".</summary>
    public string ScanSummary { get => _scanSummary; private set => Set(ref _scanSummary, value); }
    /// <summary>"Đã chọn 95/102 mục".</summary>
    public string SelSummary { get => _selSummary; private set => Set(ref _selSummary, value); }
    public ObservableCollection<TongNode> Roots { get; } = new();
    public TongNode? Selected { get => _selected; set { if (Set(ref _selected, value)) { Raise(nameof(SelectedItem)); Raise(nameof(HasItem)); RaiseButtons(); ShowItemPreview(); _main.Names.RefreshHint(); } } }
    /// <summary>Mục đang chọn (lá) → vùng chi tiết bên phải.</summary>
    public TongItemVm? SelectedItem => _selected?.Item;
    public bool HasItem => SelectedItem != null;

    public bool Busy { get => _busy; private set { if (Set(ref _busy, value)) RaiseButtons(); } }
    public bool PreviewBusy { get => _previewBusy; private set { if (Set(ref _previewBusy, value)) RaiseButtons(); } }
    public bool CanScan => !_busy && _sumPath.Length > 0;
    public bool CanExport => !_busy && _scan != null && AllItems().Any(i => i.On && i.HasLink);
    public bool CanPreview => !_busy && !_previewBusy && SelectedItem is { HasLink: true };
    /// <summary>Báo cáo lần xuất gần nhất (chữ) + file báo cáo.</summary>
    public string Report { get => _report; private set { if (Set(ref _report, value)) Raise(nameof(HasReport)); } }
    public bool HasReport => _report.Length > 0;
    public string ReportFile { get => _reportFile; private set => Set(ref _reportFile, value); }

    public PreviewViewModel Preview { get; } = new();

    /// <summary>Lọc file chi tiết được phép mở (kiểm thử: chỉ thư mục bộ thử); null = mọi file.</summary>
    public Func<string, bool>? CanOpen { get; set; }

    IEnumerable<TongItemVm> AllItems() => Roots.SelectMany(r => r.Leaves());
    void RaiseButtons() { Raise(nameof(CanScan)); Raise(nameof(CanExport)); Raise(nameof(CanPreview)); }

    // ================================================================
    //  File tổng → sheet → quét
    // ================================================================

    /// <summary>Chọn file tổng: đọc các sheet + số link (sheet nhiều link nhất chọn sẵn), rồi tự quét.</summary>
    public async Task LoadSumAsync(string path)
    {
        if (_busy || !File.Exists(path)) return;
        path = Path.GetFullPath(path);
        SumPath = path; SumSheets.Clear(); SumSheet = null; Roots.Clear(); _scan = null; Report = ""; ScanSummary = "";
        Busy = true;
        _main.SetStatus("Đang đọc các sheet của file tổng…");
        try
        {
            var sh = await Task.Run(() => TongScanner.TongSheets(path));
            foreach (var (n, l) in sh) SumSheets.Add(new SumSheetPick(n, l));
            SumSheet = SumSheets.FirstOrDefault();
            if (SumSheet == null) { _main.SetStatus("File tổng không có sheet nào có link sang file chi tiết."); return; }
        }
        catch (Exception e) { _main.SetStatus("Không đọc được file tổng: " + e.Message); return; }
        finally { Busy = false; }
        await ScanAsync();
    }

    /// <summary>Quét link (NPOI, không mở Excel) + gán hạng mục + nhận diện file nguồn → dựng cây mục.</summary>
    public async Task ScanAsync()
    {
        if (_busy || _sumPath.Length == 0) return;
        Busy = true; Roots.Clear(); Selected = null; _scan = null; _det.Clear(); _soatFile.Clear(); SetSoatTong(new());
        _main.SetStatus("Đang quét link file tổng…");
        var sum = _sumPath; var sheet = _sumSheet?.Name ?? ""; var outF = FullOut();
        try
        {
            var sw = System.Diagnostics.Stopwatch.StartNew();
            var (r, det, soat, soatTong) = await Task.Run(() =>
            {
                var cache = new TongBookCache(CanOpen, TongLocale.Default);
                var r = TongScanner.Scan(sum, new TongOptions { SheetName = sheet, OutFolder = outF, CanOpen = CanOpen }, cache);
                var det = new Dictionary<string, DetectResult>(StringComparer.OrdinalIgnoreCase);
                var soat = new Dictionary<string, List<SoatMuc>>(); var soatTong = new List<SoatMuc>();
                if (r.Error == null)
                {
                    TongFilePlanner.PlanAll(r, cache);   // gán hạng mục cho từng mục (j.Hm)
                    foreach (var f in r.Files) if (CanOpen?.Invoke(f) != false && File.Exists(f))
                        {
                            try { var wb = DtWorkbook.Open(f); var d = DuToanDetector.Detect(wb); det[f] = d; soat[f] = Tab1ViewModel.Soat(wb, d); }
                            catch { det[f] = DuToanDetector.Detect(f); }
                        }
                    var files = r.Files.ToHashSet(StringComparer.OrdinalIgnoreCase);
                    try { soatTong = Preflight.RunTong(cache, sum, r.SheetName, files.Contains); } catch { }
                }
                return (r, det, soat, soatTong);
            });
            if (r.Error != null) { ScanSummary = r.Error; _main.SetStatus("Quét lỗi: " + r.Error); return; }
            _scan = r;
            foreach (var kv in det) _det[kv.Key] = kv.Value;
            foreach (var kv in soat) _soatFile[kv.Key] = kv.Value;
            BuildTree(r);
            SetSoatTong(soatTong);
            RefreshSoat();
            LogSoat();
            ScanSummary = $"{r.NTop} mục trong bảng · {r.Jobs.Count} mục in · {r.Files.Count} file chi tiết";
            _main.SetStatus($"Quét xong ({sw.Elapsed.TotalSeconds.ToString("0.0", InAnG8.Core.VnSo.Vn)} s): " + ScanSummary + SoatTomTat());
            UpdateSelSummary();
        }
        catch (Exception e) { ScanSummary = "Lỗi quét: " + e.Message; _main.AddLog("Quét LỖI: " + e); }
        finally { Busy = false; }
    }

    // ---- INAN-F27: soát trước khi in ----
    void SetSoatTong(List<SoatMuc> l) { _soatTong = l; Raise(nameof(HasSoatTong)); Raise(nameof(SoatTongTitle)); Raise(nameof(SoatTongText)); }
    /// <summary>Chỗ cần xem trên chính bảng tổng (STT nhảy, ô lỗi, số không khớp file chi tiết).</summary>
    public bool HasSoatTong => _soatTong.Count > 0;
    public string SoatTongTitle => $"Bảng tổng: {_soatTong.Count} chỗ cần xem";
    public string SoatTongText => string.Join("\n", Preflight.Lines(_soatTong).Select(x => "• " + x));

    void RefreshSoat() { foreach (var vm in AllItems()) RefreshSoat(vm); }
    void RefreshSoat(TongItemVm vm)
    {
        if (_scan == null || !vm.HasLink) return;
        var l = _soatTong.Where(m => m.Loai == SoatLoai.LinkLech && m.Row == vm.Item.DongBangTong).ToList();
        if (vm.CanSel && _soatFile.TryGetValue(vm.FullPath, out var sf) && _det.TryGetValue(vm.FullPath, out var d))
        {
            int hm = _scan.Jobs.FirstOrDefault(j => j.Seq == vm.Seq)?.Hm ?? 0;
            var on = vm.Sheets.Where(s => s.On && s.Exists).Select(s => d.Kind == 1 && s.Code == 6 ? 8 : s.Code).ToHashSet();
            var n = _main.Names;
            l.AddRange(sf.Where(m => on.Contains(m.Code) && (m.Hm == 0 || hm == 0 || m.Hm == hm)
                && !(m.Loai == SoatLoai.TenDuAn && (n.AnDuAn || n.DuAn.Trim().Length > 0))
                && !(m.Loai == SoatLoai.TenCongTrinh && (n.AnCongTrinh || n.CongTrinh.Trim().Length > 0))));
        }
        vm.SoatLines = Preflight.Lines(l);
    }
    string SoatTomTat()
    {
        int n = AllItems().Count(v => v.HasSoat);
        return (HasSoatTong ? $" · bảng tổng {_soatTong.Count} chỗ cần xem" : "") + (n > 0 ? $" · {n} mục có chỗ cần xem" : "");
    }
    void LogSoat()
    {
        if (HasSoatTong) { _main.AddLog("⚠ " + SoatTongTitle); foreach (var x in Preflight.Lines(_soatTong)) _main.AddLog("      • " + x); }
        foreach (var g in AllItems().Where(v => v.HasSoat).GroupBy(v => v.Source))
        {
            _main.AddLog($"⚠ {g.Key}: cần xem trước khi in");
            foreach (var x in g.SelectMany(v => v.SoatLines).Distinct()) _main.AddLog("      • " + x);
        }
    }

    void BuildTree(TongScanResult r)
    {
        var byRow = new Dictionary<int, TongNode>();
        foreach (var it in r.Items)
        {
            var vm = new TongItemVm(this, it);
            InitItem(vm, r);
            // chuỗi cha: "dòng␟STT␟nội dung␟giá trị" nối bằng ␞
            TongNode? parent = null;
            foreach (var part in (it.DongCha ?? "").Split('\u001e', StringSplitOptions.RemoveEmptyEntries))
            {
                var f = part.Split('\u001f');
                if (!int.TryParse(f[0], out int row)) continue;
                if (!byRow.TryGetValue(row, out var n))
                {
                    n = new TongNode { Parent = parent, Stt = f.ElementAtOrDefault(1) ?? "", Name = f.ElementAtOrDefault(2) ?? "", Value = f.ElementAtOrDefault(3) ?? "", OnCheckedAll = OnTreeChecked };
                    byRow[row] = n;
                    (parent?.Children ?? Roots).Add(n);
                }
                parent = n;
            }
            var leaf = new TongNode { Parent = parent, Item = vm, OnCheckedAll = OnTreeChecked };
            (parent?.Children ?? Roots).Add(leaf);
            _leafOf[vm] = leaf;
        }
        foreach (var n in Roots) n.RaiseAll();
    }
    readonly Dictionary<TongItemVm, TongNode> _leafOf = new();

    /// <summary>TongDefaults 7.1: sheet có trong file nguồn ∩ sheet mặc định; TB chỉ HM lắp đặt / thiết bị.</summary>
    void InitItem(TongItemVm vm, TongScanResult r)
    {
        var it = vm.Item;
        vm.Sheets.Clear();
        if (!it.HasJob) { vm.HmText = ""; vm.CanSel = false; vm.Status = "Không có link"; vm.SetOnSilently(false); return; }
        var job = r.Jobs.FirstOrDefault(j => j.Seq == it.Seq);
        _det.TryGetValue(it.DuongDan, out var d);
        int hm = job?.Hm ?? 0;
        if (d == null || d.Kind <= 0)
            vm.HmText = "File nguồn: không nhận diện được dự toán G8" + (d?.Error is { Length: > 0 } e ? " (" + e + ")" : "");
        else if (d.Kind == 1) vm.HmText = "File 1 hạng mục: " + (d.HangMuc.Count > 0 ? d.HangMuc[0] : Path.GetFileNameWithoutExtension(it.DuongDan));
        else vm.HmText = hm > 0 && hm <= d.HangMuc.Count ? $"Hạng mục {hm}/{d.HangMuc.Count}: {d.HangMuc[hm - 1]}" : $"Cả file ({d.HangMuc.Count} hạng mục)";
        vm.CanSel = it.ChonSheetDuoc && d != null && d.Kind > 0;
        vm.CotThem = d?.CotThem ?? Array.Empty<string>();
        if (!vm.CanSel) return;
        string tbName = d!.Kind == 2 ? (hm > 0 && hm <= d.HangMuc.Count ? d.HangMuc[hm - 1] : string.Join(" ", d.HangMuc.Where(DtWorkbook.HmIsTB)))
                                     : (d.HangMuc.Count > 0 ? d.HangMuc[0] : it.Ten);
        foreach (var def in DefaultSheets)
        {
            int k = def.Code;
            bool avail = d.Kind == 2 ? d.Ex2[k - 1] : d.Ex1[(k == 6 ? 8 : k) - 1];
            bool on = def.On && avail && (k != 6 || DtWorkbook.HmIsTB(tbName));
            vm.Sheets.Add(new SheetOption(k, SheetNames.SheetN[k], SheetNames.SheetNFull[k], avail, on, vm.SheetChanged));
        }
        vm.RaisePhanKhai();
    }

    void OnDefaultsChanged()
    {
        if (_scan == null) return;
        foreach (var vm in AllItems()) { bool on = vm.On; InitItem(vm, _scan); vm.SetOnSilently(on); vm.PreviewStale = true; }
        RefreshSoat();
        UpdateSelSummary();
    }

    /// <summary>Về mặc định cho mục đang chọn.</summary>
    public void ResetSelectedItem()
    {
        if (SelectedItem == null || _scan == null) return;
        bool on = SelectedItem.On; InitItem(SelectedItem, _scan); SelectedItem.SetOnSilently(on); SelectedItem.PreviewStale = true; RefreshSoat(SelectedItem);
    }

    /// <summary>Chép lựa chọn sheet + hướng của mục đang chọn sang mọi mục chọn sheet được (sheet nguồn không có thì bỏ).</summary>
    public void ApplySelectedToAll()
    {
        var src = SelectedItem;
        if (src == null || !src.CanSel) return;
        int n = 0;
        foreach (var vm in AllItems())
        {
            if (vm == src || !vm.CanSel) continue;
            var ordered = src.Sheets.Select(s => vm.Sheets.First(x => x.Code == s.Code)).ToList();
            vm.Sheets.Clear();
            foreach (var t in ordered)
            {
                var s = src.Sheets.First(x => x.Code == t.Code);
                vm.Sheets.Add(new SheetOption(t.Code, t.Short, t.Label, t.Exists, s.On, vm.SheetChanged) { Ori = s.Ori });
            }
            vm.PreviewStale = true; vm.RaisePhanKhai(); RefreshSoat(vm); n++;
        }
        _main.SetStatus($"Đã áp lựa chọn của mục {src.Seq} cho {n} mục khác.");
    }

    /// <summary>Đổi thứ tự sheet của mục đang chọn (d = -1 lên, +1 xuống).</summary>
    public void MoveItemSheet(SheetOption s, int d)
    {
        var it = SelectedItem; if (it == null) return;
        int i = it.Sheets.IndexOf(s), j = i + d;
        if (i < 0 || j < 0 || j >= it.Sheets.Count) return;
        it.Sheets.Move(i, j); it.SheetChanged();
    }

    /// <summary>Tick / bỏ mọi mục.</summary>
    public void CheckAll(bool on) { foreach (var vm in AllItems().Where(v => v.HasLink)) vm.SetOnSilently(on); foreach (var r in Roots) r.RaiseAll(); UpdateSelSummary(); }
    public void ExpandAll(bool on) { void W(TongNode n) { n.IsExpanded = on; foreach (var c in n.Children) W(c); } foreach (var r in Roots) W(r); }

    internal void OnItemChanged(TongItemVm vm)
    {
        if (_leafOf.TryGetValue(vm, out var leaf)) leaf.RaiseUp();
        RefreshSoat(vm);
        UpdateSelSummary();
        if (vm == SelectedItem && vm.PreviewPdfs.Count > 0 && vm.PreviewStale) Preview.Banner = "Đã đổi lựa chọn – bấm Xem trước để cập nhật bản in.";
    }
    void OnTreeChecked() { foreach (var r in Roots) r.RaiseAll(); UpdateSelSummary(); }

    void UpdateSelSummary()
    {
        var all = AllItems().Where(i => i.HasLink).ToList();
        SelSummary = all.Count == 0 ? "" : $"Đã chọn {all.Count(i => i.On)}/{all.Count} mục";
        RaiseButtons();
    }

    void MarkAllStale() { foreach (var i in AllItems()) { i.PreviewStale = true; i.RaisePhanKhai(); } }

    /// <summary>Đổi tên dự án / công trình chung: bản xem trước mọi mục hết hiệu lực.</summary>
    internal void NamesChanged()
    {
        MarkAllStale();
        RefreshSoat();
        if (SelectedItem is { } vm && vm.PreviewPdfs.Count > 0) Preview.Banner = "Đã đổi tên trên bản in – bấm Xem trước mục để cập nhật.";
    }

    /// <summary>Tên gốc (dự án, công trình) của file chi tiết thuộc mục đang chọn; null nếu không có.</summary>
    internal (string DuAn, string CongTrinh)? SelectedOriginalNames()
        => SelectedItem is { } it && _det.TryGetValue(it.FullPath, out var d) && d.Kind > 0 ? ((d.DuAn ?? "").Trim(), (d.CongTrinh ?? "").Trim()) : null;

    void ShowItemPreview()
    {
        var it = SelectedItem;
        if (it == null || _previewBusy) return;
        if (it.PreviewPdfs.Count > 0) { _ = Preview.OpenAsync(it.PreviewPdfs, it.Title); if (it.PreviewStale) Preview.Banner = "Đã đổi lựa chọn – bấm Xem trước để cập nhật bản in."; }
        else Preview.ShowMessage(it.Title, it.HasLink ? "Bấm Xem trước để tạo bản in thử của mục này." : "Mục này không có link sang file chi tiết.");
    }

    string RowSel(bool all)
    {
        var rs = new List<string>();
        foreach (var it in AllItems())
        {
            if (!it.HasLink) continue;
            if (all && !it.On) rs.Add(it.Seq + "=0");
            else if (it.CanSel) rs.Add(it.Seq + "=" + it.SelString());
        }
        return string.Join(";", rs);
    }

    InAnG8.Core.Tong.TongPrintSettings Settings()
    {
        // TongGlobalSel 7.1: sheet mặc định đang tick → sel1 (TB = 8) / selN
        var on = DefaultSheets.Where(s => s.On).Select(s => s.Code).ToList();
        return new TongPrintSettings
        {
            Sel1 = string.Join(",", on.Select(k => k == 6 ? 8 : k)),
            SelN = string.Join(",", on),
            TongCot = _tongCot,
            Paper = Paper,
            TenDuAn = _main.Names.DuAn.Trim(),
            TenCongTrinh = _main.Names.CongTrinh.Trim(),
            AnDuAn = _main.Names.AnDuAn,
            AnCongTrinh = _main.Names.AnCongTrinh,
            TieuDeKL = _main.Names.TieuDeKL,
            AnSoHM = _main.Names.AnSoHM,
            CotThemCT = _main.Names.CotThemCT,
            AnMaHieuCT = _main.Names.AnMaHieuCT,
        };
    }

    // ================================================================
    //  Xem trước / xuất
    // ================================================================

    /// <summary>Xem trước mục đang chọn (APP_TongOne): in đúng như xuất thật nhưng chỉ mục này, vào thư mục tạm.</summary>
    public async Task PreviewSelectedAsync()
    {
        var it = SelectedItem;
        if (it == null || !it.HasLink || _busy || _previewBusy) return;
        PreviewBusy = true;
        Preview.ShowLoading(it.Title, "Đang tạo bản xem trước…");
        _main.SetStatus("Đang tạo bản xem trước mục " + it.Seq);
        try
        {
            var dir = Path.Combine(Path.GetTempPath(), "InAnG8", "xem", Guid.NewGuid().ToString("N")[..8]);
            var opt = new TongOptions { SheetName = _sumSheet?.Name ?? "", OutFolder = dir, CanOpen = CanOpen, RowSel = it.CanSel ? it.Seq + "=" + it.SelString() : "" };
            var s = Settings(); var sum = _sumPath; int seq = it.Seq;
            var res = await _main.Worker.Run(h => TongPrinter.RunOne(sum, seq, opt, s, h));
            var pdfs = res.Scan.Jobs.Where(j => j.Seq == seq && j.Done).Select(j => j.OutPdf).Distinct(StringComparer.OrdinalIgnoreCase).ToList();
            foreach (var w in res.Warnings) _main.AddLog("   " + w);
            if (pdfs.Count == 0)
            {
                var note = res.Scan.Jobs.Where(j => j.Seq == seq).Select(j => j.Note).FirstOrDefault(n => n.Length > 0) ?? res.Report;
                Preview.ShowMessage(it.Title, "Không tạo được bản in: " + note);
                return;
            }
            it.PreviewPdfs = pdfs; it.PreviewStale = false;
            if (SelectedItem == it) await Preview.OpenAsync(pdfs, it.Title);
            _main.SetStatus($"Xem trước xong ({res.Elapsed.TotalSeconds.ToString("0.0", InAnG8.Core.VnSo.Vn)} s): mục {seq}");
        }
        catch (Exception e) { Preview.ShowMessage(it.Title, "Lỗi: " + e.Message); _main.AddLog("Xem trước LỖI mục " + it.Seq + ": " + e); }
        finally { PreviewBusy = false; }
    }

    /// <summary>Xuất mọi mục đang tick (APP_Tong): PDF theo cây thư mục 7.1 + _THU_TU_XUAT.txt + BAO_CAO_XUAT_*.txt.</summary>
    public async Task ExportAsync()
    {
        if (!CanExport) return;
        Busy = true;
        _cts = new CancellationTokenSource();
        var ct = _cts.Token;
        var opt = new TongOptions { SheetName = _sumSheet?.Name ?? "", OutFolder = FullOut(), CanOpen = CanOpen, RowSel = RowSel(true) };
        var s = Settings(); var sum = _sumPath;
        var popt = SaveXls.ToPrintOptions();
        int nFiles = _scan?.Files.Count ?? 1;
        _main.BeginProgress(Math.Max(1, nFiles));
        _main.AddLog("===== Bắt đầu xuất theo file tổng: " + Path.GetFileName(sum) + " =====");
        var prog = new Progress<TongProgress>(p => { _main.AddLog(p.Message); if (p.Index > 0) { _main.StepProgress(p.Index); _main.SetStatusOnly(p.Message.Trim()); } });
        try
        {
            var res = await _main.Worker.Run(h => TongPrinter.Run(sum, opt, s, h, popt, prog, ct));
            foreach (var x in res.Xls) _main.AddLog("   Excel: " + x);
            Report = res.Report; ReportFile = res.ReportFile;
            foreach (var w in res.Warnings) _main.AddLog("   " + w);
            foreach (var j in res.Scan.Jobs)
            {
                var vm = AllItems().FirstOrDefault(v => v.Seq == j.Seq);
                if (vm == null || !vm.HasLink) continue;
                vm.Status = j.Done ? "Đã xuất" : j.Skip ? "" : j.Note.Length > 0 ? "Lỗi: " + j.Note : vm.Status;
            }
            var msg = (res.Canceled ? "Đã dừng. " : "Hoàn tất. ") + $"{res.Exported} mục đã xuất"
                      + (res.Warnings.Count(w => w.Contains(InAnG8.Core.Plan.HostLog.ClipPrefix)) is > 0 and var nCat ? $", {nCat} PDF còn chữ bị cắt (xem nhật ký)" : "")
                      + (res.Xls.Count > 0 ? $", lưu {res.Xls.Count} file Excel đã sửa" : "") + $" – {res.Elapsed.TotalSeconds:0} s.";
            _main.AddLog("===== " + msg + (ReportFile.Length > 0 ? "  Báo cáo: " + ReportFile : ""));
            _main.SetStatus(msg);
            if (_openFolder && res.Exported > 0) MainViewModel.OpenFolder(res.Scan.OutFolder);
        }
        catch (Exception e) { _main.AddLog("Xuất LỖI: " + e); _main.SetStatus("Xuất lỗi: " + e.Message); }
        finally { _main.EndProgress(); Busy = false; _cts.Dispose(); _cts = null; }
    }

    public void Stop() => _cts?.Cancel();

    string FullOut() { var o = _outFolder.Trim(); return o.Length > 0 ? Path.GetFullPath(o) : ""; }

    /// <summary>Mở file báo cáo lần xuất gần nhất.</summary>
    public void OpenReport() { if (File.Exists(_reportFile)) MainViewModel.OpenFile(_reportFile); }
}
