using System;
using System.Collections.Generic;
using System.Collections.ObjectModel;
using System.IO;
using System.Linq;
using System.Threading;
using System.Threading.Tasks;
using InAnG8.App.Services;
using InAnG8.Core.Check;
using InAnG8.Core.Detect;
using InAnG8.Core.Plan;

namespace InAnG8.App.ViewModels;

/// <summary>Tab 1 "In file / thư mục" (chuyển phần lõi tab 1 của 7.1: nhận diện, chọn sheet, xem trước, xuất).</summary>
public sealed class Tab1ViewModel : VmBase
{
    readonly MainViewModel _main;
    FileEntry? _selected;
    string _outFolder = "";
    bool _ghep, _tenHm, _tongCot, _openFolder = true, _exporting, _previewBusy;
    string _exportText = "Xuất PDF";
    CancellationTokenSource? _cts;

    internal Tab1ViewModel(MainViewModel main) { _main = main; }

    /// <summary>Danh sách file (nút gốc của cây; file nhiều HM có nút con = <see cref="FileEntry.Hms"/>).</summary>
    public ObservableCollection<FileEntry> Files { get; } = new();
    /// <summary>File đang chọn trên cây → hiện vùng tùy chọn (1 HM: <see cref="FileEntry.Sheets1"/>; nhiều HM: lưới + thứ tự).</summary>
    public FileEntry? Selected { get => _selected; set { if (Set(ref _selected, value)) { Raise(nameof(HasSelected)); ShowStalePreview(); Names.RefreshHint(); } } }
    /// <summary>Tên trên bản in dùng chung 2 tab.</summary>
    public NamesViewModel Names => _main.Names;
    public bool HasSelected => _selected != null;

    /// <summary>Thư mục lưu PDF ("" = cạnh file gốc).</summary>
    public string OutFolder { get => _outFolder; set => Set(ref _outFolder, value ?? ""); }
    /// <summary>File nhiều HM: true = ghép 1 PDF, false = mỗi HM 1 PDF (mặc định 7.1: tách).</summary>
    public bool Ghep { get => _ghep; set { if (Set(ref _ghep, value)) { Raise(nameof(Tach)); MarkAllStale(); } } }
    public bool Tach { get => !_ghep; set => Ghep = !value; }
    /// <summary>Tên PDF kèm tên hạng mục.</summary>
    public bool TenHM { get => _tenHm; set => Set(ref _tenHm, value); }
    /// <summary>Giá tổng hợp in cột Tổng cộng.</summary>
    public bool TongCot { get => _tongCot; set { if (Set(ref _tongCot, value)) MarkAllStale(); } }
    int _paperIndex;
    /// <summary>Khổ giấy cho ComboBox: "A4" (mặc định, như 7.1) / "A3".</summary>
    public string[] PaperChoices { get; } = { "A4", "A3" };
    /// <summary>0 = A4, 1 = A3. Đổi → bản xem trước cũ hết hiệu lực.</summary>
    public int PaperIndex { get => _paperIndex; set { if (value is 0 or 1 && Set(ref _paperIndex, value)) { Raise(nameof(Paper)); MarkAllStale(); } } }
    /// <summary>Khổ giấy đang chọn ("A4" / "A3").</summary>
    public string Paper => _paperIndex == 1 ? "A3" : "A4";
    /// <summary>Mở thư mục PDF sau khi xuất xong.</summary>
    public bool OpenFolderAfter { get => _openFolder; set => Set(ref _openFolder, value); }
    /// <summary>Lưu file Excel đã sửa khi in + nơi lưu.</summary>
    public XlsSaveOption SaveXls { get; } = new("tab1");

    public bool Exporting { get => _exporting; private set { if (Set(ref _exporting, value)) RaiseButtons(); } }
    public bool PreviewBusy { get => _previewBusy; private set { if (Set(ref _previewBusy, value)) RaiseButtons(); } }
    /// <summary>Nút Xuất bật khi có ít nhất 1 file sẽ xuất và không bận.</summary>
    public bool CanExport => !_exporting && Files.Any(f => f.WillExport);
    public bool CanPreview => !_exporting && !_previewBusy && _selected is { Kind: > 0 };
    /// <summary>Chữ trên nút Xuất: "Xuất PDF (3 file)".</summary>
    public string ExportText { get => _exportText; private set => Set(ref _exportText, value); }

    public PreviewViewModel Preview { get; } = new();

    // ================================================================
    //  Danh sách file
    // ================================================================

    /// <summary>Thêm file / thư mục (thư mục: lấy *.xls, *.xlsx, *.xlsm ở cấp đầu, bỏ file tạm ~$). Nhận diện chạy nền.</summary>
    public async Task AddPathsAsync(IEnumerable<string> paths)
    {
        var list = new List<string>();
        foreach (var p0 in paths)
        {
            var p = Path.GetFullPath(p0);
            if (Directory.Exists(p))
                list.AddRange(Directory.EnumerateFiles(p).Where(IsExcel).OrderBy(x => x, StringComparer.CurrentCultureIgnoreCase));
            else if (File.Exists(p) && IsExcel(p)) list.Add(p);
        }
        var added = new List<FileEntry>();
        foreach (var p in list)
        {
            if (Files.Any(f => string.Equals(f.Path, p, StringComparison.OrdinalIgnoreCase))) continue;
            var fe = new FileEntry(p) { Owner = this };
            Files.Add(fe); added.Add(fe);
        }
        if (added.Count == 0) { _main.SetStatus("Không có file Excel mới để thêm."); return; }
        Selected ??= added[0];
        _main.SetStatus($"Đang nhận diện {added.Count} file…");
        foreach (var fe in added)
        {
            var (d, soat, luc) = await Task.Run(() => DocVaSoat(fe.Path));
            fe.SetDetect(d);
            fe.SetSoat(soat, luc);
            LogSoat(fe);
            if (d.Kind == 0) _main.AddLog("Bỏ qua (không phải dự toán G8): " + fe.Name + (d.Error is { Length: > 0 } ? " – " + d.Error : ""));
        }
        Recount();
        Names.Refresh();
        Raise(nameof(CanPreview));
        int ok = added.Count(f => f.Kind > 0), canXem = added.Count(f => f.HasSoat);
        _main.SetStatus($"Đã nhận diện {added.Count} file: {ok} file dự toán" + (ok < added.Count ? $", {added.Count - ok} file bỏ qua" : "") + (canXem > 0 ? $", {canXem} file có chỗ cần xem trước khi in." : "."));
    }

    // ---- INAN-F27: soát trước khi in ----
    static (DetectResult, List<SoatMuc>, DateTime) DocVaSoat(string path)
    {
        DateTime luc = default; DtWorkbook wb;
        try { luc = File.GetLastWriteTimeUtc(path); wb = DtWorkbook.Open(path); }
        catch { return (DuToanDetector.Detect(path), new(), luc); }
        var d = DuToanDetector.Detect(wb);
        return (d, Soat(wb, d), luc);
    }
    /// <summary>Soát hỏng thì coi như không có gì để báo – không được cản việc in.</summary>
    internal static List<SoatMuc> Soat(DtWorkbook wb, DetectResult d) { try { return Preflight.Run(wb, d); } catch { return new(); } }
    void LogSoat(FileEntry f)
    {
        if (!f.HasSoat) return;
        _main.AddLog($"⚠ {f.Name}: {f.SoatLines.Count} chỗ cần xem trước khi in");
        foreach (var x in f.SoatLines) _main.AddLog("      • " + x);
    }

    /// <summary>Nút «Soát lại»: đọc lại file (đã sửa và LƯU trong Excel).</summary>
    public async Task RecheckSelectedAsync()
    {
        if (_selected is not { Kind: > 0 } f || _exporting) return;
        if (!await RecheckAsync(f)) { _main.SetStatus("Không đọc lại được file: " + f.Name); return; }
        LogSoat(f);
        _main.SetStatus(f.HasSoat ? $"Soát lại {f.Name}: còn {f.SoatLines.Count} chỗ cần xem." : $"Soát lại {f.Name}: không còn chỗ nào cần xem.");
    }
    static async Task<bool> RecheckAsync(FileEntry f)
    {
        try
        {
            var (l, luc) = await Task.Run(() => { var t = File.GetLastWriteTimeUtc(f.Path); return (Soat(DtWorkbook.Open(f.Path), f.Det!), t); });
            f.SetSoat(l, luc);
            return true;
        }
        catch { return false; }
    }

    static bool IsExcel(string p)
    {
        var n = Path.GetFileName(p);
        if (n.StartsWith("~$")) return false;
        var e = Path.GetExtension(p).ToLowerInvariant();
        return e is ".xls" or ".xlsx" or ".xlsm";
    }

    /// <summary>Bỏ file đang chọn khỏi danh sách.</summary>
    public void RemoveSelected()
    {
        if (_selected == null || _exporting) return;
        int i = Files.IndexOf(_selected);
        Files.Remove(_selected);
        Selected = Files.Count == 0 ? null : Files[Math.Min(i, Files.Count - 1)];
        Recount();
        Names.Refresh();
    }

    public void ClearAll()
    {
        if (_exporting) return;
        Files.Clear(); Selected = null; Recount(); Names.Refresh();
        Preview.ShowMessage("Xem trước", "Chọn một file rồi bấm Xem trước.");
    }

    internal void Recount()
    {
        int n = Files.Count(f => f.WillExport);
        ExportText = n > 0 ? $"Xuất PDF ({n} file)" : "Xuất PDF";
        RaiseButtons();
        if (_selected != null && _selected.PreviewStale && _selected.PreviewPdfs.Count > 0 && Preview.Title == Title(_selected))
            Preview.Banner = "Đã đổi lựa chọn – bấm Xem trước để cập nhật bản in.";
    }

    void MarkAllStale() { foreach (var f in Files) f.PreviewStale = true; Recount(); }

    /// <summary>Đổi tên chung (f = null): mọi file vẽ lại tên + bản xem trước cũ hết hiệu lực.</summary>
    internal void NamesChanged(FileEntry? f)
    {
        foreach (var x in f == null ? Files.ToList() : new List<FileEntry> { f }) { x.RaiseNames(); x.PreviewStale = true; }
        Recount();
    }
    void RaiseButtons() { Raise(nameof(CanExport)); Raise(nameof(CanPreview)); }
    static string Title(FileEntry f) => f.Name;

    void ShowStalePreview()
    {
        Raise(nameof(CanPreview));
        var f = _selected;
        if (f == null || _previewBusy) return;
        if (f.PreviewPdfs.Count > 0) { _ = Preview.OpenAsync(f.PreviewPdfs, Title(f)); if (f.PreviewStale) Preview.Banner = "Đã đổi lựa chọn – bấm Xem trước để cập nhật bản in."; }
        else Preview.ShowMessage(Title(f), f.Kind > 0 ? "Bấm Xem trước để tạo bản in thử của file này." : f.KindText);
    }

    // ================================================================
    //  Xem trước / xuất
    // ================================================================

    PlanSettings SettingsFor(FileEntry f, string outFolder, bool preview) => new()
    {
        Sel1 = f.Kind == 1 ? f.Sel1String() : "1,2,3,4,5",
        SelN = f.Kind == 2 ? f.OrderNString() : "6,1,2,3,5",
        CustN = f.Kind == 2 ? f.CustNString(preview) : "",
        Ghep = preview ? false : _ghep,
        TenHM = preview ? true : _tenHm,
        TongCot = _tongCot,
        Paper = Paper,
        OutFolder = outFolder,
        TenDuAn = f.EffDuAn,
        TenCongTrinh = f.EffCongTrinh,
        AnDuAn = _main.Names.AnDuAn,
        AnCongTrinh = _main.Names.AnCongTrinh,
        TieuDeKL = _main.Names.TieuDeKL,
        AnSoHM = _main.Names.AnSoHM,
        CotThemCT = _main.Names.CotThemCT,
        AnMaHieuCT = _main.Names.AnMaHieuCT,
        HmRename = f.HmRenameList(),
    };

    /// <summary>Xem trước file đang chọn: in thử vào thư mục tạm (file nhiều HM: mỗi HM 1 PDF, kể cả HM đang bỏ tick).</summary>
    public async Task PreviewSelectedAsync()
    {
        var f = _selected;
        if (f == null || f.Kind <= 0 || _exporting || _previewBusy) return;
        PreviewBusy = true;
        Preview.ShowLoading(Title(f), "Đang tạo bản xem trước…");
        _main.SetStatus("Đang tạo bản xem trước: " + f.Name);
        try
        {
            var dir = Path.Combine(Path.GetTempPath(), "InAnG8", "xem", Guid.NewGuid().ToString("N")[..8]);
            Directory.CreateDirectory(dir);
            var s = SettingsFor(f, dir, preview: true);
            var (plan, msg) = await Task.Run(() => new DuToanPlanner().Build(f.Path, s));
            if (plan == null) { Preview.ShowMessage(Title(f), "Không tạo được bản in: " + msg); _main.AddLog("Xem trước LỖI " + f.Name + ": " + msg); return; }
            var r = await _main.Worker.Run(h => h.Print(plan));
            foreach (var w in r.Warnings) _main.AddLog("   " + w);
            if (!r.Ok) { Preview.ShowMessage(Title(f), r.UserMessage ?? "Lỗi in."); _main.AddLog("Xem trước LỖI " + f.Name + ": " + r.UserMessage); return; }
            f.PreviewPdfs = r.Pdfs.ToList(); f.PreviewStale = false;
            if (_selected == f) await Preview.OpenAsync(f.PreviewPdfs, Title(f));
            _main.SetStatus($"Xem trước xong ({r.Elapsed.TotalSeconds.ToString("0.0", InAnG8.Core.VnSo.Vn)} s): {f.Name}");
        }
        catch (Exception e) { Preview.ShowMessage(Title(f), "Lỗi: " + e.Message); _main.AddLog("Xem trước LỖI " + f.Name + ": " + e); }
        finally { PreviewBusy = false; }
    }

    /// <summary>Xuất PDF mọi file đang tick (như StartExport 7.1). Dừng bằng <see cref="Stop"/> (dừng sau file đang in).</summary>
    public async Task ExportAsync()
    {
        var list = Files.Where(f => f.WillExport).ToList();
        if (list.Count == 0 || _exporting) return;
        var outF = _outFolder.Trim();
        if (outF.Length > 0) outF = Path.GetFullPath(outF);
        if (outF.Length > 0 && !Directory.Exists(outF))
        {
            try { Directory.CreateDirectory(outF); }
            catch { _main.SetStatus("Không tạo được thư mục lưu: " + outF); return; }
        }
        Exporting = true;
        _cts = new CancellationTokenSource();
        var ct = _cts.Token;
        _main.BeginProgress(list.Count);
        _main.AddLog($"===== Bắt đầu xuất PDF {list.Count} file =====");
        int ok = 0, bad = 0, done = 0, nXls = 0, nCat = 0, nXem = 0;
        var popt = SaveXls.ToPrintOptions();
        var sw = System.Diagnostics.Stopwatch.StartNew();
        foreach (var f in list)
        {
            if (ct.IsCancellationRequested) break;
            _main.SetStatusOnly($"Đang xuất {done + 1}/{list.Count}: {f.Name}");
            f.Status = "Đang xuất…";
            if (File.GetLastWriteTimeUtc(f.Path) != f.SoatLuc) await RecheckAsync(f);   // file đã lưu lại sau lần soát trước
            if (f.HasSoat) { nXem++; LogSoat(f); }
            var s = SettingsFor(f, outF, preview: false);
            string line;
            try
            {
                var (plan, msg) = await Task.Run(() => new DuToanPlanner().Build(f.Path, s));
                if (plan == null) { bad++; line = "LỖI  " + f.Name + " → " + msg; f.Status = "Lỗi xuất"; }
                else
                {
                    var r = await _main.Worker.Run(h => h.Print(plan, popt, ct));
                    if (r.Xls is { Count: > 0 }) { nXls += r.Xls.Count; foreach (var x in r.Xls) _main.AddLog("      Excel: " + x); }
                    bool cat = r.Warnings.Any(w => w.StartsWith(HostLog.ClipPrefix)); if (cat) nCat++;
                    if (r.Ok) { ok++; f.Status = cat ? "Đã xuất – còn chữ bị cắt" : "Đã xuất"; line = "OK   " + f.Name + " → " + string.Join(", ", r.Pdfs.Select(Path.GetFileName)); }
                    else { bad++; f.Status = r.UserMessage == "Đã hủy." ? "Đã dừng" : "Lỗi xuất"; line = "LỖI  " + f.Name + " → " + r.UserMessage; }
                    foreach (var w in r.Warnings) _main.AddLog("      " + (w.StartsWith(HostLog.HashPrefix) ? "### " + w[HostLog.HashPrefix.Length..] : w));
                }
            }
            catch (Exception e) { bad++; f.Status = "Lỗi xuất"; line = "LỖI  " + f.Name + " → " + e.Message; }
            done++;
            _main.AddLog($"[{done}/{list.Count}] " + line);
            _main.StepProgress(done);
        }
        bool stopped = ct.IsCancellationRequested;
        var sum = (stopped ? "Đã dừng. " : "Hoàn tất. ") + ok + " file thành công" + (bad > 0 ? ", " + bad + " file lỗi (xem nhật ký)" : "")
                  + (nCat > 0 ? $", {nCat} file còn chữ bị cắt (xem nhật ký)" : "")
                  + (nXem > 0 ? $", {nXem} file có chỗ cần xem (xem nhật ký)" : "")
                  + (nXls > 0 ? $", lưu {nXls} file Excel đã sửa" : "")
                  + $" – {sw.Elapsed.TotalSeconds:0} s.";
        _main.AddLog("===== " + sum);
        _main.SetStatus(sum);
        _main.EndProgress();
        Exporting = false;
        _cts.Dispose(); _cts = null;
        if (_openFolder && ok > 0)
            MainViewModel.OpenFolder(outF.Length > 0 ? outF : Path.GetDirectoryName(list[0].Path)!);
    }

    /// <summary>Dừng xuất (file đang in dở bị hủy, các file sau không in).</summary>
    public void Stop() => _cts?.Cancel();
}
