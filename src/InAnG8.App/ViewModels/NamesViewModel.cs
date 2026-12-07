using System;
using System.Collections.Generic;
using System.Collections.ObjectModel;
using System.IO;
using System.Linq;
using System.Text;

namespace InAnG8.App.ViewModels;

/// <summary>Một nhóm tên GỐC giống nhau giữa các file (bảng «Tên khác nhau giữa các file», như NameGroup 7.1).</summary>
public sealed class NameGroup
{
    readonly NamesViewModel _owner;
    internal NameGroup(NamesViewModel owner, int what, string value, List<FileEntry> files)
    { _owner = owner; What = what; Value = value; Files = files; }

    /// <summary>1 = dự án, 2 = công trình.</summary>
    public int What { get; }
    /// <summary>"Dự án" / "Công trình".</summary>
    public string WhatText => What == 1 ? "Dự án" : "Công trình";
    /// <summary>Tên gốc trong file ("" = file không ghi tên).</summary>
    public string Value { get; }
    /// <summary>Tên để hiện: tên gốc hoặc "(file không ghi tên)".</summary>
    public string ValueText => Value.Length > 0 ? Value : "(file không ghi tên)";
    public bool HasValue => Value.Length > 0;
    public IReadOnlyList<FileEntry> Files { get; }
    public int Count => Files.Count;
    /// <summary>"4 file".</summary>
    public string CountText => Count + " file";
    /// <summary>Tên các file, mỗi dòng một file.</summary>
    public string FilesText => string.Join("\n", Files.Select(f => f.Name));
    /// <summary>Nút «Dùng tên này cho tất cả»: gán vào ô tên chung (dự án hoặc công trình).</summary>
    public void UseForAll() => _owner.UseForAll(this);
    /// <summary>Bấm tên 1 file trong nhóm: chuyển tab 1 và chọn file đó trên cây.</summary>
    public void SelectFile(FileEntry f) => _owner.SelectFile(f);
}

/// <summary>
/// «Tên trên bản in» dùng chung 2 tab (FR-027, như mục D HOP_DONG_UI 7.1): tên dự án / công trình chung cho mọi file
/// và tab file tổng ("" = giữ tên trong từng file); bảng tên gốc lệch giữa các file. Ghi đè riêng từng file và đổi tên
/// hạng mục nằm ở <see cref="FileEntry"/> / <see cref="HmEntry"/>. Chỉ đổi trên bản in, không sửa file gốc.
/// Lưu ở <c>%APPDATA%\InAnG8\ten_tren_ban_in.txt</c>; lần đầu (chưa có tệp) lấy từ <c>caidat.txt</c> của 7.1 (FR-024).
/// </summary>
public sealed class NamesViewModel : VmBase
{
    readonly MainViewModel _main;
    readonly string _path;
    string _duAn = "", _congTrinh = "";
    bool _loading;

    internal NamesViewModel(MainViewModel main, string? appDataDir = null)
    {
        _main = main;
        var dir = appDataDir ?? Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.ApplicationData), "InAnG8");
        _path = Path.Combine(dir, "ten_tren_ban_in.txt");
        _loading = true;
        try
        {
            var src = File.Exists(_path) ? _path : Path.Combine(dir, "caidat.txt");
            if (File.Exists(src))
            {
                foreach (var l in File.ReadAllLines(src, Encoding.UTF8))
                {
                    int i = l.IndexOf('='); if (i < 0) continue;
                    var k = l[..i].Trim().TrimStart('﻿'); var v = l[(i + 1)..].Trim();
                    if (k == "ten_duan") DuAn = v;
                    else if (k == "ten_congtrinh") CongTrinh = v;
                }
                if (src != _path && (DuAn.Length > 0 || CongTrinh.Length > 0)) FromV71 = true;
            }
        }
        catch { }
        _loading = false;
    }

    /// <summary>Tên lấy từ cài đặt của 7.1 ở lần chạy đầu (để View có thể nhắc người dùng).</summary>
    public bool FromV71 { get; }

    /// <summary>Tên dự án chung ("" = giữ tên trong từng file). Đổi → mọi bản xem trước cũ hết hiệu lực, lưu cài đặt.</summary>
    public string DuAn { get => _duAn; set { if (Set(ref _duAn, Clean(value))) Changed(); } }
    /// <summary>Tên công trình chung ("" = giữ tên trong từng file).</summary>
    public string CongTrinh { get => _congTrinh; set { if (Set(ref _congTrinh, Clean(value))) Changed(); } }
    public bool HasGlobal => _duAn.Trim().Length > 0 || _congTrinh.Trim().Length > 0;

    /// <summary>Chữ mờ trong ô Dự án khi trống: "Đang in theo file: …" (file đang chọn) hoặc "Để trống = giữ tên trong từng file".</summary>
    public string DuAnHint => Hint(CurrentOriginal(1));
    public string CongTrinhHint => Hint(CurrentOriginal(2));
    /// <summary>Dòng nhắc dưới thanh tên.</summary>
    public string NoteText => "Chỉ đổi tên trên bản in (PDF), không sửa file gốc. Để trống = giữ tên trong từng file.";

    static string Hint(string goc) => goc.Length > 0 ? "Đang in theo file: " + goc : "Để trống = giữ tên trong từng file";
    static string Clean(string? s) => (s ?? "").Replace('\r', ' ').Replace('\n', ' ');

    /// <summary>Nút «Lấy từ file đang chọn»: điền tên gốc của file đang chọn vào 2 ô.</summary>
    public void TakeFromSelected()
    {
        var a = CurrentOriginal(1); var b = CurrentOriginal(2);
        if (a.Length == 0 && b.Length == 0) { _main.SetStatus("File đang chọn không ghi tên dự án / công trình."); return; }
        DuAn = a; CongTrinh = b;
    }
    public bool CanTakeFromSelected => CurrentOriginal(1).Length > 0 || CurrentOriginal(2).Length > 0;
    /// <summary>Nút «Xoá»: về trống (giữ tên trong từng file).</summary>
    public void Clear() { DuAn = ""; CongTrinh = ""; }

    // ---------------- bảng tên lệch ----------------
    /// <summary>Các nhóm tên gốc (chỉ loại nào có ≥ 2 tên khác nhau giữa các file đã nhận diện), nhóm đông file trước.</summary>
    public ObservableCollection<NameGroup> Conflicts { get; } = new();
    public bool HasConflicts => Conflicts.Count > 0;
    /// <summary>Số file dính lệch tên (dự án hoặc công trình).</summary>
    public int ConflictFileCount => Conflicts.SelectMany(g => g.Files).Distinct().Count();
    /// <summary>"Lệch tên: 7 file" ("" khi không lệch).</summary>
    public string ConflictText => HasConflicts ? $"Lệch tên: {ConflictFileCount} file" : "";
    /// <summary>Tóm tắt cho đầu bảng: "Dự án: 2 tên khác nhau · Công trình: 3 tên khác nhau".</summary>
    public string ConflictSummary => string.Join(" · ", new[] { 1, 2 }
        .Select(w => (w, n: Conflicts.Count(g => g.What == w))).Where(x => x.n > 0)
        .Select(x => (x.w == 1 ? "Dự án" : "Công trình") + $": {x.n} tên khác nhau"));

    /// <summary>Tính lại bảng lệch + chữ gợi ý (Tab 1 gọi sau nhận diện / bỏ file / đổi file đang chọn).</summary>
    internal void Refresh()
    {
        Conflicts.Clear();
        var files = _main.Tab1.Files.Where(f => f.Kind > 0).ToList();
        for (int w = 1; w <= 2; w++)
        {
            var g = new List<(string V, List<FileEntry> F)>();
            foreach (var f in files)
            {
                var v = (w == 1 ? f.DuAnGoc : f.CongTrinhGoc).Trim();
                int i = g.FindIndex(x => string.Equals(x.V, v, StringComparison.CurrentCultureIgnoreCase));
                if (i < 0) g.Add((v, new List<FileEntry> { f })); else g[i].F.Add(f);
            }
            if (g.Count >= 2)
                foreach (var x in g.OrderByDescending(x => x.F.Count)) Conflicts.Add(new NameGroup(this, w, x.V, x.F));
        }
        Raise(nameof(HasConflicts)); Raise(nameof(ConflictFileCount)); Raise(nameof(ConflictText)); Raise(nameof(ConflictSummary));
        RefreshHint();
    }

    internal void RefreshHint()
    {
        Raise(nameof(DuAnHint)); Raise(nameof(CongTrinhHint)); Raise(nameof(CanTakeFromSelected));
    }

    internal void UseForAll(NameGroup g)
    {
        if (g.What == 1) DuAn = g.Value; else CongTrinh = g.Value;
        _main.SetStatus($"Tên {g.WhatText.ToLowerInvariant()} chung: " + (g.Value.Length > 0 ? g.Value : "(trống – giữ tên từng file)"));
    }

    internal void SelectFile(FileEntry f)
    {
        _main.TabIndex = 0;
        _main.Tab1.Selected = f;
    }

    // tên gốc của file đang chọn: tab 1 = file chọn trên cây; tab 2 = file chi tiết của mục đang chọn
    string CurrentOriginal(int what)
    {
        if (_main.TabIndex == 1 && _main.Tab2.SelectedOriginalNames() is { } t) return what == 1 ? t.DuAn : t.CongTrinh;
        var f = _main.Tab1.Selected;
        return f == null || f.Kind <= 0 ? "" : (what == 1 ? f.DuAnGoc : f.CongTrinhGoc).Trim();
    }

    void Changed()
    {
        Raise(nameof(HasGlobal));
        if (_loading) return;
        _main.Tab1.NamesChanged(null);
        _main.Tab2.NamesChanged();
        Save();
    }

    void Save()
    {
        try
        {
            Directory.CreateDirectory(Path.GetDirectoryName(_path)!);
            File.WriteAllLines(_path, new[] { "ten_duan=" + _duAn.Trim(), "ten_congtrinh=" + _congTrinh.Trim() }, new UTF8Encoding(false));
        }
        catch { }
    }
}
