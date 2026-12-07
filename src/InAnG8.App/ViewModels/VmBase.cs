using System.Collections.Generic;
using System.ComponentModel;
using System.Runtime.CompilerServices;

namespace InAnG8.App.ViewModels;

/// <summary>Lớp gốc ViewModel: báo đổi thuộc tính cho binding Avalonia.</summary>
public abstract class VmBase : INotifyPropertyChanged
{
    public event PropertyChangedEventHandler? PropertyChanged;

    protected bool Set<T>(ref T field, T value, [CallerMemberName] string? name = null)
    {
        if (EqualityComparer<T>.Default.Equals(field, value)) return false;
        field = value;
        Raise(name);
        return true;
    }

    protected void Raise([CallerMemberName] string? name = null) =>
        PropertyChanged?.Invoke(this, new PropertyChangedEventArgs(name));
}

/// <summary>Tên sheet như 7.1 (mã 1 HM: 1 THKP … 8 TB; mã nhiều HM: 1 THKP … 6 TB).</summary>
public static class SheetNames
{
    public static readonly string[] Sheet1 = { "", "THKP hạng mục", "Giá tổng hợp", "Đơn giá chi tiết", "Công trình", "Giá tháng", "Tổng hợp vật tư", "TH chi phí XD", "TH chi phí TB" };
    public static readonly string[] Short1 = { "", "THKP", "GTH", "ĐGCT", "CT", "GT", "THVT", "THXD", "TB" };
    public static readonly string[] SheetN = { "", "THKP", "GTH", "ĐGCT", "CT", "GT", "TB" };
    public static readonly string[] SheetNFull = { "", "THKP hạng mục", "Giá tổng hợp", "Đơn giá chi tiết", "Công trình", "Giá tháng", "TH chi phí TB" };
    /// <summary>Hướng mặc định theo mã nhiều HM: THKP, GTH, TB ngang; còn lại dọc (1 dọc, 2 ngang).</summary>
    public static int DefOriN(int k) => k == 1 || k == 2 || k == 6 ? 2 : 1;
}

/// <summary>
/// Một sheet trong danh sách chọn (tab 1: sheet file 1 HM / thứ tự sheet file nhiều HM / ô lưới HM × sheet;
/// tab 2: sheet của 1 mục file tổng). <see cref="Ori"/> chỉ dùng ở tab 2.
/// </summary>
public sealed class SheetOption : VmBase
{
    readonly System.Action? _changed;
    bool _on;
    int _ori;

    public SheetOption(int code, string shortName, string label, bool exists, bool on, System.Action? changed = null)
    {
        Code = code; Short = shortName; Label = label; Exists = exists; _on = on && exists; _changed = changed;
    }

    /// <summary>Mã sheet (xem <see cref="SheetNames"/>).</summary>
    public int Code { get; }
    /// <summary>Tên ngắn: THKP, GTH, ĐGCT…</summary>
    public string Short { get; }
    /// <summary>Tên đầy đủ hiển thị.</summary>
    public string Label { get; }
    /// <summary>File có sheet này không (không có → ô tick bị khóa).</summary>
    public bool Exists { get; }
    /// <summary>Có in sheet này.</summary>
    public bool On { get => _on; set { if (Set(ref _on, value && Exists)) _changed?.Invoke(); } }
    /// <summary>Tab 2: 0 = mặc định, 1 = dọc, 2 = ngang.</summary>
    public int Ori { get => _ori; set { if (Set(ref _ori, value)) { Raise(nameof(OriText)); _changed?.Invoke(); } } }
    /// <summary>Tab 2: chữ hướng sẽ in ("Ngang" / "Dọc", thêm "(riêng)" khi khác mặc định).</summary>
    public string OriText => (EffOri == 2 ? "Ngang" : "Dọc") + (_ori != 0 && _ori != SheetNames.DefOriN(Code) ? " (riêng)" : "");
    public int EffOri => _ori == 1 || _ori == 2 ? _ori : SheetNames.DefOriN(Code);
    /// <summary>Đổi vòng Dọc ↔ Ngang (tab 2).</summary>
    public void ToggleOri() => Ori = EffOri == 2 ? 1 : 2;
    internal void SetOnSilently(bool v) { _on = v && Exists; Raise(nameof(On)); }
}
