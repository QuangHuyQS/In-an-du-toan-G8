using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.Linq;

namespace InAnG8.App.Services;

/// <summary>Lưu bố cục giao diện (kích thước cửa sổ, vị trí thanh chia, độ rộng cột…) giữa các lần mở app.
/// Tệp <c>%APPDATA%\InAnG8\bo_cuc.txt</c>, mỗi dòng <c>khóa=số</c>. Khóa do View tự đặt (vd "win.w", "tab1.split1").
/// Tệp hỏng / thiếu → coi như chưa lưu, không báo lỗi.</summary>
public sealed class UiPrefs
{
    readonly Dictionary<string, double> _v = new(StringComparer.Ordinal);
    readonly string _path;

    public UiPrefs(string? path = null)
    {
        _path = path ?? Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.ApplicationData), "InAnG8", "bo_cuc.txt");
        try
        {
            if (!File.Exists(_path)) return;
            foreach (var l in File.ReadAllLines(_path))
            {
                var i = l.IndexOf('=');
                if (i > 0 && double.TryParse(l[(i + 1)..], NumberStyles.Float, CultureInfo.InvariantCulture, out var d)
                    && double.IsFinite(d))
                    _v[l[..i].Trim()] = d;
            }
        }
        catch { }
    }

    /// <summary>Giá trị đã lưu, hoặc null nếu chưa có.</summary>
    public double? Get(string key) => _v.TryGetValue(key, out var d) ? d : null;
    public void Set(string key, double value) { if (double.IsFinite(value)) _v[key] = value; }
    public void Remove(string key) => _v.Remove(key);
    /// <summary>Xóa hết (nút «Bố cục mặc định»).</summary>
    public void Clear() => _v.Clear();

    public void Save()
    {
        try
        {
            Directory.CreateDirectory(Path.GetDirectoryName(_path)!);
            File.WriteAllLines(_path, _v.OrderBy(k => k.Key, StringComparer.Ordinal)
                .Select(k => k.Key + "=" + k.Value.ToString("R", CultureInfo.InvariantCulture)));
        }
        catch { }
    }
}
