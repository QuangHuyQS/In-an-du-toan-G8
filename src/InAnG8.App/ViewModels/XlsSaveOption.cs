using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;

namespace InAnG8.App.ViewModels;

/// <summary>
/// Tùy chọn «Lưu file Excel đã sửa khi in» của một tab: bật / tắt + thư mục lưu ("" = thư mục con «Excel khi in» cạnh PDF).
/// Nhớ giữa các lần mở app ở <c>%APPDATA%\InAnG8\luu_excel.txt</c> (dòng <c>tab1.on=0/1</c>, <c>tab1.dir=…</c>).
/// File gốc không bao giờ bị sửa: lưu bản chép, tên trùng file gốc thì thêm «_khi in».
/// </summary>
public sealed class XlsSaveOption : VmBase
{
    static readonly string FilePath = Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.ApplicationData), "InAnG8", "luu_excel.txt");
    readonly string _key;
    bool _on;
    string _folder = "";

    public XlsSaveOption(string key)
    {
        _key = key;
        var d = Read();
        _on = d.TryGetValue(key + ".on", out var on) && on == "1";
        _folder = d.TryGetValue(key + ".dir", out var dir) ? dir : "";
    }

    /// <summary>Lưu file Excel đã sửa (đã đổi tên, đã dàn trang) kèm mỗi PDF khi xuất.</summary>
    public bool On { get => _on; set { if (Set(ref _on, value)) Save(); } }
    /// <summary>Thư mục lưu ("" = «&lt;thư mục PDF&gt;\Excel khi in»).</summary>
    public string Folder { get => _folder; set { if (Set(ref _folder, (value ?? "").Trim())) { Raise(nameof(FolderHint)); Save(); } } }
    /// <summary>Chữ mờ cho ô thư mục khi trống.</summary>
    public string FolderHint => "Mặc định: thư mục con «" + InAnG8.Core.Plan.XlsCopy.DefaultSubDir + "» cạnh PDF";
    public string Tip => "Lưu thêm một bản Excel đúng như lúc in ra mỗi PDF (đã đổi tên dự án / công trình / hạng mục, đã dàn trang). "
                         + "File gốc KHÔNG bị sửa; tên trùng file gốc thì thêm «_khi in».";

    public void ClearFolder() => Folder = "";

    /// <summary>Tùy chọn in tương ứng (Excel không lưu khi tắt).</summary>
    public InAnG8.Core.Plan.PrintOptions ToPrintOptions() => new(SaveXls: _on, SaveXlsDir: _folder.Length > 0 ? _folder : null);

    static Dictionary<string, string> Read()
    {
        var d = new Dictionary<string, string>(StringComparer.Ordinal);
        try
        {
            if (File.Exists(FilePath))
                foreach (var l in File.ReadAllLines(FilePath))
                {
                    int i = l.IndexOf('=');
                    if (i > 0) d[l[..i].Trim()] = l[(i + 1)..].Trim();
                }
        }
        catch { }
        return d;
    }

    void Save()
    {
        try
        {
            var d = Read();
            d[_key + ".on"] = _on ? "1" : "0";
            d[_key + ".dir"] = _folder;
            Directory.CreateDirectory(Path.GetDirectoryName(FilePath)!);
            File.WriteAllLines(FilePath, d.OrderBy(k => k.Key, StringComparer.Ordinal).Select(k => k.Key + "=" + k.Value));
        }
        catch { }
    }
}
