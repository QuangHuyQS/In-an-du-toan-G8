namespace InAnG8.Core.Tong;

/// <summary>
/// Sổ đã mở trong 1 lần chạy (VBA <c>TongMidWb</c>: mở 1 lần, giữ đến hết lần chạy). Khóa = đường dẫn chữ thường.
/// Mở thất bại (không có file, không được phép, NPOI lỗi) → null, nhớ luôn để không thử lại.
/// </summary>
public sealed class TongBookCache
{
    readonly Dictionary<string, TongBook?> _d = new();
    readonly Func<string, bool>? _canOpen;
    readonly TongLocale _loc;

    public TongBookCache(Func<string, bool>? canOpen = null, TongLocale? loc = null)
    {
        _canOpen = canOpen;
        _loc = loc ?? TongLocale.Default;
    }

    /// <summary>Số sổ đã mở được.</summary>
    public int Count => _d.Values.Count(v => v != null);

    /// <summary>Sổ đã mở có tên file = <paramref name="fileName"/> (VBA <c>Application.Workbooks(f)</c>).</summary>
    public TongBook? FindOpenByName(string fileName)
    {
        foreach (var b in _d.Values)
            if (b != null && string.Equals(TongUtil.GetFileName2(b.Path), fileName, StringComparison.OrdinalIgnoreCase)) return b;
        return null;
    }

    /// <summary>Sổ này đã mở (hoặc đã thử mở) trong lần chạy.</summary>
    public bool Has(string path) => _d.ContainsKey(path.ToLowerInvariant());

    /// <summary>Mở (hoặc lấy lại) sổ <paramref name="path"/>; null = không mở được.</summary>
    public TongBook? Get(string path)
    {
        var key = path.ToLowerInvariant();
        if (_d.TryGetValue(key, out var b)) return b;
        b = null;
        try
        {
            if ((_canOpen == null || _canOpen(path)) && File.Exists(path)) b = TongBook.Open(path, _loc);
        }
        catch { b = null; }
        _d[key] = b;
        return b;
    }
}
