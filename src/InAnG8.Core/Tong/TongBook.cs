using System.Globalization;
using System.Text;
using NPOI.SS.UserModel;
using NPOI.XSSF.UserModel;

namespace InAnG8.Core.Tong;

/// <summary>
/// Một sổ Excel đã nạp bằng NPOI (chỉ đọc) và các phép đọc ô giống Excel mà macro 7.1 dùng:
/// <list type="bullet">
/// <item><see cref="Formula"/> = <c>Range.Formula</c>: công thức có "=" ở đầu, tham chiếu sổ ngoài viết ĐẦY ĐỦ đường dẫn
/// <c>'C:\thư mục\[file.xls]Sheet'!$H$19</c> như Excel hiển thị khi sổ đích đang đóng; ô hằng → chữ / số của hằng.</item>
/// <item><see cref="Text"/> = <c>Range.Text</c> (chữ hiển thị theo định dạng số của ô, dấu phân cách của Excel).</item>
/// <item><see cref="Value2"/> = <c>Range.Value2</c> (giá trị lưu sẵn trong file, NPOI không tính lại).</item>
/// </list>
/// <para><b>Tham chiếu sổ ngoài (chỗ <c>!!</c> của research.md).</b> NPOI không trả dạng Excel:</para>
/// <list type="bullet">
/// <item>.xlsx: <c>'[2]THKP hạng mục'!$H$19</c> – số trong ngoặc = thứ tự phần externalLink (đếm từ 1); đường dẫn ở
/// đích quan hệ của phần đó (URL mã %, tương đối theo thư mục sổ chứa nó, hoặc <c>file:///D:/…</c>).</item>
/// <item>.xls (BIFF): <c>'[1. Choi nghi LT.xls]THKP hạng mục'!$H$18</c> – tên sổ lấy từ bản ghi SUPBOOK
/// (NPOI đã giải mã ký tự điều khiển; nếu còn sót \u0001…\u0008 thì giải mã tiếp ở <see cref="DecodeBiffPath"/>).</item>
/// </list>
/// Lớp này đổi cả hai về dạng Excel, đường dẫn tương đối phân giải theo thư mục của sổ chứa công thức (Excel làm vậy khi mở).
/// </summary>
public sealed class TongBook
{
    public string Path { get; }
    public IWorkbook Workbook { get; }
    readonly List<ISheet> _sheets = new();
    readonly List<bool> _visible = new();
    readonly string[] _xlsxLinks;          // đường dẫn đầy đủ của externalLink thứ 1..n (.xlsx)
    readonly Dictionary<ISheet, Dictionary<long, string>> _fCache = new();
    readonly TongLocale _loc;

    public TongBook(string path, IWorkbook wb, TongLocale? loc = null)
    {
        Path = path;
        Workbook = wb;
        _loc = loc ?? TongLocale.Default;
        for (int i = 0; i < wb.NumberOfSheets; i++)
        {
            var sh = wb.GetSheetAt(i);
            if (sh is XSSFChartSheet) continue;          // wb.Worksheets bỏ chart sheet
            _sheets.Add(sh);
            _visible.Add(wb.GetSheetVisibility(i) == SheetVisibility.Visible);
        }
        var links = new List<string>();
        if (wb is XSSFWorkbook x)
        {
            try
            {
                foreach (var el in x.ExternalLinksTable)
                {
                    string raw = "";
                    try { raw = el.LinkedFileName ?? ""; } catch { }
                    links.Add(ResolveXlsxTarget(raw, Dir));
                }
            }
            catch { }
        }
        _xlsxLinks = links.ToArray();
    }

    /// <summary>Mở chỉ đọc (FileShare.ReadWrite – Excel người dùng đang mở vẫn đọc được), nạp hết rồi đóng file.</summary>
    public static TongBook Open(string path, TongLocale? loc = null)
    {
        using var fs = new FileStream(path, FileMode.Open, FileAccess.Read, FileShare.ReadWrite | FileShare.Delete);
        return new TongBook(path, WorkbookFactory.Create(fs), loc);
    }

    /// <summary>Thư mục của sổ, có "\" cuối (VBA <c>GetFolder2</c>).</summary>
    public string Dir => TongUtil.GetFolder2(Path);

    /// <summary>= <c>wb.Worksheets</c> theo thứ tự tab.</summary>
    public IReadOnlyList<ISheet> Sheets => _sheets;
    public bool IsVisible(ISheet s) => _visible[_sheets.IndexOf(s)];

    /// <summary><c>wb.Worksheets(name)</c>: tên sheet không phân biệt hoa thường; không có → null.</summary>
    public ISheet? Sheet(string name)
    {
        foreach (var s in _sheets)
            if (string.Equals(s.SheetName, name, StringComparison.OrdinalIgnoreCase)) return s;
        return null;
    }

    /// <summary>Đường dẫn đầy đủ của externalLink thứ <paramref name="n"/> (đếm từ 1) – chỉ .xlsx.</summary>
    public string? XlsxLink(int n) => n >= 1 && n <= _xlsxLinks.Length ? _xlsxLinks[n - 1] : null;

    // ================================================================
    //  Đọc ô
    // ================================================================

    static ICell? Cell(ISheet ws, int r, int c)
    {
        if (r < 1 || c < 1) return null;
        return ws.GetRow(r - 1)?.GetCell(c - 1);
    }

    /// <summary>
    /// <c>CStr(ws.Cells(r, c).Formula)</c>: công thức → "=" + công thức dạng Excel (sổ ngoài đầy đủ đường dẫn);
    /// hằng chuỗi → chuỗi; hằng số → số (dạng công thức tiếng Anh); ô trống → "". Có cache theo sheet.
    /// </summary>
    public string Formula(ISheet ws, int r, int c)
    {
        if (!_fCache.TryGetValue(ws, out var d)) { d = new Dictionary<long, string>(); _fCache[ws] = d; }
        long key = ((long)r << 16) | (uint)c;
        if (d.TryGetValue(key, out var s)) return s;
        s = FormulaUncached(Cell(ws, r, c));
        d[key] = s;
        return s;
    }

    string FormulaUncached(ICell? cell)
    {
        if (cell == null) return "";
        switch (cell.CellType)
        {
            case CellType.Formula:
                string f;
                try { f = cell.CellFormula ?? ""; }
                catch { return "="; }      // !! NPOI không dựng lại được công thức (hàm lạ) → coi như công thức rỗng
                return "=" + ToExcelForm(f);
            case CellType.String: return cell.StringCellValue ?? "";
            case CellType.Numeric: return cell.NumericCellValue.ToString("R", CultureInfo.InvariantCulture);
            case CellType.Boolean: return cell.BooleanCellValue ? "TRUE" : "FALSE";
            case CellType.Error: return TongUtil.ErrorText(cell.ErrorCellValue);
            default: return "";
        }
    }

    /// <summary><c>ws.Cells(r, c).Value2</c>: double / string / bool / null (trống, lỗi → chữ lỗi).</summary>
    public static object? Value2(ISheet ws, int r, int c)
    {
        var cell = Cell(ws, r, c);
        if (cell == null) return null;
        var t = cell.CellType == CellType.Formula ? cell.CachedFormulaResultType : cell.CellType;
        return t switch
        {
            CellType.Numeric => cell.NumericCellValue,
            CellType.String => cell.StringCellValue ?? "",
            CellType.Boolean => cell.BooleanCellValue,
            CellType.Error => TongUtil.ErrorText(cell.ErrorCellValue),
            _ => null,
        };
    }

    /// <summary>
    /// <c>ws.Cells(r, c).Text</c>: chữ hiển thị. Số → theo định dạng số của ô với dấu phân cách của EXCEL
    /// (<see cref="TongLocale.ExcelGroup"/> / <see cref="TongLocale.ExcelDecimal"/>).
    /// !! Không mô phỏng "####" khi cột hẹp (golden không có ca).
    /// </summary>
    public string Text(ISheet ws, int r, int c)
    {
        var cell = Cell(ws, r, c);
        if (cell == null) return "";
        var t = cell.CellType == CellType.Formula ? cell.CachedFormulaResultType : cell.CellType;
        switch (t)
        {
            case CellType.String: return cell.StringCellValue ?? "";
            case CellType.Boolean: return cell.BooleanCellValue ? "TRUE" : "FALSE";
            case CellType.Error:
                try { return TongUtil.ErrorText(cell.ErrorCellValue); } catch { return "#VALUE!"; }
            case CellType.Numeric:
                string fmt = "";
                try { fmt = cell.CellStyle?.GetDataFormatString() ?? ""; } catch { }
                return TongUtil.FormatExcelNumber(cell.NumericCellValue, fmt, _loc);
            default: return "";
        }
    }

    // ================================================================
    //  Tham chiếu sổ ngoài: NPOI → dạng Excel
    // ================================================================

    /// <summary>
    /// Đổi công thức NPOI (không có "=") sang dạng Excel: mọi tham chiếu <c>[sổ]Sheet!</c> / <c>'[sổ]Sheet'!</c>
    /// thành <c>'đường dẫn\[file]Sheet'!</c>. Chuỗi trong ngoặc kép giữ nguyên.
    /// </summary>
    public string ToExcelForm(string f)
    {
        if (f.IndexOf('[') < 0) return f;
        var sb = new StringBuilder(f.Length + 64);
        int i = 0, n = f.Length;
        while (i < n)
        {
            char ch = f[i];
            if (ch == '"')
            {
                int j = i + 1;
                while (j < n) { if (f[j] == '"') { if (j + 1 < n && f[j + 1] == '"') { j += 2; continue; } break; } j++; }
                j = Math.Min(j + 1, n);
                sb.Append(f, i, j - i); i = j;
                continue;
            }
            if (ch == '\'')
            {
                int j = i + 1;
                while (j < n) { if (f[j] == '\'') { if (j + 1 < n && f[j + 1] == '\'') { j += 2; continue; } break; } j++; }
                if (j < n && j + 1 < n && f[j + 1] == '!')
                {
                    var inner = f[(i + 1)..j];        // còn nguyên '' kép
                    int lb = inner.IndexOf('['), rb = inner.IndexOf(']');
                    if (lb >= 0 && rb > lb)
                    {
                        var full = ResolveBook(inner[..lb] + inner[(lb + 1)..rb]);
                        sb.Append('\'').Append(TongUtil.GetFolder2(full)).Append('[').Append(TongUtil.GetFileName2(full))
                          .Append(']').Append(inner[(rb + 1)..]).Append('\'');
                        i = j + 1;
                        continue;
                    }
                }
                j = Math.Min(j + 1, n);
                sb.Append(f, i, j - i); i = j;
                continue;
            }
            if (ch == '[')
            {
                int rb = f.IndexOf(']', i + 1);
                if (rb > i)
                {
                    int k = rb + 1;
                    while (k < n && f[k] != '!' && IsBareSheetChar(f[k])) k++;
                    if (k < n && f[k] == '!' && k > rb + 1)
                    {
                        var full = ResolveBook(f[(i + 1)..rb]);
                        var sh = f[(rb + 1)..k];
                        sb.Append('\'').Append(TongUtil.GetFolder2(full)).Append('[').Append(TongUtil.GetFileName2(full))
                          .Append(']').Append(sh).Append('\'');
                        i = k;
                        continue;
                    }
                }
            }
            sb.Append(ch); i++;
        }
        return sb.ToString();
    }

    static bool IsBareSheetChar(char c) => char.IsLetterOrDigit(c) || c == '_' || c == '.';

    /// <summary>Tên sổ trong ngoặc vuông của NPOI → đường dẫn đầy đủ.</summary>
    string ResolveBook(string book)
    {
        if (Workbook is XSSFWorkbook)
        {
            if (int.TryParse(book, NumberStyles.None, CultureInfo.InvariantCulture, out var k))
            {
                if (k == 0) return Path;
                var p = XlsxLink(k);
                if (p != null) return p;
            }
            return ResolvePath(book, Dir);
        }
        return ResolvePath(DecodeBiffPath(book), Dir);
    }

    /// <summary>Đích quan hệ externalLink (.xlsx): bỏ mã %, "file:///" → đường dẫn ổ đĩa, rồi phân giải.</summary>
    public static string ResolveXlsxTarget(string raw, string baseDir)
    {
        var s = raw;
        if (s.StartsWith("file:///", StringComparison.OrdinalIgnoreCase)) s = s[8..];
        else if (s.StartsWith("file://", StringComparison.OrdinalIgnoreCase)) s = "\\\\" + s[7..];
        try { s = Uri.UnescapeDataString(s); } catch { }
        return ResolvePath(s, baseDir);
    }

    /// <summary>Đường dẫn trong liên kết → tuyệt đối (tương đối theo <paramref name="baseDir"/>; "\x" = gốc ổ của baseDir).</summary>
    public static string ResolvePath(string p, string baseDir)
    {
        p = p.Replace('/', '\\');
        if (p.Length == 0) return p;
        try
        {
            if (p.StartsWith("\\\\", StringComparison.Ordinal)) return p;
            if (p.Length >= 2 && p[1] == ':') return System.IO.Path.GetFullPath(p);
            if (p[0] == '\\')
            {
                var root = System.IO.Path.GetPathRoot(baseDir) ?? "";
                return System.IO.Path.GetFullPath(root.TrimEnd('\\') + p);
            }
            return System.IO.Path.GetFullPath(System.IO.Path.Combine(baseDir, p));
        }
        catch { return p; }
    }

    /// <summary>
    /// Giải mã đường dẫn SUBOOK của BIFF (MS-XLS 2.5.277 VirtualPath) nếu NPOI còn để nguyên ký tự điều khiển:
    /// \u0001X = ổ X: (\u0001@ = UNC), \u0002 = gốc ổ hiện tại, \u0003 = "\", \u0004 = "..\", \u0005 = ổ dài.
    /// </summary>
    public static string DecodeBiffPath(string s)
    {
        if (s.Length == 0 || s.All(ch => ch >= ' ')) return s;
        var sb = new StringBuilder();
        int i = 0;
        if (s[0] == '\u0001') i = 1;
        for (; i < s.Length; i++)
        {
            char c = s[i];
            switch (c)
            {
                case '\u0001':
                    if (i + 1 < s.Length) { char d = s[++i]; if (d == '@') sb.Append("\\\\"); else sb.Append(d).Append(":\\"); }
                    break;
                case '\u0002': sb.Append('\\'); break;
                case '\u0003': sb.Append('\\'); break;
                case '\u0004': sb.Append("..\\"); break;
                case '\u0005':
                    if (i + 1 < s.Length) { int len = s[++i]; sb.Append("\\\\").Append(s, i + 1, Math.Min(len, s.Length - i - 1)); i += len; }
                    break;
                case '\u0006': case '\u0007': case '\u0008': break;     // thư mục khởi động / thư viện: bỏ
                default: sb.Append(c); break;
            }
        }
        return sb.ToString();
    }
}
