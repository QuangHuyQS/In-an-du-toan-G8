using System.Globalization;
using InAnG8.Core.Detect;
using NPOI.SS.UserModel;

namespace InAnG8.Core.Plan;

/// <summary>
/// Các hàm THUẦN của macro 7.1 (inanDTG8_V6.bas) dùng cho pha ĐỌC – chỉ đọc giá trị / định dạng / viền qua NPOI.
/// Dòng, cột đếm từ 1 như Excel. Dùng chung cho nhánh 1 HM và (sau này) nhánh nhiều HM.
/// </summary>
public static class Vba71
{
    /// <summary>Giá trị lỗi của ô (#N/A, #REF!…) – tương ứng VarType = vbError.</summary>
    public sealed record ErrorValue(byte Code);

    /// <summary>
    /// <c>ws.Cells(r, c).Value2</c>: double (số, ngày), string, bool, <see cref="ErrorValue"/> hoặc null (ô trống).
    /// Công thức → giá trị đã lưu sẵn (7.1 chạy ở chế độ tính tay).
    /// </summary>
    public static object? Value2(ISheet ws, int r, int c)
    {
        var cell = ws.GetRow(r - 1)?.GetCell(c - 1);
        if (cell == null) return null;
        var t = cell.CellType == CellType.Formula ? cell.CachedFormulaResultType : cell.CellType;
        return t switch
        {
            CellType.Numeric => cell.NumericCellValue,
            CellType.String => cell.StringCellValue ?? "",
            CellType.Boolean => cell.BooleanCellValue,
            CellType.Error => new ErrorValue(0),
            _ => null,
        };
    }

    /// <summary>VBA <c>SafeText2</c> = CStr(.Value), ô lỗi / trống → "".</summary>
    public static string SafeText2(ISheet ws, int r, int c) => DtWorkbook.ValueText(ws, r, c);

    /// <summary>VBA <c>ColL</c>: số cột → chữ cột (1 → A, 27 → AA).</summary>
    public static string ColL(int c)
    {
        if (c < 1) c = 1;
        var s = "";
        while (c > 0) { s = (char)('A' + (c - 1) % 26) + s; c = (c - 1) / 26; }
        return s;
    }

    /// <summary>Chữ cột → số cột ("H" → 8).</summary>
    public static int ColN(string col)
    {
        int n = 0;
        foreach (var ch in col.ToUpperInvariant()) n = n * 26 + (ch - 'A' + 1);
        return n;
    }

    // ------------------------------------------------------------
    //  Định dạng số (FixIntDecimals)
    // ------------------------------------------------------------

    /// <summary>
    /// VBA <c>NfDropHashDecimals</c>: "#,##0.####;\-#,##0.####" → "#,##0;\-#,##0".
    /// Trả "" nếu phần lẻ có số 0/? bắt buộc (".00", ".#0"), định dạng có chuỗi trong ngoặc kép, hoặc không đổi gì.
    /// </summary>
    public static string NfDropHashDecimals(string nf)
    {
        if (nf.Contains('"')) return "";
        var r = new System.Text.StringBuilder();
        int k = 0;
        while (k < nf.Length)
        {
            char ch = nf[k];
            if (ch == '.')
            {
                k++;
                while (k < nf.Length)
                {
                    ch = nf[k];
                    if (ch == '#') k++;
                    else if (ch == '0' || ch == '?') return "";
                    else break;   // ký tự khác: vòng ngoài xử lý tiếp (chép vào kết quả)
                }
            }
            else { r.Append(ch); k++; }
        }
        var s = r.ToString();
        return s != nf ? s : "";
    }

    /// <summary>VBA <c>NfHashDecimals</c>: số chữ số lẻ '#' sau dấu "." đầu tiên ("#,##0.####" → 4).</summary>
    public static int NfHashDecimals(string nf)
    {
        int p = nf.IndexOf('.');
        if (p < 0) return 0;
        int n = 0;
        for (p++; p < nf.Length && nf[p] == '#'; p++) n++;
        return n;
    }

    /// <summary>VBA <c>Round(x, nd) = Fix(Round(x, nd))</c> – Round của VBA làm tròn kiểu ngân hàng.</summary>
    public static bool RoundsToInteger(double x, int nd)
    {
        var rr = Math.Round(x, Math.Clamp(nd, 0, 15), MidpointRounding.ToEven);
        return rr == Math.Truncate(rr);
    }

    // ------------------------------------------------------------
    //  Dòng cuối (GetLastDataRow / GetLastRowWithBorder)
    // ------------------------------------------------------------

    /// <summary>Ô có nội dung (giá trị / công thức) – theo nghĩa "không rỗng" của Range.End.</summary>
    public static bool HasContent(ISheet ws, int r, int c)
    {
        var cell = ws.GetRow(r - 1)?.GetCell(c - 1);
        return cell != null && cell.CellType != CellType.Blank;
    }

    /// <summary>
    /// <c>ws.Cells(ws.Rows.Count, col).End(xlUp).Row</c>: dòng cuối có nội dung ở cột; không có → 1.
    /// <paramref name="rowHidden"/> != null: bỏ qua dòng ẩn (Ctrl+↑ của Excel nhảy qua dòng ẩn).
    /// </summary>
    public static int EndUp(ISheet ws, int col, Func<int, bool>? rowHidden = null)
    {
        for (int r = ws.LastRowNum + 1; r >= 1; r--)
        {
            if (rowHidden != null && rowHidden(r)) continue;
            if (HasContent(ws, r, col)) return r;
        }
        return 1;
    }

    /// <summary>
    /// VBA <c>GetLastDataRow</c>: dòng cuối có dữ liệu ở cột A..P (chỉ các cột ≤ <paramref name="endCol"/> theo so sánh chuỗi
    /// của VBA – cột 1 chữ cái), tối thiểu <paramref name="startRow"/>.
    /// </summary>
    public static int GetLastDataRow(ISheet ws, int startRow, string endCol, Func<int, bool>? rowHidden = null)
    {
        int last = EndUp(ws, 1, rowHidden);
        foreach (var colCheck in "ABCDEFGHIJKLMNOP")
        {
            if (string.CompareOrdinal(colCheck.ToString(), endCol) <= 0)
            {
                int t = EndUp(ws, colCheck - 'A' + 1, rowHidden);
                if (t > last) last = t;
            }
        }
        return last < startRow ? startRow : last;
    }

    /// <summary>Có nét ở 1 cạnh ô như Excel báo (<c>cell.Borders(edge).LineStyle &lt;&gt; xlNone</c>).</summary>
    public static bool HasEdge(ISheet ws, int r, int c, char edge) => EdgeStyle(ws, r, c, edge) != BorderStyle.None;

    /// <summary>
    /// Nét 1 cạnh ô ('T','B','L','R') như Excel báo qua <c>cell.Borders(edge)</c>. Excel coi cạnh chung 2 ô là một nét,
    /// file lưu nét đó ở 1 hoặc cả 2 ô: lấy nét lưu ở ô dưới / phải, không có thì lấy ở ô trên / trái.
    /// </summary>
    public static BorderStyle EdgeStyle(ISheet ws, int r, int c, char edge)
    {
        // Cạnh chung lưu ở cả 2 ô mà khác nhau: nét lưu ở ô DƯỚI / PHẢI thắng (golden 7.1: K20 Giá tháng file 10 –
        // K20 dưới = hair, K21 trên = thin → Excel báo cạnh dưới K20 không phải hair, không đổi).
        BorderStyle lower = edge switch
        {
            'T' => Own(ws, r, c, 'T'),
            'B' => Own(ws, r + 1, c, 'T'),
            'L' => Own(ws, r, c, 'L'),
            _ => Own(ws, r, c + 1, 'L'),
        };
        if (lower != BorderStyle.None) return lower;
        return edge switch
        {
            'T' => Own(ws, r - 1, c, 'B'),
            'B' => Own(ws, r, c, 'B'),
            'L' => Own(ws, r, c - 1, 'R'),
            _ => Own(ws, r, c, 'R'),
        };

        static BorderStyle Own(ISheet s, int r, int c, char e)
        {
            if (r < 1 || c < 1) return BorderStyle.None;
            var st = s.GetRow(r - 1)?.GetCell(c - 1)?.CellStyle;
            if (st == null) return BorderStyle.None;
            return e switch { 'T' => st.BorderTop, 'B' => st.BorderBottom, 'L' => st.BorderLeft, _ => st.BorderRight };
        }
    }

    /// <summary>VBA <c>GetLastRowWithBorder</c>: quét từ GetLastDataRow lên <paramref name="startRow"/>, dòng đầu tiên có ô (cột 1..endCol)
    /// có nét viền bất kỳ (kể cả dòng / cột ẩn); không có → GetLastDataRow.</summary>
    public static int GetLastRowWithBorder(ISheet ws, int startRow, string endCol, Func<int, bool>? rowHidden = null)
    {
        int maxScan = GetLastDataRow(ws, startRow, endCol, rowHidden);
        int endColNum = ColN(endCol);
        for (int r = maxScan; r >= startRow; r--)
            for (int c = 1; c <= endColNum; c++)
                if (HasEdge(ws, r, c, 'T') || HasEdge(ws, r, c, 'B') || HasEdge(ws, r, c, 'L') || HasEdge(ws, r, c, 'R'))
                    return r;
        return maxScan;
    }

    /// <summary>
    /// VBA <c>THKPLayout</c>: dòng tiêu đề = dòng đầu tiên trong [r1, r2] có cột A = "STT" (0 = không thấy);
    /// cột cuối = cột cuối (O..I) có chữ trên dòng tiêu đề, tối thiểu H (8).
    /// </summary>
    public static (int HdrRow, int LastCol) THKPLayout(ISheet ws, int r1, int r2)
    {
        int hdr = 0, lastCol = 8;
        if (r1 < 1) r1 = 1;
        for (int r = r1; r <= r2; r++)
            if (VnText.VbTrim(SafeText2(ws, r, 1)).ToUpperInvariant() == "STT") { hdr = r; break; }
        if (hdr == 0) return (0, lastCol);
        for (int c = 15; c >= 9; c--)
            if (VnText.VbTrim(SafeText2(ws, hdr, c)).Length > 0) { lastCol = c; break; }
        return (hdr, lastCol);
    }

    // ------------------------------------------------------------
    //  Chọn sheet / hướng in (TongParseSel / TongParseOri / OrderedIdxList)
    // ------------------------------------------------------------

    /// <summary>VBA <c>TongParseSel</c>: "8,1,2" → danh sách mã hợp lệ (1..maxIdx), bỏ trùng, bỏ hậu tố N/D; rỗng → <paramref name="def"/>.</summary>
    public static List<int> TongParseSel(string? s, string def, int maxIdx)
    {
        if (VnText.VbTrim(s).Length == 0) s = def;
        var res = new List<int>();
        foreach (var p0 in s!.Replace(";", ",").Replace(" ", "").Split(','))
        {
            var p = p0;
            if (p.Length >= 2 && "NDnd".Contains(p[^1])) p = p[..^1];
            if (p.Length > 0 && int.TryParse(p, NumberStyles.Integer, CultureInfo.InvariantCulture, out int k))
                if (k >= 1 && k <= maxIdx && res.Count < maxIdx && !res.Contains(k)) res.Add(k);
        }
        return res;
    }

    /// <summary>VBA <c>TongParseOri</c>: "1N,4D" → oris[idx] (0 mặc định, 1 dọc, 2 ngang), chỉ số 1..maxIdx.</summary>
    public static int[] TongParseOri(string? s, int maxIdx)
    {
        var oris = new int[maxIdx + 1];
        s = (s ?? "").Replace(";", ",").Replace(" ", "").ToUpperInvariant();
        if (s.Length == 0) return oris;
        foreach (var t in s.Split(','))
        {
            if (t.Length < 2) continue;
            char c = t[^1];
            if ((c == 'N' || c == 'D') && int.TryParse(t[..^1], NumberStyles.Integer, CultureInfo.InvariantCulture, out int k))
                if (k >= 1 && k <= maxIdx) oris[k] = c == 'D' ? 1 : 2;
        }
        return oris;
    }

    /// <summary>VBA <c>NormUp2</c> rồi Trim.</summary>
    public static string UpT(string s) => VnText.VbTrim(VnText.NormUp(s));
}
