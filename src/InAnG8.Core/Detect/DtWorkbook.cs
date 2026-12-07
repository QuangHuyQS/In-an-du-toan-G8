using System.Globalization;
using NPOI.SS.UserModel;
using NPOI.XSSF.UserModel;

namespace InAnG8.Core.Detect;

/// <summary>
/// Sổ dự toán đã nạp vào bộ nhớ (NPOI, chỉ đọc) + trạng thái ẩn/hiện sheet như Excel đang mở nó.
/// <para>Macro 7.1 có tác dụng phụ: tìm sheet "Giá tháng" (mã 5) mà sheet đó đang ẩn thì cho HIỆN lại
/// (<c>bestSheet.Visible = xlSheetVisible</c>). Từ đó các lần tìm sau coi sheet ấy là đang hiện.
/// Lớp này giữ trạng thái đó trong bộ nhớ để kết quả giống hệt 7.1; file gốc không bị đụng.</para>
/// </summary>
public sealed class DtWorkbook
{
    /// <summary>Số loại sheet hệ 1 hạng mục (V3): 1 THKP, 2 GTH, 3 DGCT, 4 CT, 5 GT, 6 THVT, 7 THXD, 8 TB.</summary>
    public const int SheetCount = 8;
    /// <summary>Số loại sheet hệ nhiều hạng mục: 1 THKP, 2 GTH, 3 DGCT, 4 CT, 5 GT, 6 TB.</summary>
    public const int HmSheetCount = 6;
    /// <summary>Số hạng mục tối đa / 1 file (MAX_HM).</summary>
    public const int MaxHm = 20;

    readonly IWorkbook _wb;
    readonly List<ISheet> _sheets = new();      // = wb.Worksheets (bỏ chart sheet), theo thứ tự tab
    readonly List<bool> _visible = new();
    readonly bool _structureLocked;

    public DtWorkbook(IWorkbook wb)
    {
        _wb = wb;
        for (int i = 0; i < wb.NumberOfSheets; i++)
        {
            var sh = wb.GetSheetAt(i);
            if (sh is XSSFChartSheet) continue;
            _sheets.Add(sh);
            _visible.Add(wb.GetSheetVisibility(i) == SheetVisibility.Visible);
        }
        _structureLocked = IsStructureLocked(wb);
    }

    /// <summary>Mở file chỉ đọc (FileShare.ReadWrite – Excel người dùng đang mở vẫn đọc được), nạp hết rồi đóng file ngay.</summary>
    public static DtWorkbook Open(string path)
    {
        using var fs = new FileStream(path, FileMode.Open, FileAccess.Read, FileShare.ReadWrite | FileShare.Delete);
        var wb = WorkbookFactory.Create(fs);
        return new DtWorkbook(wb);
    }

    public IWorkbook Workbook => _wb;
    public IReadOnlyList<ISheet> Sheets => _sheets;
    public bool IsVisible(ISheet s) => _visible[_sheets.IndexOf(s)];

    static bool IsStructureLocked(IWorkbook wb)
    {
        try
        {
            if (wb is XSSFWorkbook x) return x.IsStructureLocked();
        }
        catch { }
        return false;   // !! HSSF: NPOI không lộ cờ khóa cấu trúc → coi như không khóa
    }

    /// <summary>Thêm sheet mới (bản chép tạm) ngay sau <paramref name="after"/>, đang hiện.</summary>
    public void AddSheetAfter(ISheet after, ISheet sheet)
    {
        int i = _sheets.IndexOf(after) + 1;
        _sheets.Insert(i, sheet);
        _visible.Insert(i, true);
    }

    /// <summary>Excel: <c>ws.Visible = xlSheetVisible</c> (lỗi nếu sổ khóa cấu trúc → bỏ qua như On Error Resume Next).</summary>
    void MakeVisible(ISheet s)
    {
        if (_structureLocked) return;
        _visible[_sheets.IndexOf(s)] = true;
    }

    // ================================================================
    //  Đọc ô
    // ================================================================

    /// <summary>
    /// <c>CStr(ws.Cells(r,c).Value)</c> (r, c đếm từ 1). Ô trống hoặc lỗi → "" (như SafeText2 / SafeCellText).
    /// Công thức → giá trị đã lưu sẵn trong file (Excel không tính lại khi chỉ đọc .Value lúc vừa mở).
    /// </summary>
    public static string ValueText(ISheet ws, int r, int c)
    {
        var row = ws.GetRow(r - 1);
        var cell = row?.GetCell(c - 1);
        if (cell == null) return "";
        var t = cell.CellType;
        if (t == CellType.Formula) t = cell.CachedFormulaResultType;
        switch (t)
        {
            case CellType.String: return cell.StringCellValue ?? "";
            case CellType.Numeric:
                if (DateUtil.IsCellDateFormatted(cell))
                {
                    // !! CStr(Date) theo locale máy; chỉ ảnh hưởng ô ngày, không gặp ở các ô nhãn.
                    var d = cell.DateCellValue;
                    if (d.HasValue)
                        return d.Value.TimeOfDay == TimeSpan.Zero
                            ? d.Value.ToString("d/M/yyyy", CultureInfo.InvariantCulture)
                            : d.Value.ToString("d/M/yyyy H:mm:ss", CultureInfo.InvariantCulture);
                }
                return VbCStr(cell.NumericCellValue);
            case CellType.Boolean: return cell.BooleanCellValue ? "True" : "False";
            default: return "";   // Blank, Error
        }
    }

    /// <summary>CStr(Double) của VBA: tối đa 15 chữ số có nghĩa.</summary>
    public static string VbCStr(double v)
    {
        var s = v.ToString("G15", CultureInfo.InvariantCulture);
        return s;
    }

    // ================================================================
    //  Hệ 1 hạng mục (8 sheet): FindSheetByMarkerOrName
    // ================================================================

    static readonly string[][] Markers1 =
    {
        Array.Empty<string>(),
        new[] { "bang tong hop du toan chi phi xay dung", "tong hop du toan chi phi xay dung" },
        new[] { "gia xay dung tong hop hang muc cong trinh", "gia xay dung tong hop hang muc" },
        new[] { "don gia xay dung chi tiet hang muc cong trinh", "don gia xay dung chi tiet hang muc", "don gia xay dung chi tiet" },
        new[] { "bang du toan hang muc cong trinh", "du toan hang muc cong trinh", "du toan hang muc" },
        new[] { "bang gia thong bao cong trinh", "gia thong bao cong trinh", "bang gia thong bao", "gia thong bao" },
        new[] { "bang tong hop vat tu va chenh lech gia", "tong hop vat tu va chenh lech", "tong hop vat tu va chenh lech gia" },
        new[] { "bang tong hop chi phi xay dung cong trinh", "tong hop chi phi xay dung cong trinh" },
        new[] { "bang tong hop chi phi thiet bi cong trinh", "tong hop chi phi thiet bi cong trinh", "tong hop chi phi thiet bi" },
    };

    static readonly string[][] Tabs1 =
    {
        Array.Empty<string>(),
        new[] { "thkp hang muc", "thkp", "thkphangmuc" },
        new[] { "gia tong hop", "giatonghop", "gth", "bang gia tong hop" },
        new[] { "don gia chi tiet", "dgct", "dongiachitiet", "don gia xay dung chi tiet" },
        new[] { "cong trinh", "congtrinh", "ct" },
        new[] { "gia thang", "giathang", "gt", "bang gia thang" },
        new[] { "tong hop vt", "tonghopvt", "th vt", "thvt" },
        new[] { "th chi phi xd", "thcpxd", "th cp xd", "tong hop chi phi xd" },
        new[] { "th chi phi tb", "thcptb", "th cp tb", "tong hop chi phi tb" },
    };

    static readonly string[] Suffix1 = { " tl ", " qt ", " thau ", " tham ", " tham dinh ", " goi thau " };

    /// <summary>Mã sheet hệ 1 HM (1..8) → sheet; null nếu không có (điểm &lt; 50). VBA <c>FindSheetByMarkerOrName</c>.</summary>
    public ISheet? FindSheet1(int idx)
    {
        ISheet? best = null; long bestSc = 0;
        for (int i = 0; i < _sheets.Count; i++)
        {
            var s = _sheets[i];
            long sc = (_visible[i] || idx == 5) ? ScoreSheet1(s, idx) : 0;   // sheet ẩn = không dùng (trừ Giá tháng)
            if (sc > bestSc) { bestSc = sc; best = s; }
        }
        if (bestSc >= 50)
        {
            if (idx == 5 && !IsVisible(best!)) MakeVisible(best!);
            return best;
        }
        return null;
    }

    /// <summary>VBA <c>ScoreSheetForIdx</c>: marker tiêu đề +100, tên tab trùng +50, chứa +10, hậu tố phụ −30.</summary>
    public static long ScoreSheet1(ISheet ws, int idx)
    {
        long sc = 0;
        var normName = VnText.NormLower(ws.SheetName);
        if (HeaderContainsMarker1(ws, Markers1[idx])) sc += 100;
        var tabs = Tabs1[idx];
        if (tabs.Any(t => normName == t)) sc += 50;
        if (tabs.Any(t => t.Length > 0 && VnText.Has(normName, t))) sc += 10;
        var padded = " " + normName + " ";
        if (Suffix1.Any(x => VnText.Has(padded, x))) sc -= 30;
        return sc < 0 ? 0 : sc;
    }

    /// <summary>VBA <c>SheetHeaderContainsMarker</c>: ô A1:F5, .Value, chuẩn hóa thường, dài ≥ 10.</summary>
    static bool HeaderContainsMarker1(ISheet ws, string[] markers)
    {
        if (markers.Length == 0) return false;
        for (int r = 1; r <= 5; r++)
            for (int c = 1; c <= 6; c++)
            {
                var t = VnText.NormLower(ValueText(ws, r, c));   // ô trống / lỗi → "" → bị loại ở dòng dưới
                if (t.Length < 10) continue;
                foreach (var m0 in markers)
                {
                    var m = VnText.VbTrim(m0);
                    if (m.Length > 0 && VnText.Has(t, m)) return true;
                }
            }
        return false;
    }

    // ================================================================
    //  Hệ nhiều hạng mục (6 sheet): Find2Sheet
    // ================================================================

    static readonly string[][] Markers2 =
    {
        Array.Empty<string>(),
        new[] { "BANG TONG HOP DU TOAN CHI PHI XAY DUNG", "TONG HOP DU TOAN CHI PHI" },
        new[] { "GIA XAY DUNG TONG HOP HANG MUC", "GIA XAY DUNG TONG HOP" },
        new[] { "DON GIA XAY DUNG CHI TIET HANG MUC", "DON GIA XAY DUNG CHI TIET" },
        new[] { "BANG DU TOAN HANG MUC CONG TRINH", "DU TOAN HANG MUC CONG TRINH" },
        new[] { "BANG GIA THONG BAO CONG TRINH", "GIA THONG BAO CONG TRINH", "BANG GIA THONG BAO" },
        new[] { "BANG TONG HOP CHI PHI THIET BI CONG TRINH", "TONG HOP CHI PHI THIET BI" },
    };

    static readonly string[][] Tabs2 =
    {
        Array.Empty<string>(),
        new[] { "THKP HANG MUC", "THKP", "THKPHANGMUC" },
        new[] { "GIA TONG HOP", "GIATONGHOP", "GTH", "BANG GIA TONG HOP" },
        new[] { "DON GIA CHI TIET", "DGCT", "DONGIACHITIET", "DON GIA XAY DUNG CHI TIET" },
        new[] { "CONG TRINH", "CONGTRINH", "CT" },
        new[] { "GIA THANG", "GIATHANG", "GT", "BANG GIA THANG" },
        new[] { "TH CHI PHI TB", "THCPTB", "TH CP TB", "TONG HOP CHI PHI TB" },
    };

    static readonly string[] Suffix2 = { " TL ", " QT ", " THAU ", " THAM ", " THAM DINH ", " GOI THAU " };

    /// <summary>Mã sheet hệ nhiều HM (1..6) → sheet; null nếu không có. VBA <c>Find2Sheet</c>.</summary>
    public ISheet? FindSheet2(int idx)
    {
        ISheet? best = null; long bestSc = 0;
        for (int i = 0; i < _sheets.Count; i++)
        {
            var s = _sheets[i];
            long sc = (_visible[i] || idx == 5) ? ScoreSheet2(s, idx) : 0;
            if (sc > bestSc) { bestSc = sc; best = s; }
        }
        if (bestSc >= 50)
        {
            if (idx == 5 && !IsVisible(best!)) MakeVisible(best!);
            return best;
        }
        return null;
    }

    /// <summary>VBA <c>Score2</c>.</summary>
    public static long ScoreSheet2(ISheet ws, int idx)
    {
        long sc = 0;
        var nm = VnText.NormUp(ws.SheetName);
        if (HeaderHasMarker2(ws, idx)) sc += 100;
        var tabs = Tabs2[idx];
        if (tabs.Any(t => nm == t)) sc += 50;
        if (tabs.Any(t => t.Length > 0 && VnText.Has(nm, t))) sc += 10;
        var padded = " " + nm + " ";
        if (Suffix2.Any(x => VnText.Has(padded, x))) sc -= 30;
        return sc < 0 ? 0 : sc;
    }

    /// <summary>VBA <c>HeaderHasMarker2</c>: ô A1:F5, độ dài chữ GỐC ≥ 10 rồi mới NormUp2.</summary>
    static bool HeaderHasMarker2(ISheet ws, int idx)
    {
        var mk = Markers2[idx];
        for (int r = 1; r <= 5; r++)
            for (int c = 1; c <= 6; c++)
            {
                var t = ValueText(ws, r, c);
                if (t.Length < 10) continue;
                var up = VnText.NormUp(t);
                foreach (var m in mk)
                    if (m.Length > 0 && VnText.Has(up, m)) return true;
            }
        return false;
    }

    /// <summary>Cột chứa dòng "HẠNG MỤC:" theo mã sheet hệ nhiều HM (VBA <c>GetMarkerCol2</c>): Công trình = E, còn lại = A.</summary>
    public static int MarkerCol2(int idx) => idx == 4 ? 5 : 1;

    /// <summary>
    /// VBA <c>FindHangMucHeaderRows</c>: mọi dòng ở cột <paramref name="markerCol"/> có "HANG MUC:" / "HANG MUC :"
    /// (sau NormUp2), không bắt đầu bằng "TONG" hay "+". Tên = phần sau dấu ":" đầu tiên của chữ gốc, Trim.
    /// Dòng trả về đếm từ 1 (như Excel). Quét đến dòng cuối có dữ liệu (kể cả dòng ẩn).
    /// </summary>
    public static IReadOnlyList<(int Row, string Name)> FindHangMucHeaderRows(ISheet ws, int markerCol)
    {
        var res = new List<(int, string)>();
        int last = ws.LastRowNum + 1;
        for (int r = 1; r <= last; r++)
        {
            var txt = ValueText(ws, r, markerCol);
            if (txt.Length == 0) continue;
            var up = VnText.NormUp(txt);
            if ((VnText.Has(up, "HANG MUC:") || VnText.Has(up, "HANG MUC :"))
                && VnText.Left(up, 4) != "TONG" && VnText.Left(up, 1) != "+")
            {
                int p = txt.IndexOf(':');
                res.Add((r, VnText.VbTrim(txt[(p + 1)..])));
            }
        }
        return res;
    }

    /// <summary>
    /// VBA <c>DetectTwoHangMuc</c>: lấy sheet có NHIỀU khối "HẠNG MỤC:" nhất trong DGCT / GTH / THKP / CT (thứ tự 3, 2, 1, 4;
    /// bằng nhau thì giữ sheet trước). Trả danh sách tên đầy đủ nếu ≥ 2 khối (cắt ở 20), ngược lại rỗng.
    /// </summary>
    public IReadOnlyList<string> DetectHangMucBlocks()
    {
        int bestCnt = 0; IReadOnlyList<(int Row, string Name)> best = Array.Empty<(int, string)>();
        foreach (var idx in new[] { 3, 2, 1, 4 })
        {
            var ws = FindSheet2(idx);
            if (ws == null) continue;
            var rows = FindHangMucHeaderRows(ws, MarkerCol2(idx));
            if (rows.Count > bestCnt) { bestCnt = rows.Count; best = rows; }
        }
        if (bestCnt < 2) return Array.Empty<string>();
        return best.Take(Math.Min(bestCnt, MaxHm)).Select(x => x.Name).ToList();
    }

    // ================================================================
    //  Tên hạng mục / dự án / công trình
    // ================================================================

    /// <summary>VBA <c>KindFromName</c>: "TB" (lắp đặt / thiết bị), "XD" (xây dựng) hoặc "".</summary>
    public static string KindFromName(string nm)
    {
        var up = VnText.NormUp(nm);
        if (VnText.Has(up, "LAP DAT THIET BI")) return "TB";
        if (VnText.Has(up, "THIET BI")) return "TB";
        if (VnText.Has(up, "LAP DAT")) return "TB";
        if (VnText.Has(up, "XAY DUNG")) return "XD";
        return "";
    }

    /// <summary>VBA <c>HmIsTB</c>: hạng mục thiết bị → mặc định in sheet TH chi phí TB.</summary>
    public static bool HmIsTB(string nm) => KindFromName(nm) == "TB";

    /// <summary>VBA <c>SafeCellText</c> = Trim(CStr(.Value)).</summary>
    public static string SafeCellText(ISheet ws, int r, int c) => VnText.VbTrim(ValueText(ws, r, c));

    /// <summary>VBA <c>IsHangMucLabel</c> (đầu vào đã NormLower).</summary>
    public static bool IsHangMucLabel(string norm) =>
        VnText.Left(norm, 8) == "hang muc" || VnText.Left(norm, 12) == "ten hang muc";

    /// <summary>VBA <c>IsDuAnLabel</c> (đầu vào đã NormLower – lưu ý NormLower đã bỏ ":" nên vế cuối gần như không bao giờ đúng, giữ như 7.1).</summary>
    public static bool IsDuAnLabel(string norm) =>
        VnText.Left(norm, 5) == "du an" || VnText.Left(norm, 8) == "ten du an" || VnText.Left(norm, 14) == "ten cong trinh"
        || (VnText.Left(norm, 10) == "cong trinh" && norm.Contains(':'));

    static readonly HashSet<string> LabelPrefixes = new() { "cong trinh", "du an", "ten cong trinh", "ten du an", "hang muc", "ten hang muc" };

    /// <summary>VBA <c>ExtractAfterColon</c>: bóc lần lượt (tối đa 10 lần) các nhãn "Hạng mục:", "Tên dự án:"… ở đầu chuỗi.</summary>
    public static string ExtractAfterColon(string s)
    {
        var cur = VnText.VbTrim(s);
        int guard = 0;
        while (true)
        {
            guard++;
            if (guard > 10) break;
            int pos = cur.IndexOf(':');
            if (pos < 0) break;
            var prefixNorm = VnText.NormLower(VnText.VbTrim(cur[..pos]));
            if (LabelPrefixes.Contains(prefixNorm)) cur = VnText.VbTrim(cur[(pos + 1)..]);
            else break;
        }
        return cur;
    }

    /// <summary>VBA <c>HmName1</c>: tên hạng mục file 1 HM – dòng "Hạng mục: …" ở A1:C10 của THKP, rồi GTH, TH chi phí TB, DGCT.</summary>
    public string HmName1()
    {
        foreach (var idx in new[] { 1, 2, 8, 3 })
        {
            var ws = FindSheet1(idx);
            if (ws == null) continue;
            for (int r = 1; r <= 10; r++)
                for (int c = 1; c <= 3; c++)
                {
                    var t = SafeCellText(ws, r, c);
                    if (t.Length == 0) continue;
                    if (!IsHangMucLabel(VnText.NormLower(t))) continue;
                    t = ExtractAfterColon(t);
                    if (t.Length > 0) return t;
                }
        }
        return "";
    }

    /// <summary>
    /// VBA <c>ReadLabelText</c>: <paramref name="which"/> = 1 tên dự án ("Tên dự án:" / "Dự án:"),
    /// 2 tên công trình ("Tên công trình:" / "Công trình:"). Đọc A1:C12 sheet THKP (không có → sheet đầu tiên).
    /// </summary>
    public string ReadLabelText(int which)
    {
        var ws = FindSheet1(1) ?? (_sheets.Count > 0 ? _sheets[0] : null);
        if (ws == null) return "";
        for (int r = 1; r <= 12; r++)
            for (int c = 1; c <= 3; c++)
            {
                var t = SafeCellText(ws, r, c);
                int p = t.IndexOf(':') + 1;          // InStr, đếm từ 1
                if (p > 1 && p < 30)
                {
                    var up = VnText.VbTrim(VnText.NormUp(t[..(p - 1)]));
                    if ((which == 1 && (up == "TEN DU AN" || up == "DU AN")) ||
                        (which == 2 && (up == "TEN CONG TRINH" || up == "CONG TRINH")))
                        return VnText.VbTrim(t[p..]);
                }
            }
        return "";
    }
}
