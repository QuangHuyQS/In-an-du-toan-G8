using System.Text.Json;
using System.Text.Json.Serialization;

namespace InAnG8.Core.Plan;

/// <summary>
/// Kế hoạch in 1 FILE dự toán (bản 2 – dạng "danh sách thao tác").
/// Pha ĐỌC (C#, NPOI) quyết định mọi thứ dựa trên giá trị ô → thao tác cụ thể (ẩn dòng, định dạng số, tên…);
/// những gì phải ĐO bằng máy in nền (AutoFit, ô ###) là thao tác "Host*" – host tự đo rồi làm.
/// Host mở file (chỉ đọc, trong bộ nhớ) 1 lần, chạy Steps, rồi lần lượt từng Pdfs[i]: chạy Steps của nó và xuất
/// các sheet trong Sheets (đúng thứ tự) ra 1 PDF. Trạng thái dồn qua các PDF giống 7.1 (file nhiều HM).
/// </summary>
public sealed record PrintPlan
{
    public int Version { get; init; } = 2;
    public required string Source { get; init; }
    public List<PlanOp> Steps { get; init; } = new();
    public required List<PdfJob> Pdfs { get; init; }
    /// <summary>
    /// ScreenUpdating lúc Workbooks.Open: 7.1 API_ProcessFile mở khi còn True (mặc định); TongRun tắt ScreenUpdating trước
    /// khi mở file chi tiết (TongOpenWb) → file tổng đặt false. Excel co chiều cao dòng khi mở theo trạng thái này.
    /// </summary>
    public bool OpenScreenUpdating { get; init; } = true;

    public static readonly JsonSerializerOptions Json = new()
    {
        WriteIndented = true,
        PropertyNamingPolicy = JsonNamingPolicy.CamelCase,
        DefaultIgnoreCondition = JsonIgnoreCondition.WhenWritingNull,
        Encoder = System.Text.Encodings.Web.JavaScriptEncoder.UnsafeRelaxedJsonEscaping,
    };
    public string ToJson() => JsonSerializer.Serialize(this, Json);
    public static PrintPlan FromJson(string s) => JsonSerializer.Deserialize<PrintPlan>(s, Json)!;
}

public sealed record PdfJob
{
    public required string Output { get; init; }
    /// <summary>Tên sheet in, theo thứ tự trong PDF (có thể là bản chép tạm do CopySheet tạo).</summary>
    public required List<string> Sheets { get; init; }
    public List<PlanOp> Steps { get; init; } = new();
    /// <summary>Thao tác chạy SAU khi xuất (vd hiện lại khối đã ẩn cho HM sau, xóa sheet tạm).</summary>
    public List<PlanOp> After { get; init; } = new();
    /// <summary>
    /// true = xếp các sheet in lên ĐẦU sổ theo thứ tự (7.1 file 1 HM: MoveTabsInOrderWbk – Move Before:=Sheets(pos));
    /// false = xếp nối nhau sau sheet in đầu tiên (7.1 nhiều HM: ExportSheetGroupToPdf2 – Move After).
    /// </summary>
    public bool MoveToFront { get; init; }
}

/// <summary>Một thao tác trên 1 sheet. Địa chỉ dạng A1 (cột chữ, dòng 1-based) như Excel.</summary>
[JsonPolymorphic(TypeDiscriminatorPropertyName = "op")]
[JsonDerivedType(typeof(SetRowsHidden), "rowsHidden")]
[JsonDerivedType(typeof(SetColsHidden), "colsHidden")]
[JsonDerivedType(typeof(SetColWidth), "colWidth")]
[JsonDerivedType(typeof(SetRowHeight), "rowHeight")]
[JsonDerivedType(typeof(UnMerge), "unmerge")]
[JsonDerivedType(typeof(Merge), "merge")]
[JsonDerivedType(typeof(SetText), "text")]
[JsonDerivedType(typeof(SetNumberFormat), "numFmt")]
[JsonDerivedType(typeof(SetBorder), "border")]
[JsonDerivedType(typeof(HairToThin), "hairToThin")]
[JsonDerivedType(typeof(SetFont), "font")]
[JsonDerivedType(typeof(SetAlign), "align")]
[JsonDerivedType(typeof(ClearComments), "clearComments")]
[JsonDerivedType(typeof(DisplayZeros), "displayZeros")]
[JsonDerivedType(typeof(PageSetup), "pageSetup")]
[JsonDerivedType(typeof(HostAutoFitCols), "hostAutoFitCols")]
[JsonDerivedType(typeof(HostAutoFitRows), "hostAutoFitRows")]
[JsonDerivedType(typeof(HostFixHash), "hostFixHash")]
[JsonDerivedType(typeof(HostProc), "hostProc")]
[JsonDerivedType(typeof(CopySheet), "copySheet")]
[JsonDerivedType(typeof(DeleteSheet), "deleteSheet")]
[JsonDerivedType(typeof(SheetVisible), "sheetVisible")]
[JsonDerivedType(typeof(ResetPageBreaks), "resetPageBreaks")]
[JsonDerivedType(typeof(Calculate), "calculate")]
[JsonDerivedType(typeof(SetColMinWidth), "colMinWidth")]
[JsonDerivedType(typeof(ScreenUpdating), "screenUpdating")]
[JsonDerivedType(typeof(UnhideAllRows), "unhideAllRows")]
public abstract record PlanOp
{
    public required string Sheet { get; init; }
    /// <summary>Hàm 7.1 sinh ra thao tác này (để dò khi lệch).</summary>
    public string? From { get; init; }
}

/// <summary>Ẩn/hiện các khoảng dòng [đầu, cuối] (1-based, gồm cả 2 đầu).</summary>
public sealed record SetRowsHidden : PlanOp { public required List<int[]> Ranges { get; init; } public bool Hidden { get; init; } = true; }
/// <summary>Ẩn/hiện các khoảng cột [đầu, cuối] (1-based).</summary>
public sealed record SetColsHidden : PlanOp { public required List<int[]> Ranges { get; init; } public bool Hidden { get; init; } = true; }
public sealed record SetColWidth : PlanOp { public int Col { get; init; } public int ColTo { get; init; } public double Width { get; init; } }
public sealed record SetRowHeight : PlanOp { public int Row { get; init; } public int RowTo { get; init; } public double Height { get; init; } }
public sealed record UnMerge : PlanOp { public required string Range { get; init; } }
public sealed record Merge : PlanOp { public required string Range { get; init; } }
/// <summary>Ghi chữ (thay cả công thức) vào ô.</summary>
public sealed record SetText : PlanOp { public required string Cell { get; init; } public required string Text { get; init; } }
/// <summary>Đặt định dạng số cho danh sách ô/vùng (gom nhiều ô cùng định dạng).</summary>
public sealed record SetNumberFormat : PlanOp { public required List<string> Cells { get; init; } public required string Format { get; init; } }
/// <summary>Kẻ viền: edge = top|bottom|left|right|insideH|insideV; weight = hair|thin|medium|thick; style = continuous|none.</summary>
/// <para>KeepColor = true: giữ màu nét cũ (7.1 HairToThin chỉ đổi LineStyle + Weight); false: màu tự động (xlAutomatic).</para>
public sealed record SetBorder : PlanOp { public required string Range { get; init; } public required string Edge { get; init; } public string Weight { get; init; } = "thin"; public string Style { get; init; } = "continuous"; public bool KeepColor { get; init; } }
/// <summary>Đổi mọi nét viền "hair" trong vùng thành "thin" (Excel in hair quá mờ).</summary>
public sealed record HairToThin : PlanOp { public required string Range { get; init; } }
public sealed record SetFont : PlanOp { public required string Range { get; init; } public bool? Bold { get; init; } public bool? Italic { get; init; } public double? Size { get; init; } public int? ColorRgb { get; init; } }
public sealed record SetAlign : PlanOp { public required string Range { get; init; } public bool? Wrap { get; init; } public string? Horizontal { get; init; } public string? Vertical { get; init; } public bool? Shrink { get; init; } }
public sealed record ClearComments : PlanOp;
public sealed record DisplayZeros : PlanOp { public bool Show { get; init; } }

/// <summary>Thiết lập trang. Trường null = giữ nguyên. Lề tính bằng cm.</summary>
public sealed record PageSetup : PlanOp
{
    public string? PrintArea { get; init; }
    public string? TitleRows { get; init; }
    public string? Orientation { get; init; }   // portrait | landscape
    public string? Paper { get; init; }         // A4 | A3
    public bool? Zoom { get; init; }            // false = co theo FitTo
    public int? ZoomPercent { get; init; }
    public int? FitToWide { get; init; }
    public int? FitToTall { get; init; }        // 0 = tự do (False)
    public double[]? MarginsCm { get; init; }   // trái, phải, trên, dưới, header, footer
    public bool? CenterH { get; init; }
    public bool? BlackWhite { get; init; }
    public bool ClearHeaderFooter { get; init; }
}

/// <summary>Host đo: AutoFit các cột (vd cột số) – Mode quyết định luật 7.1 nào (AutoFitNumericColumns / AutoFitNum2…).</summary>
public sealed record HostAutoFitCols : PlanOp { public required string Cols { get; init; } public string? Mode { get; init; } public double? MinWidth { get; init; } }
/// <summary>Host đo: AutoFit chiều cao các dòng. Rows = "8:20,22:45" (có thể nhiều khoảng – pha ĐỌC chỉ đưa dòng đang hiện,
/// vì AutoFit dòng ẩn làm Excel hiện lại dòng đó).</summary>
public sealed record HostAutoFitRows : PlanOp { public required string Rows { get; init; } }
/// <summary>Hiện sheet đang ẩn (7.1: FindSheetByMarkerOrName mã 5 / TongSetDisplayZeros cho hiện sheet Giá tháng).</summary>
public sealed record SheetVisible : PlanOp;
/// <summary>ws.ResetAllPageBreaks.</summary>
public sealed record ResetPageBreaks : PlanOp;
/// <summary>Application.Calculate (tính lại cả sổ; sheet = sheet đang kích hoạt như 7.1).</summary>
public sealed record Calculate : PlanOp;
/// <summary>Cột nhỏ hơn Min thì nới bằng Min (7.1 EnsureMinWidth). Đọc độ rộng hiện tại của host (sau AutoFit).</summary>
/// <summary>Application.ScreenUpdating (7.1 bật/tắt giữa các bước – Excel tự giãn chiều cao dòng xuống dòng theo trạng thái này).</summary>
public sealed record ScreenUpdating : PlanOp { public bool On { get; init; } }
public sealed record SetColMinWidth : PlanOp { public int Col { get; init; } public double Min { get; init; } }
/// <summary>Host đo: ô hiện ### trong vùng in → nới cột (≤ +30 %, ít nhất +3) rồi thu chữ riêng ô đó (FixHashCells 7.1).</summary>
public sealed record HostFixHash : PlanOp { public string? Range { get; init; } }

/// <summary>
/// Thủ tục 7.1 cần ĐO của máy in nền, chuyển 1:1 sang từng host (Excel: C#/COM; LO: Python/UNO).
/// Name = tên thủ tục VBA (vd "EnsureMinWidth", "CTWrapDanhMuc", "GiaThangWrapGhiChu", "EnsureBottomBorders"); Args tùy thủ tục.
/// </summary>
public sealed record HostProc : PlanOp { public required string Name { get; init; } public List<string>? Args { get; init; } }

public sealed record DeleteSheet : PlanOp;

/// <summary>ws.Cells.EntireRow.Hidden = False – hiện MỌI dòng của sheet (7.1 nhiều HM làm trước khi đo / tách khối).</summary>
public sealed record UnhideAllRows : PlanOp;

/// <summary>Chép sheet thành bản tạm (in khối HM khác của cùng sheet trong 1 PDF ghép – ExportSheetGroupToPdf2).</summary>
public sealed record CopySheet : PlanOp { public required string NewName { get; init; } }
