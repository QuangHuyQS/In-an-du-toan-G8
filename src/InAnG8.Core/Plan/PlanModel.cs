using InAnG8.Core.Detect;
using NPOI.SS.UserModel;
using NPOI.SS.Util;

namespace InAnG8.Core.Plan;

/// <summary>
/// Mô hình sổ dự toán TRONG BỘ NHỚ của pha ĐỌC: sổ NPOI + trạng thái hiện/ẩn sheet.
/// Mỗi thao tác planner sinh ra (ẩn dòng, ghi chữ, gộp ô…) vừa được GHI vào danh sách op, vừa được ÁP lên mô hình,
/// để các quyết định sau thấy đúng trạng thái Excel lúc macro 7.1 chạy tới bước đó (dòng đã ẩn, chữ đã đổi…).
/// Thao tác do host đo (AutoFit, ###) không áp lên mô hình.
/// </summary>
public sealed class PlanModel
{
    public DtWorkbook Dt { get; }
    public IWorkbook Wb => Dt.Workbook;
    /// <summary>Nơi ghi op hiện tại (Steps của plan hoặc của 1 PDF).</summary>
    public List<PlanOp> Sink { get; set; } = new();
    readonly Dictionary<ISheet, bool> _vis = new();

    public PlanModel(DtWorkbook dt)
    {
        Dt = dt;
        foreach (var s in dt.Sheets) _vis[s] = dt.IsVisible(s);
    }

    public IReadOnlyList<ISheet> Sheets => Dt.Sheets;
    public bool IsVisible(ISheet s) => _vis[s];

    /// <summary>DtWorkbook.FindSheet1/2(5) có thể cho hiện sheet Giá tháng – phát op hiện sheet tương ứng.</summary>
    public void SyncVisibility(string from)
    {
        foreach (var s in Dt.Sheets)
            if (!_vis[s] && Dt.IsVisible(s)) { _vis[s] = true; Emit(new SheetVisible { Sheet = s.SheetName, From = from }); }
    }

    /// <summary>ws.Visible = xlSheetVisible.</summary>
    public void MakeVisible(ISheet s, string from)
    {
        if (_vis[s]) return;
        _vis[s] = true;
        Emit(new SheetVisible { Sheet = s.SheetName, From = from });
    }

    public void Emit(PlanOp op) => Sink.Add(op);

    // ------------------------------------------------------------
    //  Dòng / cột
    // ------------------------------------------------------------

    public static bool RowHidden(ISheet ws, int r) => ws.GetRow(r - 1)?.ZeroHeight ?? false;

    /// <summary>
    /// UsedRange.Row + UsedRange.Rows.Count - 1 (xấp xỉ): dòng cuối có bản ghi dòng / ô trong file.
    /// !! Excel tính UsedRange theo ô có giá trị hoặc định dạng; bản ghi dòng chỉ có chiều cao có thể làm lệch.
    /// </summary>
    public static int UsedLastRow(ISheet ws)
    {
        for (int r = ws.LastRowNum; r >= 0; r--)
        {
            var row = ws.GetRow(r);
            if (row == null) continue;
            if (row.LastCellNum > 0 || row.ZeroHeight || row.IsFormatted) return r + 1;
        }
        return 0;
    }

    /// <summary>Ẩn / hiện các dòng (1-based). onlyChanges = chỉ phát op cho dòng thực sự đổi trạng thái.</summary>
    public void SetRowsHidden(ISheet ws, IEnumerable<int> rows, bool hidden, string from, bool onlyChanges = true)
    {
        var list = new List<int>();
        foreach (var r in rows)
        {
            if (onlyChanges && RowHidden(ws, r) == hidden) continue;
            list.Add(r);
            var row = ws.GetRow(r - 1) ?? ws.CreateRow(r - 1);
            row.ZeroHeight = hidden;
        }
        if (list.Count == 0) return;
        Emit(new SetRowsHidden { Sheet = ws.SheetName, From = from, Hidden = hidden, Ranges = ToRanges(list) });
    }

    /// <summary>ws.Cells.EntireRow.Hidden = False: hiện mọi dòng (luôn phát op).</summary>
    public void UnhideAllRows(ISheet ws, string from)
    {
        for (int r = 0; r <= ws.LastRowNum; r++)
        {
            var row = ws.GetRow(r);
            if (row != null && row.ZeroHeight) row.ZeroHeight = false;
        }
        Emit(new UnhideAllRows { Sheet = ws.SheetName, From = from });
    }

    /// <summary>
    /// src.Copy After:=src rồi đặt tên <paramref name="newName"/> (7.1 CopySheetTemp – in GHÉP, sheet dùng lại cho HM sau).
    /// Mô hình chép bằng NPOI CloneSheet (giữ dòng ẩn, độ rộng cột, gộp ô, chữ đã đổi) và xếp ngay sau sheet gốc.
    /// </summary>
    public ISheet CopySheet(ISheet src, string newName, string from)
    {
        int si = Wb.GetSheetIndex(src);
        var cp = Wb.CloneSheet(si);
        Wb.SetSheetName(Wb.GetSheetIndex(cp), newName);
        Dt.AddSheetAfter(src, cp);
        _vis[cp] = true;
        Emit(new CopySheet { Sheet = src.SheetName, NewName = newName, From = from });
        return cp;
    }

    /// <summary>Xóa sheet (7.1 CleanupTmpSheets) – chỉ phát op; mô hình giữ sheet (không còn dùng tới).</summary>
    public void DeleteSheet(ISheet ws, string from) => Emit(new DeleteSheet { Sheet = ws.SheetName, From = from });

    /// <summary>Có sheet tên này chưa (so không phân biệt hoa thường như StrComp vbTextCompare).</summary>
    public bool SheetNameExists(string nm) => Sheets.Any(s => string.Equals(s.SheetName, nm, StringComparison.OrdinalIgnoreCase));

    /// <summary>Ẩn / hiện khoảng cột [c1, c2] (1-based) – luôn phát op (như 7.1 gán .Hidden).</summary>
    public void SetColsHidden(ISheet ws, int c1, int c2, bool hidden, string from)
    {
        for (int c = c1; c <= c2; c++) ws.SetColumnHidden(c - 1, hidden);
        Emit(new SetColsHidden { Sheet = ws.SheetName, From = from, Hidden = hidden, Ranges = new() { new[] { c1, c2 } } });
    }

    /// <summary>Độ rộng cột (ký tự, như ColumnWidth của Excel). Mô hình chỉ xấp xỉ (×256).</summary>
    public void SetColWidth(ISheet ws, int c1, int c2, double w, string from)
    {
        for (int c = c1; c <= c2; c++) ws.SetColumnWidth(c - 1, (int)Math.Round(w * 256));
        Emit(new SetColWidth { Sheet = ws.SheetName, From = from, Col = c1, ColTo = c2, Width = w });
    }

    /// <summary>Độ rộng cột trong file (ký tự) – xấp xỉ ColumnWidth của Excel.</summary>
    public static double ColWidth(ISheet ws, int c) => ws.GetColumnWidth(c - 1) / 256.0;

    // ------------------------------------------------------------
    //  Ô
    // ------------------------------------------------------------

    /// <summary>ws.Cells(r, c).Value = text (thay cả công thức).</summary>
    public void SetText(ISheet ws, int r, int c, string text, string from)
    {
        var row = ws.GetRow(r - 1) ?? ws.CreateRow(r - 1);
        var cell = row.GetCell(c - 1) ?? row.CreateCell(c - 1);
        if (cell.CellType == CellType.Formula) cell.SetCellFormula(null);
        cell.SetCellValue(text);
        Emit(new SetText { Sheet = ws.SheetName, From = from, Cell = Vba71.ColL(c) + r, Text = text });
    }

    /// <summary>Ô (r, c) nằm trong vùng gộp (Range.MergeCells).</summary>
    public static bool InMerge(ISheet ws, int r, int c)
    {
        for (int k = 0; k < ws.NumMergedRegions; k++)
            if (ws.GetMergedRegion(k).IsInRange(r - 1, c - 1)) return true;
        return false;
    }

    /// <summary>Range.UnMerge: bỏ mọi vùng gộp giao với vùng.</summary>
    public void UnMerge(ISheet ws, int r1, int c1, int r2, int c2, string from)
    {
        var box = new CellRangeAddress(r1 - 1, r2 - 1, c1 - 1, c2 - 1);
        for (int k = ws.NumMergedRegions - 1; k >= 0; k--)
            if (ws.GetMergedRegion(k).Intersects(box)) ws.RemoveMergedRegion(k);
        Emit(new UnMerge { Sheet = ws.SheetName, From = from, Range = Addr(r1, c1, r2, c2) });
    }

    /// <summary>Range.Merge (DisplayAlerts = False: giữ giá trị ô trên-trái, xóa giá trị các ô khác).</summary>
    public void Merge(ISheet ws, int r1, int c1, int r2, int c2, string from)
    {
        var box = new CellRangeAddress(r1 - 1, r2 - 1, c1 - 1, c2 - 1);
        for (int k = ws.NumMergedRegions - 1; k >= 0; k--)
            if (ws.GetMergedRegion(k).Intersects(box)) ws.RemoveMergedRegion(k);
        if (r1 != r2 || c1 != c2)
        {
            for (int r = r1; r <= r2; r++)
                for (int c = c1; c <= c2; c++)
                    if (r != r1 || c != c1) ws.GetRow(r - 1)?.GetCell(c - 1)?.SetBlank();
            ws.AddMergedRegion(box);
        }
        Emit(new Merge { Sheet = ws.SheetName, From = from, Range = Addr(r1, c1, r2, c2) });
    }

    // ------------------------------------------------------------
    //  Tiện ích
    // ------------------------------------------------------------

    public static string Addr(int r1, int c1, int r2, int c2) =>
        r1 == r2 && c1 == c2 ? $"{Vba71.ColL(c1)}{r1}" : $"{Vba71.ColL(c1)}{r1}:{Vba71.ColL(c2)}{r2}";

    /// <summary>Danh sách số → các khoảng liên tiếp [đầu, cuối].</summary>
    public static List<int[]> ToRanges(IEnumerable<int> nums)
    {
        var res = new List<int[]>();
        foreach (var n in nums.Distinct().OrderBy(x => x))
        {
            if (res.Count > 0 && res[^1][1] == n - 1) res[^1][1] = n;
            else res.Add(new[] { n, n });
        }
        return res;
    }

    /// <summary>Gom danh sách ô (r, c) thành các vùng chữ nhật "A1:C5" (gom theo dòng rồi theo cột).</summary>
    public static List<string> ToAreas(IEnumerable<(int R, int C)> cells)
    {
        // 1) mỗi dòng: các đoạn cột liên tiếp
        var runs = new List<(int R, int C1, int C2)>();
        foreach (var g in cells.Distinct().GroupBy(x => x.R).OrderBy(g => g.Key))
            foreach (var cr in ToRanges(g.Select(x => x.C)))
                runs.Add((g.Key, cr[0], cr[1]));
        // 2) đoạn cùng [C1, C2] ở các dòng liên tiếp → 1 khối
        var open = new Dictionary<(int, int), (int R1, int R2)>();
        var res = new List<(int R1, int C1, int R2, int C2)>();
        foreach (var (r, c1, c2) in runs)
        {
            var key = (c1, c2);
            if (open.TryGetValue(key, out var b) && b.R2 == r - 1) open[key] = (b.R1, r);
            else
            {
                if (open.TryGetValue(key, out var old)) res.Add((old.R1, c1, old.R2, c2));
                open[key] = (r, r);
            }
        }
        foreach (var kv in open) res.Add((kv.Value.R1, kv.Key.Item1, kv.Value.R2, kv.Key.Item2));
        return res.OrderBy(x => x.R1).ThenBy(x => x.C1).Select(x => Addr(x.R1, x.C1, x.R2, x.C2)).ToList();
    }
}
