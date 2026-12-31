using InAnG8.Core.Plan;

namespace InAnG8.Hosts.Excel;

/// <summary>Chạy từng PlanOp trên workbook đang mở (luồng STA của Excel). Lỗi 1 thao tác → ghi cảnh báo, chạy tiếp (như On Error Resume Next của 7.1).</summary>
internal sealed class OpRunner(dynamic app, dynamic wb, List<string> warn)
{
    const int xlEdgeBottom = 9, xlEdgeTop = 8, xlEdgeLeft = 7, xlEdgeRight = 10, xlInsideH = 12, xlInsideV = 11;
    const int xlContinuous = 1, xlNone = -4142, xlHairline = 1, xlThin = 2, xlMedium = -4138, xlThick = 4;
    const int xlAutomatic = -4105, xlCenter = -4108, xlLeft = -4131, xlRight = -4152, xlTop = -4160, xlBottom = -4107;
    const double HASH_MAX_GROW = 1.3;
    /// <summary>Op chạy lâu hơn mức này (giây) → ghi vào cảnh báo để dò chỗ chậm.</summary>
    public static double SlowSec = 2;

    dynamic Ws(string name) => wb.Worksheets[name];

    // Lời gọi qua `dynamic` không gửi LCID en-US như VBA → gán NumberFormat "#,##0" bị Excel hiểu theo kiểu địa phương
    // (ra "#.##0"). Chỗ nhạy locale gọi qua InvokeMember kèm văn hóa en-US.
    static readonly System.Globalization.CultureInfo En = System.Globalization.CultureInfo.GetCultureInfo("en-US");
    // So trong nhat ky / bao cao: dang Viet (. nghin, , thap phan) - người dùng 05/12
    static readonly System.Globalization.CultureInfo Vn = InAnG8.Core.VnSo.Vn;
    const System.Reflection.BindingFlags GetP = System.Reflection.BindingFlags.GetProperty, SetP = System.Reflection.BindingFlags.SetProperty;
    /// <summary>
    /// ws.Range(address) – plan ghi địa chỉ nhiều vùng ngăn bằng ","; Excel qua COM tách vùng theo DẤU NGĂN DANH SÁCH CỦA MÁY
    /// (Application.International(xlListSeparator), vd ";") → đổi trước khi gọi.
    /// </summary>
    dynamic Rng(dynamic ws, string addr)
    {
        _sep ??= (string)app.International[5];
        return ws.Range[_sep == "," ? addr : addr.Replace(",", _sep)];
    }
    string? _sep;
    static void SetEn(dynamic obj, string prop, object val) { object o = obj; o.GetType().InvokeMember(prop, SetP, null, o, new[] { val }, En); }

    public void Run(PlanOp op)
    {
        var t0 = System.Diagnostics.Stopwatch.StartNew();
        try { Do(op); }
        catch (Exception e) { warn.Add($"{op.GetType().Name} [{op.Sheet}] ({op.From}): {e.Message}"); }
        var watch = Environment.GetEnvironmentVariable("INAN_WATCH");   // dò lỗi: "Sheet!dòng" – ghi khi chiều cao dòng đổi
        if (!string.IsNullOrEmpty(watch))
        {
            try
            {
                var p = watch.Split('!');
                double h = Ws(p[0]).Rows[int.Parse(p[1])].RowHeight;
                if (h != _watchH) warn.Add($"WATCH {watch} {_watchH}→{h} sau {op.GetType().Name} ({op.From}) [{op.Sheet}]");
                _watchH = h;
            }
            catch { }
        }
        var wc = Environment.GetEnvironmentVariable("INAN_WATCHCOL");   // dò lỗi: "Sheet!E:H" – ghi khi độ rộng cột đổi
        if (!string.IsNullOrEmpty(wc))
        {
            try
            {
                var p = wc.Split('!'); dynamic cols = Ws(p[0]).Range[p[1]].Columns;
                var ws2 = new List<string>(); foreach (dynamic c in cols) ws2.Add($"{(double)c.ColumnWidth:0.00}");
                var cw = string.Join(" ", ws2);
                if (cw != _watchC) warn.Add($"WATCHCOL {wc} {_watchC}→{cw} sau {op.GetType().Name} ({op.From}) [{op.Sheet}]");
                _watchC = cw;
            }
            catch { }
        }
        if (t0.Elapsed.TotalSeconds >= SlowSec) warn.Add($"chậm {t0.Elapsed.TotalSeconds:0.0}s: {op.GetType().Name} [{op.Sheet}] ({op.From})");
    }

    void Do(PlanOp op)
    {
        dynamic ws = op is DeleteSheet ? null! : Ws(op.Sheet);
        switch (op)
        {
            case SetRowsHidden o:
                foreach (var r in o.Ranges) ws.Rows[$"{r[0]}:{r[1]}"].Hidden = o.Hidden;
                break;
            case SetColsHidden o:
                foreach (var c in o.Ranges) ws.Range[ws.Cells[1, c[0]], ws.Cells[1, c[1]]].EntireColumn.Hidden = o.Hidden;
                break;
            case SetColWidth o:
                ws.Range[ws.Cells[1, o.Col], ws.Cells[1, Math.Max(o.Col, o.ColTo)]].EntireColumn.ColumnWidth = o.Width;
                break;
            case SetRowHeight o:
                ws.Rows[$"{o.Row}:{Math.Max(o.Row, o.RowTo)}"].RowHeight = o.Height;
                break;
            case UnMerge o: ws.Range[o.Range].UnMerge(); break;
            case Merge o: ws.Range[o.Range].Merge(); break;
            case SetText o: ws.Range[o.Cell].Value = o.Text; break;
            case SetNumberFormat o:
                // Range nhiều vùng: địa chỉ tối đa ~255 ký tự → chia lô
                foreach (var lo in Chunk(o.Cells)) SetEn(Rng(ws, lo), "NumberFormat", o.Format);
                break;
            case SetBorder o:
            {
                // Range 1 vùng chữ nhật (pha ĐỌC gom vùng)
                dynamic b = Rng(ws, o.Range).Borders[Edge(o.Edge)];
                if (o.Style == "none") b.LineStyle = xlNone;
                else { b.LineStyle = xlContinuous; b.Weight = Weight(o.Weight); if (!o.KeepColor) b.ColorIndex = xlAutomatic; }
                break;
            }
            case HairToThin o:
            {
                dynamic rg = ws.Range[o.Range];
                HairToThinRows(ws, (int)rg.Row, (int)rg.Row + (int)rg.Rows.Count - 1, (int)rg.Column, (int)rg.Column + (int)rg.Columns.Count - 1, true);
                break;
            }
            case SetFont o:
            {
                dynamic f = ws.Range[o.Range].Font;
                if (o.Bold is bool b) f.Bold = b;
                if (o.Italic is bool i) f.Italic = i;
                if (o.Size is double s) f.Size = s;
                if (o.ColorRgb is int c) f.Color = c;
                break;
            }
            case SetAlign o:
            {
                dynamic rg = ws.Range[o.Range];
                if (o.Wrap is bool w) rg.WrapText = w;
                if (o.Shrink is bool sh) rg.ShrinkToFit = sh;
                if (o.Horizontal != null) rg.HorizontalAlignment = Align(o.Horizontal);
                if (o.Vertical != null) rg.VerticalAlignment = Align(o.Vertical);
                break;
            }
            case ClearComments: ws.Cells.ClearComments(); break;
            case DisplayZeros o:
                // 7.1 TongSetDisplayZeros: đặt qua cửa sổ của từng sheet
                ws.Activate(); wb.Windows[1].DisplayZeros = o.Show; break;
            case PageSetup o: ApplyPageSetup(ws, o); break;
            case HostAutoFitCols o: ws.Columns[o.Cols].AutoFit(); break;
            case HostAutoFitRows o:
                // Range("8:20,22:45").EntireRow.AutoFit – chia lô vì địa chỉ nhiều vùng tối đa ~255 ký tự
                foreach (var lo in Chunk(o.Rows.Split(',').ToList())) Rng(ws, lo).EntireRow.AutoFit();
                break;
            case SetColMinWidth o:          // EnsureMinWidth 7.1
            {
                dynamic c = ws.Columns[o.Col];
                if ((double)c.ColumnWidth < o.Min) c.ColumnWidth = o.Min;
                break;
            }
            case SheetVisible: ws.Visible = -1; break;   // xlSheetVisible
            case ScreenUpdating o: app.ScreenUpdating = o.On; break;
            case ResetPageBreaks: ws.ResetAllPageBreaks(); break;
            case Calculate: ws.Activate(); app.Calculate(); break;
            case HostFixHash: FixHashCells(ws); break;
            case HostProc o: Proc(ws, o); break;
            case CopySheet o:
            {
                ws.Copy(After: ws);
                dynamic cp = wb.ActiveSheet;
                cp.Name = o.NewName;
                break;
            }
            case DeleteSheet o: app.DisplayAlerts = false; Ws(o.Sheet).Delete(); break;
            case UnhideAllRows: ws.Cells.EntireRow.Hidden = false; break;
            default: throw new NotSupportedException(op.GetType().Name);
        }
    }

    /// <summary>Xếp các sheet in liền nhau đúng thứ tự, chọn nhóm, xuất 1 PDF (ExportSheetGroupToPdf2 / AlignAndExportOneWorkbook).</summary>
    public void Export(List<string> sheets, string pdf, bool moveToFront, ICollection<string>? onlyOrphans = null)
    {
        if (moveToFront)
        {   // MoveTabsInOrderWbk: ws(ol(pos)).Move Before:=wbk.Sheets(pos)
            for (int i = 0; i < sheets.Count; i++)
                try { Ws(sheets[i]).Move(Before: wb.Sheets[i + 1]); } catch { }
        }
        else
            for (int i = 1; i < sheets.Count; i++) Ws(sheets[i]).Move(After: Ws(sheets[i - 1]));
        wb.Activate();
        if (Environment.GetEnvironmentVariable("INAN_TRANGLE") != "0")
            foreach (var n in onlyOrphans ?? sheets)
                try { FixOrphans(Ws(n), n); } catch (Exception e) { warn.Add($"TRANG LE [{n}] loi {e.Message}"); }
        if (File.Exists(pdf)) File.Delete(pdf);
        Directory.CreateDirectory(Path.GetDirectoryName(pdf)!);
        try { wb.Sheets[sheets.ToArray<object>()].Select(); }
        catch
        {
            Ws(sheets[0]).Select();
            for (int i = 1; i < sheets.Count; i++) Ws(sheets[i]).Select(false);
        }
        // Type xlTypePDF=0, Quality xlQualityStandard=0
        wb.ActiveSheet.ExportAsFixedFormat(0, pdf, 0, false, false, Type.Missing, Type.Missing, false);
        try { Ws(sheets[0]).Select(); } catch { }   // bỏ group ngay (7.1)
        if (!File.Exists(pdf)) throw new IOException("Excel không tạo được PDF " + pdf);
    }

    // ---------------- Trang lẻ (người dùng 04/12) ----------------
    // Trang cuối 1–2 dòng → co tỉ lệ in vừa đủ dồn lên trang trước (co không quá 10 % tỉ lệ đang có);
    // trang cuối 3–5 dòng (hoặc không co được) → ngắt trang sớm cho trang cuối đủ 6 dòng. Cùng luật với host LO (inan_lo.py).
    const int OrphanRows = 2, OrphanMin = 6; const double OrphanMaxCo = 10;

    void FixOrphans(dynamic ws, string name)
    {
        string pa = ws.PageSetup.PrintArea;
        if (string.IsNullOrEmpty(pa)) return;
        dynamic rg = ws.Range[pa];
        int r1 = int.MaxValue, r2 = 0, c1 = int.MaxValue, c2 = 0;
        foreach (dynamic ar in rg.Areas)
        {
            r1 = Math.Min(r1, (int)ar.Row); r2 = Math.Max(r2, (int)ar.Row + (int)ar.Rows.Count - 1);
            c1 = Math.Min(c1, (int)ar.Column); c2 = Math.Max(c2, (int)ar.Column + (int)ar.Columns.Count - 1);
        }
        try { app.PrintCommunication = true; } catch { }
        bool Vis(int r) => !(bool)ws.Rows[r].Hidden && (double)ws.Rows[r].RowHeight > 0;
        (int P, int W, int n, int last, List<int> rb) Pages()
        {
            int _pc = ws.PageSetup.Pages.Count;   // bắt Excel tính lại trang: HPageBreaks đọc ngay sau đổi Zoom còn số cũ
            var rb = new List<int>();
            foreach (dynamic b in ws.HPageBreaks) { int r = b.Location.Row; if (r > r1 && r <= r2) rb.Add(r); }
            int w = 1;
            foreach (dynamic b in ws.VPageBreaks) { int c = b.Location.Column; if (c > c1 && c <= c2) w++; }
            rb.Sort();
            int last = rb.Count > 0 ? rb[^1] : r1, n = 0;
            for (int r = last; r <= r2 && n < OrphanMin; r++) if (Vis(r)) n++;
            return (rb.Count + 1, w, n, last, rb);
        }
        var (P, W, n, last, rb0) = Pages();
        if (P < 2 || n >= OrphanMin) return;
        dynamic ps = ws.PageSetup;
        object oldZoom = ps.Zoom, oldW = ps.FitToPagesWide, oldT = ps.FitToPagesTall;
        bool fit = oldZoom is bool;
        void Restore()
        {
            if (fit) { ps.Zoom = false; ps.FitToPagesWide = oldW; ps.FitToPagesTall = oldT; }
            else ps.Zoom = oldZoom;
        }
        (int P, int W, int n, int last, List<int> rb) At(int z) { ps.Zoom = z; return Pages(); }
        // tỉ lệ đang in: «vừa W trang ngang» → số lớn nhất (≤ 100) còn W trang ngang
        int s0;
        if (fit)
        {
            int lo = 10, hi = 100;
            while (lo < hi) { int m = (lo + hi + 1) / 2; if (At(m).W <= W) lo = m; else hi = m - 1; }
            s0 = lo;
        }
        else s0 = Convert.ToInt32(oldZoom);
        if (n <= OrphanRows)
        {
            int s1 = s0;
            if (At(s0).P > P - 1)
            {
                int lo = 10, hi = s0;
                while (lo < hi) { int m = (lo + hi + 1) / 2; if (At(m).P <= P - 1) lo = m; else hi = m - 1; }
                s1 = lo;
            }
            if (s1 < s0 && s0 - s1 <= s0 * OrphanMaxCo / 100 && At(s1).P == P - 1)
            {
                warn.Add($"TRANG LE [{name}] trang cuoi {n} dong -> co ti le in {s0}% -> {s1}% ({P} -> {P - 1} trang)");
                return;
            }
        }
        // ngắt sớm: Excel bỏ qua ngắt tay khi «vừa N trang» → in ở tỉ lệ cố định s0
        var (P0, _, n0, last0, rb) = At(s0);
        if (P0 != P || n0 >= OrphanMin) { Restore(); return; }
        int prev = rb.Count >= 2 ? rb[^2] : r1;
        int bRow = last0, k = 0;
        while (k < OrphanMin - n0 && bRow > prev + 1) { bRow--; if (Vis(bRow)) k++; }
        for (bool moved = true; moved && bRow > prev + 1;)
        {
            moved = false;
            for (int c = c1; c <= c2; c++)
            {
                dynamic cell = ws.Cells[bRow, c];
                if ((bool)cell.MergeCells && (int)cell.MergeArea.Row < bRow) { bRow = cell.MergeArea.Row; moved = true; break; }
            }
        }
        int titleEnd = 0;
        try
        {
            string tr = ps.PrintTitleRows;
            var mt = System.Text.RegularExpressions.Regex.Match(tr ?? "", @"(\d+)\D*$");
            if (mt.Success) titleEnd = int.Parse(mt.Groups[1].Value);
        }
        catch { }
        if (bRow <= prev + 1 || bRow <= titleEnd || bRow >= last0)
        {
            Restore(); warn.Add($"TRANG LE [{name}] trang cuoi {n} dong, khong ngat som duoc"); return;
        }
        dynamic hb = ws.HPageBreaks.Add(ws.Rows[bRow]);
        _orphanBreak[name] = bRow;
        var (P2, _, n2, _, _) = Pages();
        if (P2 != P)
        {
            _orphanBreak.Remove(name);
            try { hb.Delete(); } catch { }
            Restore(); warn.Add($"TRANG LE [{name}] trang cuoi {n} dong, ngat som lam them trang -> bo"); return;
        }
        warn.Add($"TRANG LE [{name}] trang cuoi {n} dong -> ngat trang som tu dong {bRow} (ti le {s0}%), trang cuoi con {n2} dong");
    }

    // ---------------- Chống mất chữ (INAN-F24) ----------------
    // AutoFit của Excel đo chữ theo màn hình; khi in chữ rộng hơn nên có ô xuống thêm 1 dòng và bị cắt.
    // Xuất xong soát PDF (PdfClipAudit) → giãn đúng dòng có ô bị cắt → xuất lại (tối đa 3 lần). Không giãn dòng khác để giữ bố cục.
    readonly Dictionary<string, int> _orphanBreak = new();

    public void ExportNoClip(List<string> sheets, string pdf, bool moveToFront, CancellationToken ct)
    {
        bool on = Environment.GetEnvironmentVariable("INAN_GIANDONG") != "0";
        // FixOrphans có thể đổi tỉ lệ in / thêm ngắt trang → nhớ để trả lại trước khi dàn lại sheet có dòng vừa giãn
        var ps0 = new Dictionary<string, (object Z, object W, object T)>();
        if (on)
            foreach (var n in sheets)
                try { dynamic ps = Ws(n).PageSetup; ps0[n] = (ps.Zoom, ps.FitToPagesWide, ps.FitToPagesTall); } catch { }
        Export(sheets, pdf, moveToFront);
        if (!on) return;
        List<ClippedCell> clipped;
        try { clipped = PdfClipAudit.Scan(pdf); }
        catch (Exception e) { warn.Add("Không soát được chữ bị cắt trong " + Path.GetFileName(pdf) + ": " + e.Message); return; }
        for (int lan = 0; lan < 3 && clipped.Count > 0; lan++)
        {
            ct.ThrowIfCancellationRequested();
            var touched = GrowClipped(sheets, clipped, lan);
            if (touched.Count == 0) break;
            foreach (var n in touched)
            {
                dynamic ws = Ws(n);
                if (_orphanBreak.Remove(n, out int br))
                    foreach (dynamic b in ws.HPageBreaks)
                        if ((int)b.Location.Row == br) { try { b.Delete(); } catch { } break; }
                if (!ps0.TryGetValue(n, out var p)) continue;
                dynamic ps = ws.PageSetup;
                if (p.Z is bool) { ps.Zoom = false; ps.FitToPagesWide = p.W; ps.FitToPagesTall = p.T; } else ps.Zoom = p.Z;
            }
            Export(sheets, pdf, moveToFront, touched);
            clipped = PdfClipAudit.Scan(pdf);
        }
        if (HostLog.ClipWarning(pdf, clipped) is { } w) warn.Add(w);
    }

    /// <summary>Tìm ô Excel ứng với từng ô bị cắt trên PDF (cùng chữ, cùng tỉ lệ khung) rồi giãn dòng cho đủ. Trả các sheet đã giãn.</summary>
    List<string> GrowClipped(List<string> sheets, List<ClippedCell> clipped, int lan)
    {
        var want = clipped.GroupBy(c => PdfClipAudit.Key(c.Text)).Where(g => g.Key.Length > 0).ToDictionary(g => g.Key, g => g.ToList());
        var touched = new List<string>();
        foreach (var name in sheets)
        {
            dynamic ws = Ws(name);
            string pa = ws.PageSetup.PrintArea;
            dynamic rg = string.IsNullOrEmpty(pa) ? ws.UsedRange : ws.Range[pa];
            var add = new SortedDictionary<int, double>();   // dòng → chiều cao cần thêm
            var trim = new SortedSet<int>();                 // dòng có ô vừa bỏ dấu xuống dòng thừa
            foreach (dynamic ar in rg.Areas)
            {
                int r0 = ar.Row, c0 = ar.Column;
                object v = ar.Value2;
                if (v is not object[,] a) { a = (object[,])Array.CreateInstance(typeof(object), new[] { 1, 1 }, new[] { 1, 1 }); a[1, 1] = v; }
                for (int i = a.GetLowerBound(0); i <= a.GetUpperBound(0); i++)
                    for (int j = a.GetLowerBound(1); j <= a.GetUpperBound(1); j++)
                    {
                        if (a[i, j] is not string s || s.Length == 0) continue;
                        var key = PdfClipAudit.Key(s);
                        // dòng chữ nằm hẳn ngoài ô có thể không được ghi vào PDF → chấp nhận chữ PDF là một phần của ô
                        var hit = want.TryGetValue(key, out var l) ? l
                            : want.Where(x => x.Key.Length >= 8 && key.Contains(x.Key)).SelectMany(x => x.Value).ToList();
                        if (hit.Count == 0) continue;
                        int r = r0 + i - 1, c = c0 + j - 1;
                        dynamic cell = ws.Cells[r, c];
                        dynamic box = (bool)cell.MergeCells ? cell.MergeArea : cell;
                        double h = box.Height, w = box.Width;
                        if (h <= 0 || w <= 0) continue;   // dòng / cột ẩn
                        // INAN-F32: dấu xuống dòng thừa ở cuối ô thành dòng trống, chữ canh giữa bị đẩy lên mép trên → canh lên trên
                        // (dòng trống nằm dưới), không sửa chữ / công thức trong ô
                        if (s.TrimEnd() is { Length: > 0 } gon && s[gon.Length..].Contains('\n') && (object)cell.VerticalAlignment is not -4160)
                        {
                            try { box.VerticalAlignment = -4160; trim.Add(r); } catch { }
                        }
                        foreach (var k in hit)
                        {
                            // khung chữ trên PDF nhỏ hơn ô ~1 điểm mỗi chiều; ô không xuống dòng thì khung có thể tràn sang ô bên → tỉ lệ lấy theo cao
                            const double Vien = 0.96;
                            bool wrap = (object)cell.WrapText is true;
                            double sh = wrap ? (k.W + Vien) / w : (k.H + Vien) / h;
                            if (sh is < 0.08 or > 1.3) continue;
                            // chữ giống nhưng khung khác → ô khác; dòng cao thì sai số tỉ lệ cũng lớn theo (INAN-F32);
                            // tỉ lệ lấy theo bề rộng nên ô hẹp mà cao (tiêu đề cột phân khai) bị nhân sai số lên h / w lần (INAN-F33)
                            if (Math.Abs(k.H + Vien - sh * h) > Math.Max(Math.Max(2, 0.03 * k.H), wrap ? 2 * h / w : 0)) continue;
                            int last = (int)box.Row + (int)box.Rows.Count - 1;
                            while (last > (int)box.Row && (bool)ws.Rows[last].Hidden) last--;
                            double them = (k.NeedH + Vien) / sh - h + 0.5;
                            // INAN-F33: giãn rồi mà còn lòi (sai số tỉ lệ) → thêm theo đúng phần lòi, dư dần để dứt hẳn; lần đầu giữ như cũ
                            if (lan > 0) them = Math.Max(them, 2 * k.Over / sh + 1 + 2 * lan);
                            if (them > 0 && (!add.TryGetValue(last, out var cu) || them > cu)) add[last] = them;
                        }
                    }
            }
            if (trim.Count > 0) warn.Add($"Chống mất chữ [{name}]: canh trên ô có dòng trống thừa, dòng " + string.Join(", ", trim));
            foreach (int r in trim) add.Remove(r);           // canh trên thường là đủ chỗ; còn thiếu thì lần soát sau giãn tiếp
            if (add.Count == 0) { if (trim.Count > 0) touched.Add(name); continue; }
            foreach (var (r, t) in add) ws.Rows[r].RowHeight = Math.Min(409, (double)ws.Rows[r].RowHeight + t);
            touched.Add(name);
            warn.Add($"Chống mất chữ [{name}]: giãn dòng " + string.Join(", ", add.Keys));
        }
        return touched;
    }

    // ---------------- PageSetup (ApplySettingsToWorksheet / ApplyPageSetup2) ----------------
    bool _retryPs;
    double _watchH = -1;
    string _watchC = "";
    void ApplyPageSetup(dynamic ws, PageSetup o)
    {
        // Mỗi thuộc tính gán riêng (lỗi 1 thuộc tính → ghi cảnh báo, gán tiếp) để dò được thuộc tính nào Excel từ chối.
        void Set(string name, Action a)
        {
            try { a(); } catch (Exception e) { warn.Add($"PageSetup [{o.Sheet}] .{name}: {e.Message}"); }
        }
        if (!_retryPs) Set("Application.PrintCommunication=False", () => app.PrintCommunication = false);
        dynamic ps = ws.PageSetup;
        if (o.Paper != null) Set("PaperSize", () => ps.PaperSize = o.Paper == "A3" ? 8 : 9);
        if (o.Zoom == false) Set("Zoom", () => ps.Zoom = false);
        if (o.ZoomPercent is int z) Set("Zoom", () => ps.Zoom = z);
        if (o.FitToWide is int fw) Set("FitToPagesWide", () => ps.FitToPagesWide = fw);
        if (o.FitToTall is int ft) Set("FitToPagesTall", () => ps.FitToPagesTall = ft == 0 ? (object)false : ft);
        if (o.MarginsCm is { Length: >= 4 } m)
        {
            Set("LeftMargin", () => ps.LeftMargin = app.CentimetersToPoints(m[0]));
            Set("RightMargin", () => ps.RightMargin = app.CentimetersToPoints(m[1]));
            Set("TopMargin", () => ps.TopMargin = app.CentimetersToPoints(m[2]));
            Set("BottomMargin", () => ps.BottomMargin = app.CentimetersToPoints(m[3]));
            if (m.Length >= 6)
            {
                Set("HeaderMargin", () => ps.HeaderMargin = app.CentimetersToPoints(m[4]));
                Set("FooterMargin", () => ps.FooterMargin = app.CentimetersToPoints(m[5]));
            }
        }
        if (o.BlackWhite is bool bw) Set("BlackAndWhite", () => ps.BlackAndWhite = bw);
        if (o.MarginsCm != null) Set("PrintQuality", () => ps.PrintQuality = 600);
        if (o.CenterH is bool ch) Set("CenterHorizontally", () => ps.CenterHorizontally = ch);
        if (o.MarginsCm != null)
        {   // các thông số cố định 7.1 đặt cùng lúc với lề (đúng thứ tự ApplySettingsToWorksheet)
            Set("CenterVertically", () => ps.CenterVertically = false);
            Set("PrintGridlines", () => ps.PrintGridlines = false);
            Set("PrintHeadings", () => ps.PrintHeadings = false);
            Set("Draft", () => ps.Draft = false);
            Set("Order", () => ps.Order = 1);
            Set("FirstPageNumber", () => ps.FirstPageNumber = xlAutomatic);
            // Gán PrintComments (kể cả bằng đúng giá trị cũ) khi PrintCommunication = False làm lần bật lại PrintCommunication
            // báo lỗi 0x800A03EC và Excel BỎ các thuộc tính đang chờ (Zoom, FitToPagesTall…) – chỉ gán khi khác.
            Set("PrintComments", () => { if ((int)ps.PrintComments != xlNone) ps.PrintComments = xlNone; });
            Set("PrintErrors", () => ps.PrintErrors = 0);
            Set("OddAndEvenPagesHeaderFooter", () => ps.OddAndEvenPagesHeaderFooter = false);
            Set("DifferentFirstPageHeaderFooter", () => ps.DifferentFirstPageHeaderFooter = false);
            Set("ScaleWithDocHeaderFooter", () => ps.ScaleWithDocHeaderFooter = true);
            Set("AlignMarginsHeaderFooter", () => ps.AlignMarginsHeaderFooter = true);
        }
        if (o.PrintArea != null) Set("PrintArea", () => ps.PrintArea = o.PrintArea);
        if (o.Orientation != null) Set("Orientation", () => ps.Orientation = Ori(o.Orientation));
        bool flushOk = true;
        try { app.PrintCommunication = true; }
        catch { flushOk = false; try { app.PrintCommunication = true; } catch { } }
        if (!flushOk && !_retryPs)
        {
            // Excel bỏ cả lô thuộc tính đang chờ khi bật lại PrintCommunication báo lỗi → gán lại từng thuộc tính
            // với PrintCommunication = True (chậm hơn nhưng ra đúng trạng thái 7.1 đặt).
            warn.Add($"PageSetup [{o.Sheet}]: bật lại PrintCommunication lỗi → gán lại từng thuộc tính");
            _retryPs = true;
            try { ApplyPageSetup(ws, o); } finally { _retryPs = false; }
            return;
        }
        if (o.ClearHeaderFooter)
        {
            try
            {
                ps = ws.PageSetup;
                if (ps.OddAndEvenPagesHeaderFooter) ps.OddAndEvenPagesHeaderFooter = false;
                if (ps.DifferentFirstPageHeaderFooter) ps.DifferentFirstPageHeaderFooter = false;
                string all = (string)ps.CenterHeader + ps.LeftHeader + ps.RightHeader + ps.CenterFooter + ps.LeftFooter + ps.RightFooter;
                if (all.Length > 0)
                {
                    ps.CenterHeader = ""; ps.LeftHeader = ""; ps.RightHeader = "";
                    ps.CenterFooter = ""; ps.LeftFooter = ""; ps.RightFooter = "";
                }
            }
            catch (Exception e) { warn.Add($"PageSetup [{o.Sheet}] header/footer: {e.Message}"); }
        }
        if (o.Orientation != null) ForceOrientation(ws, Ori(o.Orientation), o.Paper == "A3" ? 8 : 9);
        if (o.TitleRows != null) ForceTitleRows(ws, o.TitleRows);
    }
    void ForceOrientation(dynamic ws, int ori, int paper)
    {
        app.PrintCommunication = true;
        try { if ((int)ws.PageSetup.Orientation == ori && (int)ws.PageSetup.PaperSize == paper) return; } catch { }
        for (int a = 0; a < 3; a++)
        {
            try { ws.PageSetup.PaperSize = paper; ws.PageSetup.Orientation = ori; } catch { }
            try { if ((int)ws.PageSetup.Orientation == ori) return; } catch { }
        }
    }

    void ForceTitleRows(dynamic ws, string t)
    {
        app.PrintCommunication = true;
        for (int a = 0; a < 3; a++)
        {
            try { ws.PageSetup.PrintTitleRows = t; } catch { }
            try { if ((string)ws.PageSetup.PrintTitleRows == t) return; } catch { }
        }
    }

    // ---------------- Thủ tục cần đo (chuyển 1:1 từ VBA) ----------------
    void Proc(dynamic ws, HostProc o)
    {
        var a = o.Args ?? new List<string>();
        switch (o.Name)
        {
            case "EnsureMinWidth":          // (col chữ, min)
            {
                dynamic c = ws.Columns[$"{a[0]}:{a[0]}"];
                double min = double.Parse(a[1], System.Globalization.CultureInfo.InvariantCulture);
                if ((double)c.ColumnWidth < min) c.ColumnWidth = min;
                break;
            }
            case "CTCapDanhMuc":
                if ((double)ws.Columns[6].ColumnWidth > 60) ws.Columns[6].ColumnWidth = 40;
                break;
            case "CTWrapDanhMuc": try { CTWrapDanhMuc(ws, a); } catch (Exception e) { throw new Exception($"CTWrap stage {_stage}: {e.Message}", e); } break;
            case "GiaThangWrapGhiChu":      // (dòng tiêu đề, cột ghi chú, dòng cuối) – pha ĐỌC đã dò
            {
                int hr = int.Parse(a[0]), gc = int.Parse(a[1]), lastR = int.Parse(a[2]);
                ws.Columns[gc].ColumnWidth = 38.0;
                if (lastR > hr)
                {
                    dynamic rg = ws.Range[ws.Cells[hr + 1, gc], ws.Cells[lastR, gc]];
                    rg.WrapText = true; rg.VerticalAlignment = xlCenter;
                    try { ws.Range[ws.Cells[hr + 1, 1], ws.Cells[lastR, 1]].SpecialCells(12).EntireRow.AutoFit(); } catch { }
                }
                break;
            }
            case "EnsureBottomBorders":     // (mode: "1" = dòng cuối vùng in, "2" = dòng HIỆN cuối)
                EnsureBottomBorders(ws, a.Count > 0 && a[0] == "2");
                break;
            case "EnsureBottomBordersList": EnsureBottomBordersList(ws, a); break;
            case "HideAllComments":
                foreach (dynamic cm in ws.Comments) cm.Visible = false;
                break;
            case "ResetAllPageBreaks": ws.ResetAllPageBreaks(); break;
            case "Calculate": ws.Activate(); app.Calculate(); break;
            case "HideFullyBlankRows":      // (r1, r2, c1, c2) – dòng mà mọi ô hiện chữ rỗng (.Text) → ẩn
            {
                int r1 = int.Parse(a[0]), r2 = int.Parse(a[1]), c1 = int.Parse(a[2]), c2 = int.Parse(a[3]);
                for (int r = r1; r <= r2; r++)
                {
                    bool blank = true;
                    for (int c = c1; c <= c2 && blank; c++)
                    {
                        string t; try { t = (string)ws.Cells[r, c].Text; } catch { t = ""; }
                        if (t.Trim(' ').Length > 0) blank = false;
                    }
                    if (blank) ws.Rows[r].Hidden = true;
                }
                break;
            }
            case "DumpPS":
            {
                dynamic ps = ws.PageSetup;
                warn.Add($"PS [{o.Sheet}] Zoom={ps.Zoom} Wide={ps.FitToPagesWide} Tall={ps.FitToPagesTall} Paper={ps.PaperSize} Ori={ps.Orientation} PA={ps.PrintArea} Title={ps.PrintTitleRows} PC={app.PrintCommunication}");
                break;
            }
            case "FixIntDecimalsWs": FixIntDecimalsWs(ws); break;   // file tổng – in nguyên sheet (TongExportSheetJob)
            case "AutoFitVisibleRows":      // (vùng) – chỉ dòng đang hiện
                try { ws.Range[a[0]].SpecialCells(12).EntireRow.AutoFit(); } catch { }
                break;
            default: throw new NotSupportedException("HostProc " + o.Name);
        }
    }

    /// <summary>
    /// VBA <c>FixIntDecimals</c> khi vùng in lấy từ chính sheet (PrintArea, không có thì UsedRange) – dùng cho mục
    /// "in nguyên sheet" của file tổng (pha ĐỌC không biết vùng in / UsedRange của sheet lạ).
    /// Ô số (|x| &lt; 1e15) có định dạng chứa ".#" mà làm tròn theo số chữ số lẻ ra số nguyên → bỏ phần ".##".
    /// </summary>
    void FixIntDecimalsWs(dynamic ws)
    {
        dynamic? b = null;
        try { string pa = ws.PageSetup.PrintArea; if (!string.IsNullOrEmpty(pa)) b = ws.Range[pa]; } catch { }
        b ??= ws.UsedRange;
        if (b == null) return;
        var cache = new Dictionary<string, string>();
        foreach (dynamic ar in b.Areas)
        {
            int nr = ar.Rows.Count, nc = ar.Columns.Count;
            object v = ar.Value2;
            for (int i = 1; i <= nr; i++)
                for (int j = 1; j <= nc; j++)
                {
                    object x = nr * nc == 1 ? v : ((object[,])v)[i, j];
                    if (x is not double d || Math.Abs(d) >= 1e15) continue;
                    dynamic c = ar.Cells[i, j];
                    string nf;
                    try { object o = c; nf = Convert.ToString(o.GetType().InvokeMember("NumberFormat", GetP, null, o, null, En)) ?? ""; }
                    catch { nf = ""; }
                    if (!nf.Contains(".#")) continue;
                    if (!cache.TryGetValue(nf, out var nf2)) cache[nf] = nf2 = InAnG8.Core.Plan.Vba71.NfDropHashDecimals(nf);
                    if (nf2.Length == 0) continue;
                    if (!InAnG8.Core.Plan.Vba71.RoundsToInteger(d, InAnG8.Core.Plan.Vba71.NfHashDecimals(nf))) continue;
                    try { SetEn(c, "NumberFormat", nf2); } catch { }
                }
        }
    }

    void HairToThinRows(dynamic ws, int r1, int r2, int c1, int c2, bool skipHidden)
    {
        for (int r = r1; r <= r2; r++)
        {
            if (skipHidden && (bool)ws.Rows[r].Hidden) continue;
            foreach (dynamic cel in ws.Range[ws.Cells[r, c1], ws.Cells[r, c2]].Cells)
            {
                dynamic b = cel.Borders[xlEdgeBottom];
                if ((int)b.Weight == xlHairline && (int)b.LineStyle != xlNone) { b.LineStyle = xlContinuous; b.Weight = xlThin; }
            }
        }
    }

    void EnsureBottomBorders(dynamic ws, bool lastVisibleMode)
    {
        string pa = ws.PageSetup.PrintArea;
        if (string.IsNullOrEmpty(pa)) return;
        dynamic rng = ws.Range[pa];
        int r1 = rng.Row, r2 = (int)rng.Row + (int)rng.Rows.Count - 1, c1 = rng.Column, c2 = (int)rng.Column + (int)rng.Columns.Count - 1;
        HairToThinRows(ws, r1, r2, c1, c2, true);
        int last = r2;
        if (lastVisibleMode) while (last > r1 && (bool)ws.Rows[last].Hidden) last--;
        for (int c = c1; c <= c2; c++)
        {
            dynamic b = ws.Cells[last, c].Borders[xlEdgeBottom];
            if ((int)b.LineStyle == xlNone) { b.LineStyle = xlContinuous; b.Weight = xlThin; b.ColorIndex = xlAutomatic; }
        }
    }

    /// <summary>
    /// EnsureBottomBordersInPrintArea / EnsureBorders2 khi pha ĐỌC không biết dòng ẩn: các đoạn ô "hair" do pha ĐỌC đưa
    /// (a[2..] = "r:c1:c2"); ở đây chỉ bỏ đoạn thuộc dòng đang ẩn, đổi nét dưới thành mảnh (giữ màu), rồi kẻ đáy dòng cuối
    /// (a[0] = "1") hoặc dòng HIỆN cuối (a[0] = "2") của vùng in a[1] = "r1:r2:c1:c2" cho ô chưa có nét.
    /// </summary>
    void EnsureBottomBordersList(dynamic ws, List<string> a)
    {
        var pa = a[1].Split(':').Select(int.Parse).ToArray();
        int r1 = pa[0], r2 = pa[1], c1 = pa[2], c2 = pa[3];
        var hidden = new Dictionary<int, bool>();
        bool Hid(int r) { if (!hidden.TryGetValue(r, out var h)) hidden[r] = h = (bool)ws.Rows[r].Hidden; return h; }
        foreach (var it in a.Skip(2))
        {
            var p = it.Split(':').Select(int.Parse).ToArray();
            if (Hid(p[0])) continue;
            dynamic b = ws.Range[ws.Cells[p[0], p[1]], ws.Cells[p[0], p[2]]].Borders[xlEdgeBottom];
            b.LineStyle = xlContinuous; b.Weight = xlThin;
        }
        int last = r2;
        if (a[0] == "2") while (last > r1 && Hid(last)) last--;
        for (int c = c1; c <= c2; c++)
        {
            dynamic b = ws.Cells[last, c].Borders[xlEdgeBottom];
            if ((int)b.LineStyle == xlNone) { b.LineStyle = xlContinuous; b.Weight = xlThin; b.ColorIndex = xlAutomatic; }
        }
    }

    /// <summary>
    /// VBA <c>CTWrapDanhMuc</c> – chạy theo lô (gọi COM từng ô rất chậm). Pha ĐỌC đưa các ô cột F cần xét "r:len:wrap"
    /// (dòng hiện trong vùng in, không gộp, có chữ; len = -1 → đọc .Text ở đây). Kết quả như vòng từng dòng của 7.1 vì các dòng độc lập.
    /// </summary>
    string _stage = "";
    void CTWrapDanhMuc(dynamic ws, List<string> items)
    {
        _stage = "width";
        double w = ws.Columns[6].ColumnWidth;
        if (w <= 0) return;
        var wrapRows = new List<int>(); var toWrap = new List<int>();
        foreach (var it in items)
        {
            var p = it.Split(':');
            int r = int.Parse(p[0]), len = int.Parse(p[1]); bool wrap = p[2] == "1";
            if (len < 0) { len = ((string)ws.Cells[r, 6].Text).Length; if (len == 0) continue; }
            if (!wrap && len > w) { toWrap.Add(r); wrap = true; }
            if (wrap) wrapRows.Add(r);
        }
        _stage = "wrap"; foreach (var lo in Chunk(RowRuns(toWrap, r => $"F{r[0]}:F{r[1]}"))) Rng(ws, lo).WrapText = true;
        if (wrapRows.Count == 0) return;
        _stage = "hold"; var hOld = wrapRows.ToDictionary(r => r, r => (double)ws.Rows[r].RowHeight);
        _stage = "autofit"; foreach (var lo in Chunk(RowRuns(wrapRows, r => $"{r[0]}:{r[1]}"))) Rng(ws, lo).EntireRow.AutoFit();
        _stage = "hnew";
        var target = new Dictionary<double, List<int>>();
        foreach (var r in wrapRows)
        {
            double hNew = ws.Rows[r].RowHeight, h0 = hOld[r];
            double t = hNew > h0 * 1.15 ? Math.Min(hNew * 1.1, 409) : (hNew > h0 ? hNew : h0);
            if (!target.TryGetValue(t, out var l)) target[t] = l = new();
            l.Add(r);
        }
        _stage = "set";
        foreach (var (h, rows) in target)
            foreach (var lo in Chunk(RowRuns(rows, r => $"{r[0]}:{r[1]}"))) Rng(ws, lo).RowHeight = h;
    }

    static List<string> RowRuns(List<int> rows, Func<int[], string> fmt)
    {
        var res = new List<int[]>();
        foreach (var n in rows.Distinct().OrderBy(x => x))
            if (res.Count > 0 && res[^1][1] == n - 1) res[^1][1] = n; else res.Add(new[] { n, n });
        return res.Select(fmt).ToList();
    }

    static bool IsHash(string? t) { t = (t ?? "").Trim(' '); return t.Length > 0 && t.Replace("#", "").Length == 0; }

    /// <summary>
    /// Các ô trong vùng mà chữ HIỂN THỊ có "#" – Range.Find(LookIn:=xlValues) tìm trên chữ hiển thị (kể cả "###" do cột hẹp),
    /// 1 lần gọi thay cho đọc .Text từng ô. Người gọi tự kiểm lại từng ô (.Value2 / .Text) đúng luật 7.1.
    /// </summary>
    static IEnumerable<dynamic> FindHashCandidates(dynamic rg)
    {
        // What, After, LookIn=xlValues, LookAt=xlPart, SearchOrder=xlByRows, SearchDirection=xlNext, MatchCase, MatchByte, SearchFormat
        dynamic? f = null;
        try { f = rg.Find("#", Type.Missing, -4163, 2, 1, 1, false, false, false); } catch { }
        if (f == null) yield break;
        string first = f.Address;
        int guard = 0;
        while (f != null && guard++ < 100000)
        {
            yield return f;
            try { f = rg.FindNext(f); } catch { f = null; }
            if (f != null && (string)f.Address == first) break;
        }
    }

    /// <summary>
    /// VBA <c>FixHashCells</c>: ô số (đang hiện) ra "###" → nới cột chứa nó (cột cuối vùng gộp) từng 1 tới +30 % (ít nhất +3);
    /// vẫn ### → thu chữ riêng ô đó. Bước 2: cột nào thu 12 % mà ra ### → nới thêm từng 1.
    /// Ô ứng viên lấy bằng Range.Find (xem <see cref="FindHashCandidates"/>), xét theo thứ tự dòng như For Each của 7.1.
    /// </summary>
    void FixHashCells(dynamic ws)
    {
        string pa = ws.PageSetup.PrintArea;
        dynamic rg = !string.IsNullOrEmpty(pa) ? ws.Range[pa] : ws.UsedRange;
        try { rg = rg.SpecialCells(12); } catch { }   // lỗi → giữ cả vùng (On Error Resume Next)
        var cands = new List<(int R, int C)>();
        foreach (dynamic f in FindHashCandidates(rg)) cands.Add(((int)f.Row, (int)f.Column));
        foreach (var (r, ci) in cands.OrderBy(x => x.R).ThenBy(x => x.C))
        {
            dynamic c = ws.Cells[r, ci];
            object v = c.Value2;
            if (v == null || v is string) continue;
            if (!IsHash((string)c.Text)) continue;
            dynamic ma = c.MergeArea;
            dynamic colR = ma.Columns[(int)ma.Columns.Count].EntireColumn;
            double w0 = colR.ColumnWidth, wMax = Math.Max(w0 * HASH_MAX_GROW, w0 + 3);
            int n = 0;
            while (IsHash((string)c.Text) && n < 60 && (double)colR.ColumnWidth + 1 <= wMax && (double)colR.ColumnWidth < 250)
            { colR.ColumnWidth = (double)colR.ColumnWidth + 1; n++; }
            // Nhật ký ### (HashLogAdd của 7.1) – ghi vào cảnh báo với tiền tố HashPrefix
            string addr = c.Address[false, false];
            if ((double)colR.ColumnWidth > w0)
                HashLog(ws, $"cot {ColL((int)colR.Column)} noi {w0.ToString("0.0", Vn)} -> {((double)colR.ColumnWidth).ToString("0.0", Vn)} (o {addr})");
            if (IsHash((string)c.Text))
            {
                ma.WrapText = false; ma.ShrinkToFit = true;
                HashLog(ws, $"o {addr} thu chu cho vua (so qua dai: {(v is double dv ? dv.ToString("#,##0.##########", Vn) : Convert.ToString(v, En))})");
            }
        }
        // Bước 2: chừa hao khi in – cột thu 12 % mà ra ### → nới thêm từng 1
        dynamic baseR = !string.IsNullOrEmpty(pa) ? ws.Range[pa] : ws.UsedRange;
        foreach (dynamic ar in baseR.Areas)
        {
            int cFrom = ar.Column, cTo = (int)ar.Column + (int)ar.Columns.Count - 1;
            for (int ci = cFrom; ci <= cTo; ci++)
            {
                if ((bool)ws.Columns[ci].Hidden) continue;
                dynamic? cr = null;
                try { cr = app.Intersect(rg, ws.Columns[ci]); } catch { }
                if (cr == null) continue;
                for (int k = 0; ; k++)
                {
                    double w = ws.Columns[ci].ColumnWidth;
                    if (w <= 0) break;
                    ws.Columns[ci].ColumnWidth = w * 0.88;
                    bool risk = ColHasHash(cr);
                    ws.Columns[ci].ColumnWidth = w;
                    if (!risk || k >= 30 || w >= 250) break;
                    ws.Columns[ci].ColumnWidth = w + 1;
                }
            }
        }
    }

    /// <summary>VBA <c>HashLogAdd</c>: "sổ | sheet | việc" (7.1 dừng ghi khi nhật ký &gt; 20000 ký tự).</summary>
    void HashLog(dynamic ws, string s)
    {
        if (_hashLen > 20000) return;
        string line = HostLog.HashPrefix + (string)wb.Name + " | " + (string)ws.Name + " | " + s;
        _hashLen += line.Length - HostLog.HashPrefix.Length + 1;
        warn.Add(line);
    }
    int _hashLen;

    static string ColL(int c)
    {
        var s = "";
        for (; c > 0; c = (c - 1) / 26) s = (char)('A' + (c - 1) % 26) + s;
        return s;
    }

    /// <summary>VBA <c>ColHasHash</c>: có ô số, không gộp, đang hiện "###".</summary>
    static bool ColHasHash(dynamic cr)
    {
        foreach (dynamic c in FindHashCandidates(cr))
        {
            object v = c.Value2;
            if (v == null || v is string || (bool)c.MergeCells) continue;
            if (IsHash((string)c.Text)) return true;
        }
        return false;
    }
    static IEnumerable<string> Chunk(List<string> cells)
    {
        var sb = new System.Text.StringBuilder();
        foreach (var c in cells)
        {
            if (sb.Length + c.Length + 1 > 240) { yield return sb.ToString(); sb.Clear(); }
            if (sb.Length > 0) sb.Append(',');
            sb.Append(c);
        }
        if (sb.Length > 0) yield return sb.ToString();
    }

    static int Edge(string e) => e switch { "top" => xlEdgeTop, "bottom" => xlEdgeBottom, "left" => xlEdgeLeft, "right" => xlEdgeRight, "insideH" => xlInsideH, "insideV" => xlInsideV, _ => throw new ArgumentException(e) };
    static int Weight(string w) => w switch { "hair" => xlHairline, "thin" => xlThin, "medium" => xlMedium, "thick" => xlThick, _ => xlThin };
    static int Align(string a) => a switch { "center" => xlCenter, "left" => xlLeft, "right" => xlRight, "top" => xlTop, "bottom" => xlBottom, _ => xlAutomatic };
    static int Ori(string o) => o == "landscape" ? 2 : 1;
}
