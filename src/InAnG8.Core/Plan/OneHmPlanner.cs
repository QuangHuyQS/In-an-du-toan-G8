using InAnG8.Core.Detect;
using NPOI.SS.UserModel;

namespace InAnG8.Core.Plan;

/// <summary>
/// Nhánh FILE 1 HẠNG MỤC – chuyển 1:1 <c>AlignAndExportOneWorkbook</c> của 7.1 (hệ 8 sheet: 1 THKP, 2 GTH, 3 ĐGCT, 4 CT, 5 GT,
/// 6 THVT, 7 THXD, 8 TB). Mọi thao tác ghi vào <see cref="PlanModel.Sink"/> đúng thứ tự gọi của VBA.
/// </summary>
internal sealed class OneHmPlanner
{
    const int N = DtWorkbook.SheetCount;
    readonly PlanModel _m;
    readonly PlanSettings _s;
    readonly bool[] _sel = new bool[N + 1];
    readonly int[] _order = new int[N + 1];
    readonly int[] _ori1;
    readonly ISheet?[] _ws = new ISheet?[N + 1];
    /// <summary>Vùng in planner đã đặt cho từng sheet (r1, c1, r2, c2).</summary>
    readonly Dictionary<ISheet, (int R1, int C1, int R2, int C2)> _pa = new();
    /// <summary>Sheet có dòng do HOST ẩn (mô hình không biết dòng nào) → các bước phụ thuộc dòng ẩn để host làm.</summary>
    readonly HashSet<ISheet> _hostHidRows = new();

    public OneHmPlanner(PlanModel m, PlanSettings s)
    {
        _m = m; _s = s;
        // API_SetSel1: gSelSheet / gOrder ; APP_Run: gOri1 = TongParseOri(sel1)
        for (int k = 1; k <= N; k++) _order[k] = 99;
        var ids = Vba71.TongParseSel(s.Sel1, "8,1,2,3,5", N);
        for (int k = 0; k < ids.Count; k++) { _sel[ids[k]] = true; _order[ids[k]] = k + 1; }
        _ori1 = Vba71.TongParseOri(s.Sel1, N);
    }

    /// <summary>
    /// File tổng (<c>TongDoFile</c> / <c>TongExportSheetJob</c>): chọn sheet, thứ tự, hướng đã tính sẵn
    /// (gSelSheet / gOrder / gOri1, mảng 1..8; phần tử 0 bỏ qua) thay cho việc đọc <see cref="PlanSettings.Sel1"/>.
    /// </summary>
    public OneHmPlanner(PlanModel m, PlanSettings s, bool[] sel, int[] order, int[] ori1)
    {
        _m = m; _s = s;
        Array.Copy(sel, _sel, N + 1);
        Array.Copy(order, _order, N + 1);
        _ori1 = (int[])ori1.Clone();
    }

    bool Use(int i) => _sel[i] && _ws[i] != null;

    /// <summary>Lập các bước + 1 PDF. null + lý do nếu 7.1 sẽ trả False (không có sheet nào / không sheet nào được chọn).</summary>
    public (PdfJob? Job, string Message) Build(Dictionary<string, List<int[]>> uh, string pdfPath)
    {
        bool foundAny = false;
        for (int i = 1; i <= N; i++)
        {
            _ws[i] = _m.Dt.FindSheet1(i);
            if (_ws[i] != null) foundAny = true;
        }
        _m.SyncVisibility("FindSheetByMarkerOrName");
        if (!foundAny) return (null, "Khong phai file du toan (khong tim thay sheet da chon).");

        if (!_s.ShowZeros) Proc71.TongSetDisplayZeros(_m, false);
        Proc71.TongHideBangChu(_m, _s.KeepBangChu);
        Proc71.TongHideNames(_m, _s.AnDuAn, _s.AnCongTrinh);
        Proc71.TongApplyNames(_m, _s.TenDuAn, _s.TenCongTrinh);
        if (_sel[1] && !_s.NoUpper) Proc71.TongUpperTHKP(_m);
        if (_sel[8] && _ws[8] != null && !Proc71.TongTBHasData(_m.Dt.FindSheet1(8))) _ws[8] = null;

        // 7.1 bật ScreenUpdating trong lúc dàn trang (tránh lỗi 1004 khi Select) – Excel giãn dòng theo trạng thái này
        _m.Emit(new ScreenUpdating { Sheet = _m.Sheets[0].SheetName, On = true, From = "AlignAndExportOneWorkbook" });

        // Chuẩn bị + PageSetup (chỉ sheet được chọn và có trong file)
        for (int i = 1; i <= N; i++)
            if (Use(i)) PrepareSheetForPrint(i, _ws[i]!);   // HideAllComments: sau ClearComments không còn ghi chú nào
        for (int i = 1; i <= N; i++)
            if (Use(i))
            {
                Proc71.TongHideBangChuWs(_m, _ws[i]!, _s.KeepBangChu);
                Proc71.TongHideNamesWs(_m, _ws[i]!, _s.AnDuAn, _s.AnCongTrinh);
                ApplySettingsToWorksheet(i, _ws[i]!);
                _m.Emit(new ResetPageBreaks { Sheet = _ws[i]!.SheetName, From = "AlignAndExportOneWorkbook" });
            }
        for (int i = 1; i <= N; i++)
            if (Use(i))
            {
                var nm = _ws[i]!.SheetName;
                _m.Emit(new Calculate { Sheet = nm, From = "AlignAndExportOneWorkbook" });
                // Mô hình biết đủ dòng ẩn → pha ĐỌC tự kẻ viền; sheet có dòng do host ẩn (HideFullyBlankRows) → host làm.
                if (!_pa.ContainsKey(_ws[i]!))
                    _m.Emit(new HostProc { Sheet = nm, Name = "EnsureBottomBorders", Args = new() { "1" }, From = "EnsureBottomBordersInPrintArea" });
                else if (_hostHidRows.Contains(_ws[i]!))
                    Proc71.EnsureBottomBordersHost(_m, _ws[i]!, _pa[_ws[i]!], "EnsureBottomBordersInPrintArea", lastVisible: false);
                else
                    Proc71.EnsureBottomBordersInPrintArea(_m, _ws[i]!, _pa[_ws[i]!], "EnsureBottomBordersInPrintArea");
            }

        // Đổi tên hạng mục khi in (file 1 HM: HM số 1)
        var newHm = _s.HmRename.Count > 0 ? _s.HmRename[0] ?? "" : "";
        if (newHm.Length > 0)
        {
            var oldHm1 = _m.Dt.HmName1();
            var alias = Proc71.CtHmAlias(_m, 1);
            for (int i = 1; i <= N; i++)
                if (Use(i) && _pa.TryGetValue(_ws[i]!, out var pa))
                {
                    Proc71.ApplyHmRenameSheet(_m, _ws[i]!, oldHm1, newHm, pa);
                    Proc71.ApplyHmRenameSheet(_m, _ws[i]!, alias, newHm, pa);
                }
        }

        if (Use(4)) Proc71.CtBangKhoiLuong(_m, _ws[4]!, _s.TieuDeKL, _s.AnSoHM);

        int firstIdx = Enumerable.Range(1, N).FirstOrDefault(Use);
        if (firstIdx == 0) return (null, "Khong phai file du toan (khong tim thay sheet da chon).");
        // ForceOrientation lần 2: hướng đã đặt ở ApplySettingsToWorksheet, không đổi → bỏ.

        for (int i = 1; i <= N; i++)
            if (Use(i)) Proc71.UHReapply(_m, uh, _ws[i]!);

        // MoveTabsInOrderWbk + SelectGroupSelectedWbk + ExportAsFixedFormat
        var names = OrderedIdxList().Where(i => _ws[i] != null).Select(i => _ws[i]!.SheetName).Distinct().ToList();
        return (new PdfJob { Output = pdfPath, Sheets = names, MoveToFront = true }, "1 HM -> " + Path.GetFileName(pdfPath));
    }

    /// <summary>VBA <c>OrderedIdxList</c>: mã sheet được chọn, xếp theo (gOrder, mã).</summary>
    List<int> OrderedIdxList() =>
        Enumerable.Range(1, N).Where(i => _sel[i]).OrderBy(i => _order[i]).ThenBy(i => i).ToList();

    // ================================================================
    //  PrepareSheetForPrint
    // ================================================================
    void PrepareSheetForPrint(int idx, ISheet ws)
    {
        const string F = "PrepareSheetForPrint";
        _m.Emit(new ClearComments { Sheet = ws.SheetName, From = F });
        switch (idx)
        {
            case 1:
                THKPHideEmptyRows(ws);
                _m.SetColsHidden(ws, 5, 7, true, F);                       // E:G
                break;
            case 2:
                _m.SetColWidth(ws, 12, 12, 16, F);                         // L = 16
                _m.SetColsHidden(ws, 12, 12, !_s.TongCot, F);
                Proc71.RefreshTwoRowHeaderMerge(_m, ws, 4, 5, 1, 12, new[] { 6, 8, 9, 11 });
                break;
            case 3:
                break;
            case 4:   // hiện A, E, F:L, O:P (ẩn A..AM rồi mở lại)
                CtCot.AnHien(_m, ws, _s, F);
                CtCot.GopTieuDe(_m, ws, 4, 5);
                CtCot.CaoTieuDe(_m, ws, _s, 4, 5, rongMin: 12);
                break;
            case 5:
                _m.SetColsHidden(ws, 5, 5, true, F);                       // E
                _m.SetColsHidden(ws, 7, 10, true, F);                      // G:J
                GiaThangHideMaSo(ws);
                break;
            case 6:
                _m.SetColsHidden(ws, 6, 6, true, F);                       // F
                _m.SetColsHidden(ws, 10, 10, true, F);                     // J
                _m.SetColsHidden(ws, 17, 18, true, F);                     // Q:R
                _m.SetColWidth(ws, 16, 16, 18.33, F);                      // P
                _m.SetColWidth(ws, 15, 15, 15.67, F);                      // O
                _m.Emit(new HostAutoFitCols { Sheet = ws.SheetName, Cols = "B:B", From = F });
                break;
            case 7:
            {
                _m.SetRowsHidden(ws, new[] { 8 }, true, F, onlyChanges: false);
                int last7 = Vba71.GetLastRowWithBorder(ws, 4, "G", RowHiddenFn(ws));
                HideFullyBlankRows(ws, 5, last7, 1, 7);
                break;
            }
            case 8:
            {
                Proc71.RefreshTwoRowHeaderMerge(_m, ws, 4, 5, 1, 10, new[] { 7, 8 });
                int last8 = Vba71.GetLastRowWithBorder(ws, 4, "J", RowHiddenFn(ws));
                HideFullyBlankRows(ws, 6, last8, 1, 10);
                break;
            }
        }
    }

    /// <summary>Range.End(xlUp) bỏ qua dòng ẩn – dùng trạng thái ẩn hiện tại của mô hình.</summary>
    static Func<int, bool> RowHiddenFn(ISheet ws) => r => PlanModel.RowHidden(ws, r);

    /// <summary>VBA <c>HideFullyBlankRows</c> dựa vào .Text (chữ hiển thị) → host làm.</summary>
    void HideFullyBlankRows(ISheet ws, int r1, int r2, int c1, int c2)
    {
        if (r2 < r1) return;
        _hostHidRows.Add(ws);
        _m.Emit(new HostProc
        {
            Sheet = ws.SheetName, Name = "HideFullyBlankRows", From = "HideFullyBlankRows",
            Args = new() { r1.ToString(), r2.ToString(), c1.ToString(), c2.ToString() },
        });
    }

    /// <summary>VBA <c>THKPHideEmptyRows</c>: hiện dòng "Tên dự án", ẩn dòng "Thời điểm lập".</summary>
    void THKPHideEmptyRows(ISheet ws)
    {
        int lastR = Math.Min(PlanModel.UsedLastRow(ws), 2000);
        var show = new List<int>(); var hide = new List<int>();
        for (int r = 1; r <= lastR; r++)
        {
            var up = Vba71.UpT(Vba71.SafeText2(ws, r, 1));
            if (VnText.Left(up, 9) == "TEN DU AN") show.Add(r);
            else if (VnText.Left(up, 13) == "THOI DIEM LAP") hide.Add(r);
        }
        // Trong VBA hai việc xen kẽ theo dòng; dòng khác nhau nên tách 2 op không đổi kết quả.
        _m.SetRowsHidden(ws, show, false, "THKPHideEmptyRows");
        _m.SetRowsHidden(ws, hide, true, "THKPHideEmptyRows");
    }

    void GiaThangHideMaSo(ISheet ws) => Proc71.GiaThangHideMaSo(_m, ws, _s.GtShowMaSo);

    // ================================================================
    //  ApplySettingsToWorksheet
    // ================================================================
    void ApplySettingsToWorksheet(int idx, ISheet ws)
    {
        int lastRow; string lastCol, titleRows;
        var hid = RowHiddenFn(ws);
        switch (idx)
        {
            case 1:
            {
                var (kpHdr, kpCol) = Vba71.THKPLayout(ws, 1, 40);
                if (kpHdr == 0) kpHdr = 6;
                lastCol = Vba71.ColL(kpCol);
                lastRow = Vba71.GetLastRowWithBorder(ws, kpHdr, lastCol, hid);
                titleRows = $"${kpHdr}:${kpHdr}";
                break;
            }
            case 2: lastRow = Vba71.GetLastDataRow(ws, 5, "L", hid); lastCol = _s.TongCot ? "L" : "K"; titleRows = "$4:$5"; break;
            case 3: lastRow = Vba71.GetLastDataRow(ws, 4, "H", hid); lastCol = "H"; titleRows = "$4:$4"; break;
            case 4: lastRow = Vba71.GetLastDataRow(ws, 5, "P", hid); lastCol = Vba71.ColL(CtCot.CotCuoi(ws, _s)); titleRows = "$4:$5"; break;
            case 5: lastRow = Vba71.GetLastDataRow(ws, 4, "K", hid); lastCol = "K"; titleRows = "$4:$4"; break;
            case 6: lastRow = Vba71.GetLastDataRow(ws, 5, "S", hid); lastCol = "S"; titleRows = "$4:$4"; break;
            case 7: lastRow = Vba71.GetLastRowWithBorder(ws, 4, "G", hid); lastCol = "G"; titleRows = "$4:$4"; break;
            default: lastRow = Vba71.GetLastRowWithBorder(ws, 4, "J", hid); lastCol = "J"; titleRows = "$4:$5"; break;
        }
        string defOri = idx is 1 or 2 or 7 or 8 ? "landscape" : "portrait";
        string ori = _ori1[idx] switch { 1 => "portrait", 2 => "landscape", _ => defOri };   // OriPick1
        var pa = $"$A$1:${lastCol}${lastRow}";
        _pa[ws] = (1, 1, lastRow, Vba71.ColN(lastCol));
        _m.Emit(new PageSetup
        {
            Sheet = ws.SheetName, From = "ApplySettingsToWorksheet",
            Paper = _s.Paper, Zoom = false, FitToWide = 1, FitToTall = 0,
            MarginsCm = new[] { 2.5, 1, 2.5, 1.5, 1, 1 },
            BlackWhite = true, CenterH = true, PrintArea = pa, TitleRows = titleRows, Orientation = ori,
            ClearHeaderFooter = true,
        });

        _m.Emit(new ScreenUpdating { Sheet = ws.SheetName, On = false, From = "ApplySettingsToWorksheet" });
        Proc71.FixIntDecimals(_m, ws, _pa[ws]);
        AutoFitNumericColumns(idx, ws);
        _m.Emit(new HostFixHash { Sheet = ws.SheetName, From = "FixHashCells" });
        _m.Emit(new ScreenUpdating { Sheet = ws.SheetName, On = true, From = "ApplySettingsToWorksheet" });
    }

    // ================================================================
    //  AutoFitNumericColumns
    // ================================================================
    void AutoFitNumericColumns(int idx, ISheet ws)
    {
        const string F = "AutoFitNumericColumns";
        var nm = ws.SheetName;
        void Fit(string cols) => _m.Emit(new HostAutoFitCols { Sheet = nm, Cols = cols, From = F });
        void Min(string col, double w) => _m.Emit(new SetColMinWidth { Sheet = nm, Col = Vba71.ColN(col), Min = w, From = "EnsureMinWidth" });
        switch (idx)
        {
            case 1: Fit("H:H"); Min("H", 14); break;
            case 2: Fit("F:L"); Min("I", 12); Min("J", 12); Min("K", 12); Min("L", 14); break;
            case 3: Fit("E:H"); break;
            case 4:
                // CTCapDanhMuc: cột F (Danh mục công tác) > 60 → 40. Độ rộng F lúc này = độ rộng trong file (chưa bước nào đổi).
                if (PlanModel.ColWidth(ws, 6) > 60) _m.SetColWidth(ws, 6, 6, 40, "CTCapDanhMuc");
                var dai = CtCot.ThuCotMa(_m, ws, _s);
                if (!_s.AnMaHieuCT && dai.Count == 0) Fit("E:E");
                Fit("G:L");
                CTWrapDanhMuc(ws);
                Fit(CtCot.GiuRongP(ws, _pa[ws].C2) ? "O:O" : "O:P");   // tiêu đề P dài → giữ độ rộng trong file
                Min("P", 15); Min("O", 13);
                for (int c = CtCot.CotKL + 1; c <= _pa[ws].C2; c++)   // cột thêm: giữ độ rộng trong file, tối thiểu 12
                    if (!ws.IsColumnHidden(c - 1)) Min(Vba71.ColL(c), 12);
                CtCot.GianDongMa(_m, ws, dai, _pa[ws]);
                break;
            case 5: Fit("F:F"); GiaThangWrapGhiChu(ws); break;
            case 6: Fit("G:S"); break;
            case 7: Fit("C:G"); break;
            case 8: Fit("C:J"); break;
        }
    }

    void CTWrapDanhMuc(ISheet ws) => Proc71.CTWrapDanhMuc(_m, ws, _pa[ws]);

    void GiaThangWrapGhiChu(ISheet ws) => Proc71.GiaThangWrapGhiChu(_m, ws);
}
