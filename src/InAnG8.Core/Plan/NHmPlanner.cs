using InAnG8.Core.Detect;
using NPOI.SS.UserModel;

namespace InAnG8.Core.Plan;

/// <summary>
/// Nhánh FILE NHIỀU HẠNG MỤC – chuyển 1:1 <c>ProcessWorkbookNHM</c> của 7.1 (hệ 6 sheet: 1 THKP, 2 GTH, 3 ĐGCT, 4 CT,
/// 5 GT, 6 TB) cùng <c>ApplyTemplateSel</c> / <c>ApplyCustomN</c> / thứ tự HM (<c>HmSequence</c>).
/// <para>TÁCH: mỗi HM 1 PDF (Steps của PDF = các bước dàn trang HM đó; After = hiện lại mọi dòng cho HM sau).
/// GHÉP: mọi HM 1 PDF, sheet dùng lại cho HM sau là bản chép tạm (CopySheetTemp).</para>
/// Trạng thái dồn qua các HM như 7.1: mô hình NPOI áp chính các op để HM sau thấy đúng chữ / dòng ẩn / gộp ô.
/// </summary>
internal sealed class NHmPlanner
{
    const int N = DtWorkbook.HmSheetCount;
    const int MaxHm = DtWorkbook.MaxHm;
    readonly PlanModel _m;
    readonly PlanSettings _s;
    readonly IReadOnlyList<string> _hmNames;      // gHMNames (1-based → [hm - 1])
    readonly int _hmCount;
    readonly bool _ghep;

    // gTplSel / gOrderN / gSelN / gOrdNH / gOriN / gHmOrd
    readonly bool[] _tplSel = new bool[N + 1];
    readonly int[] _orderN = new int[N + 1];
    readonly bool[,] _selN = new bool[N + 1, MaxHm + 1];
    readonly int[,] _ordNH = new int[N + 1, MaxHm + 1];
    readonly int[,] _oriN = new int[N + 1, MaxHm + 1];
    readonly int[] _hmOrd = new int[MaxHm + 1];

    readonly ISheet?[] _ws = new ISheet?[N + 1];
    readonly bool[] _isSplit = new bool[N + 1];
    int _curHm;
    /// <summary>mHFDone: sheet đã xóa header/footer trong file này (mỗi sheet chỉ xóa 1 lần).</summary>
    readonly HashSet<string> _hfDone = new();
    string _warn = "";

    public NHmPlanner(PlanModel m, PlanSettings s, IReadOnlyList<string> hmNames)
    {
        _m = m; _s = s; _hmNames = hmNames; _hmCount = hmNames.Count;
        _ghep = s.Ghep;

        // APP_Run: gTplSel / gOrderN theo selN; sheet chỉ có trong lựa chọn riêng (custN) → xếp sau cùng
        for (int k = 1; k <= N; k++) _orderN[k] = 99;
        var ids = Vba71.TongParseSel(s.SelN, "6,1,2,3,5", N);
        for (int k = 0; k < ids.Count; k++) { _tplSel[ids[k]] = true; _orderN[ids[k]] = k + 1; }
        int nO = ids.Count;
        var custN = s.CustN ?? "";
        if (custN.Length > 0)
            foreach (var part in custN.Split(';'))
                foreach (var id in Vba71.TongParseSel(part, "", N))
                    if (_orderN[id] == 99) _orderN[id] = ++nO;

        // API_SetHmOrder
        var ord = (s.HmOrd ?? "").Trim(' ');
        if (ord.Length > 0)
        {
            var p = ord.Split(',');
            for (int k = 0; k < p.Length && k + 1 <= MaxHm; k++) _hmOrd[k + 1] = VbVal(p[k]);
        }

        ApplyTemplateSel(custN);
    }

    /// <summary>gForcePdf(hm): file tổng ép tên PDF từng HM ("" / null = tên theo HmSuffix).</summary>
    readonly string?[] _forcePdf = new string?[MaxHm + 1];

    /// <summary>
    /// File tổng (<c>TongDoFile</c>): gSelN / gOrderN / gOrdNH / gOriN / gForcePdf do TongDoFile tính sẵn thay cho
    /// ApplyTemplateSel (HM không có sheet nào được chọn thì không in).
    /// </summary>
    public NHmPlanner(PlanModel m, PlanSettings s, IReadOnlyList<string> hmNames, NHmSel sel) : this(m, s, hmNames)
    {
        for (int k = 1; k <= N; k++)
        {
            _orderN[k] = sel.OrderN[k];
            for (int hm = 1; hm <= MaxHm; hm++)
            {
                _selN[k, hm] = sel.SelN[k, hm];
                _ordNH[k, hm] = sel.OrdNH[k, hm];
                _oriN[k, hm] = sel.OriN[k, hm];
            }
        }
        for (int hm = 1; hm <= MaxHm; hm++) _forcePdf[hm] = sel.ForcePdf[hm];
    }

    /// <summary>Chuỗi cảnh báo " [Sheet khong co khoi HMk]…" của lần Build vừa rồi (gLastErr2 = "Bo qua:" &amp; warn).</summary>
    public string Warn => _warn;

    string HmName(int hm) => hm >= 1 && hm <= _hmCount ? _hmNames[hm - 1] : "";
    string HmKind(int hm) => DtWorkbook.KindFromName(HmName(hm));
    string HmNewName(int hm) => hm >= 1 && hm <= _s.HmRename.Count ? _s.HmRename[hm - 1] ?? "" : "";

    /// <summary>CInt(Val(s)): số nguyên đầu chuỗi (bỏ cách), không có → 0.</summary>
    static int VbVal(string s)
    {
        s = s.Replace(" ", "").Replace("\t", "");
        int i = 0, sign = 1;
        if (i < s.Length && (s[i] == '-' || s[i] == '+')) { if (s[i] == '-') sign = -1; i++; }
        long v = 0;
        while (i < s.Length && char.IsAsciiDigit(s[i]) && v < 100000) v = v * 10 + (s[i++] - '0');
        return (int)(sign * v);
    }

    /// <summary>VBA <c>ApplyTemplateSel</c> + <c>ApplyCustomN</c>.</summary>
    void ApplyTemplateSel(string custN)
    {
        for (int hm = 1; hm <= _hmCount; hm++)
            for (int k = 1; k <= N; k++)
                _selN[k, hm] = k switch
                {
                    5 => _tplSel[k] && hm == _hmCount,                 // Giá tháng: HM CUỐI
                    6 => _tplSel[k] && DtWorkbook.HmIsTB(HmName(hm)),  // TH chi phí TB: HM lắp đặt / thiết bị
                    _ => _tplSel[k],
                };
        if (custN.Length == 0) return;
        var p = custN.Split(';');
        for (int hm = 1; hm <= _hmCount; hm++)
        {
            if (hm - 1 >= p.Length || VnText.VbTrim(p[hm - 1]).Length == 0) continue;
            for (int k = 1; k <= N; k++) _selN[k, hm] = false;
            var ids = Vba71.TongParseSel(p[hm - 1], "", N);
            foreach (var id in ids) _selN[id, hm] = true;
            for (int k = 0; k < ids.Count; k++) _ordNH[ids[k], hm] = k + 1;   // thứ tự riêng HM này = thứ tự gõ
            var oris = Vba71.TongParseOri(p[hm - 1], N);
            for (int k = 1; k <= N; k++) _oriN[k, hm] = oris[k];
        }
    }

    int OrdN(int idx) => _orderN[idx] < 1 ? 99 : _orderN[idx];
    int OrdNH(int idx, int hm)
    {
        int o = hm >= 1 && hm <= MaxHm ? _ordNH[idx, hm] : 0;
        return o < 1 ? OrdN(idx) : o;
    }

    /// <summary>VBA <c>HmSequence</c>: thứ tự in các HM (sắp theo gHmOrd, bằng nhau → theo file).</summary>
    List<int> HmSequence()
    {
        int HmOrdKey(int hm) { int o = _hmOrd[hm]; if (o < 1) o = hm; return o * 100 + hm; }
        int n = Math.Max(_hmCount, 1);
        return Enumerable.Range(1, n).OrderBy(HmOrdKey).ToList();   // sắp ổn định = sắp chèn của VBA
    }

    /// <summary>VBA <c>SortedSheetsForHm</c>: mã sheet được chọn cho HM, sắp theo OrdNH (ổn định theo mã).</summary>
    List<int> SortedSheetsForHm(int hm) =>
        Enumerable.Range(1, N).Where(k => _selN[k, hm] && _ws[k] != null).OrderBy(k => OrdNH(k, hm)).ToList();

    /// <summary>VBA <c>OriPick2</c>.</summary>
    string OriPick2(int idx, string def) => (_curHm >= 1 && _curHm <= MaxHm ? _oriN[idx, _curHm] : 0) switch
    {
        1 => "portrait",
        2 => "landscape",
        _ => def,
    };

    // ================================================================
    //  ProcessWorkbookNHM
    // ================================================================

    /// <summary>Lập kế hoạch. Steps chung ghi vào <see cref="PlanModel.Sink"/> hiện tại; trả các PDF (null + lý do nếu 7.1 trả False).</summary>
    public (List<PdfJob>? Jobs, string Message) Build(Dictionary<string, List<int[]>> uh, string folder, string baseName)
    {
        var first = _m.Sheets[0].SheetName;
        _m.Emit(new ScreenUpdating { Sheet = first, On = true, From = "ProcessWorkbookNHM" });
        if (!_s.ShowZeros) Proc71.TongSetDisplayZeros(_m, false);
        Proc71.TongHideBangChu(_m, _s.KeepBangChu);
        Proc71.TongHideNames(_m, _s.AnDuAn, _s.AnCongTrinh);

        for (int k = 1; k <= N; k++) _ws[k] = _m.Dt.FindSheet2(k);
        _m.SyncVisibility("Find2Sheet");
        Proc71.TongApplyNames(_m, _s.TenDuAn, _s.TenCongTrinh);
        if (!_s.NoUpper) Proc71.TongUpperTHKP(_m);
        if (_ws[6] != null && !Proc71.TongTBHasData(_m.Dt.FindSheet1(8))) _ws[6] = null;   // TB toàn số 0 → không in

        // Sheet nào thật sự chia khối (≥ 2 khối)?
        for (int k = 1; k <= 4; k++)
            if (_ws[k] != null)
            {
                _m.UnhideAllRows(_ws[k]!, "ProcessWorkbookNHM");
                _isSplit[k] = Blocks71.ScanBlocks(_ws[k]!, k).Count >= 2;
            }

        var jobs = new List<PdfJob>();
        var used = new bool[N + 1];
        var tmpNames = new List<string>();
        var allNames = new List<string>();
        var common = _m.Sink;
        var ghepSteps = new List<PlanOp>();
        var seq = HmSequence();

        for (int q = 1; q <= _hmCount; q++)
        {
            int hm = seq[q - 1];
            _curHm = hm;
            var lst = SortedSheetsForHm(hm);
            if (lst.Count == 0) continue;
            var steps = _ghep ? ghepSteps : new List<PlanOp>();
            _m.Sink = steps;
            var exp = new List<string>();
            foreach (var idx in lst)
            {
                ISheet target;
                if (_ghep && used[idx])
                {
                    target = CopySheetTemp(_ws[idx]!);
                    tmpNames.Add(target.SheetName);
                }
                else target = _ws[idx]!;
                used[idx] = true;
                _m.UnhideAllRows(target, "ProcessWorkbookNHM");

                int physBlk;
                bool split = _isSplit[idx];
                if (split)
                {
                    physBlk = Blocks71.PhysBlockForHm(target, idx, hm, HmName(hm), HmKind(hm), _hmCount);
                    if (physBlk == 0) { _warn += " [" + Sheet2Name(idx) + " khong co khoi HM" + hm + "]"; continue; }
                }
                else physBlk = 1;

                PrepareCols2(idx, target);
                // HideComments2: sau ClearComments không còn ghi chú nào → bỏ.
                if (split) HideOtherBlock(target, idx, physBlk);
                var (pa, hostRows) = ApplyPageSetup2(idx, target, physBlk, split);
                var nm = target.SheetName;
                _m.Emit(new ResetPageBreaks { Sheet = nm, From = "ProcessWorkbookNHM" });
                _m.Emit(new Calculate { Sheet = nm, From = "ProcessWorkbookNHM" });
                if (hostRows)
                    Proc71.EnsureBottomBordersHost(_m, target, pa, "EnsureBorders2", lastVisible: true);
                else
                    Proc71.EnsureBottomBordersInPrintArea(_m, target, pa, "EnsureBorders2", lastVisible: true);
                HideColsFinal2(idx, target);
                // ForceOri2 lần 2: hướng đã đặt ở ApplyPageSetup2, không đổi → bỏ.
                var nn = HmNewName(hm);
                if (nn.Length > 0)
                {
                    Proc71.ApplyHmRenameSheet(_m, target, HmName(hm), nn, pa);
                    Proc71.ApplyHmRenameSheet(_m, target, Proc71.CtHmAlias(_m, hm), nn, pa);
                }
                if (idx == 4) Proc71.CtBangKhoiLuong(_m, target, _s.TieuDeKL, _s.AnSoHM);
                exp.Add(nm);
            }
            if (exp.Count == 0) continue;

            if (_ghep) { allNames.AddRange(exp); continue; }

            var outP = Path.Combine(folder, baseName + Blocks71.HmSuffix(HmName(hm), HmNewName(hm), q, _s.TenHM) + ".pdf");
            if (!string.IsNullOrEmpty(_forcePdf[hm])) outP = _forcePdf[hm]!;
            BeforeExport(exp, uh);
            // trả sheet gốc về nguyên trạng trước khi dùng cho HM sau
            var after = new List<PlanOp>();
            _m.Sink = after;
            foreach (var idx in lst) _m.UnhideAllRows(_ws[idx]!, "ProcessWorkbookNHM");
            jobs.Add(new PdfJob { Output = outP, Sheets = exp, Steps = steps, After = after, MoveToFront = false });
        }

        if (_ghep && allNames.Count > 0)
        {
            _m.Sink = ghepSteps;
            BeforeExport(allNames, uh);
            var after = new List<PlanOp>();
            _m.Sink = after;
            // CleanupTmpSheets + UnhideAllBlocks
            foreach (var t in tmpNames) _m.DeleteSheet(_m.Sheets.First(s => s.SheetName == t), "CleanupTmpSheets");
            for (int k = 1; k <= N; k++) if (_ws[k] != null) _m.UnhideAllRows(_ws[k]!, "UnhideAllBlocks");
            jobs.Add(new PdfJob
            {
                Output = Path.Combine(folder, baseName + ".pdf"), Sheets = allNames, Steps = ghepSteps, After = after, MoveToFront = false,
            });
        }
        else if (!_ghep)
        {
            // UnhideAllBlocks (CleanupTmpSheets không có gì khi TÁCH) – sau PDF cuối, không ảnh hưởng bản in.
        }
        _m.Sink = common;

        if (jobs.Count == 0) return (null, "Khong co sheet nao de in." + _warn);
        var msg = _hmCount + " HM -> " + string.Join(" | ", jobs.Select(j => Path.GetFileName(j.Output)));
        if (_warn.Length > 0) msg += "  [canh bao: Bo qua:" + _warn + "]";
        return (jobs, msg);
    }

    /// <summary>ExportSheetGroupToPdf2 – phần trước khi xuất: ẩn lại dòng "Bằng chữ" + dòng người dùng đã ẩn.</summary>
    void BeforeExport(List<string> names, Dictionary<string, List<int[]>> uh)
    {
        foreach (var nm in names)
        {
            var ws = _m.Sheets.First(s => s.SheetName == nm);
            Proc71.TongHideBangChuWs(_m, ws, _s.KeepBangChu);
            Proc71.TongHideNamesWs(_m, ws, _s.AnDuAn, _s.AnCongTrinh);
            Proc71.UHReapply(_m, uh, ws);
        }
    }

    static string Sheet2Name(int idx) => idx switch
    {
        1 => "THKP hang muc", 2 => "Gia tong hop", 3 => "Don gia chi tiet", 4 => "Cong trinh",
        5 => "Gia thang (chung)", 6 => "TH chi phi TB (chung)", _ => "",
    };

    /// <summary>VBA <c>CopySheetTemp</c>: chép sheet, đặt tên tạm duy nhất "TMP2HM_&lt;tên&gt;" (27 ký tự) [+ "_n"].</summary>
    ISheet CopySheetTemp(ISheet src)
    {
        var baseNm = VnText.Left("TMP2HM_" + src.SheetName, 27);
        var tryNm = baseNm;
        for (int n = 1; _m.SheetNameExists(tryNm); n++) tryNm = VnText.Left(baseNm, 27) + "_" + n;
        return _m.CopySheet(src, tryNm, "CopySheetTemp");
    }

    // ================================================================
    //  PrepareCols2 / HideColsFinal2
    // ================================================================

    void PrepareCols2(int idx, ISheet ws)
    {
        const string F = "PrepareCols2";
        _m.Emit(new ClearComments { Sheet = ws.SheetName, From = F });
        switch (idx)
        {
            case 2:
                _m.SetColWidth(ws, 12, 12, 16, F);
                _m.SetColsHidden(ws, 12, 12, !_s.TongCot, F);
                break;
            default:
                HideCols(idx, ws, F);
                break;
        }
    }

    void HideColsFinal2(int idx, ISheet ws) => HideCols(idx, ws, "HideColsFinal2");

    /// <summary>Phần ẩn cột chung của PrepareCols2 / HideColsFinal2.</summary>
    void HideCols(int idx, ISheet ws, string f)
    {
        switch (idx)
        {
            case 1: _m.SetColsHidden(ws, 5, 7, true, f); break;                  // E:G
            case 2: _m.SetColsHidden(ws, 12, 12, !_s.TongCot, f); break;         // L
            case 4:                                                               // hiện A, E, F:L, O:P (ẩn A:AM rồi mở lại)
                CtCot.AnHien(_m, ws, _s, f);
                break;
            case 5:
                _m.SetColsHidden(ws, 5, 5, true, f);                              // E
                _m.SetColsHidden(ws, 7, 10, true, f);                             // G:J
                Proc71.GiaThangHideMaSo(_m, ws, _s.GtShowMaSo);
                break;
        }
    }

    // ================================================================
    //  HideOtherBlock
    // ================================================================

    void HideOtherBlock(ISheet ws, int idx, int hm)
    {
        const string F = "HideOtherBlock";
        _m.UnhideAllRows(ws, F);
        var bk = Blocks71.ScanBlocks(ws, idx);
        if (bk.Count < 2) return;
        var rows = new List<int>();
        for (int i = 1; i <= bk.Count; i++)
            if (i != hm && bk[i - 1].Bottom >= bk[i - 1].Top)
                rows.AddRange(Enumerable.Range(bk[i - 1].Top, bk[i - 1].Bottom - bk[i - 1].Top + 1));
        _m.SetRowsHidden(ws, rows, true, F, onlyChanges: false);

        // Công trình: tiêu đề + dòng tiêu đề cột chỉ nằm ở đầu khối 1 → HM ≥ 2 hiện lại các dòng này và ghi tên HM của nó.
        if (idx != 4) return;
        var (hT1, hT2) = Blocks71.FindHeaderRowInRange(ws, idx, bk[0].Top, bk[0].Bottom);
        if (hT1 <= 0) return;
        int hEnd = hT2 >= hT1 ? hT2 : hT1;
        if (hm > 1) _m.SetRowsHidden(ws, Enumerable.Range(bk[0].Top, hEnd - bk[0].Top + 1), false, F, onlyChanges: false);
        var nmTxt = VnText.VbTrim(Vba71.SafeText2(ws, bk[hm - 1].HmRow, 6));
        if (nmTxt.Length == 0) return;
        for (int rN = bk[0].Top; rN <= hT1 - 1; rN++)
        {
            if (VnText.Left(VnText.NormUp(Vba71.SafeText2(ws, rN, 1)), 8) != "HANG MUC") continue;
            if (!string.Equals(Vba71.SafeText2(ws, rN, 1), nmTxt, StringComparison.Ordinal)) _m.SetText(ws, rN, 1, nmTxt, F);
            break;
        }
    }

    // ================================================================
    //  ApplyPageSetup2
    // ================================================================

    /// <summary>Trả vùng in đã đặt và cờ "có dòng do host ẩn" (HideFullyBlankRows – mô hình không biết dòng nào).</summary>
    ((int R1, int C1, int R2, int C2) Pa, bool HostRows) ApplyPageSetup2(int idx, ISheet ws, int hm, bool split)
    {
        var (paTop, paBottom, titleRow, titleRow2) = GetBlockRange(ws, idx, hm, split);

        // Tiêu đề 2 dòng gộp "hỗn hợp" → bỏ gộp rồi gộp lại trước khi đặt vùng in / dòng lặp
        if (titleRow > 0 && titleRow2 > 0)
            switch (idx)
            {
                case 2: Proc71.RefreshTwoRowHeaderMerge(_m, ws, titleRow, titleRow2, 1, 12, new[] { 6, 8, 9, 11 }); break;
                case 4: CtCot.GopTieuDe(_m, ws, titleRow, titleRow2); CtCot.CaoTieuDe(_m, ws, _s, titleRow, titleRow2); break;
                case 6: Proc71.RefreshTwoRowHeaderMerge(_m, ws, titleRow, titleRow2, 1, 10, new[] { 7, 8 }); break;
            }

        string endCol = idx switch
        {
            1 => Vba71.ColL(Vba71.THKPLayout(ws, paTop, paBottom).LastCol),
            2 => _s.TongCot ? "L" : "K",
            3 => "H",
            4 => Vba71.ColL(CtCot.CotCuoi(ws, _s)),
            5 => "K",
            6 => "J",
            _ => "H",
        };
        string titleRows = titleRow > 0
            ? (titleRow2 > 0 && titleRow2 >= titleRow ? $"${titleRow}:${titleRow2}" : $"${titleRow}:${titleRow}")
            : "";
        string ori = idx is 1 or 2 or 6 ? OriPick2(idx, "landscape") : OriPick2(idx, "portrait");
        bool clearHf = _hfDone.Add(ws.SheetName);
        _m.Emit(new PageSetup
        {
            Sheet = ws.SheetName, From = "ApplyPageSetup2",
            Paper = _s.Paper, Zoom = false, FitToWide = 1, FitToTall = idx == 1 ? 1 : 0,
            MarginsCm = new[] { 2.5, 1, 2.5, 1.5, 1, 1 },
            BlackWhite = true, CenterH = true, PrintArea = $"$A${paTop}:${endCol}${paBottom}", TitleRows = titleRows, Orientation = ori,
            ClearHeaderFooter = clearHf,
        });
        var pa = (paTop, 1, paBottom, Vba71.ColN(endCol));

        _m.Emit(new ScreenUpdating { Sheet = ws.SheetName, On = false, From = "ApplyPageSetup2" });
        Proc71.FixIntDecimals(_m, ws, pa);
        AutoFitNum2(ws, idx, pa);
        HideColsFinal2(idx, ws);
        _m.Emit(new HostFixHash { Sheet = ws.SheetName, From = "FixHashCells" });
        _m.Emit(new ScreenUpdating { Sheet = ws.SheetName, On = true, From = "ApplyPageSetup2" });

        bool hostRows = false;
        if (idx == 6)
        {   // TH chi phí TB: ẩn mọi dòng trống hoàn toàn (.Text) trong khối đang in → host đo
            int dataStart6 = (titleRow2 > 0 ? titleRow2 : titleRow) + 1;
            if (paBottom >= dataStart6)
            {
                hostRows = true;
                _m.Emit(new HostProc
                {
                    Sheet = ws.SheetName, Name = "HideFullyBlankRows", From = "HideFullyBlankRows",
                    Args = new() { dataStart6.ToString(), paBottom.ToString(), "1", "10" },
                });
            }
        }
        return (pa, hostRows);
    }

    /// <summary>VBA <c>GetBlockRange</c>: dòng đầu / cuối vùng in của khối + dòng tiêu đề cột.</summary>
    (int Top, int Bottom, int Title1, int Title2) GetBlockRange(ISheet ws, int idx, int hm, bool split)
    {
        int lastR = Blocks71.SheetLastRow2(ws, idx);
        if (!split)                                     // gAssign2(idx) <> 3: sheet chung → in toàn bộ
        {
            var (t1, t2) = Blocks71.FindHeaderRowInRange(ws, idx, 1, lastR);
            return (1, lastR, t1, t2);
        }
        var bk = Blocks71.ScanBlocks(ws, idx);
        if (bk.Count < hm || bk.Count < 1)
        {
            var (t1, t2) = Blocks71.FindHeaderRowInRange(ws, idx, 1, lastR);
            return (1, lastR, t1, t2);
        }
        int top = bk[hm - 1].Top, bottom = bk[hm - 1].Bottom;
        if (bottom < top) bottom = top;
        // GTH, xuất TÁCH: mỗi PDF dừng ở dòng "TỔNG HẠNG MỤC" của chính nó
        if (idx == 2 && !_ghep)
        {
            int lastTHM = 0;
            for (int r = top; r <= bottom; r++)
                if (VnText.Left(VnText.NormUp(Vba71.SafeText2(ws, r, 3)), 13) == "TONG HANG MUC") lastTHM = r;
            if (lastTHM > top) bottom = lastTHM;
        }
        var (tr1, tr2) = Blocks71.FindHeaderRowInRange(ws, idx, top, bottom);
        // Công trình HM ≥ 2: tiêu đề cột nằm ở khối 1
        if (idx == 4 && hm > 1 && tr1 == 0)
        {
            (tr1, tr2) = Blocks71.FindHeaderRowInRange(ws, idx, bk[0].Top, bk[0].Bottom);
            if (tr1 > 0) top = bk[0].Top;
        }
        return (top, bottom, tr1, tr2);
    }

    /// <summary>VBA <c>AutoFitNum2</c>.</summary>
    void AutoFitNum2(ISheet ws, int idx, (int R1, int C1, int R2, int C2) pa)
    {
        const string F = "AutoFitNum2";
        var nm = ws.SheetName;
        void Fit(string cols) => _m.Emit(new HostAutoFitCols { Sheet = nm, Cols = cols, From = F });
        switch (idx)
        {
            case 1: Fit("H:H"); break;
            case 2:
                Fit("I:K");
                if (_s.TongCot) _m.SetColWidth(ws, 12, 12, 16, F);
                break;
            case 3: Fit("F:H"); break;
            case 4:
                // CTCapDanhMuc: độ rộng cột F lúc này có thể đã bị HM trước nới (FixHashCells) → host đo
                _m.Emit(new HostProc { Sheet = nm, Name = "CTCapDanhMuc", From = "CTCapDanhMuc" });
                var dai = CtCot.ThuCotMa(_m, ws, _s);
                Fit("K:L");
                Proc71.CTWrapDanhMuc(_m, ws, pa);
                CtCot.GianDongMa(_m, ws, dai, pa);
                break;
            case 5: Fit("F:F"); Proc71.GiaThangWrapGhiChu(_m, ws); break;
            case 6: Fit("D:J"); break;
        }
    }
}

/// <summary>
/// Lựa chọn sheet file nhiều HM do <c>TongDoFile</c> tính (mảng VBA gSelN(1..6, 1..20), gOrderN(1..6), gOrdNH, gOriN, gForcePdf(1..20)).
/// Chỉ số 0 bỏ qua (giữ đúng chỉ số 1-based của VBA).
/// </summary>
internal sealed class NHmSel
{
    public bool[,] SelN { get; } = new bool[DtWorkbook.HmSheetCount + 1, DtWorkbook.MaxHm + 1];
    public int[] OrderN { get; } = Enumerable.Repeat(99, DtWorkbook.HmSheetCount + 1).ToArray();
    public int[,] OrdNH { get; } = new int[DtWorkbook.HmSheetCount + 1, DtWorkbook.MaxHm + 1];
    public int[,] OriN { get; } = new int[DtWorkbook.HmSheetCount + 1, DtWorkbook.MaxHm + 1];
    public string?[] ForcePdf { get; } = new string?[DtWorkbook.MaxHm + 1];
}
