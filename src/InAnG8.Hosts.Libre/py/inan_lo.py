# -*- coding: utf-8 -*-
"""LibreHost (INAN-T041): chạy PrintPlan (JSON, cùng định dạng ExcelHost dùng) trên LibreOffice qua UNO rồi xuất PDF.

Chạy TRONG tiến trình soffice (script provider, nhanh) hoặc ngoài (nối socket) – cùng hàm run().
  Ngoài:  <python LO> inan_lo.py <cổng> <plan.json> <kết quả.json>
Mọi thao tác chạy trên BẢN CHÉP của file nguồn; lỗi 1 thao tác → ghi cảnh báo, chạy tiếp (On Error Resume Next của 7.1).
Bù lệch riêng LibreOffice (spike P0):
  - số lẻ "#,##0.##0": Excel in số lẻ thật + số 0 bắt buộc, LO in đủ → đổi định dạng từng ô;
  - đen trắng (PageSetup.BlackAndWhite) → đổi chữ / nền về đen-trắng trên bản xuất;
  - ẩn số 0 theo sheet (DisplayZeros) → kiểu trang PrintZeroValues;
  - LO xuất cả sheet ẩn → PDF xuất từ bản chép chỉ còn các sheet cần in (công thức đã đổi thành giá trị).
"""
import unicodedata
import json, math, os, re, shutil, sys, tempfile, time, traceback

import uno
from com.sun.star.beans import PropertyValue
from com.sun.star.table import CellRangeAddress, BorderLine2
from com.sun.star.awt import FontDescriptor
from com.sun.star.table.CellContentType import VALUE, FORMULA

HMM_PER_PT = 2540.0 / 72.0
HASH_MAX_GROW = 1.3
ORPHAN_ROWS = 2      # trang cuối ≤ 2 dòng → co tỉ lệ (người dùng 04/12)
ORPHAN_MIN = 6      # trang cuối 3–5 dòng → ngắt sớm cho đủ 6 dòng (người dùng 04/12)
ORPHAN_MAXCO = 10    # co tối đa 10 % tỉ lệ đang có (đo 3 bộ: cần 3–8 %)


def pv(n, v):
    p = PropertyValue(); p.Name = n; p.Value = v; return p


def vn_num(x, d=None):
    """So dang Viet: . nghin, , thap phan (05/12 người dùng). d=None: bo 0 thua."""
    if d is None:
        r = repr(round(float(x), 10))
        d = 0 if ("e" in r or "." not in r or r.endswith(".0")) else len(r.split(".")[1])
    t = ("{:,.%df}" % d).format(x)
    return t.replace(",", "").replace(".", ",").replace("", ".")


def col_num(s):
    n = 0
    for ch in s.upper():
        n = n * 26 + (ord(ch) - 64)
    return n


def col_letter(c):
    s = ""
    while c > 0:
        c, m = divmod(c - 1, 26); s = chr(65 + m) + s
    return s


_A1 = re.compile(r"^\$?([A-Za-z]{1,3})?\$?(\d+)?$")


def parse_ref(ref):
    """'A1' / 'A' / '5' / '$A$1' → (col|None, row|None), 1-based."""
    m = _A1.match(ref.strip())
    if not m:
        raise ValueError("địa chỉ lạ: " + ref)
    c = col_num(m.group(1)) if m.group(1) else None
    r = int(m.group(2)) if m.group(2) else None
    return c, r


def parse_area(addr):
    """'A1:H50' / 'E:H' / '8:20' / 'F' / 'B7' → (c1, r1, c2, r2) 1-based; None = cả dòng / cả cột."""
    if "!" in addr:
        addr = addr.split("!")[-1]
    p = addr.split(":")
    a = parse_ref(p[0]); b = parse_ref(p[-1])
    return a[0], a[1], b[0], b[1]


MAXC, MAXR = 16383, 1048575


class Runner:
    def __init__(self, ctx, plan, warn):
        self.ctx = ctx; self.smgr = ctx.ServiceManager; self.plan = plan; self.warn = warn
        self.desk = self.smgr.createInstanceWithContext("com.sun.star.frame.Desktop", ctx)
        try:
            load_private_fonts(self.desk)
            if os.environ.get("INAN_LO_DEBUG"):
                dev = self.smgr.createInstanceWithContext("com.sun.star.awt.Toolkit", ctx).createScreenCompatibleDevice(10, 10)
                warn.append("phông LO: " + ", ".join(sorted({f.Name for f in dev.getFontDescriptors() if "Narrow" in f.Name or "InAn" in f.Name})))
        except Exception as e:
            warn.append("phông InAnG8 Narrow: %s" % e)
        self.tmp = tempfile.mkdtemp(prefix="inan_lo_doc_")
        self.doc = None
        self.ratio = {}           # sheet -> hmm / 1 ký tự Excel
        self.bw = {}              # sheet -> True (in đen trắng)
        self.fmt_cache = {}
        self.font_cache = {}
        self.dev = None
        self.hash_len = 0
        self.vi = uno.createUnoStruct("com.sun.star.lang.Locale"); self.vi.Language = "vi"; self.vi.Country = "VN"
        self.en = uno.createUnoStruct("com.sun.star.lang.Locale"); self.en.Language = "en"; self.en.Country = "US"

    # ---------------- mở / đóng ----------------
    def open(self):
        src = self.plan["source"]
        cp = os.path.join(self.tmp, "nguon" + os.path.splitext(src)[1])
        shutil.copyfile(src, cp)
        self.doc = self.desk.loadComponentFromURL(uno.systemPathToFileUrl(cp), "_blank", 0, (
            pv("Hidden", True), pv("UpdateDocMode", 0), pv("MacroExecutionMode", 0), pv("ReadOnly", False)))
        if self.doc is None:
            raise RuntimeError("LibreOffice không mở được file " + src)
        try:
            self.doc.lockControllers()
        except Exception:
            pass
        widths = self.plan.get("xlsColWidths") or {}
        allr = []
        for name, cols in widths.items():
            rs = []
            try:
                sh = self.doc.Sheets.getByName(name)
                for c, w in cols.items():
                    if w > 0.5:
                        lw = sh.Columns.getByIndex(int(c) - 1).Width
                        if lw > 0:
                            rs.append(lw / w)
            except Exception:
                pass
            if rs:
                rs.sort(); self.ratio[name] = rs[len(rs) // 2]; allr.append(self.ratio[name])
        allr.sort()
        self.ratio_default = allr[len(allr) // 2] if allr else 200.0
        # chiều cao dòng như Excel đã lưu (LO tự tính lại khi nhập .xls)
        for name, runs in (self.plan.get("xlsRowHeights") or {}).items():
            try:
                sh = self.doc.Sheets.getByName(name)
            except Exception:
                continue
            for a, b, h in runs:
                try:
                    rows = self.rows(sh, a, b)
                    vis = None
                    rows.Height = int(round(h * HMM_PER_PT))
                except Exception:
                    pass

    def close(self):
        try:
            if self.doc is not None:
                self.doc.close(True)
        except Exception:
            pass
        shutil.rmtree(self.tmp, ignore_errors=True)

    def ws(self, name):
        return self.doc.Sheets.getByName(name)

    def rt(self, sheet):
        return self.ratio.get(sheet, self.ratio_default)

    def area(self, sh, addr):
        c1, r1, c2, r2 = parse_area(addr)
        c1 = c1 or 1; r1 = r1 or 1
        c2 = c2 if c2 else (MAXC + 1)
        r2 = r2 if r2 else (MAXR + 1)
        return sh.getCellRangeByPosition(c1 - 1, r1 - 1, c2 - 1, r2 - 1)

    def rows(self, sh, r1, r2):
        return sh.getCellRangeByPosition(0, r1 - 1, 0, r2 - 1).Rows

    def cols(self, sh, c1, c2):
        return sh.getCellRangeByPosition(c1 - 1, 0, c2 - 1, 0).Columns

    def colspec(self, sh, spec):
        """'E:H' / 'E' / '5' → Columns."""
        p = spec.split(":")
        a = p[0].strip(); b = p[-1].strip()
        c1 = int(a) if a.isdigit() else col_num(a.replace("$", ""))
        c2 = int(b) if b.isdigit() else col_num(b.replace("$", ""))
        return self.cols(sh, c1, c2)

    # ---------------- chạy thao tác ----------------
    def run_op(self, op):
        t0 = time.time()
        try:
            self.do(op)
        except Exception as e:
            self.warn.append("%s [%s] (%s): %s" % (op.get("op"), op.get("sheet"), op.get("from"), str(e).splitlines()[0] if str(e) else type(e).__name__))
        dt = time.time() - t0
        if dt >= 2:
            self.warn.append("chậm %.1fs: %s [%s] (%s)" % (dt, op.get("op"), op.get("sheet"), op.get("from")))

    def do(self, o):
        k = o["op"]
        sh = None if k == "deleteSheet" else self.ws(o["sheet"])
        if k == "rowsHidden":
            for a, b in o["ranges"]:
                self.rows(sh, a, b).IsVisible = not o.get("hidden", True)
        elif k == "colsHidden":
            for a, b in o["ranges"]:
                self.cols(sh, a, b).IsVisible = not o.get("hidden", True)
        elif k == "colWidth":
            # Excel: đặt ColumnWidth > 0 cho cột đang ẩn thì cột HIỆN lại; LO giữ ẩn → mất cột «Ghi chú» Giá tháng
            cs = self.cols(sh, o["col"], max(o["col"], o.get("colTo", 0)))
            cs.Width = int(round(o["width"] * self.rt(o["sheet"])))
            if o["width"] > 0:
                cs.IsVisible = True
        elif k == "rowHeight":
            rs = self.rows(sh, o["row"], max(o["row"], o.get("rowTo", 0)))
            rs.Height = int(round(o["height"] * HMM_PER_PT))
            if o["height"] > 0:     # như Excel: đặt RowHeight > 0 thì dòng ẩn hiện lại
                rs.IsVisible = True
        elif k == "unmerge":
            self.area(sh, o["range"]).merge(False)
        elif k == "merge":
            self.area(sh, o["range"]).merge(True)
        elif k == "text":
            c, r = parse_ref(o["cell"].split(":")[0])
            cell = sh.getCellByPosition(c - 1, r - 1)
            t = o["text"]
            if re.fullmatch(r"-?\d+", t.strip() or "x"):
                cell.setValue(float(t))
            else:
                cell.setString(t)
        elif k == "numFmt":
            key = self.fmt_key(o["format"])
            for addr in o["cells"]:
                self.area(sh, addr).NumberFormat = key
        elif k == "border":
            self.border(sh, o)
        elif k == "hairToThin":
            c1, r1, c2, r2 = parse_area(o["range"])
            self.hair_to_thin_rows(sh, r1, r2, c1, c2, True)
        elif k == "font":
            rg = self.area(sh, o["range"])
            if o.get("bold") is not None: rg.CharWeight = 150.0 if o["bold"] else 100.0
            if o.get("italic") is not None:
                rg.CharPosture = uno.Enum("com.sun.star.awt.FontSlant", "ITALIC" if o["italic"] else "NONE")
            if o.get("size") is not None: rg.CharHeight = float(o["size"])
            if o.get("colorRgb") is not None:
                v = int(o["colorRgb"])     # Excel/VBA RGB() = B<<16 | G<<8 | R
                rg.CharColor = ((v & 0xFF) << 16) | (v & 0xFF00) | ((v >> 16) & 0xFF)
        elif k == "align":
            rg = self.area(sh, o["range"])
            if o.get("wrap") is not None: rg.IsTextWrapped = bool(o["wrap"])
            if o.get("shrink") is not None: rg.ShrinkToFit = bool(o["shrink"])
            if o.get("horizontal"):
                rg.HoriJustify = uno.Enum("com.sun.star.table.CellHoriJustify",
                                          {"center": "CENTER", "left": "LEFT", "right": "RIGHT"}.get(o["horizontal"], "STANDARD"))
            if o.get("vertical"):
                rg.VertJustify = {"top": 1, "center": 2, "bottom": 3}.get(o["vertical"], 0)
        elif k == "clearComments":
            an = sh.Annotations
            for i in range(an.Count - 1, -1, -1):
                an.removeByIndex(i)
        elif k == "displayZeros":
            self.page_style(sh).PrintZeroValues = bool(o.get("show", False))
        elif k == "pageSetup":
            self.page_setup(sh, o)
        elif k == "hostAutoFitCols":
            if os.environ.get("INAN_LO_AF") == "lo":
                self.colspec(sh, o["cols"]).OptimalWidth = True
            else:
                self.excel_autofit(sh, o["cols"])
            self.fit_merged_one_col(sh, o["cols"])
        elif k == "hostAutoFitRows":
            for part in o["rows"].split(","):
                a, b = (part.split(":") + [part])[:2]
                self.rows(sh, int(a), int(b)).OptimalHeight = True
        elif k == "colMinWidth":
            c = sh.Columns.getByIndex(o["col"] - 1)
            mn = o["min"] * self.rt(o["sheet"])
            if c.Width < mn: c.Width = int(round(mn))
        elif k == "sheetVisible":
            sh.IsVisible = True
        elif k == "screenUpdating":
            pass
        elif k == "resetPageBreaks":
            sh.removeAllManualPageBreaks()
        elif k == "calculate":
            self.doc.calculateAll()
        elif k == "hostFixHash":
            self.fix_hash(sh, o["sheet"])
        elif k == "hostProc":
            self.proc(sh, o)
        elif k == "copySheet":
            names = list(self.doc.Sheets.ElementNames)
            self.doc.Sheets.copyByName(o["sheet"], o["newName"], names.index(o["sheet"]) + 1)
        elif k == "deleteSheet":
            self.doc.Sheets.removeByName(o["sheet"])
        elif k == "unhideAllRows":
            sh.Rows.IsVisible = True
        else:
            raise NotImplementedError(k)

    # ---------------- định dạng số ----------------
    def fmt_key(self, code):
        """Mã định dạng kiểu Excel (en-US) → khóa định dạng tương ứng theo tiếng Việt (1.234,5) như Excel trên máy VN."""
        if code in self.fmt_cache:
            return self.fmt_cache[code]
        nf = self.doc.NumberFormats
        vi = self.en_to_vi(code)
        k = nf.queryKey(vi, self.vi, False)
        if k == -1:
            try:
                k = nf.addNew(vi, self.vi)
            except Exception:
                k = nf.queryKey(code, self.en, False)
                if k == -1:
                    k = nf.addNew(code, self.en)
        self.fmt_cache[code] = k
        return k

    @staticmethod
    def en_to_vi(code):
        """Mã định dạng en-US → tiếng Việt: đổi ',' ↔ '.' ngoài "chuỗi", [..] và ký tự thoát \\x (Excel VN hiển thị như vậy)."""
        if code.lower() == "general":
            return "General"
        out = []; i = 0; n = len(code)
        while i < n:
            ch = code[i]
            if ch == '"':
                j = code.find('"', i + 1); j = n - 1 if j < 0 else j
                out.append(code[i:j + 1]); i = j + 1; continue
            if ch == "[":
                j = code.find("]", i + 1); j = n - 1 if j < 0 else j
                out.append(code[i:j + 1]); i = j + 1; continue
            if ch in "\\_*" and i + 1 < n:
                out.append(code[i:i + 2]); i += 2; continue
            out.append("." if ch == "," else "," if ch == "." else ch)
            i += 1
        return "".join(out)

    _frac = re.compile(r"^(.*?)(,)([0#]+)(.*)$")

    def excel_decimals(self, sh, cells):
        """Excel in '#,##0.##0' = số lẻ thật + số '0' bắt buộc (1 → 1,0; 1,7 → 1,70); LO in đủ → đặt định dạng số lẻ cố định từng ô.
        cells: [(cell, value)]. Định dạng ở đây là mã theo tiếng Việt (dấu ',' thập phân)."""
        nf = self.doc.NumberFormats
        info = {}
        groups = {}
        for cell, v in cells:
            key = cell.NumberFormat
            if key not in info:
                fs = nf.getByKey(key).FormatString
                secs = fs.split(";")
                m = self._frac.match(secs[0])
                if not m or "#" not in m.group(3) or "0" not in m.group(3) or m.group(3).index("0") < m.group(3).rindex("#"):
                    info[key] = None
                else:
                    fr = m.group(3)
                    info[key] = (fs, len(fr), fr.count("0"), nf.getByKey(key).Locale)
            it = info[key]
            if it is None:
                continue
            fs, n, z, loc = it
            r = round(abs(v), n)
            s = ("%." + str(n) + "f") % r
            d = len(s.split(".")[1].rstrip("0"))
            shown = min(n, d + z)
            if shown == n:
                continue
            groups.setdefault((key, shown), []).append(cell)
        for (key, shown), cl in groups.items():
            fs, n, z, loc = info[key]
            new = ";".join(re.sub(r",[0#]+", ("," + "0" * shown) if shown else "", sec, count=1) for sec in fs.split(";"))
            k2 = nf.queryKey(new, loc, False)
            if k2 == -1:
                k2 = nf.addNew(new, loc)
            for c in cl:
                c.NumberFormat = k2

    def value_cells(self, sh, rng, visible_only=True):
        """Ô số trong vùng (bỏ dòng / cột ẩn nếu cần) → [(cell, value, row, col)] (1-based)."""
        ra = rng.RangeAddress
        data = rng.getDataArray()
        rows_vis = cols_vis = None
        if visible_only:
            rows_vis = [sh.Rows.getByIndex(r).IsVisible for r in range(ra.StartRow, ra.EndRow + 1)]
            cols_vis = [sh.Columns.getByIndex(c).IsVisible for c in range(ra.StartColumn, ra.EndColumn + 1)]
        out = []
        for i, row in enumerate(data):
            if rows_vis is not None and not rows_vis[i]:
                continue
            for j, v in enumerate(row):
                if isinstance(v, float) and (cols_vis is None or cols_vis[j]):
                    out.append((sh.getCellByPosition(ra.StartColumn + j, ra.StartRow + i), v, ra.StartRow + i + 1, ra.StartColumn + j + 1))
        return out

    def print_ranges(self, sh):
        pa = sh.getPrintAreas()
        if pa:
            return [sh.getCellRangeByPosition(a.StartColumn, a.StartRow, a.EndColumn, a.EndRow) for a in pa]
        cur = sh.createCursor(); cur.gotoEndOfUsedArea(False); ra = cur.getRangeAddress()
        return [sh.getCellRangeByPosition(0, 0, ra.EndColumn, ra.EndRow)]

    # ---------------- viền ----------------
    def line(self, weight, color=0):
        w = {"hair": 2, "thin": 26, "medium": 53, "thick": 79}.get(weight, 26)
        b = BorderLine2(); b.Color = color; b.InnerLineWidth = 0; b.OuterLineWidth = w; b.LineDistance = 0
        b.LineStyle = 0; b.LineWidth = w
        return b

    def no_line(self):
        b = BorderLine2(); b.OuterLineWidth = 0; b.InnerLineWidth = 0; b.LineWidth = 0; b.LineStyle = 0
        return b

    def border(self, sh, o):
        rg = self.area(sh, o["range"])
        tb = rg.TableBorder2
        edge = o["edge"]
        attr = {"top": "TopLine", "bottom": "BottomLine", "left": "LeftLine", "right": "RightLine",
                "insideH": "HorizontalLine", "insideV": "VerticalLine"}[edge]
        old = getattr(tb, attr)
        if o.get("style") == "none":
            ln = self.no_line()
        else:
            ln = self.line(o.get("weight", "thin"), old.Color if o.get("keepColor") else 0)
        for a in ("TopLine", "BottomLine", "LeftLine", "RightLine", "HorizontalLine", "VerticalLine", "Distance"):
            setattr(tb, "Is" + a + "Valid", a == attr)
        setattr(tb, attr, ln)
        rg.TableBorder2 = tb

    def is_hair(self, b):
        return 0 < b.LineWidth <= 5 or (b.LineWidth > 0 and b.LineStyle in (1, 2))  # 1 DOTTED, 2 DASHED

    def hair_to_thin_rows(self, sh, r1, r2, c1, c2, skip_hidden):
        for r in range(r1, r2 + 1):
            if skip_hidden and not sh.Rows.getByIndex(r - 1).IsVisible:
                continue
            for c in range(c1, c2 + 1):
                cell = sh.getCellByPosition(c - 1, r - 1)
                b = cell.BottomBorder2
                if self.is_hair(b):
                    cell.BottomBorder2 = self.line("thin", b.Color)

    def set_bottom_if_none(self, sh, r, c1, c2):
        for c in range(c1, c2 + 1):
            cell = sh.getCellByPosition(c - 1, r - 1)
            if cell.BottomBorder2.LineWidth == 0:
                cell.BottomBorder2 = self.line("thin", 0)

    # ---------------- thiết lập trang ----------------
    def page_style(self, sh):
        """Kiểu trang RIÊNG của sheet (LO dùng chung kiểu trang giữa các sheet; Excel mỗi sheet 1 bộ)."""
        name = sh.PageStyle
        fam = self.doc.StyleFamilies.getByName("PageStyles")
        shared = sum(1 for s in self.doc.Sheets if s.PageStyle == name) > 1
        if shared or not name.startswith("inan_"):
            old = fam.getByName(name)
            new_name = "inan_" + str(abs(hash(sh.Name)) % 10 ** 8) + "_" + str(len(fam.ElementNames))
            st = self.doc.createInstance("com.sun.star.style.PageStyle")
            fam.insertByName(new_name, st)
            st = fam.getByName(new_name)
            for p in old.PropertySetInfo.Properties:
                if p.Attributes & 16:      # READONLY
                    continue
                try:
                    st.setPropertyValue(p.Name, old.getPropertyValue(p.Name))
                except Exception:
                    pass
            # Chép lần lượt thì ScaleToPagesX/Y = 0 (chép sau) đặt lại PageScale về 100 → sheet «in nguyên» co 51 %
            # thành 100 % (THC 36.01: 82 trang thay vì 23). Đặt lại nhóm tỉ lệ đúng thứ tự.
            try:
                if old.ScaleToPages:
                    st.ScaleToPages = old.ScaleToPages
                elif old.ScaleToPagesX or old.ScaleToPagesY:
                    st.ScaleToPagesX = old.ScaleToPagesX; st.ScaleToPagesY = old.ScaleToPagesY
                else:
                    st.PageScale = old.PageScale
            except Exception as e:
                self.warn.append("PageStyle [%s] tỉ lệ: %s" % (sh.Name, e))
            sh.PageStyle = new_name
            name = new_name
        return fam.getByName(name)

    def page_setup(self, sh, o):
        ps = self.page_style(sh)

        def setp(n, v):
            try:
                ps.setPropertyValue(n, v)
            except Exception as e:
                self.warn.append("PageSetup [%s] .%s: %s" % (o["sheet"], n, e))

        land = None
        if o.get("orientation"):
            land = o["orientation"] == "landscape"
        elif o.get("paper"):
            land = ps.IsLandscape
        if o.get("paper") or land is not None:
            paper = o.get("paper")
            w, h = (29700, 42000) if paper == "A3" else (21000, 29700) if paper == "A4" else sorted((ps.Width, ps.Height))
            setp("IsLandscape", bool(land))
            sz = uno.createUnoStruct("com.sun.star.awt.Size")
            sz.Width, sz.Height = (h, w) if land else (w, h)
            setp("Size", sz)
        if o.get("zoomPercent") is not None:
            setp("ScaleToPagesX", 0); setp("ScaleToPagesY", 0); setp("ScaleToPages", 0)
            setp("PageScale", int(o["zoomPercent"]))
        if o.get("zoom") is False or o.get("fitToWide") is not None or o.get("fitToTall") is not None:
            setp("ScaleToPages", 0)
            setp("ScaleToPagesX", int(o.get("fitToWide") or 0))
            setp("ScaleToPagesY", int(o.get("fitToTall") or 0))
        m = o.get("marginsCm")
        if m and len(m) >= 4:
            setp("LeftMargin", int(round(m[0] * 1000))); setp("RightMargin", int(round(m[1] * 1000)))
            setp("TopMargin", int(round(m[2] * 1000))); setp("BottomMargin", int(round(m[3] * 1000)))
            setp("CenterVertically", False); setp("PrintGrid", False); setp("PrintHeaders", False)
            setp("PrintAnnotations", False); setp("PrintDownFirst", True); setp("FirstPageNumber", 0)
        if o.get("centerH") is not None:
            setp("CenterHorizontally", bool(o["centerH"]))
        if o.get("blackWhite"):
            self.bw[o["sheet"]] = True
        if o.get("clearHeaderFooter"):
            setp("HeaderIsOn", False); setp("FooterIsOn", False)
        if o.get("printArea") is not None:
            areas = []
            for part in o["printArea"].split(","):
                c1, r1, c2, r2 = parse_area(part)
                a = CellRangeAddress(); a.Sheet = self.sheet_index(o["sheet"])
                a.StartColumn = (c1 or 1) - 1; a.StartRow = (r1 or 1) - 1
                a.EndColumn = (c2 or MAXC + 1) - 1; a.EndRow = (r2 or MAXR + 1) - 1
                areas.append(a)
            sh.setPrintAreas(tuple(areas))
        if o.get("titleRows") is not None:
            t = o["titleRows"].replace("$", "")
            if t:
                a1, b1 = (t.split(":") + [t])[:2]
                a = CellRangeAddress(); a.Sheet = self.sheet_index(o["sheet"])
                a.StartColumn = 0; a.EndColumn = 0; a.StartRow = int(a1) - 1; a.EndRow = int(b1) - 1
                sh.setTitleRows(a); sh.setPrintTitleRows(True)
            else:
                sh.setPrintTitleRows(False)

    def sheet_index(self, name):
        return list(self.doc.Sheets.ElementNames).index(name)

    # ---------------- đo chữ (ô ###) ----------------
    def font(self, name, pt, bold):
        k = (name, pt, bold)
        f = self.font_cache.get(k)
        if f is None:
            if self.dev is None:
                tk = self.smgr.createInstanceWithContext("com.sun.star.awt.Toolkit", self.ctx)
                self.dev = tk.createScreenCompatibleDevice(400, 400)
                self.ppm = self.dev.getInfo().PixelPerMeterX or 3780.0
            fd = FontDescriptor(); fd.Name = name; fd.Height = int(round(pt * self.ppm * 0.0254 / 72.0 * 10))
            fd.Weight = 150.0 if bold else 100.0
            f = self.font_cache[k] = self.dev.getFont(fd)
        return f

    def text_hmm(self, cell, text):
        f = self.font(cell.CharFontName, cell.CharHeight, cell.CharWeight > 100)
        px = f.getStringWidth(text) / 10.0
        return px / self.ppm * 100000.0

    def avail_hmm(self, sh, cell):
        cur = sh.createCursorByRange(cell); cur.collapseToMergedArea()
        ra = cur.RangeAddress
        w = 0
        for c in range(ra.StartColumn, ra.EndColumn + 1):
            col = sh.Columns.getByIndex(c)
            if col.IsVisible:
                w += col.Width
        return w - 2 * 35 - (cell.ParaLeftMargin + cell.ParaRightMargin) * 0, ra

    def wrap_need(self, cell, text, avail):
        """Độ rộng dòng dài nhất khi ngắt chữ (tham lam theo từ) vào bề rộng avail – như Excel hiện ô xuống dòng."""
        need = 0.0
        for para in text.replace(chr(13), "").split(chr(10)):
            line = ""
            for wd in para.split():
                t = wd if not line else line + " " + wd
                if line and self.text_hmm(cell, t) > avail:
                    need = max(need, self.text_hmm(cell, line)); line = wd
                else:
                    line = t
            if line:
                need = max(need, self.text_hmm(cell, line))
        return need

    def excel_autofit(self, sh, spec):
        """AutoFit cột như Excel. Ô thường: OptimalWidth của LO (khớp Excel). Ô xuống dòng: LO bỏ qua, còn Excel đo
        theo cách ô đang ngắt dòng Ở ĐỘ RỘNG CỘT LÚC ĐÓ – vừa một dòng thì lấy cả dòng («Định mức»: 12.5 → 10.83),
        không vừa thì ngắt theo từ rồi lấy dòng dài nhất (9 → 5.5). Đã thử trên Excel 04/12/2026."""
        p = spec.split(":")
        a = p[0].strip().replace("$", ""); b = p[-1].strip().replace("$", "")
        c1 = int(a) if a.isdigit() else col_num(a); c2 = int(b) if b.isdigit() else col_num(b)
        cur = sh.createCursor(); cur.gotoEndOfUsedArea(False)
        last = cur.getRangeAddress().EndRow
        pad = float(os.environ.get("INAN_LO_AFPAD") or 300)
        for c in range(c1 - 1, c2):
            col = sh.Columns.getByIndex(c)
            if not col.IsVisible:
                continue
            avail = col.Width - pad
            q = sh.getCellRangeByPosition(c, 0, c, last).queryContentCells(1 | 2 | 4 | 16)
            plain, wrap = False, 0.0
            widest = [0.0, "", 0]
            nums = []
            en = q.Cells.createEnumeration()
            while en.hasMoreElements():
                cell = en.nextElement()
                if not sh.Rows.getByIndex(cell.CellAddress.Row).IsVisible:
                    continue
                if cell.IsMerged:   # Excel đo ô gộp dọc (trong 1 cột, vd L4:L5 «Hệ số / phụ»), bỏ ô gộp ngang
                    mc = sh.createCursorByRange(cell); mc.collapseToMergedArea()
                    if mc.RangeAddress.StartColumn != mc.RangeAddress.EndColumn:
                        continue
                t = cell.String
                if not t.strip():
                    continue
                isnum = cell.Type == VALUE or (cell.Type == FORMULA and cell.FormulaResultType2 == 1)
                if isnum:
                    nums.append((cell, cell.Value))
                if cell.IsTextWrapped and not isnum:
                    wrap = max(wrap, self.wrap_need(cell, t, avail))
                else:
                    plain = True
                    if os.environ.get("INAN_LO_DEBUG"):
                        tw = self.text_hmm(cell, t)
                        if tw > widest[0]: widest[:] = [tw, t, cell.NumberFormat]
            w0 = col.Width
            if nums:
                self.excel_decimals(sh, nums)   # Excel in '#,##0.#####0' theo số lẻ thật → đo đúng chữ in ra
            if plain:
                col.OptimalWidth = True
                if wrap and wrap + pad > col.Width:
                    col.Width = int(round(wrap + pad))
            elif wrap:
                col.Width = int(round(wrap + pad))
            if os.environ.get("INAN_LO_DEBUG"):
                rt = self.rt(sh.Name)
                self.warn.append("AF [%s] %s w0=%.2f wrap=%.2f plain=%s -> %.2f  max %r=%.2f fmt=%s" % (sh.Name, col_letter(c + 1), w0 / rt, (wrap + pad) / rt if wrap else 0, plain, col.Width / rt, widest[1], (widest[0] + pad) / rt, self.doc.NumberFormats.getByKey(widest[2]).FormatString if widest[1] else ""))

    def fit_merged_one_col(self, sh, spec):
        """Excel AutoFit tính cả ô gộp dọc trong 1 cột (tiêu đề D4:D5), LO bỏ qua → nới thêm."""
        p = spec.split(":")
        a = p[0].strip().replace("$", ""); b = p[-1].strip().replace("$", "")
        c1 = int(a) if a.isdigit() else col_num(a); c2 = int(b) if b.isdigit() else col_num(b)
        cur = sh.createCursor(); cur.gotoEndOfUsedArea(False)
        last = cur.getRangeAddress().EndRow
        for c in range(c1 - 1, c2):
            col = sh.Columns.getByIndex(c)
            if not col.IsVisible:
                continue
            need = 0
            for r in range(0, last + 1):
                cell = sh.getCellByPosition(c, r)
                if not cell.IsMerged:
                    continue
                t = cell.String
                if not t or not sh.Rows.getByIndex(r).IsVisible:
                    continue
                mc = sh.createCursorByRange(cell); mc.collapseToMergedArea()
                ra = mc.RangeAddress
                if ra.StartColumn != c or ra.EndColumn != c:
                    continue
                tw = max(self.text_hmm(cell, ln) for ln in t.split(chr(10)))
                need = max(need, tw + 2 * 35 + 30)
            if need > col.Width:
                col.Width = int(round(need))

    def is_hash(self, sh, cell):
        if cell.ShrinkToFit:
            return False
        t = cell.String
        if not t:
            return False
        w, _ = self.avail_hmm(sh, cell)
        return self.text_hmm(cell, t) * float(os.environ.get("INAN_LO_HASHK1") or 1.0) > w

    def fix_hash(self, sh, name):
        rngs = self.print_ranges(sh)
        cells = []
        for rg in rngs:
            cells += self.value_cells(sh, rg)
        self.excel_decimals(sh, [(c, v) for c, v, _, _ in cells])
        rt = self.rt(name)
        for cell, v, r, c in cells:
            if not self.is_hash(sh, cell):
                continue
            _, ra = self.avail_hmm(sh, cell)
            col = sh.Columns.getByIndex(ra.EndColumn)
            w0 = col.Width
            wmax = max(w0 * HASH_MAX_GROW, w0 + 3 * rt)
            n = 0
            while self.is_hash(sh, cell) and n < 60 and col.Width + rt <= wmax:
                col.Width = int(col.Width + rt); n += 1
            addr = col_letter(c) + str(r)
            if col.Width > w0:
                self.hash_log(name, "cot %s noi %s -> %s (o %s)" % (col_letter(ra.EndColumn + 1), vn_num(w0 / rt, 1), vn_num(col.Width / rt, 1), addr))
            if self.is_hash(sh, cell):
                mg = sh.getCellRangeByPosition(ra.StartColumn, ra.StartRow, ra.EndColumn, ra.EndRow)
                mg.IsTextWrapped = False; mg.ShrinkToFit = True
                self.hash_log(name, "o %s thu chu cho vua (so qua dai: %s)" % (addr, vn_num(v) if isinstance(v, (int, float)) else repr(v)))
        # bước 2: cột thu 12 % mà ra ### → nới thêm từng 1
        bycol = {}
        for cell, v, r, c in cells:
            if not cell.IsMerged and not cell.ShrinkToFit:
                bycol.setdefault(c, []).append(cell)
        for c, cl in bycol.items():
            col = sh.Columns.getByIndex(c - 1)
            texts = [(cell, cell.String) for cell in cl]
            texts = [(cell, t, self.text_hmm(cell, t)) for cell, t in texts if t]
            if not texts:
                continue
            need = max(tw for _, _, tw in texts) * float(os.environ.get("INAN_LO_HASHK") or 1.06) + 2 * 35
            for k in range(31):
                w = col.Width
                if w <= 0 or need <= w * 0.88 or w >= 250 * rt:
                    break
                col.Width = int(w + rt)

    def hash_log(self, sheet, s):
        if self.hash_len > 20000:
            return
        line = "###|" + os.path.basename(self.plan["source"]) + " | " + sheet + " | " + s
        self.hash_len += len(line) - 3
        self.warn.append(line)

    # ---------------- thủ tục 7.1 cần đo ----------------
    def proc(self, sh, o):
        a = o.get("args") or []
        n = o["name"]
        rt = self.rt(o["sheet"])
        if n == "EnsureMinWidth":
            c = self.colspec(sh, a[0])
            if c.getByIndex(0).Width < float(a[1]) * rt:
                c.Width = int(round(float(a[1]) * rt))
        elif n == "CTCapDanhMuc":
            c = sh.Columns.getByIndex(5)
            if c.Width > 60 * rt:
                c.Width = int(round(40 * rt))
        elif n == "CTWrapDanhMuc":
            self.ct_wrap(sh, a, rt)
        elif n == "GiaThangWrapGhiChu":
            hr, gc, last = int(a[0]), int(a[1]), int(a[2])
            sh.Columns.getByIndex(gc - 1).Width = int(round(38.0 * rt))
            if last > hr:
                rg = sh.getCellRangeByPosition(gc - 1, hr, gc - 1, last - 1)
                rg.IsTextWrapped = True; rg.VertJustify = 2
                for r in range(hr + 1, last + 1):
                    row = sh.Rows.getByIndex(r - 1)
                    if row.IsVisible:
                        row.OptimalHeight = True
        elif n == "EnsureBottomBorders":
            self.ensure_bottom(sh, len(a) > 0 and a[0] == "2")
        elif n == "EnsureBottomBordersList":
            self.ensure_bottom_list(sh, a)
        elif n in ("HideAllComments",):
            for an in sh.Annotations:
                an.IsVisible = False
        elif n == "ResetAllPageBreaks":
            sh.removeAllManualPageBreaks()
        elif n == "Calculate":
            self.doc.calculateAll()
        elif n == "HideFullyBlankRows":
            r1, r2, c1, c2 = (int(x) for x in a[:4])
            for r in range(r1, r2 + 1):
                if all(not sh.getCellByPosition(c - 1, r - 1).String.strip(" ") for c in range(c1, c2 + 1)):
                    sh.Rows.getByIndex(r - 1).IsVisible = False
        elif n == "FixIntDecimalsWs":
            self.fix_int_decimals(sh)
        elif n == "AutoFitVisibleRows":
            c1, r1, c2, r2 = parse_area(a[0])
            for r in range((r1 or 1), (r2 or r1) + 1):
                row = sh.Rows.getByIndex(r - 1)
                if row.IsVisible:
                    row.OptimalHeight = True
        elif n == "DumpPS":
            ps = self.page_style(sh)
            self.warn.append("PS [%s] Scale=%s X=%s Y=%s Land=%s Size=%sx%s PA=%s" % (
                o["sheet"], ps.PageScale, ps.ScaleToPagesX, ps.ScaleToPagesY, ps.IsLandscape, ps.Width, ps.Height,
                [(x.StartColumn, x.StartRow, x.EndColumn, x.EndRow) for x in sh.getPrintAreas()]))
        else:
            raise NotImplementedError("HostProc " + n)

    def ct_wrap(self, sh, items, rt):
        w = sh.Columns.getByIndex(5).Width / rt
        if w <= 0:
            return
        wrap_rows = []
        for it in items:
            p = it.split(":")
            r, ln, wrap = int(p[0]), int(p[1]), p[2] == "1"
            cell = sh.getCellByPosition(5, r - 1)
            if ln < 0:
                ln = len(cell.String)
                if ln == 0:
                    continue
            if not wrap and ln > w:
                cell.IsTextWrapped = True; wrap = True
            if wrap:
                wrap_rows.append(r)
        if not wrap_rows:
            return
        h_old = {r: sh.Rows.getByIndex(r - 1).Height for r in wrap_rows}
        for r in wrap_rows:
            sh.Rows.getByIndex(r - 1).OptimalHeight = True
        for r in wrap_rows:
            row = sh.Rows.getByIndex(r - 1)
            hn, h0 = row.Height, h_old[r]
            t = min(hn * 1.1, 409 * HMM_PER_PT) if hn > h0 * 1.15 else (hn if hn > h0 else h0)
            row.Height = int(round(t))

    def ensure_bottom(self, sh, last_visible):
        pa = sh.getPrintAreas()
        if not pa:
            return
        a = pa[0]
        r1, r2, c1, c2 = a.StartRow + 1, a.EndRow + 1, a.StartColumn + 1, a.EndColumn + 1
        self.hair_to_thin_rows(sh, r1, r2, c1, c2, True)
        last = r2
        if last_visible:
            while last > r1 and not sh.Rows.getByIndex(last - 1).IsVisible:
                last -= 1
        self.set_bottom_if_none(sh, last, c1, c2)

    def ensure_bottom_list(self, sh, a):
        r1, r2, c1, c2 = (int(x) for x in a[1].split(":"))
        hid = {}

        def hidden(r):
            if r not in hid:
                hid[r] = not sh.Rows.getByIndex(r - 1).IsVisible
            return hid[r]
        for it in a[2:]:
            r, x1, x2 = (int(x) for x in it.split(":"))
            if hidden(r):
                continue
            for c in range(x1, x2 + 1):
                cell = sh.getCellByPosition(c - 1, r - 1)
                cell.BottomBorder2 = self.line("thin", cell.BottomBorder2.Color)
        last = r2
        if a[0] == "2":
            while last > r1 and hidden(last):
                last -= 1
        self.set_bottom_if_none(sh, last, c1, c2)

    def fix_int_decimals(self, sh):
        nf = self.doc.NumberFormats
        cache = {}
        for rg in self.print_ranges(sh):
            for cell, v, r, c in self.value_cells(sh, rg, visible_only=False):
                if abs(v) >= 1e15:
                    continue
                key = cell.NumberFormat
                if key not in cache:
                    fs = nf.getByKey(key).FormatString
                    m = re.search(r",(#+)", fs)
                    if not m or "0" in fs.split(";")[0].split(",")[-1]:
                        cache[key] = None
                    else:
                        new = re.sub(r",#+", "", fs)
                        k2 = nf.queryKey(new, nf.getByKey(key).Locale, False)
                        if k2 == -1:
                            k2 = nf.addNew(new, nf.getByKey(key).Locale)
                        cache[key] = (len(m.group(1)), k2)
                it = cache[key]
                if it and abs(round(v, it[0]) - round(v)) < 1e-9:
                    cell.NumberFormat = it[1]

    # ---------------- xuất PDF ----------------
    def grow_clipped_rows(self, sh, name):
        """Chặn mất chữ: dòng giữ chiều cao gốc (L2) mà chữ xuống dòng không đủ chỗ → nới cao (chỉ nới, không thu).
        Ngưỡng 2 mm để dòng 1 dòng chữ (LO đo cao hơn Excel chút) không bị đổi."""
        n_grow = 0
        for a in sh.getPrintAreas() or ():
            r1, r2 = a.StartRow, a.EndRow
            rows = sh.getCellRangeByPosition(0, r1, 0, r2).Rows
            old = [(rows.getByIndex(i).IsVisible, rows.getByIndex(i).Height) for i in range(r2 - r1 + 1)]
            rows.OptimalHeight = True
            for i, (vis, h0) in enumerate(old):
                row = rows.getByIndex(i)
                h1 = row.Height
                if vis and h1 > h0 + 200:
                    n_grow += 1
                else:
                    row.Height = h0
                if row.IsVisible != vis:
                    row.IsVisible = vis
        if n_grow and os.environ.get("INAN_LO_DEBUG"):
            self.warn.append("GROW [%s] %d dong" % (name, n_grow))

    def grow_known_cells(self, sh, name):
        """INAN-F24: giãn dòng của các ô mà lần in trước soát PDF thấy bị cắt chữ (plan.growCells: key, w, h, need – điểm trên trang)."""
        todo = self.plan.get("growCells") or []
        if not todo:
            return
        done = []
        for a in sh.getPrintAreas() or ():
            data = sh.getCellRangeByPosition(a.StartColumn, a.StartRow, a.EndColumn, a.EndRow).getDataArray()
            for i, row in enumerate(data):
                for j, v in enumerate(row):
                    if not isinstance(v, str) or not v:
                        continue
                    key = "".join(unicodedata.normalize("NFC", v).replace("\xad", "").split())
                    hits = [g for g in todo if g["key"] == key or (len(g["key"]) >= 8 and g["key"] in key)]
                    if not hits:
                        continue
                    r = a.StartRow + i
                    cell = sh.getCellByPosition(a.StartColumn + j, r)
                    cur = sh.createCursorByRange(cell); cur.collapseToMergedArea()
                    box = cur.RangeAddress
                    rows = [sh.Rows.getByIndex(k) for k in range(box.StartRow, box.EndRow + 1)]
                    rows = [x for x in rows if x.IsVisible]
                    w = sum(sh.Columns.getByIndex(k).Width for k in range(box.StartColumn, box.EndColumn + 1) if sh.Columns.getByIndex(k).IsVisible)
                    if not rows or not w:
                        continue
                    h = sum(x.Height for x in rows)
                    for g in hits:
                        s = (g["w"] + 0.96) / w if cell.IsTextWrapped else (g["h"] + 0.96) / h   # điểm trên trang / 1 đơn vị (1/100 mm)
                        if abs(g["h"] + 0.96 - s * h) > 3:
                            continue        # chữ giống nhưng khung khác → ô khác
                        them = int((g["need"] + 0.96) / s - h + 20)
                        if them > 0:
                            rows[-1].Height = rows[-1].Height + them
                            h += them
                            done.append(r + 1)
        if done:
            self.warn.append("Chống mất chữ [%s]: giãn dòng %s" % (name, ", ".join(str(x) for x in sorted(set(done)))))

    @staticmethod
    def zero_section(fmt):
        """Đoạn định dạng thứ 3 (cho số 0) của mã định dạng, None nếu không có. Bỏ qua ';' trong "..." và sau \\."""
        secs, cur, q, esc = [], "", False, False
        for ch in fmt:
            if esc:
                cur += ch; esc = False
            elif ch == "\\":
                cur += ch; esc = True
            elif ch == '"':
                cur += ch; q = not q
            elif ch == ";" and not q:
                secs.append(cur); cur = ""
            else:
                cur += ch
        secs.append(cur)
        return secs[2] if len(secs) >= 3 else None

    def excel_hide_zeros(self, d2, sh, cells):
        """Excel tắt DisplayZeros: ô = 0 vẫn in đoạn định dạng số 0 nếu có (kế toán «-»); ô 0 khác để trống.
        LO PrintZeroValues = False ẩn hết → bản chép: xóa ô 0 không có đoạn số 0, rồi bật in số 0."""
        ps = d2.StyleFamilies.getByName("PageStyles").getByName(sh.PageStyle)
        nf = d2.NumberFormats
        cache, kept = {}, 0
        for c, v in cells:
            if v != 0.0:
                continue
            k = c.NumberFormat
            if k not in cache:
                try:
                    z = self.zero_section(nf.getByKey(k).FormatString)
                except Exception:
                    z = None
                cache[k] = z is not None and re.sub(r'_.|\*.|[\s"]', "", z) != ""
            if cache[k]:
                kept += 1
            else:
                c.setString("")
        ps.PrintZeroValues = True
        if os.environ.get("INAN_LO_DEBUG"):
            self.warn.append("ZERO [%s] giu %d o so 0 co dinh dang rieng" % (sh.Name, kept))

    def sheet_pages(self, d2, sh):
        """(số trang theo chiều dọc, số trang ngang, số dòng hiện ở trang cuối, dòng bắt đầu trang cuối) của vùng in.
        Phải đếm trang (getRendererCount) trước thì getRowPageBreaks mới tính lại."""
        d2.getRendererCount(sh, (pv("IsPrinter", False),))
        pas = sh.getPrintAreas()
        if not pas:
            return None
        r1 = min(a.StartRow for a in pas); r2 = max(a.EndRow for a in pas)
        allb = sh.getRowPageBreaks()
        if os.environ.get("INAN_LO_ORPHAN") == "2":
            self.warn.append("BREAKS [%s] %s | IsStartOfNewPage %s" % (sh.Name, [(x.Position, x.ManualBreak) for x in allb][:20], [r for r in range(r1, min(r2 + 1, r1 + 400)) if sh.Rows.getByIndex(r).IsStartOfNewPage][:20]))
        rb = sorted(set(b.Position for b in allb if r1 < b.Position <= r2))
        cb = [b.Position for b in sh.getColumnPageBreaks() if pas[0].StartColumn < b.Position <= pas[0].EndColumn]
        last = rb[-1] if rb else r1
        rows = sh.Rows
        n = sum(1 for r in range(last, r2 + 1) if rows.getByIndex(r).IsVisible and rows.getByIndex(r).Height > 0)
        self._pg = (r1, r2, rb, pas[0].StartColumn, pas[0].EndColumn)
        return len(rb) + 1, len(cb) + 1, n, last

    @staticmethod
    def set_scale(st, sp, sx, sy, ps):
        """Đặt tỉ lệ in đúng thứ tự (L6: đặt ScaleToPagesX/Y = 0 sau PageScale làm LO về 100 %)."""
        if sp:
            st.ScaleToPages = sp
        elif sx or sy:
            st.ScaleToPagesX = sx; st.ScaleToPagesY = sy
        else:
            st.ScaleToPages = 0; st.ScaleToPagesX = 0; st.ScaleToPagesY = 0; st.PageScale = ps

    def rendered_pages(self, d2, sh):
        return d2.getRendererCount(sh, (pv("IsPrinter", False),))

    def orphan_pull(self, d2, sh, name, P, n, last, pg):
        """Luật trang lẻ (người dùng 04/12): trang cuối < ORPHAN_MIN dòng (không co được) → ngắt trang sớm
        cho trang cuối đủ ORPHAN_MIN dòng. Không ngắt giữa ô gộp dọc, không đụng dòng tiêu đề lặp."""
        r1, r2, rb, c1, c2 = pg
        prev = rb[-2] if len(rb) >= 2 else r1
        rows = sh.Rows
        vis = lambda r: rows.getByIndex(r).IsVisible and rows.getByIndex(r).Height > 0
        b, k = last, 0
        while k < ORPHAN_MIN - n and b > prev + 1:
            b -= 1
            if vis(b):
                k += 1
        moved = True
        while moved and b > prev + 1:
            moved = False
            for c in range(c1, c2 + 1):
                cur = sh.createCursorByRange(sh.getCellByPosition(c, b)); cur.collapseToMergedArea()
                if cur.RangeAddress.StartRow < b:
                    b = cur.RangeAddress.StartRow; moved = True
                    break
        try:
            tr = sh.getTitleRows() if sh.PrintTitleRows else None
        except Exception:
            tr = None
        if b <= prev + 1 or (tr is not None and b <= tr.EndRow) or b >= last:
            self.warn.append("TRANG LE [%s] trang cuoi %d dong, khong ngat som duoc" % (name, n))
            return
        rows.getByIndex(b).IsStartOfNewPage = True
        P2, _, n2, _ = self.sheet_pages(d2, sh)
        if P2 != P:
            rows.getByIndex(b).IsStartOfNewPage = False
            self.sheet_pages(d2, sh)
            self.warn.append("TRANG LE [%s] trang cuoi %d dong, ngat som lam them trang -> bo" % (name, n))
            return
        self.warn.append("TRANG LE [%s] trang cuoi %d dong -> ngat trang som tu dong %d, trang cuoi con %d dong" % (name, n, b + 1, n2))

    def orphan_probe(self, d2, sh, name):
        """Đo: trang cuối có mấy dòng; muốn dồn lên trang trước thì phải co tỉ lệ in còn bao nhiêu %."""
        npg = self.rendered_pages(d2, sh)
        info = self.sheet_pages(d2, sh)
        if not info:
            return
        P, W, n, last = info
        st = d2.StyleFamilies.getByName("PageStyles").getByName(sh.PageStyle)
        old = (st.ScaleToPages, st.ScaleToPagesX, st.ScaleToPagesY, st.PageScale)
        def pages_at(sc):
            st.ScaleToPages = 0; st.ScaleToPagesX = 0; st.ScaleToPagesY = 0; st.PageScale = sc
            return self.sheet_pages(d2, sh)
        if not os.environ.get("INAN_LO_ORPHAN") and not (P >= 2 and n < ORPHAN_MIN):
            return
        pg = self._pg
        s0 = None
        if old[1] or old[2] or old[0]:
            # tỉ lệ thực khi «vừa N trang ngang»: số lớn nhất mà vẫn W trang ngang
            lo_, hi = 10, 100
            while lo_ < hi:
                m = (lo_ + hi + 1) // 2
                if pages_at(m)[1] <= max(W, 1): lo_ = m
                else: hi = m - 1
            s0 = lo_
        else:
            s0 = old[3]
        s1 = None
        if P >= 2 and (n <= ORPHAN_ROWS or os.environ.get("INAN_LO_ORPHAN")):
            lo_, hi = 10, s0
            if pages_at(s0)[0] > P - 1:
                while lo_ < hi:
                    m = (lo_ + hi + 1) // 2
                    if pages_at(m)[0] <= P - 1: lo_ = m
                    else: hi = m - 1
                s1 = lo_
            else:
                s1 = s0
        self.set_scale(st, *old)
        # Luật trang lẻ (người dùng 04/12): trang cuối chỉ 1–2 dòng → co tỉ lệ in vừa đủ dồn lên, co không quá ORPHAN_MAXCO
        maxco = float(os.environ.get("INAN_LO_ORPHAN_MAXCO") or ORPHAN_MAXCO)
        if P >= 2 and n <= ORPHAN_ROWS and s1 and s1 < s0 and (s0 - s1) <= s0 * maxco / 100.0:
            self.set_scale(st, 0, 0, 0, s1)
            self.warn.append("TRANG LE [%s] trang cuoi %d dong -> co ti le in %d%% -> %d%% (%d -> %d trang)" % (name, n, s0, s1, P, P - 1))
        elif P >= 2 and n < ORPHAN_MIN:
            self.orphan_pull(d2, sh, name, P, n, last, pg)
        if not os.environ.get("INAN_LO_ORPHAN"):
            return
        self.warn.append("ORPHAN [%s] render=%d trang=%d ngang=%d dong_cuoi=%d tu_dong=%d scale=%s can=%s" % (name, npg, P, W, n, last + 1, s0, s1))

    def export(self, job):
        out = job["output"]
        keep = job["sheets"]
        os.makedirs(os.path.dirname(out) or ".", exist_ok=True)
        if os.environ.get("INAN_LO_DEBUG"):
            for n in keep:
                sh = self.ws(n); rt = self.rt(n)
                self.warn.append("COLW [%s] ratio=%.1f %s" % (n, rt, " ".join("%s=%.2f%s" % (col_letter(c + 1), sh.Columns.getByIndex(c).Width / rt, "" if sh.Columns.getByIndex(c).IsVisible else "h") for c in range(14))))
                ps = self.page_style(sh)
                self.warn.append("PS [%s] Scale=%s X=%s Y=%s Land=%s Size=%sx%s M=%s,%s,%s,%s PA=%s T=%s" % (n, ps.PageScale, ps.ScaleToPagesX, ps.ScaleToPagesY, ps.IsLandscape, ps.Width, ps.Height, ps.LeftMargin, ps.RightMargin, ps.TopMargin, ps.BottomMargin, [(x.StartColumn, x.StartRow, x.EndColumn, x.EndRow) for x in sh.getPrintAreas()], sh.getTitleRows().StartRow))
        if os.path.exists(out):
            os.remove(out)
        for n in keep:
            try:
                self.grow_known_cells(self.ws(n), n)
            except Exception as e:
                self.warn.append("GIAN DONG [%s] loi %s" % (n, e))
        ods = os.path.join(self.tmp, "xuat_%d.ods" % int(time.time() * 1000))
        self.doc.storeToURL(uno.systemPathToFileUrl(ods), (pv("FilterName", "calc8"),))
        d2 = self.desk.loadComponentFromURL(uno.systemPathToFileUrl(ods), "_blank", 0, (pv("Hidden", True), pv("UpdateDocMode", 0)))
        try:
            try:
                d2.lockControllers()
            except Exception:
                pass
            shs = d2.Sheets
            # công thức → giá trị ở sheet in (xóa sheet khác không làm hỏng số)
            for n in keep:
                sh = shs.getByName(n)
                sh.IsVisible = True
                cur = sh.createCursor(); cur.gotoEndOfUsedArea(False); ra = cur.getRangeAddress()
                rg = sh.getCellRangeByPosition(0, 0, ra.EndColumn, ra.EndRow)
                rg.setDataArray(rg.getDataArray())
            for n in list(shs.ElementNames):
                if n not in keep:
                    shs.removeByName(n)
            for i, n in enumerate(keep):
                shs.moveByName(n, i)
            pst = d2.StyleFamilies.getByName("PageStyles")
            hide0 = {n: not pst.getByName(shs.getByName(n).PageStyle).PrintZeroValues for n in keep}
            for n in keep:
                sh = shs.getByName(n)
                cells = []
                for a in sh.getPrintAreas() or ():
                    rg = sh.getCellRangeByPosition(a.StartColumn, a.StartRow, a.EndColumn, a.EndRow)
                    ra = rg.RangeAddress
                    data = rg.getDataArray()
                    for i, row in enumerate(data):
                        for j, v in enumerate(row):
                            if isinstance(v, float):
                                cells.append((sh.getCellByPosition(ra.StartColumn + j, ra.StartRow + i), v))
                saved = self.doc
                self.doc = d2
                try:
                    self.excel_decimals(sh, cells)
                finally:
                    self.doc = saved
                if hide0.get(n):
                    self.excel_hide_zeros(d2, sh, cells)
                if self.bw.get(n):
                    cur = sh.createCursor(); cur.gotoEndOfUsedArea(False); ra = cur.getRangeAddress()
                    rg = sh.getCellRangeByPosition(0, 0, ra.EndColumn, ra.EndRow)
                    rg.CharColor = 0
                    rg.CellBackColor = -1
                    try:
                        cf = rg.ConditionalFormat
                        cf.clear(); rg.ConditionalFormat = cf
                    except Exception:
                        pass
            for n in keep:
                self.grow_clipped_rows(shs.getByName(n), n)
            for n in keep:
                try:
                    self.orphan_probe(d2, shs.getByName(n), n)
                except Exception as e:
                    self.warn.append("ORPHAN [%s] loi %s" % (n, e))
            fd = []
            try:
                for k, v in json.loads(os.environ.get("INAN_LO_PDFOPT") or "{}").items():
                    fd.append(pv(k, v))
            except Exception as e:
                self.warn.append("INAN_LO_PDFOPT: %s" % e)
            props = [pv("FilterName", "calc_pdf_Export")]
            if fd:
                props.append(pv("FilterData", tuple(fd)))
            d2.storeToURL(uno.systemPathToFileUrl(out), tuple(props))
        finally:
            d2.close(True)
            try:
                os.remove(ods)
            except Exception:
                pass
        if not os.path.exists(out):
            raise IOError("LibreOffice không tạo được PDF " + out)

    # bộ lọc lưu theo đuôi file gốc
    XLS_FILTER = {".xls": "MS Excel 97", ".xlsx": "Calc MS Excel 2007 XML", ".xlsm": "Calc MS Excel 2007 VBA XML"}

    def save_xls(self, path):
        """Lưu bản chép sổ đang dàn trang (đủ mọi sheet, như lúc in PDF vừa rồi) – không đụng file gốc."""
        try:
            os.makedirs(os.path.dirname(path) or ".", exist_ok=True)
            if os.path.exists(path):
                os.remove(path)
            flt = self.XLS_FILTER.get(os.path.splitext(path)[1].lower(), "MS Excel 97")
            self.doc.storeToURL(uno.systemPathToFileUrl(path), (pv("FilterName", flt), pv("Overwrite", True)))
            self.xls.append(path)
        except Exception as e:
            self.warn.append("Không lưu được file Excel %s: %s" % (path, e))

    def run_all(self, should_stop=lambda: False):
        pdfs = []
        self.xls = []
        self.open()
        try:
            for op in self.plan.get("steps", []):
                if should_stop(): raise KeyboardInterrupt()
                self.run_op(op)
            for job in self.plan["pdfs"]:
                for op in job.get("steps", []):
                    if should_stop(): raise KeyboardInterrupt()
                    self.run_op(op)
                self.export(job)
                pdfs.append(job["output"])
                if job.get("saveXls"):
                    self.save_xls(job["saveXls"])
                for op in job.get("after", []):
                    self.run_op(op)
        finally:
            self.close()
        return pdfs


_fonts_done = False
_font_doc = None
NARROW = "InAnG8 Narrow"


def load_private_fonts(desk):
    """Nạp phông «InAnG8 Narrow» cho riêng phiên soffice này (không cài vào máy).
    LO trên Windows không đọc phông trong hồ sơ người dùng, và danh sách phông lập sẵn từ lúc khởi động.
    Cách LO tự nạp: mở một .ods có NHÚNG phông (styles.xml + EmbedFonts) và GIỮ MỞ suốt phiên –
    đóng file là LO gỡ phông nhúng."""
    global _fonts_done, _font_doc
    d = os.environ.get("INAN_LO_FONTDIR")
    if _fonts_done or not d or not os.path.isdir(d):
        return 0
    _fonts_done = True
    import zipfile
    fonts = sorted(f for f in os.listdir(d) if f.lower().endswith(".ttf"))
    if not fonts:
        return 0
    uris = "".join(
        '<svg:font-face-uri xlink:href="Fonts/%s" xlink:type="simple" loext:font-style="%s" loext:font-weight="%s">'
        '<svg:font-face-format svg:string="truetype"/></svg:font-face-uri>'
        % (f, "italic" if "Italic" in f else "normal", "bold" if "Bold" in f else "normal") for f in fonts)
    ns = ('xmlns:office="urn:oasis:names:tc:opendocument:xmlns:office:1.0" '
          'xmlns:style="urn:oasis:names:tc:opendocument:xmlns:style:1.0" '
          'xmlns:svg="urn:oasis:names:tc:opendocument:xmlns:svg-compatible:1.0" '
          'xmlns:xlink="http://www.w3.org/1999/xlink" '
          'xmlns:loext="urn:org:documentfoundation:names:experimental:office:xmlns:loext:1.0" '
          'xmlns:table="urn:oasis:names:tc:opendocument:xmlns:table:1.0" '
          'xmlns:config="urn:oasis:names:tc:opendocument:xmlns:config:1.0"')
    x = '<?xml version="1.0" encoding="UTF-8"?>'
    styles = ('%s<office:document-styles %s office:version="1.3"><office:font-face-decls>'
              '<style:font-face style:name="%s" svg:font-family="&apos;%s&apos;" style:font-family-generic="swiss" '
              'style:font-pitch="variable"><svg:font-face-src>%s</svg:font-face-src></style:font-face>'
              '</office:font-face-decls></office:document-styles>' % (x, ns, NARROW, NARROW, uris))
    content = ('%s<office:document-content %s office:version="1.3"><office:body><office:spreadsheet>'
               '<table:table table:name="A"><table:table-row><table:table-cell/></table:table-row></table:table>'
               '</office:spreadsheet></office:body></office:document-content>' % (x, ns))
    settings = ('%s<office:document-settings %s office:version="1.3"><office:settings>'
                '<config:config-item-set config:name="ooo:configuration-settings">'
                '<config:config-item config:name="EmbedFonts" config:type="boolean">true</config:config-item>'
                '</config:config-item-set></office:settings></office:document-settings>' % (x, ns))
    man = ('%s<manifest:manifest xmlns:manifest="urn:oasis:names:tc:opendocument:xmlns:manifest:1.0" manifest:version="1.3">'
           '<manifest:file-entry manifest:full-path="/" manifest:version="1.3" '
           'manifest:media-type="application/vnd.oasis.opendocument.spreadsheet"/>' % x
           + "".join('<manifest:file-entry manifest:full-path="%s" manifest:media-type="text/xml"/>' % n
                     for n in ("styles.xml", "settings.xml", "content.xml"))
           + "".join('<manifest:file-entry manifest:full-path="Fonts/%s" manifest:media-type="application/x-font-ttf"/>' % f
                     for f in fonts) + '</manifest:manifest>')
    ods = os.path.join(d, "nap_phong.ods")
    with zipfile.ZipFile(ods, "w") as z:
        z.writestr("mimetype", "application/vnd.oasis.opendocument.spreadsheet", compress_type=zipfile.ZIP_STORED)
        for n, t in (("META-INF/manifest.xml", man), ("styles.xml", styles), ("settings.xml", settings), ("content.xml", content)):
            z.writestr(n, t, compress_type=zipfile.ZIP_DEFLATED)
        for f in fonts:
            z.write(os.path.join(d, f), "Fonts/" + f, compress_type=zipfile.ZIP_DEFLATED)
    _font_doc = desk.loadComponentFromURL(uno.systemPathToFileUrl(ods), "_blank", 0, (pv("Hidden", True),))
    return len(fonts)


def run(ctx, plan_path, result_path):
    warn = []
    res = {"ok": False, "pdfs": [], "warnings": warn, "error": None}
    t0 = time.time()
    try:
        with open(plan_path, encoding="utf-8-sig") as f:
            plan = json.load(f)
        stop_file = plan_path + ".stop"
        r = Runner(ctx, plan, warn)
        try:
            res["pdfs"] = r.run_all(lambda: os.path.exists(stop_file))
        finally:
            res["xls"] = getattr(r, "xls", [])
        res["ok"] = True
    except KeyboardInterrupt:
        res["error"] = "Đã hủy."
    except Exception as e:
        res["error"] = "LibreOffice báo lỗi khi in: %s" % e
        warn.append(traceback.format_exc())
    res["seconds"] = round(time.time() - t0, 2)
    with open(result_path, "w", encoding="utf-8") as f:
        json.dump(res, f, ensure_ascii=False)
    return "ok" if res["ok"] else "loi"


def run_file(plan_path, result_path):
    """Lối vào khi chạy TRONG soffice (script provider)."""
    return run(XSCRIPTCONTEXT.getComponentContext(), plan_path, result_path)  # noqa: F821


g_exportedScripts = (run_file,)


if __name__ == "__main__":
    port, plan_path, result_path = int(sys.argv[1]), sys.argv[2], sys.argv[3]
    local = uno.getComponentContext()
    resolver = local.ServiceManager.createInstanceWithContext("com.sun.star.bridge.UnoUrlResolver", local)
    ctx = resolver.resolve("uno:socket,host=127.0.0.1,port=%d;urp;StarOffice.ComponentContext" % port)
    mode = os.environ.get("INAN_LO_MODE", "trong")
    if mode == "trong":
        try:
            fac = ctx.ServiceManager.createInstanceWithContext("com.sun.star.script.provider.MasterScriptProviderFactory", ctx)
            sp = fac.createScriptProvider("")
            sc = sp.getScript("vnd.sun.star.script:inan_lo.py$run_file?language=Python&location=user")
            sc.invoke((plan_path, result_path), (), ())
            sys.exit(0)
        except SystemExit:
            raise
        except Exception as e:
            sys.stderr.write("chay trong soffice loi, chay ngoai: %s\n" % e)
    run(ctx, plan_path, result_path)
