"""Dựng phông «InAnG8 Narrow» (OFL): Liberation Sans 2.x co ngang từng glyph cho
bằng đúng độ rộng Liberation Sans Narrow (= Arial Narrow), nên có đủ dấu tiếng Việt
mà bố cục Calc không đổi. Dùng khi in qua LibreOffice: Arial Narrow thiếu «ả ổ ợ…»,
LO vẽ chữ đó bằng phông khác nên lớp chữ PDF bị tách ("B ng giá t ng h p").
Chạy: py -I tools/phong_hep/dung_phong.py <thư mục ra>"""
import sys, os, unicodedata
from fontTools.ttLib import TTFont
from fontTools.pens.recordingPen import DecomposingRecordingPen
from fontTools.pens.transformPen import TransformPen
from fontTools.pens.ttGlyphPen import TTGlyphPen

FONTS = "C:/Windows/Fonts/"
STYLES = [("Regular", "LiberationSans-Regular", "LiberationSansNarrow-Regular", 400, False),
          ("Bold", "LiberationSans-Bold", "LiberationSansNarrow-Bold", 700, False),
          ("Italic", "LiberationSans-Italic", "LiberationSansNarrow-Italic", 400, True),
          ("Bold Italic", "LiberationSans-BoldItalic", "LiberationSansNarrow-BoldItalic", 700, True)]
FAMILY = "InAnG8 Narrow"


def build(style, src, nar, out_dir):
    f = TTFont(FONTS + src + ".ttf")
    n = TTFont(FONTS + nar + ".ttf")
    cm, ncm = f.getBestCmap(), n.getBestCmap()
    hm, nhm = f["hmtx"].metrics, n["hmtx"].metrics
    # tỉ lệ co mặc định = trung vị tỉ lệ chữ cái
    rs = sorted(nhm[ncm[c]][0] / hm[cm[c]][0] for c in range(0x41, 0x7B)
                if c in cm and c in ncm and hm[cm[c]][0])
    r0 = rs[len(rs) // 2]
    ratio, adv = {}, {}
    for cp, g in cm.items():
        if cp in ncm and hm[g][0]:
            ratio[g] = nhm[ncm[cp]][0] / hm[g][0]; adv[g] = nhm[ncm[cp]][0]
        elif g not in ratio:
            b = unicodedata.normalize("NFD", chr(cp))[0]
            if ord(b) in ncm and ord(b) in cm and hm[cm[ord(b)]][0]:
                ratio[g] = nhm[ncm[ord(b)]][0] / hm[cm[ord(b)]][0]
    gs = f.getGlyphSet()
    glyf = f["glyf"]
    newg = {}
    for g in f.getGlyphOrder():
        sx = ratio.get(g, r0)
        rec = DecomposingRecordingPen(gs)
        gs[g].draw(rec)
        pen = TTGlyphPen(None)
        rec.replay(TransformPen(pen, (sx, 0, 0, 1, 0, 0)))
        newg[g] = (pen.glyph(), adv.get(g, round(hm[g][0] * sx)))
    for g, (gl, a) in newg.items():
        glyf[g] = gl
        gl.recalcBounds(glyf)
        f["hmtx"].metrics[g] = (a, getattr(gl, "xMin", 0) if gl.numberOfContours else 0)
    for t in ("fpgm", "prep", "cvt ", "hdmx", "LTSH", "VDMX", "kern", "GPOS", "DSIG", "gasp"):
        if t in f: del f[t]
    f["maxp"].maxSizeOfInstructions = 0
    # đo chiều đứng theo Narrow (để chiều cao dòng giống Arial Narrow)
    for a in ("ascent", "descent", "lineGap"):
        setattr(f["hhea"], a, getattr(n["hhea"], a))
    for a in ("sTypoAscender", "sTypoDescender", "sTypoLineGap", "usWinAscent", "usWinDescent"):
        setattr(f["OS/2"], a, getattr(n["OS/2"], a))
    if os.environ.get("PHONG_CAO", "segoe") == "segoe":
        # Chiều đứng như Segoe UI (2210 / 514): trước khi có phông này LO vẽ «ả ổ ợ…» bằng Segoe UI nên
        # dòng có dấu cao hơn; chiều cao dòng tự giãn khi đó gần Excel hơn (Excel đo theo màn hình, L2).
        f["hhea"].ascent, f["hhea"].descent = 2210, -514
        f["OS/2"].usWinAscent, f["OS/2"].usWinDescent = 2210, 514
    f["OS/2"].usWidthClass = 3
    f["OS/2"].recalcAvgCharWidth(f)
    nm = f["name"]
    ps = FAMILY.replace(" ", "") + "-" + style.replace(" ", "")
    rib = style in ("Regular", "Bold", "Italic", "Bold Italic")
    for rec in list(nm.names):
        if rec.nameID in (16, 17, 21, 22, 25):
            nm.removeNames(nameID=rec.nameID)
    for pid, eid, lid in ((3, 1, 0x409), (1, 0, 0)):
        nm.setName(FAMILY, 1, pid, eid, lid)
        nm.setName(style, 2, pid, eid, lid)
        nm.setName(FAMILY + " " + style + "; 2.1 co ngang", 3, pid, eid, lid)
        nm.setName(FAMILY + ("" if style == "Regular" else " " + style), 4, pid, eid, lid)
        nm.setName(ps, 6, pid, eid, lid)
        nm.setName("Derived from Liberation Sans 2.1 (SIL OFL 1.1), horizontally condensed to "
                   "Liberation Sans Narrow advance widths.", 10, pid, eid, lid)
    # bỏ nhãn thương hiệu / tên dành riêng còn sót
    nm.removeNames(nameID=7)
    out = os.path.join(out_dir, ps + ".ttf")
    f.save(out)
    return out, r0


if __name__ == "__main__":
    d = sys.argv[1] if len(sys.argv) > 1 else "."
    os.makedirs(d, exist_ok=True)
    for s in STYLES:
        o, r = build(s[0], s[1], s[2], d)
        print(o, "co", round(r, 3))
