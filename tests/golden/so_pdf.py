# -*- coding: utf-8 -*-
"""So 2 bo PDF (INAN-T007): chuan (7.1 / Excel) vs moi (ban 8 / LibreOffice).
Tang 1: so trang. Tang 2: chu tung trang (bo khoang trang) + so dong chu bi mat. Tang 3: anh (ti le diem anh khac).
Dung:  py -I so_pdf.py <thu muc chuan> <thu muc moi> [--anh <thu muc anh>] [--json <bao_cao.json>]
Ghep cap theo duong dan tuong doi cua file .pdf. Can PyMuPDF (fitz) + Pillow.
"""
import argparse, difflib, json, os, re, sys
import fitz
from PIL import Image, ImageChops

sys.stdout.reconfigure(encoding="utf-8")


def norm(t):
    return re.sub(r"\s+", "", t)


def words(page):
    return [w[4] for w in page.get_text("words")]


def page_img(page, zoom=1.0):
    pix = page.get_pixmap(matrix=fitz.Matrix(zoom, zoom), alpha=False)
    return Image.frombytes("RGB", (pix.width, pix.height), pix.samples)


def diff_ratio(a, b):
    if a.size != b.size:
        b = b.resize(a.size)
    d = ImageChops.difference(a.convert("L"), b.convert("L")).point(lambda v: 255 if v > 40 else 0)
    return sum(d.histogram()[255:]) / float(a.size[0] * a.size[1])


def so_cap(p_chuan, p_moi, anh_dir=None, ten=""):
    a, b = fitz.open(p_chuan), fitz.open(p_moi)
    r = {"file": ten, "trang_chuan": a.page_count, "trang_moi": b.page_count}
    ta = "".join(norm(p.get_text()) for p in a)
    tb = "".join(norm(p.get_text()) for p in b)
    r["chu_giong_toan_bo"] = ta == tb
    # So theo KY TU (bo khoang trang): LibreOffice tach chu co dau thanh manh ("li"+"ệ"+"u") khi boc chu
    # va thu tu boc chu khac nhau (LO theo cot, Excel theo dong) -> dem TAP KY TU, khong phu thuoc thu tu
    from collections import Counter
    ca, cb = Counter(ta), Counter(tb)
    r["ky_tu_chuan"] = len(ta)
    r["ky_tu_mat"] = sum((ca - cb).values())      # ky tu co o ban chuan ma ban moi thieu
    r["ky_tu_thua"] = sum((cb - ca).values())
    r["vi_du_mat"] = ["%s x%d" % (c, n) for c, n in (ca - cb).most_common(10)]
    r["vi_du_thua"] = ["%s x%d" % (c, n) for c, n in (cb - ca).most_common(10)]
    r["o_###"] = tb.count("###")
    n = min(a.page_count, b.page_count)
    trang_khac, max_d = [], 0.0
    for i in range(n):
        if norm(a[i].get_text()) != norm(b[i].get_text()):
            trang_khac.append(i + 1)
    r["trang_chu_khac"] = trang_khac[:20]
    r["so_trang_chu_khac"] = len(trang_khac)
    # anh: trang dau + trang khac dau tien
    pick = sorted(set([0] + [t - 1 for t in trang_khac[:1]]))
    for i in pick:
        if i >= n:
            continue
        ia, ib = page_img(a[i]), page_img(b[i])
        d = diff_ratio(ia, ib)
        max_d = max(max_d, d)
        if anh_dir:
            os.makedirs(anh_dir, exist_ok=True)
            w = ia.width + ib.width + 10
            h = max(ia.height, ib.height)
            can = Image.new("RGB", (w, h), "white")
            can.paste(ia, (0, 0)); can.paste(ib, (ia.width + 10, 0))
            safe = re.sub(r"[\\/:*?\"<>|]", "_", ten)[:80]
            can.save(os.path.join(anh_dir, "%s_tr%d.png" % (safe, i + 1)))
    r["anh_khac_max"] = round(max_d, 4)
    return r


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("chuan"); ap.add_argument("moi")
    ap.add_argument("--anh"); ap.add_argument("--json")
    a = ap.parse_args()
    rows = []
    for dp, _, fs in os.walk(a.chuan):
        for f in sorted(fs):
            if not f.lower().endswith(".pdf"):
                continue
            rel = os.path.relpath(os.path.join(dp, f), a.chuan)
            pm = os.path.join(a.moi, rel)
            if not os.path.exists(pm):
                rows.append({"file": rel, "loi": "thieu PDF moi"}); continue
            rows.append(so_cap(os.path.join(dp, f), pm, a.anh, rel))
    print("%-50s %5s %5s %7s %6s %6s %5s %7s" % ("PDF", "tr7.1", "trMoi", "KyTu", "Mat", "Thua", "###", "AnhKhac"))
    for r in rows:
        if "loi" in r:
            print("%-50s %s" % (r["file"][-50:], r["loi"])); continue
        print("%-50s %5d %5d %7d %6d %6d %5d %7.3f" % (r["file"][-50:], r["trang_chuan"], r["trang_moi"],
              r["ky_tu_chuan"], r["ky_tu_mat"], r["ky_tu_thua"], r["o_###"], r["anh_khac_max"]))
    if a.json:
        with open(a.json, "w", encoding="utf-8") as f:
            json.dump(rows, f, ensure_ascii=False, indent=1)


if __name__ == "__main__":
    main()
