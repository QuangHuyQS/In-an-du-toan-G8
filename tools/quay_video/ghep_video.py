"""Ghép khung hình chụp ngầm thành video hướng dẫn: phụ đề, khoanh chỗ, con trỏ, hiệu ứng bấm."""
import json, sys, os, math
import numpy as np, cv2
from PIL import Image, ImageDraw, ImageFont

src, out = sys.argv[1], sys.argv[2]
sample_dir = sys.argv[3] if len(sys.argv) > 3 else None
scenes = json.load(open(os.path.join(src, 'scenes.json'), encoding='utf-8-sig'))
FPS = 15
W0, H0 = Image.open(os.path.join(src, scenes[0]['img'])).size
BAR = 118
W, H = W0, H0 + BAR
F = 'C:/Windows/Fonts/'
f_cap = ImageFont.truetype(F + 'segoeui.ttf', 24)
f_step = ImageFont.truetype(F + 'segoeuib.ttf', 18)
f_tag = ImageFont.truetype(F + 'segoeuib.ttf', 20)
# Segoe UI thiếu ⧉ ⇲ ▾ ▸ ◀ ▶ ↺ … → ký tự thiếu vẽ bằng Segoe UI Symbol (không thì ra ô vuông)
from fontTools.ttLib import TTFont
_CMAP = set(TTFont(F + 'segoeui.ttf').getBestCmap()) | set(TTFont(F + 'segoeuib.ttf').getBestCmap())
_SYM = {}
def sym(font):
    k = font.size
    if k not in _SYM: _SYM[k] = ImageFont.truetype(F + 'seguisym.ttf', k)
    return _SYM[k]
def runs(text, font):
    out = []
    for ch in text:
        f = font if ord(ch) in _CMAP or ch == ' ' else sym(font)
        if out and out[-1][1] is f: out[-1][0] += ch
        else: out.append([ch, f])
    return out
def tlen(d, text, font): return sum(d.textlength(t, font=f) for t, f in runs(text, font))
def dtext(d, xy, text, font, fill):
    x, y = xy
    for t, f in runs(text, font):
        d.text((x, y), t, font=f, fill=fill); x += d.textlength(t, font=f)
ORANGE = (255, 140, 0)
BLUE = (0, 103, 192)

CUR = [(0, 0), (0, 25), (6, 19), (11, 30), (15, 28), (10, 18), (18, 18)]

def wrap(d, text, font, maxw):
    lines, cur = [], ''
    for wd in text.split(' '):
        t = (cur + ' ' + wd).strip()
        if tlen(d, t, font) <= maxw: cur = t
        else: lines.append(cur); cur = wd
    if cur: lines.append(cur)
    return lines

def frame(img, s, cur_xy, ripple, timelapse, idx_step, n_step):
    base = img.convert('RGB')
    canvas = Image.new('RGB', (W, H), (58, 66, 80))
    if s['rect']:
        x, y, w, h = s['rect']
        x0, y0, x1, y1 = x - 5, y - 5, x + w + 5, y + h + 5
        dim = Image.new('RGBA', base.size, (0, 0, 0, 70))
        m = Image.new('L', base.size, 255); ImageDraw.Draw(m).rounded_rectangle((x0, y0, x1, y1), 8, fill=0)
        base = Image.composite(Image.alpha_composite(base.convert('RGBA'), dim), base.convert('RGBA'), m).convert('RGB')
        ImageDraw.Draw(base).rounded_rectangle((x0, y0, x1, y1), 8, outline=ORANGE, width=4)
    canvas.paste(base, (0, 0))
    d = ImageDraw.Draw(canvas, 'RGBA')
    if base.size != (W0, H0):
        d.rectangle((0, 0, base.size[0], base.size[1]), outline=(0, 120, 215), width=2)
        d.text((base.size[0] + 14, base.size[1] - 34), f'{base.size[0]} × {base.size[1]}', font=f_tag, fill=(255, 255, 255))
    if s.get('cur'):
        cx, cy = s['cur']
        d.ellipse((cx - 12, cy - 12, cx + 12, cy + 12), fill=(255, 140, 0, 150))
    if ripple is not None:
        cx, cy = cur_xy; r = 10 + 28 * ripple; a = int(200 * (1 - ripple))
        d.ellipse((cx - r, cy - r, cx + r, cy + r), outline=(255, 80, 0, a), width=4)
        d.ellipse((cx - 9, cy - 9, cx + 9, cy + 9), fill=(255, 140, 0, int(160 * (1 - ripple))))
    if cur_xy:
        cx, cy = cur_xy
        pts = [(cx + px, cy + py) for px, py in CUR]
        d.polygon(pts, fill=(255, 255, 255), outline=(0, 0, 0))
        d.line(pts + [pts[0]], fill=(0, 0, 0), width=2)
    if timelapse:
        t = '▶▶ tua nhanh'
        tw = tlen(d, t, f_tag)
        d.rounded_rectangle((W - tw - 34, 10, W - 10, 44), 8, fill=(0, 0, 0, 150))
        dtext(d, (W - tw - 22, 13), t, f_tag, (255, 255, 255))
    # thanh phụ đề
    d.rectangle((0, H0, W, H), fill=(32, 36, 44))
    d.rectangle((0, H0, W, H0 + 4), fill=BLUE)
    st = s.get('step') or ''
    lab = f'{st}' + (f'   ·   bước {idx_step}/{n_step}' if idx_step else '')
    dtext(d, (24, H0 + 12), lab, f_step, (140, 190, 255))
    lines = wrap(d, s['cap'], f_cap, W - 48)[:2]
    for i, ln in enumerate(lines):
        dtext(d, (24, H0 + 40 + i * 33), ln, f_cap, (255, 255, 255))
    return canvas

def ease(t): return 0.5 - 0.5 * math.cos(math.pi * min(1, max(0, t)))

vw = cv2.VideoWriter(out, cv2.CAP_MSMF, cv2.VideoWriter_fourcc(*'H264'), FPS, (W, H))
print('H264 (Media Foundation):', vw.isOpened())
if not vw.isOpened():
    print('avc1 khong duoc, dung mp4v')
    vw = cv2.VideoWriter(out, cv2.VideoWriter_fourcc(*'mp4v'), FPS, (W, H))
cur = (W0 // 2, H0 // 2)
# đánh số bước: cảnh có caption khác cảnh trước (bỏ cảnh tua nhanh)
keys = []
for s in scenes:
    if s['rect'] is not None or s['hold'] >= 2:
        if not keys or keys[-1] != s['cap']: keys.append(s['cap'])
n_step = len(keys)
prev_img = None
total = 0
samples = []
for i, s in enumerate(scenes):
    img = Image.open(os.path.join(src, s['img']))
    tl = s['hold'] in (0.4, 0.45)
    held = bool(s.get('cur')) or s['hold'] < 1.0
    idx = keys.index(s['cap']) + 1 if s['cap'] in keys else 0
    nfr = max(1, round(s['hold'] * FPS))
    target = None
    if s['rect']:
        x, y, w, h = s['rect']; target = (int(x + w / 2), int(y + h / 2))
    start = cur
    move_n = int(0.7 * FPS) if target else 0
    if s.get('cur'): cur = (int(s['cur'][0]), int(s['cur'][1]))
    for k in range(nfr):
        c = cur
        if target:
            t = ease(k / max(1, move_n)); c = (int(start[0] + (target[0] - start[0]) * t), int(start[1] + (target[1] - start[1]) * t))
        rip = None
        if s['click'] and target and k >= move_n + 2:
            rp = (k - move_n - 2) / (0.45 * FPS)
            if rp <= 1: rip = rp
        fr = frame(img, s, c, rip, tl, idx, n_step)
        if prev_img is not None and k < 4 and not held:
            fr = Image.blend(prev_img, fr, (k + 1) / 5)
        vw.write(cv2.cvtColor(np.asarray(fr), cv2.COLOR_RGB2BGR)); total += 1
        if sample_dir and k == min(nfr - 1, move_n + 4) and s['rect']:
            fr.save(os.path.join(sample_dir, f"s_{s['img']}")); samples.append(s['img'])
    if target: cur = target
    prev_img = frame(img, s, cur, None, tl, idx, n_step)
vw.release()
print(f'{total} khung, {total / FPS:.0f} giay, {W}x{H}, {n_step} buoc -> {out}')
