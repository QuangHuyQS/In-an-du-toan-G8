"""Gom giấy phép thư viện bên thứ ba vào <app>\\Licenses (chạy trong installer\\dong_goi.ps1 sau publish).

Đọc <app>\\InAnG8.App.deps.json → mỗi gói NuGet: tên, phiên bản, giấy phép, bản quyền (từ .nuspec trong
bộ nhớ đệm NuGet), chép các tệp LICENSE / NOTICE / THIRD-PARTY-NOTICES có sẵn trong gói, rồi ghi
THIRD_PARTY_NOTICES.txt. Gói nào không kèm tệp giấy phép thì ghi toàn văn mẫu theo mã SPDX.
Chạy: py -I tools\\gom_giay_phep.py dist\\app
"""
import glob, json, os, re, shutil, sys

app = sys.argv[1]
out = os.path.join(app, 'Licenses'); os.makedirs(out, exist_ok=True)
cache = os.environ.get('NUGET_PACKAGES') or os.path.expanduser('~/.nuget/packages')
deps = json.load(open(os.path.join(app, 'InAnG8.App.deps.json'), encoding='utf-8-sig'))
pkgs = sorted(k for k, v in deps['libraries'].items() if v['type'] == 'package')

MIT = '''Permission is hereby granted, free of charge, to any person obtaining a copy of this software and
associated documentation files (the "Software"), to deal in the Software without restriction, including
without limitation the rights to use, copy, modify, merge, publish, distribute, sublicense, and/or sell
copies of the Software, and to permit persons to whom the Software is furnished to do so, subject to the
following conditions:

The above copyright notice and this permission notice shall be included in all copies or substantial
portions of the Software.

THE SOFTWARE IS PROVIDED "AS IS", WITHOUT WARRANTY OF ANY KIND, EXPRESS OR IMPLIED, INCLUDING BUT NOT
LIMITED TO THE WARRANTIES OF MERCHANTABILITY, FITNESS FOR A PARTICULAR PURPOSE AND NONINFRINGEMENT. IN NO
EVENT SHALL THE AUTHORS OR COPYRIGHT HOLDERS BE LIABLE FOR ANY CLAIM, DAMAGES OR OTHER LIABILITY, WHETHER
IN AN ACTION OF CONTRACT, TORT OR OTHERWISE, ARISING FROM, OUT OF OR IN CONNECTION WITH THE SOFTWARE OR THE
USE OR OTHER DEALINGS IN THE SOFTWARE.'''
URL = {'Apache-2.0': 'https://www.apache.org/licenses/LICENSE-2.0',
       'LGPL-3.0-only': 'https://www.gnu.org/licenses/lgpl-3.0.txt (kèm https://www.gnu.org/licenses/gpl-3.0.txt)',
       'MIT': 'https://opensource.org/license/mit'}

# toàn văn LGPL-3.0 (+ GPL-3.0) lấy từ SPDX license-list-data, cất trong repo
LGPL = os.path.join(os.path.dirname(os.path.abspath(__file__)), '..', 'installer', 'giay_phep', 'LGPL-3.0.txt')
apache_text = None
lines, copied, need = [], 0, set()
for p in pkgs:
    name, ver = p.split('/')
    if name.lower().startswith(('microsoft.netcore.app', 'microsoft.windowsdesktop.app', 'runtime.')): continue
    d = os.path.join(cache, name.lower(), ver.lower())
    lic, cr, proj = '', '', ''
    nus = glob.glob(os.path.join(d, '*.nuspec'))
    if nus:
        t = open(nus[0], encoding='utf-8', errors='ignore').read()
        m = re.search(r'<license type="expression">([^<]+)', t); lic = m.group(1).strip() if m else ''
        if not lic and re.search(r'<license type="file">', t): lic = 'xem tệp kèm theo'
        m = re.search(r'<copyright>([^<]+)', t); cr = m.group(1).strip().replace('&amp;', '&') if m else ''
        if not cr:
            m = re.search(r'<authors>([^<]+)', t); cr = ('© ' + m.group(1).strip()) if m else ''
        m = re.search(r'<projectUrl>([^<]+)', t); proj = m.group(1).strip().split('?')[0] if m else ''
    files = [f for f in glob.glob(os.path.join(d, '*')) if re.search(r'licen[sc]e|notice', os.path.basename(f), re.I)
             and os.path.isfile(f) and not f.endswith(('.nupkg', '.sha512'))]
    for f in files:
        shutil.copyfile(f, os.path.join(out, f'{name}-{os.path.basename(f)}' + ('' if '.' in os.path.basename(f) else '.txt'))); copied += 1
        if apache_text is None and lic == 'Apache-2.0':
            t = open(f, encoding='utf-8', errors='ignore').read()
            if 'Apache License' in t and 'TERMS AND CONDITIONS' in t: apache_text = t
    if not files: need.add(lic)
    lines.append(f'- {name} {ver} – {lic or "?"} – {cr or "?"}' + (f' – {proj}' if proj else '')
                 + ('' if files else f' (toàn văn: mục «{lic}» bên dưới)'))

with open(os.path.join(out, 'THIRD_PARTY_NOTICES.txt'), 'w', encoding='utf-8-sig') as fo:
    fo.write('IN ẤN DỰ TOÁN G8 – BẢN 8: THÀNH PHẦN BÊN THỨ BA\n')
    fo.write('Phần mềm dùng các thư viện dưới đây; mỗi thư viện thuộc bản quyền chủ sở hữu của nó và theo giấy phép riêng.\n')
    fo.write('Bản quyền phần mềm In ấn dự toán G8 (phần mã riêng) xem LICENSE.txt ở thư mục cài.\n\n')
    fo.write('\n'.join(lines) + '\n\n')
    fo.write('Thư viện LGPL (NSax) được nạp dạng tệp DLL riêng (NSax.dll); người dùng có thể thay bằng bản khác tương thích.\n'
             'Mã nguồn NSax: https://github.com/antony-liu/NSax\n')
    if any(p.lower().startswith('sixlabors.imagesharp/') and not p.split('/')[1].startswith(('1.', '2.')) for p in pkgs):
        fo.write('SixLabors.ImageSharp 3.x trở lên theo Six Labors Split License: phần mềm này dùng theo nhánh Apache License 2.0 '
                 '(cá nhân, doanh thu dưới 1 triệu USD/năm) – xem SixLabors.ImageSharp-LICENSE.txt.\n')
    fo.write('\n' + '=' * 78 + '\nMIT (áp cho các gói ghi MIT; dòng «Copyright» là dòng bản quyền của từng gói ở danh sách trên)\n' + '=' * 78 + '\n' + MIT + '\n')
    for k in sorted(x for x in need if x and x != 'MIT'):
        fo.write('\n' + '=' * 78 + f'\n{k}\n' + '=' * 78 + '\n')
        if k == 'Apache-2.0' and apache_text: fo.write(apache_text + '\n')
        elif k.startswith('LGPL-3.0') and os.path.exists(LGPL):
            fo.write(open(LGPL, encoding='utf-8').read() + '\n')   # SPDX: LGPL-3.0 kèm toàn văn GPL-3.0 ở cuối
            shutil.copyfile(LGPL, os.path.join(out, 'LGPL-3.0.txt')); copied += 1
        else: fo.write(f'Toàn văn: {URL.get(k, "xem trang gói")}\n')
print(f'{len(lines)} goi, chep {copied} tep giay phep -> {out}')
