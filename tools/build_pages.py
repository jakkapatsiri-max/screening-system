#!/usr/bin/env python3
"""สร้างหน้าเว็บสำหรับ GitHub Pages จากไฟล์ใน src/ -> _site/"""
import os, re, shutil, sys
ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
SRC = os.path.join(ROOT, 'src')
OUT = os.path.join(ROOT, sys.argv[1] if len(sys.argv) > 1 else '_site')

def read(name):
    with open(os.path.join(SRC, name), encoding='utf-8') as f:
        return f.read()

html = read('Index.html')
html = re.sub(r"<\?!=\s*include\('(\w+)'\);?\s*\?>", lambda m: read(m.group(1) + '.html'), html)
html = html.replace('<!--PAGES_CONFIG-->',
    '<script src="config.js"></script>\n'
    "<script>window.APP_CONFIG = Object.assign({ templatesUrl: 'templates.txt' }, window.APP_CONFIG || {});</script>")
if '<?' in html:
    sys.exit('พบ scriptlet ที่ไม่รองรับใน Index.html')
os.makedirs(OUT, exist_ok=True)
with open(os.path.join(OUT, 'index.html'), 'w', encoding='utf-8') as f:
    f.write(html)
shutil.copy(os.path.join(SRC, 'Templates.html'), os.path.join(OUT, 'templates.txt'))
cfg = os.path.join(ROOT, 'pages', 'config.js')
shutil.copy(cfg, os.path.join(OUT, 'config.js'))
open(os.path.join(OUT, '.nojekyll'), 'w').close()
print('สร้างหน้าเว็บที่', OUT)
