# -*- coding: utf-8 -*-
"""渲染指定页为 PNG（1-based，逗号分隔或区间）。"""
import sys, os, fitz

src = sys.argv[1]
outdir = sys.argv[2]
spec = sys.argv[3]
if not os.path.isdir(outdir):
    os.makedirs(outdir)
pages = set()
for part in spec.split(','):
    part = part.strip()
    if '-' in part:
        a, b = part.split('-')
        pages.update(range(int(a), int(b) + 1))
    elif part:
        pages.add(int(part))
doc = fitz.open(src)
dpi = int(sys.argv[4]) if len(sys.argv) > 4 else 110
for pno in sorted(pages):
    p = doc[pno - 1]
    pix = p.get_pixmap(dpi=dpi)
    fp = os.path.join(outdir, "p%03d.png" % pno)
    pix.save(fp)
    print("SAVED", fp, pix.width, pix.height)
