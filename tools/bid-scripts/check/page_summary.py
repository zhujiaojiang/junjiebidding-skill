# -*- coding: utf-8 -*-
"""输出每页摘要：首行文本、图片数、页脚页码。"""
import sys, io, fitz, re

src = sys.argv[1]
doc = fitz.open(src)
for i in range(doc.page_count):
    p = doc[i]
    txt = p.get_text("text")
    lines = [l.strip() for l in txt.splitlines() if l.strip()]
    head = " ⏎ ".join(lines[:3])[:150]
    imgs = p.get_images(full=True)
    # 页脚：页面底部 60pt 区域内的文本
    r = p.rect
    foot = []
    for b in p.get_text("blocks"):
        x0, y0, x1, y1, t = b[0], b[1], b[2], b[3], b[4]
        if y1 > r.height - 70:
            foot.append(t.strip().replace("\n", " "))
    foots = " ".join(foot)[:60]
    print("P%03d | imgs=%2d | foot=[%s] | %s" % (i + 1, len(imgs), foots, head))
