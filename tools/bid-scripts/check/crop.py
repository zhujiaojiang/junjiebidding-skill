# -*- coding: utf-8 -*-
"""裁剪并放大 PNG 区域，用于看清截图小字。
用法: python crop.py <input.png> <output.png> x0 y0 x1 y1 [scale]
坐标是原图像素（左上为原点）；scale 默认 2。
也支持只给 input/output/scale 做整体放大: python crop.py <in.png> <out.png> --zoom 3
"""
import sys, os
from PIL import Image

src = sys.argv[1]
dst = sys.argv[2]

if len(sys.argv) > 3 and sys.argv[3] == "--zoom":
    scale = float(sys.argv[4]) if len(sys.argv) > 4 else 2.0
    im = Image.open(src)
    im = im.resize((int(im.width * scale), int(im.height * scale)), Image.LANCZOS)
    im.save(dst)
    print("SAVED", dst, im.width, im.height)
    sys.exit(0)

x0, y0, x1, y1 = [int(float(v)) for v in sys.argv[3:7]]
scale = float(sys.argv[7]) if len(sys.argv) > 7 else 2.0
im = Image.open(src)
w, h = im.size
x0 = max(0, min(x0, w - 1)); x1 = max(x0 + 1, min(x1, w))
y0 = max(0, min(y0, h - 1)); y1 = max(y0 + 1, min(y1, h))
im = im.crop((x0, y0, x1, y1))
if scale != 1:
    im = im.resize((int(im.width * scale), int(im.height * scale)), Image.LANCZOS)
im.save(dst)
print("SAVED", dst, im.width, im.height)
