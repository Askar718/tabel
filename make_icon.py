# -*- coding: utf-8 -*-
"""Нарисовать иконку приложения (tabel.ico). Запускается один раз."""

import os
from PIL import Image, ImageDraw

INK = (31, 56, 100)
PAPER = (255, 255, 255)
ROW = (207, 216, 232)
OK = (33, 115, 70)

SZ = 512
img = Image.new('RGBA', (SZ, SZ), (0, 0, 0, 0))
d = ImageDraw.Draw(img)

# подложка — скруглённый квадрат
pad, r = 26, 96
d.rounded_rectangle([pad, pad, SZ - pad, SZ - pad], radius=r, fill=INK)

# лист табеля
lx, ly, lw, lh = 118, 104, 276, 304
d.rounded_rectangle([lx, ly, lx + lw, ly + lh], radius=22, fill=PAPER)

# шапка таблицы
d.rounded_rectangle([lx + 26, ly + 34, lx + lw - 26, ly + 62], radius=8, fill=INK)

# строки-клетки
top, cell, gap, cols = ly + 84, 30, 10, 5
cw = (lw - 52 - gap * (cols - 1)) / cols
for row in range(4):
    y = top + row * (cell + gap)
    for col in range(cols):
        x = lx + 26 + col * (cw + gap)
        d.rounded_rectangle([x, y, x + cw, y + cell], radius=6, fill=ROW)

# зелёная галочка — «проверено»
cx, cy, rr = 372, 372, 84
d.ellipse([cx - rr, cy - rr, cx + rr, cy + rr], fill=OK, outline=PAPER, width=14)
d.line([(cx - 36, cy + 2), (cx - 10, cy + 30), (cx + 38, cy - 30)],
       fill=PAPER, width=26, joint='curve')

out = os.path.join(os.path.dirname(os.path.abspath(__file__)), 'tabel.ico')
img.save(out, sizes=[(256, 256), (128, 128), (64, 64), (48, 48), (32, 32), (16, 16)])
print('Иконка:', out)
