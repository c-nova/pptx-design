# -*- coding: utf-8 -*-
"""Tile rendered slide PNGs into review sheets (2 columns, 6 slides per sheet by default).

Usage: python3 contact_sheet.py out_prefix [per_sheet=6]
Reads <out_prefix>-*.png (from render.sh) and writes <out_prefix>-sheet-N.jpg.
The image viewer caches by path, so view a sheet again under a new file name after re-rendering.
"""
import sys
from pathlib import Path

from PIL import Image, ImageDraw, ImageFont

prefix = Path(sys.argv[1])
per = int(sys.argv[2]) if len(sys.argv) > 2 else 6
paths = sorted(prefix.parent.glob(prefix.name + "-[0-9]*.png"))
if not paths:
    sys.exit(f"no PNG files match {prefix}-*.png")
try:
    font = ImageFont.truetype("/System/Library/Fonts/Helvetica.ttc", 20)
except OSError:
    font = ImageFont.load_default()
TW, TH = 720, 405
for start in range(0, len(paths), per):
    batch = paths[start:start + per]
    canvas = Image.new("RGB", (2 * TW + 40, ((len(batch) + 1) // 2) * (TH + 50) + 10), "#E5E9EC")
    draw = ImageDraw.Draw(canvas)
    for i, path in enumerate(batch):
        x, y = 10 + (i % 2) * (TW + 20), 10 + (i // 2) * (TH + 50)
        image = Image.open(path).convert("RGB")
        image.thumbnail((TW, TH))
        canvas.paste(image, (x, y + 30))
        draw.text((x, y), f"Slide {start + i + 1:02d}", font=font, fill="#152C3A")
    out = prefix.parent / f"{prefix.name}-sheet-{start // per + 1}.jpg"
    canvas.save(out, quality=92)
    print(out)
