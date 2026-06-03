#!/usr/bin/env python
"""
Rebuild static/images/ljiet-logo-sif.png from ljiet-logo.png (black background removed).

Run from project root:
  python scripts/build_ljiet_logo_sif.py
"""
from __future__ import annotations

from pathlib import Path

from PIL import Image

ROOT = Path(__file__).resolve().parents[1]
SRC = ROOT / 'static' / 'images' / 'ljiet-logo.png'
OUT = ROOT / 'static' / 'images' / 'ljiet-logo-sif.png'
MAX_SIDE = 128
BLACK_THRESH = 60


def main() -> None:
    if not SRC.is_file():
        raise SystemExit(f'Missing source logo: {SRC}')

    img = Image.open(SRC).convert('RGBA')
    pixels = img.load()
    for y in range(img.height):
        for x in range(img.width):
            r, g, b, a = pixels[x, y]
            if r < BLACK_THRESH and g < BLACK_THRESH and b < BLACK_THRESH:
                pixels[x, y] = (255, 255, 255, 0)

    bbox = img.getbbox()
    if bbox:
        img = img.crop(bbox)

    pad = 2
    canvas = Image.new('RGBA', (img.width + pad * 2, img.height + pad * 2), (0, 0, 0, 0))
    canvas.paste(img, (pad, pad), img)
    canvas.thumbnail((MAX_SIDE, MAX_SIDE), Image.Resampling.LANCZOS)

    white = Image.new('RGBA', canvas.size, (255, 255, 255, 255))
    white.paste(canvas, (0, 0), canvas)
    OUT.parent.mkdir(parents=True, exist_ok=True)
    white.convert('RGB').save(OUT, format='PNG', optimize=True)
    print(f'Wrote {OUT} ({OUT.stat().st_size} bytes, {white.size[0]}x{white.size[1]})')


if __name__ == '__main__':
    main()
