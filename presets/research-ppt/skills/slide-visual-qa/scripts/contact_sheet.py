# -*- coding: utf-8 -*-
"""contact_sheet — 把逐页 PNG 拼成一张联系表，一屏看完全 deck（视觉 QA 第一步）。

    python contact_sheet.py out/render out/contact.png --cols 2 --width 900

只依赖 Pillow。图上带页码，便于定位问题页。
"""
from __future__ import annotations

import argparse
import glob
import os

from PIL import Image, ImageDraw, ImageFont


def load_font(size: int):
    for name in ("msyh.ttc", "msyhbd.ttc", "arial.ttf", "DejaVuSans.ttf"):
        try:
            return ImageFont.truetype(name, size)
        except OSError:
            continue
    return ImageFont.load_default()


def build(src: str, dst: str, cols: int = 2, width: int = 900, gap: int = 18,
          bg: str = "#EEF1F5", label_h: int = 30):
    files = sorted(glob.glob(os.path.join(src, "slide-*.png")))
    if not files:
        raise SystemExit(f"no slide-*.png under {src}")
    thumbs = []
    for f in files:
        im = Image.open(f).convert("RGB")
        h = int(im.height * width / im.width)
        thumbs.append((os.path.basename(f), im.resize((width, h), Image.LANCZOS)))
    th, tw = thumbs[0][1].size[1], thumbs[0][1].size[0]
    rows = (len(thumbs) + cols - 1) // cols
    sheet = Image.new("RGB", (cols * tw + (cols + 1) * gap,
                              rows * (th + label_h) + (rows + 1) * gap), bg)
    font = load_font(20)
    draw = ImageDraw.Draw(sheet)
    for i, (name, im) in enumerate(thumbs):
        r, c = divmod(i, cols)
        x = gap + c * (tw + gap)
        y = gap + r * (th + label_h + gap)
        sheet.paste(im, (x, y))
        draw.text((x + 2, y + th + 4), f"{i + 1:02d}  {name}", fill="#33404D", font=font)
    os.makedirs(os.path.dirname(os.path.abspath(dst)) or ".", exist_ok=True)
    sheet.save(dst)
    print(f"{len(thumbs)} slides -> {dst} ({sheet.width}x{sheet.height})")
    return dst


if __name__ == "__main__":
    ap = argparse.ArgumentParser()
    ap.add_argument("src")
    ap.add_argument("dst")
    ap.add_argument("--cols", type=int, default=2)
    ap.add_argument("--width", type=int, default=900)
    a = ap.parse_args()
    build(a.src, a.dst, a.cols, a.width)
