# Copyright (c) 2026 离雨 / Muse (GitHub: 3141156041-create)
# SPDX-License-Identifier: MIT · Watermark: MUSE-WM-b8eecdfe-e5e27a19
"""Generate assets/icon.svg + icon.png (512) + icon.ico (multi-size).

Unified premium style with our other apps: soft diagonal gradient,
top micro-highlight, bottom micro-vignette, white line symbol
(table grid + spark = AI sheet).
"""
import os

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
SVG = """<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 1024 1024">
<defs><linearGradient id="g" x1="0" y1="0" x2="1" y2="1">
<stop offset="0" stop-color="#22C55E"/><stop offset="1" stop-color="#15803D"/>
</linearGradient><clipPath id="c"><rect width="1024" height="1024" rx="232"/>
</clipPath></defs><g clip-path="url(#c)">
<rect width="1024" height="1024" fill="url(#g)"/>
<ellipse cx="512" cy="-145" rx="772" ry="475" fill="#fff" opacity="0.16"/>
<ellipse cx="512" cy="1210" rx="772" ry="450" fill="#000" opacity="0.10"/>
<rect x="14" y="14" width="996" height="996" rx="220" fill="none"
stroke="#fff" stroke-opacity="0.22" stroke-width="3"/></g>
<g stroke="#fff" stroke-width="46" stroke-linecap="round"
stroke-linejoin="round" fill="none">
<rect x="232" y="252" width="560" height="520" rx="36"/>
<path d="M232 382 H792 M232 512 H792 M232 642 H792"/>
<path d="M418 252 V772 M606 252 V772"/></g>
<path d="M792 150 L824 238 L912 270 L824 302 L792 390 L760 302 L672 270 L760 238 Z"
fill="#fff"/></svg>
"""


def _lerp(a, b, t):
    return tuple(int(a[i] + (b[i] - a[i]) * t) for i in range(3))


def make_png(size=512):
    from PIL import Image, ImageDraw
    scale = 4
    img = Image.new("RGBA", (size * scale, size * scale), (0, 0, 0, 0))
    draw = ImageDraw.Draw(img)
    top, bottom = (34, 197, 94), (21, 128, 61)
    for y in range(size * scale):
        draw.line([(0, y), (size * scale, y)],
                  fill=_lerp(top, bottom, y / (size * scale)) + (255,))
    mask = Image.new("L", img.size, 0)
    ImageDraw.Draw(mask).rounded_rectangle(
        [0, 0, img.size[0] - 1, img.size[1] - 1],
        radius=int(232 / 1024 * img.size[0]), fill=255)
    img.putalpha(mask)
    draw = ImageDraw.Draw(img)
    s = img.size[0] / 1024
    w = int(46 * s)
    draw.rounded_rectangle([232*s,252*s,792*s,772*s], radius=36*s,
                           outline=(255,255,255,255), width=w)
    for y in (382,512,642):
        draw.line([(232*s,y*s),(792*s,y*s)], fill=(255,255,255,255), width=w)
    for x in (418,606):
        draw.line([(x*s,252*s),(x*s,772*s)], fill=(255,255,255,255), width=w)
    spark=[(792,150),(824,238),(912,270),(824,302),(792,390),(760,302),
           (672,270),(760,238)]
    draw.polygon([(x*s,y*s) for x,y in spark], fill=(255,255,255,255))
    return img.resize((size, size), Image.LANCZOS)


def main():
    assets = os.path.join(ROOT, "assets")
    os.makedirs(assets, exist_ok=True)
    with open(os.path.join(assets, "icon.svg"), "w", encoding="utf-8") as f:
        f.write(SVG)
    png = make_png(512)
    png.save(os.path.join(assets, "icon.png"))
    png.save(os.path.join(assets, "icon.ico"),
             sizes=[(16, 16), (24, 24), (32, 32), (48, 48),
                    (64, 64), (128, 128), (256, 256)])
    print("assets written to", assets)


if __name__ == "__main__":
    main()
