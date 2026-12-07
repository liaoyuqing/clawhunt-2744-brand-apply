# -*- coding: utf-8 -*-
"""Generate the fictional bar-chart figure used by the Markdown sample and the
demo documents.  No external data is used; the numbers are invented.
"""
import os
import sys

from PIL import Image, ImageDraw, ImageFont

W, H = 960, 440
BG = (255, 255, 255)
BRAND = (31, 78, 121)
BRAND_LIGHT = (222, 234, 246)
GRID = (226, 229, 233)
TEXT = (64, 64, 64)

FONT_CANDIDATES = [
    r"C:\Windows\Fonts\msyh.ttc",
    r"C:\Windows\Fonts\msyhbd.ttc",
    r"C:\Windows\Fonts\simhei.ttf",
    r"C:\Windows\Fonts\simsun.ttc",
    "/usr/share/fonts/opentype/noto/NotoSansCJK-Regular.ttc",
    "/System/Library/Fonts/PingFang.ttc",
]


def load_font(size):
    for path in FONT_CANDIDATES:
        if os.path.exists(path):
            try:
                return ImageFont.truetype(path, size)
            except OSError:
                continue
    return ImageFont.load_default()


def main(out_path):
    img = Image.new("RGB", (W, H), BG)
    d = ImageDraw.Draw(img)
    title_font = load_font(24)
    label_font = load_font(18)
    small_font = load_font(15)

    d.text((40, 28), "虚构数据：六个阶段的工单分布（单位：个）", font=title_font, fill=TEXT)

    left, right, top, bottom = 70, W - 40, 100, H - 60
    d.line([(left, bottom), (right, bottom)], fill=GRID, width=1)
    for i in range(4):
        y = top + (bottom - top) * i / 3
        d.line([(left, y), (right, y)], fill=GRID, width=1)

    values = [180, 240, 260, 310, 280, 230]
    labels = ["阶段一", "阶段二", "阶段三", "阶段四", "阶段五", "阶段六"]
    max_v = 360
    slot = (right - left) / len(values)
    bar_w = slot * 0.52
    for i, v in enumerate(values):
        x0 = left + slot * i + (slot - bar_w) / 2
        h = (bottom - top) * v / max_v
        d.rectangle([x0, bottom - h, x0 + bar_w, bottom], fill=BRAND)
        d.text((x0 + bar_w / 2 - 14, bottom - h - 26), str(v), font=small_font, fill=BRAND)
        d.text((x0 + bar_w / 2 - 27, bottom + 12), labels[i], font=label_font, fill=TEXT)

    d.rectangle([left, top, left + 12, top + 12], fill=BRAND_LIGHT)
    d.text((left + 20, top - 4), "示意图，仅用于排版验证", font=small_font, fill=TEXT)
    img.save(out_path)
    print("figure written:", out_path, img.size)


if __name__ == "__main__":
    out = sys.argv[1] if len(sys.argv) > 1 else os.path.join("samples", "figure.png")
    os.makedirs(os.path.dirname(os.path.abspath(out)), exist_ok=True)
    main(out)
