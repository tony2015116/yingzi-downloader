# -*- coding: utf-8 -*-
"""画程序图标：icon.ico（各种尺寸）和 icon.png（256 像素）。需要 cairocffi 和 Pillow，只在改图标时运行：

    python packaging/make_icon.py
"""
import io
import math
from pathlib import Path

import cairocffi as cairo
from PIL import Image

ROOT = Path(__file__).resolve().parent.parent
SIZES = (16, 20, 24, 32, 40, 48, 64, 128, 256)


def rounded(cr, x, y, w, h, r):
    cr.new_sub_path()
    cr.arc(x + w - r, y + r, r, -math.pi / 2, 0)
    cr.arc(x + w - r, y + h - r, r, 0, math.pi / 2)
    cr.arc(x + r, y + h - r, r, math.pi / 2, math.pi)
    cr.arc(x + r, y + r, r, math.pi, 1.5 * math.pi)
    cr.close_path()


def ellipse(cr, cx, cy, rx, ry):
    cr.save()
    cr.translate(cx, cy)
    cr.scale(rx, ry)
    cr.arc(0, 0, 1, 0, 2 * math.pi)
    cr.restore()


def hexc(s):
    s = s.lstrip("#")
    return tuple(int(s[i:i + 2], 16) / 255 for i in (0, 2, 4))


def draw(size):
    surf = cairo.ImageSurface(cairo.FORMAT_ARGB32, size, size)
    cr = cairo.Context(surf)
    cr.scale(size / 256, size / 256)
    small = size <= 24
    # 底：圆角方块，青绿色渐变
    m = 6 if small else 10
    rounded(cr, m, m, 256 - 2 * m, 256 - 2 * m, 48 if small else 56)
    g = cairo.LinearGradient(0, 0, 0, 256)
    g.add_color_stop_rgb(0, *hexc("#169C89"))
    g.add_color_stop_rgb(1, *hexc("#0B5F59"))
    cr.set_source(g)
    cr.fill()
    # 猪头（小尺寸放大、居中，不画下载角标）
    cx, cy, k = (128, 134, 1.18) if small else (122, 118, 1.0)
    cr.save()
    cr.translate(cx, cy)
    cr.scale(k, k)
    ear = hexc("#F4A3B6")
    for sx in (-1, 1):                                   # 耳朵
        cr.move_to(sx * 70, -18)
        cr.curve_to(sx * 78, -60, sx * 72, -84, sx * 52, -88)
        cr.curve_to(sx * 36, -74, sx * 24, -60, sx * 18, -50)
        cr.close_path()
        cr.set_source_rgb(*ear)
        cr.fill()
    ellipse(cr, 0, 0, 80, 70)                            # 脸
    cr.set_source_rgb(*hexc("#FFD9E1"))
    cr.fill()
    cr.set_source_rgb(*hexc("#2B2B2B"))                  # 眼睛
    for sx in (-1, 1):
        ellipse(cr, sx * 32, -20, 8.5, 9.5)
        cr.fill()
    ellipse(cr, 0, 18, 36, 25)                           # 鼻子
    cr.set_source_rgb(*hexc("#F07F9C"))
    cr.fill()
    cr.set_source_rgb(*hexc("#9C3553"))
    for sx in (-1, 1):
        ellipse(cr, sx * 13, 18, 6.5, 9.5)
        cr.fill()
    cr.restore()
    if not small:                                        # 右下角：循环箭头角标（下载 → 处理）
        bx, by, r = 190, 190, 46
        cr.arc(bx, by, r + 7, 0, 2 * math.pi)
        cr.set_source_rgb(*hexc("#0B5F59"))
        cr.fill()
        cr.arc(bx, by, r, 0, 2 * math.pi)
        cr.set_source_rgb(1, 1, 1)
        cr.fill()
        cr.set_source_rgb(*hexc("#0F766E"))
        cr.set_line_width(10)
        cr.set_line_cap(cairo.LINE_CAP_ROUND)
        for a0 in (0.25, 0.25 + math.pi):                # 两段弧，各带一个箭头
            cr.arc(bx, by, 25, a0, a0 + 2.3)
            cr.stroke()
            a = a0 + 2.3
            tx, ty = bx + 25 * math.cos(a), by + 25 * math.sin(a)
            d = a + math.pi / 2
            cr.move_to(tx + 13 * math.cos(d), ty + 13 * math.sin(d))
            cr.line_to(tx + 10 * math.cos(d - 2.2), ty + 10 * math.sin(d - 2.2))
            cr.line_to(tx + 10 * math.cos(d + 2.2), ty + 10 * math.sin(d + 2.2))
            cr.close_path()
            cr.fill()
    buf = io.BytesIO()
    surf.write_to_png(buf)
    return Image.open(io.BytesIO(buf.getvalue())).convert("RGBA")


def main():
    imgs = {s: draw(s) for s in SIZES}
    imgs[256].save(ROOT / "icon.png")
    imgs[256].save(ROOT / "icon.ico", format="ICO", sizes=[(s, s) for s in SIZES],
                   append_images=[imgs[s] for s in SIZES if s != 256])
    sheet = Image.new("RGBA", (sum(SIZES) + 10 * len(SIZES), 256), (240, 240, 240, 255))
    x = 0
    for s in SIZES:
        sheet.alpha_composite(imgs[s], (x, 256 - s))
        x += s + 10
    return sheet


if __name__ == "__main__":
    main().save("/tmp/icon_sheet.png")
    print("icon.ico / icon.png 已更新")
