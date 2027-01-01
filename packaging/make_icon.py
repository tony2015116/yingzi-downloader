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
    # 白色猪头剪影（耳朵 + 脸），青绿色的眼睛和鼻子
    k = 1.2 if small else 1.05
    cr.save()
    cr.translate(128, 124)
    cr.scale(k, k)
    cr.set_source_rgb(1, 1, 1)
    for sx in (-1, 1):                                   # 耳朵
        cr.move_to(sx * 70, -18)
        cr.curve_to(sx * 78, -60, sx * 72, -84, sx * 52, -88)
        cr.curve_to(sx * 36, -74, sx * 24, -60, sx * 18, -50)
        cr.close_path()
        cr.fill()
    ellipse(cr, 0, 0, 80, 70)                            # 脸
    cr.fill()
    cr.restore()
    teal = hexc("#0F8A78")
    cr.set_source_rgb(*teal)
    ellipse(cr, 128, 142, 34, 23)                        # 鼻子（描边）
    cr.set_line_width(7)
    cr.stroke()
    for sx in (-1, 1):
        ellipse(cr, 128 + sx * 12, 142, 5, 8)            # 鼻孔
        cr.fill()
        ellipse(cr, 128 + sx * 34, 104, 7, 8)            # 眼睛
        cr.fill()
    if not small:                                        # 下方一条上升的折线：数据
        cr.set_source_rgb(1, 1, 1)
        cr.set_line_width(10)
        cr.set_line_cap(cairo.LINE_CAP_ROUND)
        cr.set_line_join(cairo.LINE_JOIN_ROUND)
        pts = [(70, 222), (108, 206), (140, 214), (188, 190)]
        cr.move_to(*pts[0])
        for pt in pts[1:]:
            cr.line_to(*pt)
        cr.stroke()
        cr.arc(188, 190, 9, 0, 2 * math.pi)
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
