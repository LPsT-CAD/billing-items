# -*- coding: utf-8 -*-
"""產生 icon.ico：管線上的紅筆米數。越小的尺寸內容越少，才看得清楚。"""
from pathlib import Path

from PIL import Image, ImageDraw, ImageFont

N, RED, INK, EDGE = 1024, (222, 44, 44), (44, 54, 92), (150, 163, 192)


def base(edge):
    im = Image.new('RGBA', (N, N))
    ImageDraw.Draw(im).rounded_rectangle((16, 16, N - 16, N - 16), 220, fill=(252, 252, 254), outline=EDGE, width=edge)
    return im


def text(d, t, box):
    """把字放大到剛好填滿 box。"""
    size = 100
    while True:
        b = d.textbbox((0, 0), t, font=ImageFont.truetype('segoeprb.ttf', size + 10))
        if b[2] - b[0] > box[2] - box[0] or b[3] - b[1] > box[3] - box[1]:
            break
        size += 10
    f = ImageFont.truetype('segoeprb.ttf', size)
    b = d.textbbox((0, 0), t, font=f)
    d.text(((box[0] + box[2] - b[0] - b[2]) / 2, (box[1] + box[3] - b[1] - b[3]) / 2), t, font=f, fill=RED,
           stroke_width=10, stroke_fill=RED)


def draw(s):
    if s >= 64:                      # 15M＋管線＋閥件
        im = base(14)
        d = ImageDraw.Draw(im)
        text(d, '15M', (120, 190, 904, 600))
        d.line([(130, 730), (894, 730)], fill=INK, width=38)
        for a, b in ((390, 512), (634, 512)):
            d.polygon([(a, 635), (b, 730), (a, 825)], fill=INK)
    elif s >= 32:                    # 15M＋管線
        im = base(30)
        d = ImageDraw.Draw(im)
        text(d, '15M', (90, 170, 934, 650))
        d.line([(130, 780), (894, 780)], fill=INK, width=80)
    else:                            # 只留 M＋管線
        im = base(60)
        d = ImageDraw.Draw(im)
        text(d, 'M', (170, 160, 854, 660))
        d.line([(170, 800), (854, 800)], fill=INK, width=110)
    return im.resize((s, s), Image.LANCZOS)


if __name__ == '__main__':
    ims = [draw(s) for s in (16, 20, 24, 32, 40, 48, 64, 128, 256)]
    ims[-1].save(Path(__file__).with_name('icon.ico'), sizes=[i.size for i in ims], append_images=ims[:-1])
