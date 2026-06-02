# -*- coding: utf-8 -*-
"""
FieldReport logo üretici (v1a — mat/temiz).
Konsept: panel ızgaralı yükselen barlar (ilerleme/raporlama) + güneş (GES).
Çıktılar: static/logo.png (512), static/logo_192.png, static/favicon.png (64)
Çalıştır:  python tools/make_logo.py
"""
import numpy as np, math, os
from PIL import Image, ImageDraw, ImageFilter

SS = 4; B = 512; W = H = B * SS
NAVY = (23, 52, 99); SKY = (99, 168, 252)
WHITE = (255, 255, 255); SUN = (251, 191, 36); GRID = (59, 130, 246)

HERE = os.path.dirname(os.path.abspath(__file__))
STATIC = os.path.join(HERE, '..', 'static')


def grad_badge(inset=26, radius=120):
    arr = np.zeros((H, W, 3), dtype=np.uint8)
    yy, xx = np.mgrid[0:H, 0:W]
    t = (xx + yy) / (W + H)
    for i, (a, b) in enumerate(zip(SKY, NAVY)):
        arr[..., i] = (a + (b - a) * t).astype(np.uint8)
    grad = Image.fromarray(arr, 'RGB')
    badge = Image.new('RGBA', (W, H), (0, 0, 0, 0))
    ins = int(inset * SS)
    inner = grad.crop((ins, ins, W - ins, H - ins))
    m = Image.new('L', inner.size, 0)
    ImageDraw.Draw(m).rounded_rectangle(
        [0, 0, inner.size[0] - 1, inner.size[1] - 1], radius=int(radius * SS), fill=255)
    badge.paste(inner, (ins, ins), m)
    sheen = Image.new('RGBA', (W, H), (0, 0, 0, 0))
    ImageDraw.Draw(sheen).rounded_rectangle(
        [ins, ins, W - ins, int(H * 0.5)], radius=int(radius * SS), fill=(255, 255, 255, 16))
    return Image.alpha_composite(badge, sheen)


def soft_shadow(draw_fn, blur, alpha, offset):
    layer = Image.new('RGBA', (W, H), (0, 0, 0, 0))
    draw_fn(ImageDraw.Draw(layer), (0, 0, 0, alpha))
    layer = layer.filter(ImageFilter.GaussianBlur(blur))
    return layer.transform(layer.size, Image.AFFINE, (1, 0, -offset[0], 0, 1, -offset[1]))


def panel_bar(d, x, top, x2, base, grid_alpha=70):
    rad = int(14 * SS)
    d.rounded_rectangle([x, top, x2, base], radius=rad, fill=WHITE)
    bw = x2 - x
    cell = int(34 * SS)
    d.line([x + bw // 2, top + int(9 * SS), x + bw // 2, base - int(9 * SS)],
           fill=(GRID[0], GRID[1], GRID[2], grid_alpha), width=max(1, int(2.0 * SS)))
    k = 1
    while True:
        ly = base - k * cell
        if ly <= top + int(12 * SS):
            break
        d.line([x + int(7 * SS), ly, x2 - int(7 * SS), ly],
               fill=(GRID[0], GRID[1], GRID[2], grid_alpha), width=max(1, int(2.0 * SS)))
        k += 1


def draw_sun(d, scx, scy, sr):
    for a in range(0, 360, 45):
        ra = math.radians(a)
        r1 = sr + int(13 * SS); r2 = sr + int(31 * SS)
        d.line([scx + int(r1 * math.cos(ra)), scy + int(r1 * math.sin(ra)),
                scx + int(r2 * math.cos(ra)), scy + int(r2 * math.sin(ra))],
               fill=SUN, width=int(7 * SS))
    d.ellipse([scx - sr, scy - sr, scx + sr, scy + sr], fill=SUN)


def build():
    cx = W // 2
    base_y = int(366 * SS); bar_w = int(66 * SS); gap = int(32 * SS)
    heights = [int(104 * SS), int(158 * SS), int(220 * SS)]
    tw = 3 * bar_w + 2 * gap; x0 = cx - tw // 2

    badge = grad_badge()

    def bars_shape(d, col):
        for i, hgt in enumerate(heights):
            x = x0 + i * (bar_w + gap)
            d.rounded_rectangle([x, base_y - hgt, x + bar_w, base_y], radius=int(14 * SS), fill=col)
    badge = Image.alpha_composite(
        badge, soft_shadow(bars_shape, blur=int(9 * SS), alpha=90, offset=(int(3 * SS), int(6 * SS))))

    d = ImageDraw.Draw(badge, 'RGBA')
    draw_sun(d, int(398 * SS), int(120 * SS), int(40 * SS))
    for i, hgt in enumerate(heights):
        x = x0 + i * (bar_w + gap)
        panel_bar(d, x, base_y - hgt, x + bar_w, base_y)
    d.rounded_rectangle([x0 - int(10 * SS), base_y + int(13 * SS), x0 + tw + int(10 * SS), base_y + int(22 * SS)],
                        radius=int(5 * SS), fill=(255, 255, 255, 235))
    return badge.resize((B, B), Image.LANCZOS)


def main():
    os.makedirs(STATIC, exist_ok=True)
    logo = build()
    logo.save(os.path.join(STATIC, 'logo.png'))
    logo.resize((192, 192), Image.LANCZOS).save(os.path.join(STATIC, 'logo_192.png'))
    logo.resize((64, 64), Image.LANCZOS).save(os.path.join(STATIC, 'favicon.png'))
    print('Logo üretildi:', os.path.abspath(STATIC))


if __name__ == '__main__':
    main()
