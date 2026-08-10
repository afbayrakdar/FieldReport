# -*- coding: utf-8 -*-
"""
FieldReport hava durumu ikonları üretici.

MGM (mgm.gov.tr) servisine bağımlılığı kaldırmak için ikonlar yerel üretilir;
static/weather/ altına PNG olarak yazılır. Hem arayüz (img src) hem de
Word/PDF raporu aynı dosyaları kullanır.

Çalıştır:  python tools/make_weather_icons.py
"""
import os
import math
from PIL import Image, ImageDraw

SS = 4                     # supersampling (kenar yumuşatma)
SIZE = 128                 # çıktı boyutu (px)
W = H = SIZE * SS

HERE = os.path.dirname(os.path.abspath(__file__))
OUT_DIR = os.path.join(HERE, '..', 'static', 'weather')

SUN        = (251, 191, 36)     # amber
SUN_EDGE   = (217, 158, 20)
CLOUD      = (226, 232, 240)    # açık gri-mavi
CLOUD_DARK = (148, 163, 184)
CLOUD_DEEP = (100, 116, 139)
RAIN       = (59, 130, 246)     # mavi
SNOW       = (241, 249, 255)
WIND       = (148, 163, 184)
FOG        = (203, 213, 225)
BOLT       = (250, 204, 21)


def _n(v):
    return int(round(v * SS))


def draw_sun(d, cx, cy, r, rays=True, color=SUN):
    cx, cy, r = _n(cx), _n(cy), _n(r)
    if rays:
        for a in range(0, 360, 45):
            ra = math.radians(a)
            r1, r2 = r + _n(5), r + _n(13)
            d.line([cx + int(r1 * math.cos(ra)), cy + int(r1 * math.sin(ra)),
                    cx + int(r2 * math.cos(ra)), cy + int(r2 * math.sin(ra))],
                   fill=color, width=_n(3.4))
    d.ellipse([cx - r, cy - r, cx + r, cy + r], fill=color, outline=SUN_EDGE, width=_n(1))


def draw_cloud(d, cx, cy, w, color=CLOUD):
    """Yatay ortalanmış, yumuşak bulut."""
    cx, cy, w = _n(cx), _n(cy), _n(w)
    h = int(w * 0.60)
    # gövde (yuvarlatılmış taban)
    base_top = cy + int(h * 0.02)
    d.rounded_rectangle([cx - int(w * 0.46), base_top, cx + int(w * 0.46), cy + int(h * 0.42)],
                        radius=int(h * 0.42), fill=color)
    # kabarcıklar
    d.ellipse([cx - int(w * 0.44), cy - int(h * 0.16), cx - int(w * 0.04), cy + int(h * 0.30)], fill=color)
    d.ellipse([cx - int(w * 0.16), cy - int(h * 0.46), cx + int(w * 0.30), cy + int(h * 0.26)], fill=color)
    d.ellipse([cx + int(w * 0.06), cy - int(h * 0.12), cx + int(w * 0.48), cy + int(h * 0.32)], fill=color)


def draw_drops(d, cx, cy, n=3, spread=30, color=RAIN, length=13):
    for i in range(n):
        x = cx + (i - (n - 1) / 2) * (spread / max(1, n - 1)) if n > 1 else cx
        x0, y0 = _n(x + 3), _n(cy)
        x1, y1 = _n(x - 2), _n(cy + length)
        d.line([x0, y0, x1, y1], fill=color, width=_n(3.2))


def draw_flakes(d, cx, cy, n=3, spread=30, color=SNOW, r=6.0):
    for i in range(n):
        x = cx + (i - (n - 1) / 2) * (spread / max(1, n - 1)) if n > 1 else cx
        y = cy + (5 if i % 2 else 0)
        for a in (0, 60, 120):
            ra = math.radians(a)
            dx, dy = r * math.cos(ra), r * math.sin(ra)
            d.line([_n(x - dx), _n(y - dy), _n(x + dx), _n(y + dy)], fill=color, width=_n(2.4))


def draw_bolt(d, cx, cy, color=BOLT, scale=1.0):
    pts = [(0, -13), (-7, 2), (-1, 2), (-4, 14), (7, -2), (1, -2), (4, -13)]
    poly = [(_n(cx + x * scale), _n(cy + y * scale)) for x, y in pts]
    d.polygon(poly, fill=color)


def draw_wind_lines(d, cx, cy, color=WIND):
    """Sağ ucu kancalı, ferah aralıklı rüzgar çizgileri."""
    specs = [(-30, -13, 40, 6.5), (-30, 0, 52, 0), (-30, 13, 34, 6.0)]
    for dx, dy, ln, curl in specs:
        x0, y0 = cx + dx, cy + dy
        d.line([_n(x0), _n(y0), _n(x0 + ln), _n(y0)], fill=color, width=_n(3.6))
        if curl:
            d.arc([_n(x0 + ln - curl), _n(y0 - curl), _n(x0 + ln + curl), _n(y0 + curl)],
                  start=-90, end=150, fill=color, width=_n(3.6))


def new_canvas():
    img = Image.new('RGBA', (W, H), (0, 0, 0, 0))
    return img, ImageDraw.Draw(img)


def build(kind):
    img, d = new_canvas()
    C = SIZE / 2  # merkez (ölçeklenmemiş koordinat)

    if kind == 'acik':
        draw_sun(d, C, C, 24)

    elif kind == 'parcali':
        draw_sun(d, C + 16, C - 16, 17)
        draw_cloud(d, C - 6, C + 10, 74)

    elif kind == 'bulutlu':
        draw_cloud(d, C + 8, C - 6, 58, CLOUD_DARK)
        draw_cloud(d, C - 6, C + 12, 76, CLOUD)

    elif kind == 'yagmurlu':
        draw_cloud(d, C, C - 10, 78)
        draw_drops(d, C, C + 26, n=3, spread=38)

    elif kind == 'karli':
        draw_cloud(d, C, C - 10, 78)
        draw_flakes(d, C, C + 30, n=3, spread=38)

    elif kind == 'ruzgarli':
        draw_cloud(d, C - 2, C - 22, 60, CLOUD)
        draw_wind_lines(d, C + 2, C + 24)

    elif kind == 'sisli':
        draw_cloud(d, C, C - 16, 72, CLOUD_DARK)
        for i, (yy, ln) in enumerate([(14, 40), (26, 34), (38, 28)]):
            d.line([_n(C - ln / 2), _n(C + yy), _n(C + ln / 2), _n(C + yy)],
                   fill=FOG, width=_n(3.6))

    elif kind == 'firtinali':
        draw_cloud(d, C, C - 12, 80, CLOUD_DEEP)
        draw_bolt(d, C, C + 26, scale=1.15)
        draw_drops(d, C - 26, C + 18, n=1, color=RAIN, length=12)
        draw_drops(d, C + 26, C + 18, n=1, color=RAIN, length=12)

    else:
        raise ValueError(kind)

    return img.resize((SIZE, SIZE), Image.LANCZOS)


KINDS = ['acik', 'parcali', 'bulutlu', 'yagmurlu', 'karli', 'ruzgarli', 'sisli', 'firtinali']


def main():
    os.makedirs(OUT_DIR, exist_ok=True)
    for k in KINDS:
        p = os.path.join(OUT_DIR, f'{k}.png')
        build(k).save(p)
        print('yazildi:', os.path.relpath(p, os.path.join(HERE, '..')))
    print('Toplam', len(KINDS), 'ikon uretildi ->', os.path.abspath(OUT_DIR))


if __name__ == '__main__':
    main()
