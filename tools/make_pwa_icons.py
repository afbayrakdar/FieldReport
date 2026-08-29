# -*- coding: utf-8 -*-
"""
PWA ikonları üretici.

Kaynak : static/logo.png (512, şeffaf zeminli)
Üretir :
  static/pwa/icon-192.png          — standart (şeffaf korunur)
  static/pwa/icon-512.png          — standart
  static/pwa/maskable-192.png      — opak zemin + %70 güvenli alan
  static/pwa/maskable-512.png      — aynısı
  static/pwa/apple-touch-icon.png  — 180px, opak zemin (iOS şeffaflığı siyah basar)

Maskable ikonlar Android'de daire/squircle'a kırpılır. Logo merkezde %70'lik
alana sığdırılıyor ki kırpma sırasında kenarları kesilmesin.

Çalıştır:  python tools/make_pwa_icons.py
"""
import os
from PIL import Image

HERE   = os.path.dirname(os.path.abspath(__file__))
STATIC = os.path.join(HERE, '..', 'static')
OUT    = os.path.join(STATIC, 'pwa')
SRC    = os.path.join(STATIC, 'logo.png')

# make_logo.py ile aynı lacivert — marka bütünlüğü için
NAVY = (23, 52, 99, 255)

# Maskable ikonlarda logonun kaplayacağı oran. Android'in güvenli alanı
# merkezdeki %80'lik daire; %70 ile kenarlarda pay bırakıyoruz.
SAFE = 0.70


def yeniden_boyutlandir(im, boyut):
    k = im.copy()
    k.thumbnail((boyut, boyut), Image.LANCZOS)
    tuval = Image.new('RGBA', (boyut, boyut), (0, 0, 0, 0))
    tuval.paste(k, ((boyut - k.width) // 2, (boyut - k.height) // 2), k)
    return tuval


def maskable(im, boyut):
    """Opak zeminli ikon. Sonuç RGB döner — maskable ve iOS ikonlarında
    yarı saydam piksel kalmamalı, yoksa altındaki sistem zemini sızar."""
    ic = int(boyut * SAFE)
    k = im.copy()
    k.thumbnail((ic, ic), Image.LANCZOS)
    zemin = Image.new('RGBA', (boyut, boyut), NAVY)
    katman = Image.new('RGBA', (boyut, boyut), (0, 0, 0, 0))
    katman.paste(k, ((boyut - k.width) // 2, (boyut - k.height) // 2))
    # paste yerine alpha_composite: kaynağın alfası zemine işlenmez,
    # üstüne doğru harmanlanır ve sonuç tamamen opak kalır
    return Image.alpha_composite(zemin, katman).convert('RGB')


def main():
    os.makedirs(OUT, exist_ok=True)
    src = Image.open(SRC).convert('RGBA')

    uretilenler = [
        ('icon-192.png',         yeniden_boyutlandir(src, 192)),
        ('icon-512.png',         yeniden_boyutlandir(src, 512)),
        ('maskable-192.png',     maskable(src, 192)),
        ('maskable-512.png',     maskable(src, 512)),
        # iOS ana ekran ikonu: şeffaflık desteklemez, opak zemin şart
        ('apple-touch-icon.png', maskable(src, 180)),
    ]
    print('uretildi:')
    for ad, im in uretilenler:
        yol = os.path.join(OUT, ad)
        im.save(yol, 'PNG', optimize=True)
        print(f'  static/pwa/{ad:24s} {im.size[0]}x{im.size[1]}  {os.path.getsize(yol):6d} B')


if __name__ == '__main__':
    main()
