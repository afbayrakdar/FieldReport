# -*- coding: utf-8 -*-
"""
Vergo logosu varyantları.

Kaynak : Vergo_Logo.svg (yeşil #75BD21 yay + lacivert #052F57 yay & yazı)
Üretir :
  static/vergo_logo.svg        — orijinal (açık zemin / rapor için)
  static/vergo_logo_mono.svg   — tamamı beyaz (koyu zemin)
  static/vergo_logo_dark.svg   — yeşil korunur, lacivert beyaz (koyu zemin)
  static/vergo_logo.png        — Word/PDF raporu için (şeffaf zemin)

Çalıştır:  python tools/make_vergo_variants.py
"""
import os
import re

HERE = os.path.dirname(os.path.abspath(__file__))
ROOT = os.path.join(HERE, '..')
SRC = os.path.join(ROOT, 'Vergo_Logo.svg')
STATIC = os.path.join(ROOT, 'static')

GREEN = '#75BD21'
NAVY = '#052F57'
WHITE = '#FFFFFF'


def main():
    src = open(SRC, encoding='utf-8').read()

    # 1) Orijinal
    open(os.path.join(STATIC, 'vergo_logo.svg'), 'w', encoding='utf-8').write(src)

    # 2) Tamamı beyaz (mono)
    mono = src.replace(GREEN, WHITE).replace(NAVY, WHITE)
    open(os.path.join(STATIC, 'vergo_logo_mono.svg'), 'w', encoding='utf-8').write(mono)

    # 3) Koyu zemin: yeşil korunur, lacivert beyaz olur
    dark = src.replace(NAVY, WHITE)
    open(os.path.join(STATIC, 'vergo_logo_dark.svg'), 'w', encoding='utf-8').write(dark)

    # 4) Rapor için PNG — SVG'yi reportlab ile PDF'e, sonra PyMuPDF ile PNG'ye
    #    çeviririz (Windows'ta raster backend gerektirmez).
    import io
    from svglib.svglib import svg2rlg
    from reportlab.graphics import renderPDF
    import fitz

    drawing = svg2rlg(SRC)
    pdf_bytes = renderPDF.drawToString(drawing)
    doc = fitz.open(stream=pdf_bytes, filetype='pdf')
    page = doc[0]
    zoom = 1400.0 / page.rect.width         # genişlik ~1400px
    pix = page.get_pixmap(matrix=fitz.Matrix(zoom, zoom), alpha=True)
    out_png = os.path.join(STATIC, 'vergo_logo.png')
    pix.save(out_png)
    doc.close()
    print('uretildi:')
    for f in ['vergo_logo.svg', 'vergo_logo_mono.svg', 'vergo_logo_dark.svg', 'vergo_logo.png']:
        p = os.path.join(STATIC, f)
        print(f'  static/{f:24s} {os.path.getsize(p):7d} B')


if __name__ == '__main__':
    main()
