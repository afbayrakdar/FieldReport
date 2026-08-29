# -*- coding: utf-8 -*-
"""
Dış kaynaklı varlıkları indirip repoya gömer.

Uygulama fontları, ikonları ve three.js'i CDN'den çekiyordu. Çevrimdışı
kullanımda bunlar gelmediği için arayüz ikonsuz/fontsuz kalıyordu — ayrıca
CDN erişilemez olduğunda (MGM ikonlarında yaşandığı gibi) canlı da bozulur.

İndirilenler:
  static/vendor/phosphor.css + phosphor/*.woff2   — ikon fontu
  static/vendor/fonts.css    + fonts/*.woff2      — Inter, Space Grotesk
  static/vendor/three.min.js                      — 3D görüntüleyici

Çalıştır:  python tools/fetch_vendor_assets.py
"""
import os
import re
import urllib.request

HERE   = os.path.dirname(os.path.abspath(__file__))
VENDOR = os.path.join(HERE, '..', 'static', 'vendor')

UA = {'User-Agent': 'Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 '
                    '(KHTML, like Gecko) Chrome/120.0 Safari/537.36'}

PHOSPHOR_CSS = 'https://cdn.jsdelivr.net/npm/@phosphor-icons/web@2.1.1/src/regular/style.css'
GOOGLE_CSS   = ('https://fonts.googleapis.com/css2?family=Inter:wght@400;500;600'
                '&family=Space+Grotesk:wght@600;700&display=swap')
THREE_JS     = 'https://cdnjs.cloudflare.com/ajax/libs/three.js/r128/three.min.js'


def indir(url, ikili=True):
    r = urllib.request.Request(url, headers=UA)
    with urllib.request.urlopen(r, timeout=60) as y:
        veri = y.read()
    return veri if ikili else veri.decode('utf-8')


def yaz(yol, veri):
    os.makedirs(os.path.dirname(yol), exist_ok=True)
    kip = 'wb' if isinstance(veri, bytes) else 'w'
    with open(yol, kip, **({} if isinstance(veri, bytes) else {'encoding': 'utf-8'})) as f:
        f.write(veri)
    print(f'  {os.path.relpath(yol, os.path.join(HERE, "..")):48s} {os.path.getsize(yol):7d} B')


def css_indir(css_url, css_adi, alt_klasor):
    """CSS'i indirir, içindeki url(...) referanslarını yerel dosyalara çevirir.

    Google mutlak https adresleri veriyor; Phosphor ise "./Phosphor.woff2"
    gibi göreli yollar kullanıyor — ikisi de desteklenmeli.
    """
    from urllib.parse import urljoin
    css = indir(css_url, ikili=False)
    ham = set(re.findall(r"""url\(["']?([^)"']+)["']?\)""", css))
    indirilen = 0
    for i, ref in enumerate(sorted(ham)):
        if ref.startswith('data:'):
            continue
        tam = ref if ref.startswith('http') else urljoin(css_url, ref)
        ad  = os.path.basename(tam.split('?')[0].split('#')[0])
        if not ad or '.' not in ad:
            ad = f'asset{i}.woff2'
        # Yalnızca woff2: service worker çalıştıran her tarayıcı destekliyor.
        # ttf/svg/woff sürümleri hem gereksiz hem de indirilmedikleri için
        # CSS'te ölü referans bırakırlardı (konsolda 404).
        if not ad.endswith('.woff2'):
            continue
        try:
            yaz(os.path.join(VENDOR, alt_klasor, ad), indir(tam))
        except Exception as e:
            print(f'  ATLANDI {ad}: {e}')
            continue
        css = css.replace(ref, f'{alt_klasor}/{ad}')
        indirilen += 1
    # İndirilmeyen biçimlerin src satırlarını at, yoksa tarayıcı 404 alır
    css = re.sub(r""",?\s*url\(["']?\./[^)]+\)\s*format\([^)]*\)""", '', css)
    yaz(os.path.join(VENDOR, css_adi), css)
    return indirilen


def main():
    print('Phosphor ikonlari:')
    n1 = css_indir(PHOSPHOR_CSS, 'phosphor.css', 'phosphor')
    print('Google fontlari (Inter + Space Grotesk):')
    n2 = css_indir(GOOGLE_CSS, 'fonts.css', 'fonts')
    print('three.js:')
    yaz(os.path.join(VENDOR, 'three.min.js'), indir(THREE_JS))
    print(f'\nToplam {n1 + n2} font dosyasi + 3 css/js indirildi.')


if __name__ == '__main__':
    main()
