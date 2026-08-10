# -*- coding: utf-8 -*-
"""
Hava durumu ikonlarını indirir (Meteocons — MIT lisanslı).

Kaynak : https://github.com/basmilius/weather-icons  (Bas Milius, MIT)
Hedef  : static/iconlar/hava/<tip>.svg  (arayüz)
         static/iconlar/hava/<tip>.png  (Word/PDF raporu)

İkonlar repoya indirilir; uygulama çalışırken dışarıya HİÇ istek atmaz.
Çalıştır:  python tools/fetch_weather_icons.py
"""
import os
import urllib.request

BASE = 'https://raw.githubusercontent.com/basmilius/weather-icons/dev/production/fill'
LICENSE_URL = 'https://raw.githubusercontent.com/basmilius/weather-icons/dev/LICENSE'

HERE = os.path.dirname(os.path.abspath(__file__))
OUT = os.path.join(HERE, '..', 'static', 'iconlar', 'hava')

# FieldReport hava tipi -> Meteocons ikon adı
MAP = {
    'acik':      'clear-day',
    'parcali':   'partly-cloudy-day',
    'bulutlu':   'overcast',
    'yagmurlu':  'rain',
    'karli':     'snow',
    'ruzgarli':  'wind',
    'sisli':     'fog',
    'firtinali': 'thunderstorms-rain',
}


def fetch(url, dest):
    req = urllib.request.Request(url, headers={'User-Agent': 'fieldreport-icon-fetch'})
    with urllib.request.urlopen(req, timeout=30) as r:
        data = r.read()
    if not data:
        raise RuntimeError('bos icerik: ' + url)
    with open(dest, 'wb') as f:
        f.write(data)
    return len(data)


def main():
    os.makedirs(OUT, exist_ok=True)
    total = 0
    for kind, name in MAP.items():
        n1 = fetch(f'{BASE}/svg-static/{name}.svg', os.path.join(OUT, f'{kind}.svg'))
        n2 = fetch(f'{BASE}/png/512/{name}.png',    os.path.join(OUT, f'{kind}.png'))
        total += 2
        print(f'  {kind:10s} <- {name:20s} svg {n1:6d} B | png {n2:6d} B')
    fetch(LICENSE_URL, os.path.join(OUT, 'LICENSE.txt'))
    with open(os.path.join(OUT, 'KAYNAK.txt'), 'w', encoding='utf-8') as f:
        f.write(
            'Hava durumu ikonlari: Meteocons\n'
            'Tasarim: Bas Milius — https://bas.dev\n'
            'Depo   : https://github.com/basmilius/weather-icons\n'
            'Lisans : MIT (bkz. LICENSE.txt)\n\n'
            'Yeniden indirmek icin: python tools/fetch_weather_icons.py\n'
        )
    print(f'Toplam {total} dosya indirildi -> {os.path.abspath(OUT)}')


if __name__ == '__main__':
    main()
