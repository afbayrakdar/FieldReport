from flask import Flask, jsonify, request, send_file, session, g
from flask_cors import CORS
import sqlite3, os, io, json, re, secrets, threading, time, glob
from datetime import datetime, timedelta

# ─── SAAT DİLİMİ ───────────────────────────────────────────────────────
# Sunucu (Railway konteyneri) UTC çalışıyor. Türkiye saatiyle 00:00–03:00
# arasında sahadan girilen kayıt "bugün" yerine bir ÖNCEKİ güne yazılıyordu.
# Hem datetime.now() hem SQLite'ın datetime('now','localtime') ifadesi
# TZ ortam değişkenini okur; süreç açılırken bir kez ayarlanır.
#
# Önce gerçek saat dilimi denenir (zoneinfo dosyaları varsa). Konteynerde
# /usr/share/zoneinfo bulunmayabiliyor; o zaman sabit UTC+3 devreye girer
# (Türkiye 2016'dan beri yaz saati uygulamıyor, kalıcı olarak UTC+3).
def _saat_dilimi_kur():
    if not hasattr(time, 'tzset'):          # Windows: geliştirme makinesi
        return os.environ.get('TZ', '')
    istenen = os.environ.get('TZ') or 'Europe/Istanbul'
    for aday in (istenen, 'TRT-3'):
        os.environ['TZ'] = aday
        time.tzset()
        # datetime.utcnow() 3.12'den beri önerilmiyor; epoch farkı aynı sonucu verir
        fark = (datetime.now() - datetime(1970, 1, 1)).total_seconds() - time.time()
        if abs(fark - 3 * 3600) < 90:       # UTC+3 tutturulduysa tamam
            return aday
    return os.environ.get('TZ', '')


SAAT_DILIMI = _saat_dilimi_kur()
from functools import wraps
from werkzeug.security import generate_password_hash, check_password_hash
from fpdf import FPDF
import urllib.request

FONTS_DIR = os.path.join(os.path.dirname(os.path.abspath(__file__)), 'fonts')
# Hava durumu ikonları repoya gömülüdür: Meteocons (Bas Milius, MIT).
# İndirici: tools/fetch_weather_icons.py — kaynak/lisans: static/iconlar/hava/
# Daha önce MGM'den (mgm.gov.tr) çekiliyordu; servis erişilemez olduğunda ikonlar
# kayboluyordu — artık dış bağımlılık yok.
WEATHER_ICONS_DIR = os.path.join(os.path.dirname(os.path.abspath(__file__)), 'static', 'iconlar', 'hava')

WEATHER_KINDS = ('acik', 'parcali', 'bulutlu', 'yagmurlu', 'karli', 'ruzgarli', 'sisli', 'firtinali')


def get_weather_icon_path(kind):
    if kind not in WEATHER_KINDS:
        return None
    icon_path = os.path.join(WEATHER_ICONS_DIR, f'{kind}.png')
    if os.path.exists(icon_path) and os.path.getsize(icon_path) > 0:
        return icon_path
    return None

def _find_pdf_fonts():
    """Return (regular_path, bold_path) TTF pair, or (None, None) if unavailable.
    fonts/ klasörü repoya gömülü olduğundan önce oraya bakılır."""
    r_bundled = os.path.join(FONTS_DIR, 'DejaVuSans.ttf')
    b_bundled = os.path.join(FONTS_DIR, 'DejaVuSans-Bold.ttf')
    if os.path.exists(r_bundled) and os.path.exists(b_bundled):
        return r_bundled, b_bundled
    # Sistem fontları (lokal geliştirme ortamı)
    for r, b in [
        (r'C:\Windows\Fonts\arial.ttf', r'C:\Windows\Fonts\arialbd.ttf'),
        ('/usr/share/fonts/truetype/dejavu/DejaVuSans.ttf',
         '/usr/share/fonts/truetype/dejavu/DejaVuSans-Bold.ttf'),
    ]:
        if os.path.exists(r) and os.path.exists(b):
            return r, b
    print('[PDF] Font bulunamadi, Helvetica kullanilacak (Turkce karakter destegi yok)', flush=True)
    return None, None

_PDF_FONT_REG, _PDF_FONT_BOLD = _find_pdf_fonts()

import openpyxl
import pandas as pd

app = Flask(__name__)
CORS(app)

DB_PATH = os.environ.get('DB_PATH', 'fieldreport.db')
# Ensure the directory for the database file exists
_db_dir = os.path.dirname(DB_PATH)
if _db_dir:
    os.makedirs(_db_dir, exist_ok=True)

# ─── YEDEKLEME ─────────────────────────────────────────────────────────
# Veritabanı Railway volume'unda tek kopya duruyor. Günlük otomatik yedek +
# admin'in istediği an indirebilmesi için aşağıdaki altyapı kullanılıyor.
BACKUP_DIR    = os.path.join(_db_dir or '.', 'backups')
BACKUP_PREFIX = 'fieldreport-'

# Yedekler için ayrılan azami yer. Railway'in varsayılan disk birimi 500 MB;
# "son 30 kopya" politikası veritabanı büyüdükçe diski doldurup TÜM YAZMA
# İŞLEMLERİNİ durdurmuştu (9 Eyl 2026). Artık adet değil, boyut sınırlıyor.
# 30 Ara 2026: birim 5 GB'a çıkarıldı, veritabanı ~165 MB. 200 MB bütçe
# pratikte tek yedek demekti; 1 GB ile birkaç günlük geçmiş birikiyor.
BACKUP_BUDGET_BYTES = int(os.environ.get('BACKUP_BUDGET_MB', '1024')) * 1024 * 1024
# Kademeli saklama: son N gün her gün, öncesinde haftada bir örnek.
BACKUP_DAILY_DAYS = 7
BACKUP_WEEKLY_KEEP = 4
# Diskte bu kadar boş yer kalmadıysa yedek ALINMAZ — yedek yüzünden
# uygulamanın yazamaz hale gelmesi, yedeğin kendisinden daha kötü.
BACKUP_MIN_FREE_BYTES = 80 * 1024 * 1024


# ─── BAKIM MODU ────────────────────────────────────────────────────────
# Güncelleme yaparken sahanın veri girmesini durdurur. Durum volume'deki
# küçük bir dosyada tutulur: hem yeniden başlatmaya dayanır hem de bütün
# gunicorn worker'ları aynı dosyayı görür (ortak bellek yok).
BAKIM_DOSYA  = os.path.join(_db_dir or '.', 'bakim.json')
# Bakım öncesi güvenlik kopyaları. BACKUP_DIR'den AYRI bir dizin: oradaki
# temizlik (prune_backups) 'fieldreport-*.db' kalıbına uymayan dosyaları
# siliyor, bu kopyaların ise kimse tarafından silinmemesi gerekiyor.
KORUMALI_DIR = os.path.join(_db_dir or '.', 'korumali')
_bakim_onbellek = {'mtime': None, 'veri': None}


def bakim_oku():
    """Bakım açıksa durum sözlüğünü, değilse None döner (dosya mtime'ı ile önbellekli)."""
    try:
        st = os.stat(BAKIM_DOSYA)
    except OSError:
        _bakim_onbellek['mtime'] = _bakim_onbellek['veri'] = None
        return None
    if _bakim_onbellek['mtime'] != st.st_mtime:
        try:
            with io.open(BAKIM_DOSYA, encoding='utf-8') as f:
                d = json.load(f)
        except (OSError, ValueError):
            d = None
        _bakim_onbellek['mtime'] = st.st_mtime
        _bakim_onbellek['veri'] = d if isinstance(d, dict) else None
    d = _bakim_onbellek['veri']
    return d if d and d.get('acik') else None


def bakim_yaz(d):
    """Bakım durumunu diske yazar; d None ise bakımı kapatır."""
    try:
        if d is None:
            if os.path.exists(BAKIM_DOSYA):
                os.remove(BAKIM_DOSYA)
        else:
            tmp = f'{BAKIM_DOSYA}.part'
            with io.open(tmp, 'w', encoding='utf-8') as f:
                json.dump(d, f, ensure_ascii=False)
            os.replace(tmp, BAKIM_DOSYA)
    finally:
        _bakim_onbellek['mtime'] = _bakim_onbellek['veri'] = None
    return d


def korumali_yedekler():
    """Bakım öncesi alınmış, otomatik temizliğe takılmayan kopyalar."""
    if not os.path.isdir(KORUMALI_DIR):
        return []
    out = []
    for f in glob.glob(os.path.join(KORUMALI_DIR, 'bakim-*.db')):
        try:
            st = os.stat(f)
        except OSError:
            continue
        out.append({'name': os.path.basename(f), 'size': st.st_size,
                    'mtime': datetime.fromtimestamp(st.st_mtime).strftime('%Y-%m-%d %H:%M')})
    out.sort(key=lambda x: x['name'], reverse=True)
    return out


def bakim_yedegi_al():
    """Bakım öncesi güvenlik kopyası alır. (yol, hata) döner."""
    try:
        os.makedirs(KORUMALI_DIR, exist_ok=True)
        boyut = os.path.getsize(DB_PATH) if os.path.exists(DB_PATH) else 0
        d = disk_durumu()
        if d and d['free'] < boyut * 1.05 + BACKUP_MIN_FREE_BYTES:
            return None, ('Diskte güvenlik kopyası için yer yok '
                          f"(boş: {d['free'] // (1024 * 1024)} MB, gereken: "
                          f"{int(boyut * 1.05 + BACKUP_MIN_FREE_BYTES) // (1024 * 1024)} MB)")
        hedef = os.path.join(KORUMALI_DIR,
                             f"bakim-{datetime.now().strftime('%Y-%m-%d_%H%M')}.db")
        backup_db(hedef)
        return hedef, None
    except Exception as e:
        return None, str(e)


def backup_db(dest_path=None):
    """Veritabanının tutarlı bir kopyasını alır ve dosya yolunu döner.

    Dosya kopyalamak yerine SQLite'ın online backup API'si kullanılıyor:
    başka bir işlem yazarken bile bütünlüğü bozulmamış bir kopya üretir.
    Kopya önce geçici ada yazılıp sonra os.replace ile taşınır; böylece
    yarım kalmış bir dosya asla nihai adı almaz (yedek sanılmaz).
    """
    os.makedirs(BACKUP_DIR, exist_ok=True)
    dest = dest_path or os.path.join(
        BACKUP_DIR, f"{BACKUP_PREFIX}{datetime.now().strftime('%Y-%m-%d')}.db")
    # Geçici ad her çağrıda benzersiz: aynı anda çalışan iki yedekleme
    # (arka plan döngüsü + elle indirme) birbirinin dosyasına dokunmasın
    tmp = f'{dest}.{os.getpid()}.{secrets.token_hex(4)}.part'
    src = sqlite3.connect(DB_PATH, timeout=20.0)
    try:
        dst = sqlite3.connect(tmp)
        try:
            # pages/sleep: yedek parça parça alınır ve aralarda kilit bırakılır.
            # Tek seferde kopyalamak 19 MB'da saniyelerce kilit tutuyor ve o
            # sırada gelen saha kayıtları hata alıyordu.
            src.backup(dst, pages=256, sleep=0.01)
        finally:
            dst.close()
    except Exception:
        # Yarım dosyayı bırakma: her başarısız deneme diskte çöp biriktirip
        # sonunda diski dolduruyordu (9 Eyl 2026).
        try:
            os.remove(tmp)
        except OSError:
            pass
        raise
    finally:
        src.close()
    os.replace(tmp, dest)
    return dest


def disk_durumu():
    """Yedek dizininin bulunduğu birimin doluluk durumu."""
    import shutil
    try:
        hedef = BACKUP_DIR if os.path.isdir(BACKUP_DIR) else (os.path.dirname(os.path.abspath(DB_PATH)) or '.')
        t, k, b = shutil.disk_usage(hedef)
        return {'total': t, 'used': k, 'free': b,
                'pct': round(k * 100.0 / t, 1) if t else 0}
    except Exception:
        return None


def list_backups():
    """Mevcut yedekleri yeniden eskiye sıralı döner."""
    if not os.path.isdir(BACKUP_DIR):
        return []
    out = []
    for f in glob.glob(os.path.join(BACKUP_DIR, f'{BACKUP_PREFIX}*.db')):
        try:
            st = os.stat(f)
        except OSError:
            continue
        out.append({
            'name':  os.path.basename(f),
            'size':  st.st_size,
            'mtime': datetime.fromtimestamp(st.st_mtime).strftime('%Y-%m-%d %H:%M'),
        })
    out.sort(key=lambda x: x['name'], reverse=True)
    return out


def prune_backups():
    """Kademeli + boyut bütçeli saklama.

    Önce hangi yedeklerin tutulacağına karar verilir (son BACKUP_DAILY_DAYS
    gün her gün + öncesinden haftada bir örnek), sonra toplam boyut bütçeyi
    aşıyorsa en eskiden başlanarak kırpılır. En yeni yedek her hâlükârda
    korunur.
    """
    dosyalar = sorted(glob.glob(os.path.join(BACKUP_DIR, f'{BACKUP_PREFIX}*.db')), reverse=True)
    if not dosyalar:
        return 0

    def _tarih(yol):
        ad = os.path.basename(yol)[len(BACKUP_PREFIX):-3]
        try:
            return datetime.strptime(ad[:10], '%Y-%m-%d')
        except ValueError:
            return None

    bugun = datetime.now()
    tutulacak, haftalik = [], set()
    for f in dosyalar:
        t = _tarih(f)
        if t is None:
            continue
        yas = (bugun - t).days
        if yas <= BACKUP_DAILY_DAYS:
            tutulacak.append(f)
        else:
            # Her ISO haftasından yalnızca bir örnek
            anahtar = t.isocalendar()[:2]
            if anahtar not in haftalik and len(haftalik) < BACKUP_WEEKLY_KEEP:
                haftalik.add(anahtar)
                tutulacak.append(f)

    if dosyalar[0] not in tutulacak:      # en yeni daima kalır
        tutulacak.insert(0, dosyalar[0])

    # Bütçe: en yeniden başlayarak ekle, sığmayanı ele
    butce, sonKume = 0, []
    for f in tutulacak:
        try:
            b = os.path.getsize(f)
        except OSError:
            continue
        if sonKume and butce + b > BACKUP_BUDGET_BYTES:
            continue
        butce += b
        sonKume.append(f)

    silinen = 0
    for f in dosyalar:
        if f in sonKume:
            continue
        try:
            os.remove(f)
            silinen += 1
        except OSError:
            pass
    return silinen


def _part_temizle():
    """Yarım kalmış yedek artıklarını siler.

    Yedekleme başarısız olduğunda .part dosyası diskte kalıyordu; saatlik
    döngü her denemede bir tane daha bırakıp diski dolduruyordu.
    """
    n = 0
    for f in glob.glob(os.path.join(BACKUP_DIR, '*.part')):
        try:
            os.remove(f); n += 1
        except OSError:
            pass
    return n


def _backup_loop():
    """Günde bir kez yedek alır.

    Cron yerine kendi kendini toparlayan bir döngü: her saat "bugünün yedeği
    var mı" diye bakar. Sunucu yeniden başlasa ya da bir süre kapalı kalsa
    bile açılışta eksik yedeği tamamlar. Aynı gün için ikinci kez çalışmaz,
    bu yüzden birden fazla worker'da da güvenli.
    """
    while True:
        try:
            today = os.path.join(
                BACKUP_DIR, f"{BACKUP_PREFIX}{datetime.now().strftime('%Y-%m-%d')}.db")
            if not os.path.exists(today):
                _part_temizle()          # önceki başarısız denemelerin artıkları
                prune_backups()          # yer aç, sonra al
                d = disk_durumu()
                if d and d['free'] < BACKUP_MIN_FREE_BYTES:
                    # Yedek almak uğruna uygulamayı yazamaz hale getirme
                    print(f'[BACKUP] ATLANDI — diskte yer yok '
                          f'({d["free"]/1024/1024:.0f} MB bos)', flush=True)
                else:
                    backup_db(today)
                    n = prune_backups()
                    print(f'[BACKUP] {os.path.basename(today)} alindi'
                          + (f', {n} eski yedek silindi' if n else ''), flush=True)
        except Exception as e:
            print(f'[BACKUP] hata: {e}', flush=True)
            _part_temizle()
        # Fotoğraf sıkıştırma — yedekten SONRA, böylece işlem öncesi hal
        # her zaman bir yedekte duruyor olur. Günde bir kez.
        try:
            _photo_compact_daily()
        except Exception as e:
            print(f'[FOTO] hata: {e}', flush=True)
        time.sleep(3600)


def _photo_compact_daily():
    """Günde bir kez fotoğraf sıkıştırma geçişi yapar.

    Son çalışma tarihi app_settings'te tutulur; sunucu gün içinde defalarca
    yeniden başlasa da iş bir kez çalışır.
    """
    bugun = datetime.now().strftime('%Y-%m-%d')
    conn = get_db()
    row = conn.execute("SELECT value FROM app_settings WHERE key='photo_compact_last'").fetchone()
    conn.close()
    if row and row['value'] == bugun:
        return
    islenen, kazanc = compact_photos()
    conn = get_db()
    conn.execute("INSERT OR REPLACE INTO app_settings (key,value) VALUES ('photo_compact_last',?)", (bugun,))
    conn.commit()
    conn.close()
    if islenen:
        print(f'[FOTO] {islenen} fotograf sikistirildi, {kazanc/1024/1024:.1f} MB kazanildi', flush=True)
        # BLOB küçülse de SQLite dosyası kendiliğinden küçülmez. VACUUM boş
        # alanı geri verir ama TÜM veritabanını kilitler; sahadan kayıt
        # gelirken bu hata ürettiği için otomatik çalıştırılmıyor.
        # Yerine artımlı boşaltma: kilit tutmadan, parça parça.
        if kazanc > 5 * 1024 * 1024:
            try:
                c = get_db()
                c.execute('PRAGMA incremental_vacuum')
                c.execute('PRAGMA wal_checkpoint(TRUNCATE)')
                c.close()
                print('[FOTO] alan geri verildi', flush=True)
            except Exception as e:
                print(f'[FOTO] alan geri verme hatasi: {e}', flush=True)


# ─── FOTOĞRAF SIKIŞTIRMA ───────────────────────────────────────────────
# Telefondan gelen kareler 4000x3000 / 6 MB olabiliyor ve veritabanının
# neredeyse tamamını fotoğraflar kaplıyor. İki kademe uygulanıyor:
#   1) Yükleme anında  → 1920px / q85  (~9 kat küçülme, belge değeri korunur)
#   2) 30 gün sonra    → 1280px / q70  (~3.5 kat daha, arşiv kalitesi)
PHOTO_UPLOAD_MAX_PX      = 1920
PHOTO_UPLOAD_QUALITY     = 85
PHOTO_ARCHIVE_MAX_PX     = 1280
PHOTO_ARCHIVE_QUALITY    = 70
PHOTO_ARCHIVE_AFTER_DAYS = 30
PHOTO_LEVELS = {
    'upload':  (PHOTO_UPLOAD_MAX_PX,  PHOTO_UPLOAD_QUALITY),
    'archive': (PHOTO_ARCHIVE_MAX_PX, PHOTO_ARCHIVE_QUALITY),
}


def compress_image(data, max_px, quality):
    """Görseli küçültüp JPEG olarak kodlar. (yeni_bytes, mime) döner.

    İşlenemeyen ya da küçültmenin dosyayı büyüttüğü durumlarda (None, None)
    döner — çağıran taraf orijinali olduğu gibi saklar. Kayıpsız bir işlem
    değil, bu yüzden asla "daha kötü"ye gidilmesine izin verilmiyor.
    """
    if not data:
        return None, None
    try:
        from PIL import Image, ImageOps
    except ImportError:
        return None, None
    try:
        im = Image.open(io.BytesIO(data))
        im.load()
        # Telefon fotoğrafları yönü EXIF'te taşır; yeniden kodlarken EXIF
        # düşeceği için önce fiilen döndürülmeli, yoksa yan yatar.
        im = ImageOps.exif_transpose(im)
        if im.mode not in ('RGB', 'L'):
            im = im.convert('RGB')
        im.thumbnail((max_px, max_px), Image.LANCZOS)   # yalnızca küçültür
        buf = io.BytesIO()
        im.save(buf, 'JPEG', quality=quality, optimize=True, progressive=True)
        out = buf.getvalue()
    except Exception:
        return None, None
    if not out or len(out) >= len(data):
        return None, None          # kazanç yoksa dokunma
    return out, 'image/jpeg'


def _photo_target_level(date_str):
    """Bir fotoğrafın tarihine göre olması gereken sıkıştırma kademesi."""
    try:
        d = datetime.strptime((date_str or '')[:10], '%Y-%m-%d')
    except ValueError:
        return 'upload'
    yas = (datetime.now() - d).days
    return 'archive' if yas >= PHOTO_ARCHIVE_AFTER_DAYS else 'upload'


def compact_photos(limit=500):
    """Sıkıştırılması gereken fotoğrafları işler; (adet, kazanılan_bayt) döner.

    Hem geriye dönük tamamlama hem günlük arşivleme bu tek geçişle yapılır:
    her fotoğrafın olması gereken kademesi tarihinden hesaplanır, zaten o
    kademede olan atlanır. Böylece iş tekrar tekrar çalışsa da kalite
    sürekli düşmez.
    """
    conn = get_db()
    rows = conn.execute(
        """SELECT id, date, LENGTH(photo) sz, compress_level
           FROM site_photos
           WHERE photo IS NOT NULL AND COALESCE(compress_level,'') != 'archive'
           ORDER BY LENGTH(photo) DESC LIMIT ?""", (limit,)
    ).fetchall()
    islenen = kazanc = 0
    for r in rows:
        hedef = _photo_target_level(r['date'])
        if (r['compress_level'] or '') == hedef:
            continue
        blob = conn.execute('SELECT photo FROM site_photos WHERE id=?', (r['id'],)).fetchone()
        if not blob or not blob['photo']:
            continue
        mx, q = PHOTO_LEVELS[hedef]
        yeni, mime = compress_image(blob['photo'], mx, q)
        if yeni is None:
            # Küçültülemedi (ör. zaten küçük) — tekrar denenmesin diye işaretle
            conn.execute('UPDATE site_photos SET compress_level=? WHERE id=?', (hedef, r['id']))
            continue
        eski_sz = len(blob['photo'])
        conn.execute(
            """UPDATE site_photos
               SET photo=?, mime=?, compress_level=?,
                   orig_size=CASE WHEN COALESCE(orig_size,0)=0 THEN ? ELSE orig_size END
               WHERE id=?""",
            (yeni, mime, hedef, eski_sz, r['id']))
        islenen += 1
        kazanc  += eski_sz - len(yeni)
        # Küçük gruplar hâlinde yaz: tek büyük işlem, blob'lar yüzünden
        # uzun sürüyor ve o sırada gelen saha kayıtlarını kilitliyordu.
        if islenen % 5 == 0:
            conn.commit()
    conn.commit()
    conn.close()
    return islenen, kazanc


AVAILABLE_MODULES = ['puantaj', 'muhasebe', 'beton', 'makine', 'depo', 'tutanak', 'extra_works', 'issues', 'meetings', 'fotograf', 'kolon', 'punch']
REPORT_SUMMARY_OPTIONS = ['tasks', 'shipments', 'finance', 'puantaj', 'muhasebe', 'beton', 'makine', 'depo', 'tutanak', 'extra_works', 'issues', 'meetings', 'fotograf', 'kolon']

REPORT_MODULE_LABELS = {
    'tasks': 'Montaj',
    'shipments': 'Sevkiyat',
    'finance': 'Finans',
    'puantaj': 'Puantaj',
    'muhasebe': 'Muhasebe',
    'beton': 'Beton',
    'makine': 'Makine',
    'depo': 'Depo',
    'tutanak': 'Tutanak',
    'extra_works': 'Ekstra İşler',
    'issues':      'Konu Takibi',
    'meetings':    'Toplantı Notları',
    'fotograf':    'Saha Fotoğrafları',
    'kolon':       'Harita',
}

DEFAULT_PUANTAJ_CATEGORIES = [
    ('Beden İşçisi',   1),
    ('Formen',         2),
    ('Mühendis',       3),
    ('Operatör',       4),
    ('İdari Personel', 5),
]

DEFAULT_MUHASEBE_CATEGORIES = [
    ('Mutfak & Yiyecek',    1),
    ('Araç & Yakıt',        2),
    ('Malzeme & Sarf',      3),
    ('Kırtasiye & Ofis',    4),
    ('İşçilik (Gündelik)',  5),
    ('Ekipman & Kiralama',  6),
    ('Diğer',               7),
]

DEFAULT_MAKINE_CATEGORIES = [
    ('Kepçe (JCB / Lastikli)', 1),
    ('Ekskavatör',             2),
    ('Rok Makinası',           3),
    ('Silindir / Kompaktör',   4),
    ('Vinç',                   5),
    ('Forklift',               6),
    ('Greyder',                7),
    ('Beton Mikseri',          8),
    ('Diğer',                  9),
]

DEFAULT_DEPO_SITE_ITEMS = [
    ('Kazık / Kolon',  'adet', 'site'),
    ('Panel',         'adet', 'site'),
    ('İnvertör',      'adet', 'site'),
    ('Kablo',         'm',    'site'),
    ('Ray / Profil',  'm',    'site'),
]

DEFAULT_DEPO_GENERAL_ITEMS = [
    ('Baret',                 'adet',  'general'),
    ('Emniyet Ayakkabısı',    'çift',  'general'),
    ('Yansıtıcı Yelek',       'adet',  'general'),
    ('Çalışma Eldiveni',      'çift',  'general'),
    ('Emniyet Gözlüğü',       'adet',  'general'),
    ('Sabun',                 'adet',  'general'),
    ('Tuvalet Kağıdı',        'rulo',  'general'),
]

WORK_SECTIONS = [
    {'id': 'insaat',   'label': 'İnşaat İşleri',  'color': '#3B82F6'},
    {'id': 'elektrik', 'label': 'Elektrik İşleri', 'color': '#8B5CF6'},
]

DEFAULT_WORK_ITEMS = [
    # İnşaat İşleri
    ('insaat',   'Ön Kolon Montajı',     'adet', 0),
    ('insaat',   'Arka Kolon Montajı',   'adet', 0),
    ('insaat',   'Tam Sehpa Kolon',      'adet', 0),
    ('insaat',   'Tam Sehpa Kiriş',      'adet', 0),
    ('insaat',   'Tam Sehpa Aşık',       'adet', 0),
    ('insaat',   'Kiriş Montajı',        'adet', 0),
    ('insaat',   'Aşık Montajı',         'adet', 0),
    ('insaat',   'Panel Montajı',        'adet', 0),
    ('insaat',   'Payanda Montajı',      'adet', 0),
    ('insaat',   'Rüzgarlık Montajı',    'adet', 0),
    # Elektrik İşleri
    ('elektrik', 'DC Kablo Çekimi',                  'metre', 0),
    ('elektrik', 'AC Kablo Çekimi',                  'metre', 0),
    ('elektrik', 'OG Kablo Çekimi',                  'metre', 0),
    ('elektrik', 'Trafo ve Köşk İçi Bağlantılar',   'checkbox', 0),
    ('elektrik', 'İnverter Bağlantıları',            'checkbox', 0),
    ('elektrik', 'DC Box Bağlantıları',              'checkbox', 0),
    ('elektrik', 'SCADA ve Haberleşme Bağlantısı',  'checkbox', 0),
    ('elektrik', 'CCTV ve Kamera',                   'checkbox', 0),
    ('elektrik', 'Manhole ve Aydınlatma Direği Montajı', 'adet', 0),
    ('elektrik', 'Topraklama',                       'checkbox', 0),
    ('elektrik', 'Stringleme',                       'checkbox', 0),
    ('elektrik', 'ENH Hattı Yapımı',                 'metre', 0),
    ('elektrik', 'Kazı',                             'metre', 0),
]

# Tracker sistemler için farklı İnşaat iş kalemleri (elektrik/scada aynı kalır)
_TRACKER_INSAAT = [
    ('insaat', 'Rok Delgisi',                  'adet', 0),
    ('insaat', 'Kolon Montajı',                'adet', 0),
    ('insaat', 'Tork Tüp Montajı',             'adet', 0),
    ('insaat', 'Tam Sehpa Kolon Montajı',      'adet', 0),
    ('insaat', 'Tam Sehpa Tork Tüp Montajı',   'adet', 0),
    ('insaat', 'Module Rail Montajı',          'adet', 0),
    ('insaat', 'Supplemental Rail Montajı',    'adet', 0),
    ('insaat', 'Kolon Perçini',                'adet', 0),
    ('insaat', 'Tork Tüp Perçini',             'adet', 0),
    ('insaat', 'Panel Montajı',                'adet', 0),
]

# ── Tracker montaj ağırlıkları ───────────────────────────────────────────
# Ana kalem bazında ağırlık; her ana kalem kendi alt başlıklarının
# ortalamasıdır. 'Tam Sehpa ...' kalemleri BİLEREK dışarıda: onlar zaten
# yapılan montajın kaçının tam masa ettiğini gösteren türev başlıklar,
# ağırlığa katılırsa mükerrer sayım olur.
MONTAJ_WEIGHT_GROUPS = {
    'tracker': [
        ('Kolon Montajı',            0.50, ['rokdelgisi', 'kolonmontaji']),
        ('Üst Yapı Mekanik Montajı', 0.30, ['torktupmontaji', 'modulerailmontaji',
                                            'torktuppercini', 'kolonpercini']),
        ('Panel Montajı',            0.20, ['panelmontaji']),
    ],
}

# ── "Sahada kalan" için malzeme kaynağı ──────────────────────────────────
# Her montaj kaleminin sahaya gelen malzemesi hangi BOM kaleminden okunur:
#   cat    → o kategorideki tüm kalemlerin sevkiyat toplamı
#   codes  → belirtilen parça kodlarının sevkiyat toplamı
#   panels → saha parametrelerindeki toplam panel sayısı
MONTAJ_MATERIAL_SOURCE = {
    'tracker': {
        'rokdelgisi':        {'cat': 'Piers'},
        'kolonmontaji':      {'cat': 'Piers'},
        'torktupmontaji':    {'cat': 'Torque Tubes'},
        'modulerailmontaji': {'codes': ['25187', '25061', '23866']},
        'torktuppercini':    {'codes': ['5070', '5245']},
        'kolonpercini':      {'codes': ['50857']},
        'panelmontaji':      {'panels': True},
    },
}


def montaj_varsayilan_agirliklar(system_type, section_id, item_adlari):
    """{index: ağırlık} — bölüm içinde toplamı 100.

    Tracker sahalarda İnşaat bölümü MONTAJ_WEIGHT_GROUPS'tan türetilir (grup
    ağırlığı, gruptaki mevcut kalemlere eşit bölünür): eski hesabın birebir
    aynısı. Diğer bölümlerde kalemler eşit paylaşır. 'Tam Sehpa …' gibi türev
    kalemler gruplarda olmadığı için 0 alır (mükerrer sayım olmasın).
    """
    n = len(item_adlari)
    if not n:
        return {}
    stype = str(system_type or '').lower()
    gruplar = MONTAJ_WEIGHT_GROUPS.get('tracker') if stype.startswith('track') else None
    if gruplar and section_id == 'insaat':
        normlu = [norm_tr(ad) for ad in item_adlari]
        agirlik = {i: 0.0 for i in range(n)}
        toplam_grup = 0.0
        for _etiket, w, anahtarlar in gruplar:
            idx = [i for i, k in enumerate(normlu) if k in anahtarlar]
            if not idx:
                continue
            toplam_grup += w
            for i in idx:
                agirlik[i] += w * 100.0 / len(idx)
        if toplam_grup > 0:
            # Eksik grupların payı dağıtılır → toplam yine 100
            olcek = 100.0 / (toplam_grup * 100.0)
            return {i: round(v * olcek, 4) for i, v in agirlik.items()}
    pay = round(100.0 / n, 4)
    return {i: pay for i in range(n)}


def work_items_for(system_type):
    """Saha tipine göre varsayılan iş kalemleri (tracker → farklı İnşaat listesi)."""
    if str(system_type or '').lower().startswith('track'):
        non_insaat = [w for w in DEFAULT_WORK_ITEMS if w[0] != 'insaat']
        return _TRACKER_INSAAT + non_insaat
    return DEFAULT_WORK_ITEMS

# GES sahalarında kullanılan tipik elektrik malzemeleri — yeni sahalara
# 'Elektrik' kategorisinde varsayılan BOM kalemi olarak eklenir.
# Kullanıcı silebilir / yenisini ekleyebilir.
DEFAULT_BOM_ELEKTRIK = [
    # (part_code, material_name, unit)
    ('', 'DC Solar Kablo 4mm²',          'metre'),
    ('', 'DC Solar Kablo 6mm²',          'metre'),
    ('', 'AC Kablo (NYY)',               'metre'),
    ('', 'OG Kablo (Orta Gerilim)',      'metre'),
    ('', 'MC4 Konnektör',                'adet'),
    ('', 'DC Combiner Box (String Box)', 'adet'),
    ('', 'İnverter',                     'adet'),
    ('', 'Trafo',                        'adet'),
    ('', 'AG Dağıtım Panosu',            'adet'),
    ('', 'Topraklama Kablosu (Bakır)',   'metre'),
    ('', 'Topraklama Çubuğu',            'adet'),
    ('', 'Kablo Taşıma Tavası',          'metre'),
    ('', 'Spiral Boru (Flexible)',       'metre'),
    ('', 'SPD (Parafudr)',               'adet'),
]

# Montaj iş kalemi → BOM malzeme adı eşleştirme (sahaya gelen miktarı hesabı).
# Bir montaj kalemi BOM'da birden fazla "tip"e karşılık gelebilir (ör. Ön Kolon
# TİP-1/2/3). Anahtarlar norm_tr ile (küçük, ASCII, boşluksuz) eşleştirilir.
# Bağlantı elemanları (civata/somun vb.) yapısal kalemlere yanlış eşleşmesin —
# bunlar BOM'da on binlerce adet olur, montaj kalemiyle karıştırılırsa hesap bozulur.
_FASTENER_EXC = ['civata', 'somun', 'rondela', 'pul', 'clamp', 'klemp', 'vida',
                 'bolt', 'nut', 'washer', 'din']
MONTAJ_BOM_MAP = {
    'onkolonmontaji':   {'inc': ['onkolon', 'onayak', 'frontpile'],   'exc': ['dcbox'] + _FASTENER_EXC},
    'arkakolonmontaji': {'inc': ['arkakolon', 'arkaayak', 'rearpile'], 'exc': ['dcbox'] + _FASTENER_EXC},
    'kirismontaji':     {'inc': ['kiris', 'girder'],              'exc': ['arabaglanti', 'connector', 'baglanti', 'dcbox'] + _FASTENER_EXC},
    'asikmontaji':      {'inc': ['asik', 'acik', 'purlin'],       'exc': ['arabaglanti', 'baglanti', 'connector', 'dcbox'] + _FASTENER_EXC},
    'panelmontaji':     {'inc': ['panel', 'modul', 'modül'],      'exc': ['tutucu'] + _FASTENER_EXC},
    'payandamontaji':   {'inc': ['payanda', 'strut'],             'exc': _FASTENER_EXC},
    'ruzgarlikmontaji': {'inc': ['ruzgar', 'windbreaker'],        'exc': _FASTENER_EXC},
    # Elektrik
    'dckablocekimi':    {'inc': ['dckablo', 'solarkablo', 'dcsolar'], 'exc': []},
    'ackablocekimi':    {'inc': ['ackablo', 'agkablo', 'nyy'],     'exc': []},
    'ogkablocekimi':    {'inc': ['ogkablo', 'ortagerilim'],       'exc': []},
}

# ─── DB ────────────────────────────────────────────────────────────────

def get_db():
    # busy_timeout: yedekleme/VACUUM gibi uzun işler sürerken yazma isteği
    # hemen hata vermek yerine bekler. Varsayılan 5 sn yetmiyordu; 19 MB'lık
    # bir yedek alınırken gelen kayıtlar "database is locked" ile düşüyordu.
    conn = sqlite3.connect(DB_PATH, timeout=20.0)
    conn.row_factory = sqlite3.Row
    conn.execute("PRAGMA foreign_keys = ON")
    conn.execute("PRAGMA busy_timeout = 20000")
    return conn


def _wal_ac():
    """Veritabanını WAL kipine alır (kalıcı ayardır, bir kez yeter).

    Varsayılan 'delete' kipinde okuyan ve yazan birbirini kilitler; arka
    plandaki yedekleme ve fotoğraf sıkıştırma işleri sürerken sahadan gelen
    kayıtlar hata alıyordu. WAL'de okumalar yazmayı engellemez.
    """
    try:
        conn = sqlite3.connect(DB_PATH, timeout=20.0)
        kip = conn.execute("PRAGMA journal_mode = WAL").fetchone()[0]
        conn.execute("PRAGMA synchronous = NORMAL")   # WAL ile güvenli ve hızlı
        conn.close()
        print(f'[DB] journal_mode = {kip}', flush=True)
        return kip
    except Exception as e:
        # Bazı dosya sistemleri WAL desteklemez; uygulama yine çalışır
        print(f'[DB] WAL acilamadi: {e}', flush=True)
        return None

def init_db():
    conn = get_db()
    conn.executescript('''
        CREATE TABLE IF NOT EXISTS sites (
            id          INTEGER PRIMARY KEY AUTOINCREMENT,
            name        TEXT    NOT NULL,
            capacity_mw REAL    DEFAULT 0,
            location    TEXT    DEFAULT '',
            start_date  TEXT    DEFAULT '',
            company     TEXT    DEFAULT '',
            system_type TEXT    DEFAULT 'fixed',
            created_at  TEXT    DEFAULT (datetime('now','localtime'))
        );
        CREATE TABLE IF NOT EXISTS users (
            id            INTEGER PRIMARY KEY AUTOINCREMENT,
            username      TEXT    UNIQUE NOT NULL,
            password_hash TEXT    NOT NULL,
            full_name     TEXT    DEFAULT '',
            role          TEXT    DEFAULT 'custom',
            is_admin      INTEGER DEFAULT 0,
            permissions   TEXT    DEFAULT '{}',
            site_ids      TEXT    DEFAULT 'all',
            is_active     INTEGER DEFAULT 1,
            created_at    TEXT    DEFAULT (datetime('now','localtime'))
        );
        CREATE TABLE IF NOT EXISTS app_settings (
            key   TEXT PRIMARY KEY,
            value TEXT
        );
        CREATE TABLE IF NOT EXISTS work_items (
            id           INTEGER PRIMARY KEY AUTOINCREMENT,
            site_id      INTEGER NOT NULL,
            section_id   TEXT    NOT NULL,
            item_name    TEXT    NOT NULL,
            item_type    TEXT    DEFAULT 'adet',
            planned_qty  REAL    DEFAULT 0,
            actual_qty   REAL    DEFAULT 0,
            FOREIGN KEY (site_id) REFERENCES sites(id) ON DELETE CASCADE
        );
        CREATE TABLE IF NOT EXISTS bom_items (
            id            INTEGER PRIMARY KEY AUTOINCREMENT,
            site_id       INTEGER NOT NULL,
            part_code     TEXT    DEFAULT '',
            category      TEXT    DEFAULT '',
            material_name TEXT    NOT NULL,
            unit          TEXT    DEFAULT 'adet',
            planned_qty   REAL    DEFAULT 0,
            planned_ton   REAL    DEFAULT 0,
            FOREIGN KEY (site_id) REFERENCES sites(id) ON DELETE CASCADE
        );
        CREATE TABLE IF NOT EXISTS shipments (
            id           INTEGER PRIMARY KEY AUTOINCREMENT,
            site_id      INTEGER NOT NULL,
            bom_item_id  INTEGER NOT NULL,
            date         TEXT    NOT NULL,
            quantity     REAL    DEFAULT 0,
            quantity_ton REAL    DEFAULT 0,
            waybill_no   TEXT    DEFAULT '',
            plate        TEXT    DEFAULT '',
            notes        TEXT    DEFAULT '',
            FOREIGN KEY (site_id)     REFERENCES sites(id)     ON DELETE CASCADE,
            FOREIGN KEY (bom_item_id) REFERENCES bom_items(id) ON DELETE CASCADE
        );
        CREATE TABLE IF NOT EXISTS daily_reports (
            id          INTEGER PRIMARY KEY AUTOINCREMENT,
            site_id     INTEGER NOT NULL,
            report_date TEXT    NOT NULL,
            title       TEXT    DEFAULT '',
            footings    INTEGER DEFAULT 0,
            ag_cable    REAL    DEFAULT 0,
            og_cable    REAL    DEFAULT 0,
            workers     INTEGER DEFAULT 0,
            foremen     INTEGER DEFAULT 0,
            notes       TEXT    DEFAULT '',
            weather     TEXT    DEFAULT '',
            worked      INTEGER DEFAULT 1,
            no_work_reason TEXT DEFAULT '',
            work_start  TEXT    DEFAULT '',
            work_end    TEXT    DEFAULT '',
            selected_modules TEXT DEFAULT '[]',
            FOREIGN KEY (site_id) REFERENCES sites(id) ON DELETE CASCADE
        );
        CREATE TABLE IF NOT EXISTS daily_materials (
            id          INTEGER PRIMARY KEY AUTOINCREMENT,
            report_id   INTEGER NOT NULL,
            bom_item_id INTEGER NOT NULL,
            quantity    REAL    DEFAULT 0,
            FOREIGN KEY (report_id)   REFERENCES daily_reports(id) ON DELETE CASCADE,
            FOREIGN KEY (bom_item_id) REFERENCES bom_items(id)     ON DELETE CASCADE
        );
    ''')
    conn.commit()
    conn.close()

def migrate_db():
    conn = get_db()
    # bom_items sütun migrasyonu
    bom_cols = [r[1] for r in conn.execute("PRAGMA table_info(bom_items)").fetchall()]
    if 'part_code' not in bom_cols:
        conn.execute("ALTER TABLE bom_items ADD COLUMN part_code TEXT DEFAULT ''")
    if 'category' not in bom_cols:
        conn.execute("ALTER TABLE bom_items ADD COLUMN category TEXT DEFAULT ''")
    # work_items tablosu yoksa oluştur
    tables = [r[0] for r in conn.execute("SELECT name FROM sqlite_master WHERE type='table'").fetchall()]
    if 'work_items' not in tables:
        conn.execute('''
            CREATE TABLE work_items (
                id          INTEGER PRIMARY KEY AUTOINCREMENT,
                site_id     INTEGER NOT NULL,
                section_id  TEXT    NOT NULL,
                item_name   TEXT    NOT NULL,
                item_type   TEXT    DEFAULT 'adet',
                planned_qty REAL    DEFAULT 0,
                actual_qty  REAL    DEFAULT 0,
                FOREIGN KEY (site_id) REFERENCES sites(id) ON DELETE CASCADE
            )''')
    # Finans tabloları
    if 'site_finance' not in tables:
        conn.execute('''
            CREATE TABLE site_finance (
                id          INTEGER PRIMARY KEY AUTOINCREMENT,
                site_id     INTEGER UNIQUE NOT NULL,
                client_rate REAL    DEFAULT 0,
                sub_rate    REAL    DEFAULT 0,
                currency    TEXT    DEFAULT 'USD',
                FOREIGN KEY (site_id) REFERENCES sites(id) ON DELETE CASCADE
            )''')
    if 'subcontractors' not in tables:
        conn.execute('''
            CREATE TABLE subcontractors (
                id          INTEGER PRIMARY KEY AUTOINCREMENT,
                site_id     INTEGER NOT NULL,
                name        TEXT    NOT NULL,
                price_type  TEXT    DEFAULT 'per_mwp',
                unit        TEXT    DEFAULT '',
                total_qty   REAL    DEFAULT 0,
                rate        REAL    DEFAULT 0,
                currency    TEXT    DEFAULT 'USD',
                FOREIGN KEY (site_id) REFERENCES sites(id) ON DELETE CASCADE
            )''')
    if 'finance_payments' not in tables:
        conn.execute('''
            CREATE TABLE finance_payments (
                id                INTEGER PRIMARY KEY AUTOINCREMENT,
                site_id           INTEGER NOT NULL,
                payment_type      TEXT    NOT NULL,
                subcontractor_id  INTEGER DEFAULT NULL,
                amount            REAL    DEFAULT 0,
                date              TEXT    NOT NULL,
                notes             TEXT    DEFAULT '',
                created_at        TEXT    DEFAULT (datetime('now','localtime')),
                FOREIGN KEY (site_id) REFERENCES sites(id) ON DELETE CASCADE
            )''')
    else:
        # Migration: subcontractor_id sütunu
        fp_cols = [r[1] for r in conn.execute("PRAGMA table_info(finance_payments)").fetchall()]
        if 'subcontractor_id' not in fp_cols:
            conn.execute("ALTER TABLE finance_payments ADD COLUMN subcontractor_id INTEGER DEFAULT NULL")
    # Modül tabloları
    if 'site_modules' not in tables:
        conn.execute('''
            CREATE TABLE site_modules (
                id          INTEGER PRIMARY KEY AUTOINCREMENT,
                site_id     INTEGER NOT NULL,
                module_name TEXT    NOT NULL,
                enabled     INTEGER DEFAULT 0,
                UNIQUE(site_id, module_name),
                FOREIGN KEY (site_id) REFERENCES sites(id) ON DELETE CASCADE
            )''')
    if 'puantaj_categories' not in tables:
        conn.execute('''
            CREATE TABLE puantaj_categories (
                id         INTEGER PRIMARY KEY AUTOINCREMENT,
                site_id    INTEGER NOT NULL,
                name       TEXT    NOT NULL,
                sort_order INTEGER DEFAULT 0,
                FOREIGN KEY (site_id) REFERENCES sites(id) ON DELETE CASCADE
            )''')
    if 'beton_entries' not in tables:
        conn.execute('''
            CREATE TABLE beton_entries (
                id              INTEGER PRIMARY KEY AUTOINCREMENT,
                site_id         INTEGER NOT NULL,
                date            TEXT    NOT NULL,
                m3              REAL    DEFAULT 0,
                ordered_m3      REAL    DEFAULT 0,
                concrete_class  TEXT    DEFAULT '',
                plant           TEXT    DEFAULT '',
                requested_by    TEXT    DEFAULT '',
                irsaliye_no     TEXT    DEFAULT '',
                plaka           TEXT    DEFAULT '',
                kullanim        TEXT    DEFAULT '',
                slump_cm        REAL,
                slump_ok        INTEGER,
                sample_taken    INTEGER DEFAULT 0,
                notes           TEXT    DEFAULT '',
                created_at      TEXT    DEFAULT (datetime('now','localtime')),
                FOREIGN KEY (site_id) REFERENCES sites(id) ON DELETE CASCADE
            )''')
    if 'muhasebe_categories' not in tables:
        conn.execute('''
            CREATE TABLE muhasebe_categories (
                id         INTEGER PRIMARY KEY AUTOINCREMENT,
                site_id    INTEGER NOT NULL,
                name       TEXT    NOT NULL,
                sort_order INTEGER DEFAULT 0,
                FOREIGN KEY (site_id) REFERENCES sites(id) ON DELETE CASCADE
            )''')
    if 'muhasebe_entries' not in tables:
        conn.execute('''
            CREATE TABLE muhasebe_entries (
                id          INTEGER PRIMARY KEY AUTOINCREMENT,
                site_id     INTEGER NOT NULL,
                date        TEXT    NOT NULL,
                category_id INTEGER NOT NULL,
                description TEXT    DEFAULT '',
                amount      REAL    DEFAULT 0,
                created_at  TEXT    DEFAULT (datetime('now','localtime')),
                FOREIGN KEY (site_id)     REFERENCES sites(id)               ON DELETE CASCADE,
                FOREIGN KEY (category_id) REFERENCES muhasebe_categories(id)  ON DELETE CASCADE
            )''')
    if 'puantaj_entries' not in tables:
        conn.execute('''
            CREATE TABLE puantaj_entries (
                id          INTEGER PRIMARY KEY AUTOINCREMENT,
                site_id     INTEGER NOT NULL,
                date        TEXT    NOT NULL,
                entity_type TEXT    NOT NULL,
                entity_id   INTEGER NOT NULL DEFAULT 0,
                category_id INTEGER NOT NULL,
                count       INTEGER DEFAULT 0,
                UNIQUE(site_id, date, entity_type, entity_id, category_id),
                FOREIGN KEY (site_id)     REFERENCES sites(id)             ON DELETE CASCADE,
                FOREIGN KEY (category_id) REFERENCES puantaj_categories(id) ON DELETE CASCADE
            )''')
    if 'puantaj_persons' not in tables:
        conn.execute('''
            CREATE TABLE puantaj_persons (
                id              INTEGER PRIMARY KEY AUTOINCREMENT,
                site_id         INTEGER NOT NULL,
                entity_type     TEXT    NOT NULL DEFAULT 'own',
                entity_id       INTEGER NOT NULL DEFAULT 0,
                category_id     INTEGER,
                full_name       TEXT    NOT NULL,
                tc_no           TEXT    DEFAULT '',
                hire_date       TEXT    DEFAULT '',
                leave_date      TEXT    DEFAULT '',
                role            TEXT    DEFAULT '',
                iban            TEXT    DEFAULT '',
                phone           TEXT    DEFAULT '',
                monthly_salary  REAL    DEFAULT 0,
                currency        TEXT    DEFAULT 'TRY',
                active          INTEGER DEFAULT 1,
                created_at      TEXT    DEFAULT (datetime('now','localtime')),
                FOREIGN KEY (site_id)     REFERENCES sites(id)              ON DELETE CASCADE,
                FOREIGN KEY (category_id) REFERENCES puantaj_categories(id) ON DELETE SET NULL
            )''')
    if 'puantaj_person_days' not in tables:
        conn.execute('''
            CREATE TABLE puantaj_person_days (
                id              INTEGER PRIMARY KEY AUTOINCREMENT,
                site_id         INTEGER NOT NULL,
                person_id       INTEGER NOT NULL,
                date            TEXT    NOT NULL,
                status          TEXT    NOT NULL DEFAULT 'absent',
                overtime_hours  REAL    DEFAULT 0,
                notes           TEXT    DEFAULT '',
                UNIQUE(person_id, date),
                FOREIGN KEY (site_id)   REFERENCES sites(id)             ON DELETE CASCADE,
                FOREIGN KEY (person_id) REFERENCES puantaj_persons(id)   ON DELETE CASCADE
            )''')
    if 'depo_items' not in tables:
        conn.execute('''
            CREATE TABLE depo_items (
                id         INTEGER PRIMARY KEY AUTOINCREMENT,
                site_id    INTEGER NOT NULL,
                name       TEXT    NOT NULL,
                unit       TEXT    DEFAULT 'adet',
                item_type  TEXT    DEFAULT 'general',
                min_stock  REAL    DEFAULT 0,
                created_at TEXT    DEFAULT (datetime('now','localtime')),
                FOREIGN KEY (site_id) REFERENCES sites(id) ON DELETE CASCADE
            )''')
    if 'depo_transactions' not in tables:
        conn.execute('''
            CREATE TABLE depo_transactions (
                id             INTEGER PRIMARY KEY AUTOINCREMENT,
                site_id        INTEGER NOT NULL,
                item_id        INTEGER NOT NULL,
                quantity       REAL    NOT NULL,
                notes          TEXT    DEFAULT '',
                date           TEXT    NOT NULL,
                receipt_no     TEXT    DEFAULT '',
                receipt_photo  BLOB,
                receipt_mime   TEXT    DEFAULT '',
                created_at     TEXT    DEFAULT (datetime('now','localtime')),
                FOREIGN KEY (site_id) REFERENCES sites(id) ON DELETE CASCADE,
                FOREIGN KEY (item_id) REFERENCES depo_items(id) ON DELETE CASCADE
            )''')
    if 'daily_summaries' not in tables:
        conn.execute('''
            CREATE TABLE daily_summaries (
                id         INTEGER PRIMARY KEY AUTOINCREMENT,
                site_id    INTEGER NOT NULL,
                date       TEXT    NOT NULL,
                summary    TEXT    DEFAULT '',
                updated_at TEXT    DEFAULT (datetime('now','localtime')),
                UNIQUE(site_id, date),
                FOREIGN KEY (site_id) REFERENCES sites(id) ON DELETE CASCADE
            )''')
    if 'site_photos' not in tables:
        conn.execute('''
            CREATE TABLE site_photos (
                id         INTEGER PRIMARY KEY AUTOINCREMENT,
                site_id    INTEGER NOT NULL,
                date       TEXT    NOT NULL,
                caption    TEXT    DEFAULT '',
                filename   TEXT    DEFAULT '',
                photo      BLOB,
                mime       TEXT    DEFAULT '',
                sort_order INTEGER DEFAULT 0,
                created_at TEXT    DEFAULT (datetime('now','localtime')),
                FOREIGN KEY (site_id) REFERENCES sites(id) ON DELETE CASCADE
            )''')
    # ── Kolon Takibi v2: saha haritası (deneme modülü) ───────────────
    # Kareli ızgara: sütun = tracker yeri, satır = kolon sırası; trackerlar dikey.
    # Kolon konumu türetilir (gx, gy + sira) → tracker taşınınca kolonun kimliği
    # ve durumu korunur. Mevcut tablolara dokunmaz.
    if 'harita_tipleri' not in tables:
        conn.execute("""
            CREATE TABLE harita_tipleri (
                id          INTEGER PRIMARY KEY AUTOINCREMENT,
                site_id     INTEGER NOT NULL,
                ad          TEXT    NOT NULL,
                ayak_sayisi INTEGER NOT NULL,
                renk        TEXT    DEFAULT '',
                sira        INTEGER DEFAULT 0,
                FOREIGN KEY (site_id) REFERENCES sites(id) ON DELETE CASCADE
            )""")
    if 'harita_bolgeleri' not in tables:
        conn.execute("""
            CREATE TABLE harita_bolgeleri (
                id               INTEGER PRIMARY KEY AUTOINCREMENT,
                site_id          INTEGER NOT NULL,
                tur              TEXT    NOT NULL DEFAULT 'section',
                ad               TEXT    NOT NULL,
                x INTEGER NOT NULL, y INTEGER NOT NULL,
                w INTEGER NOT NULL, h INTEGER NOT NULL,
                satir_etiketleri TEXT    DEFAULT '',
                FOREIGN KEY (site_id) REFERENCES sites(id) ON DELETE CASCADE
            )""")
    if 'harita_trackerlari' not in tables:
        conn.execute("""
            CREATE TABLE harita_trackerlari (
                id      INTEGER PRIMARY KEY AUTOINCREMENT,
                site_id INTEGER NOT NULL,
                tip_id  INTEGER NOT NULL,
                no      TEXT    DEFAULT '',
                gx INTEGER NOT NULL, gy INTEGER NOT NULL,
                FOREIGN KEY (site_id) REFERENCES sites(id) ON DELETE CASCADE,
                FOREIGN KEY (tip_id) REFERENCES harita_tipleri(id)
            )""")
        conn.execute("CREATE INDEX IF NOT EXISTS ix_harita_trackerlari_site ON harita_trackerlari(site_id)")
    if 'harita_kolonlari' not in tables:
        conn.execute("""
            CREATE TABLE harita_kolonlari (
                id            INTEGER PRIMARY KEY AUTOINCREMENT,
                site_id       INTEGER NOT NULL,
                tracker_id    INTEGER NOT NULL,
                sira          INTEGER NOT NULL,
                durum         TEXT    DEFAULT 'bekliyor',
                revize_sayisi INTEGER DEFAULT 0,
                revize_notu   TEXT    DEFAULT '',
                updated_at    TEXT,
                updated_by    INTEGER,
                FOREIGN KEY (site_id) REFERENCES sites(id) ON DELETE CASCADE,
                FOREIGN KEY (tracker_id) REFERENCES harita_trackerlari(id) ON DELETE CASCADE
            )""")
        conn.execute("CREATE INDEX IF NOT EXISTS ix_harita_kolonlari_tracker ON harita_kolonlari(site_id, tracker_id)")
    if 'punch_items' not in tables:
        # FieldPunch: montaj hatası / uygunsuzluk takibi. Konu Takibi'nden
        # ayrıdır — orası işin akışıyla ilgili konular (termin, sevkiyat
        # gecikmesi), burası sahada görülen fiziksel hatalar.
        conn.execute("""
            CREATE TABLE punch_items (
                id           INTEGER PRIMARY KEY AUTOINCREMENT,
                site_id      INTEGER NOT NULL,
                no           INTEGER NOT NULL DEFAULT 0,
                blok         TEXT    DEFAULT '',
                section      TEXT    DEFAULT '',
                sira         TEXT    DEFAULT '',
                kolon        TEXT    DEFAULT '',
                kategori     TEXT    DEFAULT '',
                aciklama     TEXT    DEFAULT '',
                durum        TEXT    DEFAULT 'acik',
                acan         TEXT    DEFAULT '',
                acilis       TEXT    DEFAULT '',
                duzelten     TEXT    DEFAULT '',
                duzeltme     TEXT    DEFAULT '',
                duzeltme_notu TEXT   DEFAULT '',
                client_id    TEXT    DEFAULT '',
                created_at   TEXT    DEFAULT (datetime('now','localtime')),
                FOREIGN KEY (site_id) REFERENCES sites(id) ON DELETE CASCADE
            )""")
        conn.execute('CREATE INDEX IF NOT EXISTS ix_punch_site ON punch_items(site_id, durum)')
        conn.execute("CREATE UNIQUE INDEX IF NOT EXISTS ix_punch_client ON punch_items(site_id, client_id) "
                     "WHERE client_id IS NOT NULL AND client_id != ''")
    if 'punch_photos' not in tables:
        conn.execute("""
            CREATE TABLE punch_photos (
                id         INTEGER PRIMARY KEY AUTOINCREMENT,
                punch_id   INTEGER NOT NULL,
                site_id    INTEGER NOT NULL,
                tur        TEXT    DEFAULT 'hata',
                photo      BLOB,
                mime       TEXT    DEFAULT '',
                created_at TEXT    DEFAULT (datetime('now','localtime')),
                FOREIGN KEY (site_id)  REFERENCES sites(id)       ON DELETE CASCADE,
                FOREIGN KEY (punch_id) REFERENCES punch_items(id) ON DELETE CASCADE
            )""")
        conn.execute('CREATE INDEX IF NOT EXISTS ix_punch_photo ON punch_photos(punch_id)')
    if 'punch_kategorileri' not in tables:
        conn.execute("""
            CREATE TABLE punch_kategorileri (
                id      INTEGER PRIMARY KEY AUTOINCREMENT,
                site_id INTEGER NOT NULL,
                ad      TEXT    NOT NULL,
                sira    INTEGER DEFAULT 0,
                UNIQUE(site_id, ad),
                FOREIGN KEY (site_id) REFERENCES sites(id) ON DELETE CASCADE
            )""")
    if 'bom_kategori_sira' not in tables:
        conn.execute("""
            CREATE TABLE bom_kategori_sira (
                site_id  INTEGER NOT NULL,
                category TEXT    NOT NULL,
                sira     INTEGER NOT NULL DEFAULT 0,
                PRIMARY KEY (site_id, category),
                FOREIGN KEY (site_id) REFERENCES sites(id) ON DELETE CASCADE
            )""")
    if 'harita_montaj_bagi' not in tables:
        conn.execute("""
            CREATE TABLE harita_montaj_bagi (
                site_id      INTEGER PRIMARY KEY,
                work_item_id INTEGER NOT NULL,
                created_at   TEXT DEFAULT (datetime('now','localtime')),
                FOREIGN KEY (site_id) REFERENCES sites(id) ON DELETE CASCADE,
                FOREIGN KEY (work_item_id) REFERENCES work_items(id) ON DELETE CASCADE
            )""")
    if 'harita_islemleri' not in tables:
        conn.execute("""
            CREATE TABLE harita_islemleri (
                id          INTEGER PRIMARY KEY AUTOINCREMENT,
                site_id     INTEGER NOT NULL,
                client_id   TEXT    DEFAULT '',
                durum       TEXT,
                kolon_ids   TEXT,
                onceki      TEXT,
                revize_notu TEXT    DEFAULT '',
                zaman       TEXT,
                geri_alindi INTEGER DEFAULT 0,
                user_id     INTEGER,
                created_at  TEXT    DEFAULT (datetime('now','localtime')),
                FOREIGN KEY (site_id) REFERENCES sites(id) ON DELETE CASCADE
            )""")
        # Offline kuyruktan tekrar gönderimde aynı işlem iki kez günlüğe girmesin
        conn.execute("CREATE UNIQUE INDEX IF NOT EXISTS ix_harita_islemleri_client "
                     "ON harita_islemleri(site_id, client_id) WHERE client_id IS NOT NULL AND client_id != ''")
    if 'makine_categories' not in tables:
        conn.execute('''
            CREATE TABLE makine_categories (
                id         INTEGER PRIMARY KEY AUTOINCREMENT,
                site_id    INTEGER NOT NULL,
                name       TEXT    NOT NULL,
                sort_order INTEGER DEFAULT 0,
                FOREIGN KEY (site_id) REFERENCES sites(id) ON DELETE CASCADE
            )''')
    if 'makine_entries' not in tables:
        conn.execute('''
            CREATE TABLE makine_entries (
                id          INTEGER PRIMARY KEY AUTOINCREMENT,
                site_id     INTEGER NOT NULL,
                date        TEXT    NOT NULL,
                category_id INTEGER NOT NULL,
                adet        INTEGER NOT NULL DEFAULT 1,
                saat        REAL,
                notes       TEXT    DEFAULT '',
                created_at  TEXT    DEFAULT (datetime('now','localtime')),
                FOREIGN KEY (site_id)     REFERENCES sites(id)           ON DELETE CASCADE,
                FOREIGN KEY (category_id) REFERENCES makine_categories(id) ON DELETE CASCADE
            )''')
    if 'tutanak_entries' not in tables:
        conn.execute('''
            CREATE TABLE tutanak_entries (
                id          INTEGER PRIMARY KEY AUTOINCREMENT,
                site_id     INTEGER NOT NULL,
                yazi_no     TEXT    DEFAULT '',
                date        TEXT    DEFAULT '',
                company     TEXT    DEFAULT '',
                subject     TEXT    NOT NULL,
                decision    TEXT    DEFAULT '',
                notes       TEXT    DEFAULT '',
                created_at  TEXT    DEFAULT (datetime('now','localtime')),
                FOREIGN KEY (site_id) REFERENCES sites(id) ON DELETE CASCADE
            )''')
    if 'tutanak_attachments' not in tables:
        conn.execute('''
            CREATE TABLE tutanak_attachments (
                id          INTEGER PRIMARY KEY AUTOINCREMENT,
                tutanak_id  INTEGER NOT NULL,
                filename    TEXT    NOT NULL,
                mimetype    TEXT    DEFAULT 'application/octet-stream',
                file_data   BLOB    NOT NULL,
                file_size   INTEGER DEFAULT 0,
                created_at  TEXT    DEFAULT (datetime('now','localtime')),
                FOREIGN KEY (tutanak_id) REFERENCES tutanak_entries(id) ON DELETE CASCADE
            )''')
    if 'issues' not in tables:
        conn.execute('''
            CREATE TABLE issues (
                id              INTEGER PRIMARY KEY AUTOINCREMENT,
                site_id         INTEGER NOT NULL,
                priority        TEXT    DEFAULT 'normal',
                status          TEXT    DEFAULT 'open',
                title           TEXT    NOT NULL,
                description     TEXT    DEFAULT '',
                assignee        TEXT    DEFAULT '',
                opened_date     TEXT    DEFAULT '',
                target_date     TEXT    DEFAULT '',
                closed_date     TEXT    DEFAULT '',
                notes           TEXT    DEFAULT '',
                created_at      TEXT    DEFAULT (datetime('now','localtime')),
                FOREIGN KEY (site_id) REFERENCES sites(id) ON DELETE CASCADE
            )''')
    if 'meetings' not in tables:
        conn.execute('''
            CREATE TABLE meetings (
                id              INTEGER PRIMARY KEY AUTOINCREMENT,
                site_id         INTEGER NOT NULL,
                date            TEXT    NOT NULL,
                title           TEXT    DEFAULT '',
                participants    TEXT    DEFAULT '',
                location        TEXT    DEFAULT '',
                summary         TEXT    DEFAULT '',
                created_at      TEXT    DEFAULT (datetime('now','localtime')),
                FOREIGN KEY (site_id) REFERENCES sites(id) ON DELETE CASCADE
            )''')
    if 'meeting_notes' not in tables:
        conn.execute('''
            CREATE TABLE meeting_notes (
                id              INTEGER PRIMARY KEY AUTOINCREMENT,
                meeting_id      INTEGER NOT NULL,
                issue_id        INTEGER,
                note            TEXT    DEFAULT '',
                created_at      TEXT    DEFAULT (datetime('now','localtime')),
                FOREIGN KEY (meeting_id) REFERENCES meetings(id) ON DELETE CASCADE,
                FOREIGN KEY (issue_id)   REFERENCES issues(id)   ON DELETE SET NULL
            )''')
    if 'extra_works' not in tables:
        conn.execute('''
            CREATE TABLE extra_works (
                id              INTEGER PRIMARY KEY AUTOINCREMENT,
                site_id         INTEGER NOT NULL,
                date            TEXT    NOT NULL,
                work_type       TEXT    NOT NULL,
                application_qty REAL    DEFAULT 0,
                manpower_days   REAL    DEFAULT 0,
                notes           TEXT    DEFAULT '',
                created_at      TEXT    DEFAULT (datetime('now','localtime')),
                FOREIGN KEY (site_id) REFERENCES sites(id) ON DELETE CASCADE
            )''')
    if 'production_log' not in tables:
        conn.execute('''
            CREATE TABLE production_log (
                id            INTEGER PRIMARY KEY AUTOINCREMENT,
                site_id       INTEGER NOT NULL,
                work_item_id  INTEGER NOT NULL,
                date          TEXT    NOT NULL,
                quantity      REAL    DEFAULT 0,
                notes         TEXT    DEFAULT '',
                created_at    TEXT    DEFAULT (datetime('now','localtime')),
                FOREIGN KEY (site_id)      REFERENCES sites(id)      ON DELETE CASCADE,
                FOREIGN KEY (work_item_id) REFERENCES work_items(id) ON DELETE CASCADE
            )''')
    if 'site_parameters' not in tables:
        conn.execute('''
            CREATE TABLE site_parameters (
                id                       INTEGER PRIMARY KEY AUTOINCREMENT,
                site_id                  INTEGER UNIQUE NOT NULL,
                panel_model              TEXT    DEFAULT '',
                panel_length_mm          REAL,
                panel_width_mm           REAL,
                panel_thickness_mm       REAL,
                panel_power_wp           REAL,
                tilt_angle               REAL,
                panel_under_height_mm    REAL,
                ground_below_mm          REAL,
                front_rear_distance_mm   REAL,
                sehpa_type               TEXT    DEFAULT '',
                sehpa_count              INTEGER DEFAULT 0,
                foot_count_per_sehpa     INTEGER DEFAULT 0,
                girder_y_row             INTEGER DEFAULT 0,
                purlin_x_row             INTEGER DEFAULT 0,
                panels_per_sehpa         INTEGER DEFAULT 0,
                panels_horizontal        INTEGER DEFAULT 0,
                panels_vertical          INTEGER DEFAULT 0,
                total_panel_count        INTEGER DEFAULT 0,
                total_dc_power_kwp       REAL    DEFAULT 0,
                material_grade           TEXT    DEFAULT '',
                design_type              TEXT    DEFAULT '',
                galvanize_rate           REAL    DEFAULT 0.05,
                notes                    TEXT    DEFAULT '',
                FOREIGN KEY (site_id) REFERENCES sites(id) ON DELETE CASCADE
            )''')
    if 'site_profiles' not in tables:
        conn.execute('''
            CREATE TABLE site_profiles (
                id                  INTEGER PRIMARY KEY AUTOINCREMENT,
                site_id             INTEGER NOT NULL,
                code                TEXT    DEFAULT '',
                name                TEXT    NOT NULL,
                profile_type        TEXT    DEFAULT '',
                height_mm           REAL    DEFAULT 0,
                width_mm            REAL    DEFAULT 0,
                inner_mm            REAL,
                thickness_mm        REAL    DEFAULT 0,
                material            TEXT    DEFAULT '',
                unfolded_mm         REAL    DEFAULT 0,
                length_mm           REAL    DEFAULT 0,
                kg_per_unit         REAL    DEFAULT 0,
                count_per_sehpa     INTEGER DEFAULT 1,
                sort_order          INTEGER DEFAULT 0,
                FOREIGN KEY (site_id) REFERENCES sites(id) ON DELETE CASCADE
            )''')
    if 'makine_assets' not in tables:
        conn.execute('''
            CREATE TABLE makine_assets (
                id              INTEGER PRIMARY KEY AUTOINCREMENT,
                site_id         INTEGER NOT NULL,
                entity_type     TEXT    NOT NULL DEFAULT 'own',
                entity_id       INTEGER NOT NULL DEFAULT 0,
                category_id     INTEGER,
                name            TEXT    NOT NULL,
                model           TEXT    DEFAULT '',
                plate           TEXT    DEFAULT '',
                operator_name   TEXT    DEFAULT '',
                fuel_unit       TEXT    DEFAULT 'L',
                active          INTEGER DEFAULT 1,
                created_at      TEXT    DEFAULT (datetime('now','localtime')),
                FOREIGN KEY (site_id)     REFERENCES sites(id)             ON DELETE CASCADE,
                FOREIGN KEY (category_id) REFERENCES makine_categories(id) ON DELETE SET NULL
            )''')
    if 'makine_asset_days' not in tables:
        conn.execute('''
            CREATE TABLE makine_asset_days (
                id           INTEGER PRIMARY KEY AUTOINCREMENT,
                site_id      INTEGER NOT NULL,
                asset_id     INTEGER NOT NULL,
                date         TEXT    NOT NULL,
                status       TEXT    NOT NULL DEFAULT 'idle',
                day_part     TEXT    DEFAULT 'full',
                fuel_amount  REAL    DEFAULT 0,
                notes        TEXT    DEFAULT '',
                UNIQUE(asset_id, date),
                FOREIGN KEY (site_id)  REFERENCES sites(id)         ON DELETE CASCADE,
                FOREIGN KEY (asset_id) REFERENCES makine_assets(id) ON DELETE CASCADE
            )''')
    report_cols = [r[1] for r in conn.execute("PRAGMA table_info(daily_reports)").fetchall()]
    if 'weather' not in report_cols:
        conn.execute("ALTER TABLE daily_reports ADD COLUMN weather TEXT DEFAULT ''")
    if 'worked' not in report_cols:
        conn.execute("ALTER TABLE daily_reports ADD COLUMN worked INTEGER DEFAULT 1")
    if 'no_work_reason' not in report_cols:
        conn.execute("ALTER TABLE daily_reports ADD COLUMN no_work_reason TEXT DEFAULT ''")
    if 'work_start' not in report_cols:
        conn.execute("ALTER TABLE daily_reports ADD COLUMN work_start TEXT DEFAULT ''")
    if 'work_end' not in report_cols:
        conn.execute("ALTER TABLE daily_reports ADD COLUMN work_end TEXT DEFAULT ''")
    if 'selected_modules' not in report_cols:
        conn.execute("ALTER TABLE daily_reports ADD COLUMN selected_modules TEXT DEFAULT '[]'")
    # Sevkiyat ton kolonları migration
    bom_cols  = [r[1] for r in conn.execute("PRAGMA table_info(bom_items)").fetchall()]
    ship_cols = [r[1] for r in conn.execute("PRAGMA table_info(shipments)").fetchall()]
    if 'planned_ton' not in bom_cols:
        conn.execute("ALTER TABLE bom_items ADD COLUMN planned_ton REAL DEFAULT 0")
    if 'quantity_ton' not in ship_cols:
        conn.execute("ALTER TABLE shipments ADD COLUMN quantity_ton REAL DEFAULT 0")
    if 'plate' not in ship_cols:
        conn.execute("ALTER TABLE shipments ADD COLUMN plate TEXT DEFAULT ''")
    if 'waybill_no' not in ship_cols:
        conn.execute("ALTER TABLE shipments ADD COLUMN waybill_no TEXT DEFAULT ''")
    if 'shipment_no' not in ship_cols:
        conn.execute("ALTER TABLE shipments ADD COLUMN shipment_no INTEGER DEFAULT 0")
        # Mevcut sevkiyatlar için: aynı date+waybill+plate gruplarına sıralı no ata
        existing = conn.execute(
            '''SELECT id, site_id, date, waybill_no, plate
               FROM shipments ORDER BY site_id, date, id''').fetchall()
        seen = {}  # site_id -> {(date,waybill,plate): no}
        site_counter = {}
        for r in existing:
            sid = r['site_id']
            key = (r['date'], r['waybill_no'] or '', r['plate'] or '')
            if sid not in seen:
                seen[sid] = {}
                site_counter[sid] = 0
            if key not in seen[sid]:
                site_counter[sid] += 1
                seen[sid][key] = site_counter[sid]
            conn.execute('UPDATE shipments SET shipment_no=? WHERE id=?', (seen[sid][key], r['id']))

    # Makine asset & day yeni alanları
    mak_a_cols = [r[1] for r in conn.execute("PRAGMA table_info(makine_assets)").fetchall()]
    punch_cols = [r[1] for r in conn.execute('PRAGMA table_info(punch_items)').fetchall()]
    if 'kolon_id' not in punch_cols:
        # Haritadan seçilen kolonun kimliği: konum metinleri değişse de
        # kaydın haritadaki yeri kaybolmasın.
        conn.execute('ALTER TABLE punch_items ADD COLUMN kolon_id INTEGER')
    bom_cols = [r[1] for r in conn.execute('PRAGMA table_info(bom_items)').fetchall()]
    if 'sort_order' not in bom_cols:
        # Rapordaki ve sevkiyat ekranındaki kalem sırası kullanıcı tarafından
        # belirlenebilsin (kategori içi sıra).
        conn.execute('ALTER TABLE bom_items ADD COLUMN sort_order INTEGER DEFAULT 0')
    if 'arrival_date' not in mak_a_cols:
        conn.execute("ALTER TABLE makine_assets ADD COLUMN arrival_date TEXT DEFAULT ''")
    if 'departure_date' not in mak_a_cols:
        conn.execute("ALTER TABLE makine_assets ADD COLUMN departure_date TEXT DEFAULT ''")
    mak_d_cols = [r[1] for r in conn.execute("PRAGMA table_info(makine_asset_days)").fetchall()]
    if 'overtime_hours' not in mak_d_cols:
        conn.execute("ALTER TABLE makine_asset_days ADD COLUMN overtime_hours REAL DEFAULT 0")
    if 'downtime_hours' not in mak_d_cols:
        conn.execute("ALTER TABLE makine_asset_days ADD COLUMN downtime_hours REAL DEFAULT 0")
    if 'downtime_reason' not in mak_d_cols:
        conn.execute("ALTER TABLE makine_asset_days ADD COLUMN downtime_reason TEXT DEFAULT ''")

    # Beton tablosu yeni alanlar
    beton_cols = [r[1] for r in conn.execute("PRAGMA table_info(beton_entries)").fetchall()]
    for col, sql in [
        ('ordered_m3',     'REAL DEFAULT 0'),
        ('concrete_class', "TEXT DEFAULT ''"),
        ('plant',          "TEXT DEFAULT ''"),
        ('requested_by',   "TEXT DEFAULT ''"),
        ('slump_cm',       'REAL'),
        ('slump_ok',       'INTEGER'),
        ('sample_taken',   'INTEGER DEFAULT 0'),
    ]:
        if col not in beton_cols:
            conn.execute(f"ALTER TABLE beton_entries ADD COLUMN {col} {sql}")

    # Mevcut sahalara 'Elektrik' kategorisi BOM kalemlerini bir kez ekle
    # İş kalemi sıralaması sahaya göre yönetiliyor (her işveren farklı sıra
    # isteyebiliyor). Mevcut kayıtlar bugünkü sıralarını korusun diye bir kez
    # numaralanır; sıralanmamış (0) kalemler eskisi gibi ekleme sırasına düşer.
    conn.execute('''CREATE TABLE IF NOT EXISTS work_section_weights (
                        site_id    INTEGER NOT NULL,
                        section_id TEXT    NOT NULL,
                        weight     REAL    DEFAULT 0,
                        PRIMARY KEY (site_id, section_id)
                    )''')
    wi_cols = [r[1] for r in conn.execute("PRAGMA table_info(work_items)").fetchall()]
    if 'weight' not in wi_cols:
        # Pursantaj: bölüm içinde toplamı 100. Mevcut sahalara bugünkü
        # hesabın aynısını veren değerler yazılır (yüzdeler değişmesin).
        conn.execute("ALTER TABLE work_items ADD COLUMN weight REAL DEFAULT 0")
        for s in conn.execute('SELECT id, system_type FROM sites').fetchall():
            bolumler = {}
            # sort_order göçü daha aşağıda; burada id sırası yeterli
            for r in conn.execute('SELECT id, section_id, item_name FROM work_items '
                                  'WHERE site_id=? ORDER BY section_id, id', (s[0],)):
                bolumler.setdefault(r[1], []).append((r[0], r[2]))
            for sec, kalemler in bolumler.items():
                agirlik = montaj_varsayilan_agirliklar(s[1], sec, [k[1] for k in kalemler])
                conn.executemany('UPDATE work_items SET weight=? WHERE id=?',
                                 [(agirlik.get(i, 0.0), kalemler[i][0]) for i in range(len(kalemler))])
    if 'sort_order' not in wi_cols:
        conn.execute("ALTER TABLE work_items ADD COLUMN sort_order INTEGER DEFAULT 0")
        sira = {}
        for r in conn.execute('SELECT id, site_id, section_id FROM work_items '
                              'ORDER BY site_id, section_id, id').fetchall():
            anahtar = (r[1], r[2])
            sira[anahtar] = sira.get(anahtar, 0) + 1
            conn.execute('UPDATE work_items SET sort_order=? WHERE id=?', (sira[anahtar], r[0]))

    site_cols = [r[1] for r in conn.execute("PRAGMA table_info(sites)").fetchall()]
    if 'elektrik_seeded' not in site_cols:
        conn.execute("ALTER TABLE sites ADD COLUMN elektrik_seeded INTEGER DEFAULT 0")
    if 'site_manager' not in site_cols:
        conn.execute("ALTER TABLE sites ADD COLUMN site_manager TEXT DEFAULT ''")

    # Günlük imalat kaydında kimin yazdığı ve (offline için) istemci kimliği
    pl_cols = [r[1] for r in conn.execute("PRAGMA table_info(production_log)").fetchall()]
    if pl_cols:
        if 'user_id' not in pl_cols:
            conn.execute("ALTER TABLE production_log ADD COLUMN user_id INTEGER")
        if 'client_id' not in pl_cols:
            conn.execute("ALTER TABLE production_log ADD COLUMN client_id TEXT DEFAULT ''")

    # Kopya koruması — kuyruktaki kayıt tekrar gönderilirse ikinci kez
    # eklenmesin. İstek sunucuya ulaşıp işlendiği hâlde yanıtı yolda
    # kaybolduğunda kayıt kuyrukta kalıp yeniden gönderiliyor; bu sütun
    # olmadan arıza/beton/fotoğraf/depo kayıtları kopyalanırdı.
    for _t in ('issues', 'beton_entries', 'site_photos', 'depo_transactions'):
        _cols = [r[1] for r in conn.execute(f"PRAGMA table_info({_t})").fetchall()]
        if not _cols:
            continue
        if 'client_id' not in _cols:
            conn.execute(f"ALTER TABLE {_t} ADD COLUMN client_id TEXT DEFAULT ''")
        # Kısmi benzersiz indeks: eş zamanlı iki istek yarışırsa da korur.
        # client_id boş olan eski kayıtlar indeksin dışında kalır.
        conn.execute(
            f"CREATE UNIQUE INDEX IF NOT EXISTS ix_{_t}_client "
            f"ON {_t}(site_id, client_id) WHERE client_id IS NOT NULL AND client_id != ''")

    # Fotoğraf sıkıştırma durumu
    photo_cols = [r[1] for r in conn.execute("PRAGMA table_info(site_photos)").fetchall()]
    if photo_cols:
        if 'compress_level' not in photo_cols:
            conn.execute("ALTER TABLE site_photos ADD COLUMN compress_level TEXT DEFAULT ''")
        if 'orig_size' not in photo_cols:
            conn.execute("ALTER TABLE site_photos ADD COLUMN orig_size INTEGER DEFAULT 0")
    for site_row in conn.execute('SELECT id FROM sites WHERE COALESCE(elektrik_seeded,0)=0').fetchall():
        sid = site_row[0]
        for (code, name, unit) in DEFAULT_BOM_ELEKTRIK:
            conn.execute(
                'INSERT INTO bom_items (site_id, part_code, category, material_name, unit, planned_qty) VALUES (?,?,?,?,?,0)',
                (sid, code, 'Elektrik', name, unit))
        conn.execute('UPDATE sites SET elektrik_seeded=1 WHERE id=?', (sid,))

    # Yeni varsayılan iş kalemleri — sadece SABİT (fixed) sahalar için eksik olanları ekle
    # (tracker sahaların İnşaat listesi farklı, bu fixed kalemleri onlara eklenmez)
    new_default_items = [
        ('insaat', 'Tam Sehpa Kolon', 'adet', 0),
        ('insaat', 'Tam Sehpa Kiriş', 'adet', 0),
        ('insaat', 'Tam Sehpa Aşık',  'adet', 0),
    ]
    for site_row in conn.execute("SELECT id FROM sites WHERE COALESCE(system_type,'fixed') != 'tracker'").fetchall():
        sid = site_row[0]
        existing = {r[0] for r in conn.execute(
            'SELECT item_name FROM work_items WHERE site_id=?', (sid,)
        ).fetchall()}
        for (sec_id, name, itype, qty) in new_default_items:
            if name not in existing:
                conn.execute(
                    'INSERT INTO work_items (site_id, section_id, item_name, item_type, planned_qty) VALUES (?,?,?,?,?)',
                    (sid, sec_id, name, itype, qty)
                )

    depo_tx_cols = [r[1] for r in conn.execute("PRAGMA table_info(depo_transactions)").fetchall()]
    if 'receipt_no' not in depo_tx_cols:
        conn.execute("ALTER TABLE depo_transactions ADD COLUMN receipt_no TEXT DEFAULT ''")
    if 'receipt_photo' not in depo_tx_cols:
        conn.execute("ALTER TABLE depo_transactions ADD COLUMN receipt_photo BLOB")
    if 'receipt_mime' not in depo_tx_cols:
        conn.execute("ALTER TABLE depo_transactions ADD COLUMN receipt_mime TEXT DEFAULT ''")
    # Sahalar arası transfer: iki sahada birer satır, ortak transfer_id ile
    # bağlı; karsi_site_id karşı taraftır. karsi_tur: '' normal hareket,
    # 'saha' sahalar arası transfer, 'fabrika' Fabrika Depo'ya iade (tek satır).
    if 'karsi_site_id' not in depo_tx_cols:
        conn.execute("ALTER TABLE depo_transactions ADD COLUMN karsi_site_id INTEGER")
    if 'karsi_tur' not in depo_tx_cols:
        conn.execute("ALTER TABLE depo_transactions ADD COLUMN karsi_tur TEXT DEFAULT ''")
        conn.execute("UPDATE depo_transactions SET karsi_tur='saha' WHERE karsi_site_id IS NOT NULL")
    if 'transfer_id' not in depo_tx_cols:
        conn.execute("ALTER TABLE depo_transactions ADD COLUMN transfer_id TEXT DEFAULT ''")
    if 'kullanici' not in depo_tx_cols:
        conn.execute("ALTER TABLE depo_transactions ADD COLUMN kullanici TEXT DEFAULT ''")
    conn.execute("CREATE INDEX IF NOT EXISTS ix_depo_tx_transfer ON depo_transactions(transfer_id) "
                 "WHERE transfer_id IS NOT NULL AND transfer_id != ''")
    # Sevkiyat (BOM) kalemine bağlı depo kalemi. Sevkiyatla gelen miktar
    # depoya kopyalanmaz, stokta shipments tablosundan okunur.
    # Masa (tracker) tipi başına panel sayısı — girilmezse 0, panel ilerlemesi
    # masa sayısıyla okunur (eski davranış).
    # Puantaj ayarları (saha başına). Varsayılanlar bugünkü hesabın aynısı:
    # aylık ücret / 30, çarpanlar 1, fazla mesai ücrete dahil değil.
    conn.execute('''CREATE TABLE IF NOT EXISTS puantaj_ayarlari (
                        site_id              INTEGER PRIMARY KEY,
                        maas_tipi            TEXT    DEFAULT 'aylik',
                        ay_gun_sayisi        REAL    DEFAULT 30,
                        haftalik_saat        REAL    DEFAULT 45,
                        gunluk_saat          REAL    DEFAULT 9,
                        hafta_sonu_gunleri   TEXT    DEFAULT '6,7',
                        hafta_sonu_carpani   REAL    DEFAULT 1,
                        resmi_tatil_carpani  REAL    DEFAULT 1,
                        yarim_gun_orani      REAL    DEFAULT 0.5,
                        fm_ucretli           INTEGER DEFAULT 0,
                        fm_carpani           REAL    DEFAULT 1.5,
                        fm_hafta_sonu_carpani REAL   DEFAULT 2,
                        fm_hafta_sonu_dahil  INTEGER DEFAULT 0,
                        para_birimi          TEXT    DEFAULT 'TRY'
                    )''')
    pp_cols = [r[1] for r in conn.execute("PRAGMA table_info(puantaj_persons)").fetchall()]
    if pp_cols and 'salary_type' not in pp_cols:
        # Boş = sahanın varsayılanı geçerli
        conn.execute("ALTER TABLE puantaj_persons ADD COLUMN salary_type TEXT DEFAULT ''")

    # Bölge üyeliği: tracker hangi blok/section'a ait. Boşsa geometriden
    # türetilir (eski haritalar), çapraz yerleşimde elle atanabilir.
    htr_cols = [r[1] for r in conn.execute("PRAGMA table_info(harita_trackerlari)").fetchall()]
    if htr_cols and 'blok_id' not in htr_cols:
        conn.execute("ALTER TABLE harita_trackerlari ADD COLUMN blok_id INTEGER")
    if htr_cols and 'section_id' not in htr_cols:
        conn.execute("ALTER TABLE harita_trackerlari ADD COLUMN section_id INTEGER")
    hbol_cols = [r[1] for r in conn.execute("PRAGMA table_info(harita_bolgeleri)").fetchall()]
    if hbol_cols and 'sekil' not in hbol_cols:
        conn.execute("ALTER TABLE harita_bolgeleri ADD COLUMN sekil TEXT DEFAULT 'dikdortgen'")
    if hbol_cols and 'harf_kaynak' not in hbol_cols:
        conn.execute("ALTER TABLE harita_bolgeleri ADD COLUMN harf_kaynak TEXT DEFAULT 'bolge'")

    tip_cols = [r[1] for r in conn.execute("PRAGMA table_info(harita_tipleri)").fetchall()]
    if tip_cols and 'panel_sayisi' not in tip_cols:
        conn.execute("ALTER TABLE harita_tipleri ADD COLUMN panel_sayisi INTEGER DEFAULT 0")

    depo_item_cols = [r[1] for r in conn.execute("PRAGMA table_info(depo_items)").fetchall()]
    if 'bom_item_id' not in depo_item_cols:
        conn.execute("ALTER TABLE depo_items ADD COLUMN bom_item_id INTEGER")
    if 'part_code' not in depo_item_cols:
        conn.execute("ALTER TABLE depo_items ADD COLUMN part_code TEXT DEFAULT ''")
    conn.execute("CREATE INDEX IF NOT EXISTS ix_depo_items_bom ON depo_items(site_id, bom_item_id)")

    # Saha sistem tipi (fixed / tracker)
    site_cols2 = [r[1] for r in conn.execute("PRAGMA table_info(sites)").fetchall()]
    if 'system_type' not in site_cols2:
        conn.execute("ALTER TABLE sites ADD COLUMN system_type TEXT DEFAULT 'fixed'")

    # Rapor başlığı/alıcı (günde birden çok rapor için)
    rep_cols = [r[1] for r in conn.execute("PRAGMA table_info(daily_reports)").fetchall()]
    if 'title' not in rep_cols:
        conn.execute("ALTER TABLE daily_reports ADD COLUMN title TEXT DEFAULT ''")

    # Tracker sahalara eksikse 'Panel Montajı' iş kalemini ekle (ağırlık tablosunda var)
    for trow in conn.execute("SELECT id FROM sites WHERE system_type='tracker'").fetchall():
        tsid = trow[0]
        has = conn.execute(
            "SELECT 1 FROM work_items WHERE site_id=? AND section_id='insaat' AND item_name='Panel Montajı'",
            (tsid,)).fetchone()
        if not has:
            conn.execute(
                "INSERT INTO work_items (site_id, section_id, item_name, item_type, planned_qty) "
                "VALUES (?,'insaat','Panel Montajı','adet',0)", (tsid,))

    # 'SCADA ve Test' bölümü kaldırıldı — kalemleri de temizle (idempotent).
    # production_log FK CASCADE ile birlikte silinir.
    conn.execute("DELETE FROM work_items WHERE section_id='scada'")

    # Terim güncellemesi: 'Ayak' → 'Kolon' (mevcut kayıtlar). Idempotent.
    # work_items'ta yalnız kolon (pier) kalemleri 'Ayak' içerir — 'Ayakkabı' vb. yok.
    conn.execute("UPDATE work_items SET item_name = REPLACE(item_name, 'Ayak', 'Kolon') WHERE item_name LIKE '%Ayak%'")
    conn.execute("UPDATE depo_items SET name = 'Kazık / Kolon' WHERE name = 'Kazık / Ayak'")

    # Mevcut tracker sahaların Montaj/İnşaat listesini tracker setine çevir (bir kez, flag'li)
    site_cols3 = [r[1] for r in conn.execute("PRAGMA table_info(sites)").fetchall()]
    if 'montaj_seed_v2' not in site_cols3:
        conn.execute("ALTER TABLE sites ADD COLUMN montaj_seed_v2 INTEGER DEFAULT 0")
    for row in conn.execute("SELECT id FROM sites WHERE system_type='tracker' AND COALESCE(montaj_seed_v2,0)=0").fetchall():
        tsid = row[0]
        # İnşaat kaleminde girilmiş ilerleme varsa DOKUNMA (veri kaybını önle)
        has_prog = conn.execute(
            "SELECT COUNT(*) FROM work_items WHERE site_id=? AND section_id='insaat' AND COALESCE(actual_qty,0)>0",
            (tsid,)).fetchone()[0]
        if has_prog == 0:
            # work_items silinince production_log FK CASCADE ile otomatik temizlenir
            conn.execute("DELETE FROM work_items WHERE site_id=? AND section_id='insaat'", (tsid,))
            for (sec_id, name, itype, qty) in _TRACKER_INSAAT:
                conn.execute("INSERT INTO work_items (site_id, section_id, item_name, item_type, planned_qty) VALUES (?,?,?,?,?)",
                             (tsid, sec_id, name, itype, qty))
        conn.execute("UPDATE sites SET montaj_seed_v2=1 WHERE id=?", (tsid,))

    # Tekrar eden iş kalemlerini temizle (Ayak→Kolon dönüşümü + varsayılan ekleme
    # sırasından oluşabilen çiftler). İlerlemesi (actual_qty) en yüksek kopya korunur.
    dups = conn.execute('''SELECT site_id, section_id, item_name FROM work_items
                           GROUP BY site_id, section_id, item_name HAVING COUNT(*) > 1''').fetchall()
    for d in dups:
        rows = conn.execute('''SELECT id FROM work_items
                               WHERE site_id=? AND section_id=? AND item_name=?
                               ORDER BY COALESCE(actual_qty,0) DESC, id ASC''',
                            (d['site_id'], d['section_id'], d['item_name'])).fetchall()
        for r in rows[1:]:
            conn.execute("DELETE FROM work_items WHERE id=?", (r['id'],))  # production_log CASCADE

    # Tracker sahalarda 'Tracker Parts' kovasındaki kalemleri adına göre yeniden grupla
    # (eski kodla yüklenmiş BOM'lar için). Idempotent: yalnız 'Tracker Parts' kovasına bakar,
    # ada göre özel gruba (Torque Tubes/Piers/Supplemental Rails) düşenleri taşır.
    try:
        tracker_sids = [r[0] for r in conn.execute("SELECT id FROM sites WHERE system_type='tracker'").fetchall()]
        for tsid in tracker_sids:
            rows = conn.execute(
                "SELECT id, material_name FROM bom_items WHERE site_id=? AND category='Tracker Parts'", (tsid,)
            ).fetchall()
            for bid, nm in rows:
                newcat = _tracker_cat_from_name(nm)
                if newcat != 'Tracker Parts':
                    conn.execute("UPDATE bom_items SET category=? WHERE id=?", (newcat, bid))
    except Exception:
        pass

    # Sehpa görseli için yatay/dikey panel sayısı
    sp_cols = [r[1] for r in conn.execute("PRAGMA table_info(site_parameters)").fetchall()]
    if 'panels_horizontal' not in sp_cols:
        conn.execute("ALTER TABLE site_parameters ADD COLUMN panels_horizontal INTEGER DEFAULT 0")
    if 'panels_vertical' not in sp_cols:
        conn.execute("ALTER TABLE site_parameters ADD COLUMN panels_vertical INTEGER DEFAULT 0")

    conn.commit()
    conn.close()

def parse_vergo_bom(file):
    """
    Vergo BOM Excel formatını otomatik tanı ve parse et.
    Döndürür: [{'part_code','material_name','category','unit','planned_qty'}] ya da None
    """
    try:
        xl = pd.read_excel(file, sheet_name=None, header=None)
    except Exception:
        return None

    bom_df = None
    header_row_idx = 1

    for sheet_name, df in xl.items():
        if any(k in sheet_name.lower() for k in ['dev', 'paramedic']):
            continue
        for ri in range(min(5, len(df))):
            row_vals = [str(v).strip().upper() for v in df.iloc[ri] if pd.notna(v)]
            if 'PARÇA KODU' in row_vals or 'PARCA KODU' in row_vals:
                bom_df = df
                header_row_idx = ri
                break
        if bom_df is not None:
            break

    if bom_df is None:
        return None

    df = bom_df
    header_row = df.iloc[header_row_idx]

    col_code = col_name = col_material = col_qty = None

    for i, val in enumerate(header_row):
        if not pd.notna(val):
            continue
        s = str(val).strip().upper()
        if 'PARÇA KODU' in s or 'PARCA KODU' in s:
            col_code = i
        elif 'PARÇA ADI' in s or 'PARCA ADI' in s:
            col_name = i
        elif s == 'MALZEME':
            col_material = i

    # "PROJEDE TOPLAM YAPILACAK ADET" genellikle row 0'da bulunur
    for ri in range(header_row_idx + 1):
        for i, val in enumerate(df.iloc[ri]):
            if pd.notna(val) and 'PROJEDE TOPLAM' in str(val).upper():
                col_qty = i
                break
        if col_qty is not None:
            break

    if col_name is None or col_qty is None:
        return None

    items = []
    for ri in range(header_row_idx + 1, len(df)):
        row = df.iloc[ri]

        name_val = row.iloc[col_name] if col_name < len(row) else None
        if not pd.notna(name_val) or str(name_val).strip() in ('', 'nan'):
            continue
        name = str(name_val).strip()

        code = ''
        if col_code is not None and col_code < len(row):
            cv = row.iloc[col_code]
            code = str(cv).strip() if pd.notna(cv) and str(cv).strip() != 'nan' else ''

        material = ''
        if col_material is not None and col_material < len(row):
            mv = row.iloc[col_material]
            material = str(mv).strip() if pd.notna(mv) and str(mv).strip() != 'nan' else ''

        try:
            qty = float(row.iloc[col_qty]) if col_qty < len(row) and pd.notna(row.iloc[col_qty]) else 0
        except Exception:
            qty = 0

        if qty == 0:
            continue

        category = 'Çelik Yapı' if code.upper().startswith('VP') else 'Bağlantı Elemanları'

        items.append({
            'part_code':     code,
            'material_name': name,
            'category':      category,
            'unit':          'adet',
            'planned_qty':   qty
        })

    return items if items else None


# Tracker (NEXTracker tarzı) BOM bölüm başlığı anahtar kelimeleri
_TRACKER_SECTION_KW = ['BOM', 'PART', 'PIER', 'RAIL', 'INVENTORY', 'SCOPE', 'TRACKER',
                       'MODULE', 'BUMPER', 'TORQUE', 'SLEW', 'DAMPER', 'MOTOR',
                       'STRUCTURE', 'SUPPLEMENT', 'TUBE']


def _tracker_is_section_title(t):
    s = str(t).strip()
    su = s.upper()
    if not s or len(s) > 45 or '_' in s:
        return False
    import re as _re
    if _re.search(r'\d{4,}', s):     # uzun sayı = proje no / kod, başlık değil
        return False
    return any(k in su for k in _TRACKER_SECTION_KW)


def _tracker_clean_cat(t):
    import re as _re
    t = _re.sub(r'\s*BOM\s*$', '', str(t).strip(), flags=_re.I)
    return t.strip(' -:.')


def _tracker_normalize_cat(title):
    """Bölüm başlığını 4 kanonik gruba indir: Torque Tubes / Piers / Supplemental Rails / Tracker Parts."""
    s = str(title or '').upper()
    if 'TORQUE' in s or 'TUBE' in s:
        return 'Torque Tubes'
    if 'PIER' in s:
        return 'Piers'
    if 'RAIL' in s or 'SUPPLEMENT' in s:
        return 'Supplemental Rails'
    return 'Tracker Parts'


def _tracker_map_cols(header_row):
    """Tracker BOM başlık satırını sütunlara eşle.
    NEXTracker sayfaları 'Item Name / Quantity / Total Quantity' kullanırken,
    Vergo kapsam sayfaları 'Selected / Qty / Qty + Spare' kullanabiliyor."""
    cm = {}
    name_rank = {}          # ad sütunu için öncelik (küçük = tercih edilen)
    for i, val in enumerate(header_row):
        if not pd.notna(val):
            continue
        s = str(val).strip().upper()
        if not s:
            continue
        squeezed = s.replace(' ', '')
        if 'VERGO PRODUCT CODE' in s:
            cm['vergo'] = i
        elif s in ('ITEM', 'ITEM NO', 'ITEM NO.', 'ITEM NUMBER', 'PART NO', 'PART NUMBER'):
            cm['item'] = i
        # ── ad sütunu: en açıklayıcı olan tercih edilir ──
        elif 'ITEM NAME' in s:
            name_rank[1] = i
        elif s.startswith('SELECTED'):
            name_rank[2] = i
        elif s.startswith('DESCRIPTION') or s.startswith('MATERIAL'):
            name_rank[3] = i
        # ── toplam (yedek dahil) ──
        elif 'TOTAL QUANTITY' in s or squeezed in ('QTY+SPARE', 'QTY+SPARES',
                                                   'QUANTITY+SPARE', 'TOTALQTY') or s == 'TOTAL':
            cm['total'] = i
        # ── miktar ──
        elif s.startswith('QUANTITY') or squeezed in ('QTY', 'ADET', 'MIKTAR'):
            cm['qty'] = i
        elif s.startswith('SPARE') or squeezed == 'YEDEK':
            cm['spares'] = i
        elif squeezed in ('THICK', 'THICKNESS', 'TYPE', 'HEIGHT', 'WIDTH', 'GRADE', 'SIZE'):
            # ayırt edici öznitelik (ör. aynı isimli tork tüplerin et kalınlığı)
            cm.setdefault('attrs', []).append((i, s.title()))
    if name_rank:
        cm['name'] = name_rank[min(name_rank)]
    if 'name' in cm and ('total' in cm or 'qty' in cm):
        return cm
    return None


def _tracker_cat_from_name(name):
    """Ürün ADINDAN kategori çıkar (bölüm başlığı olmayan düz BOM'lar için)."""
    s = str(name or '').strip().upper()
    if s.startswith('TORQUE TUBE'):
        return 'Torque Tubes'
    if s.startswith('SUPPLEMENTAL RAIL') or s.startswith('SUPPLEMENTARY RAIL'):
        return 'Supplemental Rails'
    if 'PIER' in s:
        return 'Piers'
    return 'Tracker Parts'


def parse_fieldreport_bom(file):
    """FieldReport BOM şablonunu parse et (indirilip doldurulan dosya).
    Sütunlar: Kategori | Parça Kodu | Parça Adı | Birim | Planlanan (Adet) | Planlanan (Ton)
    Şablon başka formatlarla karışmasın diye 'Planlanan/Adet/Miktar' sütunu zorunlu."""
    try:
        file.seek(0)
    except Exception:
        pass
    try:
        xl = pd.read_excel(file, sheet_name=None, header=None)
    except Exception:
        return None

    def norm(v):
        return norm_tr(str(v)) if pd.notna(v) else ''

    for _sheet, df in xl.items():
        for hi in range(min(12, len(df))):
            cm = {}
            for i, val in enumerate(df.iloc[hi]):
                s = norm(val)
                if not s:
                    continue
                if s.startswith('kategori'):
                    cm['cat'] = i
                elif s in ('parcakodu', 'kod', 'parcakod', 'urunkodu'):
                    cm['code'] = i
                elif s in ('parcaadi', 'malzemeadi', 'malzeme', 'urunadi'):
                    cm['name'] = i
                elif s.startswith('birim'):
                    cm['unit'] = i
                elif 'ton' in s and 'planlanan' in s:
                    cm['ton'] = i
                elif s.startswith('planlanan') or s in ('adet', 'miktar'):
                    cm['qty'] = i
            if 'name' not in cm or 'qty' not in cm:
                continue
            items = []
            for ri in range(hi + 1, len(df)):
                row = df.iloc[ri]
                nv = row.iloc[cm['name']] if cm['name'] < len(row) else None
                if not pd.notna(nv) or str(nv).strip() in ('', 'nan'):
                    continue
                name = str(nv).strip()
                if norm(name) in ('parcaadi', 'ornek', 'toplam'):
                    continue

                def cell(key, default=''):
                    idx = cm.get(key)
                    if idx is None or idx >= len(row) or not pd.notna(row.iloc[idx]):
                        return default
                    v = str(row.iloc[idx]).strip()
                    return default if v.lower() == 'nan' else v

                def num(key):
                    try:
                        return float(str(cell(key, '0')).replace('.', '').replace(',', '.')) \
                            if isinstance(cell(key, '0'), str) and ',' in cell(key, '0') else float(cell(key, '0') or 0)
                    except Exception:
                        return 0.0

                qty = num('qty')
                ton = num('ton')
                if qty <= 0 and ton <= 0:
                    continue
                items.append({
                    'part_code':     cell('code'),
                    'material_name': name,
                    'category':      cell('cat') or 'Diğer',
                    'unit':          cell('unit', 'adet') or 'adet',
                    'planned_qty':   qty,
                    'planned_ton':   ton,
                })
            if items:
                return items
    return None


def parse_tracker_bom(file):
    """
    Tracker (NEXTracker) BOM Excel'ini parse et. İngilizce başlıklar + çoklu bölüm.
    Bölüm başlıkları ('Torque Tube BOM', 'Pier BOM', 'Inventory Parts' vb.) kategori olur.
    Ürünler/kodlar HARD-CODE DEĞİL — dosyadan dinamik okunur (projeden projeye değişebilir).
    Döndürür: [{'part_code','material_name','category','unit','planned_qty'}] ya da None
    """
    try:
        file.seek(0)
    except Exception:
        pass
    try:
        xl = pd.read_excel(file, sheet_name=None, header=None)
    except Exception:
        return None

    items = []
    for sheet_name, df in xl.items():
        col_map = None
        pending_title = ''
        current_cat = ''
        for ri in range(len(df)):
            row = df.iloc[ri]
            present = [(i, v) for i, v in enumerate(row) if pd.notna(v) and str(v).strip() != '']
            if not present:
                continue
            cm = _tracker_map_cols(row)
            if cm is not None:                       # başlık satırı
                col_map = cm
                current_cat = _tracker_normalize_cat(pending_title)
                continue
            if len(present) == 1:                    # tek hücre = olası bölüm başlığı
                v = str(present[0][1]).strip()
                if _tracker_is_section_title(v):
                    pending_title = v
                continue
            if col_map is None:
                continue
            ni = col_map['name']
            nv = row.iloc[ni] if ni < len(row) else None
            if not pd.notna(nv) or str(nv).strip() in ('', 'nan'):
                continue
            name = str(nv).strip()
            if name.upper() == 'TOTAL' or name.upper().startswith('TOTAL '):
                continue
            qcol = col_map.get('total', col_map.get('qty'))
            try:
                qty = float(row.iloc[qcol]) if qcol is not None and qcol < len(row) and pd.notna(row.iloc[qcol]) else 0
            except Exception:
                qty = 0
            if qty <= 0:
                continue
            code = ''
            for key in ('vergo', 'item'):
                if key in col_map and col_map[key] < len(row):
                    cv = row.iloc[col_map[key]]
                    if pd.notna(cv) and str(cv).strip() not in ('', 'nan'):
                        code = str(int(cv)) if (key == 'item' and isinstance(cv, (int, float))) else str(cv).strip()
                        break
            # Kategori: önce ürün adından (düz BOM'lar), eşleşmezse bölüm başlığından
            name_cat = _tracker_cat_from_name(name)
            cat = name_cat if name_cat != 'Tracker Parts' else (current_cat or 'Tracker Parts')
            # Ayırt edici öznitelikler (aynı isimli satırları ayırmak için sakla)
            attrs = []
            for ai, alabel in col_map.get('attrs', []):
                if ai < len(row) and pd.notna(row.iloc[ai]):
                    av = str(row.iloc[ai]).strip()
                    if av and av.lower() != 'nan' and av not in name:
                        attrs.append(f"{alabel} {av}")
            items.append({
                'part_code':     code,
                'material_name': name,
                'category':      cat,
                'unit':          'adet',
                'planned_qty':   qty,
                '_attrs':        attrs,
            })

    # Aynı kategoride aynı isme sahip satırlar varsa özniteliklerle ayrıştır
    seen = {}
    for it in items:
        seen.setdefault((it['category'], it['material_name']), []).append(it)
    for group in seen.values():
        if len(group) > 1:
            for it in group:
                if it['_attrs']:
                    it['material_name'] = f"{it['material_name']} · {' · '.join(it['_attrs'])}"
    for it in items:
        it.pop('_attrs', None)

    return items if items else None

def _item_progress(it):
    if it['item_type'] == 'checkbox':
        return 100.0 if (it['actual_qty'] or 0) >= 1 else 0.0
    plan = it['planned_qty'] or 0
    return min(100.0, (it['actual_qty'] or 0) / plan * 100) if plan > 0 else 0.0


def montaj_bolum_agirliklari(site_id, conn):
    """{section_id: ağırlık}. Kayıt yoksa bölümler eşit sayılır."""
    try:
        kayit = {r['section_id']: (r['weight'] or 0) for r in conn.execute(
            'SELECT section_id, weight FROM work_section_weights WHERE site_id=?', (site_id,))}
    except sqlite3.OperationalError:
        kayit = {}
    return kayit


def montaj_ilerleme(site_id, conn):
    """(bölüm yüzdeleri, genel yüzde) — pursantaja göre.

    Bölüm içi: Σ(kalem ilerlemesi × pursantaj) / Σ(pursantaj). Hiçbir kalemde
    pursantaj yoksa kalemlerin düz ortalaması (eski davranış).
    Bölümler arası: bölüm ağırlıkları (girilmemişse eşit).
    """
    items = conn.execute(
        'SELECT section_id, item_name, item_type, planned_qty, actual_qty, '
        'COALESCE(weight,0) AS weight FROM work_items WHERE site_id=?', (site_id,)
    ).fetchall()
    if not items:
        return {}, 0.0
    bolumler = {}
    for it in items:
        bolumler.setdefault(it['section_id'], []).append(it)

    yuzde = {}
    for sec, kalemler in bolumler.items():
        toplam_w = sum(k['weight'] or 0 for k in kalemler)
        if toplam_w > 0:
            puan = sum(_item_progress(k) * (k['weight'] or 0) for k in kalemler)
            yuzde[sec] = round(min(100.0, puan / toplam_w), 1)
        else:
            yuzde[sec] = round(sum(_item_progress(k) for k in kalemler) / len(kalemler), 1)

    bw = montaj_bolum_agirliklari(site_id, conn)
    agirlik = {sec: (bw.get(sec) if bw.get(sec) is not None else None) for sec in yuzde}
    if any(v for v in agirlik.values()):
        kullanilan = {sec: (agirlik[sec] or 0) for sec in yuzde}
    else:
        kullanilan = {sec: 1.0 for sec in yuzde}      # bölümler eşit
    toplam = sum(kullanilan.values())
    genel = round(sum(yuzde[sec] * kullanilan[sec] for sec in yuzde) / toplam, 1) if toplam else 0.0
    return yuzde, genel


def calc_work_progress(site_id, conn):
    return montaj_ilerleme(site_id, conn)[1]

# Sevkiyat ilerlemesinde kategori ağırlıkları.
# Saf adet toplamı yanıltıcıydı: tracker BOM'unda cıvata/pim gibi kalemler
# toplam adedin ~%93'ünü oluşturduğu için Piers %61 gelse bile genel oran
# %1 görünüyordu. Artık her kategori kendi içinde yüzdelenip ağırlıkla çarpılır.
BOM_CATEGORY_WEIGHTS = {
    'tracker': {
        'Tracker Parts':      30.0,
        'Piers':              30.0,
        'Torque Tubes':       30.0,
        'Supplemental Rails': 10.0,
    },
}


def calc_bom_progress(site_id, conn):
    row = conn.execute('SELECT system_type FROM sites WHERE id=?', (site_id,)).fetchone()
    stype = ((row['system_type'] if row else '') or 'fixed').lower()
    weights = BOM_CATEGORY_WEIGHTS.get(stype)

    items = conn.execute(
        '''SELECT b.category, b.planned_qty,
                  COALESCE((SELECT SUM(s.quantity) FROM shipments s WHERE s.bom_item_id = b.id), 0) AS shipped
           FROM bom_items b WHERE b.site_id=?''', (site_id,)
    ).fetchall()
    if not items:
        return 0.0

    if not weights:
        # Ağırlık tanımlı değilse eski davranış (saf adet toplamı)
        total_plan = sum((i['planned_qty'] or 0) for i in items)
        if total_plan <= 0:
            return 0.0
        total_ship = sum((i['shipped'] or 0) for i in items)
        return round(min(100.0, total_ship / total_plan * 100), 1)

    # Kategori bazında topla
    agg = {}
    for i in items:
        cat = i['category'] or ''
        if cat not in weights:
            continue
        d = agg.setdefault(cat, [0.0, 0.0])
        d[0] += (i['planned_qty'] or 0)
        d[1] += (i['shipped'] or 0)

    # Planı olmayan kategorinin ağırlığı diğerlerine dağıtılır (normalizasyon)
    active = {c: w for c, w in weights.items() if agg.get(c, [0, 0])[0] > 0}
    if not active:
        return 0.0
    total_w = sum(active.values())
    score = 0.0
    for cat, w in active.items():
        plan, ship = agg[cat]
        score += min(100.0, ship / plan * 100) * (w / total_w)
    return round(min(100.0, score), 1)

def calc_finance_progress(site_id, conn):
    cfg  = conn.execute('SELECT client_rate FROM site_finance WHERE site_id=?', (site_id,)).fetchone()
    site = conn.execute('SELECT capacity_mw FROM sites WHERE id=?', (site_id,)).fetchone()
    if not cfg or not site:
        return 0.0
    client_total = (cfg['client_rate'] or 0) * (site['capacity_mw'] or 0)
    if client_total <= 0:
        return 0.0
    received = conn.execute(
        "SELECT COALESCE(SUM(amount),0) as t FROM finance_payments WHERE site_id=? AND payment_type='received'",
        (site_id,)
    ).fetchone()['t']
    return round(min(100.0, received * 100.0 / client_total), 1)

def tr(text):
    """Turkish → ASCII for PDF (fpdf core fonts only support Latin-1)"""
    if not text:
        return ''
    replacements = {
        'ğ':'g','Ğ':'G','ü':'u','Ü':'U','ş':'s','Ş':'S',
        'ı':'i','İ':'I','ö':'o','Ö':'O','ç':'c','Ç':'C',
        '\u2014':'-', '\u2013':'-',  # em dash, en dash
        '\u2018':"'", '\u2019':"'",  # smart quotes
        '\u201c':'"', '\u201d':'"',
        '₺': 'TL', '€': 'EUR',
    }
    text = str(text)
    for k, v in replacements.items():
        text = text.replace(k, v)
    # Drop any remaining non-Latin-1 characters (instead of crashing)
    return text.encode('latin-1', errors='replace').decode('latin-1')

def parse_selected_modules(raw_value):
    if not raw_value:
        return []
    try:
        values = json.loads(raw_value)
    except Exception:
        return []
    if not isinstance(values, list):
        return []
    seen = set()
    result = []
    for name in values:
        if name in REPORT_SUMMARY_OPTIONS and name not in seen:
            seen.add(name)
            result.append(name)
    return result

def sanitize_selected_modules(values):
    seen = set()
    result = []
    for name in values or []:
        if name in REPORT_SUMMARY_OPTIONS and name not in seen:
            seen.add(name)
            result.append(name)
    return result

def fmt_report_number(value, dec=0):
    if value is None:
        value = 0
    value = float(value)
    text = f"{value:,.{dec}f}"
    return text.replace(',', 'X').replace('.', ',').replace('X', '.')

def fmt_report_currency(value, currency='TRY'):
    symbol = '$' if currency == 'USD' else ('€' if currency == 'EUR' else '₺')
    return f"{symbol}{fmt_report_number(value, 2)}"

def tr_upper(text):
    return str(text or '').replace('i', 'İ').replace('ı', 'I').upper()

def norm_tr(text):
    """Türkçe-güvenli normalleştirme: küçük harf + Türkçe karakter ASCII +
    boşluksuz. İ/I/ı hepsi 'i' olur (Python .lower()'ın İ→combining-dot
    sorunundan kaçınmak için harfler önce elle çevrilir)."""
    import unicodedata
    s = str(text or '')
    repl = {'İ': 'i', 'I': 'i', 'ı': 'i', 'Ş': 's', 'ş': 's', 'Ç': 'c', 'ç': 'c',
            'Ğ': 'g', 'ğ': 'g', 'Ö': 'o', 'ö': 'o', 'Ü': 'u', 'ü': 'u'}
    for k, v in repl.items():
        s = s.replace(k, v)
    s = s.lower()
    s = ''.join(c for c in unicodedata.normalize('NFKD', s) if not unicodedata.combining(c))
    return s.replace(' ', '')

def _shipped_sum(conn, bom_ids):
    if not bom_ids:
        return 0
    ph = ','.join('?' * len(bom_ids))
    row = conn.execute(
        f'SELECT COALESCE(SUM(quantity),0) q FROM shipments WHERE bom_item_id IN ({ph})', bom_ids
    ).fetchone()
    return row['q'] or 0


def montaj_shipped_tracker(conn, sid, item_name, _bom_cache=None, panel_total=None):
    """Tracker sahalarda montaj kalemine karşılık gelen sahaya gelen malzeme.
    Kaynak MONTAJ_MATERIAL_SOURCE ile kategori/parça kodu üzerinden belirlenir."""
    src = MONTAJ_MATERIAL_SOURCE['tracker'].get(norm_tr(item_name))
    if not src:
        return None
    if src.get('panels'):
        return panel_total if panel_total else None
    if _bom_cache is None:
        _bom_cache = conn.execute(
            'SELECT id, material_name, category, part_code FROM bom_items WHERE site_id=?', (sid,)
        ).fetchall()
    ids = []
    if src.get('cat'):
        want = norm_tr(src['cat'])
        ids = [b['id'] for b in _bom_cache if norm_tr(b['category'] or '') == want]
    elif src.get('codes'):
        wanted = {str(c).strip() for c in src['codes']}
        ids = [b['id'] for b in _bom_cache if str(b['part_code'] or '').strip() in wanted]
    if not ids:
        return None
    return _shipped_sum(conn, ids)


def montaj_shipped(conn, sid, item_name, _bom_cache=None):
    """Bir montaj kalemine karşılık gelen BOM kalemlerinin sahaya gelen
    (sevk edilen) toplam miktarını döndürür. Eşleşme yoksa None."""
    m = MONTAJ_BOM_MAP.get(norm_tr(item_name))
    if not m:
        return None
    if _bom_cache is None:
        _bom_cache = conn.execute(
            'SELECT id, material_name, category, part_code FROM bom_items WHERE site_id=?', (sid,)
        ).fetchall()
    matched = []
    for b in _bom_cache:
        keys = b.keys() if hasattr(b, 'keys') else []
        cat = b['category'] if 'category' in keys else ''
        code = b['part_code'] if 'part_code' in keys else ''
        nm = norm_tr(f"{b['material_name']} {cat or ''} {code or ''}")
        if any(k in nm for k in m['inc']) and not any(x in nm for x in m['exc']):
            matched.append(b['id'])
    if not matched:
        return None
    ph = ','.join('?' * len(matched))
    row = conn.execute(
        f'SELECT COALESCE(SUM(quantity),0) q FROM shipments WHERE bom_item_id IN ({ph})',
        matched
    ).fetchone()
    return row['q'] or 0

def build_module_summary(module_name, label, daily_headline, daily_caption, total_headline, total_caption,
                         daily_lines=None, total_lines=None):
    return {
        'module': module_name,
        'label': label,
        'daily_headline': daily_headline,
        'daily_caption': daily_caption,
        'daily_lines': daily_lines or [],
        'total_headline': total_headline,
        'total_caption': total_caption,
        'total_lines': total_lines or [],
    }

def get_site_modules_map(conn, sid):
    rows = conn.execute('SELECT module_name, enabled FROM site_modules WHERE site_id=?', (sid,)).fetchall()
    data = {row['module_name']: bool(row['enabled']) for row in rows}
    return {name: data.get(name, False) for name in AVAILABLE_MODULES}

def get_report_summary_options(conn, sid):
    enabled_modules = get_site_modules_map(conn, sid)
    options = [
        {'id': 'tasks', 'label': REPORT_MODULE_LABELS['tasks']},
        {'id': 'shipments', 'label': REPORT_MODULE_LABELS['shipments']},
        {'id': 'finance', 'label': REPORT_MODULE_LABELS['finance']},
    ]
    options.extend(
        {'id': name, 'label': REPORT_MODULE_LABELS.get(name, name.title())}
        for name in AVAILABLE_MODULES
        if enabled_modules.get(name)
    )
    return options

def summarize_report_module(conn, sid, module_name, date):
    label = REPORT_MODULE_LABELS.get(module_name, module_name.title())

    if module_name == 'tasks':
        daily_rows = conn.execute('''
            SELECT item_name, item_type, planned_qty, actual_qty
            FROM work_items
            WHERE site_id=?
            ORDER BY section_id, sort_order, id
        ''', (sid,)).fetchall()
        total_planned = 0.0
        total_actual = 0.0
        done_count = 0
        item_count = 0
        highlights = []
        for row in daily_rows:
            item_count += 1
            actual = row['actual_qty'] or 0
            if row['item_type'] == 'checkbox':
                total_planned += 1
                total_actual += 1 if actual >= 1 else 0
                if actual >= 1:
                    done_count += 1
                    if len(highlights) < 3:
                        highlights.append(f"{tr(row['item_name'])}: tamam")
            else:
                planned = row['planned_qty'] or 0
                total_planned += planned
                total_actual += actual
                if planned > 0 and actual >= planned:
                    done_count += 1
                if actual > 0 and len(highlights) < 3:
                    highlights.append(f"{tr(row['item_name'])}: {fmt_report_number(actual, 0)}")
        # Genel yüzde pursantajdan gelir (miktar toplamı kalemleri eşitlerdi)
        pct = montaj_ilerleme(sid, conn)[1]
        return build_module_summary(
            module_name, label,
            f"%{fmt_report_number(pct, 1)}",
            f"{done_count}/{item_count} kalem tamam" if item_count else 'Is kalemi yok',
            f"{fmt_report_number(total_actual, 0)} / {fmt_report_number(total_planned, 0)}",
            'Gerceklesen / planlanan toplam',
            highlights or ['Bugun girilen ilerleme yok'],
            [f"Tamamlanan kalem: {done_count}", f"Toplam kalem: {item_count}"],
        )

    if module_name == 'shipments':
        daily = conn.execute('''
            SELECT COUNT(*) AS cnt, COALESCE(SUM(quantity),0) AS qty
            FROM shipments
            WHERE site_id=? AND date=?
        ''', (sid, date)).fetchone()
        total = conn.execute('''
            SELECT COUNT(*) AS cnt, COALESCE(SUM(quantity),0) AS qty
            FROM shipments
            WHERE site_id=? AND date<=?
        ''', (sid, date)).fetchone()
        daily_rows = conn.execute('''
            SELECT b.material_name, SUM(s.quantity) AS total, b.unit
            FROM shipments s
            JOIN bom_items b ON b.id = s.bom_item_id
            WHERE s.site_id=? AND s.date=?
            GROUP BY s.bom_item_id, b.material_name, b.unit
            ORDER BY total DESC, b.material_name ASC
        ''', (sid, date)).fetchall()
        total_rows = conn.execute('''
            SELECT b.material_name, SUM(s.quantity) AS total, b.unit
            FROM shipments s
            JOIN bom_items b ON b.id = s.bom_item_id
            WHERE s.site_id=? AND s.date<=?
            GROUP BY s.bom_item_id, b.material_name, b.unit
            ORDER BY total DESC, b.material_name ASC
        ''', (sid, date)).fetchall()
        return build_module_summary(
            module_name, label,
            f"{int(daily['cnt'])} sevkiyat",
            f"{fmt_report_number(daily['qty'], 1)} toplam miktar" if daily['cnt'] else 'Bugun sevkiyat yok',
            f"{int(total['cnt'])} sevkiyat",
            f"{fmt_report_number(total['qty'], 1)} toplam miktar" if total['cnt'] else 'Toplam sevkiyat yok',
            [f"{tr(r['material_name'])}: {fmt_report_number(r['total'], 1)} {tr(r['unit'])}" for r in daily_rows[:3]],
            [f"{tr(r['material_name'])}: {fmt_report_number(r['total'], 1)} {tr(r['unit'])}" for r in total_rows[:3]],
        )

    if module_name == 'finance':
        cfg = conn.execute('SELECT * FROM site_finance WHERE site_id=?', (sid,)).fetchone()
        site = conn.execute('SELECT capacity_mw FROM sites WHERE id=?', (sid,)).fetchone()
        pays_daily = conn.execute('''
            SELECT payment_type, COALESCE(SUM(amount),0) AS total
            FROM finance_payments
            WHERE site_id=? AND date=?
            GROUP BY payment_type
            ORDER BY total DESC, payment_type ASC
        ''', (sid, date)).fetchall()
        pays_total = conn.execute('''
            SELECT payment_type, COALESCE(SUM(amount),0) AS total
            FROM finance_payments
            WHERE site_id=? AND date<=?
            GROUP BY payment_type
            ORDER BY total DESC, payment_type ASC
        ''', (sid, date)).fetchall()
        daily_received = sum((r['total'] or 0) for r in pays_daily if r['payment_type'] == 'received')
        daily_paid = sum((r['total'] or 0) for r in pays_daily if r['payment_type'] == 'paid')
        total_received = sum((r['total'] or 0) for r in pays_total if r['payment_type'] == 'received')
        total_paid = sum((r['total'] or 0) for r in pays_total if r['payment_type'] == 'paid')
        daily_net = daily_received - daily_paid
        total_net = total_received - total_paid
        projected = ((cfg['client_rate'] or 0) * ((site['capacity_mw'] or 0) if site else 0)) if cfg and site else 0
        remaining = projected - total_received
        return build_module_summary(
            module_name, label,
            fmt_report_currency(daily_net, 'USD'),
            'Bugünkü net nakit akışı' if (daily_received or daily_paid) else 'Bugün finans hareketi yok',
            fmt_report_currency(total_net, 'USD'),
            'Toplam net nakit akışı',
            [
                f"Tahsilat: {fmt_report_currency(daily_received, 'USD')}",
                f"Ödeme: {fmt_report_currency(daily_paid, 'USD')}",
            ],
            [
                f"Toplam tahsilat: {fmt_report_currency(total_received, 'USD')}",
                f"Toplam ödeme: {fmt_report_currency(total_paid, 'USD')}",
                f"Kalan alacak: {fmt_report_currency(remaining, 'USD')}" if projected else f"Net bakiye: {fmt_report_currency(total_net, 'USD')}",
            ],
        )

    if module_name == 'puantaj':
        daily_rows = conn.execute('''
            SELECT c.name, SUM(e.count) AS total
            FROM puantaj_entries e
            JOIN puantaj_categories c ON c.id = e.category_id
            WHERE e.site_id=? AND e.date=?
            GROUP BY e.category_id, c.name
            ORDER BY total DESC, c.name ASC
        ''', (sid, date)).fetchall()
        total_rows = conn.execute('''
            SELECT c.name, SUM(e.count) AS total
            FROM puantaj_entries e
            JOIN puantaj_categories c ON c.id = e.category_id
            WHERE e.site_id=? AND e.date<=?
            GROUP BY e.category_id, c.name
            ORDER BY total DESC, c.name ASC
        ''', (sid, date)).fetchall()
        daily_total = int(sum((row['total'] or 0) for row in daily_rows))
        total_total = int(sum((row['total'] or 0) for row in total_rows))
        return build_module_summary(
            module_name, label,
            f"{daily_total} kisi",
            'Bugun personel girisi' if daily_total else 'Bugun personel kaydi yok',
            f"{total_total} adam/gun",
            'Baslangictan bugune birikimli' if total_total else 'Toplam personel kaydi yok',
            [f"{tr(row['name'])}: {int(row['total'])}" for row in daily_rows[:3]],
            [f"{tr(row['name'])}: {int(row['total'])}" for row in total_rows[:3]],
        )

    if module_name == 'muhasebe':
        daily = conn.execute('''
            SELECT COALESCE(SUM(amount),0) AS amount, COUNT(*) AS cnt
            FROM muhasebe_entries
            WHERE site_id=? AND date=?
        ''', (sid, date)).fetchone()
        total = conn.execute('''
            SELECT COALESCE(SUM(amount),0) AS amount, COUNT(*) AS cnt
            FROM muhasebe_entries
            WHERE site_id=? AND date<=?
        ''', (sid, date)).fetchone()
        daily_rows = conn.execute('''
            SELECT c.name, SUM(e.amount) AS total
            FROM muhasebe_entries e
            JOIN muhasebe_categories c ON c.id = e.category_id
            WHERE e.site_id=? AND e.date=?
            GROUP BY e.category_id, c.name
            ORDER BY total DESC, c.name ASC
        ''', (sid, date)).fetchall()
        total_rows = conn.execute('''
            SELECT c.name, SUM(e.amount) AS total
            FROM muhasebe_entries e
            JOIN muhasebe_categories c ON c.id = e.category_id
            WHERE e.site_id=? AND e.date<=?
            GROUP BY e.category_id, c.name
            ORDER BY total DESC, c.name ASC
        ''', (sid, date)).fetchall()
        return build_module_summary(
            module_name, label,
            fmt_report_currency(daily['amount']),
            f"{daily['cnt']} gider kaydi" if daily['cnt'] else 'Bugun gider yok',
            fmt_report_currency(total['amount']),
            f"{total['cnt']} gider kaydi" if total['cnt'] else 'Toplam gider yok',
            [f"{tr(row['name'])}: {fmt_report_currency(row['total'])}" for row in daily_rows[:3]],
            [f"{tr(row['name'])}: {fmt_report_currency(row['total'])}" for row in total_rows[:3]],
        )

    if module_name == 'beton':
        daily = conn.execute('''
            SELECT COALESCE(SUM(m3),0) AS total_m3, COUNT(*) AS cnt
            FROM beton_entries
            WHERE site_id=? AND date=?
        ''', (sid, date)).fetchone()
        total = conn.execute('''
            SELECT COALESCE(SUM(m3),0) AS total_m3, COUNT(*) AS cnt
            FROM beton_entries
            WHERE site_id=? AND date<=?
        ''', (sid, date)).fetchone()
        daily_rows = conn.execute('''
            SELECT kullanim, SUM(m3) AS total
            FROM beton_entries
            WHERE site_id=? AND date=? AND kullanim != ''
            GROUP BY kullanim
            ORDER BY total DESC, kullanim ASC
        ''', (sid, date)).fetchall()
        total_rows = conn.execute('''
            SELECT kullanim, SUM(m3) AS total
            FROM beton_entries
            WHERE site_id=? AND date<=? AND kullanim != ''
            GROUP BY kullanim
            ORDER BY total DESC, kullanim ASC
        ''', (sid, date)).fetchall()
        return build_module_summary(
            module_name, label,
            f"{fmt_report_number(daily['total_m3'], 1)} m3",
            f"{daily['cnt']} sevkiyat" if daily['cnt'] else 'Bugun beton girisi yok',
            f"{fmt_report_number(total['total_m3'], 1)} m3",
            f"{total['cnt']} sevkiyat" if total['cnt'] else 'Toplam beton yok',
            [f"{tr(row['kullanim'])}: {fmt_report_number(row['total'], 1)} m3" for row in daily_rows[:3]],
            [f"{tr(row['kullanim'])}: {fmt_report_number(row['total'], 1)} m3" for row in total_rows[:3]],
        )

    if module_name == 'makine':
        daily = conn.execute('''
            SELECT COALESCE(SUM(adet),0) AS total_adet,
                   COALESCE(SUM(COALESCE(saat,0)),0) AS total_saat,
                   COUNT(*) AS cnt
            FROM makine_entries
            WHERE site_id=? AND date=?
        ''', (sid, date)).fetchone()
        total = conn.execute('''
            SELECT COALESCE(SUM(adet),0) AS total_adet,
                   COALESCE(SUM(COALESCE(saat,0)),0) AS total_saat,
                   COUNT(*) AS cnt
            FROM makine_entries
            WHERE site_id=? AND date<=?
        ''', (sid, date)).fetchone()
        daily_rows = conn.execute('''
            SELECT c.name, SUM(e.adet) AS total
            FROM makine_entries e
            JOIN makine_categories c ON c.id = e.category_id
            WHERE e.site_id=? AND e.date=?
            GROUP BY e.category_id, c.name
            ORDER BY total DESC, c.name ASC
        ''', (sid, date)).fetchall()
        total_rows = conn.execute('''
            SELECT c.name, SUM(e.adet) AS total
            FROM makine_entries e
            JOIN makine_categories c ON c.id = e.category_id
            WHERE e.site_id=? AND e.date<=?
            GROUP BY e.category_id, c.name
            ORDER BY total DESC, c.name ASC
        ''', (sid, date)).fetchall()
        daily_caption = f"{daily['cnt']} kayit"
        if daily['total_saat']:
            daily_caption += f" • {fmt_report_number(daily['total_saat'], 1)} saat"
        total_caption = f"{total['cnt']} kayit"
        if total['total_saat']:
            total_caption += f" • {fmt_report_number(total['total_saat'], 1)} saat"
        return build_module_summary(
            module_name, label,
            f"{int(daily['total_adet'])} adet",
            daily_caption if daily['cnt'] else 'Bugun makine girisi yok',
            f"{int(total['total_adet'])} adet",
            total_caption if total['cnt'] else 'Toplam makine kaydi yok',
            [f"{tr(row['name'])}: {int(row['total'])} adet" for row in daily_rows[:3]],
            [f"{tr(row['name'])}: {int(row['total'])} adet" for row in total_rows[:3]],
        )

    if module_name == 'depo':
        daily = conn.execute('''
            SELECT COUNT(*) AS cnt,
                   COALESCE(SUM(CASE WHEN quantity > 0 THEN quantity ELSE 0 END),0) AS qty_in,
                   COALESCE(SUM(CASE WHEN quantity < 0 THEN -quantity ELSE 0 END),0) AS qty_out
            FROM depo_transactions
            WHERE site_id=? AND date=?
        ''', (sid, date)).fetchone()
        total = conn.execute('''
            SELECT COUNT(*) AS cnt,
                   COALESCE(SUM(CASE WHEN quantity > 0 THEN quantity ELSE 0 END),0) AS qty_in,
                   COALESCE(SUM(CASE WHEN quantity < 0 THEN -quantity ELSE 0 END),0) AS qty_out
            FROM depo_transactions
            WHERE site_id=? AND date<=?
        ''', (sid, date)).fetchone()
        daily_rows = conn.execute('''
            SELECT i.name, SUM(ABS(t.quantity)) AS total
            FROM depo_transactions t
            JOIN depo_items i ON i.id = t.item_id
            WHERE t.site_id=? AND t.date=?
            GROUP BY t.item_id, i.name
            ORDER BY total DESC, i.name ASC
        ''', (sid, date)).fetchall()
        total_rows = conn.execute('''
            SELECT i.name, SUM(ABS(t.quantity)) AS total
            FROM depo_transactions t
            JOIN depo_items i ON i.id = t.item_id
            WHERE t.site_id=? AND t.date<=?
            GROUP BY t.item_id, i.name
            ORDER BY total DESC, i.name ASC
        ''', (sid, date)).fetchall()
        return build_module_summary(
            module_name, label,
            f"{daily['cnt']} hareket",
            'Bugun stok akisi' if daily['cnt'] else 'Bugun depo hareketi yok',
            f"{total['cnt']} hareket",
            'Baslangictan bugune birikimli' if total['cnt'] else 'Toplam depo hareketi yok',
            [
                f"Giris: {fmt_report_number(daily['qty_in'], 1)}",
                f"Cikis: {fmt_report_number(daily['qty_out'], 1)}",
                *[f"{tr(row['name'])}: {fmt_report_number(row['total'], 1)}" for row in daily_rows[:2]],
            ],
            [
                f"Giris: {fmt_report_number(total['qty_in'], 1)}",
                f"Cikis: {fmt_report_number(total['qty_out'], 1)}",
                *[f"{tr(row['name'])}: {fmt_report_number(row['total'], 1)}" for row in total_rows[:2]],
            ],
        )

    if module_name == 'tutanak':
        d = conn.execute("SELECT COUNT(*) c FROM tutanak_entries WHERE site_id=? AND date=?", (sid, date)).fetchone()
        t = conn.execute("SELECT COUNT(*) c FROM tutanak_entries WHERE site_id=? AND date<=?", (sid, date)).fetchone()
        drows = conn.execute("SELECT yazi_no, company, subject FROM tutanak_entries WHERE site_id=? AND date=? ORDER BY id", (sid, date)).fetchall()
        trows = conn.execute("SELECT yazi_no, company, subject FROM tutanak_entries WHERE site_id=? AND date<=? ORDER BY id DESC", (sid, date)).fetchall()
        def _tl(r):
            pre = (str(r['yazi_no']) + ' · ') if r['yazi_no'] else ''
            return f"{pre}{r['company'] or '—'}: {(r['subject'] or '')[:40]}"
        return build_module_summary(
            module_name, label,
            f"{d['c']} tutanak", 'Bugün düzenlenen' if d['c'] else 'Bugün tutanak yok',
            f"{t['c']} tutanak", 'Başından beri toplam' if t['c'] else 'Toplam tutanak yok',
            [_tl(r) for r in drows[:3]], [_tl(r) for r in trows[:3]],
        )

    if module_name == 'extra_works':
        ew_lbl = {'profil_delme': 'Profil Delme', 'profil_kesme': 'Profil Kesme',
                  'galvaniz_sprey': 'Galvaniz Sprey/Boya', 'sokulen_ayak': 'Sökülen Kolon',
                  'delgi_geri_donus': 'Delgi Geri Dönüş', 'tekrar_cakim': 'Tekrar Çakım',
                  'tekrar_beton': 'Tekrar Beton'}
        d = conn.execute("SELECT COALESCE(SUM(application_qty),0) a, COALESCE(SUM(manpower_days),0) m, COUNT(*) c FROM extra_works WHERE site_id=? AND date=?", (sid, date)).fetchone()
        t = conn.execute("SELECT COALESCE(SUM(application_qty),0) a, COALESCE(SUM(manpower_days),0) m, COUNT(*) c FROM extra_works WHERE site_id=? AND date<=?", (sid, date)).fetchone()
        drows = conn.execute("SELECT work_type, SUM(application_qty) a, SUM(manpower_days) m FROM extra_works WHERE site_id=? AND date=? GROUP BY work_type ORDER BY a DESC", (sid, date)).fetchall()
        trows = conn.execute("SELECT work_type, SUM(application_qty) a, SUM(manpower_days) m FROM extra_works WHERE site_id=? AND date<=? GROUP BY work_type ORDER BY a DESC", (sid, date)).fetchall()
        def _el(r):
            return f"{ew_lbl.get(r['work_type'], r['work_type'])}: {fmt_report_number(r['a'] or 0, 1)} ({fmt_report_number(r['m'] or 0, 1)} yev.)"
        return build_module_summary(
            module_name, label,
            f"{d['c']} iş", f"{fmt_report_number(d['m'], 1)} yevmiye" if d['c'] else 'Bugün ekstra iş yok',
            f"{t['c']} iş", f"{fmt_report_number(t['m'], 1)} yevmiye" if t['c'] else 'Toplam ekstra iş yok',
            [_el(r) for r in drows[:3]], [_el(r) for r in trows[:3]],
        )

    if module_name == 'issues':
        pri = {'urgent': 'Çok Acil', 'high': 'Acil', 'normal': 'Önemli'}
        openc = conn.execute("SELECT COUNT(*) c FROM issues WHERE site_id=? AND status!='closed'", (sid,)).fetchone()['c']
        urgent = conn.execute("SELECT COUNT(*) c FROM issues WHERE site_id=? AND status!='closed' AND priority='urgent'", (sid,)).fetchone()['c']
        allc = conn.execute("SELECT COUNT(*) c FROM issues WHERE site_id=?", (sid,)).fetchone()['c']
        open_rows = conn.execute(
            """SELECT title, priority FROM issues WHERE site_id=? AND status!='closed'
               ORDER BY CASE priority WHEN 'urgent' THEN 1 WHEN 'high' THEN 2 ELSE 3 END, id DESC""", (sid,)
        ).fetchall()
        opened_today = conn.execute("SELECT COUNT(*) c FROM issues WHERE site_id=? AND opened_date=?", (sid, date)).fetchone()['c']
        closed_today = conn.execute("SELECT COUNT(*) c FROM issues WHERE site_id=? AND closed_date=?", (sid, date)).fetchone()['c']
        tl = []
        if opened_today: tl.append(f"Bugün açılan: {opened_today}")
        if closed_today: tl.append(f"Bugün kapanan: {closed_today}")
        if not tl: tl = [f"Toplam {allc} konu"]
        return build_module_summary(
            module_name, label,
            f"{openc} açık konu", (f"{urgent} çok acil" if urgent else 'Takip ediliyor') if openc else 'Açık konu yok',
            f"{allc} toplam", 'Tüm konular',
            [f"{pri.get(r['priority'], '')}: {(r['title'] or '')[:42]}" for r in open_rows[:3]], tl,
        )

    if module_name == 'meetings':
        d = conn.execute("SELECT COUNT(*) c FROM meetings WHERE site_id=? AND date=?", (sid, date)).fetchone()['c']
        t = conn.execute("SELECT COUNT(*) c FROM meetings WHERE site_id=?", (sid,)).fetchone()['c']
        drows = conn.execute("SELECT title, participants FROM meetings WHERE site_id=? AND date=? ORDER BY id", (sid, date)).fetchall()
        last = conn.execute("SELECT date, title FROM meetings WHERE site_id=? AND date<=? ORDER BY date DESC, id DESC LIMIT 1", (sid, date)).fetchone()
        tlines = []
        if last:
            tlines = [f"Son toplantı: {last['date']}" + (f" — {last['title']}" if last['title'] else '')]
        return build_module_summary(
            module_name, label,
            f"{d} toplantı", 'Bugün yapılan' if d else 'Bugün toplantı yok',
            f"{t} toplantı", 'Başından beri toplam' if t else 'Toplam toplantı yok',
            [(r['title'] or 'Toplantı') + (f" ({r['participants'][:25]})" if r['participants'] else '') for r in drows[:3]],
            tlines,
        )

    if module_name == 'fotograf':
        d = conn.execute("SELECT COUNT(*) c FROM site_photos WHERE site_id=? AND date=?", (sid, date)).fetchone()['c']
        t = conn.execute("SELECT COUNT(*) c FROM site_photos WHERE site_id=?", (sid,)).fetchone()['c']
        drows = conn.execute(
            "SELECT caption FROM site_photos WHERE site_id=? AND date=? ORDER BY sort_order, id", (sid, date)).fetchall()
        caps = [(r['caption'] or 'Açıklama girilmemiş') for r in drows[:3]]
        return build_module_summary(
            module_name, label,
            f"{d} fotoğraf", 'Bugün eklenen' if d else 'Bugün fotoğraf yok',
            f"{t} fotoğraf", 'Başından beri toplam' if t else 'Toplam fotoğraf yok',
            caps, [],
        )

    if module_name == 'kolon':
        # Harita özeti rapor bölümüyle aynı hesaptan gelsin (ileri geçişler,
        # revizeden yeniden delgi ayrımı) — kural tek yerde dursun.
        from report_docx import harita_gun_ozeti
        _bolgeler, trackerlar, T, B, acik = harita_gun_ozeti(conn, sid, date)
        if not trackerlar:
            return build_module_summary(
                module_name, label, '—', 'Harita henüz çizilmedi', '—', 'Yönetim → Saha Haritası')
        delgi = B['delgi_ilk'] + B['delgi_yeniden']
        betonlanmis = T['betonlandi'] + T['tork_tup'] + T['panel']
        gun = []
        for ad, n in (('İşaretleme', B['isaretlendi']), ('Delgi', delgi),
                      ('Betonlama', B['betonlandi']), ('Tork tüp', B['tork_tup'])):
            if n:
                gun.append(f"{ad}: {fmt_report_number(n, 0)}")
        if B['panel_masa']:
            gun.append(f"Panel: {fmt_report_number(B['panel_adet'], 0)} panel "
                       f"({B['panel_masa']} masa)" if T['panel_toplam']
                       else f"Panel: {fmt_report_number(B['panel_masa'], 0)} masa")
        if B['revize_yeni']:
            gun.append(f"Yeni revize: {B['revize_yeni']}")
        return build_module_summary(
            module_name, label,
            f"{fmt_report_number(delgi, 0)} delgi",
            (f"{B['delgi_yeniden']} yeniden delgi" if B['delgi_yeniden'] else 'Bugün yapılan'),
            f"{fmt_report_number(betonlanmis, 0)} / {fmt_report_number(T['toplam'], 0)}",
            'Betonlanmış kolon / tanımlı kolon',
            gun or ['Bugün harita işareti yok'],
            [f"Yarın betonlanabilir: {fmt_report_number(T['hazir'], 0)}",
             f"Açık revize: {len(acik)}"],
        )

    return build_module_summary(
        module_name, label,
        '0', 'Bugun veri yok',
        '0', 'Toplam veri yok',
    )

def build_report_module_summaries(conn, sid, date, selected_modules):
    return [summarize_report_module(conn, sid, name, date) for name in sanitize_selected_modules(selected_modules)]

def safe_report_value(report, key, default=None):
    if not report:
        return default
    try:
        if key in report.keys():
            value = report[key]
            return default if value is None else value
    except Exception:
        pass
    return default

# ─── FRONTEND ──────────────────────────────────────────────────────────

# ─── PWA ───────────────────────────────────────────────────────────────
# Uygulama kabuğunun sürümü dashboard.html'in içeriğinden türetiliyor.
# Dosya değişince sürüm değişir, service worker içeriği değişir, tarayıcı
# yeni SW'yi indirir ve kullanıcıya "yeni sürüm var" denir. Elle sürüm
# artırmayı unutma riski böylece ortadan kalkıyor.
_SHELL_VERSION = None


def shell_version():
    global _SHELL_VERSION
    if _SHELL_VERSION is None:
        import hashlib
        try:
            with open('dashboard.html', 'rb') as f:
                _SHELL_VERSION = hashlib.sha256(f.read()).hexdigest()[:12]
        except OSError:
            _SHELL_VERSION = 'dev'
    return _SHELL_VERSION


# Çevrimdışı açılış için önbelleğe alınacak dosyalar. Ağır olanlar
# (hava ikonları) burada değil; ilk kullanıldıklarında önbelleğe düşerler.
def _pwa_precache():
    liste = [
        '/',
        '/static/pwa/icon-192.png',
        '/static/pwa/icon-512.png',
        '/static/pwa/apple-touch-icon.png',
        '/static/logo.png',
        '/static/favicon.png',
        '/static/vergo_logo_dark.svg',
        '/static/vendor/phosphor.css',
        '/static/vendor/fonts.css',
    ]
    # Font dosyaları: ikonlar ve yazı tipi olmadan çevrimdışı arayüz
    # kullanılamaz hale gelirdi. three.min.js kasıtlı olarak yok —
    # 600 KB ve yalnızca 3D görüntüleyicide gerekiyor, ilk kullanımda
    # önbelleğe düşer.
    kok = os.path.dirname(os.path.abspath(__file__))
    for alt in ('phosphor', 'fonts'):
        d = os.path.join(kok, 'static', 'vendor', alt)
        if os.path.isdir(d):
            for f in sorted(os.listdir(d)):
                if f.endswith('.woff2'):
                    liste.append(f'/static/vendor/{alt}/{f}')
    return liste


PWA_PRECACHE = _pwa_precache()


@app.route('/manifest.webmanifest')
def pwa_manifest():
    return jsonify({
        'name':             'FieldReport',
        'short_name':       'FieldReport',
        'description':      'Saha yönetim ve raporlama',
        'start_url':        '/',
        'scope':            '/',
        'display':          'standalone',
        'orientation':      'any',
        'background_color': '#070E18',
        'theme_color':      '#0E1B2C',
        'lang':             'tr',
        'dir':              'ltr',
        'icons': [
            {'src': '/static/pwa/icon-192.png',     'sizes': '192x192', 'type': 'image/png', 'purpose': 'any'},
            {'src': '/static/pwa/icon-512.png',     'sizes': '512x512', 'type': 'image/png', 'purpose': 'any'},
            {'src': '/static/pwa/maskable-192.png', 'sizes': '192x192', 'type': 'image/png', 'purpose': 'maskable'},
            {'src': '/static/pwa/maskable-512.png', 'sizes': '512x512', 'type': 'image/png', 'purpose': 'maskable'},
        ],
    })


@app.route('/sw.js')
def pwa_service_worker():
    """Service worker — KÖK kapsamdan sunulmalı, aksi halde tüm uygulamayı
    kapsamaz. Bu yüzden /static altında değil, ayrı bir route."""
    from flask import Response
    js = _SW_JS.replace('__VERSION__', shell_version()) \
               .replace('__PRECACHE__', json.dumps(PWA_PRECACHE))
    r = Response(js, mimetype='application/javascript')
    # SW dosyası önbelleğe alınmamalı; yoksa yeni sürüm fark edilmez
    r.headers['Cache-Control'] = 'no-cache, no-store, must-revalidate'
    r.headers['Service-Worker-Allowed'] = '/'
    return r


_SW_JS = r"""
// FieldReport service worker — Faz 2: uygulama kabuğu önbelleği.
// Sürüm dashboard.html'in özetinden gelir; dosya değişince bu dosya da
// değişir ve tarayıcı güncellemeyi kendiliğinden fark eder.
const SURUM   = '__VERSION__';
const CACHE   = 'fieldreport-shell-' + SURUM;
const ONCACHE = __PRECACHE__;

self.addEventListener('install', (e) => {
  e.waitUntil((async () => {
    const c = await caches.open(CACHE);
    // Tek tek ekliyoruz: biri 404 olsa bile kurulum çökmesin
    await Promise.all(ONCACHE.map(async (u) => {
      try { await c.add(new Request(u, { cache: 'reload' })); }
      catch (err) { console.warn('[SW] onbellege alinamadi:', u, err); }
    }));
  })());
});

self.addEventListener('activate', (e) => {
  e.waitUntil((async () => {
    // Eski sürümlerin önbelleklerini temizle
    const adlar = await caches.keys();
    await Promise.all(adlar
      .filter(a => a.startsWith('fieldreport-shell-') && a !== CACHE)
      .map(a => caches.delete(a)));
    await self.clients.claim();
  })());
});

// Sayfa "hemen devral" derse bekleyen SW devreye girer
self.addEventListener('message', (e) => {
  if (e.data && e.data.type === 'SKIP_WAITING') self.skipWaiting();
  if (e.data && e.data.type === 'VERSION') {
    e.source && e.source.postMessage({ type: 'VERSION', surum: SURUM });
  }
});

self.addEventListener('fetch', (e) => {
  const istek = e.request;
  if (istek.method !== 'GET') return;
  const url = new URL(istek.url);
  if (url.origin !== self.location.origin) return;

  // API: Faz 2'de dokunmuyoruz — offline veri katmanı Faz 3'te gelecek
  if (url.pathname.startsWith('/api/')) return;

  // HTML gezinmesi: önce ağ, olmazsa önbellek.
  // Tersi olsaydı kullanıcı eski arayüzde takılı kalırdı.
  if (istek.mode === 'navigate') {
    e.respondWith((async () => {
      try {
        const yanit = await fetch(istek);
        const c = await caches.open(CACHE);
        c.put('/', yanit.clone());
        return yanit;
      } catch (err) {
        const c = await caches.open(CACHE);
        return (await c.match('/')) || Response.error();
      }
    })());
    return;
  }

  // Statik varlıklar: önce önbellek, arka planda tazele
  if (url.pathname.startsWith('/static/')) {
    e.respondWith((async () => {
      const c = await caches.open(CACHE);
      const bulunan = await c.match(istek);
      const agdan = fetch(istek).then(y => {
        if (y && y.ok) c.put(istek, y.clone());
        return y;
      }).catch(() => null);
      return bulunan || (await agdan) || Response.error();
    })());
  }
});
"""


@app.route('/')
def index():
    with open('dashboard.html', 'r', encoding='utf-8') as f:
        return f.read()

def bakim_sayfasi():
    with open('bakim.html', 'r', encoding='utf-8') as f:
        return f.read()


@app.route('/bakim')
def bakim_sayfa_rotasi():
    """Bakım ekranı. Bakım kapalıysa uygulamaya geri gönderir."""
    if not bakim_oku():
        return '<meta http-equiv="refresh" content="0;url=/">', 200
    return bakim_sayfasi(), 503


@app.route('/api/bakim-durumu')
def get_bakim_durumu():
    """Bakım açık mı — giriş gerektirmez, bakım sayfası bununla kendini tazeler."""
    b = bakim_oku()
    return jsonify({'acik': bool(b),
                    'mesaj': (b or {}).get('mesaj', ''),
                    'baslangic': (b or {}).get('baslangic', '')})


@app.route('/health')
def health():
    try:
        conn = get_db()
        conn.execute('SELECT 1')
        conn.close()
        return jsonify({'ok': True, 'db_path': DB_PATH, 'tz': SAAT_DILIMI,
                        'saat': datetime.now().strftime('%Y-%m-%d %H:%M')}), 200
    except Exception as e:
        return jsonify({'ok': False, 'error': str(e)}), 500

# ─── AUTH & YETKİLENDİRME ──────────────────────────────────────────────

PERMISSION_MODULES = [
    'ozet', 'montaj', 'sevkiyat', 'finans', 'parametreler', 'rapor',
    'puantaj', 'muhasebe', 'beton', 'makine', 'depo',
    'tutanak', 'extra_works', 'issues', 'meetings', 'fotograf', 'kolon', 'punch',
]
MODULE_LABELS_TR = {
    'ozet': 'Özet', 'montaj': 'Montaj', 'sevkiyat': 'Sevkiyat', 'finans': 'Finans',
    'parametreler': 'Parametreler', 'rapor': 'Rapor', 'puantaj': 'Puantaj',
    'muhasebe': 'Muhasebe', 'beton': 'Beton', 'makine': 'Makine', 'depo': 'Depo',
    'tutanak': 'Tutanak', 'extra_works': 'Ekstra İşler', 'issues': 'Konu Takibi',
    'meetings': 'Toplantı Notları', 'fotograf': 'Saha Fotoğrafları', 'kolon': 'Harita',
    'punch': 'FieldPunch',
}
LEVEL_RANK = {'none': 0, 'view': 1, 'edit': 2}

ROLE_TEMPLATES = {
    'admin':    {'label': 'Admin',          'is_admin': True,  'perms': {m: 'edit' for m in PERMISSION_MODULES}},
    'engineer': {'label': 'Saha Mühendisi', 'is_admin': False, 'perms': {
                    'ozet': 'view', 'montaj': 'edit', 'sevkiyat': 'edit', 'parametreler': 'edit', 'rapor': 'edit',
                    'puantaj': 'edit', 'beton': 'edit', 'makine': 'edit', 'tutanak': 'edit', 'extra_works': 'edit',
                    'issues': 'edit', 'meetings': 'edit', 'fotograf': 'edit', 'kolon': 'edit',
                    'finans': 'view', 'muhasebe': 'view', 'depo': 'view'}},
    'depocu':   {'label': 'Depocu',         'is_admin': False, 'perms': {'ozet': 'view', 'depo': 'edit'}},
    'bekci':    {'label': 'Bekçi',          'is_admin': False, 'perms': {'ozet': 'view', 'beton': 'edit', 'makine': 'view'}},
    'readonly': {'label': 'Salt-okunur',    'is_admin': False, 'perms': {m: 'view' for m in PERMISSION_MODULES}},
    'custom':   {'label': 'Özel',           'is_admin': False, 'perms': {}},
}

# /api/sites/<sid>/<segment>... → yetki modülü
SEGMENT_MODULE = {
    'work-items': 'montaj', 'production': 'montaj',
    'bom': 'sevkiyat', 'shipments': 'sevkiyat',
    'reports': 'rapor', 'report': 'rapor',
    'finance': 'finans', 'subcontractors': 'finans',
    'puantaj': 'puantaj', 'beton': 'beton', 'muhasebe': 'muhasebe', 'makine': 'makine',
    'parameters': 'parametreler', 'issues': 'issues', 'meetings': 'meetings',
    'extra-works': 'extra_works', 'tutanak': 'tutanak', 'depo': 'depo',
    'photos': 'fotograf',
    'harita': 'kolon',
    'punch': 'punch',
    'daily-summary': 'rapor',
}


def _user_public(u):
    return {
        'id': u['id'], 'username': u['username'], 'full_name': u['full_name'],
        'role': u['role'], 'is_admin': bool(u['is_admin']), 'is_active': bool(u['is_active']),
        'permissions': ({m: 'edit' for m in PERMISSION_MODULES} if u['is_admin'] else _json_or(u['permissions'], {})),
        'site_ids': ('all' if (u['is_admin'] or u['site_ids'] == 'all') else _json_or(u['site_ids'], [])),
    }


def _json_or(s, default):
    try:
        return json.loads(s) if s else default
    except Exception:
        return default


def current_user():
    if 'cur_user' in g.__dict__:
        return g.cur_user
    uid = session.get('uid')
    u = None
    if uid:
        conn = get_db()
        u = conn.execute('SELECT * FROM users WHERE id=?', (uid,)).fetchone()
        conn.close()
    g.cur_user = u
    return u


def user_perms(row):
    if row['is_admin']:
        return {m: 'edit' for m in PERMISSION_MODULES}
    return _json_or(row['permissions'], {})


def user_can(row, module, need):
    if row['is_admin']:
        return True
    have = (user_perms(row) or {}).get(module, 'none')
    return LEVEL_RANK.get(have, 0) >= LEVEL_RANK.get(need, 0)


def user_sites(row):
    if row['is_admin'] or row['site_ids'] == 'all':
        return 'all'
    return _json_or(row['site_ids'], [])


def user_site_allowed(row, sid):
    s = user_sites(row)
    return s == 'all' or sid in s


def sayi(deger, varsayilan=0):
    """İstek gövdesinden gelen değeri tam sayıya çevirir.

    Arayüz boş bir seçimi `null` olarak gönderiyor; `d.get('x', 0)` bu
    durumda 0 değil None döndüğü için int(None) patlıyordu (27 Ara 2026,
    makine kartı güncellemesi 500 veriyordu).
    """
    try:
        if deger is None or deger == '':
            return varsayilan
        return int(float(deger))
    except (TypeError, ValueError):
        return varsayilan


def ondalik(deger, varsayilan=0.0):
    """Aynısının ondalıklı hâli."""
    try:
        if deger is None or deger == '':
            return varsayilan
        return float(deger)
    except (TypeError, ValueError):
        return varsayilan


def metin(d, anahtar, varsayilan=''):
    """Gövdedeki metin alanı — eksik ya da null olsa da patlamaz."""
    v = d.get(anahtar, varsayilan)
    return (v if isinstance(v, str) else ('' if v is None else str(v))).strip()


# Giriş yapılmadan da erişilebilir yollar. sw.js ve manifest burada olmalı:
# service worker giriş ekranındayken de kaydolur, uygulamanın çevrimdışı
# açılabilmesi buna bağlı.
PUBLIC_PATHS = {'/', '/health', '/api/auth/login', '/sw.js', '/manifest.webmanifest',
                '/bakim', '/api/bakim-durumu'}


# Bakım sırasında da açık kalan yollar: sağlık kontrolü, bakım sayfasının
# kendisi ve giriş uçları (yönetici bakım sırasında girip işini yapabilmeli).
BAKIM_SERBEST = {'/health', '/bakim', '/sw.js', '/manifest.webmanifest',
                 '/api/bakim-durumu', '/api/auth/login', '/api/auth/logout', '/api/auth/me'}


@app.before_request
def _bakim_bariyeri():
    """Bakım açıkken yönetici dışındaki herkes için uygulamayı kapatır."""
    if request.method == 'OPTIONS':
        return
    bakim = bakim_oku()
    if not bakim:
        return
    p = request.path
    if p in BAKIM_SERBEST or p.startswith('/static') or p.startswith('/favicon'):
        return
    u = current_user()
    if u and u['is_active'] and u['is_admin']:
        return                      # bakımı yapan yönetici çalışmaya devam eder
    if p.startswith('/api/'):
        return jsonify({'error': bakim.get('mesaj') or 'Bakım çalışması sürüyor',
                        'bakim': True}), 503
    return bakim_sayfasi(), 503


@app.before_request
def _enforce_auth():
    if request.method == 'OPTIONS':
        return
    p = request.path
    if p in PUBLIC_PATHS or p.startswith('/static') or p.startswith('/favicon'):
        return
    if not p.startswith('/api/'):
        return
    u = current_user()
    if not u:
        return jsonify({'error': 'auth_required'}), 401
    if not u['is_active']:
        return jsonify({'error': 'Hesabınız pasif'}), 403
    if u['is_admin']:
        return
    if p.startswith('/api/auth/') or p == '/api/roles':
        return
    if p.startswith('/api/users'):
        return jsonify({'error': 'forbidden'}), 403          # kullanıcı yönetimi = admin
    if p.startswith('/api/admin'):
        return jsonify({'error': 'forbidden'}), 403          # yedek indirme = admin
    if p == '/api/sites':
        if request.method == 'GET':
            return
        return jsonify({'error': 'forbidden'}), 403          # saha oluştur = admin
    m = re.match(r'^/api/sites/(\d+)(?:/(.*))?$', p)
    if m:
        sid = int(m.group(1)); sub = m.group(2) or ''
        if not user_site_allowed(u, sid):
            return jsonify({'error': 'Bu sahaya erişiminiz yok'}), 403
        if sub == '':
            if request.method == 'GET':
                return
            return jsonify({'error': 'forbidden'}), 403      # saha düzenle/sil = admin
        seg = sub.split('/')[0]
        if seg == 'modules':
            if request.method == 'GET':
                return
            return jsonify({'error': 'forbidden'}), 403      # modül aç/kapat = admin
        module = SEGMENT_MODULE.get(seg)
        if module is None:
            return
        need = 'view' if request.method == 'GET' else 'edit'
        if not user_can(u, module, need):
            return jsonify({'error': 'Bu modül için yetkiniz yok'}), 403
        return
    return


@app.route('/api/auth/login', methods=['POST'])
def auth_login():
    d = request.json or {}
    username = (d.get('username') or '').strip().lower()
    password = d.get('password') or ''
    conn = get_db()
    row = conn.execute('SELECT * FROM users WHERE username=?', (username,)).fetchone()
    conn.close()
    if not row or not check_password_hash(row['password_hash'], password):
        return jsonify({'error': 'Kullanıcı adı veya şifre hatalı'}), 401
    if not row['is_active']:
        return jsonify({'error': 'Hesabınız pasif'}), 403
    session.permanent = True
    session['uid'] = row['id']
    return jsonify({'user': _user_public(row)})


@app.route('/api/auth/logout', methods=['POST'])
def auth_logout():
    session.clear()
    return jsonify({'ok': True})


@app.route('/api/auth/me')
def auth_me():
    u = current_user()
    if not u:
        return jsonify({'error': 'auth_required'}), 401
    return jsonify({'user': _user_public(u)})


@app.route('/api/auth/change-password', methods=['POST'])
def auth_change_password():
    u = current_user()
    if not u:
        return jsonify({'error': 'auth_required'}), 401
    d = request.json or {}
    if not check_password_hash(u['password_hash'], d.get('old_password') or ''):
        return jsonify({'error': 'Mevcut şifre hatalı'}), 400
    new = d.get('new_password') or ''
    if len(new) < 4:
        return jsonify({'error': 'Yeni şifre en az 4 karakter olmalı'}), 400
    conn = get_db()
    conn.execute('UPDATE users SET password_hash=? WHERE id=?', (generate_password_hash(new), u['id']))
    conn.commit(); conn.close()
    return jsonify({'ok': True})


@app.route('/api/roles')
def list_roles():
    return jsonify({
        'roles':   [{'id': k, 'label': v['label'], 'is_admin': v['is_admin'], 'perms': v['perms']}
                    for k, v in ROLE_TEMPLATES.items()],
        'modules': [{'id': m, 'label': MODULE_LABELS_TR[m]} for m in PERMISSION_MODULES],
        'levels':  [{'id': 'none', 'label': 'Yok'}, {'id': 'view', 'label': 'Görüntüle'}, {'id': 'edit', 'label': 'Düzenle'}],
    })


@app.route('/api/users', methods=['GET'])
def list_users():
    conn = get_db()
    rows = conn.execute('SELECT * FROM users ORDER BY is_admin DESC, username').fetchall()
    conn.close()
    return jsonify([_user_public(r) for r in rows])


@app.route('/api/users', methods=['POST'])
def create_user():
    d = request.json or {}
    username = (d.get('username') or '').strip().lower()
    password = d.get('password') or ''
    if not username or not password:
        return jsonify({'error': 'Kullanıcı adı ve şifre zorunlu'}), 400
    role = d.get('role') or 'custom'
    tmpl = ROLE_TEMPLATES.get(role, ROLE_TEMPLATES['custom'])
    is_admin = 1 if (d.get('is_admin') if d.get('is_admin') is not None else tmpl['is_admin']) else 0
    perms = d.get('permissions') if isinstance(d.get('permissions'), dict) else dict(tmpl['perms'])
    sids = d.get('site_ids', 'all')
    site_val = 'all' if sids == 'all' else json.dumps([int(x) for x in sids])
    conn = get_db()
    try:
        conn.execute('''INSERT INTO users (username,password_hash,full_name,role,is_admin,permissions,site_ids,is_active)
                        VALUES (?,?,?,?,?,?,?,1)''',
                     (username, generate_password_hash(password), (d.get('full_name') or '').strip(),
                      role, is_admin, json.dumps(perms, ensure_ascii=False), site_val))
        conn.commit()
    except sqlite3.IntegrityError:
        conn.close(); return jsonify({'error': 'Bu kullanıcı adı zaten kullanımda'}), 400
    conn.close()
    return jsonify({'ok': True})


@app.route('/api/users/<int:uid>', methods=['PUT'])
def update_user(uid):
    d = request.json or {}
    conn = get_db()
    row = conn.execute('SELECT * FROM users WHERE id=?', (uid,)).fetchone()
    if not row:
        conn.close(); return jsonify({'error': 'Kullanıcı bulunamadı'}), 404
    fields, vals = [], []
    if 'full_name' in d: fields.append('full_name=?'); vals.append((d.get('full_name') or '').strip())
    if 'role' in d: fields.append('role=?'); vals.append(d.get('role') or 'custom')
    if 'is_admin' in d: fields.append('is_admin=?'); vals.append(1 if d.get('is_admin') else 0)
    if 'is_active' in d: fields.append('is_active=?'); vals.append(1 if d.get('is_active') else 0)
    if isinstance(d.get('permissions'), dict):
        fields.append('permissions=?'); vals.append(json.dumps(d['permissions'], ensure_ascii=False))
    if 'site_ids' in d:
        sv = 'all' if d['site_ids'] == 'all' else json.dumps([int(x) for x in d['site_ids']])
        fields.append('site_ids=?'); vals.append(sv)
    if d.get('password'):
        fields.append('password_hash=?'); vals.append(generate_password_hash(d['password']))
    if fields:
        vals.append(uid)
        conn.execute(f'UPDATE users SET {", ".join(fields)} WHERE id=?', vals)
        conn.commit()
    conn.close()
    return jsonify({'ok': True})


@app.route('/api/users/<int:uid>', methods=['DELETE'])
def delete_user(uid):
    conn = get_db()
    row = conn.execute('SELECT is_admin FROM users WHERE id=?', (uid,)).fetchone()
    if row and row['is_admin']:
        admins = conn.execute('SELECT COUNT(*) c FROM users WHERE is_admin=1').fetchone()['c']
        if admins <= 1:
            conn.close(); return jsonify({'error': 'Son admin hesabı silinemez'}), 400
    conn.execute('DELETE FROM users WHERE id=?', (uid,))
    conn.commit(); conn.close()
    return jsonify({'ok': True})


def seed_admin():
    conn = get_db()
    n = conn.execute('SELECT COUNT(*) c FROM users').fetchone()['c']
    if n == 0:
        conn.execute('''INSERT INTO users (username,password_hash,full_name,role,is_admin,permissions,site_ids,is_active)
                        VALUES (?,?,?,?,1,?,?,1)''',
                     ('admin', generate_password_hash('admin'), 'Yönetici', 'admin',
                      json.dumps({m: 'edit' for m in PERMISSION_MODULES}, ensure_ascii=False), 'all'))
        conn.commit()
    conn.close()


def setup_secret():
    sk = os.environ.get('SECRET_KEY')
    if not sk:
        conn = get_db()
        row = conn.execute("SELECT value FROM app_settings WHERE key='secret_key'").fetchone()
        if row and row['value']:
            sk = row['value']
        else:
            sk = secrets.token_hex(32)
            conn.execute("INSERT OR REPLACE INTO app_settings (key,value) VALUES ('secret_key',?)", (sk,))
            conn.commit()
        conn.close()
    app.secret_key = sk
    app.config['PERMANENT_SESSION_LIFETIME'] = timedelta(days=30)
    app.config['SESSION_COOKIE_HTTPONLY'] = True
    app.config['SESSION_COOKIE_SAMESITE'] = 'Lax'

# ─── SITES ─────────────────────────────────────────────────────────────

@app.route('/api/sites', methods=['GET'])
def get_sites():
    conn = get_db()
    sites = conn.execute('SELECT * FROM sites ORDER BY created_at DESC').fetchall()
    u = current_user()
    allowed = user_sites(u) if u else 'all'
    result = []
    for s in sites:
        if allowed != 'all' and s['id'] not in allowed:
            continue
        sd = dict(s)
        sd['work_progress']    = calc_work_progress(s['id'], conn)
        sd['bom_progress']     = calc_bom_progress(s['id'], conn)
        sd['finance_progress'] = calc_finance_progress(s['id'], conn)
        sd['progress']         = sd['work_progress']
        result.append(sd)
    conn.close()
    return jsonify(result)

@app.route('/api/sites', methods=['POST'])
def add_site():
    d = request.json
    conn = get_db()
    c = conn.cursor()
    system_type = 'tracker' if str(d.get('system_type', 'fixed')).lower().startswith('track') else 'fixed'
    c.execute(
        'INSERT INTO sites (name, capacity_mw, location, start_date, company, system_type, site_manager)'
        ' VALUES (?,?,?,?,?,?,?)',
        (d['name'], d.get('capacity_mw', 0), d.get('location', ''), d.get('start_date', ''),
         d.get('company', ''), system_type, (d.get('site_manager') or '').strip())
    )
    site_id = c.lastrowid
    kalemler = work_items_for(system_type)
    for (sec_id, name, itype, qty) in kalemler:
        c.execute('INSERT INTO work_items (site_id, section_id, item_name, item_type, planned_qty) VALUES (?,?,?,?,?)',
                  (site_id, sec_id, name, itype, qty))
    # Varsayılan pursantaj (bölüm içinde toplam %100)
    for sec_id in dict.fromkeys(k[0] for k in kalemler):
        adlar = [k[1] for k in kalemler if k[0] == sec_id]
        agirlik = montaj_varsayilan_agirliklar(system_type, sec_id, adlar)
        satirlar = c.execute('SELECT id FROM work_items WHERE site_id=? AND section_id=? ORDER BY id',
                             (site_id, sec_id)).fetchall()
        for i, r in enumerate(satirlar):
            c.execute('UPDATE work_items SET weight=? WHERE id=?', (agirlik.get(i, 0.0), r[0]))
    # Varsayılan elektrik BOM kalemleri ('Elektrik' kategorisi)
    for (code, name, unit) in DEFAULT_BOM_ELEKTRIK:
        c.execute('INSERT INTO bom_items (site_id, part_code, category, material_name, unit, planned_qty) VALUES (?,?,?,?,?,0)',
                  (site_id, code, 'Elektrik', name, unit))
    try:
        c.execute('UPDATE sites SET elektrik_seeded=1 WHERE id=?', (site_id,))
    except Exception:
        pass
    conn.commit()
    conn.close()
    return jsonify({'id': site_id})

@app.route('/api/sites/<int:sid>', methods=['GET'])
def get_site(sid):
    conn = get_db()
    s = conn.execute('SELECT * FROM sites WHERE id=?', (sid,)).fetchone()
    if not s:
        conn.close()
        return jsonify({'error': 'Bulunamadı'}), 404
    sd = dict(s)
    sd['work_progress'] = calc_work_progress(sid, conn)
    sd['bom_progress']  = calc_bom_progress(sid, conn)
    sd['progress']      = sd['work_progress']
    conn.close()
    return jsonify(sd)

@app.route('/api/sites/<int:sid>', methods=['PUT'])
def update_site(sid):
    d = request.json
    conn = get_db()
    system_type = 'tracker' if str(d.get('system_type', 'fixed')).lower().startswith('track') else 'fixed'
    conn.execute(
        'UPDATE sites SET name=?, capacity_mw=?, location=?, start_date=?, company=?, system_type=?,'
        ' site_manager=? WHERE id=?',
        (d['name'], d.get('capacity_mw', 0), d.get('location', ''), d.get('start_date', ''),
         d.get('company', ''), system_type, (d.get('site_manager') or '').strip(), sid)
    )
    conn.commit()
    conn.close()
    return jsonify({'ok': True})

@app.route('/api/sites/<int:sid>', methods=['DELETE'])
def delete_site(sid):
    conn = get_db()
    conn.execute('DELETE FROM sites WHERE id=?', (sid,))
    conn.commit()
    conn.close()
    return jsonify({'ok': True})

# ─── WORK ITEMS ────────────────────────────────────────────────────────

@app.route('/api/sites/<int:sid>/work-items', methods=['GET'])
def get_work_items(sid):
    conn = get_db()
    rows = conn.execute(
        'SELECT * FROM work_items WHERE site_id=? ORDER BY section_id, sort_order, id', (sid,)
    ).fetchall()
    bom_cache = conn.execute(
        'SELECT id, material_name, category, part_code FROM bom_items WHERE site_id=?', (sid,)
    ).fetchall()
    srow = conn.execute('SELECT system_type FROM sites WHERE id=?', (sid,)).fetchone()
    stype = ((srow['system_type'] if srow else '') or 'fixed').lower()
    harita_bagli_ids = (set(harita_montaj_kalemleri(conn, sid))
                        if harita_montaj_bagli_mi(conn, sid) else set())
    panel_total = None
    if stype == 'tracker':
        prow = conn.execute('SELECT total_panel_count FROM site_parameters WHERE site_id=?', (sid,)).fetchone()
        panel_total = (prow['total_panel_count'] or 0) if prow else 0
    conn2 = conn  # aynı bağlantı
    result = {}
    for sec in WORK_SECTIONS:
        items = [dict(r) for r in rows if r['section_id'] == sec['id']]
        for it in items:
            if it['item_type'] == 'checkbox':
                it['progress'] = 100.0 if it['actual_qty'] >= 1 else 0.0
            elif it['planned_qty'] > 0:
                it['progress'] = round(min(100.0, it['actual_qty'] / it['planned_qty'] * 100), 1)
            else:
                it['progress'] = 0.0
            # Sahaya gelen (sevk edilen) miktar — saha tipine göre kaynaktan
            if it['item_type'] != 'checkbox':
                if stype == 'tracker':
                    it['shipped'] = montaj_shipped_tracker(conn2, sid, it['item_name'], bom_cache, panel_total)
                else:
                    it['shipped'] = montaj_shipped(conn2, sid, it['item_name'], bom_cache)
            else:
                it['shipped'] = None
            # Haritaya bağlı kalemler elle girilmez; arayüz bunları kilitler
            it['harita_bagli'] = 1 if it['id'] in harita_bagli_ids else 0
        result[sec['id']] = {**sec, 'items': items, 'progress': 0.0,
                             'weight_total': round(sum(i.get('weight') or 0 for i in items), 2)}
    yuzde, overall = montaj_ilerleme(sid, conn)
    bolum_w = montaj_bolum_agirliklari(sid, conn)
    for sec_id, veri in result.items():
        veri['progress'] = yuzde.get(sec_id, 0.0)
        veri['weight'] = bolum_w.get(sec_id)
    conn.close()
    return jsonify({'sections': result, 'overall': overall,
                    'harita_work_item_ids': sorted(harita_bagli_ids),
                    'section_order': [s['id'] for s in WORK_SECTIONS]})

@app.route('/api/sites/<int:sid>/work-items', methods=['POST'])
def add_work_item(sid):
    d = request.json
    conn = get_db()
    c = conn.cursor()
    son = c.execute("SELECT COALESCE(MAX(MAX(sort_order, id)), 0) + 1 FROM work_items WHERE site_id=? AND section_id=?", (sid, d['section_id'])).fetchone()[0]
    c.execute('INSERT INTO work_items (site_id, section_id, item_name, item_type, planned_qty, sort_order) '
              'VALUES (?,?,?,?,?,?)',
              (sid, d['section_id'], d['item_name'], d.get('item_type', 'adet'), d.get('planned_qty', 0), son))
    conn.commit()
    item_id = c.lastrowid
    conn.close()
    return jsonify({'id': item_id})

@app.route('/api/sites/<int:sid>/work-items/<int:wid>', methods=['PUT'])
def update_work_item(sid, wid):
    d = request.json
    conn = get_db()
    fields = []
    vals   = []
    for col in ('actual_qty', 'planned_qty', 'item_name', 'item_type'):
        if col in d:
            fields.append(f'{col}=?')
            vals.append(d[col])
    if fields:
        conn.execute(f'UPDATE work_items SET {",".join(fields)} WHERE id=? AND site_id=?',
                     vals + [wid, sid])
        conn.commit()
    conn.close()
    return jsonify({'ok': True})

@app.route('/api/sites/<int:sid>/work-items/weights', methods=['PUT'])
def set_work_item_weights(sid):
    """Pursantaj: kalem ağırlıkları (bölüm içinde toplam 100) + bölüm ağırlığı.

    Gövde: {"sections": {"insaat": {"weight": 70, "items": {"12": 15, "13": 0}}}}
    Bölüm ağırlığı null/0 ise bölümler eşit sayılır.
    """
    d = request.get_json(force=True, silent=True) or {}
    bolumler = d.get('sections') or {}
    conn = get_db()
    gecerli = {r['id']: r['section_id'] for r in conn.execute(
        'SELECT id, section_id FROM work_items WHERE site_id=?', (sid,))}
    try:
        for sec_id, veri in bolumler.items():
            kalemler = (veri or {}).get('items') or {}
            for ham_id, ham_w in kalemler.items():
                iid = int(ham_id)
                if gecerli.get(iid) != sec_id:
                    conn.close()
                    return jsonify({'error': 'Kalem bu bölüme ait değil'}), 400
                w = round(max(0.0, min(100.0, float(ham_w or 0))), 4)
                conn.execute('UPDATE work_items SET weight=? WHERE id=? AND site_id=?', (w, iid, sid))
            if 'weight' in (veri or {}):
                bw = veri.get('weight')
                bw = 0.0 if bw in (None, '') else round(max(0.0, min(100.0, float(bw))), 4)
                conn.execute('INSERT INTO work_section_weights (site_id, section_id, weight) VALUES (?,?,?) '
                             'ON CONFLICT(site_id, section_id) DO UPDATE SET weight=excluded.weight',
                             (sid, sec_id, bw))
    except (TypeError, ValueError):
        conn.rollback()
        conn.close()
        return jsonify({'error': 'Pursantaj değerleri sayı olmalı'}), 400
    conn.commit()
    yuzde, genel = montaj_ilerleme(sid, conn)
    conn.close()
    return jsonify({'ok': True, 'sections': yuzde, 'overall': genel})


@app.route('/api/sites/<int:sid>/work-items/order', methods=['PUT'])
def set_work_items_order(sid):
    """İş kalemlerinin görünme sırası: gönderilen id dizisi sırayla numaralanır.

    Sıra hem Montaj ekranında hem günlük raporda geçerli. Her işveren farklı
    sıralama istediği için rapor koduna gömülü değil, sahanın verisinde durur.
    """
    d = request.json or {}
    try:
        ids = [int(x) for x in (d.get('ids') or [])]
    except (TypeError, ValueError):
        return jsonify({'error': 'Geçersiz liste'}), 400
    if not ids or len(set(ids)) != len(ids):
        return jsonify({'error': 'Sıralanacak kalem listesi geçersiz'}), 400
    conn = get_db()
    q = ','.join('?' * len(ids))
    gecerli = {r['id'] for r in conn.execute(
        f'SELECT id FROM work_items WHERE site_id=? AND id IN ({q})', (sid, *ids))}
    if len(gecerli) != len(ids):
        conn.close()
        return jsonify({'error': 'Bu sahaya ait olmayan iş kalemi'}), 400
    for i, wid in enumerate(ids, start=1):
        conn.execute('UPDATE work_items SET sort_order=? WHERE id=? AND site_id=?', (i, wid, sid))
    conn.commit()
    conn.close()
    return jsonify({'ok': True, 'sayi': len(ids)})


@app.route('/api/sites/<int:sid>/work-items/<int:wid>', methods=['DELETE'])
def delete_work_item(sid, wid):
    conn = get_db()
    conn.execute('DELETE FROM work_items WHERE id=? AND site_id=?', (wid, sid))
    conn.commit()
    conn.close()
    return jsonify({'ok': True})

@app.route('/api/sites/<int:sid>/work-items/batch-add', methods=['POST'])
def batch_add_work_items(sid):
    """Gerçekleşen veri ekle: mode='delta' → actual += value, mode='set' → actual = value"""
    d = request.json or {}
    conn = get_db()
    for entry in d.get('items', []):
        wid  = int(entry.get('id', 0))
        mode = entry.get('mode', 'delta')
        val  = float(entry.get('value', 0))
        if not wid:
            continue
        if mode == 'set':
            conn.execute('UPDATE work_items SET actual_qty=? WHERE id=? AND site_id=?', (val, wid, sid))
        elif val != 0:
            conn.execute('UPDATE work_items SET actual_qty=actual_qty+? WHERE id=? AND site_id=?', (val, wid, sid))
    conn.commit()
    conn.close()
    return jsonify({'ok': True})

@app.route('/api/sites/<int:sid>/work-items/template')
def work_items_template(sid):
    conn = get_db()
    site  = conn.execute('SELECT * FROM sites WHERE id=?', (sid,)).fetchone()
    items = conn.execute(
        'SELECT * FROM work_items WHERE site_id=? ORDER BY section_id, sort_order, id', (sid,)
    ).fetchall()
    conn.close()

    sec_labels = {s['id']: s['label'] for s in WORK_SECTIONS}
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = 'İş Takibi'

    from openpyxl.styles import Font, PatternFill, Alignment
    blue_fill = PatternFill('solid', start_color='1E3350')
    hdr_font  = Font(bold=True, color='FFFFFF', name='Arial')
    ws.append([f"Saha: {site['name'] if site else ''}", '', '', '', ''])
    ws.append(['Bölüm', 'İş Kalemi', 'Tür', 'Planlanan', 'Gerçekleşen'])
    for cell in ws[2]:
        cell.font = hdr_font
        cell.fill = blue_fill
        cell.alignment = Alignment(horizontal='center')
    ws.column_dimensions['A'].width = 20
    ws.column_dimensions['B'].width = 30
    ws.column_dimensions['C'].width = 12
    ws.column_dimensions['D'].width = 14
    ws.column_dimensions['E'].width = 14
    for item in items:
        ws.append([
            sec_labels.get(item['section_id'], item['section_id']),
            item['item_name'],
            item['item_type'],
            item['planned_qty'] if item['item_type'] != 'checkbox' else '—',
            ''
        ])
    output    = io.BytesIO()
    wb.save(output)
    output.seek(0)
    safe_name = tr(site['name'] if site else 'saha').replace(' ', '_')
    return send_file(output,
                     mimetype='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
                     as_attachment=True, download_name=f'is_takibi_{safe_name}.xlsx')

@app.route('/api/sites/<int:sid>/work-items/upload', methods=['POST'])
def upload_work_items(sid):
    if 'file' not in request.files:
        return jsonify({'error': 'Dosya yok'}), 400
    try:
        wb   = openpyxl.load_workbook(request.files['file'], data_only=True)
        ws   = wb.active
        conn = get_db()

        # Mevcut iş kalemlerini isme göre indeksle: {(section_id, norm_name): id}
        existing = conn.execute(
            'SELECT id, section_id, item_name FROM work_items WHERE site_id=?', (sid,)
        ).fetchall()
        item_index = {(r['section_id'], r['item_name'].strip().lower()): r['id'] for r in existing}

        sec_label_map = {s['label'].strip().lower(): s['id'] for s in WORK_SECTIONS}

        updated = 0
        for row in ws.iter_rows(min_row=3, values_only=True):  # İlk 2 satır başlık
            if not row[0]:
                continue
            sec_label  = str(row[0]).strip()
            item_name  = str(row[1]).strip() if row[1] else ''
            item_type  = str(row[2]).strip() if row[2] else 'adet'
            planned    = row[3]
            actual     = row[4]

            sec_id = sec_label_map.get(sec_label.lower())
            if not sec_id or not item_name:
                continue

            # Planlanan ve gerçekleşen değerleri parse et
            try:
                planned_val = float(planned) if planned not in (None, '', '—') else None
            except (ValueError, TypeError):
                planned_val = None
            try:
                actual_val = float(actual) if actual not in (None, '') else None
            except (ValueError, TypeError):
                actual_val = None

            item_id = item_index.get((sec_id, item_name.lower()))
            if item_id:
                # Mevcut kalem — güncelle
                fields, vals = [], []
                if planned_val is not None and item_type != 'checkbox':
                    fields.append('planned_qty=?'); vals.append(planned_val)
                if actual_val is not None:
                    fields.append('actual_qty=?'); vals.append(actual_val)
                if fields:
                    conn.execute(f'UPDATE work_items SET {",".join(fields)} WHERE id=?', vals + [item_id])
                    updated += 1
            else:
                # Yeni kalem — ekle
                p = planned_val if planned_val is not None else 0
                a = actual_val  if actual_val  is not None else 0
                son = conn.execute("SELECT COALESCE(MAX(MAX(sort_order, id)), 0) + 1 FROM work_items WHERE site_id=? AND section_id=?", (sid, sec_id)).fetchone()[0]
                conn.execute(
                    'INSERT INTO work_items (site_id, section_id, item_name, item_type, planned_qty, actual_qty, sort_order) '
                    'VALUES (?,?,?,?,?,?,?)',
                    (sid, sec_id, item_name, item_type, p, a, son)
                )
                updated += 1

        conn.commit()
        conn.close()
        return jsonify({'ok': True, 'updated': updated})
    except Exception as e:
        import traceback
        return jsonify({'error': str(e), 'detail': traceback.format_exc()}), 500

# ─── BOM ───────────────────────────────────────────────────────────────

@app.route('/api/sites/<int:sid>/bom', methods=['GET'])
def get_bom(sid):
    conn = get_db()
    items = bom_sirali(conn.execute('SELECT * FROM bom_items WHERE site_id=?', (sid,)).fetchall(),
                       bom_kategori_sirasi(conn, sid))
    result = []
    for item in items:
        row = conn.execute(
            'SELECT COALESCE(SUM(quantity),0) as t, COALESCE(SUM(quantity_ton),0) as tt FROM shipments WHERE bom_item_id=?',
            (item['id'],)
        ).fetchone()
        shipped     = row['t']
        shipped_ton = row['tt']
        i = dict(item)
        plan_qty = i.get('planned_qty') or 0
        plan_ton = i.get('planned_ton') or 0
        i['shipped']       = shipped
        i['remaining']     = plan_qty - shipped
        i['pct']           = round(shipped / plan_qty * 100 if plan_qty > 0 else 0, 1)
        i['shipped_ton']   = shipped_ton
        i['remaining_ton'] = plan_ton - shipped_ton
        i['pct_ton']       = round(shipped_ton / plan_ton * 100 if plan_ton > 0 else 0, 1)
        result.append(i)
    conn.close()
    return jsonify(result)

def bom_kategori_sirasi(conn, sid):
    """Sahanın kategori sırası: {kategori: sıra}. Kayıt yoksa boş döner."""
    try:
        return {r['category']: r['sira'] for r in conn.execute(
            'SELECT category, sira FROM bom_kategori_sira WHERE site_id=?', (sid,))}
    except sqlite3.OperationalError:
        return {}


def bom_sirali(satirlar, kategori_sira):
    """BOM satırlarını kategori sırası → kalem sırası → id ile dizer."""
    def anahtar(r):
        kat = (r['category'] if not isinstance(r, dict) else r.get('category')) or 'Diğer'
        sira = (r['sort_order'] if not isinstance(r, dict) else r.get('sort_order')) or 0
        rid = r['id'] if not isinstance(r, dict) else r.get('id')
        return (kategori_sira.get(kat, 10_000), kat, sira, rid)
    return sorted(satirlar, key=anahtar)


def bom_sade(deger):
    return re.sub(r'\s+', ' ', str(deger or '')).strip().lower()


class BomEslestirici:
    """Yeni BOM satırlarını mevcut satırlarla eşler.

    Parça kodu tek başına yetmiyor (aynı sahada 'CIVATA' on kez geçebiliyor),
    ad da yetmiyor. Üstelik aynı BOM farklı dosya biçimlerinde yüklenince
    kod kimi zaman hiç gelmiyor. Bu yüzden kademeli bakılır:
    (1) kod+ad, (2) yalnız ad, (3) yalnız kod. Eşleşen satırın id'si korunur,
    böylece ona bağlı sevkiyatlar ve depo kayıtları yaşamaya devam eder.
    """

    def __init__(self, satirlar):
        self.tam, self.ad, self.kod, self.kullanilan = {}, {}, {}, set()
        self.hepsi = []
        for r in satirlar:
            bid, kod, adi = r['id'], bom_sade(r['part_code']), bom_sade(r['material_name'])
            self.hepsi.append(bid)
            self.tam.setdefault((kod, adi), []).append(bid)
            if adi:
                self.ad.setdefault(adi, []).append(bid)
            if kod:
                self.kod.setdefault(kod, []).append(bid)

    def _ilk_bos(self, dizin, anahtar):
        for bid in dizin.get(anahtar, ()):
            if bid not in self.kullanilan:
                self.kullanilan.add(bid)
                return bid
        return None

    def esle(self, part_code, material_name):
        kod, adi = bom_sade(part_code), bom_sade(material_name)
        return (self._ilk_bos(self.tam, (kod, adi))
                or (adi and self._ilk_bos(self.ad, adi))
                or (kod and self._ilk_bos(self.kod, kod))
                or None)

    def artanlar(self):
        return [b for b in self.hepsi if b not in self.kullanilan]


def bom_bagli_satirlar(conn, sid):
    """Silinmesi veri kaybına yol açacak BOM satırları (sevkiyat / depo bağı)."""
    bagli = {r[0] for r in conn.execute(
        'SELECT DISTINCT bom_item_id FROM shipments WHERE site_id=?', (sid,)) if r[0]}
    try:
        bagli |= {r[0] for r in conn.execute(
            'SELECT DISTINCT bom_item_id FROM depo_items WHERE site_id=? AND bom_item_id IS NOT NULL',
            (sid,)) if r[0]}
    except sqlite3.OperationalError:
        pass
    return bagli


@app.route('/api/sites/<int:sid>/bom/order', methods=['GET', 'PUT'])
def set_bom_order(sid):
    """Sevkiyat listesinin sırası: kategoriler ve kategori içi kalemler.

    Rapor ve ekran aynı sırayı kullanır. Yalnız gönderilen kısım güncellenir;
    kategori listesi gönderilmezse kategori sırası korunur.
    """
    conn = get_db()
    if request.method == 'GET':
        sira = bom_kategori_sirasi(conn, sid)
        conn.close()
        return jsonify({'kategoriler': [k for k, _ in sorted(sira.items(), key=lambda x: x[1])]})
    d = request.json or {}
    kategoriler = d.get('kategoriler')
    if isinstance(kategoriler, list) and kategoriler:
        conn.execute('DELETE FROM bom_kategori_sira WHERE site_id=?', (sid,))
        for i, kat in enumerate(kategoriler):
            ad = metin({'k': kat}, 'k')
            if ad:
                conn.execute('INSERT OR REPLACE INTO bom_kategori_sira (site_id, category, sira) '
                             'VALUES (?,?,?)', (sid, ad, i))
    ids = d.get('ids')
    if isinstance(ids, list) and ids:
        for i, bid in enumerate(ids):
            conn.execute('UPDATE bom_items SET sort_order=? WHERE id=? AND site_id=?',
                         (i, sayi(bid), sid))
    conn.commit()
    conn.close()
    return jsonify({'ok': True})


@app.route('/api/sites/<int:sid>/bom/upload', methods=['POST'])
def upload_bom(sid):
    if 'file' not in request.files:
        return jsonify({'error': 'Dosya yok'}), 400
    try:
        file = request.files['file']

        # 1) FieldReport şablonu (uygulamadan indirilip doldurulan dosya)
        items = parse_fieldreport_bom(file)

        # 2) Vergo (fixed) BOM formatı
        if items is None:
            items = parse_vergo_bom(file)

        # 3) Tracker (NEXTracker) BOM formatı
        if items is None:
            items = parse_tracker_bom(file)

        if items is None:
            # 4) Fallback: basit 3-sütun format (Parça Adı | Birim | Miktar)
            file.seek(0)
            wb = openpyxl.load_workbook(file)
            ws = wb.active
            items = []
            for row in ws.iter_rows(min_row=2, values_only=True):
                if row[0]:
                    items.append({
                        'part_code':     '',
                        'category':      '',
                        'material_name': str(row[0]),
                        'unit':          str(row[1]) if row[1] else 'adet',
                        'planned_qty':   float(row[2]) if row[2] else 0
                    })

        if not items:
            return jsonify({'error': 'Dosyadan hiç kalem okunamadı. Mevcut BOM korundu.'}), 400

        # ── BOM satırları SİLİNİP yeniden yazılmıyor ───────────────────
        # Eskiden 'DELETE FROM bom_items' yapılıyordu; sevkiyatlar bom_item_id
        # üzerinden zincirleme siliniyor ve irsaliye geçmişi yok oluyordu.
        # Artık satırlar parça kodu + ad ile eşleştirilip GÜNCELLENİYOR,
        # böylece id'ler (dolayısıyla sevkiyat ve depo bağları) korunuyor.
        conn = get_db()
        eslestirici = BomEslestirici(conn.execute(
            'SELECT id, part_code, material_name FROM bom_items WHERE site_id=? ORDER BY id', (sid,)))

        eklenen = guncellenen = 0
        for item in items:
            bid = eslestirici.esle(item.get('part_code', ''), item['material_name'])
            if bid:
                conn.execute(
                    '''UPDATE bom_items SET part_code=?, category=?, material_name=?,
                         unit=?, planned_qty=?, planned_ton=? WHERE id=? AND site_id=?''',
                    (item.get('part_code', ''), item.get('category', ''),
                     item['material_name'], item.get('unit', 'adet'),
                     item.get('planned_qty', 0), item.get('planned_ton', 0) or 0, bid, sid))
                guncellenen += 1
            else:
                conn.execute(
                    '''INSERT INTO bom_items
                       (site_id, part_code, category, material_name, unit, planned_qty, planned_ton)
                       VALUES (?,?,?,?,?,?,?)''',
                    (sid, item.get('part_code', ''), item.get('category', ''),
                     item['material_name'], item.get('unit', 'adet'),
                     item.get('planned_qty', 0), item.get('planned_ton', 0) or 0))
                eklenen += 1

        # Yeni dosyada olmayan satırlar: sevkiyatı/depo bağı olan KALIR,
        # dokunulmamış olanlar silinir.
        artan = eslestirici.artanlar()
        bagli = bom_bagli_satirlar(conn, sid) if artan else set()
        silinen, korunan = 0, 0
        for bid in artan:
            if bid in bagli:
                korunan += 1
                continue
            conn.execute('DELETE FROM bom_items WHERE id=? AND site_id=?', (bid, sid))
            silinen += 1
        conn.commit()
        conn.close()

        # Kategori bazlı özet hesapla
        cats = {}
        for item in items:
            c = item.get('category') or 'Genel'
            cats[c] = cats.get(c, 0) + 1

        return jsonify({'ok': True, 'count': len(items), 'categories': cats,
                        'eklenen': eklenen, 'guncellenen': guncellenen,
                        'silinen': silinen, 'korunan': korunan})
    except Exception as e:
        import traceback
        return jsonify({'error': str(e), 'detail': traceback.format_exc()}), 500

@app.route('/api/sites/<int:sid>/bom', methods=['POST'])
def add_bom_item(sid):
    d = request.json
    conn = get_db()
    c = conn.cursor()
    c.execute(
        '''INSERT INTO bom_items (site_id, part_code, category, material_name, unit, planned_qty, planned_ton)
           VALUES (?,?,?,?,?,?,?)''',
        (sid, d.get('part_code', ''), d.get('category', ''),
         d['material_name'], d.get('unit', 'adet'),
         float(d.get('planned_qty', 0) or 0), float(d.get('planned_ton', 0) or 0))
    )
    conn.commit()
    item_id = c.lastrowid
    conn.close()
    return jsonify({'id': item_id})

@app.route('/api/sites/<int:sid>/bom/<int:item_id>', methods=['PUT'])
def update_bom_item(sid, item_id):
    d = request.json or {}
    conn = get_db()
    # Sadece gönderilen alanları güncelle (inline plan kaydı için esnek)
    fields, vals = [], []
    for key, col in (('part_code', 'part_code'), ('category', 'category'),
                     ('material_name', 'material_name'), ('unit', 'unit')):
        if key in d:
            fields.append(f'{col}=?'); vals.append((d.get(key) or '').strip())
    for key in ('planned_qty', 'planned_ton'):
        if key in d:
            fields.append(f'{key}=?'); vals.append(float(d.get(key) or 0))
    if fields:
        vals.extend([item_id, sid])
        conn.execute(f'UPDATE bom_items SET {", ".join(fields)} WHERE id=? AND site_id=?', vals)
        conn.commit()
    conn.close()
    return jsonify({'ok': True})

@app.route('/api/sites/<int:sid>/bom/<int:item_id>', methods=['DELETE'])
def delete_bom_item(sid, item_id):
    conn = get_db()
    conn.execute('DELETE FROM bom_items WHERE id=? AND site_id=?', (item_id, sid))
    conn.commit()
    conn.close()
    return jsonify({'ok': True})

def build_bom_template_xlsx(site_name='', system_type='fixed', items=None):
    """Doldurulup geri yüklenebilen BOM şablonu üretir (BytesIO)."""
    from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
    from openpyxl.worksheet.datavalidation import DataValidation

    tracker = str(system_type).lower().startswith('track')
    cats = (['Torque Tubes', 'Piers', 'Supplemental Rails', 'Tracker Parts', 'Elektrik']
            if tracker else ['Çelik Yapı', 'Bağlantı Elemanları', 'Elektrik'])
    HEADERS = ['Kategori', 'Parça Kodu', 'Parça Adı', 'Birim', 'Planlanan (Adet)', 'Planlanan (Ton)']

    wb = openpyxl.Workbook()
    ws = wb.active; ws.title = 'BOM'
    navy = PatternFill('solid', start_color='1B3A6B')
    grayfill = PatternFill('solid', start_color='F3F4F6')
    thin = Side(style='thin', color='D0D5DD')
    border = Border(left=thin, right=thin, top=thin, bottom=thin)

    t = ws.cell(row=1, column=1, value=f"BOM Şablonu — {site_name or 'Saha'}")
    t.font = Font(bold=True, size=13, color='1B3A6B', name='Calibri')
    ws.cell(row=2, column=1,
            value='Aşağıdaki satırları doldurup uygulamadan yükleyin. Başlık satırını (4. satır) DEĞİŞTİRMEYİN.'
            ).font = Font(size=9, italic=True, color='6B7280', name='Calibri')

    for j, h in enumerate(HEADERS, start=1):
        c = ws.cell(row=4, column=j, value=h)
        c.font = Font(bold=True, color='FFFFFF', name='Calibri', size=10)
        c.fill = navy
        c.alignment = Alignment(horizontal='center', vertical='center', wrap_text=True)
        c.border = border
    ws.row_dimensions[4].height = 22

    for i, w in enumerate([24, 20, 46, 12, 17, 17], start=1):
        ws.column_dimensions[chr(64 + i)].width = w

    row = 5
    if items:
        for it in items:
            for j, v in enumerate([it['category'] or '', it['part_code'] or '', it['material_name'] or '',
                                   it['unit'] or 'adet', it['planned_qty'] or 0, it['planned_ton'] or 0], start=1):
                ws.cell(row=row, column=j, value=v).border = border
            row += 1
    else:
        examples = ([('Piers', '76848', 'Standard Array Pier / W6x7', 'adet', 1200, 0),
                     ('Torque Tubes', '43122', 'Torque Tube, 1156mm Spacing, 6 Module', 'adet', 264, 0),
                     ('Supplemental Rails', '45086', 'Supplemental Rail, Shared, 2mm', 'adet', 21092, 0),
                     ('Tracker Parts', '51760', 'Bolt Pin, 0.25in', 'adet', 203136, 0),
                     ('Elektrik', '', 'DC Solar Kablo 6mm²', 'metre', 45000, 0)]
                    if tracker else
                    [('Çelik Yapı', 'VP-01', 'Ön Kolon (Tip-1)', 'adet', 1200, 18.5),
                     ('Çelik Yapı', 'VP-02', 'Kiriş', 'adet', 640, 12.0),
                     ('Bağlantı Elemanları', 'M12', 'Civata M12x40', 'adet', 25000, 0),
                     ('Elektrik', '', 'DC Solar Kablo 6mm²', 'metre', 45000, 0)])
        for ex in examples:
            for j, v in enumerate(ex, start=1):
                cc = ws.cell(row=row, column=j, value=v)
                cc.border = border; cc.fill = grayfill
                cc.font = Font(italic=True, color='6B7280', name='Calibri', size=10)
            row += 1
        ws.cell(row=row + 1, column=1,
                value='↑ Gri satırlar örnektir, silip kendi kalemlerinizi yazın.'
                ).font = Font(size=9, italic=True, color='9CA3AF', name='Calibri')

    # Kategori açılır listesi (boş satırlar için de geçerli)
    dv = DataValidation(type='list', formula1='"' + ','.join(cats) + '"', allow_blank=True)
    dv.error = 'Listeden bir kategori seçin'
    dv.prompt = 'Kategori seçin'
    ws.add_data_validation(dv)
    dv.add(f'A5:A{max(row + 400, 405)}')

    ws.freeze_panes = 'A5'

    # ── Yardım sayfası ──
    hs = wb.create_sheet('Nasıl Doldurulur')
    hs.column_dimensions['A'].width = 22
    hs.column_dimensions['B'].width = 92
    hs.cell(row=1, column=1, value='BOM Şablonu — Doldurma Rehberi').font = Font(bold=True, size=13, color='1B3A6B')
    rows = [
        ('Kategori', 'Zorunlu. Açılır listeden seçin. Sevkiyat yüzdeleri kategori bazında hesaplanır. '
                     'Tracker: ' + ', '.join(cats)),
        ('Parça Kodu', 'Opsiyonel ama ÖNERİLİR. Montaj modülündeki "sahada kalan" hesabı bu kodlarla eşleşir '
                       '(ör. Module Rail 25187/25061/23866, Kolon Perçini 50857).'),
        ('Parça Adı', 'Zorunlu. Aynı isimden birden fazla varsa ayırt edici bilgiyi ekleyin (ör. et kalınlığı).'),
        ('Birim', 'adet / metre / kg / ton / m² vb. Boş bırakılırsa "adet" kabul edilir.'),
        ('Planlanan (Adet)', 'Projede toplam ihtiyaç. Yedekler dahil yazın.'),
        ('Planlanan (Ton)', 'Opsiyonel. Ağırlık takibi yapılacaksa doldurun; yoksa 0 bırakın.'),
        ('', ''),
        ('Yükleme', 'Sevkiyat sekmesi → "BOM Excel Yükle". Yükleme mevcut BOM listesinin YERİNE geçer '
                    '(girilmiş sevkiyat kayıtları etkilenmez).'),
        ('Not', 'Başlık satırını ve sütun sırasını değiştirmeyin. Satır ekleyebilir, örnek satırları silebilirsiniz.'),
    ]
    r = 3
    for k, v in rows:
        if k:
            hs.cell(row=r, column=1, value=k).font = Font(bold=True, color='1B3A6B', name='Calibri')
            c = hs.cell(row=r, column=2, value=v)
            c.font = Font(name='Calibri', size=10)
            c.alignment = Alignment(wrap_text=True, vertical='top')
            hs.row_dimensions[r].height = 30
        r += 1

    buf = io.BytesIO(); wb.save(buf); buf.seek(0)
    return buf



@app.route('/api/sites/<int:sid>/bom/template')
def bom_template(sid):
    conn = get_db()
    site  = conn.execute('SELECT * FROM sites WHERE id=?', (sid,)).fetchone()
    items = conn.execute('SELECT * FROM bom_items WHERE site_id=? ORDER BY category, id', (sid,)).fetchall()
    conn.close()
    stype = ((site['system_type'] if site else '') or 'fixed').lower()
    buf = build_bom_template_xlsx(site['name'] if site else '', stype, items)
    safe = tr(site['name']).replace(' ', '_') if site else 'saha'
    return send_file(buf, mimetype='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
                     as_attachment=True, download_name=f'BOM_sablon_{safe}.xlsx')

# ─── SHIPMENTS ─────────────────────────────────────────────────────────

@app.route('/api/sites/<int:sid>/shipments', methods=['GET'])
def get_shipments(sid):
    import re
    conn = get_db()
    rows = conn.execute('''
        SELECT s.*, b.material_name, b.unit, b.part_code
        FROM shipments s
        JOIN bom_items b ON s.bom_item_id = b.id
        WHERE s.site_id=? ORDER BY s.date DESC, s.id DESC
    ''', (sid,)).fetchall()
    conn.close()
    result = []
    for r in rows:
        d = dict(r)
        # Geriye dönük: eski kayıtlar 'İrsaliye: X | not' formatını notes'ta tutuyordu
        if not d.get('waybill_no') and d.get('notes'):
            m = re.match(r'İrsaliye:\s*([^|]+?)(?:\s*\|\s*(.*))?$', d['notes'])
            if m:
                d['waybill_no'] = m.group(1).strip()
                d['notes']      = (m.group(2) or '').strip()
        result.append(d)
    return jsonify(result)

@app.route('/api/sites/<int:sid>/shipments/meta', methods=['GET'])
def get_shipment_meta(sid):
    """İrsaliye giriş formunu önceki kayıtlarla doldurmak için kullanılan öneriler.

    - last_waybill : en son girilen irsaliye numarası (numarayı türetmek için)
    - waybills     : son kullanılan irsaliye numaraları (datalist)
    - plates       : son kullanılan plakalar (datalist)
    - notes        : son kullanılan notlar (datalist)
    """
    conn = get_db()
    rows = conn.execute(
        """SELECT waybill_no, plate, notes, date, id FROM shipments
           WHERE site_id=? ORDER BY date DESC, id DESC LIMIT 400""", (sid,)
    ).fetchall()
    conn.close()

    def _recent(field, limit=12):
        seen, out = set(), []
        for r in rows:
            v = (r[field] or '').strip()
            if v and v not in seen:
                seen.add(v)
                out.append(v)
                if len(out) >= limit:
                    break
        return out

    waybills = _recent('waybill_no')
    return jsonify({
        'last_waybill': waybills[0] if waybills else '',
        'waybills':     waybills,
        'plates':       _recent('plate'),
        'notes':        _recent('notes', 8),
    })

@app.route('/api/sites/<int:sid>/shipments', methods=['POST'])
def add_shipment(sid):
    d = request.json
    conn = get_db()
    conn.execute('INSERT INTO shipments (site_id, bom_item_id, date, quantity, notes) VALUES (?,?,?,?,?)',
                 (sid, d['bom_item_id'], d['date'], d['quantity'], d.get('notes', '')))
    conn.commit()
    conn.close()
    return jsonify({'ok': True})

@app.route('/api/sites/<int:sid>/shipments/bulk', methods=['POST'])
def add_bulk_shipment(sid):
    """Tek irsaliyedeki birden fazla kalemi tek seferde kaydet"""
    try:
        d = request.get_json(force=True, silent=True) or {}
    except Exception:
        d = {}

    date       = d.get('date', '')
    waybill_no = (d.get('waybill_no') or '').strip()
    plate      = (d.get('plate')      or '').strip().upper()
    notes      = (d.get('notes')      or '').strip()

    if not date:
        return jsonify({'ok': False, 'error': 'Tarih boş'}), 400

    conn  = get_db()
    # Bu sevkiyatın TIR numarasını al — site için bir sonraki sayı
    next_no = (conn.execute(
        'SELECT COALESCE(MAX(shipment_no),0)+1 FROM shipments WHERE site_id=?', (sid,)
    ).fetchone()[0]) or 1
    count = 0
    try:
        for item in d.get('items', []):
            try:
                qty = float(item.get('quantity', 0))
            except (TypeError, ValueError):
                qty = 0
            try:
                qty_ton = float(item.get('quantity_ton', 0))
            except (TypeError, ValueError):
                qty_ton = 0
            if qty > 0 or qty_ton > 0:
                conn.execute(
                    '''INSERT INTO shipments
                       (site_id, bom_item_id, date, quantity, quantity_ton, waybill_no, plate, notes, shipment_no)
                       VALUES (?,?,?,?,?,?,?,?,?)''',
                    (sid, int(item['bom_item_id']), date, qty, qty_ton, waybill_no, plate, notes, next_no)
                )
                count += 1
        conn.commit()
    except Exception as e:
        conn.rollback()
        conn.close()
        return jsonify({'ok': False, 'error': str(e)}), 500
    conn.close()
    return jsonify({'ok': True, 'count': count})

def _mevcut_client_kaydi(conn, tablo, sid, client_id):
    """Bu istemci kimliğiyle kayıt zaten var mı? Varsa id'sini döner.

    Kuyruktaki bir kayıt tekrar gönderildiğinde ikinci kez eklenmesini
    önler; ilk gönderim sunucuya ulaşmış ama yanıtı kaybolmuş olabilir.
    """
    if not client_id:
        return None
    try:
        r = conn.execute(f'SELECT id FROM {tablo} WHERE site_id=? AND client_id=?',
                         (sid, client_id)).fetchone()
    except sqlite3.OperationalError:
        return None          # sütun henüz yoksa (migration öncesi) engel olma
    return r['id'] if r else None


def _client_id_al(kaynak):
    """İstek gövdesinden ya da form verisinden istemci kimliğini alır."""
    try:
        return (kaynak.get('client_id') or '').strip()[:64]
    except Exception:
        return ''


def _shipment_group_rows(conn, sid, shipment_no, match):
    """Bir irsaliyeye ait satırları bulur.

    Yeni kayıtlarda shipment_no (TIR no) grubu tanımlar. Eski kayıtlarda bu
    alan yok; onlar tarih + irsaliye no + plaka + not dörtlüsüyle eşleşir —
    arayüzdeki gruplama da aynı anahtarı kullanıyor.
    """
    if shipment_no:
        return conn.execute(
            'SELECT * FROM shipments WHERE site_id=? AND shipment_no=?',
            (sid, shipment_no)).fetchall()
    m = match or {}
    return conn.execute(
        """SELECT * FROM shipments
           WHERE site_id=? AND date=?
             AND COALESCE(waybill_no,'')=? AND COALESCE(plate,'')=?
             AND COALESCE(notes,'')=? AND COALESCE(shipment_no,0)=0""",
        (sid, m.get('date', ''), (m.get('waybill_no') or '').strip(),
         (m.get('plate') or '').strip(), (m.get('notes') or '').strip())).fetchall()


@app.route('/api/sites/<int:sid>/shipments/group', methods=['PUT'])
def update_shipment_group(sid):
    """Bir irsaliyenin başlığını ve kalemlerini birlikte günceller.

    Payload:
      shipment_no : grubu tanımlayan TIR no (eski kayıtlarda yok)
      match       : shipment_no yoksa eski grubu bulmak için
                    {date, waybill_no, plate, notes}
      date/waybill_no/plate/notes : yeni başlık değerleri
      items       : [{bom_item_id, quantity, quantity_ton}]

    Kalemler grup içinde bom_item_id ile eşleştirilir: gelende olan yazılır,
    gelende olmayan silinir. Yalnızca bu gruba ait satırlara dokunulur.
    """
    d = request.get_json(force=True, silent=True) or {}
    shipment_no = d.get('shipment_no') or None
    date        = (d.get('date') or '').strip()
    waybill_no  = (d.get('waybill_no') or '').strip()
    plate       = (d.get('plate') or '').strip().upper()
    notes       = (d.get('notes') or '').strip()
    if not date:
        return jsonify({'ok': False, 'error': 'Tarih boş'}), 400

    conn = get_db()
    mevcut = _shipment_group_rows(conn, sid, shipment_no, d.get('match'))
    if not mevcut:
        conn.close()
        return jsonify({'ok': False, 'error': 'İrsaliye bulunamadı'}), 404

    # Eski kayıtlar için grup anahtarı başlık alanlarından türediğinden,
    # başlık değişince satırları id ile hedeflemek şart.
    mevcut_map = {r['bom_item_id']: r['id'] for r in mevcut}
    grup_no    = shipment_no or (mevcut[0]['shipment_no'] or None)

    gelen, yazilan = {}, 0
    for it in d.get('items', []):
        try:
            bid = int(it['bom_item_id'])
        except (KeyError, TypeError, ValueError):
            continue
        try:
            qty = float(it.get('quantity', 0) or 0)
        except (TypeError, ValueError):
            qty = 0
        try:
            ton = float(it.get('quantity_ton', 0) or 0)
        except (TypeError, ValueError):
            ton = 0
        if qty <= 0 and ton <= 0:
            continue
        gelen[bid] = (qty, ton)

    if not gelen:
        conn.close()
        return jsonify({'ok': False, 'error': 'En az bir kalem miktarı giriniz'}), 400

    try:
        for bid, (qty, ton) in gelen.items():
            if bid in mevcut_map:
                conn.execute(
                    """UPDATE shipments SET date=?, quantity=?, quantity_ton=?,
                              waybill_no=?, plate=?, notes=? WHERE id=? AND site_id=?""",
                    (date, qty, ton, waybill_no, plate, notes, mevcut_map[bid], sid))
            else:
                conn.execute(
                    """INSERT INTO shipments
                       (site_id, bom_item_id, date, quantity, quantity_ton,
                        waybill_no, plate, notes, shipment_no)
                       VALUES (?,?,?,?,?,?,?,?,?)""",
                    (sid, bid, date, qty, ton, waybill_no, plate, notes, grup_no))
            yazilan += 1

        silinen = 0
        for bid, rid in mevcut_map.items():
            if bid not in gelen:
                conn.execute('DELETE FROM shipments WHERE id=? AND site_id=?', (rid, sid))
                silinen += 1
        conn.commit()
    except Exception as e:
        conn.rollback()
        conn.close()
        return jsonify({'ok': False, 'error': str(e)}), 500
    conn.close()
    return jsonify({'ok': True, 'saved': yazilan, 'removed': silinen})


@app.route('/api/sites/<int:sid>/shipments/group', methods=['DELETE'])
def delete_shipment_group(sid):
    """Bir irsaliyenin tamamını siler."""
    d = request.get_json(force=True, silent=True) or {}
    conn = get_db()
    rows = _shipment_group_rows(conn, sid, d.get('shipment_no') or None, d.get('match'))
    if not rows:
        conn.close()
        return jsonify({'ok': False, 'error': 'İrsaliye bulunamadı'}), 404
    for r in rows:
        conn.execute('DELETE FROM shipments WHERE id=? AND site_id=?', (r['id'], sid))
    conn.commit()
    conn.close()
    return jsonify({'ok': True, 'removed': len(rows)})


@app.route('/api/sites/<int:sid>/shipments/<int:ship_id>', methods=['DELETE'])
def delete_shipment(sid, ship_id):
    conn = get_db()
    conn.execute('DELETE FROM shipments WHERE id=? AND site_id=?', (ship_id, sid))
    conn.commit()
    conn.close()
    return jsonify({'ok': True})

# ─── DAILY REPORTS ─────────────────────────────────────────────────────

@app.route('/api/sites/<int:sid>/reports', methods=['GET'])
def get_reports(sid):
    conn = get_db()
    report_options = get_report_summary_options(conn, sid)
    reports = conn.execute(
        'SELECT * FROM daily_reports WHERE site_id=? ORDER BY report_date DESC', (sid,)
    ).fetchall()
    result = []
    for r in reports:
        rd = dict(r)
        mats = conn.execute('''
            SELECT dm.quantity, dm.bom_item_id, b.material_name, b.unit
            FROM daily_materials dm
            JOIN bom_items b ON dm.bom_item_id = b.id
            WHERE dm.report_id=?
        ''', (r['id'],)).fetchall()
        rd['materials'] = [dict(m) for m in mats]
        rd['worked'] = bool(rd.get('worked', 1))
        rd['selected_modules'] = parse_selected_modules(rd.get('selected_modules'))
        rd['module_summaries'] = build_report_module_summaries(conn, sid, r['report_date'], rd['selected_modules'])
        result.append(rd)
    conn.close()
    return jsonify({
        'reports': result,
        'available_modules': report_options
    })

@app.route('/api/sites/<int:sid>/reports', methods=['POST'])
def add_report(sid):
    d = request.json or {}
    if not d.get('report_date'):
        return jsonify({'error': 'report_date required'}), 400
    selected_modules = sanitize_selected_modules(d.get('selected_modules', []))
    worked = 1 if d.get('worked', True) else 0
    no_work_reason = (d.get('no_work_reason') or '').strip()
    work_start = (d.get('work_start') or '').strip() if worked else ''
    work_end = (d.get('work_end') or '').strip() if worked else ''
    title = (d.get('title') or '').strip()
    conn = get_db()
    c = conn.cursor()
    # id gelirse o rapor düzenlenir; gelmezse aynı güne bile olsa YENİ rapor eklenir
    edit_id = d.get('id')
    existing = None
    if edit_id:
        existing = c.execute('SELECT id FROM daily_reports WHERE id=? AND site_id=?', (edit_id, sid)).fetchone()
    if existing:
        c.execute('''UPDATE daily_reports
                     SET report_date=?, title=?, footings=?, ag_cable=?, og_cable=?, workers=?, foremen=?, notes=?,
                         weather=?, worked=?, no_work_reason=?, work_start=?, work_end=?, selected_modules=?
                     WHERE id=?''',
                  (d['report_date'], title, d.get('footings', 0), d.get('ag_cable', 0), d.get('og_cable', 0),
                   d.get('workers', 0), d.get('foremen', 0), d.get('notes', ''),
                   (d.get('weather') or '').strip(), worked, no_work_reason,
                   work_start, work_end, json.dumps(selected_modules, ensure_ascii=False), existing['id']))
        report_id = existing['id']
        c.execute('DELETE FROM daily_materials WHERE report_id=?', (report_id,))
    else:
        c.execute('''INSERT INTO daily_reports
                     (site_id, report_date, title, footings, ag_cable, og_cable, workers, foremen, notes,
                      weather, worked, no_work_reason, work_start, work_end, selected_modules)
                     VALUES (?,?,?,?,?,?,?,?,?,?,?,?,?,?,?)''',
                  (sid, d['report_date'], title, d.get('footings', 0), d.get('ag_cable', 0),
                   d.get('og_cable', 0), d.get('workers', 0), d.get('foremen', 0), d.get('notes', ''),
                   (d.get('weather') or '').strip(), worked, no_work_reason,
                   work_start, work_end, json.dumps(selected_modules, ensure_ascii=False)))
        report_id = c.lastrowid
    for mat in d.get('materials', []):
        if mat.get('quantity', 0) > 0:
            c.execute('INSERT INTO daily_materials (report_id, bom_item_id, quantity) VALUES (?,?,?)',
                      (report_id, mat['bom_item_id'], mat['quantity']))
    conn.commit()
    conn.close()
    return jsonify({'ok': True, 'id': report_id})

@app.route('/api/sites/<int:sid>/reports/<int:rid>', methods=['DELETE'])
def delete_report(sid, rid):
    conn = get_db()
    c = conn.cursor()
    row = c.execute('SELECT id FROM daily_reports WHERE id=? AND site_id=?', (rid, sid)).fetchone()
    if row:
        c.execute('DELETE FROM daily_materials WHERE report_id=?', (row['id'],))
        c.execute('DELETE FROM daily_reports WHERE id=?', (row['id'],))
        conn.commit()
    conn.close()
    return jsonify({'ok': True})

# ─── PDF REPORT ────────────────────────────────────────────────────────

@app.route('/api/sites/<int:sid>/report/pdf')
def pdf_report(sid):
    conn = get_db()
    site = conn.execute('SELECT * FROM sites WHERE id=?', (sid,)).fetchone()
    if not site:
        conn.close()
        return jsonify({'error': 'Bulunamadi'}), 404

    report_id = request.args.get('report_id')
    report = None
    if report_id:
        report = conn.execute('SELECT * FROM daily_reports WHERE id=? AND site_id=?', (report_id, sid)).fetchone()
    if report:
        date = report['report_date']
    else:
        date = request.args.get('date', datetime.now().strftime('%Y-%m-%d'))
        report = conn.execute('SELECT * FROM daily_reports WHERE site_id=? AND report_date=? ORDER BY id LIMIT 1',
                              (sid, date)).fetchone()
    selected_modules = parse_selected_modules(safe_report_value(report, 'selected_modules', '[]'))
    module_summaries = build_report_module_summaries(conn, sid, date, selected_modules)
    conn.close()

    # ── Font setup ──────────────────────────────────────────────────────
    pdf = FPDF()
    pdf.set_auto_page_break(auto=True, margin=18)
    pdf.add_page()

    has_unicode = bool(_PDF_FONT_REG and _PDF_FONT_BOLD)
    if has_unicode:
        pdf.add_font('F',  '',  _PDF_FONT_REG)
        pdf.add_font('F',  'B', _PDF_FONT_BOLD)
        pdf.add_font('F',  'I', _PDF_FONT_REG)
        FN = 'F'
        def _t(s): return str(s) if s else ''
    else:
        FN = 'Helvetica'
        _t = tr

    def sf(style='', size=10):
        pdf.set_font(FN, style, size)

    page_w   = 210
    content_w = 176
    left      = 17

    # ── Header bar ──────────────────────────────────────────────────────
    # Dark background
    pdf.set_fill_color(15, 30, 55)
    pdf.rect(0, 0, page_w, 38, 'F')
    # Accent stripe
    pdf.set_fill_color(59, 130, 246)
    pdf.rect(0, 38, page_w, 4, 'F')

    # Site name (left)
    sf('B', 17)
    pdf.set_text_color(255, 255, 255)
    pdf.set_xy(left, 9)
    pdf.cell(130, 9, _t(site['name']), 0, 0, 'L')

    # FieldReport branding (right)
    pdf.set_fill_color(59, 130, 246)
    pdf.rect(left + 146, 10, 12, 12, 'F')
    sf('B', 8)
    pdf.set_text_color(255, 255, 255)
    pdf.set_xy(left + 146, 13)
    pdf.cell(12, 4, 'FR', 0, 0, 'C')
    sf('B', 9)
    pdf.set_text_color(190, 220, 255)
    pdf.set_xy(left + 160, 11)
    pdf.cell(16, 7, 'FieldReport', 0, 0, 'R')

    # Date subtitle (left)
    d_parts = date.split('-')
    d_fmt = f"{d_parts[2]}.{d_parts[1]}.{d_parts[0]}" if len(d_parts) == 3 else date
    sf('', 8)
    pdf.set_text_color(180, 210, 240)
    pdf.set_xy(left, 20)
    pdf.cell(content_w, 5, f"{'Günlük Saha Raporu' if has_unicode else 'Gunluk Saha Raporu'}  |  {d_fmt}", 0, 0, 'L')

    pdf.set_y(48)

    # ── Site info strip ─────────────────────────────────────────────────
    infos = []
    if site['capacity_mw']:
        infos.append(f"Kapasite: {site['capacity_mw']:.3f} MWp")
    if site['location']:
        infos.append(_t(f"Konum: {site['location']}"))
    if site['company']:
        infos.append(_t(f"Firma: {site['company']}"))
    if site['start_date']:
        sp = site['start_date'].split('-')
        infos.append(f"Baslangic: {sp[2]}.{sp[1]}.{sp[0]}" if len(sp)==3 else site['start_date'])
    if infos:
        sf('', 8)
        pdf.set_text_color(80, 100, 130)
        pdf.set_x(left)
        pdf.cell(content_w, 5, '  |  '.join(infos), 0, 1, 'L')
        pdf.ln(3)

    # ── Helpers ─────────────────────────────────────────────────────────
    def sec_title(title):
        pdf.set_fill_color(227, 237, 250)
        pdf.set_draw_color(200, 218, 240)
        sf('B', 10)
        pdf.set_text_color(15, 40, 90)
        pdf.set_x(left)
        pdf.cell(content_w, 8, _t(title), 0, 1, 'L', True)
        pdf.ln(3)
        sf('', 10)
        pdf.set_text_color(30, 40, 55)

    def kv(label, value, label_w=58):
        y0 = pdf.get_y()
        sf('', 9)
        pdf.set_text_color(100, 115, 135)
        pdf.set_x(left)
        pdf.cell(label_w, 6, _t(label) + ':', 0, 0)
        sf('B', 9)
        pdf.set_text_color(20, 30, 50)
        pdf.set_xy(left + label_w, y0)
        pdf.multi_cell(content_w - label_w, 6, _t(str(value)))

    def progress_bar(x, y, w, h, pct, color=(59, 130, 246)):
        # Background
        pdf.set_fill_color(220, 228, 240)
        pdf.rect(x, y, w, h, 'F')
        # Fill
        fill_w = max(0, min(w, w * pct / 100))
        if fill_w > 0:
            pdf.set_fill_color(*color)
            pdf.rect(x, y, fill_w, h, 'F')

    def estimate_card_height(lines):
        return 26 + max(1, len(lines or [])) * 5

    def ensure_room(needed_h):
        if pdf.get_y() + needed_h <= 270:
            return
        pdf.add_page()
        pdf.set_y(18)

    def summary_card(title, headline, caption, lines, x, y, w):
        line_h  = 5
        n_lines = max(1, len(lines))
        h       = estimate_card_height(lines)

        pdf.set_fill_color(245, 248, 253)
        pdf.set_draw_color(210, 222, 238)
        pdf.rect(x, y, w, h, 'DF')

        # Title kicker
        sf('', 7)
        pdf.set_text_color(110, 130, 155)
        pdf.set_xy(x + 4, y + 4)
        pdf.cell(w - 8, 4, _t(tr_upper(title)), 0, 1, 'L')

        # Headline value
        sf('B', 14)
        pdf.set_text_color(15, 30, 60)
        pdf.set_x(x + 4)
        pdf.cell(w - 8, 8, _t(headline), 0, 1, 'L')

        # Progress bar if headline looks like a percentage
        try:
            pct_val = float(headline.replace('%', '').replace(',', '.').strip())
            progress_bar(x + 4, pdf.get_y(), w - 8, 2.5, pct_val)
            pdf.ln(4)
        except (ValueError, AttributeError):
            pass

        # Caption
        sf('', 7.5)
        pdf.set_text_color(100, 115, 135)
        pdf.set_x(x + 4)
        pdf.multi_cell(w - 8, 4, _t(caption))

        # Detail lines
        pdf.set_text_color(65, 80, 100)
        for line in (lines or [])[:4]:
            pdf.set_x(x + 4)
            pdf.cell(w - 8, line_h, '- ' + _t(line), 0, 1, 'L')

        return h

    def module_panel(summary):
        title_h = 11
        first_h = estimate_card_height(summary.get('daily_lines', []))
        second_h = estimate_card_height(summary.get('total_lines', []))
        ensure_room(title_h + first_h + second_h + 18)
        sec_title(tr_upper(summary['label']))
        top_y = pdf.get_y()
        full_w = content_w
        h1 = summary_card('Bugün' if has_unicode else 'Bugun', summary['daily_headline'], summary['daily_caption'],
                          summary.get('daily_lines', []), left, top_y, full_w)
        pdf.set_y(top_y + h1 + 6)
        top_y = pdf.get_y()
        h2 = summary_card('Toplam', summary['total_headline'], summary['total_caption'],
                          summary.get('total_lines', []), left, top_y, full_w)
        pdf.set_y(top_y + h2 + 8)

    # ── Weather icon helper ──────────────────────────────────────────────
    def weather_meta(w_str):
        if not w_str:
            return ('?', 'Belirtilmedi', 'unknown')
        key = norm_tr(w_str)
        labels = {
            'acik': ('G', 'Açık', 'acik'),
            'parcalibulutlu': ('PB', 'Parçalı Bulutlu', 'parcali'),
            'bulutlu': ('B', 'Bulutlu', 'bulutlu'),
            'yagmurlu': ('Y', 'Yağmurlu', 'yagmurlu'),
            'karli': ('K', 'Karlı', 'karli'),
            'ruzgarli': ('R', 'Rüzgarlı', 'ruzgarli'),
            'sisli': ('S', 'Sisli', 'sisli'),
            'firtinali': ('F', 'Fırtınalı', 'firtinali'),
        }
        for k, meta in labels.items():
            if k in key:
                code, label, kind = meta
                return (code, label if has_unicode else tr(label), kind)
        return ('?', _t(w_str), 'unknown')

    def draw_weather_badge(x, y, kind, size=14):
        icon_path = get_weather_icon_path(kind)
        if icon_path:
            try:
                pdf.image(icon_path, x=x, y=y, w=size, h=size)
                return size + 3
            except Exception as e:
                print(f'[PDF] Weather icon render failed for {kind}: {e}', flush=True)

        pdf.set_fill_color(239, 244, 255)
        pdf.set_draw_color(191, 219, 254)
        pdf.rect(x, y, size, size, 'DF')
        sf('B', 8)
        pdf.set_text_color(29, 78, 216)
        fallback = {
            'acik': 'G', 'parcali': 'PB', 'bulutlu': 'B', 'yagmurlu': 'Y',
            'karli': 'K', 'ruzgarli': 'R', 'sisli': 'S', 'firtinali': 'F', 'unknown': '?',
        }.get(kind, '?')
        pdf.set_xy(x, y + size / 2 - 3)
        pdf.cell(size, 6, fallback, 0, 0, 'C')
        return size + 3

    def kv_weather(label, w_str, label_w=58):
        row_h  = 18          # daha geniş satır yüksekliği
        icon_s = 14          # ikon boyutu (kare)
        y0 = pdf.get_y()
        _, text_val, kind = weather_meta(w_str)

        # Etiket — satırda dikey ortalı
        sf('', 9)
        pdf.set_text_color(100, 115, 135)
        pdf.set_xy(left, y0 + (row_h - 6) / 2)
        pdf.cell(label_w, 6, _t(label) + ':', 0, 0)

        # İkon — satırda dikey ortalı
        badge_x = left + label_w
        badge_y = y0 + (row_h - icon_s) / 2
        badge_w = draw_weather_badge(badge_x, badge_y, kind, size=icon_s)

        # Metin — ikon ile aynı dikey hizada, parantez içinde, bold
        sf('B', 9)
        pdf.set_text_color(20, 30, 50)
        text_str = f'({_t(text_val)})'
        pdf.set_xy(badge_x + badge_w, y0 + (row_h - 6) / 2)
        pdf.cell(content_w - label_w - badge_w, 6, text_str, 0, 0)

        # Satır sonunu ilerlet
        pdf.set_y(y0 + row_h)

    # ── Saha Ozeti ──────────────────────────────────────────────────────
    sec_title('SAHA ÖZETİ' if has_unicode else 'SAHA OZETI')
    if report:
        w_str = safe_report_value(report, 'weather', '')
        kv_weather('Hava Durumu', w_str)
        pdf.ln(2)
        worked = bool(safe_report_value(report, 'worked', 1))
        kv('Çalışma' if has_unicode else 'Calisma', 'Var' if worked else 'Yok')
        pdf.ln(2)
        if worked:
            ws = safe_report_value(report, 'work_start', '')
            we = safe_report_value(report, 'work_end', '')
            saat = f"{ws} - {we}" if ws and we else (ws or we or 'Belirtilmedi')
            kv('Çalışma Saatleri' if has_unicode else 'Calisma Saatleri', saat)
        else:
            reason = safe_report_value(report, 'no_work_reason', '')
            if reason:
                pdf.ln(2)
                kv('Sebep' if has_unicode else 'Sebep', reason)
    else:
        sf('I', 9)
        pdf.set_text_color(160, 170, 185)
        pdf.set_x(left)
        pdf.cell(content_w, 6, 'Bu tarih icin rapor girilmemis.', 0, 1)
    pdf.ln(4)

    # ── Module summaries ────────────────────────────────────────────────
    if module_summaries:
        for summary in module_summaries:
            module_panel(summary)
    elif report:
        sf('I', 9)
        pdf.set_text_color(160, 170, 185)
        pdf.set_x(left)
        pdf.cell(content_w, 5, 'Bu rapor icin modul secilmemis.', 0, 1)

    # ── Saha Ekipmanı (o gün worked statüsündeki makineler) ─────────────
    conn_p = get_db()
    eq_rows = conn_p.execute(
        '''SELECT c.name AS cat_name, COUNT(*) AS cnt
           FROM makine_asset_days d
           JOIN makine_assets a   ON a.id = d.asset_id
           JOIN makine_categories c ON c.id = a.category_id
           WHERE d.site_id=? AND d.date=? AND d.status='worked' AND a.active=1
           GROUP BY a.category_id ORDER BY c.name''',
        (sid, date)
    ).fetchall()
    # Saatlik (overtime > 0) makine çalışması
    hourly_rows = conn_p.execute(
        '''SELECT a.name, a.plate, d.overtime_hours
           FROM makine_asset_days d
           JOIN makine_assets a ON a.id = d.asset_id
           WHERE d.site_id=? AND d.date=? AND d.overtime_hours > 0 AND a.active=1
           ORDER BY a.name''',
        (sid, date)
    ).fetchall()
    # O günkü tutanaklar (varsa)
    tut_rows = conn_p.execute(
        '''SELECT yazi_no, company, subject, decision
           FROM tutanak_entries
           WHERE site_id=? AND date=?
           ORDER BY id ASC''',
        (sid, date)
    ).fetchall()
    # O günkü muhasebe harcamaları
    muh_rows = conn_p.execute(
        '''SELECT m.amount, m.description, c.name AS cat_name
           FROM muhasebe_entries m
           LEFT JOIN muhasebe_categories c ON c.id = m.category_id
           WHERE m.site_id=? AND m.date=?
           ORDER BY m.id ASC''',
        (sid, date)
    ).fetchall()
    conn_p.close()

    if eq_rows:
        pdf.ln(4)
        sec_title('SAHA EKIPMANI' if not has_unicode else 'SAHA EKİPMANI')
        sf('', 9)
        pdf.set_text_color(30, 40, 55)
        # Çoklu sütun
        per_row = 3
        col_w = content_w / per_row
        for i, row in enumerate(eq_rows):
            if i and i % per_row == 0:
                pdf.ln(6)
            x = left + (i % per_row) * col_w
            pdf.set_xy(x, pdf.get_y() if i % per_row else pdf.get_y())
            sf('B', 9)
            pdf.cell(col_w * 0.7, 6, _t(row['cat_name']) + ':', 0, 0)
            sf('', 9)
            pdf.cell(col_w * 0.3, 6, str(row['cnt']), 0, 0)
        pdf.ln(6)

    if hourly_rows:
        pdf.ln(2)
        sec_title('SAATLIK MAKINE CALISMASI' if not has_unicode else 'SAATLİK MAKİNE ÇALIŞMASI')
        sf('', 9)
        for r in hourly_rows:
            pdf.set_x(left)
            name = r['name'] + (f" ({r['plate']})" if r['plate'] else '')
            pdf.cell(content_w * 0.7, 5, _t(name), 0, 0)
            pdf.cell(content_w * 0.3, 5, f"{r['overtime_hours']} saat", 0, 1, 'R')

    if muh_rows:
        pdf.ln(2)
        sec_title('HARCAMALAR')
        sf('', 9)
        total = 0
        for m in muh_rows:
            pdf.set_x(left)
            desc = (m['description'] or '') + (f"  ({m['cat_name']})" if m['cat_name'] else '')
            pdf.cell(content_w * 0.7, 5, _t(desc[:80]), 0, 0)
            amount = m['amount'] or 0
            total += amount
            pdf.cell(content_w * 0.3, 5, f"{amount:,.2f} TL", 0, 1, 'R')
        sf('B', 9)
        pdf.set_x(left)
        pdf.cell(content_w * 0.7, 5, 'TOPLAM:', 0, 0)
        pdf.cell(content_w * 0.3, 5, f"{total:,.2f} TL", 0, 1, 'R')

    if tut_rows:
        pdf.ln(2)
        sec_title('TUTANAKLAR')
        sf('', 9)
        for t in tut_rows:
            pdf.set_x(left)
            head = (t['yazi_no'] + ' · ' if t['yazi_no'] else '') + (t['company'] or '—')
            sf('B', 9)
            pdf.cell(content_w, 5, _t(head), 0, 1)
            sf('', 8.5)
            pdf.set_text_color(80, 95, 115)
            if t['subject']:
                pdf.set_x(left + 3)
                pdf.multi_cell(content_w - 3, 5, _t('Konu: ' + t['subject'][:200]))
            if t['decision']:
                pdf.set_x(left + 3)
                pdf.multi_cell(content_w - 3, 5, _t('Karar: ' + t['decision'][:200]))
            pdf.set_text_color(30, 40, 55)
            pdf.ln(1)

    # ── İmza Alanları (Taşeron / Yüklenici / İşveren / Denetçi) ─────────
    pdf.ln(8)
    sec_title('ONAYLAYANLAR')
    sf('', 8)
    sig_h = 16
    sig_w = content_w / 4
    labels = (['Taşeron', 'Yüklenici', 'İşveren', 'Denetçi']
              if has_unicode else ['Taseron', 'Yuklenici', 'Isveren', 'Denetci'])
    y_sig = pdf.get_y() + 4
    for i, label in enumerate(labels):
        x = left + i * sig_w
        pdf.set_draw_color(180, 195, 215)
        pdf.line(x + 2, y_sig + sig_h, x + sig_w - 2, y_sig + sig_h)
        pdf.set_xy(x, y_sig + sig_h + 1)
        pdf.set_text_color(80, 95, 115)
        pdf.cell(sig_w, 4, _t(label), 0, 0, 'C')
    pdf.set_y(y_sig + sig_h + 6)

    # ── Footer ──────────────────────────────────────────────────────────
    pdf.ln(6)
    pdf.set_draw_color(200, 215, 235)
    pdf.set_x(left)
    pdf.line(left, pdf.get_y(), left + content_w, pdf.get_y())
    pdf.ln(3)
    sf('I', 7.5)
    pdf.set_text_color(150, 165, 185)
    now_str = datetime.now().strftime('%d.%m.%Y %H:%M')
    pdf.set_x(left)
    pdf.cell(content_w / 2, 5, f"Olusturulma: {now_str}")
    pdf.cell(content_w / 2, 5, 'fieldreport.up.railway.app', 0, 0, 'R')

    pdf_bytes = bytes(pdf.output())
    safe_name = tr(site['name']).replace(' ', '_')
    ptitle = safe_report_value(report, 'title', '') or ''
    ptsuf = ('_' + tr(ptitle).replace(' ', '_')) if ptitle else ''
    return send_file(io.BytesIO(pdf_bytes), mimetype='application/pdf',
                     as_attachment=True, download_name=f"{safe_name}_{date}{ptsuf}.pdf")

@app.route('/api/sites/<int:sid>/report/docx')
def docx_report(sid):
    """Word (.docx) günlük saha raporu — FieldPunch tarzı yeniden tasarım."""
    from report_docx import build_report_docx
    conn = get_db()
    site = conn.execute('SELECT * FROM sites WHERE id=?', (sid,)).fetchone()
    if not site:
        conn.close()
        return jsonify({'error': 'Bulunamadi'}), 404
    report_id = request.args.get('report_id')
    report = None
    if report_id:
        report = conn.execute('SELECT * FROM daily_reports WHERE id=? AND site_id=?', (report_id, sid)).fetchone()
    if report:
        date = report['report_date']
    else:
        date = request.args.get('date', datetime.now().strftime('%Y-%m-%d'))
        report = conn.execute('SELECT * FROM daily_reports WHERE site_id=? AND report_date=? ORDER BY id LIMIT 1',
                              (sid, date)).fetchone()
    selected_modules = parse_selected_modules(safe_report_value(report, 'selected_modules', '[]'))
    module_summaries = build_report_module_summaries(conn, sid, date, selected_modules)
    title = safe_report_value(report, 'title', '') or ''
    try:
        docx_bytes = build_report_docx(conn, sid, date, module_summaries, get_weather_icon_path,
                                       report_row=report, title=title,
                                       bom_pct=calc_bom_progress(sid, conn))
    finally:
        conn.close()
    safe_name = tr(site['name']).replace(' ', '_')
    tsuf = ('_' + tr(title).replace(' ', '_')) if title else ''
    return send_file(
        io.BytesIO(docx_bytes),
        mimetype='application/vnd.openxmlformats-officedocument.wordprocessingml.document',
        as_attachment=True,
        download_name=f"{safe_name}_{date}{tsuf}.docx",
    )

# ─── FİNANS ────────────────────────────────────────────────────────────

@app.route('/api/sites/<int:sid>/finance', methods=['GET'])
def get_finance(sid):
    conn = get_db()
    cfg  = conn.execute('SELECT * FROM site_finance WHERE site_id=?', (sid,)).fetchone()
    pays = conn.execute(
        'SELECT * FROM finance_payments WHERE site_id=? ORDER BY date DESC, created_at DESC', (sid,)
    ).fetchall()
    subs = conn.execute('SELECT * FROM subcontractors WHERE site_id=? ORDER BY id', (sid,)).fetchall()
    site = conn.execute('SELECT capacity_mw FROM sites WHERE id=?', (sid,)).fetchone()
    conn.close()

    cap         = (site['capacity_mw'] or 0) if site else 0
    client_rate = (cfg['client_rate'] or 0)  if cfg  else 0
    currency    = 'USD'

    pays_list      = [dict(p) for p in pays]
    received_total = sum(p['amount'] for p in pays_list if p['payment_type'] == 'received')

    subs_list     = []
    sub_total_all = 0
    for s in subs:
        sd = dict(s)
        if sd['price_type'] == 'per_mwp':
            sd['total'] = cap * (sd['rate'] or 0)
        else:
            sd['total'] = (sd['total_qty'] or 0) * (sd['rate'] or 0)
        sub_pays   = [p for p in pays_list if p['subcontractor_id'] == sd['id']]
        sd['paid'] = sum(p['amount'] for p in sub_pays)
        sd['remaining'] = max(0, sd['total'] - sd['paid'])
        sd['payments']  = sub_pays
        sub_total_all  += sd['total']
        subs_list.append(sd)

    paid_total = sum(p['amount'] for p in pays_list if p['payment_type'] == 'paid')
    client_total = cap * client_rate

    return jsonify({
        'capacity_mw':    cap,
        'client_rate':    client_rate,
        'currency':       currency,
        'client_total':   client_total,
        'sub_total':      sub_total_all,
        'received_total': received_total,
        'paid_total':     paid_total,
        'payments':       pays_list,
        'subcontractors': subs_list,
    })

@app.route('/api/sites/<int:sid>/finance/config', methods=['POST'])
def save_finance_config(sid):
    d    = request.json or {}
    conn = get_db()
    existing = conn.execute('SELECT id FROM site_finance WHERE site_id=?', (sid,)).fetchone()
    if existing:
        conn.execute(
            'UPDATE site_finance SET client_rate=?, sub_rate=?, currency=? WHERE site_id=?',
            (d.get('client_rate', 0), d.get('sub_rate', 0), 'USD', sid)
        )
    else:
        conn.execute(
            'INSERT INTO site_finance (site_id, client_rate, sub_rate, currency) VALUES (?,?,?,?)',
            (sid, d.get('client_rate', 0), d.get('sub_rate', 0), 'USD')
        )
    conn.commit()
    conn.close()
    return jsonify({'ok': True})

@app.route('/api/sites/<int:sid>/finance/payments', methods=['POST'])
def add_finance_payment(sid):
    d      = request.json or {}
    conn   = get_db()
    sub_id = d.get('subcontractor_id') or None
    conn.execute(
        'INSERT INTO finance_payments (site_id, payment_type, subcontractor_id, amount, date, notes) VALUES (?,?,?,?,?,?)',
        (sid, d.get('type', 'received'), sub_id, float(d.get('amount', 0)), d.get('date', ''), d.get('notes', ''))
    )
    conn.commit()
    conn.close()
    return jsonify({'ok': True})

# ─── TAŞERONLAR ─────────────────────────────────────────────────────────

@app.route('/api/sites/<int:sid>/subcontractors', methods=['POST'])
def add_subcontractor(sid):
    d    = request.json or {}
    conn = get_db()
    conn.execute(
        'INSERT INTO subcontractors (site_id, name, price_type, unit, total_qty, rate, currency) VALUES (?,?,?,?,?,?,?)',
        (sid, d['name'], d.get('price_type','per_mwp'), d.get('unit',''),
         float(d.get('total_qty', 0)), float(d.get('rate', 0)), 'USD')
    )
    conn.commit()
    conn.close()
    return jsonify({'ok': True})

@app.route('/api/sites/<int:sid>/subcontractors/<int:sub_id>', methods=['PUT'])
def update_subcontractor(sid, sub_id):
    d    = request.json or {}
    conn = get_db()
    conn.execute(
        'UPDATE subcontractors SET name=?, price_type=?, unit=?, total_qty=?, rate=?, currency=? WHERE id=? AND site_id=?',
        (d['name'], d.get('price_type','per_mwp'), d.get('unit',''),
         float(d.get('total_qty', 0)), float(d.get('rate', 0)), 'USD', sub_id, sid)
    )
    conn.commit()
    conn.close()
    return jsonify({'ok': True})

@app.route('/api/sites/<int:sid>/subcontractors/<int:sub_id>', methods=['DELETE'])
def delete_subcontractor(sid, sub_id):
    conn = get_db()
    conn.execute('DELETE FROM subcontractors WHERE id=? AND site_id=?', (sub_id, sid))
    conn.commit()
    conn.close()
    return jsonify({'ok': True})

@app.route('/api/sites/<int:sid>/finance/payments/<int:pid>', methods=['DELETE'])
def delete_finance_payment(sid, pid):
    conn = get_db()
    conn.execute('DELETE FROM finance_payments WHERE id=? AND site_id=?', (pid, sid))
    conn.commit()
    conn.close()
    return jsonify({'ok': True})

# ─── FIELDPUNCH (montaj hataları) ──────────────────────────────────────
PUNCH_DURUMLAR = ('acik', 'duzeltildi')
PUNCH_VARSAYILAN_KATEGORI = [
    'Kaynak hatası', 'Cıvata/tork', 'Kolon eğriliği', 'Kiriş hizası',
    'Panel hasarı', 'Kablo/klemens', 'Beton kusuru', 'Temizlik', 'Diğer',
]
PUNCH_MAX_FOTO = 6


def punch_onek(deger, onekler, bicim):
    """Harita bölge adları zaten 'Block 1' gibi gelebiliyor; öneki iki kez yazma."""
    d = (deger or '').strip()
    if not d:
        return None
    sade = harita_ad_sade(d)
    return d if any(sade.startswith(o) for o in onekler) else bicim.format(d)


def punch_konum_etiketi(r):
    """Boş bırakılan seviye 'genel' demektir: Blok 2 · Section 1 · 3. sıra · Kolon K7."""
    p = [punch_onek(r['blok'], ('blok', 'block'), 'Blok {}'),
         punch_onek(r['section'], ('section', 'seksiyon'), 'Section {}'),
         punch_onek(r['sira'], ('sira',), '{}. sıra'),
         punch_onek(r['kolon'], ('kolon', 'column'), 'Kolon {}')]
    p = [x for x in p if x]
    return ' · '.join(p) if p else 'Saha geneli'


def punch_kategoriler(conn, sid):
    """Sahanın kategori listesi. Modül açılırken varsayılanlar bir kez yazılır;
    yazılmadan önce kayıt girilmiş sahalarda liste tek kategoriye düşmesin
    diye hiç kayıt yoksa varsayılanlar döner."""
    satirlar = conn.execute('SELECT ad FROM punch_kategorileri WHERE site_id=? ORDER BY sira, ad',
                            (sid,)).fetchall()
    if satirlar:
        return [r['ad'] for r in satirlar]
    return list(PUNCH_VARSAYILAN_KATEGORI)


def punch_satir(r, foto_sayisi=0):
    d = dict(r)
    d.pop('client_id', None)
    d['konum'] = punch_konum_etiketi(r)
    d['foto_sayisi'] = foto_sayisi
    return d


@app.route('/api/sites/<int:sid>/punch', methods=['GET'])
def get_punch(sid):
    """Uygunsuzluk listesi + filtre seçenekleri."""
    durum = request.args.get('durum', '')
    blok = (request.args.get('blok') or '').strip()
    kosul, param = ['site_id = ?'], [sid]
    if durum in PUNCH_DURUMLAR:
        kosul.append('durum = ?')
        param.append(durum)
    if blok:
        kosul.append('blok = ?')
        param.append(blok)
    conn = get_db()
    satirlar = conn.execute(
        f"SELECT * FROM punch_items WHERE {' AND '.join(kosul)} "
        f"ORDER BY CASE durum WHEN 'acik' THEN 0 ELSE 1 END, no DESC, id DESC", param).fetchall()
    fotolar = {}
    for r in conn.execute('SELECT punch_id, COUNT(*) c FROM punch_photos WHERE site_id=? GROUP BY punch_id',
                          (sid,)):
        fotolar[r['punch_id']] = r['c']
    sayim = {r['durum']: r['c'] for r in conn.execute(
        'SELECT durum, COUNT(*) c FROM punch_items WHERE site_id=? GROUP BY durum', (sid,))}
    bloklar = [r['blok'] for r in conn.execute(
        "SELECT DISTINCT blok FROM punch_items WHERE site_id=? AND COALESCE(blok,'')!='' ORDER BY blok",
        (sid,))]
    kats = punch_kategoriler(conn, sid)
    # Harita varsa seçim listeleri oradan beslenir. Section'lar bloğun
    # içinde kaldıkları için blok dikdörtgenine göre eşleştirilir: kullanıcı
    # blok seçince yalnız o bloğun section'ları listelenir.
    bloklar_h, sectionlar_h, eslesme = [], [], {}
    try:
        bolgeler = [dict(r) for r in conn.execute(
            'SELECT tur, ad, x, y, w, h FROM harita_bolgeleri WHERE site_id=? ORDER BY ad', (sid,))]
        bl = [b for b in bolgeler if b['tur'] == 'blok']
        se = [b for b in bolgeler if b['tur'] != 'blok']
        for b in bl:
            if b['ad'] not in bloklar_h:
                bloklar_h.append(b['ad'])
        for s_ in se:
            if s_['ad'] not in sectionlar_h:
                sectionlar_h.append(s_['ad'])
        for b in bl:
            icinde = []
            for s_ in se:
                mx, my = s_['x'] + s_['w'] / 2.0, s_['y'] + s_['h'] / 2.0
                if (b['x'] <= mx <= b['x'] + b['w'] and b['y'] <= my <= b['y'] + b['h']
                        and s_['ad'] not in icinde):
                    icinde.append(s_['ad'])
            if icinde:
                eslesme[b['ad']] = icinde
    except sqlite3.OperationalError:
        pass
    conn.close()
    return jsonify({
        'items': [punch_satir(r, fotolar.get(r['id'], 0)) for r in satirlar],
        'kategoriler': kats,
        'bloklar': bloklar,
        'harita': {'bloklar': bloklar_h, 'sectionlar': sectionlar_h, 'eslesme': eslesme},
        'sayim': {'acik': sayim.get('acik', 0), 'duzeltildi': sayim.get('duzeltildi', 0),
                  'toplam': sum(sayim.values())},
    })


@app.route('/api/sites/<int:sid>/punch', methods=['POST'])
def add_punch(sid):
    """Yeni uygunsuzluk. Fotoğraf aynı istekte (multipart) gelebilir."""
    form = request.form if request.form else (request.json or {})
    u = current_user()
    kategori = metin(form, 'kategori')
    aciklama = metin(form, 'aciklama')
    if not kategori and not aciklama:
        return jsonify({'error': 'Kategori ya da açıklama girmelisiniz'}), 400
    conn = get_db()
    cid = _client_id_al(form)
    if cid:
        var = conn.execute('SELECT id FROM punch_items WHERE site_id=? AND client_id=?', (sid, cid)).fetchone()
        if var:
            conn.close()
            return jsonify({'ok': True, 'id': var['id'], 'duplicate': True})
    no = (conn.execute('SELECT COALESCE(MAX(no),0) m FROM punch_items WHERE site_id=?',
                       (sid,)).fetchone()['m'] or 0) + 1
    c = conn.cursor()
    c.execute("""INSERT INTO punch_items
                 (site_id, no, blok, section, sira, kolon, kolon_id, kategori, aciklama,
                  durum, acan, acilis, client_id)
                 VALUES (?,?,?,?,?,?,?,?,?,'acik',?,?,?)""",
              (sid, no, metin(form, 'blok'), metin(form, 'section'), metin(form, 'sira'),
               metin(form, 'kolon'), sayi(form.get('kolon_id')) or None, kategori, aciklama,
               (u['full_name'] or u['username']) if u else '',
               metin(form, 'acilis') or datetime.now().strftime('%Y-%m-%d'), cid))
    pid = c.lastrowid
    if kategori:
        conn.execute('INSERT OR IGNORE INTO punch_kategorileri (site_id, ad) VALUES (?,?)', (sid, kategori))
    eklenen = _punch_foto_kaydet(conn, sid, pid, 'hata')
    conn.commit()
    conn.close()
    return jsonify({'ok': True, 'id': pid, 'no': no, 'foto': eklenen})


def _punch_foto_kaydet(conn, sid, pid, tur):
    """İstekteki fotoğrafları kaydeder; yükleme kademesinde sıkıştırılır."""
    dosyalar = request.files.getlist('photos') or (
        [request.files['photo']] if 'photo' in request.files else [])
    sayi_mevcut = conn.execute('SELECT COUNT(*) c FROM punch_photos WHERE punch_id=? AND tur=?',
                               (pid, tur)).fetchone()['c']
    eklenen = 0
    for f in dosyalar:
        if sayi_mevcut + eklenen >= PUNCH_MAX_FOTO:
            break
        if not f or not f.filename:
            continue
        data = f.read()
        if not data or len(data) > MAX_PHOTO_BYTES:
            continue
        mime = f.mimetype or 'image/jpeg'
        if not mime.startswith('image/'):
            continue
        kucuk, yeni_mime = compress_image(data, PHOTO_UPLOAD_MAX_PX, PHOTO_UPLOAD_QUALITY)
        if kucuk is not None:
            data, mime = kucuk, yeni_mime
        conn.execute('INSERT INTO punch_photos (punch_id, site_id, tur, photo, mime) VALUES (?,?,?,?,?)',
                     (pid, sid, tur, data, mime))
        eklenen += 1
    return eklenen


# POST de kabul edilir: fotoğraflı güncelleme multipart gönderiliyor ve
# apiUpload yalnız POST yapıyor.
@app.route('/api/sites/<int:sid>/punch/<int:pid>', methods=['PUT', 'POST'])
def update_punch(sid, pid):
    """Düzenleme ve durum değişikliği (düzeltildi / yeniden aç)."""
    form = request.form if request.form else (request.json or {})
    u = current_user()
    conn = get_db()
    mevcut = conn.execute('SELECT * FROM punch_items WHERE id=? AND site_id=?', (pid, sid)).fetchone()
    if not mevcut:
        conn.close()
        return jsonify({'error': 'Kayıt bulunamadı'}), 404
    alanlar, degerler = [], []
    for ad in ('blok', 'section', 'sira', 'kolon', 'kategori', 'aciklama', 'duzeltme_notu'):
        if ad in form:
            alanlar.append(f'{ad}=?')
            degerler.append(metin(form, ad))
    if 'kolon_id' in form:
        alanlar.append('kolon_id=?')
        degerler.append(sayi(form.get('kolon_id')) or None)
    durum = (form.get('durum') or '').strip()
    if durum in PUNCH_DURUMLAR and durum != mevcut['durum']:
        alanlar.append('durum=?')
        degerler.append(durum)
        if durum == 'duzeltildi':
            alanlar += ['duzelten=?', 'duzeltme=?']
            degerler += [(u['full_name'] or u['username']) if u else '',
                         metin(form, 'duzeltme') or datetime.now().strftime('%Y-%m-%d')]
        else:
            alanlar += ['duzelten=?', 'duzeltme=?']
            degerler += ['', '']
    if alanlar:
        conn.execute(f"UPDATE punch_items SET {', '.join(alanlar)} WHERE id=? AND site_id=?",
                     (*degerler, pid, sid))
    if metin(form, 'kategori'):
        conn.execute('INSERT OR IGNORE INTO punch_kategorileri (site_id, ad) VALUES (?,?)',
                     (sid, metin(form, 'kategori')))
    eklenen = _punch_foto_kaydet(conn, sid, pid, metin(form, 'foto_tur') or 'duzeltme')
    conn.commit()
    conn.close()
    return jsonify({'ok': True, 'foto': eklenen})


@app.route('/api/sites/<int:sid>/punch/<int:pid>', methods=['DELETE'])
def delete_punch(sid, pid):
    conn = get_db()
    conn.execute('DELETE FROM punch_items WHERE id=? AND site_id=?', (pid, sid))
    conn.commit()
    conn.close()
    return jsonify({'ok': True})


@app.route('/api/sites/<int:sid>/punch/<int:pid>/photos', methods=['GET'])
def get_punch_photos(sid, pid):
    conn = get_db()
    rows = conn.execute('SELECT id, tur, created_at FROM punch_photos WHERE site_id=? AND punch_id=? '
                        'ORDER BY id', (sid, pid)).fetchall()
    conn.close()
    return jsonify([dict(r) for r in rows])


@app.route('/api/sites/<int:sid>/punch/photo/<int:fid>', methods=['GET'])
def get_punch_photo(sid, fid):
    conn = get_db()
    r = conn.execute('SELECT photo, mime FROM punch_photos WHERE id=? AND site_id=?', (fid, sid)).fetchone()
    conn.close()
    if not r or not r['photo']:
        return jsonify({'error': 'Fotoğraf yok'}), 404
    return send_file(io.BytesIO(r['photo']), mimetype=r['mime'] or 'image/jpeg')


@app.route('/api/sites/<int:sid>/punch/photo/<int:fid>', methods=['DELETE'])
def delete_punch_photo(sid, fid):
    conn = get_db()
    conn.execute('DELETE FROM punch_photos WHERE id=? AND site_id=?', (fid, sid))
    conn.commit()
    conn.close()
    return jsonify({'ok': True})


# ─── MODÜLLER ──────────────────────────────────────────────────────────

@app.route('/api/sites/<int:sid>/modules', methods=['GET'])
def get_modules(sid):
    conn = get_db()
    rows = conn.execute('SELECT module_name, enabled FROM site_modules WHERE site_id=?', (sid,)).fetchall()
    conn.close()
    m = {r['module_name']: bool(r['enabled']) for r in rows}
    return jsonify({name: m.get(name, False) for name in AVAILABLE_MODULES})

@app.route('/api/sites/<int:sid>/modules/<name>/toggle', methods=['POST'])
def toggle_module(sid, name):
    if name not in AVAILABLE_MODULES:
        return jsonify({'error': 'Unknown module'}), 400
    conn = get_db()
    row = conn.execute('SELECT enabled FROM site_modules WHERE site_id=? AND module_name=?', (sid, name)).fetchone()
    if row:
        new_val = 0 if row['enabled'] else 1
        conn.execute('UPDATE site_modules SET enabled=? WHERE site_id=? AND module_name=?', (new_val, sid, name))
    else:
        new_val = 1
        conn.execute('INSERT INTO site_modules (site_id, module_name, enabled) VALUES (?,?,1)', (sid, name))
        if name == 'puantaj':
            has_cats = conn.execute('SELECT id FROM puantaj_categories WHERE site_id=?', (sid,)).fetchone()
            if not has_cats:
                for cat_name, order in DEFAULT_PUANTAJ_CATEGORIES:
                    conn.execute('INSERT INTO puantaj_categories (site_id, name, sort_order) VALUES (?,?,?)',
                                 (sid, cat_name, order))
        if name == 'muhasebe':
            has_cats = conn.execute('SELECT id FROM muhasebe_categories WHERE site_id=?', (sid,)).fetchone()
            if not has_cats:
                for cat_name, order in DEFAULT_MUHASEBE_CATEGORIES:
                    conn.execute('INSERT INTO muhasebe_categories (site_id, name, sort_order) VALUES (?,?,?)',
                                 (sid, cat_name, order))
        if name == 'punch':
            # Varsayılan kategoriler bir kez yazılır; sonra kullanıcı
            # silebilir / yenisini ekleyebilir.
            var = conn.execute('SELECT id FROM punch_kategorileri WHERE site_id=?', (sid,)).fetchone()
            if not var:
                for i, ad in enumerate(PUNCH_VARSAYILAN_KATEGORI):
                    conn.execute('INSERT OR IGNORE INTO punch_kategorileri (site_id, ad, sira) '
                                 'VALUES (?,?,?)', (sid, ad, i))
        if name == 'makine':
            has_cats = conn.execute('SELECT id FROM makine_categories WHERE site_id=?', (sid,)).fetchone()
            if not has_cats:
                for cat_name, order in DEFAULT_MAKINE_CATEGORIES:
                    conn.execute('INSERT INTO makine_categories (site_id, name, sort_order) VALUES (?,?,?)',
                                 (sid, cat_name, order))
        if name == 'depo':
            has_items = conn.execute('SELECT id FROM depo_items WHERE site_id=?', (sid,)).fetchone()
            if not has_items:
                for item_name, unit, itype in DEFAULT_DEPO_SITE_ITEMS + DEFAULT_DEPO_GENERAL_ITEMS:
                    conn.execute('INSERT INTO depo_items (site_id, name, unit, item_type) VALUES (?,?,?,?)',
                                 (sid, item_name, unit, itype))
    conn.commit()
    conn.close()
    return jsonify({'enabled': bool(new_val)})

# ─── PUANTAJ ───────────────────────────────────────────────────────────

@app.route('/api/sites/<int:sid>/puantaj/categories', methods=['GET'])
def get_puantaj_categories(sid):
    conn = get_db()
    cats = conn.execute('SELECT * FROM puantaj_categories WHERE site_id=? ORDER BY sort_order, id', (sid,)).fetchall()
    conn.close()
    return jsonify([dict(c) for c in cats])

@app.route('/api/sites/<int:sid>/puantaj/categories', methods=['POST'])
def add_puantaj_category(sid):
    d    = request.json or {}
    conn = get_db()
    max_o = conn.execute('SELECT COALESCE(MAX(sort_order),0) FROM puantaj_categories WHERE site_id=?', (sid,)).fetchone()[0]
    conn.execute('INSERT INTO puantaj_categories (site_id, name, sort_order) VALUES (?,?,?)',
                 (sid, d['name'], max_o + 1))
    conn.commit()
    conn.close()
    return jsonify({'ok': True})

@app.route('/api/sites/<int:sid>/puantaj/categories/<int:cid>', methods=['DELETE'])
def delete_puantaj_category(sid, cid):
    conn = get_db()
    conn.execute('DELETE FROM puantaj_categories WHERE id=? AND site_id=?', (cid, sid))
    conn.commit()
    conn.close()
    return jsonify({'ok': True})

@app.route('/api/sites/<int:sid>/puantaj', methods=['GET'])
def get_puantaj(sid):
    date = request.args.get('date', datetime.now().strftime('%Y-%m-%d'))
    conn = get_db()
    cats    = conn.execute('SELECT * FROM puantaj_categories WHERE site_id=? ORDER BY sort_order, id', (sid,)).fetchall()
    subs    = conn.execute('SELECT id, name FROM subcontractors WHERE site_id=? ORDER BY id', (sid,)).fetchall()
    entries = conn.execute('SELECT * FROM puantaj_entries WHERE site_id=? AND date=?', (sid, date)).fetchall()
    # Detaylı tablodan otomatik sayım: çalışma sayılan statüler
    placeholders = ','.join('?' * len(PUAN_WORKING_STATUSES))
    person_rows = conn.execute(
        f'''SELECT p.entity_type, p.entity_id, p.category_id, COUNT(*) AS cnt
            FROM puantaj_person_days d
            JOIN puantaj_persons p ON p.id = d.person_id
            WHERE d.site_id=? AND d.date=?
              AND d.status IN ({placeholders})
              AND p.active=1 AND p.category_id IS NOT NULL
            GROUP BY p.entity_type, p.entity_id, p.category_id''',
        (sid, date) + PUAN_WORKING_STATUSES
    ).fetchall()
    ayar = puan_ayarlari(conn, sid)
    conn.close()
    entry_map = {}
    for e in entries:
        key = f"{e['entity_type']}_{e['entity_id']}_{e['category_id']}"
        entry_map[key] = e['count']
    person_map = {}
    for r in person_rows:
        key = f"{r['entity_type']}_{r['entity_id']}_{r['category_id']}"
        person_map[key] = r['cnt']
    return jsonify({
        'date':           date,
        'categories':     [dict(c) for c in cats],
        'subcontractors': [dict(s) for s in subs],
        'entries':        entry_map,
        'person_entries': person_map,  # detaylıdan auto-doldurma için
        'ayar':           ayar,        # hafta sonu günleri arayüzde de gerekli
    })

@app.route('/api/sites/<int:sid>/puantaj/save', methods=['POST'])
def save_puantaj(sid):
    d       = request.json or {}
    date    = d.get('date')
    entries = d.get('entries', [])
    if not date:
        return jsonify({'error': 'date required'}), 400
    conn = get_db()
    for e in entries:
        count   = int(e.get('count', 0))
        eid     = int(e.get('entity_id', 0))
        cid     = int(e['category_id'])
        etype   = e['entity_type']
        if count > 0:
            conn.execute('''
                INSERT INTO puantaj_entries (site_id, date, entity_type, entity_id, category_id, count)
                VALUES (?,?,?,?,?,?)
                ON CONFLICT(site_id, date, entity_type, entity_id, category_id) DO UPDATE SET count=excluded.count
            ''', (sid, date, etype, eid, cid, count))
        else:
            conn.execute('DELETE FROM puantaj_entries WHERE site_id=? AND date=? AND entity_type=? AND entity_id=? AND category_id=?',
                         (sid, date, etype, eid, cid))
    conn.commit()
    conn.close()
    return jsonify({'ok': True})

# ─── PUANTAJ PERSONELLER ───────────────────────────────────────────────
# Sahada fiilen bulunan sayılan statüler (günlük personel sayısı için)
# Not: 'weekend_off' sahada değildir — ücretli sayılır ama başı sayılmaz.
PUAN_WORKING_STATUSES = ('worked', 'holiday_worked', 'weekend_worked', 'half_day')
# Ücretli (hak edişte gün olarak sayılan) statüler
PUAN_PAID_STATUSES = ('worked', 'holiday_worked', 'weekend_worked', 'weekend_off',
                      'paid_leave', 'sick', 'annual_leave', 'half_day')
# Gün ağırlığı: yarım gün yevmiyenin yarısı sayılır (kişi sayımında 1 kişidir)
PUAN_GUN_AGIRLIK = {'half_day': 0.5}
PUAN_STATU_ETIKET = {
    'worked': 'Çalıştı', 'half_day': 'Yarım Gün', 'paid_leave': 'Ücretli İzin',
    'annual_leave': 'Yıllık İzin', 'unpaid_leave': 'Ücretsiz İzin', 'sick': 'Raporlu',
    'absent': 'Gelmedi', 'holiday_worked': 'Resmi Tatil Çalıştı',
    'weekend_off': 'Haftasonu - Çalışmadı', 'weekend_worked': 'Haftasonu - Çalıştı',
}
PUAN_STATU_KISA = {
    'worked': 'Ç', 'half_day': 'Y', 'paid_leave': 'Üİ', 'annual_leave': 'Yİ',
    'unpaid_leave': 'ÜZ', 'sick': 'R', 'absent': 'G', 'holiday_worked': 'T',
    'weekend_off': 'HT', 'weekend_worked': 'HÇ',
}


PUAN_AYAR_VARSAYILAN = {
    'maas_tipi': 'aylik', 'ay_gun_sayisi': 30.0, 'haftalik_saat': 45.0, 'gunluk_saat': 9.0,
    'hafta_sonu_gunleri': '6,7', 'hafta_sonu_carpani': 1.0, 'resmi_tatil_carpani': 1.0,
    'yarim_gun_orani': 0.5, 'fm_ucretli': 0, 'fm_carpani': 1.5,
    'fm_hafta_sonu_carpani': 2.0, 'fm_hafta_sonu_dahil': 0, 'para_birimi': 'TRY',
}


def puan_ayarlari(conn, sid):
    """Sahanın puantaj ayarları; kayıt yoksa varsayılanlar."""
    ayar = dict(PUAN_AYAR_VARSAYILAN)
    try:
        r = conn.execute('SELECT * FROM puantaj_ayarlari WHERE site_id=?', (sid,)).fetchone()
    except sqlite3.OperationalError:
        return ayar
    if r:
        for k in ayar:
            if k in r.keys() and r[k] is not None:
                ayar[k] = r[k]
    return ayar


def puan_birim_ucret(ayar, kisi):
    """(günlük ücret, saatlik ücret) — kişinin maaş tipi yoksa sahanınki."""
    tutar = (kisi['monthly_salary'] if 'monthly_salary' in kisi.keys() else 0) or 0
    tip = ((kisi['salary_type'] if 'salary_type' in kisi.keys() else '') or '').strip() \
        or ayar['maas_tipi']
    saat = ayar['gunluk_saat'] or 9.0
    if tip == 'saatlik':
        return tutar * saat, tutar
    if tip == 'gunluk':
        gunluk = tutar
    elif tip == 'haftalik':
        calisma_gunu = max(1, 7 - len(puan_hafta_sonu_gunleri(ayar)))
        gunluk = tutar / calisma_gunu
    else:                                   # aylık
        gunluk = tutar / (ayar['ay_gun_sayisi'] or 30.0)
    return gunluk, (gunluk / saat if saat else 0)


def puan_hafta_sonu_gunleri(ayar):
    """{1..7} — 1 Pazartesi, 7 Pazar (isoweekday)."""
    ham = str(ayar.get('hafta_sonu_gunleri') or '')
    out = set()
    for p in ham.split(','):
        p = p.strip()
        if p.isdigit() and 1 <= int(p) <= 7:
            out.add(int(p))
    return out


def puan_durum_agirligi(ayar, durum):
    """Statünün yevmiye ağırlığı (çarpan dahil)."""
    if durum == 'half_day':
        return ayar['yarim_gun_orani']
    if durum == 'weekend_worked':
        return ayar['hafta_sonu_carpani']
    if durum == 'holiday_worked':
        return ayar['resmi_tatil_carpani']
    if durum in PUAN_PAID_STATUSES:
        return 1.0
    return 0.0


def puan_hakedis(ayar, kisi, gunler):
    """gunler: [(durum, fazla_mesai_saat), ...] → (hak ediş, ücretli gün, FM tutarı).

    Varsayılan ayarlarla sonuç eski kuralla aynıdır: ücretli gün × (maaş / 30),
    fazla mesai ücrete girmez.
    """
    gunluk, saatlik = puan_birim_ucret(ayar, kisi)
    gun_toplam, fm_tutar = 0.0, 0.0
    for durum, ot in gunler:
        gun_toplam += puan_durum_agirligi(ayar, durum)
        if ayar['fm_ucretli'] and ot:
            if durum == 'weekend_worked':
                # Hafta sonu zaten otomatik 8 saat FM işaretliyor; çarpan da
                # uygulandıysa aynı iş iki kez ödenmesin diye varsayılan hariç.
                if ayar['fm_hafta_sonu_dahil']:
                    fm_tutar += ot * saatlik * (ayar['fm_hafta_sonu_carpani'] or 0)
            else:
                fm_tutar += ot * saatlik * (ayar['fm_carpani'] or 0)
    return round(gun_toplam * gunluk + fm_tutar, 2), round(gun_toplam, 3), round(fm_tutar, 2)


def puan_gun_sayisi(cnt):
    """Ücretli gün toplamı — yarım gün 0,5 sayılır."""
    return sum((cnt.get(s, 0) or 0) * PUAN_GUN_AGIRLIK.get(s, 1.0) for s in PUAN_PAID_STATUSES)


def puan_calisilan_gun(cnt):
    """Fiilen çalışılan gün — yarım gün 0,5."""
    return sum((cnt.get(s, 0) or 0) * PUAN_GUN_AGIRLIK.get(s, 1.0) for s in PUAN_WORKING_STATUSES)
# Hafta sonu çalışması otomatik fazla mesai (saat)
WEEKEND_WORKED_OT = 8.0

@app.route('/api/sites/<int:sid>/puantaj/persons', methods=['GET'])
def get_puantaj_persons(sid):
    date = request.args.get('date', datetime.now().strftime('%Y-%m-%d'))
    conn = get_db()
    persons = conn.execute(
        '''SELECT p.*, c.name AS category_name FROM puantaj_persons p
           LEFT JOIN puantaj_categories c ON c.id = p.category_id
           WHERE p.site_id=? AND p.active=1
           ORDER BY p.entity_type, p.entity_id, p.full_name''',
        (sid,)
    ).fetchall()
    days = conn.execute(
        'SELECT person_id, status, overtime_hours, notes FROM puantaj_person_days WHERE site_id=? AND date=?',
        (sid, date)
    ).fetchall()
    conn.close()
    day_map = {d['person_id']: dict(d) for d in days}
    result = []
    for p in persons:
        d = dict(p)
        day = day_map.get(p['id'])
        d['day_status']     = day['status'] if day else ''
        d['overtime_hours'] = day['overtime_hours'] if day else 0
        d['day_notes']      = day['notes'] if day else ''
        # Cikis tarihi gecmisse bu gun icin personel sahada degildir.
        # Cikis gununun kendisi calisilmis sayilabilir, o yuzden kesin kucukluk.
        lv = (p['leave_date'] or '').strip()
        d['exited'] = bool(lv and lv < date)
        result.append(d)
    return jsonify({'date': date, 'persons': result})

@app.route('/api/sites/<int:sid>/puantaj/persons', methods=['POST'])
def add_puantaj_person(sid):
    d = request.json or {}
    ad = metin(d, 'full_name')
    if not ad:
        return jsonify({'error': 'Personelin adı boş olamaz'}), 400
    conn = get_db()
    c = conn.cursor()
    c.execute(
        '''INSERT INTO puantaj_persons
           (site_id, entity_type, entity_id, category_id, full_name, tc_no,
            hire_date, leave_date, role, iban, phone, monthly_salary, currency, salary_type)
           VALUES (?,?,?,?,?,?,?,?,?,?,?,?,?,?)''',
        (sid,
         d.get('entity_type', 'own'),
         sayi(d.get('entity_id')),
         d.get('category_id') or None,
         ad,
         metin(d, 'tc_no'),
         metin(d, 'hire_date'),
         metin(d, 'leave_date'),
         metin(d, 'role'),
         metin(d, 'iban'),
         metin(d, 'phone'),
         ondalik(d.get('monthly_salary')),
         d.get('currency', 'TRY'),
         d.get('salary_type') if d.get('salary_type') in ('aylik', 'haftalik', 'gunluk', 'saatlik') else '')
    )
    conn.commit()
    pid = c.lastrowid
    conn.close()
    return jsonify({'ok': True, 'id': pid})

@app.route('/api/sites/<int:sid>/puantaj/persons/<int:pid>', methods=['PUT'])
def update_puantaj_person(sid, pid):
    d = request.json or {}
    conn = get_db()
    conn.execute(
        '''UPDATE puantaj_persons SET
             entity_type=?, entity_id=?, category_id=?, full_name=?, tc_no=?,
             hire_date=?, leave_date=?, role=?, iban=?, phone=?,
             monthly_salary=?, currency=?, salary_type=?
           WHERE id=? AND site_id=?''',
        (d.get('entity_type', 'own'),
         sayi(d.get('entity_id')),
         d.get('category_id') or None,
         metin(d, 'full_name'),
         metin(d, 'tc_no'),
         metin(d, 'hire_date'),
         metin(d, 'leave_date'),
         metin(d, 'role'),
         metin(d, 'iban'),
         metin(d, 'phone'),
         ondalik(d.get('monthly_salary')),
         d.get('currency', 'TRY'),
         d.get('salary_type') if d.get('salary_type') in ('aylik', 'haftalik', 'gunluk', 'saatlik') else '',
         pid, sid)
    )
    conn.commit()
    conn.close()
    return jsonify({'ok': True})

@app.route('/api/sites/<int:sid>/puantaj/persons/<int:pid>', methods=['DELETE'])
def delete_puantaj_person(sid, pid):
    conn = get_db()
    conn.execute('UPDATE puantaj_persons SET active=0 WHERE id=? AND site_id=?', (pid, sid))
    conn.commit()
    conn.close()
    return jsonify({'ok': True})

def puantaj_aralik_verisi(conn, sid, bas, bit):
    """Aralıktaki personel × gün puantajı, sayımlar ve hak ediş.

    Aylık özetle aynı kurallar: ücretli günler × (aylık ücret / 30),
    yarım gün 0,5 sayılır.
    """
    persons = conn.execute(
        '''SELECT p.*, c.name AS category_name FROM puantaj_persons p
           LEFT JOIN puantaj_categories c ON c.id = p.category_id
           WHERE p.site_id=? AND p.active=1
           ORDER BY p.entity_type, p.entity_id, p.full_name''', (sid,)).fetchall()
    gunler = conn.execute(
        'SELECT person_id, date, status, overtime_hours FROM puantaj_person_days '
        'WHERE site_id=? AND date BETWEEN ? AND ?', (sid, bas, bit)).fetchall()
    subs = {s['id']: s['name'] for s in conn.execute(
        'SELECT id, name FROM subcontractors WHERE site_id=?', (sid,))}
    ayar = puan_ayarlari(conn, sid)

    kisi_gun = {}
    for r in gunler:
        kisi_gun.setdefault(r['person_id'], {})[r['date']] = r

    tarihler = []
    d = datetime.strptime(bas, '%Y-%m-%d')
    son = datetime.strptime(bit, '%Y-%m-%d')
    while d <= son and len(tarihler) <= 400:
        tarihler.append(d.strftime('%Y-%m-%d'))
        d += timedelta(days=1)

    satirlar = []
    for p in persons:
        gun = kisi_gun.get(p['id'], {})
        if not gun:
            continue                       # aralıkta hiç kaydı olmayan kişiyi yazma
        cnt, ot = {}, 0.0
        for t in tarihler:
            r = gun.get(t)
            if not r:
                continue
            cnt[r['status']] = cnt.get(r['status'], 0) + 1
            ot += r['overtime_hours'] or 0
        gun_listesi = [(gun[t]['status'], gun[t]['overtime_hours'] or 0)
                       for t in tarihler if t in gun]
        hakedis, ucretli, fm_tutar = puan_hakedis(ayar, p, gun_listesi)
        satirlar.append({
            'person': dict(p),
            'firma': subs.get(p['entity_id']) if p['entity_type'] == 'sub' else 'Kendi Bünyemiz',
            'gunler': {t: gun[t] for t in tarihler if t in gun},
            'counts': cnt, 'ot': ot,
            'calisilan': puan_calisilan_gun(cnt), 'ucretli': ucretli,
            'hakedis': hakedis, 'fm_tutar': fm_tutar,
            'gunluk': round(puan_birim_ucret(ayar, p)[0], 2),
        })
    return tarihler, satirlar, ayar


@app.route('/api/sites/<int:sid>/puantaj/ayarlar', methods=['GET'])
def get_puantaj_ayarlari(sid):
    conn = get_db()
    ayar = puan_ayarlari(conn, sid)
    conn.close()
    return jsonify(ayar)


@app.route('/api/sites/<int:sid>/puantaj/ayarlar', methods=['PUT'])
def set_puantaj_ayarlari(sid):
    d = request.get_json(force=True, silent=True) or {}
    ayar = dict(PUAN_AYAR_VARSAYILAN)
    try:
        for k in ayar:
            if k not in d:
                continue
            if k == 'maas_tipi':
                ayar[k] = d[k] if d[k] in ('aylik', 'haftalik', 'gunluk', 'saatlik') else 'aylik'
            elif k == 'hafta_sonu_gunleri':
                gunler = [str(int(x)) for x in (d[k] or []) if 1 <= int(x) <= 7] \
                    if isinstance(d[k], list) else \
                    [p for p in str(d[k] or '').split(',') if p.strip().isdigit()]
                ayar[k] = ','.join(sorted(set(gunler), key=int))
            elif k in ('fm_ucretli', 'fm_hafta_sonu_dahil'):
                ayar[k] = 1 if d[k] else 0
            elif k == 'para_birimi':
                ayar[k] = str(d[k] or 'TRY')[:3].upper()
            else:
                ayar[k] = max(0.0, min(999.0, float(d[k] or 0)))
    except (TypeError, ValueError):
        return jsonify({'error': 'Ayar değerleri sayı olmalı'}), 400
    if ayar['ay_gun_sayisi'] <= 0:
        ayar['ay_gun_sayisi'] = 30.0
    if ayar['gunluk_saat'] <= 0:
        ayar['gunluk_saat'] = 9.0
    conn = get_db()
    alanlar = ', '.join(ayar.keys())
    isaret = ', '.join('?' * (len(ayar) + 1))
    conn.execute(f'INSERT OR REPLACE INTO puantaj_ayarlari (site_id, {alanlar}) VALUES ({isaret})',
                 (sid, *ayar.values()))
    conn.commit()
    conn.close()
    return jsonify({'ok': True, **ayar})


@app.route('/api/sites/<int:sid>/puantaj/export', methods=['GET'])
def export_puantaj_xlsx(sid):
    """Tarih aralığı için puantaj + hak ediş tablosu (Excel)."""
    from openpyxl.styles import Font, PatternFill, Alignment, Border, Side

    def tarih(deger, yedek):
        d = (deger or '').strip()
        return d if re.fullmatch(r'\d{4}-\d{2}-\d{2}', d) else yedek

    def gun_fmt(t):
        return datetime.strptime(t, '%Y-%m-%d').strftime('%d.%m.%Y')

    bugun = datetime.now()
    bas = tarih(request.args.get('from'), bugun.replace(day=1).strftime('%Y-%m-%d'))
    bit = tarih(request.args.get('to'), bugun.strftime('%Y-%m-%d'))
    if bas > bit:
        bas, bit = bit, bas

    conn = get_db()
    saha = conn.execute('SELECT name FROM sites WHERE id=?', (sid,)).fetchone()
    tarihler, satirlar, ayar = puantaj_aralik_verisi(conn, sid, bas, bit)
    conn.close()

    wb = openpyxl.Workbook()
    kalin = Font(bold=True)
    beyaz = Font(bold=True, color='FFFFFF')
    baslik_dolgu = PatternFill('solid', fgColor='1E3A5F')
    gri = PatternFill('solid', fgColor='F1F5F9')
    orta = Alignment(horizontal='center', vertical='center')
    ince = Side(style='thin', color='D0D7E2')
    kenar = Border(left=ince, right=ince, top=ince, bottom=ince)

    # ── Sayfa 1: gün gün puantaj ──
    ws = wb.active
    ws.title = 'Puantaj'
    ws.append([f"{saha['name'] if saha else ''} · Puantaj", f'{gun_fmt(bas)} – {gun_fmt(bit)}'])
    ws['A1'].font = Font(bold=True, size=13)
    ws.append([])
    basliklar = ['Personel', 'TC No', 'Firma', 'Görev'] + [t[8:] + '.' + t[5:7] for t in tarihler] + \
                ['Çalışılan', 'Yarım', 'Gelmedi', 'FM (saat)', 'Ücretli gün', 'Hak ediş']
    ws.append(basliklar)
    for h in ws[3]:
        h.font = beyaz
        h.fill = baslik_dolgu
        h.alignment = orta
        h.border = kenar
    for s in satirlar:
        p = s['person']
        satir = [p['full_name'], p['tc_no'] or '', s['firma'],
                 p['category_name'] or p['role'] or '']
        for t in tarihler:
            r = s['gunler'].get(t)
            satir.append(PUAN_STATU_KISA.get(r['status'], '') if r else '')
        satir += [s['calisilan'], s['counts'].get('half_day', 0), s['counts'].get('absent', 0),
                  s['ot'], s['ucretli'], s['hakedis']]
        ws.append(satir)
    ilk_gun, son_gun = 5, len(tarihler) + 4        # gün sütunlarının aralığı
    for i, sut in enumerate(ws.iter_cols(min_row=3, max_row=ws.max_row), start=1):
        harf = sut[0].column_letter
        ws.column_dimensions[harf].width = (26 if i == 1 else 14 if i == 2 else
                                            16 if i <= 4 else 5 if i <= son_gun else 11)
        for h in sut[1:]:
            h.border = kenar
            if ilk_gun <= i <= son_gun:
                h.alignment = orta
    ws.freeze_panes = 'E4'

    # ── Sayfa 2: özet ve hak ediş ──
    ws2 = wb.create_sheet('Özet ve Hak Ediş')
    ws2.append([f"{saha['name'] if saha else ''} · Hak ediş özeti", f'{gun_fmt(bas)} – {gun_fmt(bit)}'])
    ws2['A1'].font = Font(bold=True, size=13)
    ws2.append([])
    ozet_basliklar = ['Personel', 'TC No', 'Firma', 'Görev', 'Çalıştı', 'Yarım gün', 'Hafta sonu çalıştı',
                      'Resmi tatil', 'Ücretli izin', 'Yıllık izin', 'Raporlu', 'Ücretsiz izin',
                      'Gelmedi', 'Fazla mesai (saat)', 'Ücretli gün', 'Aylık ücret',
                      'Para birimi', 'Hak ediş']
    ws2.append(ozet_basliklar)
    for h in ws2[3]:
        h.font = beyaz
        h.fill = baslik_dolgu
        h.alignment = orta
        h.border = kenar
    for s in satirlar:
        p, c = s['person'], s['counts']
        ws2.append([p['full_name'], p['tc_no'] or '', s['firma'],
                    p['category_name'] or p['role'] or '',
                    c.get('worked', 0), c.get('half_day', 0), c.get('weekend_worked', 0),
                    c.get('holiday_worked', 0), c.get('paid_leave', 0), c.get('annual_leave', 0),
                    c.get('sick', 0), c.get('unpaid_leave', 0), c.get('absent', 0),
                    s['ot'], s['ucretli'], p['monthly_salary'] or 0,
                    p['currency'] or 'TRY', s['hakedis']])
    son = ws2.max_row
    if satirlar:
        ws2.append(['TOPLAM', '', '', ''] + [f'=SUM({h}4:{h}{son})' for h in
                                             ('E', 'F', 'G', 'H', 'I', 'J', 'K', 'L', 'M', 'N', 'O')]
                   + ['', '', f'=SUM(R4:R{son})'])
        for h in ws2[ws2.max_row]:
            h.font = kalin
            h.fill = gri
    for i, sut in enumerate(ws2.iter_cols(min_row=3, max_row=ws2.max_row), start=1):
        harf = sut[0].column_letter
        ws2.column_dimensions[harf].width = (26 if i == 1 else 14 if i == 2 else
                                             18 if i in (3, 4) else 13)
        for h in sut[1:]:
            h.border = kenar
            if i > 4:
                h.alignment = orta
    ws2.freeze_panes = 'A4'

    # ── Sayfa 3: kısaltmalar ──
    ws3 = wb.create_sheet('Açıklama')
    ws3.append(['Kısaltma', 'Anlamı', 'Yevmiye'])
    for h in ws3[1]:
        h.font = beyaz
        h.fill = baslik_dolgu
    agirlik = {'half_day': ayar['yarim_gun_orani'],
               'weekend_worked': ayar['hafta_sonu_carpani'],
               'holiday_worked': ayar['resmi_tatil_carpani']}
    for anahtar, kisa in PUAN_STATU_KISA.items():
        ws3.append([kisa, PUAN_STATU_ETIKET.get(anahtar, anahtar),
                    agirlik.get(anahtar, 1.0) if anahtar in PUAN_PAID_STATUSES else 0])
    ws3.append([])
    tip_ad = {'aylik': 'Aylık', 'haftalik': 'Haftalık', 'gunluk': 'Günlük (yevmiye)',
              'saatlik': 'Saatlik'}.get(ayar['maas_tipi'], ayar['maas_tipi'])
    birim_aciklama = {
        'aylik': f"günlük ücret = aylık ücret / {ayar['ay_gun_sayisi']:g}",
        'haftalik': 'günlük ücret = haftalık ücret / haftalık çalışma günü',
        'gunluk': 'girilen tutar günlük yevmiyedir',
        'saatlik': f"günlük ücret = saatlik ücret × {ayar['gunluk_saat']:g} saat",
    }.get(ayar['maas_tipi'], '')
    ws3.append(['Kullanılan ayarlar', ''])
    ws3.append(['Maaş tipi', f'{tip_ad} — {birim_aciklama}'])
    ws3.append(['Haftalık / günlük saat', f"{ayar['haftalik_saat']:g} saat / {ayar['gunluk_saat']:g} saat"])
    ws3.append(['Hafta sonu çarpanı', ayar['hafta_sonu_carpani']])
    ws3.append(['Resmi tatil çarpanı', ayar['resmi_tatil_carpani']])
    ws3.append(['Yarım gün oranı', ayar['yarim_gun_orani']])
    ws3.append(['Fazla mesai ücreti',
                (f"Dahil — hafta içi ×{ayar['fm_carpani']}, hafta sonu "
                 f"×{ayar['fm_hafta_sonu_carpani']}"
                 f"{'' if ayar['fm_hafta_sonu_dahil'] else ' (hafta sonu FM hariç)'}")
                if ayar['fm_ucretli'] else 'Hak edişe dahil değil'])
    ws3.append([])
    ws3.append(['Hak ediş', 'Σ (gün ağırlığı × günlük ücret)'
                + (' + fazla mesai' if ayar['fm_ucretli'] else '')])
    ws3.column_dimensions['A'].width = 12
    ws3.column_dimensions['B'].width = 34
    ws3.column_dimensions['C'].width = 10

    cikti = io.BytesIO()
    wb.save(cikti)
    cikti.seek(0)
    ad = f"puantaj_{(saha['name'] if saha else 'saha').replace(' ', '_')}_{bas}_{bit}.xlsx"
    return send_file(cikti, as_attachment=True, download_name=ad,
                     mimetype='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet')


@app.route('/api/sites/<int:sid>/puantaj/persons/day-status', methods=['POST'])
def save_puantaj_person_day(sid):
    d = request.json or {}
    date = d.get('date')
    updates = d.get('updates', [])
    if not date:
        return jsonify({'error': 'date required'}), 400
    conn = get_db()
    for u in updates:
        pid    = int(u['person_id'])
        status = u.get('status', '')
        ot     = float(u.get('overtime_hours', 0) or 0)
        notes  = u.get('notes', '')
        # Hafta sonu çalışıldıysa varsayılan 8 saat fazla mesai
        if status == 'weekend_worked' and ot <= 0:
            ot = WEEKEND_WORKED_OT
        if status:
            conn.execute(
                '''INSERT INTO puantaj_person_days (site_id, person_id, date, status, overtime_hours, notes)
                   VALUES (?,?,?,?,?,?)
                   ON CONFLICT(person_id, date) DO UPDATE SET
                     status=excluded.status,
                     overtime_hours=excluded.overtime_hours,
                     notes=excluded.notes''',
                (sid, pid, date, status, ot, notes)
            )
        else:
            conn.execute('DELETE FROM puantaj_person_days WHERE person_id=? AND date=?', (pid, date))
    conn.commit()
    conn.close()
    return jsonify({'ok': True})

@app.route('/api/sites/<int:sid>/puantaj/monthly', methods=['GET'])
def get_puantaj_monthly(sid):
    """YYYY-MM ay için kişi bazlı statü matrisi + hak ediş hesabı."""
    month = request.args.get('month', datetime.now().strftime('%Y-%m'))
    try:
        year, mon = month.split('-')
        year, mon = int(year), int(mon)
    except Exception:
        return jsonify({'error': 'invalid month format (YYYY-MM)'}), 400
    # Ay başı/sonu
    import calendar
    days_in_month = calendar.monthrange(year, mon)[1]
    start = f'{year:04d}-{mon:02d}-01'
    end   = f'{year:04d}-{mon:02d}-{days_in_month:02d}'

    conn = get_db()
    persons = conn.execute(
        '''SELECT p.*, c.name AS category_name FROM puantaj_persons p
           LEFT JOIN puantaj_categories c ON c.id = p.category_id
           WHERE p.site_id=? AND p.active=1
           ORDER BY p.entity_type, p.entity_id, p.full_name''',
        (sid,)
    ).fetchall()
    pdays = conn.execute(
        'SELECT person_id, date, status, overtime_hours FROM puantaj_person_days WHERE site_id=? AND date BETWEEN ? AND ?',
        (sid, start, end)
    ).fetchall()
    subs = {s['id']: s['name'] for s in conn.execute(
        'SELECT id, name FROM subcontractors WHERE site_id=?', (sid,)).fetchall()}
    ayar = puan_ayarlari(conn, sid)
    conn.close()

    # Kişi başı statü map'i
    by_person = {}
    for r in pdays:
        by_person.setdefault(r['person_id'], {})[r['date']] = {
            'status': r['status'], 'overtime': r['overtime_hours']
        }

    result = []
    for p in persons:
        pd = dict(p)
        statuses = by_person.get(p['id'], {})
        # Sayım
        cnt = {'worked': 0, 'half_day': 0, 'holiday_worked': 0, 'paid_leave': 0,
               'unpaid_leave': 0, 'sick': 0, 'absent': 0, 'annual_leave': 0,
               'weekend_worked': 0, 'weekend_off': 0}
        ot_total = 0.0
        days_arr = []
        for day in range(1, days_in_month + 1):
            dstr = f'{year:04d}-{mon:02d}-{day:02d}'
            entry = statuses.get(dstr)
            if entry:
                cnt[entry['status']] = cnt.get(entry['status'], 0) + 1
                ot_total += entry['overtime'] or 0
            days_arr.append({'date': dstr, **(entry or {'status': '', 'overtime': 0})})
        # Hak ediş: ücretli sayılan günler × günlük yevmiye
        # Ücretli: çalıştı + ücretli izin + raporlu + resmi tatil çalıştı + yıllık izin
        #          + hafta sonu (çalışsın ya da çalışmasın 8 saat çalıştı sayılır)
        gun_listesi = [(e['status'], e['overtime'] or 0) for e in statuses.values()]
        earnings, paid_days, fm_tutar = puan_hakedis(ayar, p, gun_listesi)
        pd['days']        = days_arr
        pd['counts']      = cnt
        pd['ot_total']    = ot_total
        pd['earnings']    = earnings
        pd['paid_days']   = paid_days
        pd['fm_earnings'] = fm_tutar
        pd['gunluk_ucret'] = round(puan_birim_ucret(ayar, p)[0], 2)
        pd['entity_name'] = subs.get(p['entity_id']) if p['entity_type'] == 'sub' else 'Kendi Bünyemiz'
        result.append(pd)

    return jsonify({
        'month':          month,
        'days_in_month':  days_in_month,
        'persons':        result,
    })

# ─── BETON ─────────────────────────────────────────────────────────────

@app.route('/api/sites/<int:sid>/beton', methods=['GET'])
def get_beton(sid):
    date = request.args.get('date', datetime.now().strftime('%Y-%m-%d'))
    conn = get_db()
    entries = conn.execute(
        'SELECT * FROM beton_entries WHERE site_id=? AND date=? ORDER BY created_at ASC',
        (sid, date)
    ).fetchall()
    # Geçmiş kullanım yerleri (autocomplete için)
    past_kullanim = conn.execute(
        '''SELECT DISTINCT kullanim FROM beton_entries
           WHERE site_id=? AND kullanim != ''
           ORDER BY created_at DESC LIMIT 20''', (sid,)
    ).fetchall()
    conn.close()
    entries_list = [dict(e) for e in entries]
    total_m3     = sum(e['m3'] for e in entries_list)
    return jsonify({
        'date':         date,
        'entries':      entries_list,
        'total_m3':     total_m3,
        'count':        len(entries_list),
        'past_kullanim': [r['kullanim'] for r in past_kullanim],
    })

def _beton_body(d):
    """request.json -> ortak alan map'i (POST/PUT için)"""
    def opt_num(k):
        v = d.get(k)
        if v is None or v == '': return None
        try: return float(v)
        except: return None
    def opt_int(k):
        v = d.get(k)
        if v is None or v == '': return None
        try: return int(v)
        except: return None
    return {
        'date':           d.get('date'),
        'm3':             float(d.get('m3') or 0),
        'ordered_m3':     float(d.get('ordered_m3') or 0),
        'concrete_class': (d.get('concrete_class') or '').strip(),
        'plant':          (d.get('plant') or '').strip(),
        'requested_by':   (d.get('requested_by') or '').strip(),
        'irsaliye_no':    (d.get('irsaliye_no') or '').strip(),
        'plaka':          (d.get('plaka') or '').strip().upper(),
        'kullanim':       (d.get('kullanim') or '').strip(),
        'slump_cm':       opt_num('slump_cm'),
        'slump_ok':       opt_int('slump_ok'),
        'sample_taken':   1 if d.get('sample_taken') else 0,
        'notes':          (d.get('notes') or '').strip(),
    }

@app.route('/api/sites/<int:sid>/beton/entries', methods=['POST'])
def add_beton_entry(sid):
    b = _beton_body(request.json or {})
    conn = get_db()
    cid = _client_id_al(request.json or {})
    var = _mevcut_client_kaydi(conn, 'beton_entries', sid, cid)
    if var:
        conn.close()
        return jsonify({'ok': True, 'id': var, 'duplicate': True})
    conn.execute(
        '''INSERT INTO beton_entries
           (site_id, date, m3, ordered_m3, concrete_class, plant, requested_by,
            irsaliye_no, plaka, kullanim, slump_cm, slump_ok, sample_taken, notes, client_id)
           VALUES (?,?,?,?,?,?,?,?,?,?,?,?,?,?,?)''',
        (sid, b['date'], b['m3'], b['ordered_m3'], b['concrete_class'], b['plant'],
         b['requested_by'], b['irsaliye_no'], b['plaka'], b['kullanim'],
         b['slump_cm'], b['slump_ok'], b['sample_taken'], b['notes'], cid)
    )
    conn.commit()
    conn.close()
    return jsonify({'ok': True})

@app.route('/api/sites/<int:sid>/beton/entries/<int:eid>', methods=['PUT'])
def update_beton_entry(sid, eid):
    b = _beton_body(request.json or {})
    conn = get_db()
    conn.execute(
        '''UPDATE beton_entries SET
             date=?, m3=?, ordered_m3=?, concrete_class=?, plant=?, requested_by=?,
             irsaliye_no=?, plaka=?, kullanim=?, slump_cm=?, slump_ok=?,
             sample_taken=?, notes=?
           WHERE id=? AND site_id=?''',
        (b['date'], b['m3'], b['ordered_m3'], b['concrete_class'], b['plant'],
         b['requested_by'], b['irsaliye_no'], b['plaka'], b['kullanim'],
         b['slump_cm'], b['slump_ok'], b['sample_taken'], b['notes'], eid, sid)
    )
    conn.commit()
    conn.close()
    return jsonify({'ok': True})

@app.route('/api/sites/<int:sid>/beton/entries/<int:eid>', methods=['DELETE'])
def delete_beton_entry(sid, eid):
    conn = get_db()
    conn.execute('DELETE FROM beton_entries WHERE id=? AND site_id=?', (eid, sid))
    conn.commit()
    conn.close()
    return jsonify({'ok': True})

@app.route('/api/sites/<int:sid>/beton/monthly', methods=['GET'])
def get_beton_monthly(sid):
    """Aylık beton verileri + agregat (grafikler için)"""
    month = request.args.get('month', datetime.now().strftime('%Y-%m'))
    try:
        year, mon = month.split('-')
        year, mon = int(year), int(mon)
    except Exception:
        return jsonify({'error': 'invalid month format (YYYY-MM)'}), 400
    import calendar
    days_in_month = calendar.monthrange(year, mon)[1]
    start = f'{year:04d}-{mon:02d}-01'
    end   = f'{year:04d}-{mon:02d}-{days_in_month:02d}'

    conn = get_db()
    entries = conn.execute(
        '''SELECT * FROM beton_entries
           WHERE site_id=? AND date BETWEEN ? AND ?
           ORDER BY date DESC, created_at DESC''',
        (sid, start, end)
    ).fetchall()
    # Autocomplete listeleri (tüm geçmişten)
    past_kullanim = [r['kullanim'] for r in conn.execute(
        "SELECT DISTINCT kullanim FROM beton_entries WHERE site_id=? AND kullanim != '' ORDER BY created_at DESC LIMIT 30",
        (sid,)).fetchall()]
    past_plants = [r['plant'] for r in conn.execute(
        "SELECT DISTINCT plant FROM beton_entries WHERE site_id=? AND plant != '' ORDER BY created_at DESC LIMIT 30",
        (sid,)).fetchall()]
    past_requesters = [r['requested_by'] for r in conn.execute(
        "SELECT DISTINCT requested_by FROM beton_entries WHERE site_id=? AND requested_by != '' ORDER BY created_at DESC LIMIT 30",
        (sid,)).fetchall()]
    conn.close()

    entries_list = [dict(e) for e in entries]
    by_class, by_plant, by_day = {}, {}, {}
    totals = {
        'ordered': 0.0, 'delivered': 0.0, 'count': len(entries_list),
        'slump_total': 0, 'slump_ok': 0,
        'sample_total': len(entries_list), 'sample_taken': 0,
    }
    for e in entries_list:
        cls   = e.get('concrete_class') or 'Belirtilmemiş'
        plant = e.get('plant')          or 'Belirtilmemiş'
        day   = e['date'][-2:]
        m3    = e.get('m3') or 0
        by_class[cls]   = by_class.get(cls, 0)   + m3
        by_plant[plant] = by_plant.get(plant, 0) + m3
        by_day[day]     = by_day.get(day, 0)     + m3
        totals['ordered']   += e.get('ordered_m3') or 0
        totals['delivered'] += m3
        if e.get('slump_ok') is not None:
            totals['slump_total'] += 1
            if e['slump_ok']:
                totals['slump_ok'] += 1
        if e.get('sample_taken'):
            totals['sample_taken'] += 1

    return jsonify({
        'month':           month,
        'days_in_month':   days_in_month,
        'entries':         entries_list,
        'by_class':        by_class,
        'by_plant':        by_plant,
        'by_day':          by_day,
        'totals':          totals,
        'past_kullanim':   past_kullanim,
        'past_plants':     past_plants,
        'past_requesters': past_requesters,
    })

@app.route('/api/sites/<int:sid>/beton/export', methods=['GET'])
def export_beton_xlsx(sid):
    """Tarih aralığı için beton teslimatları + özet (Excel)."""
    from openpyxl.styles import Font, PatternFill, Alignment, Border, Side

    def tarih(deger, yedek):
        d = (deger or '').strip()
        return d if re.fullmatch(r'\d{4}-\d{2}-\d{2}', d) else yedek

    def gun_fmt(t):
        try:
            return datetime.strptime(t, '%Y-%m-%d').strftime('%d.%m.%Y')
        except ValueError:
            return t

    bugun = datetime.now()
    conn = get_db()
    sinir = conn.execute('SELECT MIN(date) a, MAX(date) b FROM beton_entries WHERE site_id=?',
                         (sid,)).fetchone()
    bas = tarih(request.args.get('from'), (sinir['a'] if sinir and sinir['a'] else
                                           bugun.replace(day=1).strftime('%Y-%m-%d')))
    bit = tarih(request.args.get('to'), (sinir['b'] if sinir and sinir['b'] else
                                         bugun.strftime('%Y-%m-%d')))
    if bas > bit:
        bas, bit = bit, bas
    saha = conn.execute('SELECT name FROM sites WHERE id=?', (sid,)).fetchone()
    kayitlar = [dict(r) for r in conn.execute(
        'SELECT * FROM beton_entries WHERE site_id=? AND date BETWEEN ? AND ? '
        'ORDER BY date, created_at, id', (sid, bas, bit))]
    conn.close()

    wb = openpyxl.Workbook()
    kalin = Font(bold=True)
    beyaz = Font(bold=True, color='FFFFFF')
    baslik_dolgu = PatternFill('solid', fgColor='1E3A5F')
    gri = PatternFill('solid', fgColor='F1F5F9')
    orta = Alignment(horizontal='center', vertical='center')
    ince = Side(style='thin', color='D0D7E2')
    kenar = Border(left=ince, right=ince, top=ince, bottom=ince)
    ad_saha = saha['name'] if saha else ''

    def baslik_yaz(ws, basliklar, satir=3):
        ws.append(basliklar)
        for h in ws[satir]:
            h.font = beyaz
            h.fill = baslik_dolgu
            h.alignment = orta
            h.border = kenar

    def sutun_duzen(ws, genislikler, ortala_baslangic=None, ilk_satir=3):
        for i, sut in enumerate(ws.iter_cols(min_row=ilk_satir, max_row=ws.max_row), start=1):
            harf = sut[0].column_letter
            ws.column_dimensions[harf].width = genislikler[i - 1] if i <= len(genislikler) else 13
            for h in sut[1:]:
                h.border = kenar
                if ortala_baslangic and i >= ortala_baslangic:
                    h.alignment = orta

    # ── Sayfa 1: teslimatlar ──
    ws = wb.active
    ws.title = 'Teslimatlar'
    ws.append([f'{ad_saha} · Beton teslimatları', f'{gun_fmt(bas)} – {gun_fmt(bit)}'])
    ws['A1'].font = Font(bold=True, size=13)
    ws.append([])
    baslik_yaz(ws, ['Tarih', 'Sınıf', 'Söylenen (m³)', 'Gelen (m³)', 'Fark (m³)', 'Santral',
                    'İsteyen', 'İrsaliye No', 'Plaka', 'Kullanım yeri', 'Slump (cm)',
                    'Slump uygun', 'Numune', 'Not'])
    for e in kayitlar:
        soylenen = e.get('ordered_m3') or 0
        gelen = e.get('m3') or 0
        slump_ok = e.get('slump_ok')
        ws.append([gun_fmt(e['date']), e.get('concrete_class') or '', soylenen, gelen,
                   round(gelen - soylenen, 2), e.get('plant') or '', e.get('requested_by') or '',
                   e.get('irsaliye_no') or '', e.get('plaka') or '', e.get('kullanim') or '',
                   e.get('slump_cm') if e.get('slump_cm') is not None else '',
                   '' if slump_ok is None else ('Evet' if slump_ok else 'Hayır'),
                   'Alındı' if e.get('sample_taken') else '', e.get('notes') or ''])
    son = ws.max_row
    if kayitlar:
        ws.append(['TOPLAM', '', f'=SUM(C4:C{son})', f'=SUM(D4:D{son})', f'=SUM(E4:E{son})'])
        for h in ws[ws.max_row]:
            h.font = kalin
            h.fill = gri
    sutun_duzen(ws, [12, 10, 14, 12, 11, 18, 16, 16, 12, 26, 11, 12, 10, 30], ortala_baslangic=3)
    ws.freeze_panes = 'C4'

    # ── Sayfa 2: özet ──
    ws2 = wb.create_sheet('Özet')
    ws2.append([f'{ad_saha} · Beton özeti', f'{gun_fmt(bas)} – {gun_fmt(bit)}'])
    ws2['A1'].font = Font(bold=True, size=13)
    ws2.append([])
    soylenen_t = sum(e.get('ordered_m3') or 0 for e in kayitlar)
    gelen_t = sum(e.get('m3') or 0 for e in kayitlar)
    slump_olcum = [e for e in kayitlar if e.get('slump_ok') is not None]
    slump_uygun = [e for e in slump_olcum if e['slump_ok']]
    numune = [e for e in kayitlar if e.get('sample_taken')]
    baslik_yaz(ws2, ['Başlık', 'Değer'])
    for ad, deger in (('Teslimat sayısı', len(kayitlar)),
                      ('Söylenen toplam (m³)', round(soylenen_t, 2)),
                      ('Gelen toplam (m³)', round(gelen_t, 2)),
                      ('Fark (m³)', round(gelen_t - soylenen_t, 2)),
                      ('Slump ölçülen / uygun', f'{len(slump_olcum)} / {len(slump_uygun)}'),
                      ('Numune alınan teslimat', len(numune)),
                      ('Gün sayısı (teslimat yapılan)', len({e['date'] for e in kayitlar}))):
        ws2.append([ad, deger])
    for kirilim, alan, etiket in (('Beton sınıfı', 'concrete_class', 'Sınıf'),
                                  ('Santral', 'plant', 'Santral'),
                                  ('Kullanım yeri', 'kullanim', 'Kullanım yeri')):
        ws2.append([])
        ws2.append([kirilim, 'm³', 'Teslimat'])
        for h in ws2[ws2.max_row]:
            h.font = kalin
            h.fill = gri
            h.border = kenar
        toplam = {}
        for e in kayitlar:
            anahtar = (e.get(alan) or '').strip() or 'Belirtilmemiş'
            t = toplam.setdefault(anahtar, [0.0, 0])
            t[0] += e.get('m3') or 0
            t[1] += 1
        for anahtar, (m3, adet) in sorted(toplam.items(), key=lambda x: -x[1][0]):
            ws2.append([anahtar, round(m3, 2), adet])
    sutun_duzen(ws2, [34, 16, 12], ortala_baslangic=2)

    # ── Sayfa 3: günlük döküm ──
    ws3 = wb.create_sheet('Günlük')
    ws3.append([f'{ad_saha} · Günlük beton', f'{gun_fmt(bas)} – {gun_fmt(bit)}'])
    ws3['A1'].font = Font(bold=True, size=13)
    ws3.append([])
    baslik_yaz(ws3, ['Tarih', 'Teslimat', 'Söylenen (m³)', 'Gelen (m³)', 'Sınıflar'])
    gunluk = {}
    for e in kayitlar:
        g = gunluk.setdefault(e['date'], {'adet': 0, 'soylenen': 0.0, 'gelen': 0.0, 'sinif': set()})
        g['adet'] += 1
        g['soylenen'] += e.get('ordered_m3') or 0
        g['gelen'] += e.get('m3') or 0
        if (e.get('concrete_class') or '').strip():
            g['sinif'].add(e['concrete_class'].strip())
    for t in sorted(gunluk):
        g = gunluk[t]
        ws3.append([gun_fmt(t), g['adet'], round(g['soylenen'], 2), round(g['gelen'], 2),
                    ', '.join(sorted(g['sinif']))])
    son3 = ws3.max_row
    if gunluk:
        ws3.append(['TOPLAM', f'=SUM(B4:B{son3})', f'=SUM(C4:C{son3})', f'=SUM(D4:D{son3})'])
        for h in ws3[ws3.max_row]:
            h.font = kalin
            h.fill = gri
    sutun_duzen(ws3, [14, 12, 15, 13, 30], ortala_baslangic=2)
    ws3.freeze_panes = 'A4'

    cikti = io.BytesIO()
    wb.save(cikti)
    cikti.seek(0)
    dosya = f"beton_{ad_saha.replace(' ', '_') or 'saha'}_{bas}_{bit}.xlsx"
    return send_file(cikti, as_attachment=True, download_name=dosya,
                     mimetype='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet')


# ─── MUHASEBE ──────────────────────────────────────────────────────────

@app.route('/api/sites/<int:sid>/muhasebe/categories', methods=['GET'])
def get_muhasebe_categories(sid):
    conn = get_db()
    cats = conn.execute('SELECT * FROM muhasebe_categories WHERE site_id=? ORDER BY sort_order, id', (sid,)).fetchall()
    conn.close()
    return jsonify([dict(c) for c in cats])

@app.route('/api/sites/<int:sid>/muhasebe/categories', methods=['POST'])
def add_muhasebe_category(sid):
    d    = request.json or {}
    conn = get_db()
    max_o = conn.execute('SELECT COALESCE(MAX(sort_order),0) FROM muhasebe_categories WHERE site_id=?', (sid,)).fetchone()[0]
    conn.execute('INSERT INTO muhasebe_categories (site_id, name, sort_order) VALUES (?,?,?)',
                 (sid, d['name'], max_o + 1))
    conn.commit()
    conn.close()
    return jsonify({'ok': True})

@app.route('/api/sites/<int:sid>/muhasebe/categories/<int:cid>', methods=['DELETE'])
def delete_muhasebe_category(sid, cid):
    conn = get_db()
    conn.execute('DELETE FROM muhasebe_categories WHERE id=? AND site_id=?', (cid, sid))
    conn.commit()
    conn.close()
    return jsonify({'ok': True})

@app.route('/api/sites/<int:sid>/muhasebe', methods=['GET'])
def get_muhasebe(sid):
    date = request.args.get('date', datetime.now().strftime('%Y-%m-%d'))
    conn = get_db()
    cats    = conn.execute('SELECT * FROM muhasebe_categories WHERE site_id=? ORDER BY sort_order, id', (sid,)).fetchall()
    entries = conn.execute(
        '''SELECT e.*, c.name AS cat_name
           FROM muhasebe_entries e
           JOIN muhasebe_categories c ON c.id = e.category_id
           WHERE e.site_id=? AND e.date=?
           ORDER BY e.created_at DESC''',
        (sid, date)
    ).fetchall()
    conn.close()
    entries_list = [dict(e) for e in entries]
    total = sum(e['amount'] for e in entries_list)
    cat_totals = {}
    for e in entries_list:
        cat_totals[e['category_id']] = cat_totals.get(e['category_id'], 0) + e['amount']
    return jsonify({
        'date':       date,
        'categories': [dict(c) for c in cats],
        'entries':    entries_list,
        'total':      total,
        'cat_totals': cat_totals,
    })

@app.route('/api/sites/<int:sid>/muhasebe/monthly', methods=['GET'])
def get_muhasebe_monthly(sid):
    month = request.args.get('month', datetime.now().strftime('%Y-%m'))
    try:
        year, mon = month.split('-')
        year, mon = int(year), int(mon)
    except Exception:
        return jsonify({'error': 'invalid month'}), 400
    import calendar
    dim = calendar.monthrange(year, mon)[1]
    start = f'{year:04d}-{mon:02d}-01'
    end   = f'{year:04d}-{mon:02d}-{dim:02d}'
    conn = get_db()
    rows = conn.execute(
        '''SELECT m.*, c.name AS cat_name
           FROM muhasebe_entries m
           JOIN muhasebe_categories c ON c.id = m.category_id
           WHERE m.site_id=? AND m.date BETWEEN ? AND ?
           ORDER BY m.date DESC, m.id DESC''',
        (sid, start, end)
    ).fetchall()
    conn.close()
    entries = [dict(r) for r in rows]
    by_cat, by_day = {}, {}
    total = 0
    for e in entries:
        c = e['cat_name'] or 'Belirtilmemiş'
        by_cat[c] = by_cat.get(c, 0) + (e['amount'] or 0)
        d = e['date'][-2:]
        by_day[d] = by_day.get(d, 0) + (e['amount'] or 0)
        total += e['amount'] or 0
    return jsonify({
        'month': month, 'days_in_month': dim,
        'entries': entries, 'by_cat': by_cat, 'by_day': by_day, 'total': total,
    })

@app.route('/api/sites/<int:sid>/muhasebe/entries', methods=['POST'])
def add_muhasebe_entry(sid):
    d = request.json or {}
    kategori = sayi(d.get('category_id'))
    if not kategori:
        return jsonify({'error': 'Gider kalemi için kategori seçmelisiniz'}), 400
    conn = get_db()
    conn.execute(
        'INSERT INTO muhasebe_entries (site_id, date, category_id, description, amount) VALUES (?,?,?,?,?)',
        (sid, d.get('date'), kategori, metin(d, 'description'), ondalik(d.get('amount')))
    )
    conn.commit()
    conn.close()
    return jsonify({'ok': True})

@app.route('/api/sites/<int:sid>/muhasebe/entries/<int:eid>', methods=['DELETE'])
def delete_muhasebe_entry(sid, eid):
    conn = get_db()
    conn.execute('DELETE FROM muhasebe_entries WHERE id=? AND site_id=?', (eid, sid))
    conn.commit()
    conn.close()
    return jsonify({'ok': True})

# ─── MAKİNE ────────────────────────────────────────────────────────────

@app.route('/api/sites/<int:sid>/makine/categories', methods=['GET'])
def get_makine_categories(sid):
    conn = get_db()
    cats = conn.execute('SELECT * FROM makine_categories WHERE site_id=? ORDER BY sort_order, id', (sid,)).fetchall()
    conn.close()
    return jsonify([dict(c) for c in cats])

@app.route('/api/sites/<int:sid>/makine/categories', methods=['POST'])
def add_makine_category(sid):
    d    = request.json or {}
    conn = get_db()
    ad = metin(d, 'name')
    if not ad:
        conn.close()
        return jsonify({'error': 'Kategori adı boş olamaz'}), 400
    max_o = conn.execute('SELECT COALESCE(MAX(sort_order),0) FROM makine_categories WHERE site_id=?', (sid,)).fetchone()[0]
    conn.execute('INSERT INTO makine_categories (site_id, name, sort_order) VALUES (?,?,?)',
                 (sid, ad, max_o + 1))
    conn.commit()
    conn.close()
    return jsonify({'ok': True})

@app.route('/api/sites/<int:sid>/makine/categories/<int:cid>', methods=['DELETE'])
def delete_makine_category(sid, cid):
    conn = get_db()
    conn.execute('DELETE FROM makine_categories WHERE id=? AND site_id=?', (cid, sid))
    conn.commit()
    conn.close()
    return jsonify({'ok': True})

@app.route('/api/sites/<int:sid>/makine', methods=['GET'])
def get_makine(sid):
    date = request.args.get('date', datetime.now().strftime('%Y-%m-%d'))
    conn = get_db()
    cats    = conn.execute('SELECT * FROM makine_categories WHERE site_id=? ORDER BY sort_order, id', (sid,)).fetchall()
    subs    = conn.execute('SELECT id, name FROM subcontractors WHERE site_id=? ORDER BY id', (sid,)).fetchall()
    entries = conn.execute(
        '''SELECT e.*, c.name AS cat_name
           FROM makine_entries e
           JOIN makine_categories c ON c.id = e.category_id
           WHERE e.site_id=? AND e.date=?
           ORDER BY e.created_at ASC''', (sid, date)
    ).fetchall()
    # Asset-bazlı otomatik özet: çalışan makinelerin firma×kategori sayımı (yarım=0.5)
    asset_rows = conn.execute(
        '''SELECT a.entity_type, a.entity_id, a.category_id, d.day_part
           FROM makine_asset_days d
           JOIN makine_assets a ON a.id = d.asset_id
           WHERE d.site_id=? AND d.date=? AND d.status='worked'
             AND a.active=1 AND a.category_id IS NOT NULL''',
        (sid, date)
    ).fetchall()
    asset_entries = {}
    for r in asset_rows:
        key = f"{r['entity_type']}_{r['entity_id']}_{r['category_id']}"
        asset_entries[key] = asset_entries.get(key, 0) + (0.5 if r['day_part'] == 'half' else 1.0)
    # Eski summary (manuel girişler) — geriye dönük uyumluluk
    summary = {}
    for e in entries:
        cid = e['category_id']
        if cid not in summary:
            summary[cid] = {'cat_name': e['cat_name'], 'total_adet': 0, 'entries': []}
        summary[cid]['total_adet'] += e['adet']
        summary[cid]['entries'].append(dict(e))
    conn.close()
    return jsonify({
        'date':           date,
        'categories':     [dict(c) for c in cats],
        'subcontractors': [dict(s) for s in subs],
        'entries':        [dict(e) for e in entries],
        'summary':        list(summary.values()),
        'asset_entries':  asset_entries,
    })

@app.route('/api/sites/<int:sid>/makine/entries', methods=['POST'])
def add_makine_entry(sid):
    d = request.json or {}
    kategori = sayi(d.get('category_id'))
    if not kategori:
        return jsonify({'error': 'Makine kaydı için kategori seçmelisiniz'}), 400
    saat = d.get('saat')
    saat = ondalik(saat) if saat not in (None, '', 0, '0') else None
    conn = get_db()
    conn.execute(
        'INSERT INTO makine_entries (site_id, date, category_id, adet, saat, notes) VALUES (?,?,?,?,?,?)',
        (sid, d.get('date'), kategori, sayi(d.get('adet'), 1), saat, metin(d, 'notes'))
    )
    conn.commit()
    conn.close()
    return jsonify({'ok': True})

@app.route('/api/sites/<int:sid>/makine/entries/<int:eid>', methods=['DELETE'])
def delete_makine_entry(sid, eid):
    conn = get_db()
    conn.execute('DELETE FROM makine_entries WHERE id=? AND site_id=?', (eid, sid))
    conn.commit()
    conn.close()
    return jsonify({'ok': True})

# ─── MAKİNE VARLIKLARI (Asset bazlı puantaj) ───────────────────────────
MAKINE_WORKING_STATUSES = ('worked',)  # üst tablo otomatik dolduran statüler

@app.route('/api/sites/<int:sid>/makine/assets', methods=['GET'])
def get_makine_assets(sid):
    date = request.args.get('date', datetime.now().strftime('%Y-%m-%d'))
    conn = get_db()
    assets = conn.execute(
        '''SELECT a.*, c.name AS category_name FROM makine_assets a
           LEFT JOIN makine_categories c ON c.id = a.category_id
           WHERE a.site_id=? AND a.active=1
           ORDER BY a.entity_type, a.entity_id, a.name''',
        (sid,)
    ).fetchall()
    days = conn.execute(
        'SELECT asset_id, status, day_part, fuel_amount, notes FROM makine_asset_days WHERE site_id=? AND date=?',
        (sid, date)
    ).fetchall()
    subs = {s['id']: s['name'] for s in conn.execute(
        'SELECT id, name FROM subcontractors WHERE site_id=?', (sid,)).fetchall()}
    conn.close()
    day_map = {d['asset_id']: dict(d) for d in days}
    result = []
    for a in assets:
        d = dict(a)
        day = day_map.get(a['id'])
        d['day_status']    = day['status']      if day else ''
        d['day_part']      = day['day_part']    if day else 'full'
        d['fuel_amount']   = day['fuel_amount'] if day else 0
        d['day_notes']     = day['notes']       if day else ''
        d['entity_name']   = subs.get(a['entity_id']) if a['entity_type'] == 'sub' else 'Kendi Bünyemiz'
        # Sahaya geliş / sahadan çıkış tarihleri: puantajdaki gibi, o gün
        # sahada olmayan makine için durum girilmemeli.
        gidis = (d.get('departure_date') or '').strip()
        gelis = (d.get('arrival_date') or '').strip()
        d['exited']    = bool(gidis and gidis < date)
        d['not_yet']   = bool(gelis and gelis > date)
        result.append(d)
    return jsonify({'date': date, 'assets': result})

@app.route('/api/sites/<int:sid>/makine/assets', methods=['POST'])
def add_makine_asset(sid):
    d = request.json or {}
    makine_adi = metin(d, 'name')
    if not makine_adi:
        return jsonify({'error': 'Makinenin adı boş olamaz'}), 400
    conn = get_db()
    c = conn.cursor()
    c.execute(
        '''INSERT INTO makine_assets
           (site_id, entity_type, entity_id, category_id, name, model, plate,
            operator_name, fuel_unit, arrival_date, departure_date)
           VALUES (?,?,?,?,?,?,?,?,?,?,?)''',
        (sid,
         d.get('entity_type', 'own'),
         sayi(d.get('entity_id')),
         d.get('category_id') or None,
         makine_adi,
         metin(d, 'model'),
         metin(d, 'plate').upper(),
         metin(d, 'operator_name'),
         d.get('fuel_unit', 'L'),
         d.get('arrival_date', ''),
         d.get('departure_date', ''))
    )
    conn.commit()
    aid = c.lastrowid
    conn.close()
    return jsonify({'ok': True, 'id': aid})

@app.route('/api/sites/<int:sid>/makine/assets/<int:aid>', methods=['PUT'])
def update_makine_asset(sid, aid):
    d = request.json or {}
    conn = get_db()
    conn.execute(
        '''UPDATE makine_assets SET
             entity_type=?, entity_id=?, category_id=?, name=?, model=?,
             plate=?, operator_name=?, fuel_unit=?, arrival_date=?, departure_date=?
           WHERE id=? AND site_id=?''',
        (d.get('entity_type', 'own'),
         sayi(d.get('entity_id')),
         d.get('category_id') or None,
         metin(d, 'name'),
         metin(d, 'model'),
         metin(d, 'plate').upper(),
         metin(d, 'operator_name'),
         d.get('fuel_unit', 'L'),
         d.get('arrival_date', ''),
         d.get('departure_date', ''),
         aid, sid)
    )
    conn.commit()
    conn.close()
    return jsonify({'ok': True})

@app.route('/api/sites/<int:sid>/makine/assets/<int:aid>', methods=['DELETE'])
def delete_makine_asset(sid, aid):
    conn = get_db()
    conn.execute('UPDATE makine_assets SET active=0 WHERE id=? AND site_id=?', (aid, sid))
    conn.commit()
    conn.close()
    return jsonify({'ok': True})

@app.route('/api/sites/<int:sid>/makine/assets/day-status', methods=['POST'])
def save_makine_asset_day(sid):
    d = request.json or {}
    date = d.get('date')
    updates = d.get('updates', [])
    if not date:
        return jsonify({'error': 'date required'}), 400
    conn = get_db()
    for u in updates:
        aid    = int(u['asset_id'])
        status = u.get('status', '')
        part   = u.get('day_part', 'full')
        fuel   = float(u.get('fuel_amount', 0) or 0)
        dhrs   = float(u.get('downtime_hours', 0) or 0)
        dreason= u.get('downtime_reason', '')
        notes  = u.get('notes', '')
        if status:
            conn.execute(
                '''INSERT INTO makine_asset_days
                   (site_id, asset_id, date, status, day_part, fuel_amount,
                    downtime_hours, downtime_reason, notes)
                   VALUES (?,?,?,?,?,?,?,?,?)
                   ON CONFLICT(asset_id, date) DO UPDATE SET
                     status=excluded.status,
                     day_part=excluded.day_part,
                     fuel_amount=excluded.fuel_amount,
                     downtime_hours=excluded.downtime_hours,
                     downtime_reason=excluded.downtime_reason,
                     notes=excluded.notes''',
                (sid, aid, date, status, part, fuel, dhrs, dreason, notes)
            )
        else:
            conn.execute('DELETE FROM makine_asset_days WHERE asset_id=? AND date=?', (aid, date))
    conn.commit()
    conn.close()
    return jsonify({'ok': True})

@app.route('/api/sites/<int:sid>/makine/export', methods=['GET'])
def export_makine_xlsx(sid):
    """Tarih aralığı için makine çalışma dökümü (Excel)."""
    from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
    from openpyxl.utils import get_column_letter

    def tarih(deger, yedek):
        d = (deger or '').strip()
        return d if re.fullmatch(r'\d{4}-\d{2}-\d{2}', d) else yedek

    def gun_fmt(t):
        try:
            return datetime.strptime(t, '%Y-%m-%d').strftime('%d.%m.%Y')
        except ValueError:
            return t

    bugun = datetime.now()
    conn = get_db()
    sinir = conn.execute('SELECT MIN(date) a, MAX(date) b FROM makine_asset_days WHERE site_id=?',
                         (sid,)).fetchone()
    bas = tarih(request.args.get('from'), (sinir['a'] if sinir and sinir['a'] else
                                           bugun.replace(day=1).strftime('%Y-%m-%d')))
    bit = tarih(request.args.get('to'), (sinir['b'] if sinir and sinir['b'] else
                                         bugun.strftime('%Y-%m-%d')))
    if bas > bit:
        bas, bit = bit, bas
    saha = conn.execute('SELECT name FROM sites WHERE id=?', (sid,)).fetchone()
    # Listeden kaldırılmış makine, aralıkta çalışmışsa dökümde yer almalı;
    # hiç kaydı yoksa eski kayıtları şişirmesin.
    makineler = [dict(r) for r in conn.execute(
        """SELECT a.*, c.name AS category_name FROM makine_assets a
           LEFT JOIN makine_categories c ON c.id = a.category_id
           WHERE a.site_id=? AND (a.active=1 OR a.id IN (
                 SELECT asset_id FROM makine_asset_days
                 WHERE site_id=? AND date BETWEEN ? AND ?))
           ORDER BY a.entity_type, a.entity_id, a.name""", (sid, sid, bas, bit))]
    gunler = [dict(r) for r in conn.execute(
        'SELECT asset_id, date, status, day_part, fuel_amount, downtime_hours, notes '
        'FROM makine_asset_days WHERE site_id=? AND date BETWEEN ? AND ? ORDER BY date',
        (sid, bas, bit))]
    subs = {s['id']: s['name'] for s in conn.execute(
        'SELECT id, name FROM subcontractors WHERE site_id=?', (sid,))}
    conn.close()

    firma = {a['id']: (subs.get(a['entity_id'], '—') if a['entity_type'] == 'sub' else 'Kendi Bünyemiz')
             for a in makineler}
    ad = {a['id']: a['name'] for a in makineler}
    gun_listesi, g = [], datetime.strptime(bas, '%Y-%m-%d')
    bitis = datetime.strptime(bit, '%Y-%m-%d')
    while g <= bitis and len(gun_listesi) < 400:
        gun_listesi.append(g.strftime('%Y-%m-%d'))
        g += timedelta(days=1)

    durum_kisa = {'worked': 'Ç', 'idle': 'X', 'broken': 'A', 'maintenance': 'B', 'waiting': 'K'}
    durum_adi = {'worked': 'Çalıştı', 'idle': 'Çalışmadı', 'broken': 'Arızalı',
                 'maintenance': 'Bakım', 'waiting': 'Bekleme'}
    tablo = {}
    for d in gunler:
        tablo.setdefault(d['asset_id'], {})[d['date']] = d

    wb = openpyxl.Workbook()
    beyaz = Font(bold=True, color='FFFFFF')
    kalin = Font(bold=True)
    baslik_dolgu = PatternFill('solid', fgColor='1E3A5F')
    gri = PatternFill('solid', fgColor='F1F5F9')
    orta = Alignment(horizontal='center', vertical='center')
    ince = Side(style='thin', color='D0D7E2')
    kenar = Border(left=ince, right=ince, top=ince, bottom=ince)
    ad_saha = saha['name'] if saha else ''

    # ── Sayfa 1: gün gün çizelge ──
    ws = wb.active
    ws.title = 'Çizelge'
    ws.append([f'{ad_saha} · Makine çizelgesi', f'{gun_fmt(bas)} – {gun_fmt(bit)}'])
    ws['A1'].font = Font(bold=True, size=13)
    ws.append([])
    ws.append(['Makine', 'Plaka', 'Firma'] + [str(int(x[8:])) for x in gun_listesi]
              + ['Çalıştığı gün', 'Yakıt'])
    for h in ws[3]:
        h.font = beyaz
        h.fill = baslik_dolgu
        h.alignment = orta
        h.border = kenar
    for a in makineler:
        satir_gun = tablo.get(a['id'], {})
        calisan = sum(1 if (satir_gun.get(x) or {}).get('status') == 'worked'
                      and (satir_gun.get(x) or {}).get('day_part') != 'half'
                      else (0.5 if (satir_gun.get(x) or {}).get('status') == 'worked' else 0)
                      for x in gun_listesi)
        yakit = sum((satir_gun.get(x) or {}).get('fuel_amount') or 0 for x in gun_listesi)
        ws.append([a['name'], a['plate'] or '', firma.get(a['id'], '')]
                  + [durum_kisa.get((satir_gun.get(x) or {}).get('status'), '') for x in gun_listesi]
                  + [calisan, round(yakit, 2)])
        satir = ws[ws.max_row]
        satir[0].font = kalin
        for h in satir:
            h.border = kenar
        for h in satir[3:]:
            h.alignment = orta
        satir[-2].fill = gri
        satir[-2].font = kalin
    ws.column_dimensions['A'].width = 26
    ws.column_dimensions['B'].width = 12
    ws.column_dimensions['C'].width = 18
    for i in range(len(gun_listesi)):
        ws.column_dimensions[get_column_letter(4 + i)].width = 4
    ws.column_dimensions[get_column_letter(4 + len(gun_listesi))].width = 14
    ws.column_dimensions[get_column_letter(5 + len(gun_listesi))].width = 10
    ws.freeze_panes = 'D4'

    # ── Sayfa 2: günlük döküm ──
    ws2 = wb.create_sheet('Günlük döküm')
    ws2.append([f'{ad_saha} · Makine günlük döküm', f'{gun_fmt(bas)} – {gun_fmt(bit)}'])
    ws2['A1'].font = Font(bold=True, size=13)
    ws2.append([])
    ws2.append(['Tarih', 'Makine', 'Plaka', 'Firma', 'Kategori', 'Durum', 'Gün',
                'Yakıt', 'Birim', 'Arıza (saat)', 'Not'])
    for h in ws2[3]:
        h.font = beyaz
        h.fill = baslik_dolgu
        h.alignment = orta
        h.border = kenar
    kat = {a['id']: (a['category_name'] or '') for a in makineler}
    birim = {a['id']: (a['fuel_unit'] or 'L') for a in makineler}
    plaka = {a['id']: (a['plate'] or '') for a in makineler}
    for d in sorted(gunler, key=lambda x: (x['date'], ad.get(x['asset_id'], ''))):
        if not d['status']:
            continue
        ws2.append([gun_fmt(d['date']), ad.get(d['asset_id'], '?'), plaka.get(d['asset_id'], ''),
                    firma.get(d['asset_id'], ''), kat.get(d['asset_id'], ''),
                    durum_adi.get(d['status'], d['status']),
                    'Yarım' if d['day_part'] == 'half' else 'Tam',
                    d['fuel_amount'] or 0, birim.get(d['asset_id'], 'L'),
                    d['downtime_hours'] or 0, d['notes'] or ''])
    for i, sut in enumerate(ws2.iter_cols(min_row=3, max_row=ws2.max_row), start=1):
        ws2.column_dimensions[sut[0].column_letter].width = (12, 24, 12, 18, 16, 12, 8, 10, 8, 12, 28)[i - 1] \
            if i <= 11 else 12
        for h in sut[1:]:
            h.border = kenar
            if i >= 6:
                h.alignment = orta
    ws2.freeze_panes = 'A4'

    # ── Sayfa 3: makine özeti ──
    ws3 = wb.create_sheet('Özet')
    ws3.append([f'{ad_saha} · Makine özeti', f'{gun_fmt(bas)} – {gun_fmt(bit)}'])
    ws3['A1'].font = Font(bold=True, size=13)
    ws3.append([])
    ws3.append(['Makine', 'Plaka', 'Firma', 'Kategori', 'Çalıştığı gün', 'Çalışmadı',
                'Arızalı', 'Bakım', 'Bekleme', 'Toplam yakıt', 'Birim', 'Arıza (saat)',
                'Sahaya geliş', 'Sahadan çıkış'])
    for h in ws3[3]:
        h.font = beyaz
        h.fill = baslik_dolgu
        h.alignment = orta
        h.border = kenar
    for a in makineler:
        satir_gun = tablo.get(a['id'], {})
        say = {'worked': 0.0, 'idle': 0, 'broken': 0, 'maintenance': 0, 'waiting': 0}
        yakit = ariza = 0.0
        for d in satir_gun.values():
            if d['status'] == 'worked':
                say['worked'] += 0.5 if d['day_part'] == 'half' else 1
            elif d['status'] in say:
                say[d['status']] += 1
            yakit += d['fuel_amount'] or 0
            ariza += d['downtime_hours'] or 0
        ws3.append([a['name'], a['plate'] or '', firma.get(a['id'], ''), a['category_name'] or '',
                    say['worked'], say['idle'], say['broken'], say['maintenance'], say['waiting'],
                    round(yakit, 2), a['fuel_unit'] or 'L', round(ariza, 2),
                    gun_fmt(a['arrival_date']) if a['arrival_date'] else '',
                    gun_fmt(a['departure_date']) if a['departure_date'] else ''])
        for h in ws3[ws3.max_row]:
            h.border = kenar
        for h in ws3[ws3.max_row][4:]:
            h.alignment = orta
    son = ws3.max_row
    if makineler:
        ws3.append(['TOPLAM', '', '', ''] + [f'=SUM({get_column_letter(c)}4:{get_column_letter(c)}{son})'
                                             for c in range(5, 11)])
        for h in ws3[ws3.max_row]:
            h.font = kalin
            h.fill = gri
    for i, sut in enumerate(ws3.iter_cols(min_row=3, max_row=ws3.max_row), start=1):
        ws3.column_dimensions[sut[0].column_letter].width = (26, 12, 18, 16, 13, 11, 9, 9, 10, 13, 8, 12, 14, 14)[i - 1] \
            if i <= 14 else 12
    ws3.freeze_panes = 'A4'

    # ── Sayfa 4: açıklama ──
    ws4 = wb.create_sheet('Açıklama')
    ws4.append(['Kısaltma', 'Anlamı'])
    for h in ws4[1]:
        h.font = beyaz
        h.fill = baslik_dolgu
    for kod, adi in durum_adi.items():
        ws4.append([durum_kisa.get(kod, ''), adi])
    ws4.append([])
    ws4.append(['Yarım gün', 'Çizelgede "Ç" olarak görünür; "Çalıştığı gün" sütununda 0,5 sayılır'])
    ws4.append(['Boş hücre', 'O gün için kayıt girilmemiş'])
    ws4.column_dimensions['A'].width = 14
    ws4.column_dimensions['B'].width = 64

    cikti = io.BytesIO()
    wb.save(cikti)
    cikti.seek(0)
    dosya = f"makine_{(ad_saha or 'saha').replace(' ', '_')}_{bas}_{bit}.xlsx"
    return send_file(cikti, as_attachment=True, download_name=dosya,
                     mimetype='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet')


@app.route('/api/sites/<int:sid>/makine/monthly', methods=['GET'])
def get_makine_monthly(sid):
    """YYYY-MM ay için makine başına günlük statü matrisi + toplam saat ve yakıt."""
    month = request.args.get('month', datetime.now().strftime('%Y-%m'))
    try:
        year, mon = month.split('-')
        year, mon = int(year), int(mon)
    except Exception:
        return jsonify({'error': 'invalid month format (YYYY-MM)'}), 400
    import calendar
    days_in_month = calendar.monthrange(year, mon)[1]
    start = f'{year:04d}-{mon:02d}-01'
    end   = f'{year:04d}-{mon:02d}-{days_in_month:02d}'

    conn = get_db()
    assets = conn.execute(
        '''SELECT a.*, c.name AS category_name FROM makine_assets a
           LEFT JOIN makine_categories c ON c.id = a.category_id
           WHERE a.site_id=? AND a.active=1
           ORDER BY a.entity_type, a.entity_id, a.name''',
        (sid,)
    ).fetchall()
    days_rows = conn.execute(
        '''SELECT asset_id, date, status, day_part, fuel_amount
           FROM makine_asset_days WHERE site_id=? AND date BETWEEN ? AND ?''',
        (sid, start, end)
    ).fetchall()
    subs = {s['id']: s['name'] for s in conn.execute(
        'SELECT id, name FROM subcontractors WHERE site_id=?', (sid,)).fetchall()}
    conn.close()

    by_asset = {}
    for r in days_rows:
        by_asset.setdefault(r['asset_id'], {})[r['date']] = {
            'status': r['status'], 'day_part': r['day_part'], 'fuel': r['fuel_amount']
        }

    result = []
    for a in assets:
        ad = dict(a)
        statuses = by_asset.get(a['id'], {})
        cnt = {'worked': 0.0, 'idle': 0, 'maintenance': 0, 'waiting': 0, 'broken': 0}
        fuel_total = 0.0
        days_arr = []
        for day in range(1, days_in_month + 1):
            dstr = f'{year:04d}-{mon:02d}-{day:02d}'
            entry = statuses.get(dstr)
            if entry:
                # Çalıştı için yarım/tam günü kesirli say
                if entry['status'] == 'worked':
                    cnt['worked'] += 0.5 if entry.get('day_part') == 'half' else 1.0
                else:
                    cnt[entry['status']] = cnt.get(entry['status'], 0) + 1
                fuel_total += entry['fuel'] or 0
            days_arr.append({'date': dstr, **(entry or {'status': '', 'day_part': 'full', 'fuel': 0})})
        ad['days']        = days_arr
        ad['counts']      = cnt
        ad['fuel_total']  = fuel_total
        ad['entity_name'] = subs.get(a['entity_id']) if a['entity_type'] == 'sub' else 'Kendi Bünyemiz'
        result.append(ad)

    return jsonify({
        'month':         month,
        'days_in_month': days_in_month,
        'assets':        result,
    })

# ─── SAHA PARAMETRELERİ ────────────────────────────────────────────────

@app.route('/api/sites/<int:sid>/parameters', methods=['GET'])
def get_site_parameters(sid):
    conn = get_db()
    params = conn.execute('SELECT * FROM site_parameters WHERE site_id=?', (sid,)).fetchone()
    profiles = conn.execute(
        'SELECT * FROM site_profiles WHERE site_id=? ORDER BY sort_order, id',
        (sid,)
    ).fetchall()
    conn.close()
    return jsonify({
        'params':   dict(params) if params else None,
        'profiles': [dict(p) for p in profiles],
    })

@app.route('/api/sites/<int:sid>/parameters', methods=['PUT'])
def update_site_parameters(sid):
    d = request.json or {}
    def f(k):  # float or None
        v = d.get(k);
        if v is None or v == '': return None
        try: return float(v)
        except: return None
    def i(k):  # int (default 0)
        v = d.get(k)
        try: return int(v) if v not in (None, '') else 0
        except: return 0
    def s(k): return (d.get(k) or '').strip()

    conn = get_db()
    existing = conn.execute('SELECT id FROM site_parameters WHERE site_id=?', (sid,)).fetchone()
    cols_vals = {
        'panel_model':            s('panel_model'),
        'panel_length_mm':        f('panel_length_mm'),
        'panel_width_mm':         f('panel_width_mm'),
        'panel_thickness_mm':     f('panel_thickness_mm'),
        'panel_power_wp':         f('panel_power_wp'),
        'tilt_angle':             f('tilt_angle'),
        'panel_under_height_mm':  f('panel_under_height_mm'),
        'ground_below_mm':        f('ground_below_mm'),
        'front_rear_distance_mm': f('front_rear_distance_mm'),
        'sehpa_type':             s('sehpa_type'),
        'sehpa_count':            i('sehpa_count'),
        'foot_count_per_sehpa':   i('foot_count_per_sehpa'),
        'girder_y_row':           i('girder_y_row'),
        'purlin_x_row':           i('purlin_x_row'),
        'panels_per_sehpa':       i('panels_per_sehpa'),
        'panels_horizontal':      i('panels_horizontal'),
        'panels_vertical':        i('panels_vertical'),
        'total_panel_count':      i('total_panel_count'),
        'total_dc_power_kwp':     f('total_dc_power_kwp') or 0,
        'material_grade':         s('material_grade'),
        'design_type':            s('design_type'),
        'galvanize_rate':         f('galvanize_rate') or 0.05,
        'notes':                  s('notes'),
    }
    if existing:
        sets = ', '.join(f'{k}=?' for k in cols_vals)
        conn.execute(f'UPDATE site_parameters SET {sets} WHERE site_id=?',
                     (*cols_vals.values(), sid))
    else:
        cols = ['site_id'] + list(cols_vals.keys())
        placeholders = ','.join('?' * len(cols))
        conn.execute(f'INSERT INTO site_parameters ({",".join(cols)}) VALUES ({placeholders})',
                     (sid, *cols_vals.values()))
    conn.commit()
    conn.close()
    return jsonify({'ok': True})

@app.route('/api/sites/<int:sid>/parameters/profiles', methods=['POST'])
def add_site_profile(sid):
    d = request.json or {}
    name = (d.get('name') or '').strip()
    if not name:
        return jsonify({'error': 'name required'}), 400
    conn = get_db()
    c = conn.cursor()
    # Otomatik sort_order
    next_order = (c.execute('SELECT COALESCE(MAX(sort_order),0)+1 FROM site_profiles WHERE site_id=?', (sid,)).fetchone()[0]) or 1
    c.execute(
        '''INSERT INTO site_profiles
           (site_id, code, name, profile_type, height_mm, width_mm, inner_mm,
            thickness_mm, material, unfolded_mm, length_mm, kg_per_unit,
            count_per_sehpa, sort_order)
           VALUES (?,?,?,?,?,?,?,?,?,?,?,?,?,?)''',
        (sid,
         (d.get('code') or '').strip(),
         name,
         (d.get('profile_type') or '').strip(),
         float(d.get('height_mm') or 0),
         float(d.get('width_mm') or 0),
         float(d['inner_mm']) if d.get('inner_mm') not in (None, '') else None,
         float(d.get('thickness_mm') or 0),
         (d.get('material') or '').strip(),
         float(d.get('unfolded_mm') or 0),
         float(d.get('length_mm') or 0),
         float(d.get('kg_per_unit') or 0),
         int(d.get('count_per_sehpa') or 1),
         int(d.get('sort_order') or next_order))
    )
    conn.commit()
    pid = c.lastrowid
    conn.close()
    return jsonify({'ok': True, 'id': pid})

@app.route('/api/sites/<int:sid>/parameters/profiles/<int:pid>', methods=['PUT'])
def update_site_profile(sid, pid):
    d = request.json or {}
    conn = get_db()
    conn.execute(
        '''UPDATE site_profiles SET
             code=?, name=?, profile_type=?, height_mm=?, width_mm=?, inner_mm=?,
             thickness_mm=?, material=?, unfolded_mm=?, length_mm=?,
             kg_per_unit=?, count_per_sehpa=?, sort_order=?
           WHERE id=? AND site_id=?''',
        ((d.get('code') or '').strip(),
         (d.get('name') or '').strip(),
         (d.get('profile_type') or '').strip(),
         float(d.get('height_mm') or 0),
         float(d.get('width_mm') or 0),
         float(d['inner_mm']) if d.get('inner_mm') not in (None, '') else None,
         float(d.get('thickness_mm') or 0),
         (d.get('material') or '').strip(),
         float(d.get('unfolded_mm') or 0),
         float(d.get('length_mm') or 0),
         float(d.get('kg_per_unit') or 0),
         int(d.get('count_per_sehpa') or 1),
         int(d.get('sort_order') or 0),
         pid, sid)
    )
    conn.commit()
    conn.close()
    return jsonify({'ok': True})

@app.route('/api/sites/<int:sid>/parameters/profiles/<int:pid>', methods=['DELETE'])
def delete_site_profile(sid, pid):
    conn = get_db()
    conn.execute('DELETE FROM site_profiles WHERE id=? AND site_id=?', (pid, sid))
    conn.commit()
    conn.close()
    return jsonify({'ok': True})

# ─── KONU TAKİBİ (ISSUES) ──────────────────────────────────────────────

@app.route('/api/sites/<int:sid>/issues', methods=['GET'])
def list_issues(sid):
    conn = get_db()
    rows = conn.execute(
        '''SELECT i.*,
              (SELECT COUNT(*) FROM meeting_notes WHERE issue_id=i.id) AS note_count
           FROM issues i
           WHERE i.site_id=?
           ORDER BY
             CASE i.status WHEN 'open' THEN 1 WHEN 'in_progress' THEN 2 ELSE 3 END,
             CASE i.priority WHEN 'urgent' THEN 1 WHEN 'high' THEN 2 ELSE 3 END,
             i.id DESC''',
        (sid,)
    ).fetchall()
    past_assignees = [r['assignee'] for r in conn.execute(
        "SELECT DISTINCT assignee FROM issues WHERE site_id=? AND assignee != '' ORDER BY id DESC LIMIT 30",
        (sid,)).fetchall()]
    conn.close()
    return jsonify({
        'entries': [dict(r) for r in rows],
        'past_assignees': past_assignees,
    })

@app.route('/api/sites/<int:sid>/issues/<int:iid>', methods=['GET'])
def get_issue(sid, iid):
    conn = get_db()
    row = conn.execute('SELECT * FROM issues WHERE id=? AND site_id=?', (iid, sid)).fetchone()
    if not row:
        conn.close()
        return jsonify({'error': 'not found'}), 404
    notes = conn.execute(
        '''SELECT mn.*, m.date AS meeting_date, m.title AS meeting_title
           FROM meeting_notes mn
           JOIN meetings m ON m.id = mn.meeting_id
           WHERE mn.issue_id=? ORDER BY m.date DESC, mn.id DESC''',
        (iid,)
    ).fetchall()
    conn.close()
    d = dict(row)
    d['meeting_notes'] = [dict(n) for n in notes]
    return jsonify(d)

@app.route('/api/sites/<int:sid>/issues', methods=['POST'])
def add_issue(sid):
    d = request.json or {}
    title = (d.get('title') or '').strip()
    if not title:
        return jsonify({'error': 'title required'}), 400
    conn = get_db()
    cid = _client_id_al(d)
    var = _mevcut_client_kaydi(conn, 'issues', sid, cid)
    if var:                       # aynı kayıt daha önce ulaşmış
        conn.close()
        return jsonify({'ok': True, 'id': var, 'duplicate': True})
    c = conn.cursor()
    c.execute(
        '''INSERT INTO issues
           (site_id, priority, status, title, description, assignee,
            opened_date, target_date, closed_date, notes, client_id)
           VALUES (?,?,?,?,?,?,?,?,?,?,?)''',
        (sid,
         d.get('priority', 'normal'),
         d.get('status', 'open'),
         title,
         (d.get('description') or '').strip(),
         (d.get('assignee') or '').strip(),
         d.get('opened_date') or datetime.now().strftime('%Y-%m-%d'),
         d.get('target_date', ''),
         d.get('closed_date', ''),
         (d.get('notes') or '').strip(),
         cid)
    )
    iid = c.lastrowid
    conn.commit()
    conn.close()
    return jsonify({'ok': True, 'id': iid})

@app.route('/api/sites/<int:sid>/issues/<int:iid>', methods=['PUT'])
def update_issue(sid, iid):
    d = request.json or {}
    # Eğer status closed yapılıyorsa ve closed_date yoksa, bugünü ata
    closed_date = d.get('closed_date', '')
    if d.get('status') == 'closed' and not closed_date:
        closed_date = datetime.now().strftime('%Y-%m-%d')
    conn = get_db()
    conn.execute(
        '''UPDATE issues SET
             priority=?, status=?, title=?, description=?, assignee=?,
             opened_date=?, target_date=?, closed_date=?, notes=?
           WHERE id=? AND site_id=?''',
        (d.get('priority', 'normal'),
         d.get('status', 'open'),
         (d.get('title') or '').strip(),
         (d.get('description') or '').strip(),
         (d.get('assignee') or '').strip(),
         d.get('opened_date', ''),
         d.get('target_date', ''),
         closed_date,
         (d.get('notes') or '').strip(),
         iid, sid)
    )
    conn.commit()
    conn.close()
    return jsonify({'ok': True})

@app.route('/api/sites/<int:sid>/issues/<int:iid>', methods=['DELETE'])
def delete_issue(sid, iid):
    conn = get_db()
    conn.execute('DELETE FROM issues WHERE id=? AND site_id=?', (iid, sid))
    conn.commit()
    conn.close()
    return jsonify({'ok': True})

# ─── TOPLANTI NOTLARI (MEETINGS) ───────────────────────────────────────

@app.route('/api/sites/<int:sid>/meetings', methods=['GET'])
def list_meetings(sid):
    conn = get_db()
    rows = conn.execute(
        '''SELECT m.*,
              (SELECT COUNT(*) FROM meeting_notes WHERE meeting_id=m.id) AS note_count
           FROM meetings m
           WHERE m.site_id=?
           ORDER BY m.date DESC, m.id DESC''',
        (sid,)
    ).fetchall()
    conn.close()
    return jsonify({
        'entries': [dict(r) for r in rows],
    })

@app.route('/api/sites/<int:sid>/meetings/<int:mid>', methods=['GET'])
def get_meeting(sid, mid):
    conn = get_db()
    row = conn.execute('SELECT * FROM meetings WHERE id=? AND site_id=?', (mid, sid)).fetchone()
    if not row:
        conn.close()
        return jsonify({'error': 'not found'}), 404
    notes = conn.execute(
        '''SELECT mn.*, i.title AS issue_title, i.priority AS issue_priority, i.status AS issue_status
           FROM meeting_notes mn
           LEFT JOIN issues i ON i.id = mn.issue_id
           WHERE mn.meeting_id=? ORDER BY mn.id ASC''',
        (mid,)
    ).fetchall()
    issues = conn.execute(
        '''SELECT id, title, priority, status FROM issues
           WHERE site_id=? AND status != 'closed'
           ORDER BY id DESC''',
        (sid,)
    ).fetchall()
    conn.close()
    d = dict(row)
    d['notes'] = [dict(n) for n in notes]
    d['available_issues'] = [dict(i) for i in issues]
    return jsonify(d)

@app.route('/api/sites/<int:sid>/meetings', methods=['POST'])
def add_meeting(sid):
    d = request.json or {}
    date = d.get('date') or datetime.now().strftime('%Y-%m-%d')
    conn = get_db()
    c = conn.cursor()
    c.execute(
        '''INSERT INTO meetings (site_id, date, title, participants, location, summary)
           VALUES (?,?,?,?,?,?)''',
        (sid, date,
         (d.get('title') or '').strip(),
         (d.get('participants') or '').strip(),
         (d.get('location') or '').strip(),
         (d.get('summary') or '').strip())
    )
    mid = c.lastrowid
    # İlk açılışta opsiyonel olarak konu notları
    for n in d.get('notes', []):
        c.execute(
            'INSERT INTO meeting_notes (meeting_id, issue_id, note) VALUES (?,?,?)',
            (mid, n.get('issue_id') or None, (n.get('note') or '').strip())
        )
    conn.commit()
    conn.close()
    return jsonify({'ok': True, 'id': mid})

@app.route('/api/sites/<int:sid>/meetings/<int:mid>', methods=['PUT'])
def update_meeting(sid, mid):
    d = request.json or {}
    conn = get_db()
    conn.execute(
        '''UPDATE meetings SET date=?, title=?, participants=?, location=?, summary=?
           WHERE id=? AND site_id=?''',
        (d.get('date'),
         (d.get('title') or '').strip(),
         (d.get('participants') or '').strip(),
         (d.get('location') or '').strip(),
         (d.get('summary') or '').strip(),
         mid, sid)
    )
    conn.commit()
    conn.close()
    return jsonify({'ok': True})

@app.route('/api/sites/<int:sid>/meetings/<int:mid>', methods=['DELETE'])
def delete_meeting(sid, mid):
    conn = get_db()
    conn.execute('DELETE FROM meetings WHERE id=? AND site_id=?', (mid, sid))
    conn.commit()
    conn.close()
    return jsonify({'ok': True})

@app.route('/api/sites/<int:sid>/meetings/<int:mid>/notes', methods=['POST'])
def add_meeting_note(sid, mid):
    d = request.json or {}
    conn = get_db()
    # site doğrulama
    m = conn.execute('SELECT id FROM meetings WHERE id=? AND site_id=?', (mid, sid)).fetchone()
    if not m:
        conn.close()
        return jsonify({'error': 'meeting not found'}), 404
    c = conn.cursor()
    c.execute(
        'INSERT INTO meeting_notes (meeting_id, issue_id, note) VALUES (?,?,?)',
        (mid, d.get('issue_id') or None, (d.get('note') or '').strip())
    )
    nid = c.lastrowid
    conn.commit()
    conn.close()
    return jsonify({'ok': True, 'id': nid})

@app.route('/api/sites/<int:sid>/meetings/notes/<int:nid>', methods=['PUT'])
def update_meeting_note(sid, nid):
    d = request.json or {}
    conn = get_db()
    conn.execute(
        '''UPDATE meeting_notes SET issue_id=?, note=?
           WHERE id=? AND meeting_id IN (SELECT id FROM meetings WHERE site_id=?)''',
        (d.get('issue_id') or None, (d.get('note') or '').strip(), nid, sid)
    )
    conn.commit()
    conn.close()
    return jsonify({'ok': True})

@app.route('/api/sites/<int:sid>/meetings/notes/<int:nid>', methods=['DELETE'])
def delete_meeting_note(sid, nid):
    conn = get_db()
    conn.execute(
        '''DELETE FROM meeting_notes
           WHERE id=? AND meeting_id IN (SELECT id FROM meetings WHERE site_id=?)''',
        (nid, sid)
    )
    conn.commit()
    conn.close()
    return jsonify({'ok': True})

# ─── EKSTRA İŞLER ──────────────────────────────────────────────────────
EXTRA_WORK_TYPES = [
    ('profil_delme',     'Profil Delme'),
    ('profil_kesme',     'Profil Kesme'),
    ('galvaniz_sprey',   'Galvaniz Sprey/Boya'),
    ('sokulen_ayak',     'Sökülen Kolon'),
    ('delgi_geri_donus', 'Delgi Geri Dönüş'),
    ('tekrar_cakim',     'Tekrar Çakım'),
    ('tekrar_beton',     'Tekrar Beton'),
]

@app.route('/api/sites/<int:sid>/extra-works', methods=['GET'])
def get_extra_works(sid):
    month = request.args.get('month', datetime.now().strftime('%Y-%m'))
    try:
        year, mon = month.split('-')
        year, mon = int(year), int(mon)
    except Exception:
        return jsonify({'error': 'invalid month'}), 400
    import calendar
    days_in_month = calendar.monthrange(year, mon)[1]
    start = f'{year:04d}-{mon:02d}-01'
    end   = f'{year:04d}-{mon:02d}-{days_in_month:02d}'
    conn = get_db()
    rows = conn.execute(
        '''SELECT * FROM extra_works WHERE site_id=? AND date BETWEEN ? AND ?
           ORDER BY date DESC, id DESC''',
        (sid, start, end)
    ).fetchall()
    conn.close()
    entries = [dict(r) for r in rows]
    # Agregat
    by_type = {}      # type -> {apply, days}
    by_day = {}       # day -> total apply
    by_day_days = {}  # day -> total manpower
    for e in entries:
        wt = e['work_type']
        by_type.setdefault(wt, {'apply': 0, 'days': 0})
        by_type[wt]['apply'] += e['application_qty'] or 0
        by_type[wt]['days']  += e['manpower_days'] or 0
        d = e['date'][-2:]
        by_day[d]      = by_day.get(d, 0)      + (e['application_qty'] or 0)
        by_day_days[d] = by_day_days.get(d, 0) + (e['manpower_days'] or 0)
    return jsonify({
        'month':         month,
        'days_in_month': days_in_month,
        'entries':       entries,
        'types':         [{'key': k, 'label': l} for k, l in EXTRA_WORK_TYPES],
        'by_type':       by_type,
        'by_day':        by_day,
        'by_day_days':   by_day_days,
        'totals':        {
            'apply': sum(t['apply'] for t in by_type.values()),
            'days':  sum(t['days']  for t in by_type.values()),
            'count': len(entries),
        },
    })

@app.route('/api/sites/<int:sid>/extra-works', methods=['POST'])
def add_extra_work(sid):
    d = request.json or {}
    if not d.get('work_type'):
        return jsonify({'error': 'work_type required'}), 400
    conn = get_db()
    conn.execute(
        '''INSERT INTO extra_works (site_id, date, work_type, application_qty, manpower_days, notes)
           VALUES (?,?,?,?,?,?)''',
        (sid, d.get('date', datetime.now().strftime('%Y-%m-%d')),
         d['work_type'],
         float(d.get('application_qty') or 0),
         float(d.get('manpower_days') or 0),
         (d.get('notes') or '').strip())
    )
    conn.commit()
    conn.close()
    return jsonify({'ok': True})

@app.route('/api/sites/<int:sid>/extra-works/<int:eid>', methods=['PUT'])
def update_extra_work(sid, eid):
    d = request.json or {}
    conn = get_db()
    conn.execute(
        '''UPDATE extra_works SET
             date=?, work_type=?, application_qty=?, manpower_days=?, notes=?
           WHERE id=? AND site_id=?''',
        (d.get('date'), d.get('work_type'),
         float(d.get('application_qty') or 0),
         float(d.get('manpower_days') or 0),
         (d.get('notes') or '').strip(),
         eid, sid)
    )
    conn.commit()
    conn.close()
    return jsonify({'ok': True})

@app.route('/api/sites/<int:sid>/extra-works/<int:eid>', methods=['DELETE'])
def delete_extra_work(sid, eid):
    conn = get_db()
    conn.execute('DELETE FROM extra_works WHERE id=? AND site_id=?', (eid, sid))
    conn.commit()
    conn.close()
    return jsonify({'ok': True})

# ─── GÜNLÜK İMALAT (PRODUCTION LOG) ────────────────────────────────────

@app.route('/api/sites/<int:sid>/production', methods=['GET'])
def get_production_day(sid):
    """Belirli bir gün için tüm iş kalemleri + o güne yapılan üretim."""
    date = request.args.get('date', datetime.now().strftime('%Y-%m-%d'))
    conn = get_db()
    items = conn.execute(
        '''SELECT w.id, w.section_id, w.item_name, w.item_type, w.planned_qty, w.actual_qty,
                  COALESCE((SELECT SUM(quantity) FROM production_log
                            WHERE work_item_id=w.id AND date=?), 0) AS today_qty
           FROM work_items w
           WHERE w.site_id=?
           ORDER BY w.section_id, w.sort_order, w.id''',
        (date, sid)
    ).fetchall()
    logs = conn.execute(
        '''SELECT pl.*, w.item_name, w.item_type
           FROM production_log pl
           JOIN work_items w ON w.id = pl.work_item_id
           WHERE pl.site_id=? AND pl.date=?
           ORDER BY pl.created_at DESC''',
        (sid, date)
    ).fetchall()
    conn.close()
    return jsonify({
        'date':    date,
        'items':   [dict(i) for i in items],
        'entries': [dict(l) for l in logs],
    })

@app.route('/api/sites/<int:sid>/production/save', methods=['POST'])
def save_production_day(sid):
    """ESKİ UÇ — günün tamamını silip yeniden yazar.

    Aynı güne iki kişi kaydederse ikincisi birincisinin verisini siler.
    Arayüz artık /production/merge kullanıyor; bu uç yalnızca geriye dönük
    uyumluluk için duruyor, yeni çağrı eklenmemeli.
    """
    d = request.json or {}
    date = d.get('date')
    entries = d.get('entries', [])
    notes = d.get('notes', '')
    if not date:
        return jsonify({'error': 'date required'}), 400
    conn = get_db()
    # O gün için mevcut log'ları sil → tekrar oluştur
    conn.execute('DELETE FROM production_log WHERE site_id=? AND date=?', (sid, date))
    # actual_qty'yi de eski toplamdan düşür sonra yenisini ekle — basitçe recompute
    inserted = 0
    for e in entries:
        wid = int(e['work_item_id'])
        qty = float(e.get('quantity') or 0)
        if qty <= 0:
            continue
        conn.execute(
            'INSERT INTO production_log (site_id, work_item_id, date, quantity, notes) VALUES (?,?,?,?,?)',
            (sid, wid, date, qty, e.get('notes', notes))
        )
        inserted += 1
    # Sayısal kalemlerin actual_qty'sini log toplamından recompute et.
    # checkbox kalemleri HARİÇ — onlar saveWorkItemCheckbox ile yönetilir,
    # aksi halde bu recompute onları 0'a düşürür (toggle sıfırlanması bug'ı).
    conn.execute(
        '''UPDATE work_items SET actual_qty = COALESCE(
              (SELECT SUM(quantity) FROM production_log WHERE work_item_id = work_items.id), 0
           ) WHERE site_id=? AND item_type != 'checkbox' ''',
        (sid,)
    )
    conn.commit()
    conn.close()
    return jsonify({'ok': True, 'count': inserted})

@app.route('/api/sites/<int:sid>/production/merge', methods=['POST'])
def merge_production_day(sid):
    """Günlük imalatı kalem bazında birleştirir — günü topluca silmez.

    Payload:
      date    : 'YYYY-MM-DD'
      entries : [{work_item_id, quantity, notes?}]  → yazılır/güncellenir
      cleared : [work_item_id]                      → silinir

    Yalnızca payload'da açıkça geçen kalemlere dokunulur. Ekranında o kalem
    hiç dolu olmayan bir kullanıcının kaydı, başka birinin aynı güne girdiği
    kalemleri silmez. `cleared` listesini arayüz, kullanıcının fiilen
    boşalttığı (yüklendiğinde dolu olup şimdi boş olan) kutulardan üretir.
    """
    d       = request.json or {}
    date    = d.get('date')
    entries = d.get('entries', [])
    cleared = d.get('cleared', [])
    notes   = d.get('notes', '')
    if not date:
        return jsonify({'error': 'date required'}), 400

    u   = current_user()
    uid = u['id'] if u else None
    cid = (d.get('client_id') or '').strip()

    conn = get_db()
    yazilan = silinen = 0
    for e in entries:
        try:
            wid = int(e['work_item_id'])
            qty = float(e.get('quantity') or 0)
        except (KeyError, TypeError, ValueError):
            continue
        if qty <= 0:
            continue
        # Kalem+gün için tek satır tutuluyor: önce o kalemin o günkü satırını
        # temizle, sonra yaz. Kapsam tek kaleme sınırlı — başka kalemler durur.
        conn.execute('DELETE FROM production_log WHERE site_id=? AND work_item_id=? AND date=?',
                     (sid, wid, date))
        conn.execute(
            """INSERT INTO production_log (site_id, work_item_id, date, quantity, notes, user_id, client_id)
               VALUES (?,?,?,?,?,?,?)""",
            (sid, wid, date, qty, e.get('notes', notes), uid, cid))
        yazilan += 1

    for wid in cleared:
        try:
            wid = int(wid)
        except (TypeError, ValueError):
            continue
        c = conn.execute('DELETE FROM production_log WHERE site_id=? AND work_item_id=? AND date=?',
                         (sid, wid, date))
        silinen += c.rowcount or 0

    # actual_qty log toplamından yeniden hesaplanır (checkbox kalemleri hariç —
    # onlar saveWorkItemCheckbox ile yönetiliyor, buraya girerse sıfırlanırlar)
    conn.execute(
        """UPDATE work_items SET actual_qty = COALESCE(
              (SELECT SUM(quantity) FROM production_log WHERE work_item_id = work_items.id), 0
           ) WHERE site_id=? AND item_type != 'checkbox' """,
        (sid,))
    conn.commit()
    conn.close()
    return jsonify({'ok': True, 'saved': yazilan, 'removed': silinen})


@app.route('/api/sites/<int:sid>/production/monthly', methods=['GET'])
def get_production_monthly(sid):
    """Aylık üretim agregatı (grafikler için)."""
    month = request.args.get('month', datetime.now().strftime('%Y-%m'))
    try:
        year, mon = month.split('-')
        year, mon = int(year), int(mon)
    except Exception:
        return jsonify({'error': 'invalid month'}), 400
    import calendar
    days_in_month = calendar.monthrange(year, mon)[1]
    start = f'{year:04d}-{mon:02d}-01'
    end   = f'{year:04d}-{mon:02d}-{days_in_month:02d}'

    conn = get_db()
    rows = conn.execute(
        '''SELECT pl.date, pl.quantity, w.item_name, w.section_id
           FROM production_log pl
           JOIN work_items w ON w.id = pl.work_item_id
           WHERE pl.site_id=? AND pl.date BETWEEN ? AND ?''',
        (sid, start, end)
    ).fetchall()
    items = conn.execute(
        'SELECT id, section_id, item_name, planned_qty, actual_qty FROM work_items WHERE site_id=? ORDER BY section_id, sort_order, id',
        (sid,)
    ).fetchall()
    conn.close()

    # Aggregates
    by_day_section = {}  # day -> section -> qty
    by_item = {}         # item_name -> [day, qty]
    daily_total = {}
    for r in rows:
        day = r['date'][-2:]
        sec = r['section_id'] or 'diğer'
        by_day_section.setdefault(day, {})
        by_day_section[day][sec] = by_day_section[day].get(sec, 0) + (r['quantity'] or 0)
        by_item.setdefault(r['item_name'], 0)
        by_item[r['item_name']] += r['quantity'] or 0
        daily_total[day] = daily_total.get(day, 0) + (r['quantity'] or 0)

    return jsonify({
        'month':         month,
        'days_in_month': days_in_month,
        'by_day_section': by_day_section,
        'daily_total':    daily_total,
        'by_item':        by_item,
        'items':          [dict(i) for i in items],
    })

@app.route('/api/sites/<int:sid>/production/calendar', methods=['GET'])
def get_production_calendar(sid):
    """Kalem × gün üretim tablosu (günlük montaj takvimi).

    Veri seyrek döner: yalnız giriş yapılmış gün/kalem çiftleri. Gün sütunlarını
    istemci from–to aralığından üretir; 'gunler' ise üretim yapılmış günlerdir
    (boş günleri gizleme seçeneği bunu kullanır).
    """
    conn = get_db()
    sinir = conn.execute('SELECT MIN(date) a, MAX(date) b FROM production_log WHERE site_id=?',
                         (sid,)).fetchone()
    ilk, son = (sinir['a'], sinir['b']) if sinir else (None, None)

    def tarih(deger, yedek):
        d = (deger or '').strip()
        return d if re.fullmatch(r'\d{4}-\d{2}-\d{2}', d) else yedek

    bugun = datetime.now().strftime('%Y-%m-%d')
    bas = tarih(request.args.get('from'), ilk or bugun)
    bit = tarih(request.args.get('to'), son or bugun)
    if bas > bit:
        bas, bit = bit, bas

    kalemler = [dict(r) for r in conn.execute(
        'SELECT id, section_id, item_name, item_type, planned_qty, actual_qty, COALESCE(weight,0) weight '
        'FROM work_items WHERE site_id=? ORDER BY section_id, sort_order, id', (sid,))]
    satirlar = conn.execute(
        'SELECT work_item_id, date, SUM(quantity) q FROM production_log '
        'WHERE site_id=? AND date BETWEEN ? AND ? GROUP BY work_item_id, date',
        (sid, bas, bit)).fetchall()
    conn.close()

    veri, toplam, gunler = {}, {}, set()
    for r in satirlar:
        q = r['q'] or 0
        if not q:
            continue
        anahtar = str(r['work_item_id'])
        veri.setdefault(anahtar, {})[r['date']] = round(q, 3)
        toplam[anahtar] = round(toplam.get(anahtar, 0) + q, 3)
        gunler.add(r['date'])
    return jsonify({'from': bas, 'to': bit, 'ilk': ilk, 'son': son,
                    'items': kalemler, 'veri': veri, 'toplam': toplam,
                    'gunler': sorted(gunler)})


@app.route('/api/sites/<int:sid>/production/calendar/export', methods=['GET'])
def export_production_calendar(sid):
    """Günlük montaj takvimi — kalem × gün tablosu (Excel).

    Ekrandaki tablonun aynısı: satırlar iş kalemi, sütunlar gün. Kalemlerin
    birimleri farklı olduğu için GÜN TOPLAMI yazılmaz; yalnız kalem bazında
    satır toplamı verilir.
    """
    from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
    from openpyxl.utils import get_column_letter

    def tarih(deger, yedek):
        d = (deger or '').strip()
        return d if re.fullmatch(r'\d{4}-\d{2}-\d{2}', d) else yedek

    def gun_fmt(t):
        try:
            return datetime.strptime(t, '%Y-%m-%d').strftime('%d.%m.%Y')
        except ValueError:
            return t

    conn = get_db()
    sinir = conn.execute('SELECT MIN(date) a, MAX(date) b FROM production_log WHERE site_id=?',
                         (sid,)).fetchone()
    ilk, son = (sinir['a'], sinir['b']) if sinir else (None, None)
    bugun = datetime.now().strftime('%Y-%m-%d')
    bas = tarih(request.args.get('from'), ilk or bugun)
    bit = tarih(request.args.get('to'), son or bugun)
    if bas > bit:
        bas, bit = bit, bas
    bos_gizle = request.args.get('bos_gizle') == '1'
    tum_kalem = request.args.get('tum_kalem') == '1'

    saha = conn.execute('SELECT name FROM sites WHERE id=?', (sid,)).fetchone()
    kalemler = [dict(r) for r in conn.execute(
        "SELECT id, section_id, item_name, item_type, planned_qty, actual_qty "
        "FROM work_items WHERE site_id=? AND item_type != 'checkbox' "
        "ORDER BY section_id, sort_order, id", (sid,))]
    satirlar = conn.execute(
        'SELECT work_item_id, date, SUM(quantity) q FROM production_log '
        'WHERE site_id=? AND date BETWEEN ? AND ? GROUP BY work_item_id, date',
        (sid, bas, bit)).fetchall()
    conn.close()

    veri, toplam, dolu_gunler = {}, {}, set()
    for r in satirlar:
        q = r['q'] or 0
        if not q:
            continue
        veri.setdefault(r['work_item_id'], {})[r['date']] = round(q, 3)
        toplam[r['work_item_id']] = round(toplam.get(r['work_item_id'], 0) + q, 3)
        dolu_gunler.add(r['date'])

    if bos_gizle:
        gunler = sorted(dolu_gunler)
    else:
        gunler, g = [], datetime.strptime(bas, '%Y-%m-%d')
        bitis = datetime.strptime(bit, '%Y-%m-%d')
        while g <= bitis and len(gunler) < 1000:
            gunler.append(g.strftime('%Y-%m-%d'))
            g += timedelta(days=1)
    if not tum_kalem:
        kalemler = [k for k in kalemler if toplam.get(k['id'])]

    bolum = {s['id']: s['label'] for s in WORK_SECTIONS}
    aylar = ('Ocak', 'Şubat', 'Mart', 'Nisan', 'Mayıs', 'Haziran',
             'Temmuz', 'Ağustos', 'Eylül', 'Ekim', 'Kasım', 'Aralık')
    wb = openpyxl.Workbook()
    beyaz = Font(bold=True, color='FFFFFF')
    kalin = Font(bold=True)
    baslik_dolgu = PatternFill('solid', fgColor='1E3A5F')
    ay_dolgu = PatternFill('solid', fgColor='334E68')
    gri = PatternFill('solid', fgColor='F1F5F9')
    orta = Alignment(horizontal='center', vertical='center')
    ince = Side(style='thin', color='D0D7E2')
    kenar = Border(left=ince, right=ince, top=ince, bottom=ince)
    ad_saha = saha['name'] if saha else ''

    # ── Sayfa 1: takvim ──
    ws = wb.active
    ws.title = 'Takvim'
    ws.append([f'{ad_saha} · Günlük montaj takvimi', f'{gun_fmt(bas)} – {gun_fmt(bit)}'])
    ws['A1'].font = Font(bold=True, size=13)
    ws.append([])
    # Ay satırı
    ay_satiri = ['', '']
    for g in gunler:
        ay_satiri.append(f"{aylar[int(g[5:7]) - 1]} {g[:4]}")
    ws.append(ay_satiri + [''])
    # Gün satırı
    ws.append(['İş kalemi', 'Birim'] + [str(int(g[8:])) for g in gunler] + ['Toplam'])
    for h in ws[3]:
        h.font = Font(bold=True, color='FFFFFF', size=9)
        h.fill = ay_dolgu
        h.alignment = orta
    for h in ws[4]:
        h.font = beyaz
        h.fill = baslik_dolgu
        h.alignment = orta
        h.border = kenar
    # Aynı ayın başlıklarını birleştir
    i = 0
    while i < len(gunler):
        j = i
        while j + 1 < len(gunler) and gunler[j + 1][:7] == gunler[i][:7]:
            j += 1
        if j > i:
            ws.merge_cells(start_row=3, start_column=3 + i, end_row=3, end_column=3 + j)
        i = j + 1

    for k in kalemler:
        gun_veri = veri.get(k['id'], {})
        ws.append([k['item_name'], k['item_type'] or '']
                  + [gun_veri.get(g, '') for g in gunler]
                  + [toplam.get(k['id'], 0)])
        satir = ws[ws.max_row]
        satir[0].font = kalin
        for h in satir:
            h.border = kenar
        for h in satir[2:]:
            h.alignment = orta
        satir[-1].fill = gri
        satir[-1].font = kalin

    ws.column_dimensions['A'].width = 34
    ws.column_dimensions['B'].width = 9
    for i in range(len(gunler)):
        ws.column_dimensions[get_column_letter(3 + i)].width = 5
    ws.column_dimensions[get_column_letter(3 + len(gunler))].width = 11
    ws.freeze_panes = 'C5'

    # ── Sayfa 2: kalem özeti ──
    ws2 = wb.create_sheet('Kalem özeti')
    ws2.append([f'{ad_saha} · Kalem özeti', f'{gun_fmt(bas)} – {gun_fmt(bit)}'])
    ws2['A1'].font = Font(bold=True, size=13)
    ws2.append([])
    ws2.append(['Bölüm', 'İş kalemi', 'Birim', 'Bu aralıkta', 'Toplam yapılan',
                'Planlanan', 'Kalan', 'İlerleme %', 'Giriş yapılan gün'])
    for h in ws2[3]:
        h.font = beyaz
        h.fill = baslik_dolgu
        h.alignment = orta
        h.border = kenar
    for k in kalemler:
        plan = k['planned_qty'] or 0
        yapilan = k['actual_qty'] or 0
        ws2.append([bolum.get(k['section_id'], k['section_id']), k['item_name'],
                    k['item_type'] or '', toplam.get(k['id'], 0), yapilan, plan,
                    max(0, round(plan - yapilan, 2)),
                    round(min(100.0, yapilan / plan * 100), 1) if plan > 0 else '',
                    len(veri.get(k['id'], {}))])
    for i, sut in enumerate(ws2.iter_cols(min_row=3, max_row=ws2.max_row), start=1):
        ws2.column_dimensions[sut[0].column_letter].width = (16, 34, 9, 13, 15, 12, 11, 11, 16)[i - 1] \
            if i <= 9 else 13
        for h in sut[1:]:
            h.border = kenar
            if i >= 3:
                h.alignment = orta
    ws2.freeze_panes = 'A4'

    cikti = io.BytesIO()
    wb.save(cikti)
    cikti.seek(0)
    dosya = f"montaj_takvim_{(ad_saha or 'saha').replace(' ', '_')}_{bas}_{bit}.xlsx"
    return send_file(cikti, as_attachment=True, download_name=dosya,
                     mimetype='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet')


@app.route('/api/sites/<int:sid>/production/<int:lid>', methods=['DELETE'])
def delete_production_entry(sid, lid):
    conn = get_db()
    conn.execute('DELETE FROM production_log WHERE id=? AND site_id=?', (lid, sid))
    # actual_qty recompute (checkbox hariç)
    conn.execute(
        '''UPDATE work_items SET actual_qty = COALESCE(
              (SELECT SUM(quantity) FROM production_log WHERE work_item_id = work_items.id), 0
           ) WHERE site_id=? AND item_type != 'checkbox' ''',
        (sid,)
    )
    conn.commit()
    conn.close()
    return jsonify({'ok': True})

# ─── TUTANAK ───────────────────────────────────────────────────────────

@app.route('/api/sites/<int:sid>/tutanak', methods=['GET'])
def list_tutanak(sid):
    conn = get_db()
    rows = conn.execute(
        '''SELECT t.id, t.yazi_no, t.date, t.company, t.subject, t.decision,
                  t.notes, t.created_at,
                  (SELECT COUNT(*) FROM tutanak_attachments WHERE tutanak_id = t.id) AS attachment_count
           FROM tutanak_entries t
           WHERE t.site_id=?
           ORDER BY t.date DESC, t.id DESC''',
        (sid,)
    ).fetchall()
    past_companies = [r['company'] for r in conn.execute(
        "SELECT DISTINCT company FROM tutanak_entries WHERE site_id=? AND company != '' ORDER BY created_at DESC LIMIT 30",
        (sid,)).fetchall()]
    conn.close()
    return jsonify({
        'entries':        [dict(r) for r in rows],
        'past_companies': past_companies,
    })

@app.route('/api/sites/<int:sid>/tutanak/<int:tid>', methods=['GET'])
def get_tutanak(sid, tid):
    conn = get_db()
    row = conn.execute(
        'SELECT * FROM tutanak_entries WHERE id=? AND site_id=?',
        (tid, sid)
    ).fetchone()
    if not row:
        conn.close()
        return jsonify({'error': 'not found'}), 404
    atts = conn.execute(
        '''SELECT id, filename, mimetype, file_size, created_at
           FROM tutanak_attachments WHERE tutanak_id=?
           ORDER BY created_at ASC''',
        (tid,)
    ).fetchall()
    conn.close()
    d = dict(row)
    d['attachments'] = [dict(a) for a in atts]
    return jsonify(d)

@app.route('/api/sites/<int:sid>/tutanak', methods=['POST'])
def add_tutanak(sid):
    # multipart/form-data: text fields + 'attachments[]' files
    yazi_no  = (request.form.get('yazi_no') or '').strip()
    date     = (request.form.get('date') or datetime.now().strftime('%Y-%m-%d')).strip()
    company  = (request.form.get('company') or '').strip()
    subject  = (request.form.get('subject') or '').strip()
    decision = (request.form.get('decision') or '').strip()
    notes    = (request.form.get('notes') or '').strip()
    if not subject:
        return jsonify({'ok': False, 'error': 'Konu zorunlu'}), 400

    conn = get_db()
    c = conn.cursor()
    c.execute(
        '''INSERT INTO tutanak_entries
           (site_id, yazi_no, date, company, subject, decision, notes)
           VALUES (?,?,?,?,?,?,?)''',
        (sid, yazi_no, date, company, subject, decision, notes)
    )
    tid = c.lastrowid
    # Dosya ekleri
    files = request.files.getlist('attachments')
    for f in files:
        if not f or not f.filename:
            continue
        data = f.read()
        c.execute(
            '''INSERT INTO tutanak_attachments
               (tutanak_id, filename, mimetype, file_data, file_size)
               VALUES (?,?,?,?,?)''',
            (tid, f.filename, f.mimetype or 'application/octet-stream', data, len(data))
        )
    conn.commit()
    conn.close()
    return jsonify({'ok': True, 'id': tid})

@app.route('/api/sites/<int:sid>/tutanak/<int:tid>', methods=['PUT'])
def update_tutanak(sid, tid):
    # Sadece text alanlar (multipart). Dosyalar ayrı endpoint'ten eklenir.
    yazi_no  = (request.form.get('yazi_no') or '').strip()
    date     = (request.form.get('date') or '').strip()
    company  = (request.form.get('company') or '').strip()
    subject  = (request.form.get('subject') or '').strip()
    decision = (request.form.get('decision') or '').strip()
    notes    = (request.form.get('notes') or '').strip()
    if not subject:
        return jsonify({'ok': False, 'error': 'Konu zorunlu'}), 400
    conn = get_db()
    c = conn.cursor()
    c.execute(
        '''UPDATE tutanak_entries SET
             yazi_no=?, date=?, company=?, subject=?, decision=?, notes=?
           WHERE id=? AND site_id=?''',
        (yazi_no, date, company, subject, decision, notes, tid, sid)
    )
    # Yeni dosyalar varsa ekle
    files = request.files.getlist('attachments')
    for f in files:
        if not f or not f.filename:
            continue
        data = f.read()
        c.execute(
            '''INSERT INTO tutanak_attachments
               (tutanak_id, filename, mimetype, file_data, file_size)
               VALUES (?,?,?,?,?)''',
            (tid, f.filename, f.mimetype or 'application/octet-stream', data, len(data))
        )
    conn.commit()
    conn.close()
    return jsonify({'ok': True})

@app.route('/api/sites/<int:sid>/tutanak/<int:tid>', methods=['DELETE'])
def delete_tutanak(sid, tid):
    conn = get_db()
    conn.execute('DELETE FROM tutanak_entries WHERE id=? AND site_id=?', (tid, sid))
    conn.commit()
    conn.close()
    return jsonify({'ok': True})

@app.route('/api/sites/<int:sid>/tutanak/attachments/<int:aid>', methods=['GET'])
def download_tutanak_attachment(sid, aid):
    conn = get_db()
    row = conn.execute(
        '''SELECT a.filename, a.mimetype, a.file_data
           FROM tutanak_attachments a
           JOIN tutanak_entries t ON t.id = a.tutanak_id
           WHERE a.id=? AND t.site_id=?''',
        (aid, sid)
    ).fetchone()
    conn.close()
    if not row:
        return jsonify({'error': 'not found'}), 404
    return send_file(
        io.BytesIO(row['file_data']),
        mimetype=row['mimetype'] or 'application/octet-stream',
        as_attachment=True,
        download_name=row['filename']
    )

@app.route('/api/sites/<int:sid>/tutanak/attachments/<int:aid>', methods=['DELETE'])
def delete_tutanak_attachment(sid, aid):
    conn = get_db()
    conn.execute(
        '''DELETE FROM tutanak_attachments
           WHERE id=? AND tutanak_id IN (SELECT id FROM tutanak_entries WHERE site_id=?)''',
        (aid, sid)
    )
    conn.commit()
    conn.close()
    return jsonify({'ok': True})

# ─── DEPO ──────────────────────────────────────────────────────────────
# Stok = sevkiyatla gelen (sevkiyat kalemleri için, shipments'tan canlı) +
# depo hareketleri (giriş +, çıkış −, transfer ±). Sevkiyat depoya
# kopyalanmaz: sevkiyat düzeltilince ya da silinince depo kendiliğinden
# doğru kalır, geçmiş sevkiyatlar da ek işlem olmadan görünür.

FABRIKA_DEPO_ADI = 'Fabrika Depo'

_BIRIM_ES = {'metre': 'm', 'mt': 'm', 'mtr': 'm', 'adet': 'adet', 'ad': 'adet', 'pcs': 'adet'}


def _depo_birim(b):
    b = (b or '').strip().lower()
    return _BIRIM_ES.get(b, b)


def _depo_kod(k):
    return (k or '').strip().upper()


def _depo_sevkiyat_esitle(conn, sid):
    """Her sevkiyat (BOM) kalemine bağlı bir depo kalemi olmasını sağlar.

    Depo kalemi yalnız çıkış/transfer hareketlerini bağlamak için var.
    BOM Excel'i yeniden yüklenince kalemlerin id'si değişir: eski bağlar
    parça kodu (yoksa ad + birim) ile yenilerine taşınır; eşleşmeyen ve
    hareketi olan kalem silinmez, 'Saha' kalemi olarak kalır.
    """
    bom = conn.execute('SELECT id, part_code, material_name, unit FROM bom_items WHERE site_id=?',
                       (sid,)).fetchall()
    bagli = conn.execute('SELECT id, bom_item_id, part_code, name, unit FROM depo_items '
                         'WHERE site_id=? AND bom_item_id IS NOT NULL', (sid,)).fetchall()
    bom_ids = {b['id'] for b in bom}
    bagli_bom = {d['bom_item_id'] for d in bagli if d['bom_item_id'] in bom_ids}
    eksik = [b for b in bom if b['id'] not in bagli_bom]
    yetim = [d for d in bagli if d['bom_item_id'] not in bom_ids]
    if not eksik and not yetim:
        return False
    eksik_kod, eksik_ad = {}, {}
    for b in eksik:
        if _depo_kod(b['part_code']):
            eksik_kod.setdefault(_depo_kod(b['part_code']), b)
        eksik_ad.setdefault((norm_tr(b['material_name']), _depo_birim(b['unit'])), b)
    kullanilan = set()
    for d in yetim:
        hedef = eksik_kod.get(_depo_kod(d['part_code'])) if _depo_kod(d['part_code']) else None
        if hedef is None or hedef['id'] in kullanilan:
            hedef = eksik_ad.get((norm_tr(d['name']), _depo_birim(d['unit'])))
        if hedef is not None and hedef['id'] not in kullanilan:
            kullanilan.add(hedef['id'])
            conn.execute('UPDATE depo_items SET bom_item_id=? WHERE id=?', (hedef['id'], d['id']))
        elif conn.execute('SELECT 1 FROM depo_transactions WHERE item_id=? LIMIT 1', (d['id'],)).fetchone():
            conn.execute("UPDATE depo_items SET bom_item_id=NULL, item_type='site' WHERE id=?", (d['id'],))
        else:
            conn.execute('DELETE FROM depo_items WHERE id=?', (d['id'],))
    for b in eksik:
        if b['id'] in kullanilan:
            continue
        conn.execute('INSERT INTO depo_items (site_id, name, unit, item_type, bom_item_id, part_code) '
                     'VALUES (?,?,?,?,?,?)',
                     (sid, b['material_name'], b['unit'] or 'adet', 'sevkiyat', b['id'], b['part_code'] or ''))
    conn.commit()
    return True


def _depo_kalemleri(conn, sid, tarih=None):
    """Depo kalemleri ve stokları. tarih verilirse o günün sonundaki stok."""
    kosul, ek = ('', ()) if not tarih else (' AND date<=?', (tarih,))
    items = conn.execute('''
        SELECT d.id, d.site_id, d.name, d.unit, d.item_type, d.min_stock, d.created_at,
               d.bom_item_id, d.part_code,
               b.id AS b_id, b.material_name AS b_ad, b.unit AS b_birim, b.part_code AS b_kod,
               b.category AS b_kategori, b.planned_qty AS b_plan
        FROM depo_items d
        LEFT JOIN bom_items b ON b.id = d.bom_item_id AND b.site_id = d.site_id
        WHERE d.site_id=?
        ORDER BY CASE d.item_type WHEN 'sevkiyat' THEN 0 WHEN 'site' THEN 1 ELSE 2 END,
                 COALESCE(d.bom_item_id, 0), d.created_at, d.id''', (sid,)).fetchall()
    hareket = {r['item_id']: r for r in conn.execute(f'''
        SELECT item_id, SUM(quantity) AS toplam,
               SUM(CASE WHEN quantity > 0 AND COALESCE(karsi_tur,'')='' THEN quantity ELSE 0 END) AS giris,
               SUM(CASE WHEN quantity < 0 AND COALESCE(karsi_tur,'')='' THEN -quantity ELSE 0 END) AS cikis,
               SUM(CASE WHEN quantity > 0 AND karsi_tur='saha' THEN quantity ELSE 0 END) AS tr_giris,
               SUM(CASE WHEN quantity < 0 AND karsi_tur='saha' THEN -quantity ELSE 0 END) AS tr_cikis,
               SUM(CASE WHEN quantity < 0 AND karsi_tur='fabrika' THEN -quantity ELSE 0 END) AS fabrika
        FROM depo_transactions WHERE site_id=?{kosul} GROUP BY item_id''', (sid, *ek))}
    sevk = {r['bom_item_id']: r['s'] or 0 for r in conn.execute(
        f'SELECT bom_item_id, SUM(quantity) s FROM shipments WHERE site_id=?{kosul} GROUP BY bom_item_id',
        (sid, *ek))}
    sonuc = []
    for it in items:
        h = hareket.get(it['id'])
        bagli = it['b_id'] is not None
        gelen = sevk.get(it['b_id'], 0) if bagli else 0
        d = {'id': it['id'], 'site_id': it['site_id'], 'min_stock': it['min_stock'] or 0,
             'created_at': it['created_at'], 'bom_item_id': it['b_id'],
             'kaynak': 'sevkiyat' if bagli else 'manuel',
             'item_type': 'sevkiyat' if bagli else ('site' if it['item_type'] == 'sevkiyat' else it['item_type']),
             'name': it['b_ad'] if bagli else it['name'],
             'unit': (it['b_birim'] if bagli else it['unit']) or 'adet',
             'part_code': (it['b_kod'] if bagli else it['part_code']) or '',
             'category': (it['b_kategori'] or '') if bagli else '',
             'planlanan': (it['b_plan'] or 0) if bagli else 0,
             'sevk': round(gelen, 3),
             'giris': round((h['giris'] or 0) if h else 0, 3),
             'cikis': round((h['cikis'] or 0) if h else 0, 3),
             'transfer_giris': round((h['tr_giris'] or 0) if h else 0, 3),
             'transfer_cikis': round((h['tr_cikis'] or 0) if h else 0, 3),
             'fabrika_iade': round((h['fabrika'] or 0) if h else 0, 3)}
        d['stock'] = round(gelen + ((h['toplam'] or 0) if h else 0), 3)
        sonuc.append(d)
    return sonuc


@app.route('/api/sites/<int:sid>/depo', methods=['GET'])
def get_depo(sid):
    conn = get_db()
    try:
        _depo_sevkiyat_esitle(conn, sid)
    except sqlite3.OperationalError:
        conn.rollback()          # kilitliyse eşitleme sonraki açılışa kalsın, okuma sürsün
    sonuc = _depo_kalemleri(conn, sid)
    conn.close()
    return jsonify(sonuc)

@app.route('/api/sites/<int:sid>/depo/items', methods=['POST'])
def add_depo_item(sid):
    d    = request.json or {}
    conn = get_db()
    conn.execute(
        'INSERT INTO depo_items (site_id, name, unit, item_type, min_stock) VALUES (?,?,?,?,?)',
        (sid, d['name'], d.get('unit', 'adet'), d.get('item_type', 'general'), float(d.get('min_stock', 0)))
    )
    conn.commit()
    conn.close()
    return jsonify({'ok': True})

@app.route('/api/sites/<int:sid>/depo/items/<int:iid>', methods=['DELETE'])
def delete_depo_item(sid, iid):
    conn = get_db()
    bagli = conn.execute(
        'SELECT 1 FROM depo_items d JOIN bom_items b ON b.id=d.bom_item_id AND b.site_id=d.site_id '
        'WHERE d.id=? AND d.site_id=?', (iid, sid)).fetchone()
    if bagli:
        conn.close()
        return jsonify({'error': 'Sevkiyat kalemi depodan silinemez; BOM listesinden yönetilir'}), 400
    conn.execute('DELETE FROM depo_items WHERE id=? AND site_id=?', (iid, sid))
    conn.commit()
    conn.close()
    return jsonify({'ok': True})


def _depo_transfer_kalemi(conn, kalem, hedef_sid):
    """Transferin karşı sahadaki depo kalemi: önce parça kodu, sonra ad + birim;
    yoksa oluşturulur. kalem: _depo_kalemleri satırı (kaynak sahada)."""
    try:
        _depo_sevkiyat_esitle(conn, hedef_sid)
    except sqlite3.OperationalError:
        conn.rollback()
    adaylar = _depo_kalemleri(conn, hedef_sid)
    kod = _depo_kod(kalem['part_code'])
    if kod:
        for a in adaylar:
            if _depo_kod(a['part_code']) == kod:
                return a['id']
    ad, birim = norm_tr(kalem['name']), _depo_birim(kalem['unit'])
    for a in adaylar:
        if norm_tr(a['name']) == ad and _depo_birim(a['unit']) == birim:
            return a['id']
    tur = 'general' if kalem['item_type'] == 'general' else 'site'
    return conn.execute('INSERT INTO depo_items (site_id, name, unit, item_type, part_code) VALUES (?,?,?,?,?)',
                        (hedef_sid, kalem['name'], kalem['unit'] or 'adet', tur, kalem['part_code'] or '')).lastrowid


@app.route('/api/sites/<int:sid>/depo/items/<int:iid>/transaction', methods=['POST'])
def add_depo_transaction(sid, iid):
    try:
        qty = float(request.form.get('quantity', 0))
    except ValueError:
        qty = 0
    direction  = request.form.get('direction', 'in')
    notes      = request.form.get('notes', '').strip()[:500]
    date       = request.form.get('date') or datetime.now().strftime('%Y-%m-%d')
    receipt_no = request.form.get('receipt_no', '').strip()[:60]
    # Hedef: bir saha id'si ya da 'fabrika' (Fabrika Depo'ya iade)
    hedef_ham = (request.form.get('hedef_site_id') or '').strip()
    fabrika = direction == 'out' and hedef_ham == 'fabrika'
    try:
        hedef_sid = int(hedef_ham) if hedef_ham and not fabrika else None
    except ValueError:
        hedef_sid = None
    transfer = direction == 'out' and hedef_sid is not None

    if not qty or qty <= 0:
        return jsonify({'ok': False, 'error': 'Miktar sıfırdan büyük olmalı'}), 400
    # Fiş/fatura yalnız dışarıdan alınan girişte zorunlu; çıkışta ve
    # transferde belge numarası isteğe bağlı
    if direction == 'in' and not receipt_no:
        return jsonify({'ok': False, 'error': 'Fiş/Fatura No zorunludur'}), 400
    if transfer and hedef_sid == sid:
        return jsonify({'ok': False, 'error': 'Aynı sahaya transfer yapılamaz'}), 400

    qty = -abs(qty) if direction == 'out' else abs(qty)

    photo_data = None
    photo_mime = ''
    file = request.files.get('receipt_photo')
    if file and file.filename:
        photo_data = file.read()
        photo_mime = file.mimetype or 'application/octet-stream'

    u = current_user()
    kullanici = ((u['full_name'] or u['username']) if u else '')[:60]
    conn = get_db()
    cid = _client_id_al(request.form)
    var = _mevcut_client_kaydi(conn, 'depo_transactions', sid, cid)
    if var:                   # bu hareket daha önce işlenmiş — stok bozulmasın
        conn.close()
        return jsonify({'ok': True, 'id': var, 'duplicate': True})
    kalem = next((k for k in _depo_kalemleri(conn, sid) if k['id'] == iid), None)
    if not kalem:
        conn.close()
        return jsonify({'ok': False, 'error': 'Malzeme bulunamadı'}), 404
    try:
        if transfer:
            hedef = conn.execute(
                "SELECT s.id, s.name FROM sites s JOIN site_modules m ON m.site_id=s.id "
                "AND m.module_name='depo' AND m.enabled=1 WHERE s.id=?", (hedef_sid,)).fetchone()
            if not hedef:
                conn.close()
                return jsonify({'ok': False, 'error': 'Hedef sahada Depo modülü açık değil'}), 400
            hedef_kalem = _depo_transfer_kalemi(conn, kalem, hedef_sid)
            tid = secrets.token_hex(12)
            yeni_id = conn.execute(
                '''INSERT INTO depo_transactions
                   (site_id, item_id, quantity, notes, date, receipt_no, receipt_photo, receipt_mime,
                    client_id, karsi_site_id, karsi_tur, transfer_id, kullanici)
                   VALUES (?,?,?,?,?,?,?,?,?,?,'saha',?,?)''',
                (sid, iid, qty, notes, date, receipt_no, photo_data, photo_mime, cid, hedef_sid, tid, kullanici)
            ).lastrowid
            # Karşı tarafın satırı: fotoğraf tekrar saklanmaz, eşinden okunur
            conn.execute(
                '''INSERT INTO depo_transactions
                   (site_id, item_id, quantity, notes, date, receipt_no, receipt_mime,
                    karsi_site_id, karsi_tur, transfer_id, kullanici)
                   VALUES (?,?,?,?,?,?,?,?,'saha',?,?)''',
                (hedef_sid, hedef_kalem, -qty, notes, date, receipt_no, '', sid, tid, kullanici))
        elif fabrika:
            # Fabrika bir saha değil: karşı satır yok, iade tek satırla izlenir
            yeni_id = conn.execute(
                '''INSERT INTO depo_transactions
                   (site_id, item_id, quantity, notes, date, receipt_no, receipt_photo, receipt_mime,
                    client_id, karsi_tur, kullanici)
                   VALUES (?,?,?,?,?,?,?,?,?,'fabrika',?)''',
                (sid, iid, qty, notes, date, receipt_no, photo_data, photo_mime, cid, kullanici)
            ).lastrowid
        else:
            yeni_id = conn.execute(
                '''INSERT INTO depo_transactions
                   (site_id, item_id, quantity, notes, date, receipt_no, receipt_photo, receipt_mime, client_id, kullanici)
                   VALUES (?,?,?,?,?,?,?,?,?,?)''',
                (sid, iid, qty, notes, date, receipt_no, photo_data, photo_mime, cid, kullanici)
            ).lastrowid
        conn.commit()
    except sqlite3.IntegrityError:
        # Aynı client_id ile eş zamanlı iki istek: ilki kazandı
        conn.rollback()
        var = _mevcut_client_kaydi(conn, 'depo_transactions', sid, cid)
        conn.close()
        return jsonify({'ok': True, 'id': var, 'duplicate': True})
    conn.close()
    return jsonify({'ok': True, 'id': yeni_id})


def _sevkiyat_notu_coz(d):
    """Eski kayıtlar 'İrsaliye: X | not' biçimini notes'ta tutuyordu."""
    if not d.get('waybill_no') and d.get('notes'):
        m = re.match(r'İrsaliye:\s*([^|]+?)(?:\s*\|\s*(.*))?$', d['notes'])
        if m:
            d['waybill_no'] = m.group(1).strip()
            d['notes'] = (m.group(2) or '').strip()
    return d


@app.route('/api/sites/<int:sid>/depo/items/<int:iid>/history', methods=['GET'])
def get_depo_history(sid, iid):
    conn = get_db()
    rows = conn.execute(
        '''SELECT t.id, t.site_id, t.item_id, t.quantity, t.notes, t.date, t.receipt_no,
                  CASE WHEN t.receipt_photo IS NOT NULL THEN 1
                       WHEN COALESCE(t.transfer_id, '') != '' AND EXISTS (
                            SELECT 1 FROM depo_transactions p WHERE p.transfer_id = t.transfer_id
                            AND p.id != t.id AND p.receipt_photo IS NOT NULL) THEN 1
                       ELSE 0 END AS has_photo,
                  t.receipt_mime, t.created_at, t.karsi_site_id, t.karsi_tur, t.transfer_id, t.kullanici,
                  CASE WHEN t.karsi_tur='fabrika' THEN ? ELSE s.name END AS karsi_site
           FROM depo_transactions t LEFT JOIN sites s ON s.id = t.karsi_site_id
           WHERE t.item_id=? AND t.site_id=?''',
        (FABRIKA_DEPO_ADI, iid, sid)
    ).fetchall()
    tur = {'saha': 'transfer', 'fabrika': 'fabrika'}
    sonuc = [dict(r, tur=tur.get(r['karsi_tur'] or '', 'hareket')) for r in rows]
    bom = conn.execute('SELECT b.id FROM depo_items d JOIN bom_items b ON b.id=d.bom_item_id AND b.site_id=d.site_id '
                       'WHERE d.id=? AND d.site_id=?', (iid, sid)).fetchone()
    if bom:
        for s in conn.execute('SELECT id, date, quantity, waybill_no, plate, notes FROM shipments '
                              'WHERE bom_item_id=? AND site_id=?', (bom['id'], sid)):
            d = _sevkiyat_notu_coz(dict(s))
            sonuc.append({'id': d['id'], 'tur': 'sevkiyat', 'quantity': d['quantity'] or 0, 'date': d['date'],
                          'receipt_no': d.get('waybill_no') or '', 'plate': d.get('plate') or '',
                          'notes': d.get('notes') or '', 'has_photo': 0, 'created_at': ''})
    conn.close()
    sonuc.sort(key=lambda r: (r['date'] or '', r.get('created_at') or '', r['id']), reverse=True)
    return jsonify(sonuc)


@app.route('/api/sites/<int:sid>/depo/transactions/<int:tid>', methods=['DELETE'])
def delete_depo_transaction(sid, tid):
    """Yanlış girilen hareketi siler. Transferse iki sahadaki satır birlikte gider."""
    conn = get_db()
    r = conn.execute('SELECT id, transfer_id FROM depo_transactions WHERE id=? AND site_id=?',
                     (tid, sid)).fetchone()
    if not r:
        conn.close()
        return jsonify({'error': 'Hareket bulunamadı'}), 404
    if r['transfer_id']:
        n = conn.execute('DELETE FROM depo_transactions WHERE transfer_id=?', (r['transfer_id'],)).rowcount
    else:
        n = conn.execute('DELETE FROM depo_transactions WHERE id=? AND site_id=?', (tid, sid)).rowcount
    conn.commit()
    conn.close()
    return jsonify({'ok': True, 'silinen': n})


@app.route('/api/sites/<int:sid>/depo/transfer-hedefleri', methods=['GET'])
def get_depo_transfer_hedefleri(sid):
    """Transfer yapılabilecek sahalar: Depo modülü açık diğer sahalar.
    Kullanıcının o sahaya erişimi olmasa da adı listelenir; gönderen taraf
    karşı sahanın deposuna yalnız bir giriş satırı yazar."""
    conn = get_db()
    rows = conn.execute(
        "SELECT s.id, s.name FROM sites s JOIN site_modules m ON m.site_id=s.id "
        "AND m.module_name='depo' AND m.enabled=1 WHERE s.id != ? ORDER BY s.name", (sid,)).fetchall()
    conn.close()
    return jsonify([dict(r) for r in rows])


@app.route('/api/sites/<int:sid>/depo/transferler', methods=['GET'])
def get_depo_transferler(sid):
    conn = get_db()
    rows = conn.execute(
        '''SELECT t.id, t.item_id, t.date, t.quantity, t.notes, t.receipt_no, t.kullanici, t.created_at,
                  t.karsi_site_id, t.karsi_tur,
                  CASE WHEN t.karsi_tur='fabrika' THEN ? ELSE s.name END AS karsi_site,
                  COALESCE(b.material_name, d.name) AS ad, COALESCE(b.unit, d.unit) AS birim,
                  COALESCE(b.part_code, d.part_code, '') AS kod
           FROM depo_transactions t
           JOIN depo_items d ON d.id = t.item_id
           LEFT JOIN bom_items b ON b.id = d.bom_item_id AND b.site_id = d.site_id
           LEFT JOIN sites s ON s.id = t.karsi_site_id
           WHERE t.site_id=? AND t.karsi_tur IN ('saha', 'fabrika')
           ORDER BY t.date DESC, t.id DESC''', (FABRIKA_DEPO_ADI, sid)).fetchall()
    conn.close()
    return jsonify([dict(r) for r in rows])

@app.route('/api/transferler', methods=['GET'])
def get_tum_transferler():
    """Bütün sahaların transferleri ve fabrika iadeleri — tek ekran için.

    Çift sayımı önlemek adına yalnız ÇIKIŞ satırları listelenir: sahalar
    arası transfer iki satır (çıkış + giriş) yazıyor, fabrika iadesi tek.
    """
    u = current_user()
    if not u:
        return jsonify({'error': 'auth_required'}), 401
    if not (u['is_admin'] or user_can(u, 'depo', 'view')):
        return jsonify({'error': 'Bu ekran için yetkiniz yok'}), 403

    def tarih(deger, yedek):
        d = (deger or '').strip()
        return d if re.fullmatch(r'\d{4}-\d{2}-\d{2}', d) else yedek

    bugun = datetime.now()
    bas = tarih(request.args.get('from'), (bugun - timedelta(days=90)).strftime('%Y-%m-%d'))
    bit = tarih(request.args.get('to'), bugun.strftime('%Y-%m-%d'))
    if bas > bit:
        bas, bit = bit, bas
    tur = request.args.get('tur', '')          # '', 'saha', 'fabrika'

    kosul = ["t.date BETWEEN ? AND ?", "t.quantity < 0",
             "COALESCE(t.karsi_tur,'') IN ('saha','fabrika')"]
    param = [bas, bit]
    if tur in ('saha', 'fabrika'):
        kosul.append('t.karsi_tur = ?')
        param.append(tur)
    saha_sec = sayi(request.args.get('site_id'))
    if saha_sec:
        kosul.append('t.site_id = ?')
        param.append(saha_sec)

    conn = get_db()
    rows = [dict(r) for r in conn.execute(
        f"""SELECT t.id, t.site_id, t.date, t.quantity, t.notes, t.receipt_no,
                   t.kullanici, t.karsi_site_id, t.karsi_tur, t.transfer_id,
                   s.name AS kaynak_saha,
                   CASE WHEN t.karsi_tur='fabrika' THEN ? ELSE h.name END AS hedef,
                   COALESCE(b.material_name, d.name) AS malzeme,
                   COALESCE(b.unit, d.unit, 'adet') AS birim,
                   COALESCE(b.part_code, d.part_code, '') AS kod
            FROM depo_transactions t
            JOIN depo_items d ON d.id = t.item_id
            LEFT JOIN bom_items b ON b.id = d.bom_item_id AND b.site_id = d.site_id
            LEFT JOIN sites s ON s.id = t.site_id
            LEFT JOIN sites h ON h.id = t.karsi_site_id
            WHERE {' AND '.join(kosul)}
            ORDER BY t.date DESC, t.id DESC""", (FABRIKA_DEPO_ADI, *param))]
    sahalar = [dict(r) for r in conn.execute('SELECT id, name FROM sites ORDER BY name')]
    conn.close()

    # Kullanıcının göremeyeceği sahalar listeden çıkar
    izin = user_sites(u)
    if izin != 'all':
        izinli = set(izin)
        rows = [r for r in rows if r['site_id'] in izinli]
        sahalar = [s for s in sahalar if s['id'] in izinli]

    ozet = {}
    for r in rows:
        r['miktar'] = abs(r['quantity'] or 0)
        anahtar = (r['malzeme'] or '—', r['birim'] or 'adet')
        o = ozet.setdefault(anahtar, {'malzeme': anahtar[0], 'birim': anahtar[1],
                                      'fabrika': 0.0, 'saha': 0.0, 'adet': 0})
        o['fabrika' if r['karsi_tur'] == 'fabrika' else 'saha'] += r['miktar']
        o['adet'] += 1
    return jsonify({
        'from': bas, 'to': bit, 'tur': tur, 'site_id': saha_sec,
        'hareketler': rows, 'sahalar': sahalar,
        'ozet': sorted(ozet.values(), key=lambda x: -(x['fabrika'] + x['saha'])),
        'toplam_fabrika': round(sum(r['miktar'] for r in rows if r['karsi_tur'] == 'fabrika'), 2),
        'toplam_saha': round(sum(r['miktar'] for r in rows if r['karsi_tur'] == 'saha'), 2),
    })


@app.route('/api/sites/<int:sid>/depo/transactions/<int:tid>/photo', methods=['GET'])
def download_depo_receipt_photo(sid, tid):
    conn = get_db()
    row = conn.execute(
        'SELECT receipt_photo, receipt_mime, transfer_id FROM depo_transactions WHERE id=? AND site_id=?',
        (tid, sid)
    ).fetchone()
    if row and not row['receipt_photo'] and row['transfer_id']:
        row = conn.execute(
            'SELECT receipt_photo, receipt_mime, transfer_id FROM depo_transactions '
            'WHERE transfer_id=? AND receipt_photo IS NOT NULL LIMIT 1', (row['transfer_id'],)).fetchone()
    conn.close()
    if not row or not row['receipt_photo']:
        return jsonify({'error': 'Fotoğraf bulunamadı'}), 404
    return send_file(
        io.BytesIO(row['receipt_photo']),
        mimetype=row['receipt_mime'] or 'application/octet-stream',
        as_attachment=True,
        download_name=f'fis_{tid}.{(row["receipt_mime"] or "").split("/")[-1] or "jpg"}'
    )

# ─── GÜNÜN ÖZETİ & AKSAKLIKLAR ─────────────────────────────────────────

@app.route('/api/sites/<int:sid>/daily-summary', methods=['GET'])
def get_daily_summary(sid):
    date = request.args.get('date') or datetime.now().strftime('%Y-%m-%d')
    conn = get_db()
    row = conn.execute('SELECT summary, updated_at FROM daily_summaries WHERE site_id=? AND date=?',
                       (sid, date)).fetchone()
    conn.close()
    return jsonify({'date': date,
                    'summary': (row['summary'] if row else '') or '',
                    'updated_at': (row['updated_at'] if row else None)})


@app.route('/api/sites/<int:sid>/daily-summary', methods=['POST'])
def save_daily_summary(sid):
    d = request.json or {}
    date = (d.get('date') or datetime.now().strftime('%Y-%m-%d')).strip()
    text = (d.get('summary') or '').strip()
    conn = get_db()
    conn.execute(
        '''INSERT INTO daily_summaries (site_id, date, summary, updated_at)
           VALUES (?,?,?,datetime('now','localtime'))
           ON CONFLICT(site_id, date) DO UPDATE SET
             summary=excluded.summary, updated_at=excluded.updated_at''',
        (sid, date, text))
    conn.commit(); conn.close()
    return jsonify({'ok': True})

# ─── SAHA FOTOĞRAFLARI ─────────────────────────────────────────────────

# Tek fotoğraf için YÜKLEME üst sınırı. Saklanan boyut bu değil: gelen görsel
# 1920px/q85'e indirildiği için 25 MB'lık bir kare bile ~700 KB olarak yazılır.
# Sınır yüksek tutuluyor ki sahadaki kişinin 48MP telefon fotoğrafı reddedilmesin.
MAX_PHOTO_BYTES = 25 * 1024 * 1024


@app.route('/api/sites/<int:sid>/photos', methods=['GET'])
def get_site_photos(sid):
    date = request.args.get('date')
    conn = get_db()
    if date:
        rows = conn.execute(
            '''SELECT id, site_id, date, caption, filename, mime, sort_order, created_at,
                      LENGTH(photo) AS size
               FROM site_photos WHERE site_id=? AND date=? ORDER BY sort_order, id''',
            (sid, date)).fetchall()
    else:
        rows = conn.execute(
            '''SELECT id, site_id, date, caption, filename, mime, sort_order, created_at,
                      LENGTH(photo) AS size
               FROM site_photos WHERE site_id=? ORDER BY date DESC, sort_order, id''',
            (sid,)).fetchall()
    conn.close()
    return jsonify([dict(r) for r in rows])


@app.route('/api/sites/<int:sid>/photos', methods=['POST'])
def add_site_photos(sid):
    date = (request.form.get('date') or datetime.now().strftime('%Y-%m-%d')).strip()
    caption = (request.form.get('caption') or '').strip()
    files = request.files.getlist('photos') or ([request.files['photo']] if 'photo' in request.files else [])
    if not files:
        return jsonify({'error': 'Fotoğraf seçilmedi'}), 400
    conn = get_db()
    cid = _client_id_al(request.form)
    if _mevcut_client_kaydi(conn, 'site_photos', sid, cid):
        conn.close()          # bu yükleme daha önce ulaşmış
        return jsonify({'ok': True, 'count': 0, 'duplicate': True})
    base = conn.execute('SELECT COALESCE(MAX(sort_order),0) s FROM site_photos WHERE site_id=? AND date=?',
                        (sid, date)).fetchone()['s']
    added = 0
    for f in files:
        if not f or not f.filename:
            continue
        data = f.read()
        if not data:
            continue
        if len(data) > MAX_PHOTO_BYTES:
            conn.close()
            return jsonify({'error': f'"{f.filename}" çok büyük (en fazla 25 MB)'}), 400
        mime = f.mimetype or 'image/jpeg'
        if not mime.startswith('image/'):
            continue
        added += 1
        # Yükleme kademesinde sıkıştır; başarısız olursa orijinal saklanır
        orig_sz = len(data)
        kucuk, yeni_mime = compress_image(data, PHOTO_UPLOAD_MAX_PX, PHOTO_UPLOAD_QUALITY)
        if kucuk is not None:
            data, mime = kucuk, yeni_mime
        # Aynı istekteki 2. ve sonraki dosyalar client_id taşımaz: benzersiz
        # indeks tek kayda izin verir, tekrar gönderimde ilk dosya yakalanır
        conn.execute(
            '''INSERT INTO site_photos (site_id, date, caption, filename, photo, mime, sort_order,
                                        compress_level, orig_size, client_id)
               VALUES (?,?,?,?,?,?,?,?,?,?)''',
            (sid, date, caption, f.filename, data, mime, base + added, 'upload', orig_sz,
             cid if added == 1 else ''))
    conn.commit()
    conn.close()
    if not added:
        return jsonify({'error': 'Geçerli görsel bulunamadı'}), 400
    return jsonify({'ok': True, 'count': added})


@app.route('/api/sites/<int:sid>/photos/<int:pid>', methods=['PUT'])
def update_site_photo(sid, pid):
    d = request.json or {}
    conn = get_db()
    fields, vals = [], []
    if 'caption' in d:
        fields.append('caption=?'); vals.append((d.get('caption') or '').strip())
    if 'sort_order' in d:
        fields.append('sort_order=?'); vals.append(int(d.get('sort_order') or 0))
    if 'date' in d and d.get('date'):
        fields.append('date=?'); vals.append(d['date'])
    if fields:
        vals.extend([pid, sid])
        conn.execute(f'UPDATE site_photos SET {", ".join(fields)} WHERE id=? AND site_id=?', vals)
        conn.commit()
    conn.close()
    return jsonify({'ok': True})


@app.route('/api/sites/<int:sid>/photos/<int:pid>', methods=['DELETE'])
def delete_site_photo(sid, pid):
    conn = get_db()
    conn.execute('DELETE FROM site_photos WHERE id=? AND site_id=?', (pid, sid))
    conn.commit()
    conn.close()
    return jsonify({'ok': True})


@app.route('/api/sites/<int:sid>/photos/<int:pid>/image', methods=['GET'])
def get_site_photo_image(sid, pid):
    conn = get_db()
    row = conn.execute('SELECT photo, mime FROM site_photos WHERE id=? AND site_id=?', (pid, sid)).fetchone()
    conn.close()
    if not row or not row['photo']:
        return jsonify({'error': 'Fotoğraf bulunamadı'}), 404
    return send_file(io.BytesIO(row['photo']), mimetype=row['mime'] or 'image/jpeg')

# ─── KOLON TAKİBİ v2: SAHA HARİTASI (deneme modülü) ───────────────────
# Kareli defter: sütun = tracker yeri, satır = kolon sırası. Düzen yönetim
# sayfasında (yalnız admin) çizilir; saha ekibi aynı harita üzerinde durum
# işaretler. Durumlar: bekliyor → işaretlendi → delindi → hazır → betonlandı →
# tork tüp (montajlandı) → panel (atıldı); revize gerçek bir durumdur (yeniden delinip betonlanır) ve her girişte
# kolonun revize_sayisi artar. Montaj modülünden bağımsız: work_items /
# production_log'a yazılmaz, yalnızca karşılaştırma için okunur.
HARITA_DURUMLAR = ('bekliyor', 'isaretlendi', 'delindi', 'hazir', 'betonlandi', 'tork_tup',
                   'panel', 'revize')
# Montaj karşılaştırması: iş kalemi adı (norm_tr) → karşılaştırma anahtarı.
# Sahalar aynı kalemi farklı yazabiliyor (Viranşehir: "Rock delgisi").
HARITA_MONTAJ_KALEMLERI = {'rokdelgisi': 'rokdelgisi', 'rockdelgisi': 'rokdelgisi',
                           'kolonmontaji': 'kolonmontaji', 'torktupmontaji': 'torktupmontaji',
                           'panelmontaji': 'panelmontaji', 'modulmontaji': 'panelmontaji'}
HARITA_MAX_AYAK = 60
# Kolon durumu DEĞİL, bir işlem: seçili kolonların revize geçmişini siler.
# Beton döküldükten sonra "bu kolon bir kere revize görmüştü" kaydının
# haritada kırmızı nokta olarak durması istenmiyor.
HARITA_REVIZE_TEMIZLE = 'revize_temizle'
HARITA_DURUM_ADI = {'revize_temizle': 'Revize kaydı silindi','bekliyor': 'Bekliyor', 'isaretlendi': 'İşaretlendi', 'delindi': 'Delindi',
                    'hazir': 'Hazır', 'betonlandi': 'Betonlandı', 'tork_tup': 'Tork tüp',
                    'panel': 'Panel', 'revize': 'Revize'}
HARITA_MAX_PANEL = 2000
HARITA_MAX_KOORD = 2000
HARITA_MAX_TRACKER = 8000


class _HaritaHata(Exception):
    def __init__(self, kod, mesaj, ek=None):
        super().__init__(mesaj)
        self.kod, self.mesaj, self.ek = kod, mesaj, (ek or {})


def _harita_ilerleme_var(durum, revize_sayisi):
    """Kolonda silinmesi veri kaybı olacak bir iz var mı."""
    return durum != 'bekliyor' or (revize_sayisi or 0) > 0


def _harita_oku(conn, sid):
    tipler = [{'id': r['id'], 'ad': r['ad'], 'ayak': r['ayak_sayisi'], 'renk': r['renk'] or '',
               'panel': r['panel_sayisi'] or 0}
              for r in conn.execute('SELECT * FROM harita_tipleri WHERE site_id=? ORDER BY sira, id', (sid,))]
    bolgeler = [{'id': r['id'], 'tur': r['tur'], 'ad': r['ad'], 'x': r['x'], 'y': r['y'],
                 'w': r['w'], 'h': r['h'], 'etiketler': r['satir_etiketleri'] or '',
                 'sekil': r['sekil'] or 'dikdortgen', 'harf_kaynak': r['harf_kaynak'] or 'bolge'}
                for r in conn.execute('SELECT * FROM harita_bolgeleri WHERE site_id=? ORDER BY id', (sid,))]
    # Kompakt kolon: [id, sıra, durum, revize_sayisi, revize_notu]
    kmap = {}
    for k in conn.execute('SELECT id, tracker_id, sira, durum, revize_sayisi, revize_notu '
                          'FROM harita_kolonlari WHERE site_id=? ORDER BY tracker_id, sira', (sid,)):
        kmap.setdefault(k['tracker_id'], []).append(
            [k['id'], k['sira'], k['durum'], k['revize_sayisi'] or 0, k['revize_notu'] or ''])
    trackerlar = [{'id': r['id'], 'tip_id': r['tip_id'], 'no': r['no'] or '',
                   'gx': r['gx'], 'gy': r['gy'], 'blok_id': r['blok_id'], 'section_id': r['section_id'],
                   'kolonlar': kmap.get(r['id'], [])}
                  for r in conn.execute('SELECT * FROM harita_trackerlari WHERE site_id=? ORDER BY gx, gy', (sid,))]
    # Sıra numarası saklanan değerden değil düzenden gelir (kural değişince
    # eski haritalar da yeniden kaydedilmeden doğru görünsün)
    from report_docx import harita_sira_numaralari
    numara = harita_sira_numaralari(bolgeler, trackerlar)
    for t in trackerlar:
        t['no'] = numara[t['id']]
    return tipler, bolgeler, trackerlar


@app.route('/api/sites/<int:sid>/harita', methods=['GET'])
def get_harita(sid):
    conn = get_db()
    tipler, bolgeler, trackerlar = _harita_oku(conn, sid)
    bom = conn.execute(
        "SELECT COALESCE(SUM(planned_qty),0) s FROM bom_items WHERE site_id=? AND category='Piers'",
        (sid,)).fetchone()['s']
    montaj = {}
    for w in conn.execute('SELECT item_name, planned_qty, actual_qty FROM work_items WHERE site_id=?', (sid,)):
        anahtar = HARITA_MONTAJ_KALEMLERI.get(norm_tr(w['item_name'] or ''))
        if anahtar:
            montaj[anahtar] = {'ad': w['item_name'], 'planlanan': w['planned_qty'] or 0,
                               'yapilan': w['actual_qty'] or 0}
    son = conn.execute(
        'SELECT id, durum, kolon_ids, zaman, created_at FROM harita_islemleri '
        'WHERE site_id=? AND geri_alindi=0 ORDER BY id DESC LIMIT 1', (sid,)).fetchone()
    montaj_bagli = harita_montaj_bagli_mi(conn, sid)
    conn.close()
    son_islem = None
    if son:
        try:
            adet = len(json.loads(son['kolon_ids'] or '[]'))
        except ValueError:
            adet = 0
        son_islem = {'id': son['id'], 'durum': son['durum'], 'adet': adet,
                     'zaman': son['zaman'] or son['created_at']}
    return jsonify({'tipler': tipler, 'bolgeler': bolgeler, 'trackerlar': trackerlar,
                    'bom_kolon': int(bom or 0), 'montaj': montaj, 'son_islem': son_islem,
                    'montaj_bagli': montaj_bagli})


@app.route('/api/sites/<int:sid>/harita', methods=['PUT'])
def save_harita(sid):
    """Editörün tüm düzenini kaydeder — yalnız admin.

    Mevcut trackerlar id ile eşleşir (taşıma kolon durumunu korur), yeni
    olanlar kolonlarıyla oluşur, düzende olmayanlar silinir. Hepsi tek işlem:
    herhangi bir doğrulama başarısızsa hiçbir şey değişmez.
    """
    u = current_user()
    if not u or not u['is_admin']:
        return jsonify({'error': 'Harita düzenini yalnızca yönetici değiştirebilir'}), 403
    d = request.get_json(force=True, silent=True) or {}
    tipler_in = d.get('tipler') or []
    bolgeler_in = d.get('bolgeler') or []
    trackerlar_in = d.get('trackerlar') or []
    if len(trackerlar_in) > HARITA_MAX_TRACKER:
        return jsonify({'error': f'En fazla {HARITA_MAX_TRACKER} tracker'}), 400

    def tam(v, alt=0, ust=HARITA_MAX_KOORD):
        v = int(v)
        if v < alt or v > ust:
            raise ValueError(v)
        return v

    conn = get_db()
    silinecek = []
    eklenen = guncellenen = 0
    try:
        # ── 1) Tipler ─────────────────────────────────────────────
        mevcut_tip = {r['id'] for r in conn.execute('SELECT id FROM harita_tipleri WHERE site_id=?', (sid,))}
        tip_idmap, tip_ayak = {}, {}
        for sira, t in enumerate(tipler_in):
            ad = (t.get('ad') or '').strip()[:30]
            if not ad:
                raise _HaritaHata(400, 'Tracker tipinin adı boş olamaz')
            ayak = tam(t.get('ayak'), 1, HARITA_MAX_AYAK)
            panel = tam(t.get('panel') or 0, 0, HARITA_MAX_PANEL)
            renk = str(t.get('renk') or '')[:20]
            tid = t.get('id')
            if isinstance(tid, int) and tid in mevcut_tip:
                conn.execute('UPDATE harita_tipleri SET ad=?, ayak_sayisi=?, renk=?, sira=?, panel_sayisi=? '
                             'WHERE id=? AND site_id=?', (ad, ayak, renk, sira, panel, tid, sid))
                gid = tid
            else:
                gid = conn.execute('INSERT INTO harita_tipleri (site_id, ad, ayak_sayisi, renk, sira, panel_sayisi) '
                                   'VALUES (?,?,?,?,?,?)', (sid, ad, ayak, renk, sira, panel)).lastrowid
            tip_idmap[str(tid)] = gid
            tip_ayak[gid] = ayak

        # ── 2) Bölgeler (kimlik korunur: atamalar bölgeye bağlı) ──
        mevcut_bolge = {r['id'] for r in conn.execute('SELECT id FROM harita_bolgeleri WHERE site_id=?', (sid,))}
        bolge_idmap, bolge_tur, kalan_bolge = {}, {}, set()
        for b in bolgeler_in:
            btur = b.get('tur') if b.get('tur') in ('blok', 'section') else 'section'
            bad = (b.get('ad') or '').strip()[:40] or ('Blok' if btur == 'blok' else 'Section')
            sekil = 'trackera_gore' if b.get('sekil') == 'trackera_gore' else 'dikdortgen'
            harf_k = 'tracker' if b.get('harf_kaynak') == 'tracker' else 'bolge'
            bx, by = tam(b.get('x')), tam(b.get('y'))
            bw, bh = tam(b.get('w'), 1), tam(b.get('h'), 1)
            et = str(b.get('etiketler') or '').strip()[:600]
            bid = b.get('id')
            if isinstance(bid, int) and bid in mevcut_bolge:
                conn.execute('UPDATE harita_bolgeleri SET tur=?, ad=?, x=?, y=?, w=?, h=?, '
                             'satir_etiketleri=?, sekil=?, harf_kaynak=? WHERE id=? AND site_id=?',
                             (btur, bad, bx, by, bw, bh, et, sekil, harf_k, bid, sid))
                gid = bid
            else:
                gid = conn.execute('INSERT INTO harita_bolgeleri (site_id, tur, ad, x, y, w, h, '
                                   'satir_etiketleri, sekil, harf_kaynak) VALUES (?,?,?,?,?,?,?,?,?,?)',
                                   (sid, btur, bad, bx, by, bw, bh, et, sekil, harf_k)).lastrowid
            bolge_idmap[str(bid)] = gid
            bolge_tur[gid] = btur
            kalan_bolge.add(gid)
        for eski_b in mevcut_bolge - kalan_bolge:
            conn.execute('UPDATE harita_trackerlari SET blok_id=NULL WHERE blok_id=? AND site_id=?', (eski_b, sid))
            conn.execute('UPDATE harita_trackerlari SET section_id=NULL WHERE section_id=? AND site_id=?', (eski_b, sid))
            conn.execute('DELETE FROM harita_bolgeleri WHERE id=? AND site_id=?', (eski_b, sid))

        def bolge_cevir(tr, anahtar, beklenen):
            # Alan hiç gelmediyse None (okurken geometriden türetilir); geldiyse
            # ama boşsa 0 (kullanıcı bilerek atamamış, türetme yapılmaz).
            if anahtar not in tr:
                return None
            deger = tr.get(anahtar)
            gid = bolge_idmap.get(str(deger)) if deger not in (None, '', 0) else None
            return gid if gid is not None and bolge_tur.get(gid) == beklenen else 0

        # ── 3) Trackerları doğrula, hücre çakışması ───────────────
        giris, dolu, cakisma = [], {}, []
        for tr in trackerlar_in:
            anahtar = str(tr.get('tip_id'))
            if anahtar not in tip_idmap:
                raise _HaritaHata(400, 'Tanımsız bir tipe bağlı tracker var')
            gid = tip_idmap[anahtar]
            gx, gy = tam(tr.get('gx')), tam(tr.get('gy'))
            ayak = tip_ayak[gid]
            if gy + ayak - 1 > HARITA_MAX_KOORD:
                raise _HaritaHata(400, 'Tracker harita sınırının dışına taşıyor')
            no = str(tr.get('no') or '').strip()[:12]
            giris.append({'id': tr.get('id'), 'tip_id': gid, 'gx': gx, 'gy': gy, 'no': no, 'ayak': ayak,
                          'blok_id': bolge_cevir(tr, 'blok_id', 'blok'),
                          'section_id': bolge_cevir(tr, 'section_id', 'section')})
            for yy in range(gy, gy + ayak):
                if (gx, yy) in dolu:
                    cakisma.append({'gx': gx, 'gy': yy, 'no': no, 'diger': dolu[(gx, yy)]})
                else:
                    dolu[(gx, yy)] = no or '?'
        if cakisma:
            raise _HaritaHata(409, f'{len(cakisma)} karede trackerlar üst üste geliyor',
                              {'cakisma': cakisma[:50]})

        # ── 4) Mevcut trackerlarla fark ───────────────────────────
        mevcut = {r['id']: r for r in conn.execute('SELECT * FROM harita_trackerlari WHERE site_id=?', (sid,))}
        ilerleme_son = {}      # tracker_id -> ilerlemesi olan en büyük sıra
        for k in conn.execute('SELECT tracker_id, sira, durum, revize_sayisi FROM harita_kolonlari WHERE site_id=?', (sid,)):
            if _harita_ilerleme_var(k['durum'], k['revize_sayisi']):
                ilerleme_son[k['tracker_id']] = max(ilerleme_son.get(k['tracker_id'], -1), k['sira'])
        kalan = {tr['id'] for tr in giris if isinstance(tr['id'], int) and tr['id'] in mevcut}
        silinecek = [tid for tid in mevcut if tid not in kalan]
        engelli = [(mevcut[tid]['no'] or f'#{tid}') for tid in silinecek if tid in ilerleme_son]
        if engelli:
            raise _HaritaHata(409, f'İşaretlenmiş kolonu olan {len(engelli)} tracker silinemez: '
                                   f'{", ".join(engelli[:10])}')
        for tid in silinecek:
            conn.execute('DELETE FROM harita_kolonlari WHERE tracker_id=? AND site_id=?', (tid, sid))
            conn.execute('DELETE FROM harita_trackerlari WHERE id=? AND site_id=?', (tid, sid))

        for tr in giris:
            if isinstance(tr['id'], int) and tr['id'] in mevcut:
                tid = tr['id']
                n_mevcut = conn.execute('SELECT COALESCE(MAX(sira),-1)+1 n FROM harita_kolonlari WHERE tracker_id=?',
                                        (tid,)).fetchone()['n']
                if tr['ayak'] < n_mevcut:
                    if ilerleme_son.get(tid, -1) >= tr['ayak']:
                        raise _HaritaHata(409, f'Tracker {tr["no"] or tid}: işaretlenmiş kolonlar kaldırılamaz, '
                                               f'ayak sayısı azaltılamaz')
                    conn.execute('DELETE FROM harita_kolonlari WHERE tracker_id=? AND sira>=?', (tid, tr['ayak']))
                elif tr['ayak'] > n_mevcut:
                    conn.executemany('INSERT INTO harita_kolonlari (site_id, tracker_id, sira) VALUES (?,?,?)',
                                     [(sid, tid, k) for k in range(n_mevcut, tr['ayak'])])
                conn.execute('UPDATE harita_trackerlari SET tip_id=?, no=?, gx=?, gy=?, blok_id=?, section_id=? '
                             'WHERE id=? AND site_id=?',
                             (tr['tip_id'], tr['no'], tr['gx'], tr['gy'], tr['blok_id'], tr['section_id'], tid, sid))
                guncellenen += 1
            else:
                tid = conn.execute('INSERT INTO harita_trackerlari (site_id, tip_id, no, gx, gy, blok_id, section_id) '
                                   'VALUES (?,?,?,?,?,?,?)',
                                   (sid, tr['tip_id'], tr['no'], tr['gx'], tr['gy'],
                                    tr['blok_id'], tr['section_id'])).lastrowid
                conn.executemany('INSERT INTO harita_kolonlari (site_id, tracker_id, sira) VALUES (?,?,?)',
                                 [(sid, tid, k) for k in range(tr['ayak'])])
                eklenen += 1

        # ── 5) Düzende olmayan tipler ─────────────────────────────
        kullanilan = set(tip_idmap.values())
        for eski in mevcut_tip - kullanilan:
            if conn.execute('SELECT 1 FROM harita_trackerlari WHERE tip_id=? LIMIT 1', (eski,)).fetchone():
                raise _HaritaHata(400, 'Kullanılan bir tracker tipi silinemez')
            conn.execute('DELETE FROM harita_tipleri WHERE id=? AND site_id=?', (eski, sid))

        # ── 6) Sıra numaraları düzenden türetilip saklanır ────────
        _t, _b, son_trackerlar = _harita_oku(conn, sid)
        conn.executemany('UPDATE harita_trackerlari SET no=? WHERE id=? AND site_id=?',
                         [(t['no'], t['id'], sid) for t in son_trackerlar])
        conn.commit()
    except _HaritaHata as e:
        conn.rollback()
        conn.close()
        return jsonify({'error': e.mesaj, **e.ek}), e.kod
    except (TypeError, ValueError):
        conn.rollback()
        conn.close()
        return jsonify({'error': f'Harita verisi geçersiz (koordinatlar 0–{HARITA_MAX_KOORD}, '
                                 f'ayak 1–{HARITA_MAX_AYAK} arası tam sayı olmalı)'}), 400
    conn.close()
    return jsonify({'ok': True, 'eklenen': eklenen, 'guncellenen': guncellenen, 'silinen': len(silinecek)})


# ─── HARİTA → MONTAJ ───────────────────────────────────────────────────
# Harita, montaj kalemlerinin bir kısmını zaten içeriyor: kolonların hangi
# aşamada olduğu, masa başına panel sayısı. Aşamalar ilerleyicidir — paneli
# atılmış bir masada işaretleme, delgi, kolon ve tork tüp de yapılmış
# demektir. Bu yüzden her kalem "şu aşamaya ULAŞMIŞ" kolon/masa sayısıdır.
HARITA_ASAMA_SIRA = {'bekliyor': 0, 'isaretlendi': 1, 'delindi': 2, 'revize': 2,
                     'hazir': 3, 'betonlandi': 4, 'tork_tup': 5, 'panel': 6}
HARITA_MONTAJ_NOT = 'Haritadan otomatik'

# (kalem adları, ölçü, aranan aşama). Ölçü:
#   kolon → o aşamaya ulaşmış kolon sayısı
#   masa  → bütün kolonları o aşamaya ulaşmış masa (sehpa) sayısı
#   panel → bütün kolonları panel aşamasına gelmiş masaların panel adedi
HARITA_MONTAJ_ESLESME = (
    (('tam sehpa kolon montaji', 'tam sehpa kolon'),        'masa',  'betonlandi'),
    (('tam sehpa tork tup montaji', 'tam sehpa tork tup'),  'masa',  'tork_tup'),
    (('harita aplikasyonu', 'harita aplikasyon'),           'kolon', 'isaretlendi'),
    (('rok delgisi', 'rok delgi'),                          'kolon', 'delindi'),
    (('kolon montaji',),                                    'kolon', 'betonlandi'),
    (('panel montaji',),                                    'panel', 'panel'),
)
HARITA_OLCU_ACIKLAMA = {
    'kolon': 'o aşamaya gelmiş kolon sayısı',
    'masa':  'bütün kolonları o aşamaya gelmiş masa sayısı',
    'panel': 'paneli atılmış masaların panel adedi',
}
_TR_SADE = str.maketrans('ıİşŞğĞüÜöÖçÇâÂîÎûÛ', 'iissgguuooccaaiiuu')


def harita_ad_sade(ad):
    """Kalem adını eşleştirme için sadeleştirir (Türkçe harfler ASCII'ye)."""
    return re.sub(r'\s+', ' ', str(ad or '').translate(_TR_SADE)).strip().lower()


def harita_montaj_kalemleri(conn, sid):
    """Bu sahada haritadan beslenebilecek kalemler: {work_item_id: (ad, ölçü, aşama)}."""
    out = {}
    try:
        satirlar = conn.execute(
            'SELECT id, item_name FROM work_items WHERE site_id=? ORDER BY sort_order, id', (sid,)).fetchall()
    except sqlite3.OperationalError:
        return out
    for r in satirlar:
        ad = harita_ad_sade(r['item_name'])
        for adlar, olcu, asama in HARITA_MONTAJ_ESLESME:
            if ad in adlar and r['id'] not in out:
                out[r['id']] = (r['item_name'], olcu, asama)
                break
    return out


def harita_kolon_gecmisi(conn, sid):
    """Her kolon için güncel aşama ve her aşamaya İLK ulaştığı gün.

    Kaynak, işlem günlüğü (harita_islemleri): geri alınmamış her işlem bir
    gruba yeni durum atar. Uygulama sahanın ortasında devreye girdiyse ekip
    masayı doğrudan 'panel' işaretler; o işlem önceki bütün aşamaları da o
    güne yazar — gerçekte de o iş yapılmış durumdadır.
    """
    kolonlar = {}
    for k in conn.execute('SELECT id, tracker_id, durum, updated_at FROM harita_kolonlari WHERE site_id=?',
                          (sid,)):
        kolonlar[k['id']] = {'tracker': k['tracker_id'],
                             'asama': HARITA_ASAMA_SIRA.get(k['durum'], 0),
                             'gun': (k['updated_at'] or '')[:10],
                             'izler': []}
    for op in conn.execute('SELECT durum, kolon_ids, zaman, created_at FROM harita_islemleri '
                           'WHERE site_id=? AND COALESCE(geri_alindi,0)=0 ORDER BY id', (sid,)):
        rank = HARITA_ASAMA_SIRA.get(op['durum'], 0)
        if not rank:
            continue
        gun = (op['zaman'] or '')[:10]
        if not re.fullmatch(r'\d{4}-\d{2}-\d{2}', gun):
            gun = (op['created_at'] or '')[:10]
        if not re.fullmatch(r'\d{4}-\d{2}-\d{2}', gun or ''):
            continue
        try:
            ids = json.loads(op['kolon_ids'] or '[]')
        except ValueError:
            continue
        for kid in ids:
            k = kolonlar.get(kid)
            if k is not None:
                k['izler'].append((gun, rank))
    for k in kolonlar.values():
        k['izler'].sort()
    return kolonlar


def harita_kolon_gunu(kolon, hedef):
    """Kolonun hedef aşamaya ulaştığı gün (bilinmiyorsa son güncelleme günü)."""
    for gun, rank in kolon['izler']:
        if rank >= hedef:
            return gun
    return kolon['gun']


def harita_montaj_gunluk(conn, sid):
    """Haritadan türeyen günlük üretim: {work_item_id: {gün: miktar}} + toplamlar."""
    kalemler = harita_montaj_kalemleri(conn, sid)
    if not kalemler:
        return {}, {}, {}
    kolonlar = harita_kolon_gecmisi(conn, sid)
    masalar = {}
    for kid, k in kolonlar.items():
        masalar.setdefault(k['tracker'], []).append(k)
    panel_adet = {}
    for t in conn.execute(
            'SELECT t.id, COALESCE(p.panel_sayisi,0) panel FROM harita_trackerlari t '
            'LEFT JOIN harita_tipleri p ON p.id = t.tip_id WHERE t.site_id=?', (sid,)):
        panel_adet[t['id']] = t['panel'] or 0
    panel_tanimli = any(panel_adet.values())

    gunluk, toplam, atlanan = {}, {}, {}
    for wid, (ad, olcu, asama) in kalemler.items():
        hedef = HARITA_ASAMA_SIRA[asama]
        if olcu == 'panel' and not panel_tanimli:
            # Masa tiplerine panel sayısı girilmemiş: harita bu kalemi
            # bilemez, elle girilen veriye DOKUNULMAZ.
            atlanan[wid] = (ad, 'Masa tiplerinde panel sayısı tanımlı değil')
            continue
        g = {}
        if olcu == 'kolon':
            for k in kolonlar.values():
                if k['asama'] >= hedef:
                    gun = harita_kolon_gunu(k, hedef)
                    if gun:
                        g[gun] = g.get(gun, 0) + 1
        else:
            for tid, ks in masalar.items():
                if not ks or any(k['asama'] < hedef for k in ks):
                    continue
                gun = max(harita_kolon_gunu(k, hedef) for k in ks)
                if not gun:
                    continue
                g[gun] = g.get(gun, 0) + (panel_adet.get(tid, 0) if olcu == 'panel' else 1)
        gunluk[wid] = g
        toplam[wid] = sum(g.values())
    return gunluk, toplam, atlanan


def harita_montaj_bagli_mi(conn, sid):
    try:
        r = conn.execute('SELECT work_item_id FROM harita_montaj_bagi WHERE site_id=?', (sid,)).fetchone()
    except sqlite3.OperationalError:
        return False
    return bool(r)


def harita_montaj_esitle(conn, sid, commit=False):
    """Bağlı kalemleri haritadaki duruma göre yeniden yazar.

    Hesap her seferinde haritadan türetilir; geri alma ve revize de yansır.
    Yalnızca eşleşen kalemlerin satırlarına dokunulur.
    """
    if not harita_montaj_bagli_mi(conn, sid):
        return None
    gunluk, toplam, _ = harita_montaj_gunluk(conn, sid)
    for wid, g in gunluk.items():
        conn.execute('DELETE FROM production_log WHERE site_id=? AND work_item_id=?', (sid, wid))
        for gun, adet in sorted(g.items()):
            conn.execute('INSERT INTO production_log (site_id, work_item_id, date, quantity, notes) '
                         'VALUES (?,?,?,?,?)', (sid, wid, gun, adet, HARITA_MONTAJ_NOT))
        conn.execute('UPDATE work_items SET actual_qty=? WHERE id=? AND site_id=?',
                     (sum(g.values()), wid, sid))
    if commit:
        conn.commit()
    return {'kalem_sayisi': len(gunluk), 'toplam': toplam}


@app.route('/api/sites/<int:sid>/harita/montaj-bagi', methods=['GET', 'POST'])
def harita_montaj_bagi_ucu(sid):
    """Haritayı montaj kalemlerine bağlar / bağı kaldırır (yalnız admin)."""
    u = current_user()
    if not u or not u['is_admin']:
        return jsonify({'error': 'Bu işlem için yetkiniz yok'}), 403
    conn = get_db()
    kalemler = harita_montaj_kalemleri(conn, sid)
    gunluk, toplam, atlanan = harita_montaj_gunluk(conn, sid)
    acik = harita_montaj_bagli_mi(conn, sid)
    liste = [{'id': wid, 'ad': ad, 'olcu': olcu, 'asama': asama,
              'asama_adi': HARITA_DURUM_ADI.get(asama, asama),
              'olcu_aciklama': HARITA_OLCU_ACIKLAMA.get(olcu, ''),
              'toplam': toplam.get(wid, 0), 'gun_sayisi': len(gunluk.get(wid, {})),
              'atlandi': atlanan.get(wid, (None, ''))[1] if wid in atlanan else ''}
             for wid, (ad, olcu, asama) in kalemler.items()]

    if request.method == 'GET':
        elle = {}
        if kalemler:
            q = ','.join('?' * len(kalemler))
            for r in conn.execute(
                    f'SELECT work_item_id w, COUNT(*) c FROM production_log '
                    f"WHERE site_id=? AND work_item_id IN ({q}) AND COALESCE(notes,'') != ? "
                    f'GROUP BY w', (sid, *kalemler.keys(), HARITA_MONTAJ_NOT)):
                elle[r['w']] = r['c']
        conn.close()
        for k in liste:
            k['elle_kayit'] = elle.get(k['id'], 0)
        return jsonify({'acik': acik, 'kalemler': liste,
                        'elle_kayit': sum(elle.values())})

    d = request.json or {}
    if not d.get('acik'):
        conn.execute('DELETE FROM harita_montaj_bagi WHERE site_id=?', (sid,))
        conn.commit()
        conn.close()
        return jsonify({'ok': True, 'acik': False})
    islenecek = [k for k in liste if not k['atlandi']]
    if not islenecek:
        conn.close()
        return jsonify({'error': 'Bu sahada haritadan beslenebilecek montaj kalemi yok '
                                 '(Harita Aplikasyonu, Rok Delgisi, Kolon Montajı, '
                                 'Tam Sehpa Kolon/Tork Tüp Montajı, Panel Montajı).'}), 404

    elle = conn.execute(
        'SELECT COUNT(*) c, COALESCE(SUM(quantity),0) m FROM production_log WHERE site_id=? '
        'AND work_item_id IN ({}) AND COALESCE(notes,\'\') != ?'.format(','.join('?' * len(islenecek))),
        (sid, *[k['id'] for k in islenecek], HARITA_MONTAJ_NOT)).fetchone()
    if elle['c'] and not d.get('onayli'):
        conn.close()
        return jsonify({'error': f"Bu kalemlerde elle girilmiş {elle['c']} günlük kayıt var "
                                 f"(toplam {elle['m']:g}). Bağlantı kurulursa bunların yerine "
                                 f"haritadan hesaplanan değerler yazılacak.",
                        'onay_gerekli': True, 'elle_kayit': elle['c'], 'elle_toplam': elle['m']}), 409

    conn.execute('INSERT INTO harita_montaj_bagi (site_id, work_item_id) VALUES (?,?) '
                 'ON CONFLICT(site_id) DO UPDATE SET work_item_id=excluded.work_item_id',
                 (sid, islenecek[0]['id']))
    sonuc = harita_montaj_esitle(conn, sid)
    conn.commit()
    conn.close()
    return jsonify({'ok': True, 'acik': True, 'kalemler': islenecek, **(sonuc or {})})


@app.route('/api/sites/<int:sid>/harita/durum', methods=['POST'])
def set_harita_durum(sid):
    """Seçili kolonlara toplu durum atar.

    Revizeye giren (önceden revizede olmayan) kolonun revize_sayisi artar;
    zaten revizedeki kolonu tekrar işaretlemek sayacı şişirmez. Önceki
    değerler günlüğe yazılır (geri al + ileride revize/delgi raporu).
    """
    d = request.get_json(force=True, silent=True) or {}
    try:
        ids = sorted({int(x) for x in (d.get('kolon_ids') or [])})
    except (TypeError, ValueError):
        return jsonify({'error': 'Kolon listesi geçersiz'}), 400
    if not ids:
        return jsonify({'error': 'Kolon seçilmedi'}), 400
    if len(ids) > 10000:
        return jsonify({'error': 'Tek seferde en fazla 10.000 kolon işaretlenebilir'}), 400
    durum = d.get('durum')
    if durum not in HARITA_DURUMLAR and durum != HARITA_REVIZE_TEMIZLE:
        return jsonify({'error': 'Geçersiz durum'}), 400
    notu = (d.get('revize_notu') or '').strip()[:300]
    zaman = str(d.get('zaman') or '').strip()[:32] or datetime.now().strftime('%Y-%m-%d %H:%M:%S')
    cid = _client_id_al(d)
    u = current_user()
    uid = u['id'] if u else None

    conn = get_db()
    if cid:
        var = conn.execute('SELECT id FROM harita_islemleri WHERE site_id=? AND client_id=?', (sid, cid)).fetchone()
        if var:
            conn.close()
            return jsonify({'ok': True, 'duplicate': True, 'log_id': var['id']})

    mevcut = []
    for i in range(0, len(ids), 500):
        parca = ids[i:i + 500]
        q = ','.join('?' * len(parca))
        mevcut += conn.execute(
            f'SELECT id, durum, revize_sayisi, revize_notu FROM harita_kolonlari WHERE site_id=? AND id IN ({q})',
            (sid, *parca)).fetchall()
    if not mevcut:
        conn.close()
        return jsonify({'error': 'Kolon bulunamadı'}), 404

    onceki = {str(k['id']): [k['durum'], k['revize_sayisi'] or 0, k['revize_notu'] or ''] for k in mevcut}
    gecerli = [k['id'] for k in mevcut]
    simdi = datetime.now().strftime('%Y-%m-%d %H:%M:%S')
    try:
        for i in range(0, len(gecerli), 500):
            parca = gecerli[i:i + 500]
            q = ','.join('?' * len(parca))
            if durum == HARITA_REVIZE_TEMIZLE:
                # Aşama korunur; yalnız revize sayacı ve notu sıfırlanır.
                # Hâlâ AÇIK revizede olan kolona dokunulmaz — oradaki kayıt
                # yapılacak işi gösteriyor, geçmiş değil.
                conn.execute(
                    f"UPDATE harita_kolonlari SET revize_sayisi=0, revize_notu='', "
                    f"updated_at=?, updated_by=? "
                    f"WHERE site_id=? AND durum<>'revize' AND id IN ({q})",
                    (simdi, uid, sid, *parca))
            elif durum == 'revize':
                # SET ifadeleri eski satır değerleriyle hesaplanır
                conn.execute(
                    f"UPDATE harita_kolonlari SET "
                    f"revize_sayisi = revize_sayisi + CASE WHEN durum='revize' THEN 0 ELSE 1 END, "
                    f"revize_notu = CASE WHEN ?<>'' THEN ? ELSE revize_notu END, "
                    f"durum='revize', updated_at=?, updated_by=? WHERE site_id=? AND id IN ({q})",
                    (notu, notu, simdi, uid, sid, *parca))
            else:
                conn.execute(f'UPDATE harita_kolonlari SET durum=?, updated_at=?, updated_by=? '
                             f'WHERE site_id=? AND id IN ({q})', (durum, simdi, uid, sid, *parca))
        log_id = conn.execute(
            'INSERT INTO harita_islemleri (site_id, client_id, durum, kolon_ids, onceki, revize_notu, zaman, user_id) '
            'VALUES (?,?,?,?,?,?,?,?)',
            (sid, cid, durum, json.dumps(gecerli), json.dumps(onceki), notu, zaman, uid)).lastrowid
        harita_montaj_esitle(conn, sid)      # haritaya bağlı montaj kalemi varsa güncellenir
        conn.commit()
    except sqlite3.IntegrityError:
        conn.rollback()
        var = conn.execute('SELECT id FROM harita_islemleri WHERE site_id=? AND client_id=?', (sid, cid)).fetchone()
        conn.close()
        return jsonify({'ok': True, 'duplicate': True, 'log_id': var['id'] if var else None})
    conn.close()
    if durum == HARITA_REVIZE_TEMIZLE:
        temizlenen = sum(1 for k in mevcut if k['durum'] != 'revize' and (k['revize_sayisi'] or 0))
        atlanan = sum(1 for k in mevcut if k['durum'] == 'revize')
        return jsonify({'ok': True, 'guncellenen': temizlenen, 'atlanan': atlanan,
                        'log_id': log_id})
    return jsonify({'ok': True, 'guncellenen': len(gecerli), 'log_id': log_id})


@app.route('/api/sites/<int:sid>/harita/geri-al', methods=['POST'])
def undo_harita_durum(sid):
    """Bir toplu işlemi önceki değerlerle (durum, revize sayısı, not) geri alır.

    Belirli log_id hedeflenir; istek tekrarlanırsa başka işlem geri alınmaz.
    Sonrasında aynı kolonlarda başka işlem yapıldıysa reddedilir.
    """
    d = request.get_json(force=True, silent=True) or {}
    try:
        log_id = int(d.get('log_id'))
    except (TypeError, ValueError):
        return jsonify({'error': 'Geri alınacak işlem belirtilmedi'}), 400
    u = current_user()
    uid = u['id'] if u else None
    conn = get_db()
    log = conn.execute('SELECT * FROM harita_islemleri WHERE id=? AND site_id=?', (log_id, sid)).fetchone()
    if not log:
        conn.close()
        return jsonify({'error': 'İşlem bulunamadı'}), 404
    if log['geri_alindi']:
        conn.close()
        return jsonify({'ok': True, 'duplicate': True, 'geri_alinan': 0})
    try:
        ids = set(json.loads(log['kolon_ids'] or '[]'))
        onceki = json.loads(log['onceki'] or '{}')
    except ValueError:
        conn.close()
        return jsonify({'error': 'İşlem kaydı okunamadı'}), 500
    for sonraki in conn.execute('SELECT kolon_ids FROM harita_islemleri WHERE site_id=? AND id>? AND geri_alindi=0',
                                (sid, log_id)).fetchall():
        try:
            cakisma = ids & set(json.loads(sonraki['kolon_ids'] or '[]'))
        except ValueError:
            continue
        if cakisma:
            conn.close()
            return jsonify({'error': 'Bu işlemden sonra aynı kolonlarda başka değişiklik yapılmış; '
                                     'önce o işlemi geri alın'}), 409
    simdi = datetime.now().strftime('%Y-%m-%d %H:%M:%S')
    try:
        for kid, deger in onceki.items():
            dur, rsay, notu = (list(deger) + ['bekliyor', 0, ''])[:3]
            conn.execute('UPDATE harita_kolonlari SET durum=?, revize_sayisi=?, revize_notu=?, updated_at=?, '
                         'updated_by=? WHERE id=? AND site_id=?', (dur, rsay, notu, simdi, uid, int(kid), sid))
        conn.execute('UPDATE harita_islemleri SET geri_alindi=1 WHERE id=?', (log_id,))
        harita_montaj_esitle(conn, sid)
        conn.commit()
    except Exception as e:
        conn.rollback()
        conn.close()
        return jsonify({'error': str(e)}), 500
    conn.close()
    return jsonify({'ok': True, 'geri_alinan': len(onceki)})


# ─── YEDEK UÇLARI (admin) ──────────────────────────────────────────────

@app.route('/api/admin/backup', methods=['GET'])
def download_backup():
    """Anlık bir yedek alıp indirir."""
    try:
        onceki = os.path.getsize(DB_PATH) if os.path.exists(DB_PATH) else 0
        d = disk_durumu()
        if d and d['free'] < onceki * 1.05:
            mevcut = list_backups()
            return jsonify({'error': 'Sunucuda yeni kopya için yer yok. Aşağıdaki mevcut yedeği '
                                     'indirip sunucudan silerek yer açabilirsiniz.',
                            'free': d['free'], 'need': int(onceki * 1.05),
                            'latest': mevcut[0]['name'] if mevcut else None}), 507
        stamp = datetime.now().strftime('%Y-%m-%d_%H%M')
        tmp   = os.path.join(BACKUP_DIR, f'{BACKUP_PREFIX}indirme-{stamp}.db')
        backup_db(tmp)
        data = io.BytesIO(open(tmp, 'rb').read())
        os.remove(tmp)          # indirme kopyası saklanmaz, günlük yedekler ayrı
        data.seek(0)
        return send_file(data, mimetype='application/x-sqlite3',
                         as_attachment=True,
                         download_name=f'fieldreport-{stamp}.db')
    except Exception as e:
        return jsonify({'error': f'Yedek alınamadı: {e}'}), 500


def _yedek_yolu(ad):
    """Yedek dizini içindeki güvenli dosya yolu. Dizin dışına çıkılamaz."""
    ad = os.path.basename(ad or '')
    if not ad.endswith('.db'):
        return None
    if ad.startswith(BACKUP_PREFIX):
        kok = BACKUP_DIR
    elif ad.startswith('bakim-'):          # bakım öncesi korumalı kopyalar
        kok = KORUMALI_DIR
    else:
        return None
    yol = os.path.join(kok, ad)
    if os.path.dirname(os.path.abspath(yol)) != os.path.abspath(kok):
        return None
    return yol if os.path.exists(yol) else None


@app.route('/api/admin/backup-file', methods=['GET'])
def download_backup_file():
    """MEVCUT bir yedek dosyasını indirir — yeni yedek ALMAZ.

    /api/admin/backup yeni bir kopya oluşturuyor; disk doluyken bu mümkün
    değil. Bu uç diskte hâlihazırda duran dosyayı olduğu gibi gönderir.
    """
    yol = _yedek_yolu(request.args.get('name'))
    if not yol:
        return jsonify({'error': 'Yedek bulunamadı'}), 404
    return send_file(yol, mimetype='application/x-sqlite3',
                     as_attachment=True, download_name=os.path.basename(yol))


@app.route('/api/admin/backup-prune', methods=['POST'])
def prune_backup_files():
    """Eski yedekleri siler. En yeni `keep` adet korunur.

    Disk dolduğunda yazma işlemleri tamamen durduğu için yer açmanın tek
    yolu bu. Saha verisine dokunmaz — yalnızca veritabanının eski kopyaları.
    """
    d = request.get_json(force=True, silent=True) or {}
    try:
        keep = max(0, int(d.get('keep', 4)))
    except (TypeError, ValueError):
        keep = 4
    # Sonuncuyu silmek ancak açık onayla: indirildiğinden emin olunmalı
    if keep == 0 and not d.get('hepsini_sil'):
        return jsonify({'error': 'Son yedeği silmek için hepsini_sil=true gerekir '
                                 '(önce yedeği indirin)'}), 400
    dosyalar = sorted(glob.glob(os.path.join(BACKUP_DIR, f'{BACKUP_PREFIX}*.db')), reverse=True)
    silinen, kazanc = [], 0
    for f in dosyalar[keep:]:
        try:
            b = os.path.getsize(f)
            os.remove(f)
            silinen.append(os.path.basename(f))
            kazanc += b
        except OSError as e:
            print(f'[BACKUP] silinemedi {f}: {e}', flush=True)
    # Yarım kalmış yedek artıkları da temizlensin
    for f in glob.glob(os.path.join(BACKUP_DIR, '*.part')):
        try:
            kazanc += os.path.getsize(f)
            os.remove(f)
            silinen.append(os.path.basename(f))
        except OSError:
            pass
    return jsonify({'ok': True, 'removed': silinen, 'freed': kazanc,
                    'kept': keep, 'disk': disk_durumu()})


@app.route('/api/admin/photo-stats', methods=['GET'])
def get_photo_stats():
    """Fotoğrafların kapladığı yer ve sıkıştırmadan kazanılan alan."""
    try:
        conn = get_db()
        r = conn.execute(
            """SELECT COUNT(*) n,
                      COALESCE(SUM(LENGTH(photo)),0) toplam,
                      COALESCE(SUM(CASE WHEN COALESCE(orig_size,0)>0
                                        THEN orig_size - LENGTH(photo) ELSE 0 END),0) kazanc,
                      COALESCE(SUM(CASE WHEN COALESCE(compress_level,'')='' THEN 1 ELSE 0 END),0) bekleyen
               FROM site_photos WHERE photo IS NOT NULL""").fetchone()
        conn.close()
        return jsonify({'count': r['n'], 'total': r['toplam'],
                        'saved': r['kazanc'], 'pending': r['bekleyen']})
    except Exception as e:
        return jsonify({'error': str(e)}), 500


@app.route('/api/admin/db-stats', methods=['GET'])
def get_db_stats():
    """Veritabanı dosyasının içindeki boş alan.

    Fotoğraf sıkıştırması blob'ları küçültüyor ama SQLite dosyası kendiliğinden
    küçülmüyor; boşalan sayfalar 'freelist'te birikiyor. auto_vacuum kapalı
    olduğu için incremental_vacuum da işe yaramıyor — alanı geri vermenin yolu
    VACUUM (bkz. /api/admin/compact).
    """
    try:
        conn = get_db()
        sayfa = conn.execute('PRAGMA page_size').fetchone()[0]
        toplam = conn.execute('PRAGMA page_count').fetchone()[0]
        bos = conn.execute('PRAGMA freelist_count').fetchone()[0]
        av = conn.execute('PRAGMA auto_vacuum').fetchone()[0]
        conn.close()
        wal = DB_PATH + '-wal'
        return jsonify({'db_size': os.path.getsize(DB_PATH) if os.path.exists(DB_PATH) else 0,
                        'wal_size': os.path.getsize(wal) if os.path.exists(wal) else 0,
                        'page_size': sayfa, 'pages': toplam, 'free_pages': bos,
                        'reclaimable': bos * sayfa, 'auto_vacuum': av,
                        'disk': disk_durumu()})
    except Exception as e:
        return jsonify({'error': str(e)}), 500


@app.route('/api/admin/compact', methods=['POST'])
def compact_db():
    """VACUUM: dosya içindeki boş alanı diske geri verir.

    Tüm veritabanını kilitler (170 MB'lık dosyada ~10-30 sn) ve geçici olarak
    dosya boyutu kadar boş alan ister; bu yüzden yer yoksa çalıştırılmaz.
    Bundan sonra auto_vacuum=INCREMENTAL devrede olur, boşalan sayfalar
    kendiliğinden geri verilebilir hale gelir.
    """
    try:
        onceki = os.path.getsize(DB_PATH) if os.path.exists(DB_PATH) else 0
        d = disk_durumu()
        if d and d['free'] < onceki * 1.1:
            return jsonify({'error': 'Diskte yer yok: VACUUM dosya boyutu kadar geçici alan ister. '
                                     'Önce sunucudaki yedekleri silin.',
                            'need': int(onceki * 1.1), 'free': d['free']}), 507
        conn = sqlite3.connect(DB_PATH, timeout=60.0)
        conn.execute('PRAGMA auto_vacuum = INCREMENTAL')   # VACUUM ile kalıcı olur
        conn.execute('VACUUM')
        conn.execute('PRAGMA wal_checkpoint(TRUNCATE)')
        conn.close()
        sonraki = os.path.getsize(DB_PATH) if os.path.exists(DB_PATH) else 0
        print(f'[VACUUM] {onceki/1024/1024:.1f} MB -> {sonraki/1024/1024:.1f} MB', flush=True)
        return jsonify({'ok': True, 'before': onceki, 'after': sonraki,
                        'freed': max(0, onceki - sonraki), 'disk': disk_durumu()})
    except Exception as e:
        print(f'[VACUUM] hata: {e}', flush=True)
        return jsonify({'error': str(e)}), 500


@app.route('/api/admin/bakim', methods=['GET', 'POST'])
def admin_bakim():
    """Bakım modunu açar/kapatır. Açarken önce güvenlik kopyası alınır."""
    if request.method == 'GET':
        b = bakim_oku()
        return jsonify({'acik': bool(b), **(b or {}), 'korumali': korumali_yedekler()})

    d = request.json or {}
    if not d.get('acik'):
        bakim_yaz(None)
        return jsonify({'ok': True, 'acik': False, 'korumali': korumali_yedekler()})

    yedek, hata = (None, None)
    if d.get('yedek', True):
        yedek, hata = bakim_yedegi_al()
        if hata and not d.get('yedeksiz_devam'):
            return jsonify({'error': f'Güvenlik kopyası alınamadı: {hata}',
                            'yedek_hatasi': True}), 507
    durum = {
        'acik': True,
        'mesaj': (d.get('mesaj') or '').strip(),
        'baslangic': datetime.now().strftime('%d.%m.%Y %H:%M'),
        'yedek': os.path.basename(yedek) if yedek else '',
        'yedek_hatasi': hata or '',
        'kullanici': (current_user() or {})['username'] if current_user() else '',
    }
    bakim_yaz(durum)
    return jsonify({'ok': True, **durum, 'korumali': korumali_yedekler()})


@app.route('/api/admin/backups', methods=['GET'])
def get_backups():
    """Sunucuda duran günlük yedeklerin listesi."""
    try:
        items = list_backups()
        db_size = os.path.getsize(DB_PATH) if os.path.exists(DB_PATH) else 0
        return jsonify({'backups': items, 'db_size': db_size, 'dir': BACKUP_DIR,
                        'budget': BACKUP_BUDGET_BYTES, 'daily_days': BACKUP_DAILY_DAYS,
                        'korumali': korumali_yedekler(), 'bakim': bool(bakim_oku()),
                        'disk': disk_durumu()})
    except Exception as e:
        return jsonify({'error': str(e)}), 500


# ─── RUN ───────────────────────────────────────────────────────────────

# DB her zaman başlatılsın (gunicorn dahil)
_wal_ac()
init_db()
migrate_db()
seed_admin()
setup_secret()

# Günlük yedek döngüsü — daemon, uygulamanın kapanmasını engellemez
threading.Thread(target=_backup_loop, daemon=True, name='backup').start()

if __name__ == '__main__':
    port = int(os.environ.get('PORT', 5000))
    app.run(host='0.0.0.0', port=port, debug=False)
