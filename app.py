from flask import Flask, jsonify, request, send_file
from flask_cors import CORS
import sqlite3, os, io, json
from datetime import datetime
from fpdf import FPDF
import openpyxl
import pandas as pd

app = Flask(__name__)
CORS(app)

DB_PATH = os.environ.get('DB_PATH', 'fieldreport.db')
# Ensure the directory for the database file exists
_db_dir = os.path.dirname(DB_PATH)
if _db_dir:
    os.makedirs(_db_dir, exist_ok=True)

AVAILABLE_MODULES = ['puantaj', 'muhasebe', 'beton', 'makine', 'depo']
REPORT_SUMMARY_OPTIONS = ['tasks', 'shipments', 'finance', 'puantaj', 'muhasebe', 'beton', 'makine', 'depo']

REPORT_MODULE_LABELS = {
    'tasks': 'Gorev Takibi',
    'shipments': 'Sevkiyat',
    'finance': 'Finans',
    'puantaj': 'Puantaj',
    'muhasebe': 'Muhasebe',
    'beton': 'Beton',
    'makine': 'Makine',
    'depo': 'Depo',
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
    ('Kazık / Ayak',  'adet', 'site'),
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
    {'id': 'scada',    'label': 'SCADA ve Test',   'color': '#10B981'},
]

DEFAULT_WORK_ITEMS = [
    # İnşaat İşleri
    ('insaat',   'Ön Ayak Montajı',      'adet', 0),
    ('insaat',   'Arka Ayak Montajı',    'adet', 0),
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
    # SCADA ve Test
    ('scada',    'Üretim',                           'checkbox', 0),
    ('scada',    'Arıza Kaydı',                      'checkbox', 0),
    ('scada',    'Kamera',                           'checkbox', 0),
    ('scada',    'Isı, Nem ve Rüzgar Sensörü',       'checkbox', 0),
    ('scada',    'DC Kablo',                         'checkbox', 0),
    ('scada',    'AG Kablo',                         'checkbox', 0),
    ('scada',    'OG Kablo',                         'checkbox', 0),
    ('scada',    'Topraklama',                       'checkbox', 0),
]

# ─── DB ────────────────────────────────────────────────────────────────

def get_db():
    conn = sqlite3.connect(DB_PATH)
    conn.row_factory = sqlite3.Row
    conn.execute("PRAGMA foreign_keys = ON")
    return conn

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
            created_at  TEXT    DEFAULT (datetime('now','localtime'))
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
            FOREIGN KEY (site_id) REFERENCES sites(id) ON DELETE CASCADE
        );
        CREATE TABLE IF NOT EXISTS shipments (
            id          INTEGER PRIMARY KEY AUTOINCREMENT,
            site_id     INTEGER NOT NULL,
            bom_item_id INTEGER NOT NULL,
            date        TEXT    NOT NULL,
            quantity    REAL    DEFAULT 0,
            notes       TEXT    DEFAULT '',
            FOREIGN KEY (site_id)     REFERENCES sites(id)     ON DELETE CASCADE,
            FOREIGN KEY (bom_item_id) REFERENCES bom_items(id) ON DELETE CASCADE
        );
        CREATE TABLE IF NOT EXISTS daily_reports (
            id          INTEGER PRIMARY KEY AUTOINCREMENT,
            site_id     INTEGER NOT NULL,
            report_date TEXT    NOT NULL,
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
                id           INTEGER PRIMARY KEY AUTOINCREMENT,
                site_id      INTEGER NOT NULL,
                date         TEXT    NOT NULL,
                m3           REAL    DEFAULT 0,
                irsaliye_no  TEXT    DEFAULT '',
                plaka        TEXT    DEFAULT '',
                kullanim     TEXT    DEFAULT '',
                notes        TEXT    DEFAULT '',
                created_at   TEXT    DEFAULT (datetime('now','localtime')),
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
                id         INTEGER PRIMARY KEY AUTOINCREMENT,
                site_id    INTEGER NOT NULL,
                item_id    INTEGER NOT NULL,
                quantity   REAL    NOT NULL,
                notes      TEXT    DEFAULT '',
                date       TEXT    NOT NULL,
                created_at TEXT    DEFAULT (datetime('now','localtime')),
                FOREIGN KEY (site_id) REFERENCES sites(id) ON DELETE CASCADE,
                FOREIGN KEY (item_id) REFERENCES depo_items(id) ON DELETE CASCADE
            )''')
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

def calc_work_progress(site_id, conn):
    items = conn.execute(
        'SELECT item_type, planned_qty, actual_qty FROM work_items WHERE site_id=?', (site_id,)
    ).fetchall()
    if not items:
        return 0.0
    progs = []
    for it in items:
        if it['item_type'] == 'checkbox':
            progs.append(100.0 if it['actual_qty'] >= 1 else 0.0)
        else:
            progs.append(min(100.0, it['actual_qty'] / it['planned_qty'] * 100) if it['planned_qty'] > 0 else 0.0)
    return round(sum(progs) / len(progs), 1)

def calc_bom_progress(site_id, conn):
    items = conn.execute('SELECT id, planned_qty FROM bom_items WHERE site_id=?', (site_id,)).fetchall()
    if not items:
        return 0.0
    total_plan = sum(i['planned_qty'] for i in items)
    if total_plan == 0:
        return 0.0
    total_ship = 0.0
    for i in items:
        s = conn.execute(
            'SELECT COALESCE(SUM(quantity),0) as t FROM shipments WHERE bom_item_id=?', (i['id'],)
        ).fetchone()['t']
        total_ship += s
    return round(min(100.0, total_ship / total_plan * 100), 1)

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

def fmt_report_currency(value):
    return f"₺{fmt_report_number(value, 2)}"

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
        for name in AVAILABLE_MODULES if enabled_modules.get(name)
    )
    return options

def summarize_report_module(conn, sid, module_name, date):
    label = REPORT_MODULE_LABELS.get(module_name, module_name.title())

    if module_name == 'tasks':
        daily_rows = conn.execute('''
            SELECT item_name, item_type, planned_qty, actual_qty
            FROM work_items
            WHERE site_id=?
            ORDER BY section_id, id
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
        pct = round(min(100, total_actual * 100 / total_planned), 1) if total_planned > 0 else 0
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
        daily_out = sum((r['total'] or 0) for r in pays_daily)
        total_out = sum((r['total'] or 0) for r in pays_total)
        projected = ((cfg['client_rate'] or 0) * ((site['capacity_mw'] or 0) if site else 0)) if cfg and site else 0
        remaining = projected - total_out
        return build_module_summary(
            module_name, label,
            fmt_report_currency(daily_out),
            'Bugun odeme cikisi' if daily_out else 'Bugun finans hareketi yok',
            fmt_report_currency(total_out),
            f"Kalan hedef: {fmt_report_currency(remaining)}" if projected else 'Toplam odeme cikisi',
            [f"{tr(r['payment_type'])}: {fmt_report_currency(r['total'])}" for r in pays_daily[:3]],
            [f"{tr(r['payment_type'])}: {fmt_report_currency(r['total'])}" for r in pays_total[:3]],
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

@app.route('/')
def index():
    with open('dashboard.html', 'r', encoding='utf-8') as f:
        return f.read()

# ─── SITES ─────────────────────────────────────────────────────────────

@app.route('/api/sites', methods=['GET'])
def get_sites():
    conn = get_db()
    sites = conn.execute('SELECT * FROM sites ORDER BY created_at DESC').fetchall()
    result = []
    for s in sites:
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
    c.execute(
        'INSERT INTO sites (name, capacity_mw, location, start_date, company) VALUES (?,?,?,?,?)',
        (d['name'], d.get('capacity_mw', 0), d.get('location', ''), d.get('start_date', ''), d.get('company', ''))
    )
    site_id = c.lastrowid
    for (sec_id, name, itype, qty) in DEFAULT_WORK_ITEMS:
        c.execute('INSERT INTO work_items (site_id, section_id, item_name, item_type, planned_qty) VALUES (?,?,?,?,?)',
                  (site_id, sec_id, name, itype, qty))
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
    conn.execute(
        'UPDATE sites SET name=?, capacity_mw=?, location=?, start_date=?, company=? WHERE id=?',
        (d['name'], d.get('capacity_mw', 0), d.get('location', ''), d.get('start_date', ''), d.get('company', ''), sid)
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
        'SELECT * FROM work_items WHERE site_id=? ORDER BY section_id, id', (sid,)
    ).fetchall()
    conn.close()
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
        sec_prog = round(sum(i['progress'] for i in items) / len(items), 1) if items else 0.0
        result[sec['id']] = {**sec, 'items': items, 'progress': sec_prog}
    all_progs = [i['progress'] for s in result.values() for i in s['items']]
    overall   = round(sum(all_progs) / len(all_progs), 1) if all_progs else 0.0
    return jsonify({'sections': result, 'overall': overall,
                    'section_order': [s['id'] for s in WORK_SECTIONS]})

@app.route('/api/sites/<int:sid>/work-items', methods=['POST'])
def add_work_item(sid):
    d = request.json
    conn = get_db()
    c = conn.cursor()
    c.execute('INSERT INTO work_items (site_id, section_id, item_name, item_type, planned_qty) VALUES (?,?,?,?,?)',
              (sid, d['section_id'], d['item_name'], d.get('item_type', 'adet'), d.get('planned_qty', 0)))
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
        'SELECT * FROM work_items WHERE site_id=? ORDER BY section_id, id', (sid,)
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
                conn.execute(
                    'INSERT INTO work_items (site_id, section_id, item_name, item_type, planned_qty, actual_qty) VALUES (?,?,?,?,?,?)',
                    (sid, sec_id, item_name, item_type, p, a)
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
    items = conn.execute('SELECT * FROM bom_items WHERE site_id=? ORDER BY id', (sid,)).fetchall()
    result = []
    for item in items:
        shipped = conn.execute(
            'SELECT COALESCE(SUM(quantity),0) as t FROM shipments WHERE bom_item_id=?', (item['id'],)
        ).fetchone()['t']
        i = dict(item)
        i['shipped']   = shipped
        i['remaining'] = item['planned_qty'] - shipped
        i['pct']       = round(shipped / item['planned_qty'] * 100 if item['planned_qty'] > 0 else 0, 1)
        result.append(i)
    conn.close()
    return jsonify(result)

@app.route('/api/sites/<int:sid>/bom/upload', methods=['POST'])
def upload_bom(sid):
    if 'file' not in request.files:
        return jsonify({'error': 'Dosya yok'}), 400
    try:
        file = request.files['file']

        # Önce Vergo BOM formatını dene
        items = parse_vergo_bom(file)

        if items is None:
            # Fallback: basit 3-sütun format (Parça Adı | Birim | Miktar)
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

        conn = get_db()
        conn.execute('DELETE FROM bom_items WHERE site_id=?', (sid,))
        for item in items:
            conn.execute(
                '''INSERT INTO bom_items
                   (site_id, part_code, category, material_name, unit, planned_qty)
                   VALUES (?,?,?,?,?,?)''',
                (sid, item.get('part_code', ''), item.get('category', ''),
                 item['material_name'], item.get('unit', 'adet'), item.get('planned_qty', 0))
            )
        conn.commit()
        conn.close()

        # Kategori bazlı özet hesapla
        cats = {}
        for item in items:
            c = item.get('category') or 'Genel'
            cats[c] = cats.get(c, 0) + 1

        return jsonify({'ok': True, 'count': len(items), 'categories': cats})
    except Exception as e:
        import traceback
        return jsonify({'error': str(e), 'detail': traceback.format_exc()}), 500

@app.route('/api/sites/<int:sid>/bom', methods=['POST'])
def add_bom_item(sid):
    d = request.json
    conn = get_db()
    c = conn.cursor()
    c.execute(
        '''INSERT INTO bom_items (site_id, part_code, category, material_name, unit, planned_qty)
           VALUES (?,?,?,?,?,?)''',
        (sid, d.get('part_code', ''), d.get('category', ''),
         d['material_name'], d.get('unit', 'adet'), d.get('planned_qty', 0))
    )
    conn.commit()
    item_id = c.lastrowid
    conn.close()
    return jsonify({'id': item_id})

@app.route('/api/sites/<int:sid>/bom/<int:item_id>', methods=['DELETE'])
def delete_bom_item(sid, item_id):
    conn = get_db()
    conn.execute('DELETE FROM bom_items WHERE id=? AND site_id=?', (item_id, sid))
    conn.commit()
    conn.close()
    return jsonify({'ok': True})

# ─── SHIPMENTS ─────────────────────────────────────────────────────────

@app.route('/api/sites/<int:sid>/shipments', methods=['GET'])
def get_shipments(sid):
    conn = get_db()
    rows = conn.execute('''
        SELECT s.*, b.material_name, b.unit, b.part_code
        FROM shipments s
        JOIN bom_items b ON s.bom_item_id = b.id
        WHERE s.site_id=? ORDER BY s.date DESC, s.id DESC
    ''', (sid,)).fetchall()
    conn.close()
    return jsonify([dict(r) for r in rows])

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
    notes      = (d.get('notes')      or '').strip()

    if not date:
        return jsonify({'ok': False, 'error': 'Tarih boş'}), 400

    note_parts = []
    if waybill_no:
        note_parts.append(f"İrsaliye: {waybill_no}")
    if notes:
        note_parts.append(notes)
    note_str = ' | '.join(note_parts)

    conn  = get_db()
    count = 0
    try:
        for item in d.get('items', []):
            try:
                qty = float(item.get('quantity', 0))
            except (TypeError, ValueError):
                qty = 0
            if qty > 0:
                conn.execute(
                    'INSERT INTO shipments (site_id, bom_item_id, date, quantity, notes) VALUES (?,?,?,?,?)',
                    (sid, int(item['bom_item_id']), date, qty, note_str)
                )
                count += 1
        conn.commit()
    except Exception as e:
        conn.rollback()
        conn.close()
        return jsonify({'ok': False, 'error': str(e)}), 500
    conn.close()
    return jsonify({'ok': True, 'count': count})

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
    conn = get_db()
    c = conn.cursor()
    existing = c.execute('SELECT id FROM daily_reports WHERE site_id=? AND report_date=?',
                         (sid, d['report_date'])).fetchone()
    if existing:
        c.execute('''UPDATE daily_reports
                     SET footings=?, ag_cable=?, og_cable=?, workers=?, foremen=?, notes=?,
                         weather=?, worked=?, no_work_reason=?, work_start=?, work_end=?, selected_modules=?
                     WHERE id=?''',
                  (d.get('footings', 0), d.get('ag_cable', 0), d.get('og_cable', 0),
                   d.get('workers', 0), d.get('foremen', 0), d.get('notes', ''),
                   (d.get('weather') or '').strip(), worked, no_work_reason,
                   work_start, work_end, json.dumps(selected_modules, ensure_ascii=False), existing['id']))
        report_id = existing['id']
        c.execute('DELETE FROM daily_materials WHERE report_id=?', (report_id,))
    else:
        c.execute('''INSERT INTO daily_reports
                     (site_id, report_date, footings, ag_cable, og_cable, workers, foremen, notes,
                      weather, worked, no_work_reason, work_start, work_end, selected_modules)
                     VALUES (?,?,?,?,?,?,?,?,?,?,?,?,?,?)''',
                  (sid, d['report_date'], d.get('footings', 0), d.get('ag_cable', 0),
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

# ─── PDF REPORT ────────────────────────────────────────────────────────

@app.route('/api/sites/<int:sid>/report/pdf')
def pdf_report(sid):
    date = request.args.get('date', datetime.now().strftime('%Y-%m-%d'))
    conn = get_db()
    site = conn.execute('SELECT * FROM sites WHERE id=?', (sid,)).fetchone()
    if not site:
        conn.close()
        return jsonify({'error': 'Bulunamadı'}), 404

    report = conn.execute('SELECT * FROM daily_reports WHERE site_id=? AND report_date=?', (sid, date)).fetchone()
    selected_modules = parse_selected_modules(safe_report_value(report, 'selected_modules', '[]'))
    module_summaries = build_report_module_summaries(conn, sid, date, selected_modules)
    conn.close()

    pdf = FPDF()
    pdf.set_auto_page_break(auto=True, margin=15)
    pdf.add_page()

    page_w = 210
    content_w = 180
    left = 15

    pdf.set_fill_color(18, 52, 86)
    pdf.rect(0, 0, page_w, 36, 'F')
    pdf.set_fill_color(38, 122, 183)
    pdf.rect(0, 36, page_w, 6, 'F')
    pdf.set_font('Helvetica', 'B', 16)
    pdf.set_text_color(255, 255, 255)
    pdf.set_xy(left, 10)
    pdf.cell(content_w, 8, tr(site['name']), 0, 1, 'L')
    pdf.set_font('Helvetica', '', 9)
    d_parts = date.split('-')
    d_fmt = f"{d_parts[2]}.{d_parts[1]}.{d_parts[0]}" if len(d_parts) == 3 else date
    pdf.set_x(left)
    pdf.cell(content_w, 5, f"Gunluk saha raporu  |  {d_fmt}", 0, 1, 'L')
    pdf.set_y(50)

    def sec_title_v2(title):
        pdf.set_font('Helvetica', 'B', 10)
        pdf.set_text_color(18, 52, 86)
        pdf.set_fill_color(231, 240, 248)
        pdf.set_x(left)
        pdf.cell(content_w, 8, title, 0, 1, 'L', True)
        pdf.ln(2)
        pdf.set_font('Helvetica', '', 10)

    def kv_v2(label, value):
        label_w = 55
        value_x = left + label_w
        value_w = content_w - label_w
        y0 = pdf.get_y()
        pdf.set_font('Helvetica', '', 10)
        pdf.set_text_color(96, 103, 112)
        pdf.set_x(left)
        pdf.cell(label_w, 6, tr(label) + ':', 0, 0)
        pdf.set_font('Helvetica', 'B', 10)
        pdf.set_text_color(20, 27, 35)
        pdf.set_xy(value_x, y0)
        pdf.multi_cell(value_w, 6, tr(str(value)))

    def summary_box(title, headline, caption, lines, x, y, w):
        line_h = 5
        extra_lines = max(1, len(lines))
        h = 24 + (extra_lines * line_h)
        pdf.set_fill_color(248, 250, 252)
        pdf.set_draw_color(221, 227, 235)
        pdf.rect(x, y, w, h, 'DF')
        pdf.set_xy(x + 4, y + 4)
        pdf.set_font('Helvetica', '', 8)
        pdf.set_text_color(96, 103, 112)
        pdf.cell(w - 8, 4, tr(title.upper()), 0, 1, 'L')
        pdf.set_x(x + 4)
        pdf.set_font('Helvetica', 'B', 13)
        pdf.set_text_color(20, 27, 35)
        pdf.cell(w - 8, 7, tr(headline), 0, 1, 'L')
        pdf.set_x(x + 4)
        pdf.set_font('Helvetica', '', 8)
        pdf.set_text_color(96, 103, 112)
        pdf.multi_cell(w - 8, 4.5, tr(caption))
        pdf.set_text_color(60, 66, 74)
        for line in (lines or ['-'])[:4]:
            pdf.set_x(x + 4)
            pdf.cell(w - 8, line_h, f"- {tr(line)}", 0, 1, 'L')
        return h

    def module_panel(summary):
        top_y = pdf.get_y()
        sec_title_v2(tr(summary['label']).upper())
        top_y = pdf.get_y()
        col_gap = 6
        col_w = (content_w - col_gap) / 2
        left_h = summary_box('Bugun', summary['daily_headline'], summary['daily_caption'], summary.get('daily_lines', []), left, top_y, col_w)
        right_h = summary_box('Toplam', summary['total_headline'], summary['total_caption'], summary.get('total_lines', []), left + col_w + col_gap, top_y, col_w)
        pdf.set_y(top_y + max(left_h, right_h) + 6)

    sec_title_v2('SAHA OZETI')
    if report:
        kv_v2('Hava Durumu', safe_report_value(report, 'weather', '-'))
        worked = bool(safe_report_value(report, 'worked', 1))
        kv_v2('Calisma', 'Var' if worked else 'Yok')
        if worked:
            saat_text = 'Belirtilmedi'
            work_start = safe_report_value(report, 'work_start', '')
            work_end = safe_report_value(report, 'work_end', '')
            if work_start and work_end:
                saat_text = f"{work_start} - {work_end}"
            elif work_start:
                saat_text = work_start
            elif work_end:
                saat_text = work_end
            kv_v2('Calisma Saatleri', saat_text)
        elif safe_report_value(report, 'no_work_reason', ''):
            kv_v2('Calisilmama Sebebi', safe_report_value(report, 'no_work_reason', ''))
    else:
        pdf.set_text_color(160, 160, 160)
        pdf.set_font('Helvetica', 'I', 10)
        pdf.cell(0, 6, 'Bu tarih icin rapor girilmemis.', 0, 1)
    pdf.ln(3)

    if module_summaries:
        for summary in module_summaries:
            module_panel(summary)
    elif report:
        pdf.set_font('Helvetica', 'I', 9)
        pdf.set_text_color(110, 110, 110)
        pdf.cell(0, 5, 'Bu rapor icin modul secilmemis.', 0, 1)

    pdf.ln(8)
    pdf.set_font('Helvetica', 'I', 8)
    pdf.set_text_color(160, 160, 160)
    now_str = datetime.now().strftime('%d.%m.%Y %H:%M')
    pdf.cell(0, 5, f"Olusturulma: {now_str}", align='C')

    raw_pdf = pdf.output(dest='S')
    pdf_bytes = raw_pdf.encode('latin-1') if isinstance(raw_pdf, str) else bytes(raw_pdf)
    safe_name = tr(site['name']).replace(' ', '_')
    download_name = f"rapor_{safe_name}_{date}.pdf"
    return send_file(io.BytesIO(pdf_bytes), mimetype='application/pdf',
                     as_attachment=True, download_name=download_name)

    # ── Build PDF ──────────────────────────────────────────────────────
    pdf = FPDF()
    pdf.set_auto_page_break(auto=True, margin=15)
    pdf.add_page()

    # Header bar
    pdf.set_fill_color(30, 64, 175)
    pdf.rect(0, 0, 210, 30, 'F')
    pdf.set_font('Helvetica', 'B', 16)
    pdf.set_text_color(255, 255, 255)
    pdf.set_y(9)
    pdf.cell(0, 8, tr(site['name']), align='C', new_x='LMARGIN', new_y='NEXT')
    pdf.set_font('Helvetica', '', 9)
    d_parts = date.split('-')
    d_fmt   = f"{d_parts[2]}.{d_parts[1]}.{d_parts[0]}" if len(d_parts) == 3 else date
    pdf.cell(0, 5, f"Gunluk Rapor - {d_fmt}", align='C', new_x='LMARGIN', new_y='NEXT')
    pdf.set_y(34)

    def sec_title(title):
        pdf.set_font('Helvetica', 'B', 10)
        pdf.set_text_color(30, 64, 175)
        pdf.set_fill_color(239, 246, 255)
        pdf.cell(0, 7, title, fill=True, new_x='LMARGIN', new_y='NEXT')
        pdf.ln(1)
        pdf.set_text_color(50, 50, 50)
        pdf.set_font('Helvetica', '', 10)

    def kv(label, value):
        pdf.set_font('Helvetica', '', 10)
        pdf.set_text_color(90, 90, 90)
        pdf.cell(75, 6, label + ':', new_x='RIGHT', new_y='LAST')
        pdf.set_font('Helvetica', 'B', 10)
        pdf.set_text_color(20, 20, 20)
        pdf.cell(0, 6, str(value), new_x='LMARGIN', new_y='NEXT')

    # Günlük veriler
    sec_title('GUNLUK VERILER')
    if report:
        kv('Betonlanan Ayak', f"{report['footings']} adet")
        kv('AG Kablo',        f"{report['ag_cable']:.1f} m")
        kv('OG Kablo',        f"{report['og_cable']:.1f} m")
        kv('Calisan Isci',    f"{report['workers']} kisi")
        kv('Calisan Formen',  f"{report['foremen']} kisi")
        if report['notes']:
            pdf.set_font('Helvetica', 'I', 9)
            pdf.set_text_color(110, 110, 110)
            pdf.cell(0, 5, f"Not: {tr(report['notes'])}", new_x='LMARGIN', new_y='NEXT')
    else:
        pdf.set_text_color(160, 160, 160)
        pdf.set_font('Helvetica', 'I', 10)
        pdf.cell(0, 6, 'Bu tarih icin rapor girilmemis.', new_x='LMARGIN', new_y='NEXT')
    pdf.ln(3)

    # Günlük malzeme
    if daily_mats:
        sec_title('GUNLUK GELEN MALZEMELER')
        for mat in daily_mats:
            kv(tr(mat['material_name']), f"{mat['quantity']} {tr(mat['unit'])}")
        pdf.ln(3)

    # Kümülatif
    sec_title(f"KUMULATIF TOPLAMLAR (Baslangictan {d_fmt})")
    kv('Toplam Betonlanan Ayak', f"{int(cum['f'])} adet")
    kv('Toplam AG Kablo',        f"{cum['ag']:.1f} m")
    kv('Toplam OG Kablo',        f"{cum['og']:.1f} m")
    kv('Toplam Isci-Gun',        str(int(cum['w'])))
    kv('Toplam Formen-Gun',      str(int(cum['fr'])))
    pdf.ln(3)

    # Malzeme tablosu
    if bom_status:
        sec_title('MALZEME DURUMU')
        cw = [60, 18, 25, 22, 22, 15, 23]
        hdrs = ['Malzeme', 'Birim', 'Planlanan', 'Gelen', 'Kalan', '%', 'Durum']
        pdf.set_font('Helvetica', 'B', 8)
        pdf.set_fill_color(219, 234, 254)
        pdf.set_text_color(30, 64, 175)
        for i, h in enumerate(hdrs):
            pdf.cell(cw[i], 7, h, border=1, fill=True, align='L' if i == 0 else 'C')
        pdf.ln()
        pdf.set_font('Helvetica', '', 8)
        for item in bom_status:
            done = item['pct'] >= 100
            if done:
                pdf.set_fill_color(209, 250, 229)
                pdf.set_text_color(5, 100, 60)
            else:
                pdf.set_fill_color(255, 255, 255)
                pdf.set_text_color(40, 40, 40)
            pdf.cell(cw[0], 6, tr(item['name'])[:28],  border=1, fill=done)
            pdf.cell(cw[1], 6, tr(item['unit']),        border=1, align='C', fill=done)
            pdf.cell(cw[2], 6, str(item['planned']),    border=1, align='C', fill=done)
            pdf.cell(cw[3], 6, str(item['shipped']),    border=1, align='C', fill=done)
            pdf.cell(cw[4], 6, str(item['remaining']),  border=1, align='C', fill=done)
            pdf.cell(cw[5], 6, f"{item['pct']}%",       border=1, align='C', fill=done)
            pdf.cell(cw[6], 6, 'Tamam' if done else 'Devam', border=1, align='C', fill=done)
            pdf.ln()

    # İş Kalemleri tablosu
    if work_items_all:
        pdf.ln(4)
        # Bölüme göre grupla
        by_section = {}
        for it in work_items_all:
            s = it['section_id']
            if s not in by_section:
                by_section[s] = []
            by_section[s].append(it)

        for sec in WORK_SECTIONS:
            items_in_sec = by_section.get(sec['id'], [])
            if not items_in_sec:
                continue
            sec_title(f"IS KALEMLERI - {tr(sec['label']).upper()}")
            cw2 = [70, 20, 25, 22, 22, 19]
            hdrs2 = ['Is Kalemi', 'Tur', 'Planlanan', 'Yapilan', 'Kalan', '%']
            pdf.set_font('Helvetica', 'B', 8)
            pdf.set_fill_color(219, 234, 254)
            pdf.set_text_color(30, 64, 175)
            for i, h in enumerate(hdrs2):
                pdf.cell(cw2[i], 7, h, border=1, fill=True, align='L' if i == 0 else 'C')
            pdf.ln()
            pdf.set_font('Helvetica', '', 8)
            for it in items_in_sec:
                is_check = it['item_type'] == 'checkbox'
                actual   = it['actual_qty'] or 0
                if is_check:
                    done   = actual >= 1
                    plan_s = '-'
                    act_s  = 'Tamam' if done else 'Bekliyor'
                    rem_s  = '-'
                    pct_s  = '100%' if done else '0%'
                else:
                    plan  = it['planned_qty'] or 0
                    rem   = max(0, plan - actual)
                    pct   = round(min(100, actual / plan * 100) if plan > 0 else 0)
                    plan_s = str(int(plan))  if plan  == int(plan)  else str(plan)
                    act_s  = str(int(actual)) if actual == int(actual) else str(actual)
                    rem_s  = str(int(rem))   if rem   == int(rem)   else str(rem)
                    pct_s  = f"{int(pct)}%"
                    done   = pct >= 100
                if done:
                    pdf.set_fill_color(209, 250, 229)
                    pdf.set_text_color(5, 100, 60)
                else:
                    pdf.set_fill_color(255, 255, 255)
                    pdf.set_text_color(40, 40, 40)
                pdf.cell(cw2[0], 6, tr(it['item_name'])[:32], border=1, fill=done)
                pdf.cell(cw2[1], 6, tr(it['item_type']),      border=1, align='C', fill=done)
                pdf.cell(cw2[2], 6, plan_s, border=1, align='C', fill=done)
                pdf.cell(cw2[3], 6, act_s,  border=1, align='C', fill=done)
                pdf.cell(cw2[4], 6, rem_s,  border=1, align='C', fill=done)
                pdf.cell(cw2[5], 6, pct_s,  border=1, align='C', fill=done)
                pdf.ln()
            pdf.ln(3)

    # Footer
    pdf.ln(8)
    pdf.set_font('Helvetica', 'I', 8)
    pdf.set_text_color(160, 160, 160)
    now_str = datetime.now().strftime('%d.%m.%Y %H:%M')
    pdf.cell(0, 5, f"Olusturulma: {now_str}", align='C')

    pdf_bytes    = pdf.output()
    safe_name    = tr(site['name']).replace(' ', '_')
    download_name = f"rapor_{safe_name}_{date}.pdf"
    return send_file(io.BytesIO(pdf_bytes), mimetype='application/pdf',
                     as_attachment=True, download_name=download_name)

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
    currency    = (cfg['currency']    or 'USD') if cfg else 'USD'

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
            (d.get('client_rate', 0), d.get('sub_rate', 0), d.get('currency', 'USD'), sid)
        )
    else:
        conn.execute(
            'INSERT INTO site_finance (site_id, client_rate, sub_rate, currency) VALUES (?,?,?,?)',
            (sid, d.get('client_rate', 0), d.get('sub_rate', 0), d.get('currency', 'USD'))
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
         float(d.get('total_qty', 0)), float(d.get('rate', 0)), d.get('currency','USD'))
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
         float(d.get('total_qty', 0)), float(d.get('rate', 0)), d.get('currency','USD'), sub_id, sid)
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
    conn.close()
    entry_map = {}
    for e in entries:
        key = f"{e['entity_type']}_{e['entity_id']}_{e['category_id']}"
        entry_map[key] = e['count']
    return jsonify({
        'date':           date,
        'categories':     [dict(c) for c in cats],
        'subcontractors': [dict(s) for s in subs],
        'entries':        entry_map,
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

@app.route('/api/sites/<int:sid>/beton/entries', methods=['POST'])
def add_beton_entry(sid):
    d    = request.json or {}
    conn = get_db()
    conn.execute(
        'INSERT INTO beton_entries (site_id, date, m3, irsaliye_no, plaka, kullanim, notes) VALUES (?,?,?,?,?,?,?)',
        (sid, d.get('date'), float(d.get('m3', 0)),
         d.get('irsaliye_no', ''), d.get('plaka', '').upper(),
         d.get('kullanim', ''), d.get('notes', ''))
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

@app.route('/api/sites/<int:sid>/muhasebe/entries', methods=['POST'])
def add_muhasebe_entry(sid):
    d    = request.json or {}
    conn = get_db()
    conn.execute(
        'INSERT INTO muhasebe_entries (site_id, date, category_id, description, amount) VALUES (?,?,?,?,?)',
        (sid, d.get('date'), int(d['category_id']), d.get('description', ''), float(d.get('amount', 0)))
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
    max_o = conn.execute('SELECT COALESCE(MAX(sort_order),0) FROM makine_categories WHERE site_id=?', (sid,)).fetchone()[0]
    conn.execute('INSERT INTO makine_categories (site_id, name, sort_order) VALUES (?,?,?)',
                 (sid, d['name'], max_o + 1))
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
    entries = conn.execute(
        '''SELECT e.*, c.name AS cat_name
           FROM makine_entries e
           JOIN makine_categories c ON c.id = e.category_id
           WHERE e.site_id=? AND e.date=?
           ORDER BY e.created_at ASC''', (sid, date)
    ).fetchall()
    # Build per-category summary
    summary = {}
    for e in entries:
        cid = e['category_id']
        if cid not in summary:
            summary[cid] = {'cat_name': e['cat_name'], 'total_adet': 0, 'entries': []}
        summary[cid]['total_adet'] += e['adet']
        summary[cid]['entries'].append(dict(e))
    conn.close()
    return jsonify({
        'date':       date,
        'categories': [dict(c) for c in cats],
        'entries':    [dict(e) for e in entries],
        'summary':    list(summary.values()),
    })

@app.route('/api/sites/<int:sid>/makine/entries', methods=['POST'])
def add_makine_entry(sid):
    d    = request.json or {}
    conn = get_db()
    saat = d.get('saat')
    saat = float(saat) if saat not in (None, '', 0, '0') else None
    conn.execute(
        'INSERT INTO makine_entries (site_id, date, category_id, adet, saat, notes) VALUES (?,?,?,?,?,?)',
        (sid, d.get('date'), int(d['category_id']), int(d.get('adet', 1)), saat, d.get('notes', ''))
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

# ─── DEPO ──────────────────────────────────────────────────────────────

@app.route('/api/sites/<int:sid>/depo', methods=['GET'])
def get_depo(sid):
    conn  = get_db()
    items = conn.execute(
        'SELECT * FROM depo_items WHERE site_id=? ORDER BY item_type, created_at', (sid,)
    ).fetchall()
    result = []
    for it in items:
        d = dict(it)
        stock = conn.execute(
            'SELECT COALESCE(SUM(quantity),0) as s FROM depo_transactions WHERE item_id=?', (it['id'],)
        ).fetchone()['s']
        d['stock'] = round(stock, 3)
        result.append(d)
    conn.close()
    return jsonify(result)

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
    conn.execute('DELETE FROM depo_items WHERE id=? AND site_id=?', (iid, sid))
    conn.commit()
    conn.close()
    return jsonify({'ok': True})

@app.route('/api/sites/<int:sid>/depo/items/<int:iid>/transaction', methods=['POST'])
def add_depo_transaction(sid, iid):
    d    = request.json or {}
    qty  = float(d.get('quantity', 0))
    if d.get('direction') == 'out':
        qty = -abs(qty)
    else:
        qty = abs(qty)
    conn = get_db()
    conn.execute(
        'INSERT INTO depo_transactions (site_id, item_id, quantity, notes, date) VALUES (?,?,?,?,?)',
        (sid, iid, qty, d.get('notes', ''), d.get('date', datetime.now().strftime('%Y-%m-%d')))
    )
    conn.commit()
    conn.close()
    return jsonify({'ok': True})

@app.route('/api/sites/<int:sid>/depo/items/<int:iid>/history', methods=['GET'])
def get_depo_history(sid, iid):
    conn = get_db()
    rows = conn.execute(
        'SELECT * FROM depo_transactions WHERE item_id=? AND site_id=? ORDER BY date DESC, created_at DESC',
        (iid, sid)
    ).fetchall()
    conn.close()
    return jsonify([dict(r) for r in rows])

# ─── RUN ───────────────────────────────────────────────────────────────

# DB her zaman başlatılsın (gunicorn dahil)
init_db()
migrate_db()

if __name__ == '__main__':
    port = int(os.environ.get('PORT', 5000))
    app.run(host='0.0.0.0', port=port, debug=False)
