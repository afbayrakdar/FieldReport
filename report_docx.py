# -*- coding: utf-8 -*-
"""
FieldReport — Word (.docx) günlük saha raporu üreticisi.
FieldPunch rapor tasarım dili baz alınarak yeniden tasarlandı.

Tasarım paleti:
  Lacivert (marka)   : 1B3A6B
  Mavi (vurgu)       : 3B82F6
  Yeşil (başarı)     : 10B981
  Turuncu (uyarı)    : F59E0B
  Kırmızı (hata)     : EF4444
  Mor                : 8B5CF6
  Gri (metin2)       : 6B7280
  Açık gri (zemin)   : F3F4F6
"""
import io
import json
import math
import os
from datetime import datetime, timedelta

from docx import Document
from docx.shared import Pt, RGBColor, Mm, Emu
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_BREAK
from docx.enum.table import WD_TABLE_ALIGNMENT, WD_CELL_VERTICAL_ALIGNMENT
from docx.enum.section import WD_SECTION
from docx.oxml.ns import qn
from docx.oxml import OxmlElement

LOGO_PATH = os.path.join(os.path.dirname(os.path.abspath(__file__)), 'static', 'logo.png')
VERGO_LOGO_PATH = os.path.join(os.path.dirname(os.path.abspath(__file__)), 'static', 'vergo_logo.png')

import matplotlib
matplotlib.use('Agg')
import matplotlib.pyplot as plt
from PIL import Image, ImageDraw, ImageFont

# ── Renk paleti ─────────────────────────────────────────────────────────
C_NAVY   = '1B3A6B'
C_BLUE   = '3B82F6'
C_GREEN  = '10B981'
C_ORANGE = 'F59E0B'
C_RED    = 'EF4444'
C_PURPLE = '8B5CF6'
C_GRAY   = '6B7280'
C_LIGHT  = 'F3F4F6'
C_WHITE  = 'FFFFFF'
C_DARKTX = '1A1A2E'
C_BORDER = 'E5E7EB'

MONTHS_TR = ['Ocak','Şubat','Mart','Nisan','Mayıs','Haziran',
             'Temmuz','Ağustos','Eylül','Ekim','Kasım','Aralık']

SECTION_META = {
    'insaat':   ('İnşaat İşleri',   '3B82F6'),
    'elektrik': ('Elektrik İşleri', '8B5CF6'),
}

WEATHER_LABELS = {
    'acik': 'Açık', 'parcali': 'Parçalı Bulutlu', 'bulutlu': 'Çok Bulutlu',
    'yagmurlu': 'Yağmurlu', 'karli': 'Kar Yağışlı', 'ruzgarli': 'Rüzgarlı',
    'sisli': 'Sisli', 'firtinali': 'Gökgürültülü',
}


# ── Düşük seviye XML yardımcıları ───────────────────────────────────────
def _shade(cell, hex_color):
    tcPr = cell._tc.get_or_add_tcPr()
    shd = OxmlElement('w:shd')
    shd.set(qn('w:val'), 'clear')
    shd.set(qn('w:color'), 'auto')
    shd.set(qn('w:fill'), hex_color)
    tcPr.append(shd)


def _set_cell_margins(cell, top=60, bottom=60, left=100, right=100):
    tcPr = cell._tc.get_or_add_tcPr()
    m = OxmlElement('w:tcMar')
    for tag, val in (('top', top), ('bottom', bottom), ('start', left), ('end', right)):
        e = OxmlElement(f'w:{tag}')
        e.set(qn('w:w'), str(val))
        e.set(qn('w:type'), 'dxa')
        m.append(e)
    tcPr.append(m)


def _no_borders(table):
    tbl = table._tbl
    tblPr = tbl.tblPr
    borders = OxmlElement('w:tblBorders')
    for edge in ('top', 'left', 'bottom', 'right', 'insideH', 'insideV'):
        e = OxmlElement(f'w:{edge}')
        e.set(qn('w:val'), 'none')
        borders.append(e)
    tblPr.append(borders)


def _thin_borders(table, color=C_BORDER, sz=4):
    tbl = table._tbl
    tblPr = tbl.tblPr
    borders = OxmlElement('w:tblBorders')
    for edge in ('top', 'left', 'bottom', 'right', 'insideH', 'insideV'):
        e = OxmlElement(f'w:{edge}')
        e.set(qn('w:val'), 'single')
        e.set(qn('w:sz'), str(sz))
        e.set(qn('w:color'), color)
        borders.append(e)
    tblPr.append(borders)


def _cell(cell, text, size=10, bold=False, color=C_DARKTX, align=None,
          font='Calibri', italic=False):
    cell.text = ''
    p = cell.paragraphs[0]
    p.paragraph_format.space_after = Pt(0)
    p.paragraph_format.space_before = Pt(0)
    if align is not None:
        p.alignment = align
    for i, line in enumerate(str(text).split('\n')):
        if i > 0:
            p.add_run().add_break()
        run = p.add_run(line)
        run.font.size = Pt(size)
        run.font.bold = bold
        run.font.italic = italic
        run.font.name = font
        run.font.color.rgb = RGBColor.from_string(color)
    return p


def _para(doc, text='', size=10, bold=False, color=C_DARKTX, align=None,
          space_before=0, space_after=4, font='Calibri', italic=False):
    p = doc.add_paragraph()
    if align is not None:
        p.alignment = align
    p.paragraph_format.space_before = Pt(space_before)
    p.paragraph_format.space_after = Pt(space_after)
    if text:
        run = p.add_run(text)
        run.font.size = Pt(size)
        run.font.bold = bold
        run.font.italic = italic
        run.font.name = font
        run.font.color.rgb = RGBColor.from_string(color)
    return p


def _section_title(doc, text, color=C_NAVY):
    """Alt çizgili bölüm başlığı."""
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(14)
    p.paragraph_format.space_after = Pt(8)
    run = p.add_run(text.upper())
    run.font.size = Pt(12)
    run.font.bold = True
    run.font.name = 'Calibri'
    run.font.color.rgb = RGBColor.from_string(color)
    # Alt kenarlık
    pPr = p._p.get_or_add_pPr()
    pBdr = OxmlElement('w:pBdr')
    bottom = OxmlElement('w:bottom')
    bottom.set(qn('w:val'), 'single')
    bottom.set(qn('w:sz'), '12')
    bottom.set(qn('w:space'), '4')
    bottom.set(qn('w:color'), color)
    pBdr.append(bottom)
    pPr.append(pBdr)
    # başlık her zaman ardından gelen içerikle aynı sayfada kalsın
    kn = OxmlElement('w:keepNext'); pPr.append(kn)
    return p


def _fmt(v, dec=0):
    try:
        return f"{float(v):,.{dec}f}".replace(',', '.')
    except Exception:
        return str(v)


def _dmy(date_str, offset_days=0):
    """'2026-08-11' -> '11.08.2026' (offset_days=-1 ile bir önceki gün)."""
    try:
        d = datetime.strptime(date_str, '%Y-%m-%d') + timedelta(days=offset_days)
        return d.strftime('%d.%m.%Y')
    except Exception:
        return date_str


def _page_break(doc):
    p = doc.add_paragraph()
    p.add_run().add_break(WD_BREAK.PAGE)


def _keep_with_next(paragraph):
    """Bu paragrafı bir sonraki içerikle aynı sayfada tut."""
    pPr = paragraph._p.get_or_add_pPr()
    kn = OxmlElement('w:keepNext')
    pPr.append(kn)
    kl = OxmlElement('w:keepLines')
    pPr.append(kl)


def _table_cant_split(table):
    """Tablo satırlarının sayfa sonunda bölünmesini engelle."""
    for row in table.rows:
        trPr = row._tr.get_or_add_trPr()
        cant = OxmlElement('w:cantSplit')
        trPr.append(cant)


# ── matplotlib grafikleri ───────────────────────────────────────────────
def _chart_section_bars(sections):
    """sections: [(label, pct, hexcolor), ...] → PNG bytes"""
    if not sections:
        return None
    labels = [s[0] for s in sections]
    vals   = [s[1] for s in sections]
    colors = ['#' + s[2] for s in sections]
    fig, ax = plt.subplots(figsize=(6.2, max(1.2, 0.55 * len(sections) + 0.4)), dpi=150)
    y = range(len(labels))
    ax.barh(y, [100] * len(labels), color='#EEF1F5', height=0.55, zorder=1)
    ax.barh(y, vals, color=colors, height=0.55, zorder=2)
    ax.set_yticks(list(y))
    ax.set_yticklabels(labels, fontsize=10)
    ax.set_xlim(0, 100)
    ax.invert_yaxis()
    for i, v in enumerate(vals):
        ax.text(min(v + 2, 96), i, f'%{v:.0f}', va='center', ha='left',
                fontsize=9, fontweight='bold', color='#374151')
    ax.set_xticks([])
    for sp in ('top', 'right', 'bottom', 'left'):
        ax.spines[sp].set_visible(False)
    ax.tick_params(length=0)
    fig.tight_layout(pad=0.4)
    buf = io.BytesIO()
    fig.savefig(buf, format='png', bbox_inches='tight', transparent=True)
    plt.close(fig)
    buf.seek(0)
    return buf


def _chart_donut(values, labels, colors, center_text=''):
    """Donut grafiği PNG bytes."""
    vals = [v for v in values if v > 0]
    if not vals:
        return None
    fig, ax = plt.subplots(figsize=(3.4, 3.4), dpi=150)
    keep = [(v, labels[i], '#' + colors[i]) for i, v in enumerate(values) if v > 0]
    wedges, _ = ax.pie(
        [k[0] for k in keep],
        colors=[k[2] for k in keep],
        startangle=90, counterclock=False,
        wedgeprops=dict(width=0.42, edgecolor='white', linewidth=2),
    )
    if center_text:
        ax.text(0, 0, center_text, ha='center', va='center',
                fontsize=15, fontweight='bold', color='#1A1A2E')
    ax.legend([k[1] for k in keep], loc='center', bbox_to_anchor=(0.5, -0.08),
              ncol=2, fontsize=8, frameon=False)
    ax.set_aspect('equal')
    fig.tight_layout(pad=0.2)
    buf = io.BytesIO()
    fig.savefig(buf, format='png', bbox_inches='tight', transparent=True)
    plt.close(fig)
    buf.seek(0)
    return buf




ITEM_COLORS = ['#3B82F6', '#10B981', '#F59E0B', '#8B5CF6', '#EF4444',
               '#0EA5E9', '#EC4899', '#14B8A6', '#A3A3A3']



# ── Bileşenler ──────────────────────────────────────────────────────────
def _kpi_row(doc, boxes):
    """boxes: [(value, label, hexcolor), ...] — aralarında ince boşlukla renkli kartlar."""
    n = len(boxes)
    ncols = 2 * n - 1  # kutu, boşluk, kutu, boşluk, ...
    table = doc.add_table(rows=1, cols=ncols)
    table.alignment = WD_TABLE_ALIGNMENT.CENTER
    _no_borders(table)
    box_w = Emu(int(Mm(168)) // n)
    gap_w = Emu(int(Mm(8)) // max(1, n - 1)) if n > 1 else Emu(0)
    for i, (val, label, color) in enumerate(boxes):
        cell = table.rows[0].cells[2 * i]
        cell.width = box_w
        cell.vertical_alignment = WD_CELL_VERTICAL_ALIGNMENT.CENTER
        _shade(cell, color)
        _set_cell_margins(cell, top=130, bottom=130, left=60, right=60)
        cell.text = ''
        pv = cell.paragraphs[0]
        pv.alignment = WD_ALIGN_PARAGRAPH.CENTER
        pv.paragraph_format.space_after = Pt(0)
        r = pv.add_run(str(val))
        r.font.size = Pt(20); r.font.bold = True
        r.font.name = 'Calibri'; r.font.color.rgb = RGBColor.from_string(C_WHITE)
        pl = cell.add_paragraph()
        pl.alignment = WD_ALIGN_PARAGRAPH.CENTER
        pl.paragraph_format.space_before = Pt(2)
        rl = pl.add_run(label)
        rl.font.size = Pt(8.5); rl.font.name = 'Calibri'
        rl.font.color.rgb = RGBColor.from_string(C_WHITE)
        # boşluk hücresi
        if i < n - 1:
            table.rows[0].cells[2 * i + 1].width = gap_w
    _table_cant_split(table)
    return table


def _meta_table(doc, rows):
    """rows: [(key, value), ...] iki sütunlu meta tablo."""
    table = doc.add_table(rows=len(rows), cols=2)
    _no_borders(table)
    for i, (k, v) in enumerate(rows):
        kc = table.rows[i].cells[0]
        vc = table.rows[i].cells[1]
        kc.width = Mm(48)
        vc.width = Mm(128)
        _cell(kc, k, size=10, color=C_GRAY)
        _cell(vc, v, size=10, bold=True, color=C_DARKTX)
    return table


# ── Veri toplama ────────────────────────────────────────────────────────
def _gather(conn, sid, date, report_row=None):
    site = conn.execute('SELECT * FROM sites WHERE id=?', (sid,)).fetchone()
    report = report_row if report_row is not None else conn.execute(
        'SELECT * FROM daily_reports WHERE site_id=? AND report_date=?', (sid, date)
    ).fetchone()

    # İlerleme bölümleri
    wi_rows = conn.execute(
        'SELECT * FROM work_items WHERE site_id=? ORDER BY section_id, sort_order, id', (sid,)
    ).fetchall()
    sections = {}
    for r in wi_rows:
        sec = r['section_id']
        sections.setdefault(sec, [])
        if r['item_type'] == 'checkbox':
            prog = 100.0 if (r['actual_qty'] or 0) >= 1 else 0.0
        elif (r['planned_qty'] or 0) > 0:
            prog = min(100.0, (r['actual_qty'] or 0) / r['planned_qty'] * 100)
        else:
            prog = 0.0
        sections[sec].append(prog)
    sec_progress = []
    for sec_id, (label, color) in SECTION_META.items():
        vals = sections.get(sec_id, [])
        pct = round(sum(vals) / len(vals), 1) if vals else 0.0
        sec_progress.append((label, pct, color))

    # BOM
    bom = conn.execute(
        '''SELECT COALESCE(SUM(planned_qty),0) p,
                  COALESCE((SELECT SUM(quantity) FROM shipments WHERE site_id=?),0) s
           FROM bom_items WHERE site_id=?''', (sid, sid)
    ).fetchone()
    bom_pct = round(min(100, (bom['s'] or 0) / bom['p'] * 100), 1) if (bom['p'] or 0) > 0 else 0

    # Genel kurulum %
    all_progs = [p for vals in sections.values() for p in vals]
    work_pct = round(sum(all_progs) / len(all_progs), 1) if all_progs else 0

    # Saha ekipmanı (o gün çalışan makineler)
    equip = conn.execute(
        '''SELECT c.name AS cat_name, COUNT(*) AS cnt
           FROM makine_asset_days d
           JOIN makine_assets a ON a.id = d.asset_id
           JOIN makine_categories c ON c.id = a.category_id
           WHERE d.site_id=? AND d.date=? AND d.status='worked' AND a.active=1
           GROUP BY a.category_id ORDER BY c.name''', (sid, date)
    ).fetchall()

    # Harcamalar
    expenses = conn.execute(
        '''SELECT m.amount, m.description, c.name AS cat_name
           FROM muhasebe_entries m
           LEFT JOIN muhasebe_categories c ON c.id = m.category_id
           WHERE m.site_id=? AND m.date=? ORDER BY m.id''', (sid, date)
    ).fetchall()

    # Tutanaklar
    tutanaklar = conn.execute(
        '''SELECT yazi_no, company, subject, decision FROM tutanak_entries
           WHERE site_id=? AND date=? ORDER BY id''', (sid, date)
    ).fetchall()

    # Beton (o gün + kümülatif)
    beton = conn.execute(
        '''SELECT COALESCE(SUM(m3),0) m3, COUNT(*) cnt
           FROM beton_entries WHERE site_id=? AND date=?''', (sid, date)
    ).fetchone()
    beton_total = conn.execute(
        'SELECT COALESCE(SUM(m3),0) m3 FROM beton_entries WHERE site_id=? AND date<=?',
        (sid, date)
    ).fetchone()

    # İş gücü (o gün) — detaylı personel günleri varsa onu, yoksa puantaj_entries
    workers_today = 0
    workers_by_firm = []
    try:
        prow = conn.execute(
            '''SELECT COUNT(*) c FROM puantaj_person_days d
               JOIN puantaj_persons p ON p.id=d.person_id
               WHERE d.site_id=? AND d.date=? AND d.status IN ('worked','holiday_worked','weekend_worked','half_day') AND p.active=1''',
            (sid, date)
        ).fetchone()
        workers_today = prow['c'] if prow else 0
        if workers_today:
            fr = conn.execute(
                '''SELECT CASE WHEN p.entity_type='sub' THEN COALESCE(s.name,'Taşeron') ELSE 'Kendi Bünyemiz' END firm,
                          COUNT(*) c
                   FROM puantaj_person_days d
                   JOIN puantaj_persons p ON p.id=d.person_id
                   LEFT JOIN subcontractors s ON s.id=p.entity_id AND p.entity_type='sub'
                   WHERE d.site_id=? AND d.date=? AND d.status IN ('worked','holiday_worked','weekend_worked','half_day') AND p.active=1
                   GROUP BY firm ORDER BY c DESC''',
                (sid, date)
            ).fetchall()
            workers_by_firm = [(r['firm'], r['c']) for r in fr]
    except Exception:
        pass
    if not workers_today:
        # eski puantaj_entries fallback
        er = conn.execute(
            'SELECT COALESCE(SUM(count),0) c FROM puantaj_entries WHERE site_id=? AND date=?',
            (sid, date)
        ).fetchone()
        workers_today = int(er['c']) if er else 0

    # Makine (o gün çalışan)
    mrow = conn.execute(
        '''SELECT COUNT(*) c FROM makine_asset_days d
           JOIN makine_assets a ON a.id=d.asset_id
           WHERE d.site_id=? AND d.date=? AND d.status='worked' AND a.active=1''',
        (sid, date)
    ).fetchone()
    machines_today = mrow['c'] if mrow else 0

    month = date[:7]
    # Beton sınıfı dağılımı (rapor tarihine kadar dökülen toplam m³)
    beton_rows = conn.execute(
        '''SELECT COALESCE(NULLIF(TRIM(concrete_class),''),'Belirtilmemiş') AS cls,
                  COALESCE(SUM(m3),0) AS t
           FROM beton_entries WHERE site_id=? AND date <= ?
           GROUP BY cls HAVING t > 0 ORDER BY t DESC''', (sid, date)
    ).fetchall()
    beton_classes = [(r['cls'], r['t']) for r in beton_rows]
    # Günün özeti ve aksaklıklar (webdeki Özet sekmesinden)
    try:
        dn = conn.execute('SELECT summary FROM daily_summaries WHERE site_id=? AND date=?',
                          (sid, date)).fetchone()
        day_note = (dn['summary'] if dn else '') or ''
    except Exception:
        day_note = ''
    # Hangi sınıf nerede kullanıldı (sınıf → [(kullanım yeri, m³)])
    usage_rows = conn.execute(
        '''SELECT COALESCE(NULLIF(TRIM(concrete_class),''),'Belirtilmemiş') AS cls,
                  COALESCE(NULLIF(TRIM(kullanim),''),'Belirtilmemiş') AS yer,
                  COALESCE(SUM(m3),0) AS t
           FROM beton_entries WHERE site_id=? AND date <= ?
           GROUP BY cls, yer HAVING t > 0 ORDER BY cls, t DESC''', (sid, date)
    ).fetchall()
    beton_usage = {}
    for r in usage_rows:
        beton_usage.setdefault(r['cls'], []).append((r['yer'], r['t']))

    # Sevkiyat kategori bazında (planlanan vs gelen)
    cat_rows = conn.execute(
        '''SELECT COALESCE(NULLIF(category,''),'Diğer') cat,
                  COALESCE(SUM(planned_qty),0) planned
           FROM bom_items WHERE site_id=? GROUP BY cat''', (sid,)
    ).fetchall()
    bom_cats = []
    for r in cat_rows:
        shipped = conn.execute(
            '''SELECT COALESCE(SUM(s.quantity),0) q FROM shipments s
               JOIN bom_items b ON b.id=s.bom_item_id
               WHERE s.site_id=? AND COALESCE(NULLIF(b.category,''),'Diğer')=?''',
            (sid, r['cat'])
        ).fetchone()['q']
        planned = r['planned'] or 0
        pct = round(min(100, shipped / planned * 100), 1) if planned > 0 else 0
        bom_cats.append((r['cat'], pct, shipped, planned))

    import calendar as _cal
    try:
        yy, mm = int(month[:4]), int(month[5:7])
        dim = _cal.monthrange(yy, mm)[1]
    except Exception:
        dim = 31

    return {
        'site': site, 'report': report, 'sec_progress': sec_progress,
        'bom_pct': bom_pct, 'work_pct': work_pct,
        'equip': equip, 'expenses': expenses, 'tutanaklar': tutanaklar,
        'beton': beton, 'beton_total': beton_total,
        'workers_today': workers_today, 'workers_by_firm': workers_by_firm,
        'machines_today': machines_today,
        'beton_classes': beton_classes, 'beton_usage': beton_usage,
        'day_note': day_note, 'days_in_month': dim,
        'bom_cats': bom_cats, 'month': month,
    }


def _weather_icon_path(weather_kind, get_weather_icon_path_fn):
    if not weather_kind:
        return None
    try:
        return get_weather_icon_path_fn(weather_kind)
    except Exception:
        return None


# ── Detaylı (isim isim) günlük modül render'ları ────────────────────────
PUAN_ST = {'worked': 'Çalıştı', 'half_day': 'Yarım Gün', 'paid_leave': 'Ücretli İzin', 'annual_leave': 'Yıllık İzin',
           'unpaid_leave': 'Ücretsiz İzin', 'sick': 'Raporlu', 'absent': 'Gelmedi',
           'holiday_worked': 'Resmi Tatil Çalıştı',
           'weekend_worked': 'Haftasonu - Çalıştı', 'weekend_off': 'Haftasonu - Çalışmadı'}
MAK_ST = {'worked': 'Çalıştı', 'idle': 'Çalışmadı', 'broken': 'Arızalı',
          'maintenance': 'Bakım', 'waiting': 'Bekleme'}
PRESENT = ('worked', 'holiday_worked', 'weekend_worked', 'half_day')


def _fit_photo_mm(blob, max_w=150.0, max_h=170.0):
    """Fotoğrafı en-boy oranını koruyarak sayfaya sığan mm ölçüsüne indir."""
    try:
        from PIL import Image
        with Image.open(io.BytesIO(blob)) as im:
            pw, ph = im.size
        if pw <= 0 or ph <= 0:
            return max_w, max_w * 0.66
        ratio = ph / pw
        w = max_w
        h = w * ratio
        if h > max_h:
            h = max_h
            w = h / ratio
        return w, h
    except Exception:
        return max_w, max_w * 0.66


def _none(doc, text):
    _para(doc, text, size=9.5, color=C_GRAY, italic=True, space_before=2, space_after=6)


def _data_table(doc, headers, rows, widths, aligns=None, total_row=None, size=9.5):
    """Başlık satırı lacivert; gövde; opsiyonel toplam satırı."""
    n = len(headers)
    nrows = 1 + len(rows) + (1 if total_row else 0)
    t = doc.add_table(rows=nrows, cols=n)
    _thin_borders(t)
    for j, h in enumerate(headers):
        _shade(t.rows[0].cells[j], C_NAVY)
        t.rows[0].cells[j].width = Mm(widths[j])
        _cell(t.rows[0].cells[j], h, size=min(9, size), bold=True, color=C_WHITE,
              align=(aligns[j] if aligns else None))
    for i, row in enumerate(rows, start=1):
        for j, val in enumerate(row):
            t.rows[i].cells[j].width = Mm(widths[j])
            _cell(t.rows[i].cells[j], '' if val is None else str(val), size=size,
                  align=(aligns[j] if aligns else None))
    if total_row:
        r = t.rows[nrows - 1]
        for j, val in enumerate(total_row):
            _shade(r.cells[j], C_LIGHT)
            _cell(r.cells[j], '' if val is None else str(val), size=size, bold=True,
                  color=C_NAVY, align=(aligns[j] if aligns else None))
    _table_cant_split(t)
    return t


def _firm_name(conn, sid, entity_type, entity_id):
    if entity_type == 'sub':
        r = conn.execute('SELECT name FROM subcontractors WHERE id=?', (entity_id,)).fetchone()
        return r['name'] if r else 'Taşeron'
    return 'Kendi Bünyemiz'


MONTAJ_BOLUM_ADI = {'insaat': 'İnşaat İşleri', 'elektrik': 'Elektrik İşleri'}


def _montaj_yuzdeleri(conn, sid, satirlar):
    """(bölüm yüzdeleri, genel yüzde) — rapor tarihi itibarıyla, pursantaja göre.

    Bölüm içi: Σ(ilerleme × pursantaj) / Σ(pursantaj); pursantaj girilmemişse
    kalemlerin düz ortalaması. Bölümler arası: bölüm ağırlıkları (yoksa eşit).
    Kural app.py'deki montaj_ilerleme ile aynıdır; buradaki fark, ilerlemenin
    rapor tarihine kadar olan üretimden hesaplanmasıdır.
    """
    def ilerleme(r):
        if r['item_type'] == 'checkbox':
            return 100.0 if (r['actual_qty'] or 0) >= 1 else 0.0
        planned = r['planned_qty'] or 0
        yapilan = (r['onceki'] or 0) + (r['today'] or 0)
        return min(100.0, yapilan / planned * 100) if planned > 0 else 0.0

    bolumler = {}
    for r in satirlar:
        bolumler.setdefault(r['section_id'], []).append(r)
    yuzde = {}
    for sec, kalemler in bolumler.items():
        toplam_w = sum(k['weight'] or 0 for k in kalemler)
        if toplam_w > 0:
            yuzde[sec] = round(min(100.0, sum(ilerleme(k) * (k['weight'] or 0) for k in kalemler) / toplam_w), 1)
        else:
            yuzde[sec] = round(sum(ilerleme(k) for k in kalemler) / len(kalemler), 1)
    try:
        bw = {r['section_id']: (r['weight'] or 0) for r in conn.execute(
            'SELECT section_id, weight FROM work_section_weights WHERE site_id=?', (sid,))}
    except Exception:
        bw = {}
    kullanilan = ({sec: bw.get(sec, 0) for sec in yuzde} if any(bw.get(sec) for sec in yuzde)
                  else {sec: 1.0 for sec in yuzde})
    toplam = sum(kullanilan.values())
    genel = round(sum(yuzde[s] * kullanilan[s] for s in yuzde) / toplam, 1) if toplam else 0.0
    return yuzde, genel, kullanilan


def _render_tasks(doc, conn, sid, date):
    # Rapor tarihine göre "o güne kadar" ve "o gün" ayrı ayrı hesaplanır;
    # rapor tarihinden SONRAKİ kayıtlar bu rapora sızmaz.
    rows = conn.execute(
        '''SELECT w.id, w.item_name, w.item_type, w.planned_qty, w.actual_qty, w.section_id,
                  COALESCE(w.weight,0) AS weight,
                  COALESCE((SELECT SUM(quantity) FROM production_log
                            WHERE work_item_id=w.id AND date=?),0) today,
                  COALESCE((SELECT SUM(quantity) FROM production_log
                            WHERE work_item_id=w.id AND date<?),0) onceki
           FROM work_items w WHERE w.site_id=? ORDER BY w.section_id, w.sort_order, w.id''',
        (date, date, sid)
    ).fetchall()
    todays = [r for r in rows if (r['today'] or 0) > 0]
    if todays:
        body = []
        for r in todays:
            planned = r['planned_qty'] or 0
            actual = (r['onceki'] or 0) + (r['today'] or 0)   # rapor tarihi itibarıyla
            pct = round(min(100, actual / planned * 100)) if planned > 0 else 0
            body.append([r['item_name'], _fmt(r['today'], 0), _fmt(actual, 0),
                         _fmt(planned, 0) if planned else '—', f"%{pct}" if planned else '—'])
        _data_table(doc, ['İş Kalemi', 'Bugün', 'Toplam', 'Planlanan', 'İlerleme'],
                    body, [78, 24, 26, 28, 22],
                    aligns=[None, WD_ALIGN_PARAGRAPH.CENTER, WD_ALIGN_PARAGRAPH.CENTER,
                            WD_ALIGN_PARAGRAPH.CENTER, WD_ALIGN_PARAGRAPH.CENTER])
    else:
        _none(doc, 'Bu tarihte imalat girişi yapılmamış.')

    # ── Genel ilerleme (o gün giriş olmasa da her zaman gösterilir) ──
    overall = [r for r in rows if (r['planned_qty'] or 0) > 0 or (r['actual_qty'] or 0) > 0]
    if not overall:
        return
    hp = _para(doc, 'Genel İlerleme', size=10, bold=True, color=C_NAVY,
               space_before=8, space_after=3)
    _keep_with_next(hp)
    pursantaj_var = any((r['weight'] or 0) > 0 for r in overall)
    body = []
    for r in overall:
        pur = [f"%{_fmt(r['weight'], 0) if (r['weight'] or 0) % 1 == 0 else _fmt(r['weight'], 1)}"
               if (r['weight'] or 0) > 0 else '—'] if pursantaj_var else []
        # Onay kutulu kalemler production_log'a yazılmaz; durumu ayrı gösterilir
        if r['item_type'] == 'checkbox':
            done = (r['actual_qty'] or 0) >= 1
            body.append([r['item_name']] + pur + ['—', '—', '—', '—',
                         'Tamamlandı' if done else 'Bekliyor'])
            continue
        planned = r['planned_qty'] or 0
        onceki = r['onceki'] or 0
        today = r['today'] or 0
        actual = onceki + today                     # rapor tarihi itibarıyla
        remaining = max(0.0, planned - actual) if planned else 0
        pct = round(min(100, actual / planned * 100)) if planned > 0 else 0
        body.append([r['item_name']] + pur + [_fmt(onceki, 0), _fmt(today, 0),
                     _fmt(planned, 0) if planned else '—',
                     _fmt(remaining, 0) if planned else '—',
                     f"%{pct}" if planned else '—'])
    basliklar = (['İş Kalemi'] + (['Pursantaj'] if pursantaj_var else [])
                 + [f"{_dmy(date, -1)}'e kadar", _dmy(date), 'Planlanan', 'Kalan', 'İlerleme'])
    genislik = [46, 18, 28, 24, 22, 20, 18] if pursantaj_var else [54, 30, 26, 24, 22, 20]
    hizalar = ([None] + ([WD_ALIGN_PARAGRAPH.CENTER] if pursantaj_var else [])
               + [WD_ALIGN_PARAGRAPH.RIGHT, WD_ALIGN_PARAGRAPH.RIGHT, WD_ALIGN_PARAGRAPH.RIGHT,
                  WD_ALIGN_PARAGRAPH.RIGHT, WD_ALIGN_PARAGRAPH.CENTER])
    _data_table(doc, basliklar, body, genislik, aligns=hizalar)

    # Bölüm ve genel ilerleme — pursantaja göre. Tablo yalnız planı/üretimi
    # olan kalemleri listeler; yüzde hesabı bütün kalemler üzerinden yapılır
    # ki uygulamadaki sayıyla aynı olsun.
    yuzde, genel, bolum_w = _montaj_yuzdeleri(conn, sid, rows)
    if yuzde:
        parcalar = []
        for sec, deger in yuzde.items():
            ad = MONTAJ_BOLUM_ADI.get(sec, sec.title())
            pay = bolum_w.get(sec)
            ek = f" (pursantaj %{_fmt(pay, 0)})" if any(bolum_w.get(s) for s in yuzde) and pay else ''
            parcalar.append(f"{ad}: %{_fmt(deger, 1)}{ek}")
        _para(doc, ' · '.join(parcalar) + f" · Montaj geneli: %{_fmt(genel, 1)}",
              size=9, color=C_DARKTX, space_before=4, space_after=2)


def _render_shipments(doc, conn, sid, date):
    ships = conn.execute(
        '''SELECT s.shipment_no, s.waybill_no, s.plate, s.quantity, s.quantity_ton,
                  b.material_name, b.unit, b.part_code
           FROM shipments s JOIN bom_items b ON b.id=s.bom_item_id
           WHERE s.site_id=? AND s.date=? ORDER BY s.shipment_no, s.id''',
        (sid, date)
    ).fetchall()
    if not ships:
        _none(doc, 'Bu tarihte sevkiyat kaydı yok.')
        _render_shipments_cumulative(doc, conn, sid, date)
        return
    groups = {}
    for s in ships:
        key = s['shipment_no'] or 0
        groups.setdefault(key, {'waybill': s['waybill_no'], 'plate': s['plate'], 'items': []})
        groups[key]['items'].append(s)
    for no in sorted(groups.keys()):
        g = groups[no]
        head = f"{no}. Sevkiyat" if no else "Sevkiyat"
        bits = []
        if g['waybill']:
            bits.append(f"İrsaliye: {g['waybill']}")
        if g['plate']:
            bits.append(f"Plaka: {g['plate']}")
        sub = head + ("  ·  " + "  ·  ".join(bits) if bits else "")
        hp = _para(doc, sub, size=10, bold=True, color=C_NAVY, space_before=6, space_after=3)
        _keep_with_next(hp)
        body = []
        for it in g['items']:
            qty = it['quantity'] or 0
            ton = it['quantity_ton'] or 0
            code = (it['part_code'] + ' · ') if it['part_code'] else ''
            body.append([code + (it['material_name'] or '—'),
                         f"{_fmt(qty, 0)} {it['unit'] or 'adet'}",
                         f"{_fmt(ton, 3)} ton" if ton else '—'])
        _data_table(doc, ['Malzeme', 'Miktar', 'Ağırlık'], body, [110, 36, 30],
                    aligns=[None, WD_ALIGN_PARAGRAPH.RIGHT, WD_ALIGN_PARAGRAPH.RIGHT])
    _render_shipments_cumulative(doc, conn, sid, date)


def _render_shipments_cumulative(doc, conn, sid, date):
    """O güne kadar sahaya gelen tüm malzemeler — kategori kategori.
    O gün sevkiyat olmasa bile rapora girer."""
    # Sıra kullanıcıdan: önce kategori sırası, sonra kategori içi kalem sırası.
    # (Sevkiyat ekranındaki "Sırala" ile aynı veriyi kullanır.)
    try:
        kat_sira = {r[0]: r[1] for r in conn.execute(
            'SELECT category, sira FROM bom_kategori_sira WHERE site_id=?', (sid,))}
    except Exception:
        kat_sira = {}
    try:
        rows = conn.execute(
            '''SELECT b.id, b.category, b.part_code, b.material_name, b.unit, b.planned_qty,
                      COALESCE(b.sort_order, 0) AS sort_order,
                      COALESCE((SELECT SUM(s.quantity) FROM shipments s
                                WHERE s.bom_item_id = b.id AND s.date < ?), 0) AS onceki,
                      COALESCE((SELECT SUM(s.quantity) FROM shipments s
                                WHERE s.bom_item_id = b.id AND s.date = ?), 0) AS bugun
               FROM bom_items b WHERE b.site_id=?''', (date, date, sid)
        ).fetchall()
    except Exception:          # sort_order sütunu yoksa (eski veritabanı)
        rows = conn.execute(
            '''SELECT b.id, b.category, b.part_code, b.material_name, b.unit, b.planned_qty, 0 AS sort_order,
                      COALESCE((SELECT SUM(s.quantity) FROM shipments s
                                WHERE s.bom_item_id = b.id AND s.date < ?), 0) AS onceki,
                      COALESCE((SELECT SUM(s.quantity) FROM shipments s
                                WHERE s.bom_item_id = b.id AND s.date = ?), 0) AS bugun
               FROM bom_items b WHERE b.site_id=?''', (date, date, sid)
        ).fetchall()
    rows = sorted(rows, key=lambda r: (kat_sira.get(r['category'] or 'Diğer', 10_000),
                                       r['category'] or 'Diğer',
                                       r['sort_order'] or 0, r['id']))
    rows = [r for r in rows
            if (r['planned_qty'] or 0) > 0 or (r['onceki'] or 0) > 0 or (r['bugun'] or 0) > 0]
    if not rows:
        return

    hp = _para(doc, 'Sahaya Gelen Malzemeler', size=10, bold=True,
               color=C_NAVY, space_before=8, space_after=3)
    _keep_with_next(hp)

    cats = {}
    for r in rows:
        cats.setdefault(r['category'] or 'Diğer', []).append(r)

    # Malzeme adı geniş, sayısal sütunlar dar; parça kodu ayrı sütunda
    headers = ['Kod', 'Malzeme', f"{_dmy(date, -1)}'e\nkadar", _dmy(date),
               'Planlanan', 'Kalan', 'Oran']
    widths = [23, 61, 21, 20, 20, 18, 13]      # toplam 176 mm (yazım alanı)
    aligns = [None, None, WD_ALIGN_PARAGRAPH.RIGHT, WD_ALIGN_PARAGRAPH.RIGHT,
              WD_ALIGN_PARAGRAPH.RIGHT, WD_ALIGN_PARAGRAPH.RIGHT, WD_ALIGN_PARAGRAPH.CENTER]
    for cat, items in cats.items():
        cp = _para(doc, cat, size=9.5, bold=True, color=C_BLUE, space_before=5, space_after=2)
        _keep_with_next(cp)
        body = []
        for r in items:
            plan = r['planned_qty'] or 0
            onceki = r['onceki'] or 0
            bugun = r['bugun'] or 0
            gelen = onceki + bugun
            kalan = max(0.0, plan - gelen) if plan else 0
            pct = round(min(100, gelen / plan * 100)) if plan > 0 else 0
            body.append([r['part_code'] or '—', r['material_name'] or '—',
                         _fmt(onceki, 0), _fmt(bugun, 0),
                         _fmt(plan, 0) if plan else '—',
                         _fmt(kalan, 0) if plan else '—', f"%{pct}" if plan else '—'])
        _data_table(doc, headers, body, widths, aligns=aligns, size=8.5)


def _render_finance(doc, conn, sid, date):
    try:
        pays = conn.execute(
            '''SELECT fp.payment_type, fp.amount, fp.subcontractor_id,
                      s.name AS sub_name
               FROM finance_payments fp
               LEFT JOIN subcontractors s ON s.id=fp.subcontractor_id
               WHERE fp.site_id=? AND fp.date=? ORDER BY fp.id''',
            (sid, date)
        ).fetchall()
    except Exception:
        pays = []
    if not pays:
        _none(doc, 'Bu tarihte finans hareketi yok.')
        return
    body = []
    trec = tpay = 0
    for p in pays:
        is_rec = p['payment_type'] == 'received'
        amt = p['amount'] or 0
        if is_rec:
            trec += amt
        else:
            tpay += amt
        body.append(['Tahsilat' if is_rec else 'Ödeme',
                     p['sub_name'] or ('İşveren' if is_rec else '—'),
                     f"${_fmt(amt, 2)}"])
    _data_table(doc, ['Tür', 'Taraf', 'Tutar'], body, [40, 96, 40],
                aligns=[None, None, WD_ALIGN_PARAGRAPH.RIGHT],
                total_row=['Net', f"Tahsilat ${_fmt(trec, 0)} · Ödeme ${_fmt(tpay, 0)}",
                           f"${_fmt(trec - tpay, 2)}"])


def _render_puantaj(doc, conn, sid, date):
    people = conn.execute(
        '''SELECT p.full_name, p.role, p.entity_type, p.entity_id, c.name AS catname,
                  d.status, d.overtime_hours
           FROM puantaj_person_days d
           JOIN puantaj_persons p ON p.id=d.person_id
           LEFT JOIN puantaj_categories c ON c.id=p.category_id
           WHERE d.site_id=? AND d.date=? AND p.active=1
           ORDER BY p.entity_type, p.entity_id, p.full_name''',
        (sid, date)
    ).fetchall()
    present = [p for p in people if p['status'] in PRESENT]
    if not present and not people:
        _none(doc, 'Bu tarihte personel girişi yok.')
        return
    body = []
    for p in (people or []):
        firm = _firm_name(conn, sid, p['entity_type'], p['entity_id'])
        ot = p['overtime_hours'] or 0
        body.append([p['full_name'], firm, p['catname'] or p['role'] or '—',
                     PUAN_ST.get(p['status'], p['status'] or '—'),
                     f"{_fmt(ot, 1)} sa" if ot else '—'])
    _data_table(doc, ['Ad-Soyad', 'Firma', 'Görev', 'Durum', 'F.Mesai'],
                body, [56, 44, 34, 30, 18],
                aligns=[None, None, None, None, WD_ALIGN_PARAGRAPH.CENTER])


def _render_makine(doc, conn, sid, date):
    mach = conn.execute(
        '''SELECT a.name, a.plate, a.operator_name, c.name AS catname,
                  d.status, d.day_part, d.fuel_amount, a.fuel_unit, d.downtime_hours
           FROM makine_asset_days d
           JOIN makine_assets a ON a.id=d.asset_id
           LEFT JOIN makine_categories c ON c.id=a.category_id
           WHERE d.site_id=? AND d.date=? AND a.active=1
           ORDER BY c.name, a.name''',
        (sid, date)
    ).fetchall()
    if not mach:
        _none(doc, 'Bu tarihte makine kaydı yok.')
        return
    body = []
    for m in mach:
        st = MAK_ST.get(m['status'], m['status'] or '—')
        if m['status'] == 'worked' and m['day_part'] == 'half':
            st += ' (yarım gün)'
        fuel = f"{_fmt(m['fuel_amount'], 1)} {m['fuel_unit'] or 'L'}" if (m['fuel_amount'] or 0) else '—'
        dt = f"{_fmt(m['downtime_hours'], 1)} sa" if (m['downtime_hours'] or 0) else ''
        if dt:
            st += f" · arıza {dt}"
        body.append([m['name'], m['catname'] or '—', m['plate'] or '—',
                     m['operator_name'] or '—', st, fuel])
    _data_table(doc, ['Makine', 'Kategori', 'Plaka', 'Operatör', 'Durum', 'Yakıt'],
                body, [38, 30, 28, 32, 34, 20],
                aligns=[None, None, None, None, None, WD_ALIGN_PARAGRAPH.RIGHT])


def _render_beton(doc, conn, sid, date):
    rows = conn.execute(
        '''SELECT m3, ordered_m3, concrete_class, plant, requested_by, irsaliye_no,
                  plaka, slump_cm, slump_ok, sample_taken
           FROM beton_entries WHERE site_id=? AND date=? ORDER BY id''',
        (sid, date)
    ).fetchall()
    total_cum = conn.execute(
        'SELECT COALESCE(SUM(m3),0) m3 FROM beton_entries WHERE site_id=? AND date<=?',
        (sid, date)
    ).fetchone()['m3']
    if not rows:
        _none(doc, f'Bu tarihte beton dökümü yok. (Proje toplamı: {_fmt(total_cum, 1)} m³)')
        return
    body = []
    tday = 0
    for b in rows:
        tday += b['m3'] or 0
        slump = (f"{_fmt(b['slump_cm'], 0)} cm "
                 + ('✓' if b['slump_ok'] == 1 else ('✗' if b['slump_ok'] == 0 else ''))) \
                if b['slump_cm'] is not None else '—'
        body.append([b['concrete_class'] or '—', f"{_fmt(b['m3'], 1)}",
                     b['plant'] or '—', b['irsaliye_no'] or '—',
                     b['plaka'] or '—', slump,
                     'Alındı' if b['sample_taken'] else '—'])
    _data_table(doc, ['Sınıf', 'm³', 'Santral', 'İrsaliye', 'Plaka', 'Slump', 'Numune'],
                body, [22, 16, 30, 30, 26, 24, 22],
                aligns=[None, WD_ALIGN_PARAGRAPH.RIGHT, None, None, None, None, WD_ALIGN_PARAGRAPH.CENTER],
                total_row=['TOPLAM', _fmt(tday, 1), '', '', '', '', ''])
    _para(doc, f"Bu gün toplam {_fmt(tday, 1)} m³ döküldü · Proje başından beri toplam {_fmt(total_cum, 1)} m³.",
          size=9, color=C_GRAY, space_before=3)


def _render_muhasebe(doc, conn, sid, date):
    rows = conn.execute(
        '''SELECT m.amount, m.description, c.name AS cat_name
           FROM muhasebe_entries m
           LEFT JOIN muhasebe_categories c ON c.id=m.category_id
           WHERE m.site_id=? AND m.date=? ORDER BY m.id''', (sid, date)
    ).fetchall()
    if not rows:
        _none(doc, 'Bu tarihte harcama kaydı yok.')
        return
    body = []
    total = 0
    for e in rows:
        total += e['amount'] or 0
        body.append([e['description'] or '—', e['cat_name'] or '—', f"{_fmt(e['amount'], 2)} ₺"])
    _data_table(doc, ['Açıklama', 'Kategori', 'Tutar'], body, [96, 46, 34],
                aligns=[None, None, WD_ALIGN_PARAGRAPH.RIGHT],
                total_row=['TOPLAM', '', f"{_fmt(total, 2)} ₺"])


def _fmt_miktar(v):
    """Tam sayıda ondalık yok; kesirde Türkçe biçim (1.243,5). _fmt(v, 1)
    binlik ve ondalığı ikisini de noktayla yazıyordu: '1.243.0'."""
    v = float(v or 0)
    if abs(v - round(v)) < 1e-9:
        return _fmt(v, 0)
    return f"{v:,.3f}".rstrip('0').rstrip('.').replace(',', ' ').replace('.', ',').replace(' ', '.')


def _render_depo(doc, conn, sid, date):
    # Sevkiyatla gelenler Sevkiyat bölümünde; burada depo hareketleri
    # (giriş, çıkış, transfer). Kalan stok o günün sonundaki stoktur ve
    # sevkiyat kalemlerinde sevkiyatla geleni de içerir.
    rows = conn.execute(
        '''SELECT di.id AS item_id, COALESCE(b.material_name, di.name) AS name,
                  COALESCE(b.unit, di.unit) AS unit, b.id AS bom_id,
                  dt.quantity, dt.receipt_no, dt.notes, dt.karsi_site_id, dt.karsi_tur, s.name AS karsi
           FROM depo_transactions dt JOIN depo_items di ON di.id=dt.item_id
           LEFT JOIN bom_items b ON b.id=di.bom_item_id AND b.site_id=di.site_id
           LEFT JOIN sites s ON s.id=dt.karsi_site_id
           WHERE dt.site_id=? AND dt.date=? ORDER BY name, dt.id''', (sid, date)
    ).fetchall()
    if not rows:
        _none(doc, 'Bu tarihte depo hareketi yok.')
        return
    body = []
    for r in rows:
        q = r['quantity'] or 0
        giris = _fmt_miktar(q) if q > 0 else '—'
        cikis = _fmt_miktar(abs(q)) if q < 0 else '—'
        stock = conn.execute(
            'SELECT COALESCE(SUM(quantity),0) s FROM depo_transactions WHERE item_id=? AND date<=?',
            (r['item_id'], date)
        ).fetchone()['s']
        if r['bom_id']:
            stock += conn.execute(
                'SELECT COALESCE(SUM(quantity),0) s FROM shipments WHERE bom_item_id=? AND date<=?',
                (r['bom_id'], date)).fetchone()['s']
        unit = r['unit'] or ''
        aciklama = []
        if r['karsi_tur'] == 'fabrika':
            aciklama.append('→ Fabrika Depo (iade)')
        elif r['karsi_site_id']:
            aciklama.append(f"{'→' if q < 0 else '←'} {r['karsi'] or 'Başka saha'} (transfer)")
        if r['notes']:
            aciklama.append(r['notes'])
        if r['receipt_no']:
            aciklama.append(f"Fiş: {r['receipt_no']}")
        body.append([r['name'], f"{giris} {unit}".strip() if giris != '—' else '—',
                     f"{cikis} {unit}".strip() if cikis != '—' else '—',
                     ' · '.join(aciklama) or '—', f"{_fmt_miktar(stock)} {unit}".strip()])
    _data_table(doc, ['Malzeme', 'Giriş', 'Çıkış', 'Açıklama / Fiş No', 'Kalan Stok'],
                body, [46, 24, 24, 52, 30],
                aligns=[None, WD_ALIGN_PARAGRAPH.RIGHT, WD_ALIGN_PARAGRAPH.RIGHT, None, WD_ALIGN_PARAGRAPH.RIGHT])


def _render_extra_works(doc, conn, sid, date):
    type_lbl = {'profil_delme': 'Profil Delme', 'profil_kesme': 'Profil Kesme',
                'galvaniz_sprey': 'Galvaniz Sprey/Boya', 'sokulen_ayak': 'Sökülen Kolon',
                'delgi_geri_donus': 'Delgi Geri Dönüş', 'tekrar_cakim': 'Tekrar Çakım',
                'tekrar_beton': 'Tekrar Beton'}
    rows = conn.execute(
        'SELECT work_type, application_qty, manpower_days, notes FROM extra_works WHERE site_id=? AND date=? ORDER BY id',
        (sid, date)
    ).fetchall()
    if not rows:
        _none(doc, 'Bu tarihte ekstra iş kaydı yok.')
        return
    body = [[type_lbl.get(r['work_type'], r['work_type']),
             _fmt(r['application_qty'], 1) if (r['application_qty'] or 0) else '—',
             _fmt(r['manpower_days'], 1) if (r['manpower_days'] or 0) else '—',
             r['notes'] or '—'] for r in rows]
    _data_table(doc, ['İş', 'Uygulama', 'Yevmiye', 'Not'], body, [44, 26, 26, 80],
                aligns=[None, WD_ALIGN_PARAGRAPH.CENTER, WD_ALIGN_PARAGRAPH.CENTER, None])


def _render_tutanak(doc, conn, sid, date):
    rows = conn.execute(
        'SELECT yazi_no, company, subject, decision FROM tutanak_entries WHERE site_id=? AND date=? ORDER BY id',
        (sid, date)
    ).fetchall()
    if not rows:
        _none(doc, 'Bu tarihte tutanak yok.')
        return
    for t in rows:
        head = ((t['yazi_no'] + '  ·  ') if t['yazi_no'] else '') + (t['company'] or '—')
        hp = _para(doc, head, size=10, bold=True, color=C_NAVY, space_before=6, space_after=2)
        _keep_with_next(hp)
        if t['subject']:
            _para(doc, 'Konu: ' + t['subject'], size=9.5, color=C_DARKTX, space_after=1)
        if t['decision']:
            _para(doc, 'Karar: ' + t['decision'], size=9.5, color=C_GRAY, space_after=2)


def _render_issues(doc, conn, sid, date):
    pri_lbl = {'urgent': 'Çok Acil', 'high': 'Acil', 'normal': 'Önemli'}
    st_lbl = {'open': 'Açık', 'in_progress': 'Devam Ediyor', 'closed': 'Kapandı'}
    rows = conn.execute(
        '''SELECT priority, status, title, assignee, opened_date, target_date, closed_date
           FROM issues WHERE site_id=?
           ORDER BY CASE status WHEN 'open' THEN 1 WHEN 'in_progress' THEN 2 ELSE 3 END,
                    CASE priority WHEN 'urgent' THEN 1 WHEN 'high' THEN 2 ELSE 3 END, id DESC''',
        (sid,)
    ).fetchall()
    open_rows = [r for r in rows if r['status'] != 'closed']
    if not rows:
        _none(doc, 'Henüz konu kaydı yok.')
        return
    if open_rows:
        body = []
        for r in open_rows:
            overdue = (r['target_date'] and r['status'] != 'closed' and r['target_date'] < date)
            tgt = (r['target_date'] or '—') + (' ⚠ gecikti' if overdue else '')
            body.append([pri_lbl.get(r['priority'], r['priority']),
                         st_lbl.get(r['status'], r['status']),
                         r['title'], r['assignee'] or '—', tgt])
        _data_table(doc, ['Önem', 'Durum', 'Konu', 'Sorumlu', 'Hedef Tarih'],
                    body, [22, 26, 70, 30, 28],
                    aligns=[None, None, None, None, None])
    else:
        _none(doc, 'Açık konu yok — tüm konular kapanmış.')
    # o gün açılan / kapanan
    opened_today = [r['title'] for r in rows if r['opened_date'] == date]
    closed_today = [r['title'] for r in rows if r['closed_date'] == date]
    if opened_today:
        _para(doc, 'Bu tarihte açılan: ' + ', '.join(opened_today), size=9, color=C_GRAY, space_before=3)
    if closed_today:
        _para(doc, 'Bu tarihte kapanan: ' + ', '.join(closed_today), size=9, color=C_GREEN, space_before=1)


def _render_meetings(doc, conn, sid, date):
    todays = conn.execute(
        'SELECT * FROM meetings WHERE site_id=? AND date=? ORDER BY id', (sid, date)
    ).fetchall()
    if not todays:
        last = conn.execute(
            'SELECT * FROM meetings WHERE site_id=? AND date<=? ORDER BY date DESC, id DESC LIMIT 1',
            (sid, date)
        ).fetchone()
        if last:
            _none(doc, f"Bu tarihte toplantı yok. En son toplantı: {last['date']}"
                       + (f" — {last['title']}" if last['title'] else ''))
        else:
            _none(doc, 'Toplantı kaydı yok.')
        return
    for m in todays:
        head = (m['title'] or 'Toplantı')
        hp = _para(doc, head, size=10.5, bold=True, color=C_NAVY, space_before=6, space_after=1)
        _keep_with_next(hp)
        meta_bits = []
        if m['location']:
            meta_bits.append('Yer: ' + m['location'])
        if m['participants']:
            meta_bits.append('Katılımcılar: ' + m['participants'])
        if meta_bits:
            _para(doc, '  ·  '.join(meta_bits), size=9, color=C_GRAY, space_after=2)
        if m['summary']:
            _para(doc, m['summary'], size=9.5, color=C_DARKTX, space_after=2)
        notes = conn.execute(
            '''SELECT mn.note, i.title AS issue_title
               FROM meeting_notes mn LEFT JOIN issues i ON i.id=mn.issue_id
               WHERE mn.meeting_id=? ORDER BY mn.id''', (m['id'],)
        ).fetchall()
        for n in notes:
            prefix = (f"[{n['issue_title']}] " if n['issue_title'] else '')
            _para(doc, '• ' + prefix + (n['note'] or ''), size=9.5, color=C_DARKTX, space_after=1)


# ── HARİTA (kolon durumları) ────────────────────────────────────────────
# Harita modülü kolon bazında durum tutuyor; rapora hem o günün işi hem
# gün sonu durumu giriyor. Harita görseli burada Pillow ile çiziliyor:
# uygulamadaki renklerin kâğıt (beyaz zemin) karşılığı.
HARITA_SIRA = ['bekliyor', 'isaretlendi', 'delindi', 'hazir', 'betonlandi', 'tork_tup',
               'panel', 'revize']
HARITA_ETIKET = {'bekliyor': 'Bekliyor', 'isaretlendi': 'İşaretlendi', 'delindi': 'Delindi',
                 'hazir': 'Hazır', 'betonlandi': 'Betonlandı', 'tork_tup': 'Tork tüp',
                 'panel': 'Panel', 'revize': 'Revize'}
HARITA_RENK = {'bekliyor': '#CBD5E1', 'isaretlendi': '#A855F7', 'delindi': '#F59E0B', 'hazir': '#3B82F6',
               'betonlandi': '#10B981', 'tork_tup': '#0891B2', 'panel': '#65A30D',
               'revize': '#EF4444'}
# Aşama sırası: yalnız ileri geçişler "bugün yapılan iş" sayılır
HARITA_ASAMA = {'bekliyor': 0, 'isaretlendi': 1, 'delindi': 2, 'revize': 2, 'hazir': 3,
                'betonlandi': 4, 'tork_tup': 5, 'panel': 6}


def _harita_harf(i):
    s = ''
    i = max(0, i)
    while True:
        s = chr(65 + i % 26) + s
        i = i // 26 - 1
        if i < 0:
            return s


def _harita_satir_etiketi(bolgeler, x, y, yedek):
    """Kolon harfi: içinde bulunduğu section'ın (yoksa bloğun) üst satırına göre."""
    hedef = None
    for b in bolgeler:
        if not (b['x'] <= x < b['x'] + b['w'] and b['y'] <= y < b['y'] + b['h']):
            continue
        if (hedef is None or (b['tur'] == 'section' and hedef['tur'] != 'section')
                or (b['tur'] == hedef['tur'] and b['w'] * b['h'] < hedef['w'] * hedef['h'])):
            hedef = b
    if not hedef:
        return _harita_harf(yedek)
    i = y - hedef['y']
    ham = hedef['satir_etiketleri'] or ''
    liste = [p.strip() for p in ham.split(',')] if ham else []
    return liste[i] if i < len(liste) and liste[i] else _harita_harf(i)


def harita_atamalar(bolgeler, trackerlar):
    """Her tracker'ın blok ve section'ı. Kayıtlı atama varsa o geçerlidir;
    yoksa (eski haritalar) en üst kolonunun içinde bulunduğu en küçük bölgeden
    türetilir. Çapraz yerleşimde dikdörtgenler örtüştüğü için üyelik artık
    atamayla taşınıyor."""
    def ara(t, tur):
        en = None
        for b in bolgeler:
            if (b['tur'] == tur and b['x'] <= t['gx'] < b['x'] + b['w']
                    and b['y'] <= t['gy'] < b['y'] + b['h']
                    and (en is None or b['w'] * b['h'] < en['w'] * en['h'])):
                en = b
        return en['id'] if en else None

    gecerli = {b['id'] for b in bolgeler}
    for t in trackerlar:
        for alan, tur in (('blok_id', 'blok'), ('section_id', 'section')):
            if t.get(alan) == 0:            # bilerek atanmamış (0 = yok)
                t[alan] = None
            elif t.get(alan) not in gecerli:   # kayıt yok ya da bölge silinmiş
                t[alan] = ara(t, tur)
    return trackerlar


def harita_bolge(bolgeler, bid):
    return next((b for b in bolgeler if b['id'] == bid), None) if bid else None


def _harita_blok_bul(bolgeler, x, y):
    en = None
    for b in bolgeler:
        if (b['tur'] == 'blok' and b['x'] <= x < b['x'] + b['w'] and b['y'] <= y < b['y'] + b['h']
                and (en is None or b['w'] * b['h'] < en['w'] * en['h'])):
            en = b
    return en


def harita_sira_numaralari(bolgeler, trackerlar):
    """{tracker_id: 'n'} — sıra numarası düzenden türetilir.

    Her blokta 1'den başlar; blok içinde soldan sağa her dolu sütun bir
    sıradır. Aynı sütundaki trackerlar farklı section'da olsa da aynı sırayı
    paylaşır. Blok dışındakiler kendi aralarında numaralanır. Arayüzdeki
    haritaSiraNumarala ile aynı kural.
    """
    harita_atamalar(bolgeler, trackerlar)
    grup, sutunlar = {}, {}
    for t in trackerlar:
        a = t.get('blok_id')
        grup[t['id']] = a
        sutunlar.setdefault(a, set()).add(t['gx'])
    sira = {}
    for a, kume in sutunlar.items():
        for i, gx in enumerate(sorted(kume)):
            sira[(a, gx)] = str(i + 1)
    return {t['id']: sira[(grup[t['id']], t['gx'])] for t in trackerlar}


def harita_bolge_adi(bolgeler, t):
    """Tracker'ın 'Blok · Section' adı — sıra numarası blokta yeniden
    başladığı için kolon kimliği bloksuz belirsizdir."""
    adlar = [b['ad'] for b in (harita_bolge(bolgeler, t.get('blok_id')),
                               harita_bolge(bolgeler, t.get('section_id'))) if b]
    return ' · '.join(adlar) or '—'


def harita_kolon_harfi(bolgeler, t, sira):
    """Kolonun satır harfi: atandığı section'ın (yoksa bloğun) üst satırına göre."""
    b = harita_bolge(bolgeler, t.get('section_id')) or harita_bolge(bolgeler, t.get('blok_id'))
    if not b:
        return _harita_harf(sira)
    # Kademeli (çapraz) yerleşimde harfler her trackerda A'dan başlayabilir
    i = sira if (b.get('harf_kaynak') or 'bolge') == 'tracker' else t['gy'] + sira - b['y']
    liste = [x.strip() for x in (b['satir_etiketleri'] or '').split(',')] if b['satir_etiketleri'] else []
    return (liste[i] if 0 <= i < len(liste) and liste[i] else _harita_harf(i if i >= 0 else sira))


def harita_gun_ozeti(conn, sid, date):
    """(bolgeler, trackerlar, T, B, acik_revizeler)

    T: gün sonu durum sayıları, B: o gün yapılan geçişler.
    """
    bolgeler = [dict(r) for r in conn.execute(
        'SELECT * FROM harita_bolgeleri WHERE site_id=?', (sid,))]
    # Masa tipi başına panel sayısı (girilmemişse 0 → panel adedi hesaplanmaz)
    tip_panel = {r['id']: (r['panel_sayisi'] or 0) for r in conn.execute(
        'SELECT id, panel_sayisi FROM harita_tipleri WHERE site_id=?', (sid,))}
    trackerlar = [dict(r) for r in conn.execute(
        'SELECT * FROM harita_trackerlari WHERE site_id=? ORDER BY gx, gy', (sid,))]
    kmap = {}
    for k in conn.execute('SELECT id, tracker_id, sira, durum, revize_sayisi, revize_notu '
                          'FROM harita_kolonlari WHERE site_id=? ORDER BY tracker_id, sira', (sid,)):
        kmap.setdefault(k['tracker_id'], []).append(dict(k))
    for t in trackerlar:
        t['kolonlar'] = kmap.get(t['id'], [])
    numara = harita_sira_numaralari(bolgeler, trackerlar)
    for t in trackerlar:
        t['no'] = numara[t['id']]

    T = {d: 0 for d in HARITA_SIRA}
    # masa = tracker (sehpa). Panel bir masanın tamamına atılır; ilerlemesi
    # kolon değil masa sayısıyla okunur (panel sayısı kolon sayısına eşit değil).
    T.update(toplam=0, toplam_revize=0, revize_gormus=0,
             masa=len(trackerlar), panel_masa=0, panel_adet=0,
             panel_toplam=sum(tip_panel.get(t['tip_id'], 0) for t in trackerlar))
    for t in trackerlar:
        if t['kolonlar'] and all(k['durum'] == 'panel' for k in t['kolonlar']):
            T['panel_masa'] += 1
            T['panel_adet'] += tip_panel.get(t['tip_id'], 0)
        for k in t['kolonlar']:
            T['toplam'] += 1
            T[k['durum']] = T.get(k['durum'], 0) + 1
            T['toplam_revize'] += k['revize_sayisi'] or 0
            if k['revize_sayisi']:
                T['revize_gormus'] += 1

    # Aynı kolon gün içinde ileri-geri işaretlenebiliyor (düzeltme); iş sayısı
    # kolon bazında tekil tutulur, yoksa aynı kolon iki kez sayılırdı.
    B = {k: set() for k in ('isaretlendi', 'delgi_ilk', 'delgi_yeniden', 'hazir',
                            'betonlandi', 'tork_tup', 'panel', 'revize_yeni')}
    for op in conn.execute("SELECT durum, kolon_ids, onceki FROM harita_islemleri "
                           "WHERE site_id=? AND geri_alindi=0 AND substr(zaman,1,10)=?", (sid, date)):
        try:
            ids = json.loads(op['kolon_ids'] or '[]')
            onceki = json.loads(op['onceki'] or '{}')
        except ValueError:
            continue
        for kid in ids:
            eski = (onceki.get(str(kid)) or ['bekliyor'])[0]
            yeni = op['durum']
            if eski == yeni:
                continue
            if yeni == 'revize':
                kova = 'revize_yeni'
            elif yeni == 'delindi' and eski == 'revize':
                kova = 'delgi_yeniden'                       # rokçunun yeniden delgisi
            elif HARITA_ASAMA.get(yeni, 0) > HARITA_ASAMA.get(eski, 0):
                kova = 'delgi_ilk' if yeni == 'delindi' else yeni
            else:
                continue                                     # geri alma / düzeltme iş değildir
            B[kova].add(kid)

    # Bugün paneli tamamlanan masa: tüm kolonları panel ve bugün panel işareti almış
    bugun_panel = B['panel']
    bugun_biten = [t for t in trackerlar
                   if t['kolonlar'] and all(k['durum'] == 'panel' for k in t['kolonlar'])
                   and any(k['id'] in bugun_panel for k in t['kolonlar'])]
    panel_masa_bugun = len(bugun_biten)
    panel_adet_bugun = sum(tip_panel.get(t['tip_id'], 0) for t in bugun_biten)

    acik = []
    for t in trackerlar:
        for k in t['kolonlar']:
            if k['durum'] != 'revize':
                continue
            bolge = harita_bolge_adi(bolgeler, t)
            acik.append((f"{t['no'] or '?'}-{harita_kolon_harfi(bolgeler, t, k['sira'])}",
                         bolge, k['revize_sayisi'] or 0, k['revize_notu'] or '—'))
    sayilar = {k: len(v) for k, v in B.items()}
    sayilar['panel_masa'] = panel_masa_bugun
    sayilar['panel_adet'] = panel_adet_bugun
    return bolgeler, trackerlar, T, sayilar, acik


def _harita_font(px, kalin=True):
    yol = os.path.join(matplotlib.get_data_path(), 'fonts', 'ttf',
                       'DejaVuSans-Bold.ttf' if kalin else 'DejaVuSans.ttf')
    return ImageFont.truetype(yol, max(8, int(px)))


def _harita_kare(durum, px):
    """Kolon karesi — 4 kat çizilip küçültülerek kenarları yumuşatılır."""
    P = max(4, px) * 4
    im = Image.new('RGBA', (P, P), (0, 0, 0, 0))
    ImageDraw.Draw(im).rounded_rectangle(
        [P * 0.08, P * 0.08, P * 0.92, P * 0.92], radius=P * 0.12,
        fill=HARITA_RENK.get(durum, HARITA_RENK['bekliyor']))
    return im.resize((max(4, px), max(4, px)), Image.LANCZOS)


def harita_bolge_bantlari(bolgeler, trackerlar):
    """{bolge_id: {gx: [y0, y1]}} — şekli 'trackera_gore' olan bölgeler için
    atanmış trackerların doldurduğu sütun bantları (çapraz yerleşim)."""
    bant = {b['id']: {} for b in bolgeler if (b.get('sekil') or 'dikdortgen') == 'trackera_gore'}
    if not bant:
        return bant
    for t in trackerlar:
        n = len(t.get('kolonlar') or [])
        if not n:
            continue
        for bid in (t.get('blok_id'), t.get('section_id')):
            m = bant.get(bid) if bid else None
            if m is None:
                continue
            v = m.get(t['gx'])
            if v is None:
                m[t['gx']] = [t['gy'], t['gy'] + n - 1]
            else:
                v[0], v[1] = min(v[0], t['gy']), max(v[1], t['gy'] + n - 1)
    return {k: v for k, v in bant.items() if v}


def harita_bolge_kutusu(b, bantlar):
    """Bölgenin kapladığı kutu: şekli varsa bantların sınırı."""
    m = (bantlar or {}).get(b['id'])
    if not m:
        return b
    x0, x1 = min(m), max(m) + 1
    y0 = min(v[0] for v in m.values())
    y1 = max(v[1] for v in m.values()) + 1
    return dict(b, x=x0, y=y0, w=x1 - x0, h=y1 - y0)


def _harita_bant_ciz(d, X, Y, m, renk, kalinlik):
    """Sütun bantlarının birleşimi: yalnız dış kenarlar."""
    for gx, (y0, y1) in m.items():
        d.line([X(gx), Y(y0), X(gx + 1), Y(y0)], fill=renk, width=kalinlik)
        d.line([X(gx), Y(y1 + 1), X(gx + 1), Y(y1 + 1)], fill=renk, width=kalinlik)
        for komsu, x in ((m.get(gx - 1), gx), (m.get(gx + 1), gx + 1)):
            if komsu is None:
                d.line([X(x), Y(y0), X(x), Y(y1 + 1)], fill=renk, width=kalinlik)
                continue
            if y0 < komsu[0]:
                d.line([X(x), Y(y0), X(x), Y(min(y1 + 1, komsu[0]))], fill=renk, width=kalinlik)
            if y1 > komsu[1]:
                d.line([X(x), Y(max(y0, komsu[1] + 1)), X(x), Y(y1 + 1)], fill=renk, width=kalinlik)


def _harita_bolge_font(H):
    return _harita_font(max(14, H * 0.42))


def _harita_etiket_yerleri(bolgeler0, trackerlar, H, bantlar=None):
    """Bölge adlarının yeri (hücre birimi): {bolge_id: (x, y, w, h, hiza)}.

    Blok adı üst kenarın üstüne, section adı alt kenarın altına; o yer kolon,
    tracker numarası, satır harfi ya da başka bir adla çakışıyorsa bir satır
    öteye, kenar boyunca sağa, en son iç köşeye alınır. Arayüzdeki
    haritaEtiketYerleri ile aynı kural (blok ile section köşesi çakışınca
    adlar üst üste biniyordu).
    """
    bolgeler = [harita_bolge_kutusu(b, bantlar) for b in bolgeler0] if bantlar else bolgeler0
    font = _harita_bolge_font(H)
    no_var, harf_var = H >= 16, H >= 14
    dolu = set()
    for t in trackerlar:
        for k in t['kolonlar']:
            dolu.add((t['gx'], t['gy'] + k['sira']))
        if no_var:
            dolu.add((t['gx'], t['gy'] - 1))
    if harf_var:
        section_var = any(b['tur'] == 'section' for b in bolgeler)
        for b in bolgeler:
            if section_var and b['tur'] != 'section':
                continue
            for i in range(b['h']):
                dolu.add((b['x'] - 1, b['y'] + i))

    def bos(x, y, w, h):
        return all((x + i, y + j) not in dolu for i in range(w) for j in range(h))

    yerler = {}
    for b in sorted(bolgeler, key=lambda b: 0 if b['tur'] == 'blok' else 1):
        w = max(1, math.ceil((font.getlength(b['ad'] or '') + 8) / H))
        h = max(1, math.ceil((font.size + 2) / H))
        ust = lambda k: (b['x'], b['y'] - h - k, 'alt')           # noqa: E731
        alt = lambda k: (b['x'], b['y'] + b['h'] + k, 'ust')      # noqa: E731
        ic = [(b['x'], b['y'], 'ust'), (b['x'], b['y'] + b['h'] - h, 'alt')]

        def tara(yer):
            return [(b['x'] + dx, yer[1], yer[2]) for dx in range(1, min(80, b['w'] - w) + 1)]
        if b['tur'] == 'blok':
            aday = ([ust(0), ust(1), alt(0)] + tara(ust(0)) + tara(ust(1)) + tara(alt(0))
                    + ic + tara(ic[0]) + [alt(1), ust(2)])
            yedek = ust(1 if no_var else 0)
        else:
            aday = ([alt(0)] + tara(alt(0)) + ic + tara(ic[0]) + [ust(0)] + tara(ust(0))
                    + [alt(1), ust(1)] + tara(alt(1)) + tara(ust(1)))
            yedek = alt(0)
        x, y, hiza = next((a for a in aday if bos(a[0], a[1], w, h)), yedek)
        for i in range(w):
            for j in range(h):
                dolu.add((x + i, y + j))
        yerler[b['id']] = (x, y, w, h, hiza)
    return yerler


def _harita_png(bolgeler, trackerlar, T):
    """Gün sonu durum haritası. Büyük sahada hücre küçülür, görsel sayfaya sığar."""
    if not trackerlar:
        return None
    bantlar = harita_bolge_bantlari(bolgeler, trackerlar)
    kutular = [harita_bolge_kutusu(b, bantlar) for b in bolgeler]
    bolgeler_k = kutular
    x0 = min([b['x'] for b in bolgeler_k] + [t['gx'] for t in trackerlar]) - 1.2
    y0 = min([b['y'] for b in bolgeler_k] + [t['gy'] for t in trackerlar]) - 1.3
    x1 = max([b['x'] + b['w'] for b in bolgeler_k] + [t['gx'] + 1 for t in trackerlar]) + 0.5
    y1 = max([b['y'] + b['h'] for b in bolgeler_k] + [t['gy'] + len(t['kolonlar']) for t in trackerlar]) + 1.1

    def olcek(x0, y0, x1, y1):
        return int(max(5, min(56, 2000 / max(1.0, x1 - x0), 2400 / max(1.0, y1 - y0))))

    # Adların yeri hücre boyuna, hücre boyu da adlarla genişleyen sınıra bağlı:
    # iki tur yeterli (ikinci turda hücre ancak küçülür).
    H = olcek(x0, y0, x1, y1)
    for _tur in range(2):
        yerler = _harita_etiket_yerleri(bolgeler, trackerlar, H, bantlar)
        ex0 = min([x0] + [x - 0.2 for x, y, w, h, _ in yerler.values()])
        ey0 = min([y0] + [y - 0.2 for x, y, w, h, _ in yerler.values()])
        ex1 = max([x1] + [x + w + 0.2 for x, y, w, h, _ in yerler.values()])
        ey1 = max([y1] + [y + h + 0.2 for x, y, w, h, _ in yerler.values()])
        H2 = olcek(ex0, ey0, ex1, ey1)
        if H2 >= H:
            break
        H = H2
    x0, y0, x1, y1 = ex0, ey0, ex1, ey1
    genis, yuksek = max(1.0, x1 - x0), max(1.0, y1 - y0)

    lejant_satir, lejant_sutun = 44, 4
    lejant_yuk = 22 + lejant_satir * -(-(len(HARITA_SIRA) + 1) // lejant_sutun)
    W, Hh = int(genis * H), int(yuksek * H)
    im = Image.new('RGB', (W, Hh + lejant_yuk), 'white')
    d = ImageDraw.Draw(im)
    X = lambda gx: (gx - x0) * H          # noqa: E731
    Y = lambda gy: (gy - y0) * H          # noqa: E731

    if H >= 8:
        for gx in range(int(math.ceil(x0)), int(math.floor(x1)) + 1):
            d.line([X(gx), 0, X(gx), Hh], fill='#E5E7EB' if gx % 10 == 0 else '#F3F4F6',
                   width=2 if gx % 10 == 0 else 1)
        for gy in range(int(math.ceil(y0)), int(math.floor(y1)) + 1):
            d.line([0, Y(gy), W, Y(gy)], fill='#E5E7EB' if gy % 10 == 0 else '#F3F4F6',
                   width=2 if gy % 10 == 0 else 1)

    section_var = any(b['tur'] == 'section' for b in bolgeler)
    for b0 in bolgeler:
        blok = b0['tur'] == 'blok'
        renk = '#F59E0B' if blok else '#0EA5E9'
        kalin = 4 if blok else 3
        b = harita_bolge_kutusu(b0, bantlar)
        if b0['id'] in bantlar:
            _harita_bant_ciz(d, X, Y, bantlar[b0['id']], renk, kalin)
        else:
            d.rectangle([X(b['x']), Y(b['y']), X(b['x'] + b['w']), Y(b['y'] + b['h'])],
                        outline=renk, width=kalin)
        if H >= 14 and not (section_var and blok) and (b0.get('harf_kaynak') or 'bolge') != 'tracker':
            for i in range(b['h']):
                d.text((X(b['x']) - 6, Y(b['y'] + i + 0.5)),
                       _harita_satir_etiketi(bolgeler, b['x'], b['y'] + i, i),
                       font=_harita_font(H * 0.3, kalin=False), fill='#64748B', anchor='rm')

    kareler = {s: _harita_kare(s, H) for s in HARITA_SIRA}
    nokta = max(2, H * 0.13)
    for t in trackerlar:
        if H >= 16 and t['no']:
            d.text((X(t['gx'] + 0.5), Y(t['gy'] - 0.5)), str(t['no']),
                   font=_harita_font(H * 0.36), fill='#334155', anchor='mm')
        for k in t['kolonlar']:
            px, py = int(round(X(t['gx']))), int(round(Y(t['gy'] + k['sira'])))
            kare = kareler.get(k['durum'], kareler['bekliyor'])
            im.paste(kare, (px, py), kare)
            if k['revize_sayisi'] and k['durum'] != 'revize' and H >= 10:
                cx, cy = px + H * 0.8, py + H * 0.2
                d.ellipse([cx - nokta, cy - nokta, cx + nokta, cy + nokta],
                          fill='#EF4444', outline='white', width=2)

    # Bölge adları en son: kolonların ve numaraların üstüne binmesin
    font_bolge = _harita_bolge_font(H)
    for b in bolgeler:
        if b['id'] not in yerler:
            continue
        x, y, w, h, hiza = yerler[b['id']]
        renk = '#B45309' if b['tur'] == 'blok' else '#0369A1'
        if hiza == 'alt':
            d.text((X(x) + 4, Y(y + h) - 5), b['ad'] or '', font=font_bolge, fill=renk, anchor='ld')
        else:
            d.text((X(x) + 4, Y(y) + 5), b['ad'] or '', font=font_bolge, fill=renk, anchor='la')

    # Lejant
    d.line([0, Hh + 6, W, Hh + 6], fill='#E5E7EB', width=2)
    ogeler = [(s, f"{HARITA_ETIKET[s]}  {_fmt(T.get(s, 0), 0)}") for s in HARITA_SIRA]
    ogeler.append((None, f"Revize görmüş  {_fmt(T.get('revize_gormus', 0), 0)}"))
    sutun, ikon = lejant_sutun, 30
    gen = max(1, W // sutun)
    for i, (s, metin) in enumerate(ogeler):
        cx = (i % sutun) * gen + 10
        cy = Hh + 16 + (i // sutun) * lejant_satir
        if s:
            k = _harita_kare(s, ikon)
            im.paste(k, (cx, cy), k)
        else:
            r = ikon * 0.25
            d.ellipse([cx + ikon / 2 - r, cy + ikon / 2 - r, cx + ikon / 2 + r, cy + ikon / 2 + r], fill='#EF4444')
        d.text((cx + ikon + 10, cy + ikon / 2), metin, font=_harita_font(22, kalin=False),
               fill='#1F2937', anchor='lm')

    cikti = io.BytesIO()
    im.save(cikti, 'PNG', dpi=(300, 300))
    cikti.seek(0)
    return cikti


def _harita_hucre_ikonu(cell, durum, mm=3.2):
    """Tablo satırının başına durum karesi koyar."""
    p = cell.paragraphs[0]
    akis = io.BytesIO()
    _harita_kare(durum, 96).save(akis, 'PNG')
    akis.seek(0)
    run = p.add_run()
    run.add_picture(akis, height=Mm(mm))
    bosluk = p.add_run('  ')
    yer = 1 if p._p.pPr is not None else 0
    p._p.remove(run._r); p._p.insert(yer, run._r)
    p._p.remove(bosluk._r); p._p.insert(yer + 1, bosluk._r)


def _render_harita(doc, conn, sid, date):
    bolgeler, trackerlar, T, B, acik = harita_gun_ozeti(conn, sid, date)
    if not trackerlar:
        _none(doc, 'Bu saha için harita henüz çizilmedi (Yönetim → Saha Haritası).')
        return
    delgi = B['delgi_ilk'] + B['delgi_yeniden']
    # Kutular dar sayfaya sığsın: zorunlu dördü hep durur, kalan ikisi bugün
    # iş olan aşamalardan seçilir (tork tüp / panel / yeni revize).
    zorunlu = [
        (_fmt(B['isaretlendi'], 0), 'İşaretleme', HARITA_RENK['isaretlendi'].lstrip('#')),
        (_fmt(delgi, 0), f"Delgi ({B['delgi_yeniden']} yeniden)" if B['delgi_yeniden'] else 'Delgi',
         HARITA_RENK['delindi'].lstrip('#')),
        (_fmt(B['betonlandi'], 0), 'Betonlama', HARITA_RENK['betonlandi'].lstrip('#')),
        (_fmt(T['hazir'], 0), 'Yarın betonlanabilir', HARITA_RENK['hazir'].lstrip('#')),
    ]
    secmeli = [(B['tork_tup'], (_fmt(B['tork_tup'], 0), 'Tork tüp', HARITA_RENK['tork_tup'].lstrip('#'))),
               (B['panel_masa'], ((_fmt(B['panel_adet'], 0), 'Panel (adet)') if T['panel_toplam']
                                  else (_fmt(B['panel_masa'], 0), 'Panel (masa)')) + (HARITA_RENK['panel'].lstrip('#'),)),
               (B['revize_yeni'], (_fmt(B['revize_yeni'], 0), 'Yeni revize', HARITA_RENK['revize'].lstrip('#')))]
    secili = [k for n, k in secmeli if n] or []
    if len(secili) < 2:
        secili += [k for n, k in secmeli if not n][:2 - len(secili)]
    _kpi_row(doc, zorunlu[:3] + secili[:2] + zorunlu[3:])

    toplam = T['toplam']
    isaretli = toplam - T['bekliyor']
    # Sonraki aşamadaki kolon öncekini de tamamlamıştır
    delinmis = T['delindi'] + T['hazir'] + T['betonlandi'] + T['tork_tup'] + T['panel'] + T['revize']
    hazirlanmis = T['hazir'] + T['betonlandi'] + T['tork_tup'] + T['panel']
    betonlanmis = T['betonlandi'] + T['tork_tup'] + T['panel']
    tork_tuplu = T['tork_tup'] + T['panel']
    satirlar = [
        ('isaretlendi', 'İşaretleme', _fmt(B['isaretlendi'], 0), isaretli, toplam),
        ('delindi', 'Delgi', (f"{_fmt(delgi, 0)} ({B['delgi_yeniden']} yeniden)"
                              if B['delgi_yeniden'] else _fmt(delgi, 0)), delinmis, toplam),
        ('hazir', 'Tripod / beton hazırlığı', _fmt(B['hazir'], 0), hazirlanmis, toplam),
        ('betonlandi', 'Betonlama', _fmt(B['betonlandi'], 0), betonlanmis, toplam),
        ('tork_tup', 'Tork tüp montajı', _fmt(B['tork_tup'], 0), tork_tuplu, toplam),
        # Panel masa (sehpa) cinsinden: kolonla aynı birimde değil
        ('panel', 'Panel montajı (masa)', _fmt(B['panel_masa'], 0), T['panel_masa'], T['masa']),
    ]
    if T['panel_toplam']:        # masa tipinde panel sayısı tanımlıysa adet de yazılır
        satirlar.append(('panel', 'Panel montajı (adet)', _fmt(B['panel_adet'], 0),
                         T['panel_adet'], T['panel_toplam']))
    govde = [[ad, bugun, _fmt(top, 0), _fmt(tum - top, 0),
              f"%{round(top / tum * 100) if tum else 0}"] for _d, ad, bugun, top, tum in satirlar]
    hp = _para(doc, 'Proje ilerlemesi', size=10, bold=True, color=C_NAVY, space_before=8, space_after=3)
    _keep_with_next(hp)
    t = _data_table(doc, ['İş kalemi', 'Bugün', 'Toplam', 'Kalan', 'İlerleme'], govde,
                    [62, 32, 26, 26, 30],
                    aligns=[None, WD_ALIGN_PARAGRAPH.RIGHT, WD_ALIGN_PARAGRAPH.RIGHT,
                            WD_ALIGN_PARAGRAPH.RIGHT, WD_ALIGN_PARAGRAPH.RIGHT])
    for i, (durum, *_r) in enumerate(satirlar, start=1):
        _harita_hucre_ikonu(t.rows[i].cells[0], durum)
    _para(doc, f"Tanımlı kolon {_fmt(toplam, 0)} · masa (sehpa) {_fmt(T['masa'], 0)}"
               + (f" · panel {_fmt(T['panel_toplam'], 0)}" if T['panel_toplam'] else '')
               + f" · Revize: bugün {B['revize_yeni']} yeni, "
               f"{B['delgi_yeniden']} kapandı (yeniden delindi) · açık {T['revize']} · "
               f"proje toplamı {_fmt(T['toplam_revize'], 0)}.",
          size=9, color=C_GRAY, space_before=3)

    if acik:
        hr = _para(doc, 'Açık revizeler', size=10, bold=True, color=C_NAVY, space_before=8, space_after=3)
        _keep_with_next(hr)
        gosterilen = acik[:12]
        tr2 = _data_table(doc, ['Kolon', 'Bölge', 'Revize', 'Not'],
                          [[k, b, str(n), (not_ or '—')[:70]] for k, b, n, not_ in gosterilen],
                          [30, 30, 18, 98],
                          aligns=[None, None, WD_ALIGN_PARAGRAPH.CENTER, None])
        for i in range(1, len(gosterilen) + 1):
            _harita_hucre_ikonu(tr2.rows[i].cells[0], 'revize')
        if len(acik) > len(gosterilen):
            _para(doc, f"… ve {len(acik) - len(gosterilen)} revize daha.", size=9, color=C_GRAY, space_before=2)

    gorsel = _harita_png(bolgeler, trackerlar, T)
    if gorsel:
        hm = _para(doc, 'Gün sonu durum haritası', size=10, bold=True, color=C_NAVY,
                   space_before=8, space_after=3)
        _keep_with_next(hm)
        pm = doc.add_paragraph()
        pm.alignment = WD_ALIGN_PARAGRAPH.CENTER
        pm.add_run().add_picture(gorsel, width=Mm(172))


_MODULE_RENDERERS = {
    'tasks': _render_tasks, 'shipments': _render_shipments, 'finance': _render_finance,
    'puantaj': _render_puantaj, 'makine': _render_makine, 'beton': _render_beton,
    'muhasebe': _render_muhasebe, 'depo': _render_depo, 'extra_works': _render_extra_works,
    'tutanak': _render_tutanak, 'issues': _render_issues, 'meetings': _render_meetings,
    'kolon': _render_harita,
}
_MODULE_TITLES = {
    'tasks': 'Montaj / İmalat', 'shipments': 'Sevkiyat', 'finance': 'Finans',
    'puantaj': 'Puantaj (Personel)', 'makine': 'Makine', 'beton': 'Beton',
    'muhasebe': 'Muhasebe (Harcamalar)', 'depo': 'Depo', 'extra_works': 'Ekstra İşler',
    'tutanak': 'Tutanaklar', 'issues': 'Konu Takibi', 'meetings': 'Toplantı Notları',
    'kolon': 'Harita',
}


# ── Ana üretici ─────────────────────────────────────────────────────────
def build_report_docx(conn, sid, date, module_summaries, get_weather_icon_path_fn=None, report_row=None,
                      title='', bom_pct=None):
    data = _gather(conn, sid, date, report_row=report_row)
    # Sevkiyat oranı app.py'deki ağırlıklı hesapla gelir (kategori ağırlıklı)
    if bom_pct is not None:
        data['bom_pct'] = bom_pct
    site = data['site']
    report = data['report']

    doc = Document()

    # Sayfa kenar boşlukları
    sec = doc.sections[0]
    sec.top_margin = Mm(16); sec.bottom_margin = Mm(16)
    sec.left_margin = Mm(17); sec.right_margin = Mm(17)

    # Varsayılan stil fontu
    style = doc.styles['Normal']
    style.font.name = 'Calibri'
    style.font.size = Pt(10)

    # Tarih biçimi
    try:
        dt = datetime.strptime(date, '%Y-%m-%d')
        date_label = f"{dt.day} {MONTHS_TR[dt.month-1]} {dt.year}"
    except Exception:
        date_label = date

    weather_kind = report['weather'] if report and report['weather'] else None
    weather_label = WEATHER_LABELS.get(weather_kind, '—') if weather_kind else 'Belirtilmedi'
    icon_path = _weather_icon_path(weather_kind, get_weather_icon_path_fn) if get_weather_icon_path_fn else None
    worked = bool(report['worked']) if report else False
    if report and worked:
        ws = report['work_start'] or ''
        we = report['work_end'] or ''
        saat = f"{ws} - {we}" if ws and we else (ws or we or 'Belirtilmedi')
    else:
        saat = '—'

    # ════════ KAPAK / BAŞLIK ════════
    # Marka satırı: logo + FieldReport / Vergo Enerji
    brand = doc.add_table(rows=1, cols=3)
    _no_borders(brand)
    bc = brand.rows[0].cells
    bc[0].width = Mm(16); bc[1].width = Mm(104); bc[2].width = Mm(56)
    for c in bc:
        c.vertical_alignment = WD_CELL_VERTICAL_ALIGNMENT.CENTER
    # logo
    bc[0].text = ''
    lp = bc[0].paragraphs[0]
    if os.path.exists(LOGO_PATH):
        try:
            lp.add_run().add_picture(LOGO_PATH, width=Mm(13))
        except Exception:
            pass
    _cell(bc[1], 'FieldReport', size=24, bold=True, color=C_NAVY)
    # sağ üst: Vergo kurumsal logosu (yoksa metne düşer)
    bc[2].text = ''
    vp = bc[2].paragraphs[0]
    vp.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    vp.paragraph_format.space_before = Pt(0)
    vp.paragraph_format.space_after = Pt(0)
    if os.path.exists(VERGO_LOGO_PATH):
        try:
            vp.add_run().add_picture(VERGO_LOGO_PATH, width=Mm(34))
        except Exception:
            _cell(bc[2], 'Vergo Enerji', size=11, bold=True, color=C_GRAY,
                  align=WD_ALIGN_PARAGRAPH.RIGHT)
    else:
        _cell(bc[2], 'Vergo Enerji', size=11, bold=True, color=C_GRAY,
              align=WD_ALIGN_PARAGRAPH.RIGHT)

    _para(doc, site['name'], size=22, bold=True, color=C_DARKTX,
          space_before=12, space_after=2)
    _para(doc, f"Günlük Saha Raporu  ·  {date_label}", size=12,
          color=C_BLUE, bold=True, space_after=(2 if title else 10))
    if title:
        _para(doc, title, size=12, bold=True, color=C_DARKTX, space_after=10)

    # Meta tablo (hava durumu burada DEĞİL — aşağıda ayrı şık satırda)
    try:
        _mgr = (site['site_manager'] or '').strip()
    except (KeyError, IndexError):
        _mgr = ''
    meta_rows = [
        ('Konum', site['location'] or '—'),
        ('Firma', site['company'] or '—'),
        ('Kapasite', f"{_fmt(site['capacity_mw'], 2)} MWp" if site['capacity_mw'] else '—'),
        ('Başlangıç', site['start_date'] or '—'),
        ('Çalışma Durumu', 'Çalışma Var' if worked else ('Çalışma Yok' if report else 'Rapor girilmemiş')),
        ('Çalışma Saatleri', saat),
    ]
    if _mgr:
        meta_rows.insert(2, ('Şantiye Şefi', _mgr))
    if not worked and report and report['no_work_reason']:
        meta_rows.append(('Sebep', report['no_work_reason']))
    _meta_table(doc, meta_rows)

    # Hava durumu — sağa hizalı küçük chip: ikon üstte, açıklama ikonun altında ortalı
    _para(doc, '', space_after=0)
    wt = doc.add_table(rows=2, cols=1)
    wt.alignment = WD_TABLE_ALIGNMENT.RIGHT
    _no_borders(wt)
    wt.columns[0].width = Mm(40)
    icon_cell = wt.rows[0].cells[0]
    icon_cell.width = Mm(40)
    icon_cell.text = ''
    ip = icon_cell.paragraphs[0]
    ip.alignment = WD_ALIGN_PARAGRAPH.CENTER
    ip.paragraph_format.space_after = Pt(0)
    if icon_path and os.path.exists(icon_path):
        try:
            ip.add_run().add_picture(icon_path, width=Mm(11))
        except Exception:
            pass
    lbl_cell = wt.rows[1].cells[0]
    lbl_cell.width = Mm(40)
    _cell(lbl_cell, weather_label, size=9.5, bold=True, color=C_DARKTX,
          align=WD_ALIGN_PARAGRAPH.CENTER)
    cap = lbl_cell.add_paragraph()
    cap.alignment = WD_ALIGN_PARAGRAPH.CENTER
    cap.paragraph_format.space_before = Pt(0)
    rc = cap.add_run('Hava Durumu')
    rc.font.size = Pt(7.5); rc.font.color.rgb = RGBColor.from_string(C_GRAY)

    # ── Kapak üzeri hero KPI (anında saha hissi) ──
    _para(doc, '', space_after=4)
    _kpi_row(doc, [
        (f"%{_fmt(data['work_pct'], 0)}",      'Kurulum & Montaj', C_BLUE),
        (f"%{_fmt(data['bom_pct'], 0)}",       'Sevkiyat',         '0EA5E9'),
        (str(data['workers_today']),            'Bugün Toplam Çalışan',        C_GREEN),
        (str(data['machines_today']),           'Bugün Toplam Çalışan Makine', C_PURPLE),
    ])

    # ── Günün özeti ve aksaklıklar (kapaktaki boşluğa) ──
    day_note = (data.get('day_note') or '').strip()
    if day_note:
        _para(doc, '', space_before=6, space_after=0)
        nt = doc.add_table(rows=2, cols=1)
        _no_borders(nt)
        head = nt.rows[0].cells[0]
        _shade(head, C_NAVY)
        _set_cell_margins(head, top=70, bottom=70, left=160, right=160)
        _cell(head, 'GÜNÜN ÖZETİ VE AKSAKLIKLAR', size=9, bold=True, color=C_WHITE)
        body = nt.rows[1].cells[0]
        _shade(body, C_LIGHT)
        _set_cell_margins(body, top=110, bottom=110, left=160, right=160)
        body.text = ''
        first = True
        for para_txt in [p.strip() for p in day_note.split('\n')]:
            if not para_txt:
                continue
            p = body.paragraphs[0] if first else body.add_paragraph()
            first = False
            p.paragraph_format.space_before = Pt(0)
            p.paragraph_format.space_after = Pt(3)
            run = p.add_run(para_txt)
            run.font.size = Pt(9.5)
            run.font.name = 'Calibri'
            run.font.color.rgb = RGBColor.from_string(C_DARKTX)

    # ════════ SAYFA 2: GENEL BAKIŞ (görsel) ════════
    _page_break(doc)
    _section_title(doc, 'Genel Bakış')

    # 1) Bölüm bazında montaj ilerleme grafiği
    chart = _chart_section_bars(data['sec_progress'])
    if chart:
        hp = _para(doc, 'Bölüm Bazında Montaj İlerlemesi', size=10.5, bold=True,
                   color=C_NAVY, space_before=4, space_after=4)
        _keep_with_next(hp)
        doc.add_picture(chart, width=Mm(155))

    # 2) Sevkiyat kategori ilerlemesi
    bom_cats = data.get('bom_cats') or []
    cat_bars = [(c[0], c[1], ['3B82F6','10B981','F59E0B','8B5CF6','EF4444','06B6D4'][i % 6])
                for i, c in enumerate(bom_cats) if (c[3] or 0) > 0]
    if cat_bars:
        ch2 = _chart_section_bars(cat_bars)
        if ch2:
            hp = _para(doc, 'Sevkiyat — Kategori Bazında Gelen Oranı', size=10.5, bold=True,
                       color=C_NAVY, space_before=10, space_after=4)
            _keep_with_next(hp)
            doc.add_picture(ch2, width=Mm(155))

    # 3) Beton sınıfı dağılımı (bugüne kadar dökülen m³)
    beton_classes = data.get('beton_classes') or []
    if beton_classes:
        toplam = sum(v for _c, v in beton_classes)
        labels = [f"{c} — {_fmt(v, 1)} m³ (%{round(v / toplam * 100) if toplam else 0})"
                  for c, v in beton_classes]
        colors = [ITEM_COLORS[i % len(ITEM_COLORS)].lstrip('#') for i in range(len(beton_classes))]
        ch3 = _chart_donut([v for _c, v in beton_classes], labels, colors,
                           center_text=f"{_fmt(toplam, 1)}\nm³")
        if ch3:
            hp = _para(doc, 'Beton Sınıfı Dağılımı — Bugüne Kadar', size=10.5, bold=True,
                       color=C_NAVY, space_before=10, space_after=4)
            _keep_with_next(hp)
            # Solda donut, sağda "hangi sınıf nerede kullanıldı"
            usage = data.get('beton_usage') or {}
            wrap = doc.add_table(rows=1, cols=2)
            _no_borders(wrap)
            lc, rc = wrap.rows[0].cells
            lc.width = Mm(96); rc.width = Mm(80)
            rc.vertical_alignment = WD_CELL_VERTICAL_ALIGNMENT.CENTER
            lc.text = ''
            lp = lc.paragraphs[0]
            lp.paragraph_format.space_after = Pt(0)
            lp.add_run().add_picture(ch3, width=Mm(92))

            rc.text = ''
            first = True
            _cell(rc, 'KULLANIM YERLERİ', size=8, bold=True, color=C_GRAY)
            first = False
            for i, (cls, _v) in enumerate(beton_classes):
                col = ITEM_COLORS[i % len(ITEM_COLORS)].lstrip('#')
                hp2 = rc.add_paragraph()
                hp2.paragraph_format.space_before = Pt(4)
                hp2.paragraph_format.space_after = Pt(1)
                run = hp2.add_run(cls)
                run.font.size = Pt(9); run.font.bold = True
                run.font.name = 'Calibri'
                run.font.color.rgb = RGBColor.from_string(col)
                for yer, m3 in usage.get(cls, []):
                    up = rc.add_paragraph()
                    up.paragraph_format.space_before = Pt(0)
                    up.paragraph_format.space_after = Pt(0)
                    ur = up.add_run(f"   • {yer} — {_fmt(m3, 1)} m³")
                    ur.font.size = Pt(8.5); ur.font.name = 'Calibri'
                    ur.font.color.rgb = RGBColor.from_string(C_DARKTX)

    # ════════ SAYFA 3+: GÜNÜN DETAYLARI (isim isim, somut) ════════
    module_names = [s.get('module') for s in (module_summaries or []) if s.get('module')]
    if not module_names:
        module_names = ['tasks', 'shipments', 'finance']
    seen = set(); ordered = []
    for m in module_names:
        if m not in seen and m in _MODULE_RENDERERS:
            seen.add(m); ordered.append(m)

    if ordered:
        _page_break(doc)
        _section_title(doc, 'Günün Detayları')
        for i, m in enumerate(ordered):
            mh = _para(doc, _MODULE_TITLES.get(m, m.title()), size=13, bold=True,
                       color=C_NAVY, space_before=(2 if i == 0 else 14), space_after=2)
            _keep_with_next(mh)
            # başlık altı ince mavi çizgi
            pPr = mh._p.get_or_add_pPr()
            pBdr = OxmlElement('w:pBdr')
            bt = OxmlElement('w:bottom')
            bt.set(qn('w:val'), 'single'); bt.set(qn('w:sz'), '6')
            bt.set(qn('w:space'), '3'); bt.set(qn('w:color'), C_BLUE)
            pBdr.append(bt); pPr.append(pBdr)
            try:
                _MODULE_RENDERERS[m](doc, conn, sid, date)
            except Exception as e:
                _none(doc, f"(Bu bölüm oluşturulurken hata: {e})")

    # ════════ SAHA FOTOĞRAFLARI ════════
    if 'fotograf' in module_names:
        try:
            photos = conn.execute(
                '''SELECT caption, photo, mime FROM site_photos
                   WHERE site_id=? AND date=? ORDER BY sort_order, id''', (sid, date)).fetchall()
        except Exception:
            photos = []
        photos = [p for p in photos if p['photo']]
        if photos:
            _page_break(doc)
            _section_title(doc, 'Saha Fotoğrafları')
            for idx, ph in enumerate(photos, start=1):
                try:
                    w_mm, h_mm = _fit_photo_mm(ph['photo'])
                    pic = doc.add_paragraph()
                    pic.alignment = WD_ALIGN_PARAGRAPH.CENTER
                    pic.paragraph_format.space_before = Pt(2)
                    pic.paragraph_format.space_after = Pt(2)
                    pic.add_run().add_picture(io.BytesIO(ph['photo']), width=Mm(w_mm), height=Mm(h_mm))
                    _keep_with_next(pic)
                except Exception:
                    continue
                cap = (ph['caption'] or '').strip()
                _para(doc, f"Şekil {idx}" + (f": {cap}" if cap else ''), size=9, color=C_GRAY,
                      italic=True, align=WD_ALIGN_PARAGRAPH.CENTER, space_after=12)

    # ════════ İMZALAR ════════
    _para(doc, '', space_before=18, space_after=0)
    _section_title(doc, 'Onaylayanlar')
    labels = ['İşveren', 'Yüklenici', 'Denetmen']
    sig = doc.add_table(rows=2, cols=len(labels))
    _no_borders(sig)
    for j, lbl in enumerate(labels):
        top = sig.rows[0].cells[j]
        top.width = Mm(58)
        _cell(top, '\n\n', size=10)  # imza boşluğu
        # üst hücreye alt kenarlık ekle (imza çizgisi)
        tcPr = top._tc.get_or_add_tcPr()
        borders = OxmlElement('w:tcBorders')
        bottom = OxmlElement('w:bottom')
        bottom.set(qn('w:val'), 'single')
        bottom.set(qn('w:sz'), '8')
        bottom.set(qn('w:color'), '9CA3AF')
        borders.append(bottom)
        tcPr.append(borders)
        bot = sig.rows[1].cells[j]
        _cell(bot, lbl, size=9, color=C_GRAY, align=WD_ALIGN_PARAGRAPH.CENTER)

    # ════════ ALT BİLGİ ════════
    now_str = datetime.now().strftime('%d.%m.%Y %H:%M')
    _para(doc, '', space_before=10, space_after=0)
    foot = doc.add_table(rows=1, cols=2)
    _no_borders(foot)
    fc = foot.rows[0].cells
    fc[0].width = Mm(88); fc[1].width = Mm(88)
    _cell(fc[0], f'Oluşturulma: {now_str}', size=8, color=C_GRAY, italic=True)
    _cell(fc[1], 'fieldreport.up.railway.app', size=8, color=C_GRAY,
          italic=True, align=WD_ALIGN_PARAGRAPH.RIGHT)

    # Çıktı
    buf = io.BytesIO()
    doc.save(buf)
    buf.seek(0)
    return buf.read()
