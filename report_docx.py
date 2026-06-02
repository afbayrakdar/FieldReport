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
import os
from datetime import datetime

from docx import Document
from docx.shared import Pt, RGBColor, Mm, Emu
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.enum.section import WD_SECTION
from docx.oxml.ns import qn
from docx.oxml import OxmlElement

import matplotlib
matplotlib.use('Agg')
import matplotlib.pyplot as plt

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
    'scada':    ('SCADA ve Test',   '10B981'),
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
    return p


def _fmt(v, dec=0):
    try:
        return f"{float(v):,.{dec}f}".replace(',', '.')
    except Exception:
        return str(v)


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


def _chart_daily_bars(daily_map, days_in_month, color='3B82F6', title=''):
    """daily_map: {gün:int -> değer} → günlük bar grafiği."""
    vals = [daily_map.get(d, 0) for d in range(1, days_in_month + 1)]
    if not any(vals):
        return None
    fig, ax = plt.subplots(figsize=(6.6, 2.0), dpi=150)
    ax.bar(range(1, days_in_month + 1), vals, color='#' + color, width=0.7)
    ax.set_xlim(0.3, days_in_month + 0.7)
    ax.set_xticks([1] + list(range(5, days_in_month + 1, 5)))
    ax.tick_params(labelsize=7, length=0)
    for sp in ('top', 'right'):
        ax.spines[sp].set_visible(False)
    ax.spines['left'].set_color('#D1D5DB')
    ax.spines['bottom'].set_color('#D1D5DB')
    ax.grid(axis='y', color='#EEF1F5', linewidth=0.8, zorder=0)
    fig.tight_layout(pad=0.3)
    buf = io.BytesIO()
    fig.savefig(buf, format='png', bbox_inches='tight', transparent=True)
    plt.close(fig)
    buf.seek(0)
    return buf


# ── Bileşenler ──────────────────────────────────────────────────────────
def _kpi_row(doc, boxes):
    """boxes: [(value, label, hexcolor), ...] — renkli kutular."""
    n = len(boxes)
    table = doc.add_table(rows=1, cols=n)
    table.alignment = WD_TABLE_ALIGNMENT.CENTER
    _no_borders(table)
    total_w = Mm(176)
    for i, (val, label, color) in enumerate(boxes):
        cell = table.rows[0].cells[i]
        cell.width = Emu(int(total_w) // n)
        _shade(cell, color)
        _set_cell_margins(cell, top=120, bottom=120, left=80, right=80)
        cell.text = ''
        pv = cell.paragraphs[0]
        pv.alignment = WD_ALIGN_PARAGRAPH.CENTER
        pv.paragraph_format.space_after = Pt(0)
        r = pv.add_run(str(val))
        r.font.size = Pt(22); r.font.bold = True
        r.font.name = 'Calibri'; r.font.color.rgb = RGBColor.from_string(C_WHITE)
        pl = cell.add_paragraph()
        pl.alignment = WD_ALIGN_PARAGRAPH.CENTER
        pl.paragraph_format.space_before = Pt(2)
        rl = pl.add_run(label)
        rl.font.size = Pt(8.5); rl.font.name = 'Calibri'
        rl.font.color.rgb = RGBColor.from_string(C_WHITE)
    # kutular arası boşluk için hücre kenar boşlukları (basit yaklaşım)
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
def _gather(conn, sid, date):
    site = conn.execute('SELECT * FROM sites WHERE id=?', (sid,)).fetchone()
    report = conn.execute(
        'SELECT * FROM daily_reports WHERE site_id=? AND report_date=?', (sid, date)
    ).fetchone()

    # İlerleme bölümleri
    wi_rows = conn.execute(
        'SELECT * FROM work_items WHERE site_id=? ORDER BY section_id, id', (sid,)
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

    # Beton (o gün)
    beton = conn.execute(
        '''SELECT COALESCE(SUM(m3),0) m3, COUNT(*) cnt
           FROM beton_entries WHERE site_id=? AND date=?''', (sid, date)
    ).fetchone()

    return {
        'site': site, 'report': report, 'sec_progress': sec_progress,
        'bom_pct': bom_pct, 'work_pct': work_pct,
        'equip': equip, 'expenses': expenses, 'tutanaklar': tutanaklar,
        'beton': beton,
    }


def _weather_icon_path(weather_kind, get_weather_icon_path_fn):
    if not weather_kind:
        return None
    try:
        return get_weather_icon_path_fn(weather_kind)
    except Exception:
        return None


# ── Ana üretici ─────────────────────────────────────────────────────────
def build_report_docx(conn, sid, date, module_summaries, get_weather_icon_path_fn=None):
    data = _gather(conn, sid, date)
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

    # ════════ KAPAK / BAŞLIK ════════
    # Marka satırı
    brand = doc.add_table(rows=1, cols=2)
    _no_borders(brand)
    bc = brand.rows[0].cells
    bc[0].width = Mm(120); bc[1].width = Mm(56)
    _cell(bc[0], 'FieldReport', size=26, bold=True, color=C_NAVY)
    _cell(bc[1], 'Vergo Enerji', size=11, bold=True, color=C_GRAY,
          align=WD_ALIGN_PARAGRAPH.RIGHT)

    _para(doc, site['name'], size=22, bold=True, color=C_DARKTX,
          space_before=10, space_after=2)
    _para(doc, f"Günlük Saha Raporu  ·  {date_label}", size=12,
          color=C_BLUE, bold=True, space_after=10)

    # Meta tablo
    weather_kind = report['weather'] if report and report['weather'] else None
    weather_label = WEATHER_LABELS.get(weather_kind, '—') if weather_kind else 'Belirtilmedi'
    worked = bool(report['worked']) if report else False
    if report and worked:
        ws = report['work_start'] or ''
        we = report['work_end'] or ''
        saat = f"{ws} - {we}" if ws and we else (ws or we or 'Belirtilmedi')
    else:
        saat = '—'

    meta_rows = [
        ('Konum', site['location'] or '—'),
        ('Firma', site['company'] or '—'),
        ('Kapasite', f"{_fmt(site['capacity_mw'], 2)} MWp" if site['capacity_mw'] else '—'),
        ('Başlangıç', site['start_date'] or '—'),
        ('Çalışma Durumu', 'Çalışma Var' if worked else ('Çalışma Yok' if report else 'Rapor girilmemiş')),
        ('Çalışma Saatleri', saat),
    ]
    if not worked and report and report['no_work_reason']:
        meta_rows.append(('Sebep', report['no_work_reason']))
    _meta_table(doc, meta_rows)

    # Hava durumu — ikon + etiket satırı
    _para(doc, '', space_after=2)
    wtable = doc.add_table(rows=1, cols=2)
    _no_borders(wtable)
    wc = wtable.rows[0].cells
    wc[0].width = Mm(48); wc[1].width = Mm(128)
    _cell(wc[0], 'Hava Durumu', size=10, color=C_GRAY)
    icon_path = _weather_icon_path(weather_kind, get_weather_icon_path_fn) if get_weather_icon_path_fn else None
    wc[1].text = ''
    wp = wc[1].paragraphs[0]
    if icon_path and os.path.exists(icon_path):
        try:
            run = wp.add_run()
            run.add_picture(icon_path, width=Mm(6))
            wp.add_run('  ')
        except Exception:
            pass
    wr = wp.add_run(weather_label)
    wr.font.size = Pt(10); wr.font.bold = True
    wr.font.color.rgb = RGBColor.from_string(C_DARKTX)

    # ════════ GENEL İLERLEME ════════
    _section_title(doc, 'Genel İlerleme')
    _kpi_row(doc, [
        (f"%{_fmt(data['work_pct'], 0)}", 'Kurulum & Montaj', C_BLUE),
        (f"%{_fmt(data['bom_pct'], 0)}",  'Sevkiyat',         '0EA5E9'),
        (f"{_fmt(data['beton']['m3'], 1)}", 'Bugün Beton (m³)', C_PURPLE),
    ])
    _para(doc, '', space_after=4)

    # Bölüm ilerleme grafiği
    chart = _chart_section_bars(data['sec_progress'])
    if chart:
        _para(doc, 'Bölüm Bazında Montaj İlerlemesi', size=10, bold=True,
              color=C_GRAY, space_before=6, space_after=4)
        doc.add_picture(chart, width=Mm(150))

    # ════════ MODÜL ÖZETLERİ ════════
    if module_summaries:
        _section_title(doc, 'Modül Özetleri')
        for summ in module_summaries:
            # Modül başlığı
            _para(doc, summ['label'], size=12, bold=True, color=C_NAVY,
                  space_before=8, space_after=4)
            # Bugün / Toplam iki kolonlu kart
            t = doc.add_table(rows=1, cols=2)
            _thin_borders(t)
            cells = t.rows[0].cells
            cells[0].width = Mm(88); cells[1].width = Mm(88)
            for cell, head_lbl, headline, caption, lines in (
                (cells[0], 'BUGÜN', summ['daily_headline'], summ['daily_caption'], summ['daily_lines']),
                (cells[1], 'TOPLAM', summ['total_headline'], summ['total_caption'], summ['total_lines']),
            ):
                _shade(cell, C_LIGHT)
                _set_cell_margins(cell, top=120, bottom=120, left=140, right=140)
                cell.text = ''
                ph = cell.paragraphs[0]
                ph.paragraph_format.space_after = Pt(2)
                rh = ph.add_run(head_lbl)
                rh.font.size = Pt(8); rh.font.bold = True
                rh.font.color.rgb = RGBColor.from_string(C_GRAY)
                pv = cell.add_paragraph()
                pv.paragraph_format.space_after = Pt(0)
                rv = pv.add_run(str(headline))
                rv.font.size = Pt(15); rv.font.bold = True
                rv.font.color.rgb = RGBColor.from_string(C_NAVY)
                pc = cell.add_paragraph()
                pc.paragraph_format.space_after = Pt(4)
                rc = pc.add_run(caption)
                rc.font.size = Pt(8.5); rc.font.color.rgb = RGBColor.from_string(C_GRAY)
                for ln in (lines or []):
                    pl = cell.add_paragraph()
                    pl.paragraph_format.space_after = Pt(1)
                    rl = pl.add_run('• ' + str(ln))
                    rl.font.size = Pt(9)
                    rl.font.color.rgb = RGBColor.from_string(C_DARKTX)
            _para(doc, '', space_after=2)

    # ════════ SAHA EKİPMANI ════════
    if data['equip']:
        _section_title(doc, 'Saha Ekipmanı')
        eq = doc.add_table(rows=len(data['equip']) + 1, cols=2)
        _thin_borders(eq)
        _shade(eq.rows[0].cells[0], C_NAVY)
        _shade(eq.rows[0].cells[1], C_NAVY)
        _cell(eq.rows[0].cells[0], 'Makine Türü', size=9.5, bold=True, color=C_WHITE)
        _cell(eq.rows[0].cells[1], 'Adet', size=9.5, bold=True, color=C_WHITE,
              align=WD_ALIGN_PARAGRAPH.CENTER)
        for i, r in enumerate(data['equip'], start=1):
            eq.rows[i].cells[0].width = Mm(140)
            eq.rows[i].cells[1].width = Mm(36)
            _cell(eq.rows[i].cells[0], r['cat_name'], size=10)
            _cell(eq.rows[i].cells[1], str(r['cnt']), size=10, bold=True,
                  align=WD_ALIGN_PARAGRAPH.CENTER)

    # ════════ HARCAMALAR ════════
    if data['expenses']:
        _section_title(doc, 'Harcamalar')
        ex = doc.add_table(rows=len(data['expenses']) + 2, cols=3)
        _thin_borders(ex)
        for j, h in enumerate(('Açıklama', 'Kategori', 'Tutar')):
            _shade(ex.rows[0].cells[j], C_NAVY)
            _cell(ex.rows[0].cells[j], h, size=9.5, bold=True, color=C_WHITE,
                  align=WD_ALIGN_PARAGRAPH.RIGHT if j == 2 else None)
        total = 0
        for i, e in enumerate(data['expenses'], start=1):
            ex.rows[i].cells[0].width = Mm(96)
            ex.rows[i].cells[1].width = Mm(46)
            ex.rows[i].cells[2].width = Mm(34)
            _cell(ex.rows[i].cells[0], e['description'] or '—', size=9.5)
            _cell(ex.rows[i].cells[1], e['cat_name'] or '—', size=9.5, color=C_GRAY)
            _cell(ex.rows[i].cells[2], f"{_fmt(e['amount'], 2)} ₺", size=9.5,
                  align=WD_ALIGN_PARAGRAPH.RIGHT)
            total += e['amount'] or 0
        last = ex.rows[len(data['expenses']) + 1]
        _shade(last.cells[0], C_LIGHT); _shade(last.cells[1], C_LIGHT); _shade(last.cells[2], C_LIGHT)
        _cell(last.cells[0], 'TOPLAM', size=9.5, bold=True)
        _cell(last.cells[1], '', size=9.5)
        _cell(last.cells[2], f"{_fmt(total, 2)} ₺", size=10, bold=True,
              color=C_NAVY, align=WD_ALIGN_PARAGRAPH.RIGHT)

    # ════════ TUTANAKLAR ════════
    if data['tutanaklar']:
        _section_title(doc, 'Tutanaklar')
        for t in data['tutanaklar']:
            head = ((t['yazi_no'] + '  ·  ') if t['yazi_no'] else '') + (t['company'] or '—')
            _para(doc, head, size=10, bold=True, color=C_NAVY, space_before=6, space_after=2)
            if t['subject']:
                _para(doc, 'Konu: ' + t['subject'], size=9.5, color=C_DARKTX, space_after=1)
            if t['decision']:
                _para(doc, 'Karar: ' + t['decision'], size=9.5, color=C_GRAY, space_after=2)

    # ════════ İMZALAR ════════
    _para(doc, '', space_before=18, space_after=0)
    _section_title(doc, 'Onaylayanlar')
    sig = doc.add_table(rows=2, cols=4)
    _no_borders(sig)
    labels = ['Taşeron', 'Yüklenici', 'İşveren', 'Denetçi']
    for j, lbl in enumerate(labels):
        top = sig.rows[0].cells[j]
        top.width = Mm(44)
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
