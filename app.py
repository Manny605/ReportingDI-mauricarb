from flask import Flask, jsonify, request, send_from_directory, send_file
import pandas as pd
from openpyxl import load_workbook
from datetime import datetime
import os
import io
import sys
import threading
import webbrowser

from reportlab.lib.pagesizes import A4, landscape
from reportlab.lib import colors
from reportlab.lib.units import cm
from reportlab.platypus import (SimpleDocTemplate, Table, TableStyle, Paragraph,
                                 Spacer, HRFlowable, PageBreak, KeepTogether)
from reportlab.lib.styles import getSampleStyleSheet, ParagraphStyle
from reportlab.lib.enums import TA_LEFT, TA_CENTER, TA_RIGHT
from reportlab.graphics.shapes import Drawing, Rect, String as GString

# ── Chemins compatibles script Python et exe PyInstaller ──────────────────
# EXE_DIR  : dossier de l'exe (ou du script) — données utilisateur (Excel)
# RES_DIR  : dossier des ressources embarquées (static) — extrait par PyInstaller
if getattr(sys, 'frozen', False):
    EXE_DIR = os.path.dirname(sys.executable)
    RES_DIR = sys._MEIPASS
else:
    EXE_DIR = os.path.dirname(os.path.abspath(__file__))
    RES_DIR = EXE_DIR

app = Flask(__name__, static_folder=os.path.join(RES_DIR, 'static'))

EXCEL_FILE = os.path.join(EXE_DIR, 'Fiche_de_Reclamation_Mauricarb.xlsx')
SHEET_NAME = 'Suivi de reclamations globale'
HEADER_ROW = 8  # row index (1-based) where headers are

COL_MAP = {
    'num':            1,
    'client':         2,
    'no':             3,
    'localisation':   4,
    'type_panne':     5,
    'criticite':      6,
    'date_signal':    7,
    'description':    8,
    'technicien':     9,
    'statut':        10,
    'date_resol':    11,
    'delai_heures':  12,
    'commentaires':  13,
}

def read_data():
    df = pd.read_excel(EXCEL_FILE, sheet_name=SHEET_NAME, header=HEADER_ROW - 1)
    df = df.dropna(subset=[df.columns[0]])
    df.columns = ['num','client','no','localisation','type_panne','criticite',
                  'date_signal','description','technicien','statut',
                  'date_resol','delai_heures','commentaires'] + list(df.columns[13:])

    df['date_signal'] = pd.to_datetime(df['date_signal'], errors='coerce')
    df['date_resol']  = pd.to_datetime(df['date_resol'],  errors='coerce')
    df['delai_heures'] = pd.to_numeric(df['delai_heures'], errors='coerce').fillna(0)
    df['num'] = pd.to_numeric(df['num'], errors='coerce')
    df = df.dropna(subset=['num'])

    return df

def df_to_records(df):
    records = []
    for _, r in df.iterrows():
        records.append({
            'num':          int(r['num']),
            'client':       str(r['client']) if pd.notna(r['client']) else '',
            'localisation': str(r['localisation']) if pd.notna(r['localisation']) else '',
            'type_panne':   str(r['type_panne']) if pd.notna(r['type_panne']) else '',
            'criticite':    str(r['criticite']) if pd.notna(r['criticite']) else '',
            'date_signal':  r['date_signal'].strftime('%Y-%m-%dT%H:%M') if pd.notna(r['date_signal']) else '',
            'description':  str(r['description']) if pd.notna(r['description']) else '',
            'technicien':   str(r['technicien']) if pd.notna(r['technicien']) else '',
            'statut':       str(r['statut']) if pd.notna(r['statut']) else '',
            'date_resol':   r['date_resol'].strftime('%Y-%m-%dT%H:%M') if pd.notna(r['date_resol']) else '',
            'delai_heures': round(float(r['delai_heures']), 1),
            'commentaires': str(r['commentaires']) if pd.notna(r['commentaires']) and r['commentaires'] != '' else '',
        })
    return records

@app.route('/')
def index():
    return send_from_directory('static', 'index.html')

@app.route('/api/stats')
def stats():
    df = read_data()
    total = len(df)
    cloturees = int((df['statut'] == 'Cloturée').sum())
    en_cours  = int((df['statut'] == 'En cours').sum())
    closed_df = df[df['statut'] == 'Cloturée']
    delai_moy = round(float(closed_df['delai_heures'].mean()), 1) if len(closed_df) else 0

    by_criticite = df['criticite'].value_counts().to_dict()
    by_type      = df['type_panne'].str.strip().value_counts().head(10).to_dict()
    by_loc       = df['localisation'].str.strip().str.title().value_counts().to_dict()
    by_tech      = df['technicien'].value_counts().to_dict()
    by_client    = df['client'].value_counts().head(10).to_dict()

    df['mois'] = df['date_signal'].dt.to_period('M').astype(str)
    by_month = df.groupby('mois').size().tail(12).to_dict()

    encours_by_crit = df[df['statut']=='En cours']['criticite'].value_counts().to_dict()

    return jsonify({
        'total': total,
        'cloturees': cloturees,
        'en_cours': en_cours,
        'delai_moyen': delai_moy,
        'by_criticite': by_criticite,
        'by_type': by_type,
        'by_loc': by_loc,
        'by_tech': by_tech,
        'by_client': by_client,
        'by_month': by_month,
        'encours_by_crit': encours_by_crit,
    })

@app.route('/api/reclamations')
def reclamations():
    df = read_data()
    page     = int(request.args.get('page', 1))
    per_page = int(request.args.get('per_page', 15))
    q        = request.args.get('q', '').lower().strip()
    statut   = request.args.get('statut', '')
    criticite= request.args.get('criticite', '')
    loc      = request.args.get('loc', '')

    if q:
        df = df[df['client'].str.lower().str.contains(q, na=False)]
    if statut:
        df = df[df['statut'] == statut]
    if criticite:
        df = df[df['criticite'] == criticite]
    if loc:
        df = df[df['localisation'].str.strip().str.title() == loc]

    df = df.sort_values(['date_signal', 'num'], ascending=[False, False])

    total = len(df)
    start = (page - 1) * per_page
    page_df = df.iloc[start:start + per_page]

    return jsonify({
        'total': total,
        'page': page,
        'per_page': per_page,
        'pages': (total + per_page - 1) // per_page,
        'records': df_to_records(page_df),
    })

@app.route('/api/reclamations', methods=['POST'])
def add_reclamation():
    data = request.json
    required = ['client','localisation','type_panne','criticite','date_signal','description']
    for f in required:
        if not data.get(f, '').strip():
            return jsonify({'error': f'Champ requis manquant: {f}'}), 400

    wb = load_workbook(EXCEL_FILE)
    ws = wb[SHEET_NAME]

    # Find last used row in the data table
    last_row = HEADER_ROW
    for row in ws.iter_rows(min_row=HEADER_ROW + 1, max_col=1):
        cell = row[0]
        if cell.value is not None:
            last_row = cell.row

    new_row = last_row + 1
    # Use sequential count to avoid inheriting bad num values
    new_num = len(read_data()) + 1

    def parse_dt(s):
        if not s:
            return None
        for fmt in ('%Y-%m-%dT%H:%M', '%Y-%m-%d'):
            try:
                return datetime.strptime(s, fmt)
            except ValueError:
                continue
        return None

    date_signal = parse_dt(data['date_signal'])
    date_resol  = parse_dt(data.get('date_resol', ''))

    ws.cell(row=new_row, column=COL_MAP['num']).value        = new_num
    ws.cell(row=new_row, column=COL_MAP['client']).value     = data['client'].strip()
    ws.cell(row=new_row, column=COL_MAP['localisation']).value = data['localisation'].strip()
    ws.cell(row=new_row, column=COL_MAP['type_panne']).value = data['type_panne'].strip()
    ws.cell(row=new_row, column=COL_MAP['criticite']).value  = data['criticite'].strip()
    ws.cell(row=new_row, column=COL_MAP['date_signal']).value = date_signal
    ws.cell(row=new_row, column=COL_MAP['description']).value = data['description'].strip()
    ws.cell(row=new_row, column=COL_MAP['technicien']).value = data.get('technicien', '').strip() or None
    ws.cell(row=new_row, column=COL_MAP['statut']).value     = data.get('statut', 'En cours')
    ws.cell(row=new_row, column=COL_MAP['date_resol']).value = date_resol
    ws.cell(row=new_row, column=COL_MAP['commentaires']).value = data.get('commentaires', '').strip() or None

    if date_resol and date_signal:
        diff_h = (date_resol - date_signal).total_seconds() / 3600
        ws.cell(row=new_row, column=COL_MAP['delai_heures']).value = round(diff_h, 1)
    else:
        ws.cell(row=new_row, column=COL_MAP['delai_heures']).value = 0

    wb.save(EXCEL_FILE)
    return jsonify({'success': True, 'num': new_num}), 201

def _find_excel_row(ws, num):
    """Return the Excel row number for a given réclamation num, or None."""
    for row in ws.iter_rows(min_row=HEADER_ROW + 1, max_col=1):
        if row[0].value is not None and int(row[0].value) == num:
            return row[0].row
    return None


@app.route('/api/reclamations/<int:num>', methods=['PUT'])
def update_reclamation(num):
    try:
        data = request.get_json(force=True, silent=True) or {}
        wb = load_workbook(EXCEL_FILE)
        ws = wb[SHEET_NAME]
        target = _find_excel_row(ws, num)
        if not target:
            return jsonify({'error': f'Réclamation N°{num} introuvable'}), 404

        def parse_dt(s):
            if not s: return None
            for fmt in ('%Y-%m-%dT%H:%M', '%Y-%m-%d'):
                try: return datetime.strptime(s, fmt)
                except ValueError: pass
            return None

        date_signal = parse_dt(data.get('date_signal', ''))
        date_resol  = parse_dt(data.get('date_resol', ''))

        ws.cell(target, COL_MAP['client']).value      = data.get('client', '').strip()
        ws.cell(target, COL_MAP['localisation']).value= data.get('localisation', '').strip()
        ws.cell(target, COL_MAP['type_panne']).value  = data.get('type_panne', '').strip()
        ws.cell(target, COL_MAP['criticite']).value   = data.get('criticite', '').strip()
        ws.cell(target, COL_MAP['date_signal']).value = date_signal
        ws.cell(target, COL_MAP['description']).value = data.get('description', '').strip()
        ws.cell(target, COL_MAP['technicien']).value  = data.get('technicien', '').strip() or None
        ws.cell(target, COL_MAP['statut']).value      = data.get('statut', 'En cours')
        ws.cell(target, COL_MAP['date_resol']).value  = date_resol
        ws.cell(target, COL_MAP['commentaires']).value= data.get('commentaires', '').strip() or None
        if date_resol and date_signal:
            ws.cell(target, COL_MAP['delai_heures']).value = round((date_resol - date_signal).total_seconds() / 3600, 1)
        else:
            ws.cell(target, COL_MAP['delai_heures']).value = 0

        wb.save(EXCEL_FILE)
        return jsonify({'ok': True})
    except Exception as e:
        return jsonify({'error': str(e)}), 500


@app.route('/api/reclamations/<int:num>', methods=['DELETE'])
def delete_reclamation(num):
    try:
        wb = load_workbook(EXCEL_FILE)
        ws = wb[SHEET_NAME]
        target = _find_excel_row(ws, num)
        if not target:
            return jsonify({'error': f'Réclamation N°{num} introuvable'}), 404
        ws.delete_rows(target)
        wb.save(EXCEL_FILE)
        return jsonify({'ok': True})
    except Exception as e:
        return jsonify({'error': str(e)}), 500


def apply_report_filters(df, args):
    """Apply all reporting filters to a dataframe."""
    date_debut  = args.get('date_debut', '').strip()
    date_fin    = args.get('date_fin', '').strip()
    statut      = args.get('statut', '').strip()
    criticite   = args.get('criticite', '').strip()
    localisation= args.get('localisation', '').strip()
    technicien  = args.get('technicien', '').strip()
    type_panne  = args.get('type_panne', '').strip()
    client      = args.get('client', '').strip().lower()

    if date_debut:
        d_debut = pd.to_datetime(date_debut, errors='coerce')
        if pd.notna(d_debut):
            df = df[df['date_signal'] >= d_debut.normalize()]
    if date_fin:
        d_fin = pd.to_datetime(date_fin, errors='coerce')
        if pd.notna(d_fin):
            df = df[df['date_signal'] < d_fin.normalize() + pd.Timedelta(days=1)]
    if statut:
        df = df[df['statut'] == statut]
    if criticite:
        df = df[df['criticite'] == criticite]
    if localisation:
        df = df[df['localisation'].str.strip().str.title() == localisation]
    if technicien:
        df = df[df['technicien'] == technicien]
    if type_panne:
        df = df[df['type_panne'].str.strip() == type_panne]
    if client:
        df = df[df['client'].str.lower().str.contains(client, na=False)]

    return df


def build_filter_summary(args):
    """Return a human-readable filter description."""
    parts = []
    if args.get('date_debut') or args.get('date_fin'):
        d, f = args.get('date_debut','—'), args.get('date_fin','—')
        parts.append(f"Période : {d} → {f}")
    for key, label in [('statut','Statut'),('criticite','Criticité'),('localisation','Localisation'),
                        ('technicien','Technicien'),('type_panne','Type de panne'),('client','Client')]:
        if args.get(key):
            parts.append(f"{label} : {args[key]}")
    return ' | '.join(parts) if parts else 'Aucun filtre appliqué'


def read_sheet_col(wb, sheet_name):
    """Read non-empty values from column A of a sheet (skipping header row 1)."""
    if sheet_name not in wb.sheetnames:
        return []
    return [
        str(row[0]).strip()
        for row in wb[sheet_name].iter_rows(min_row=2, values_only=True)
        if row[0] and str(row[0]).strip()
    ]


def read_referentiels():
    """Read reference lists from dedicated Excel sheets."""
    wb = load_workbook(EXCEL_FILE)
    return {
        'clients':      read_sheet_col(wb, 'Clients'),
        'types_panne':  read_sheet_col(wb, 'Types de panne'),
        'criticites':   read_sheet_col(wb, 'Criticités'),   # order preserved from sheet
        'techniciens':  read_sheet_col(wb, 'Techniciens'),
        'localisations':read_sheet_col(wb, 'Localisations'),
    }


@app.route('/api/referentiels')
def referentiels():
    """Expose reference lists read from Excel sheets."""
    return jsonify(read_referentiels())


@app.route('/api/reporting/options')
def reporting_options():
    """Return distinct values for filter dropdowns (delegates to referentiels)."""
    ref = read_referentiels()
    return jsonify({
        'techniciens': ref['techniciens'],
        'types_panne': ref['types_panne'],
    })


SHEET_MAP = {
    'clients':      'Clients',
    'types_panne':  'Types de panne',
    'criticites':   'Criticités',
    'techniciens':  'Techniciens',
    'localisations':'Localisations',
}


def _json_body():
    """Parse request JSON safely regardless of Content-Type header."""
    return request.get_json(force=True, silent=True) or {}


@app.route('/api/referentiels/<key>', methods=['POST'])
def add_referentiel_item(key):
    try:
        sheet_name = SHEET_MAP.get(key)
        if not sheet_name:
            return jsonify({'error': 'Clé invalide'}), 400
        value = _json_body().get('value', '').strip()
        if not value:
            return jsonify({'error': 'Valeur vide'}), 400

        wb = load_workbook(EXCEL_FILE)
        ws = wb[sheet_name]
        existing = [str(r[0]).strip() for r in ws.iter_rows(min_row=2, values_only=True) if r[0]]
        if any(v.lower() == value.lower() for v in existing):
            return jsonify({'error': 'Existe déjà'}), 409
        ws.append([value])
        wb.save(EXCEL_FILE)
        items = read_sheet_col(load_workbook(EXCEL_FILE), sheet_name)
        return jsonify({'ok': True, 'items': items})
    except Exception as e:
        return jsonify({'error': str(e)}), 500


@app.route('/api/referentiels/<key>', methods=['PUT'])
def update_referentiel_item(key):
    try:
        sheet_name = SHEET_MAP.get(key)
        if not sheet_name:
            return jsonify({'error': 'Clé invalide'}), 400
        body = _json_body()
        old_value = body.get('old_value', '').strip()
        new_value = body.get('new_value', '').strip()
        if not old_value or not new_value:
            return jsonify({'error': 'Valeur vide'}), 400

        wb = load_workbook(EXCEL_FILE)
        ws = wb[sheet_name]
        found = False
        for row in ws.iter_rows(min_row=2):
            if row[0].value and str(row[0].value).strip() == old_value:
                row[0].value = new_value
                found = True
                break
        if not found:
            return jsonify({'error': f'Valeur introuvable : {old_value}'}), 404
        wb.save(EXCEL_FILE)
        items = read_sheet_col(load_workbook(EXCEL_FILE), sheet_name)
        return jsonify({'ok': True, 'items': items})
    except Exception as e:
        return jsonify({'error': str(e)}), 500


@app.route('/api/referentiels/<key>', methods=['DELETE'])
def remove_referentiel_item(key):
    try:
        sheet_name = SHEET_MAP.get(key)
        if not sheet_name:
            return jsonify({'error': 'Clé invalide'}), 400
        value = _json_body().get('value', '').strip()
        if not value:
            return jsonify({'error': 'Valeur vide'}), 400

        wb = load_workbook(EXCEL_FILE)
        ws = wb[sheet_name]
        for row in ws.iter_rows(min_row=2):
            if row[0].value and str(row[0].value).strip() == value:
                ws.delete_rows(row[0].row)
                break
        wb.save(EXCEL_FILE)
        items = read_sheet_col(load_workbook(EXCEL_FILE), sheet_name)
        return jsonify({'ok': True, 'items': items})
    except Exception as e:
        return jsonify({'error': str(e)}), 500


@app.route('/api/reporting/preview')
def reporting_preview():
    """Return filtered stats + first 50 rows for preview."""
    df = read_data()
    df = apply_report_filters(df, request.args)

    total      = len(df)
    cloturees  = int((df['statut'] == 'Cloturée').sum())
    en_cours   = int((df['statut'] == 'En cours').sum())

    by_criticite = df['criticite'].value_counts().to_dict()
    by_type      = df['type_panne'].str.strip().value_counts().head(8).to_dict()
    by_loc       = df['localisation'].str.strip().str.title().value_counts().to_dict()

    preview = df_to_records(df.head(50))

    return jsonify({
        'total': total, 'cloturees': cloturees, 'en_cours': en_cours,
        'by_criticite': by_criticite, 'by_type': by_type, 'by_loc': by_loc,
        'preview': preview,
        'filter_summary': build_filter_summary(request.args),
    })



@app.route('/api/reporting/pdf')
def reporting_pdf():
    """PDF moderne 2 pages : p.1 résumé dashboard, p.2 tableau complet."""
    df = read_data()
    df = apply_report_filters(df, request.args)

    # ── Dimensions de page ──────────────────────────────────
    PAGE_W, PAGE_H = landscape(A4)  # 841.89 × 595.27 pt
    HDR_H  = 62                     # hauteur du bandeau header (pt)
    FTR_H  = 26                     # hauteur du bandeau footer (pt)
    ML = MR = 2 * cm                # marges gauche/droite
    MT = HDR_H + 16                 # marge haute (contenu sous le header)
    MB = FTR_H + 16                 # marge basse (contenu au-dessus footer)
    CW = PAGE_W - ML - MR           # largeur utile ≈ 728 pt ≈ 25.7 cm

    output = io.BytesIO()
    doc = SimpleDocTemplate(output, pagesize=landscape(A4),
                            leftMargin=ML, rightMargin=MR,
                            topMargin=MT,  bottomMargin=MB)

    # ── Palette moderne ────────────────────────────────────
    C_NAVY    = colors.HexColor('#0F172A')
    C_BRAND   = colors.HexColor('#2563EB')
    C_BRAND_L = colors.HexColor('#EFF6FF')
    C_SLATE   = colors.HexColor('#475569')
    C_MUTED   = colors.HexColor('#94A3B8')
    C_BORDER  = colors.HexColor('#E2E8F0')
    C_BG      = colors.HexColor('#F8FAFC')
    C_TEXT    = colors.HexColor('#1E293B')
    C_SUCCESS = colors.HexColor('#16A34A')
    C_S_BG    = colors.HexColor('#DCFCE7')
    C_S_TXT   = colors.HexColor('#15803D')
    C_WARN    = colors.HexColor('#D97706')
    C_W_BG    = colors.HexColor('#FEF3C7')
    C_W_TXT   = colors.HexColor('#92400E')
    C_DANGER  = colors.HexColor('#DC2626')
    C_D_BG    = colors.HexColor('#FEE2E2')
    C_D_TXT   = colors.HexColor('#991B1B')
    C_MOD_BG  = colors.HexColor('#EEF2FF')
    C_MOD_TXT = colors.HexColor('#1D4ED8')

    # ── Styles paragraphes ─────────────────────────────────
    S_BODY  = ParagraphStyle('body',  fontName='Helvetica', fontSize=8,
                              textColor=C_SLATE, leading=11, spaceAfter=2)
    S_SECT  = ParagraphStyle('sect',  fontName='Helvetica-Bold', fontSize=9.5,
                              textColor=C_TEXT,  leading=12,
                              spaceBefore=14, spaceAfter=6)
    S_CHART = ParagraphStyle('chart', fontName='Helvetica-Bold', fontSize=8.5,
                              textColor=C_TEXT, spaceAfter=4)
    S_CELL  = ParagraphStyle('cell',  fontName='Helvetica', fontSize=7.5,
                              leading=10, wordWrap='LTR', textColor=C_TEXT)
    S_HDR_C = ParagraphStyle('hdrc',  fontName='Helvetica-Bold', fontSize=7.5,
                              textColor=colors.white, alignment=TA_CENTER)

    # ── Stats ──────────────────────────────────────────────
    total     = len(df)
    cloturees = int((df['statut'] == 'Cloturée').sum())
    en_cours  = int((df['statut'] == 'En cours').sum())
    pct_clos  = round(cloturees / total * 100) if total else 0
    pct_enc   = round(en_cours  / total * 100) if total else 0

    by_criticite = df['criticite'].value_counts().to_dict()
    by_type      = df['type_panne'].str.strip().value_counts().head(7).to_dict()
    by_loc       = df['localisation'].str.strip().str.title().value_counts().head(7).to_dict()
    by_tech      = df['technicien'].value_counts().head(7).to_dict()

    # ── KPI card avec barre d'accent gauche ────────────────
    def kpi_card(label, value, sub, accent, val_color, bg):
        S_LBL = ParagraphStyle('kl', fontName='Helvetica-Bold', fontSize=7,
                                textColor=C_MUTED, leading=9, spaceAfter=4)
        S_VAL = ParagraphStyle('kv', fontName='Helvetica-Bold', fontSize=26,
                                textColor=val_color, leading=28, spaceAfter=3)
        S_SUB = ParagraphStyle('ks', fontName='Helvetica', fontSize=7,
                                textColor=C_MUTED, leading=9)
        inner = Table(
            [[Paragraph(label.upper(), S_LBL)],
             [Paragraph(value, S_VAL)],
             [Paragraph(sub, S_SUB)]],
            colWidths=[8.02 * cm],
        )
        inner.setStyle(TableStyle([
            ('TOPPADDING',    (0,0), (-1,-1), 2),
            ('BOTTOMPADDING', (0,0), (-1,-1), 2),
            ('LEFTPADDING',   (0,0), (-1,-1), 14),
            ('RIGHTPADDING',  (0,0), (-1,-1), 10),
        ]))
        card = Table([[None, inner]], colWidths=[0.28 * cm, 8.02 * cm])
        card.setStyle(TableStyle([
            ('BACKGROUND',    (0,0), (0,0), accent),
            ('BACKGROUND',    (1,0), (1,0), bg),
            ('TOPPADDING',    (0,0), (-1,-1), 14),
            ('BOTTOMPADDING', (0,0), (-1,-1), 14),
            ('LEFTPADDING',   (0,0), (-1,-1), 0),
            ('RIGHTPADDING',  (0,0), (-1,-1), 0),
        ]))
        return card

    def make_kpi_row():
        # 3 cards × 5.03cm + 2 gaps × 0.455cm = 17cm
        c1 = kpi_card('Total',    str(total),     'réclamations',
                      C_BRAND,   C_BRAND,   C_BRAND_L)
        c2 = kpi_card('En cours', str(en_cours),  f'{pct_enc}% du total',
                      C_WARN,    C_WARN,    C_W_BG)
        c3 = kpi_card('Clôturées',str(cloturees), f'{pct_clos}% résolution',
                      C_SUCCESS, C_SUCCESS, C_S_BG)
        row = Table(
            [[c1, Spacer(0.55*cm, 1), c2, Spacer(0.55*cm, 1), c3]],
            colWidths=[8.3*cm, 0.55*cm, 8.3*cm, 0.55*cm, 8.3*cm],
        )
        row.setStyle(TableStyle([
            ('TOPPADDING',    (0,0), (-1,-1), 0),
            ('BOTTOMPADDING', (0,0), (-1,-1), 0),
            ('LEFTPADDING',   (0,0), (-1,-1), 0),
            ('RIGHTPADDING',  (0,0), (-1,-1), 0),
        ]))
        return row

    # ── Graphique barres horizontales (Drawing) ────────────
    def make_hbar(data_dict, hex_color, max_items=7):
        items = list(data_dict.items())[:max_items]
        if not items:
            return Spacer(1, 8)
        bar_h   = 11
        gap     = 7
        lbl_w   = 95    # pt  (≈3.35 cm)
        bar_max = 195   # pt  (≈6.88 cm)
        draw_w  = lbl_w + bar_max + 28
        draw_h  = len(items) * (bar_h + gap) + gap
        d       = Drawing(draw_w, draw_h)
        fill    = colors.HexColor('#' + hex_color)
        track   = colors.HexColor('#F1F5F9')
        max_v   = max(v for _, v in items) or 1
        for i, (label, val) in enumerate(items):
            y  = draw_h - (i + 1) * (bar_h + gap) + gap // 2
            bw = max(4, int((val / max_v) * bar_max))
            d.add(Rect(lbl_w, y, bar_max, bar_h, fillColor=track, strokeColor=None))
            d.add(Rect(lbl_w, y, bw,      bar_h, fillColor=fill,  strokeColor=None))
            lbl = str(label)[:23]
            d.add(GString(lbl_w - 6, y + 1.5, lbl,      fontSize=7,
                          textAnchor='end',   fillColor=C_SLATE))
            d.add(GString(lbl_w + bw + 5, y + 1.5, str(val), fontSize=7,
                          textAnchor='start', fillColor=C_TEXT))
        return d

    # ── Callback header / footer dessinés sur canvas ───────
    now_str = datetime.now().strftime('%d/%m/%Y')

    def draw_page(canvas, doc):
        canvas.saveState()
        # ── Header band ──
        canvas.setFillColor(C_NAVY)
        canvas.rect(0, PAGE_H - HDR_H, PAGE_W, HDR_H, fill=1, stroke=0)
        # Ligne d'accent brand sous le header
        canvas.setFillColor(C_BRAND)
        canvas.rect(0, PAGE_H - HDR_H - 2.5, PAGE_W, 2.5, fill=1, stroke=0)
        # Nom entreprise
        canvas.setFillColor(colors.white)
        canvas.setFont('Helvetica-Bold', 14)
        canvas.drawString(ML, PAGE_H - 24, 'MAURICARB')
        # Séparateur vertical
        canvas.setFillColor(colors.HexColor('#334155'))
        canvas.rect(ML + 90, PAGE_H - HDR_H + 14, 1, 34, fill=1, stroke=0)
        # Titre page
        subtitle = ('Rapport — Suivi des Réclamations Clients'
                    if doc.page == 1 else 'Liste des réclamations')
        canvas.setFillColor(colors.HexColor('#CBD5E1'))
        canvas.setFont('Helvetica', 8.5)
        canvas.drawString(ML + 98, PAGE_H - 22, subtitle)
        # Date & page (à droite)
        canvas.setFillColor(C_MUTED)
        canvas.setFont('Helvetica', 7.5)
        canvas.drawRightString(PAGE_W - MR, PAGE_H - 24, now_str)
        canvas.setFont('Helvetica-Bold', 7.5)
        canvas.setFillColor(colors.HexColor('#64748B'))
        canvas.drawRightString(PAGE_W - MR, PAGE_H - 40,
                               f'Page {doc.page}')
        # ── Footer ──
        canvas.setFillColor(C_BG)
        canvas.rect(0, 0, PAGE_W, FTR_H + 4, fill=1, stroke=0)
        canvas.setFillColor(C_BORDER)
        canvas.rect(0, FTR_H + 3, PAGE_W, 0.8, fill=1, stroke=0)
        canvas.setFillColor(C_SLATE)
        canvas.setFont('Helvetica', 7)
        canvas.drawString(ML, 9,
                          'Mauricarb — Centre de Réclamations Clients  ·  Document confidentiel')
        canvas.drawRightString(PAGE_W - MR, 9,
                               f'Généré le {datetime.now().strftime("%d/%m/%Y à %H:%M")}')
        canvas.restoreState()

    # ════════════════════════════════════════════════════════
    # PAGE 1 — RÉSUMÉ
    # ════════════════════════════════════════════════════════
    story = []

    # Filtre actif
    filter_txt = build_filter_summary(request.args)
    filter_band = Table(
        [[Paragraph(
            f'<font color="#2563EB">●</font>  {filter_txt}',
            ParagraphStyle('fb', fontName='Helvetica', fontSize=8,
                           textColor=C_TEXT, leading=11)
        )]],
        colWidths=[CW],
    )
    filter_band.setStyle(TableStyle([
        ('BACKGROUND',    (0,0), (-1,-1), C_BRAND_L),
        ('LEFTPADDING',   (0,0), (-1,-1), 10),
        ('RIGHTPADDING',  (0,0), (-1,-1), 10),
        ('TOPPADDING',    (0,0), (-1,-1), 7),
        ('BOTTOMPADDING', (0,0), (-1,-1), 7),
        ('BOX',           (0,0), (-1,-1), 0.5, colors.HexColor('#BFDBFE')),
    ]))
    story.append(filter_band)
    story.append(Spacer(1, 16))

    # KPI row
    story.append(make_kpi_row())
    story.append(Spacer(1, 2))

    # Section graphiques
    story.append(Paragraph('Analyse des réclamations', S_SECT))
    story.append(HRFlowable(width='100%', thickness=0.5, color=C_BORDER, spaceAfter=10))

    cw_chart = CW / 2   # ≈ 240 pt par colonne

    def chart_block(title, drawing):
        return [Paragraph(title, S_CHART), drawing]

    blk = {
        'crit': chart_block('Par criticité',       make_hbar(by_criticite, '2563EB')),
        'type': chart_block('Top types de pannes', make_hbar(by_type,      '16A34A')),
        'loc':  chart_block('Par localisation',    make_hbar(by_loc,       'D97706')),
        'tech': chart_block('Par technicien',      make_hbar(by_tech,      '7C3AED')),
    }

    grid = Table(
        [[blk['crit'][0], blk['type'][0]],
         [blk['crit'][1], blk['type'][1]],
         [Spacer(1, 14),  Spacer(1, 14)],
         [blk['loc'][0],  blk['tech'][0]],
         [blk['loc'][1],  blk['tech'][1]]],
        colWidths=[cw_chart, cw_chart],
    )
    grid.setStyle(TableStyle([
        ('VALIGN',       (0,0), (-1,-1), 'TOP'),
        ('LEFTPADDING',  (0,0), (-1,-1), 5),
        ('RIGHTPADDING', (0,0), (-1,-1), 5),
        ('TOPPADDING',   (0,0), (-1,-1), 0),
        ('BOTTOMPADDING',(0,0), (-1,-1), 0),
        ('LINEAFTER',    (0,0), (0,-1), 0.5, C_BORDER),
    ]))
    story.append(grid)

    # ════════════════════════════════════════════════════════
    # PAGE 2 — TABLEAU
    # ════════════════════════════════════════════════════════
    story.append(PageBreak())

    story.append(Paragraph(
        f'{total} réclamation(s)  —  {filter_txt}',
        ParagraphStyle('sub2', fontName='Helvetica', fontSize=8,
                        textColor=C_SLATE, leading=11, spaceAfter=10),
    ))

    # Palette criticité / statut
    CRIT_BG  = {'Urgence maximale': C_D_BG,  'Problème critique': C_W_BG,
                'Problème modéré': C_MOD_BG, 'Problème mineur':   C_S_BG}
    CRIT_TXT = {'Urgence maximale': C_D_TXT, 'Problème critique': C_W_TXT,
                'Problème modéré': C_MOD_TXT,'Problème mineur':   C_S_TXT}
    STAT_BG  = {'Cloturée': C_S_BG,  'En cours': C_W_BG}
    STAT_TXT = {'Cloturée': C_S_TXT, 'En cours': C_W_TXT}

    # Colonnes — total = 17 cm
    col_labels  = ['N°', 'Client', 'Localisation', 'Type de panne',
                   'Criticité', 'Date', 'Technicien', 'Statut']
    # Total = 1.0+4.5+3.0+5.2+3.8+2.2+3.2+2.8 = 25.7 cm ✓ (landscape)
    col_widths_p = [1.0*cm, 4.5*cm, 3.0*cm, 5.2*cm, 3.8*cm, 2.2*cm, 3.2*cm, 2.8*cm]

    table_data    = [[Paragraph(h, S_HDR_C) for h in col_labels]]
    crit_meta     = []
    stat_meta     = []

    for _, r in df.iterrows():
        crit = str(r['criticite']) if pd.notna(r['criticite']) else ''
        stat = str(r['statut'])   if pd.notna(r['statut'])    else ''
        crit_meta.append(crit)
        stat_meta.append(stat)

        S_CRIT = ParagraphStyle('cr', fontName='Helvetica-Bold', fontSize=7.5, leading=10,
                                 textColor=CRIT_TXT.get(crit, C_TEXT))
        S_STAT = ParagraphStyle('st', fontName='Helvetica-Bold', fontSize=7.5, leading=10,
                                 alignment=TA_CENTER, textColor=STAT_TXT.get(stat, C_TEXT))
        table_data.append([
            str(int(r['num'])),
            Paragraph(str(r['client'])  if pd.notna(r['client'])    else '', S_CELL),
            str(r['localisation'])       if pd.notna(r['localisation']) else '',
            Paragraph(str(r['type_panne']).strip() if pd.notna(r['type_panne']) else '', S_CELL),
            Paragraph(crit, S_CRIT),
            r['date_signal'].strftime('%d/%m/%Y') if pd.notna(r['date_signal']) else '',
            str(r['technicien'])         if pd.notna(r['technicien']) else '',
            Paragraph(stat, S_STAT),
        ])

    tbl = Table(table_data, colWidths=col_widths_p, repeatRows=1)
    ts  = [
        # En-tête navy
        ('BACKGROUND',    (0,0), (-1,0), C_NAVY),
        ('TOPPADDING',    (0,0), (-1,0), 9),
        ('BOTTOMPADDING', (0,0), (-1,0), 9),
        # Corps
        ('VALIGN',        (0,0), (-1,-1), 'MIDDLE'),
        ('FONTNAME',      (0,1), (-1,-1), 'Helvetica'),
        ('FONTSIZE',      (0,1), (-1,-1), 7.5),
        ('TEXTCOLOR',     (0,1), (-1,-1), C_TEXT),
        ('ROWBACKGROUNDS',(0,1), (-1,-1), [colors.white, C_BG]),
        # Lignes horizontales seulement (pas de grille)
        ('LINEBELOW',     (0,0), (-1,-1), 0.3, C_BORDER),
        ('LINEABOVE',     (0,0), (-1,0),  0,   colors.white),
        # Padding
        ('LEFTPADDING',   (0,0), (-1,-1), 5),
        ('RIGHTPADDING',  (0,0), (-1,-1), 5),
        ('TOPPADDING',    (0,1), (-1,-1), 4),
        ('BOTTOMPADDING', (0,1), (-1,-1), 4),
        # Alignements
        ('ALIGN',         (0,1), (0,-1), 'CENTER'),
        ('ALIGN',         (5,1), (5,-1), 'CENTER'),
    ]
    for i, (crit, stat) in enumerate(zip(crit_meta, stat_meta), 1):
        if crit in CRIT_BG:
            ts.append(('BACKGROUND', (4, i), (4, i), CRIT_BG[crit]))
        if stat in STAT_BG:
            ts.append(('BACKGROUND', (7, i), (7, i), STAT_BG[stat]))

    tbl.setStyle(TableStyle(ts))
    story.append(tbl)

    doc.build(story, onFirstPage=draw_page, onLaterPages=draw_page)
    output.seek(0)

    fname = f"rapport_reclamations_{datetime.now().strftime('%Y%m%d_%H%M')}.pdf"
    return send_file(output, as_attachment=True, download_name=fname,
                     mimetype='application/pdf')


if __name__ == '__main__':
    def _open_browser():
        import time
        time.sleep(1.5)          # attend que Flask soit prêt
        webbrowser.open_new_tab('http://localhost:5000')
    threading.Thread(target=_open_browser, daemon=True).start()
    app.run(debug=False, port=5000)
