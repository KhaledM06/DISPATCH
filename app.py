from flask import Flask, request, send_file, render_template
import json, io
from datetime import datetime
from collections import defaultdict

from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

app = Flask(__name__)

# ── PALETTE ───────────────────────────────────────────────────────────────
COLORS = {
    'chaud': dict(header_bg='C0392B', header_fg='FFFFFF', group_bg='FDECEA', group_fg='A93226', alt_bg='FEF9F9'),
    'froid': dict(header_bg='1A5276', header_fg='FFFFFF', group_bg='EAF2FB', group_fg='1A5276', alt_bg='F5FAFF'),
    'pat':   dict(header_bg='6C3483', header_fg='FFFFFF', group_bg='F5EEF8', group_fg='6C3483', alt_bg='FBF9FD'),
}
LABO_NAMES = {'chaud': 'LABO CHAUD', 'froid': 'LABO FROID', 'pat': 'LABO PATISSERIE'}
TAB_NAMES  = {'chaud': 'CHAUD', 'froid': 'FROID', 'pat': 'PATISSERIE'}

ELEMENT_ORDER = {
    'chaud': ['ENTREES','SALADE BAR','PLAT VIANDE/VOLAILLE 🍗🥩','PLAT POISSON 🐟','PLAT VEGGIE 🥦','GARNITURE LEGUME','GARNITURE FECULENT','TARTES'],
    'froid': ['ENTREES','SALADE BAR','GRANDES SALADES','GRAND SANDWICH','SANDWICH CHAUD','MINI SANDWICH'],
    'pat':   ['DESSERT','HEALTHY CUP','PATISSERIE','PAINS 🥖'],
}

def sort_elements(labo, elements):
    order = ELEMENT_ORDER.get(labo, [])
    return [e for e in order if e in elements] + sorted(e for e in elements if e not in order)

def _fill(h):
    return PatternFill('solid', fgColor=h)

def _font(bold=False, color='000000', size=10, italic=False):
    return Font(name='Arial', bold=bold, color=color, size=size, italic=italic)

def _border(w='thin'):
    s = Side(style=w, color='C8C0B4' if w == 'thin' else '9A9088')
    return Border(top=s, bottom=s, left=s, right=s)

def _fmt(v, is_pat, recette=''):
    if not v:
        return None
    f = float(v)
    if is_pat and not str(recette).strip().endswith(' SR'):
        return int(round(f))
    return int(f) if f == int(f) else round(f, 3)

def build_sheet(wb, labo, labo_pivot, restos, date_str):
    c = COLORS[labo]
    is_pat = labo == 'pat'
    ws = wb.create_sheet(TAB_NAMES[labo])
    rests = sorted(restos)
    n = 1 + len(rests) + 1
    col = get_column_letter

    # ROW 1 : titre + date
    ws.row_dimensions[1].height = 38
    ws['A1'] = LABO_NAMES[labo]
    ws['A1'].font = Font(name='Arial', bold=True, size=16, color=c['header_bg'])
    ws['A1'].alignment = Alignment(horizontal='left', vertical='center')
    dc = ws.cell(row=1, column=n)
    dc.value = date_str
    dc.font = Font(name='Arial', bold=True, size=13, color='FFFFFF')
    dc.fill = _fill(c['header_bg'])
    dc.alignment = Alignment(horizontal='center', vertical='center')

    # ROW 2 : headers
    ws.row_dimensions[2].height = 38
    for ci, label in enumerate(['Recette'] + rests + ['TOTAL'], 1):
        cell = ws.cell(row=2, column=ci, value=label)
        cell.fill = _fill(c['header_bg'])
        cell.font = _font(bold=True, color=c['header_fg'], size=9)
        cell.alignment = Alignment(horizontal='left' if ci == 1 else 'center', vertical='center', wrap_text=True)
        cell.border = _border()
    ws.freeze_panes = 'A3'

    row = 3
    grand_tots = defaultdict(float)
    grand_sum = 0.0

    for element in sort_elements(labo, labo_pivot.keys()):
        # Groupe header
        ws.row_dimensions[row].height = 22
        gc = ws.cell(row=row, column=1, value=element)
        gc.fill = _fill(c['group_bg'])
        gc.font = _font(bold=True, color=c['group_fg'], size=10)
        gc.alignment = Alignment(horizontal='left', vertical='center', indent=1)
        gc.border = _border()
        for ci in range(2, n + 1):
            ws.cell(row=row, column=ci).fill = _fill(c['group_bg'])
            ws.cell(row=row, column=ci).border = _border()
        ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=n)
        row += 1

        alt = 0
        for recette in sorted(labo_pivot[element].keys()):
            vals = labo_pivot[element][recette]
            row_sum = sum(float(v) for v in vals.values())
            bg = 'FFFFFF' if alt % 2 == 0 else c['alt_bg']
            ws.row_dimensions[row].height = 16

            rc = ws.cell(row=row, column=1, value=recette)
            rc.fill = _fill(bg)
            rc.font = _font(size=9)
            rc.alignment = Alignment(horizontal='left', vertical='center', indent=2)
            rc.border = _border()

            for ci, rest in enumerate(rests, 2):
                raw = float(vals.get(rest, 0) or 0)
                v = _fmt(raw, is_pat, recette)
                cell = ws.cell(row=row, column=ci)
                cell.fill = _fill(bg)
                cell.border = _border()
                cell.alignment = Alignment(horizontal='center', vertical='center')
                cell.value = v
                cell.font = _font(size=9, color='333333' if v else 'CCCCCC')
                grand_tots[rest] += raw

            vt = _fmt(row_sum, is_pat, recette)
            tc = ws.cell(row=row, column=n)
            tc.value = vt
            tc.fill = _fill(bg)
            tc.font = _font(bold=True, size=9, color='222222')
            tc.alignment = Alignment(horizontal='center', vertical='center')
            tc.border = _border()

            grand_sum += row_sum
            row += 1
            alt += 1

        # Espaceur
        ws.row_dimensions[row].height = 5
        for ci in range(1, n + 1):
            ws.cell(row=row, column=ci).fill = _fill('EDE9E2')
        row += 1

    # Total général
    ws.row_dimensions[row].height = 24
    gtc = ws.cell(row=row, column=1, value='TOTAL GÉNÉRAL')
    gtc.fill = _fill(c['header_bg'])
    gtc.font = _font(bold=True, color=c['header_fg'], size=11)
    gtc.alignment = Alignment(horizontal='left', vertical='center', indent=1)
    gtc.border = _border('medium')
    for ci, rest in enumerate(rests, 2):
        cell = ws.cell(row=row, column=ci)
        cell.value = _fmt(grand_tots[rest], is_pat)
        cell.fill = _fill(c['header_bg'])
        cell.font = _font(bold=True, color=c['header_fg'], size=10)
        cell.alignment = Alignment(horizontal='center', vertical='center')
        cell.border = _border('medium')
    gt = ws.cell(row=row, column=n)
    gt.value = _fmt(grand_sum, is_pat)
    gt.fill = _fill(c['header_bg'])
    gt.font = _font(bold=True, color=c['header_fg'], size=10)
    gt.alignment = Alignment(horizontal='center', vertical='center')
    gt.border = _border('medium')

    ws.column_dimensions['A'].width = 54
    for ci in range(2, n):
        ws.column_dimensions[col(ci)].width = 17
    ws.column_dimensions[col(n)].width = 13
    ws.page_setup.orientation = 'landscape'
    ws.page_setup.fitToPage = True
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 0
    ws.print_title_rows = '2:2'
    ws.page_margins.left = 0.5
    ws.page_margins.right = 0.5


# ── ROUTES ────────────────────────────────────────────────────────────────
@app.route('/')
def index():
    return render_template('index.html')


@app.route('/generate', methods=['POST'])
def generate():
    data = request.get_json()
    labo     = data['labo']
    pivot    = data['pivot']
    restos   = data['restos']
    date_str = data.get('dateStr', '')

    wb = Workbook()
    wb.remove(wb.active)
    build_sheet(wb, labo, pivot, restos, date_str)

    buf = io.BytesIO()
    wb.save(buf)
    buf.seek(0)

    tab  = TAB_NAMES[labo]
    date_part = date_str.replace('/', '_') if date_str else tab
    filename  = f'DISPATCH_{tab}_{date_part}.xlsx'

    return send_file(
        buf,
        mimetype='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
        as_attachment=True,
        download_name=filename
    )


if __name__ == '__main__':
    app.run(debug=False)
