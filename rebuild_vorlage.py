from openpyxl import load_workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

DST = "/sessions/lucid-zealous-johnson/mnt/outputs/Schichtplan_Automatisiert.xlsx"
wb = load_workbook(DST)

# Remove old VORLAGE and rebuild
if 'VORLAGE' in wb.sheetnames:
    del wb['VORLAGE']
ws = wb.create_sheet('VORLAGE', 0)

def border():
    s = Side(style='thin', color='AAAAAA')
    return Border(left=s, right=s, top=s, bottom=s)

def set_cell(ws, row, col, value='', bold=False, size=10, color='000000',
             bg=None, align='left', border=False, wrap=False, num_format=None):
    c = ws.cell(row=row, column=col, value=value)
    c.font = Font(name='Arial', bold=bold, size=size, color=color)
    c.alignment = Alignment(horizontal=align, vertical='center', wrap_text=wrap)
    if bg:
        c.fill = PatternFill('solid', start_color=bg)
    if border:
        s = Side(style='thin', color='AAAAAA')
        c.border = Border(left=s, right=s, top=s, bottom=s)
    if num_format:
        c.number_format = num_format
    return c

# Column widths matching original
ws.column_dimensions['A'].width = 26
ws.column_dimensions['B'].width = 14
ws.column_dimensions['C'].width = 10
ws.column_dimensions['D'].width = 10
ws.column_dimensions['E'].width = 10
ws.column_dimensions['F'].width = 10
ws.column_dimensions['G'].width = 10

# Department colors (matching screenshot exactly)
DEPT_COLORS = {
    'Versand':           ('00B050', 'FFFFFF'),  # green
    'Zwischenlager':     ('4472C4', 'FFFFFF'),  # blue
    'Papierlager':       ('ED7D31', 'FFFFFF'),  # orange
    'Fahrer':            ('FF0000', 'FFFFFF'),  # red
    'Spedition/Versand': ('1F1F1F', 'FFFFFF'),  # near black
}

COL_HDR_COLOR = 'BDD7EE'

DAYS = ['Montag', 'Dienstag', 'Mittwoch', 'Donnerstag', 'Freitag']

# ── Row 1: Title ──
ws.merge_cells('A1:G1')
set_cell(ws, 1, 1, 'Schichtplan Lager vom', bold=True, size=14, color='1F3864')
ws.row_dimensions[1].height = 24

# ── Row 2: Year / KW / Dates ──
set_cell(ws, 2, 2, 'JAHR', bold=True, align='center', size=10)
set_cell(ws, 2, 3, 'KW',   bold=True, align='center', size=10)
set_cell(ws, 2, 4, 'DATUM_MO', bold=True, align='center', size=10)
set_cell(ws, 2, 5, 'bis', align='center', size=10)
set_cell(ws, 2, 6, 'DATUM_FR', bold=True, align='center', size=10)
ws.row_dimensions[2].height = 16

# ── Row 3: blank ──
ws.row_dimensions[3].height = 6

# Structure: (dept, color_key, [employees])
SECTIONS = [
    ('Versand', 'Versand', [
        'Mahler Joachim (EH)',
        'Stamatie Bogdan-Francesco',
        'Markovic Novo',
        'Knoops Jacobus',
    ]),
    ('Zwischenlager', 'Zwischenlager', [
        'Siebert Pascal',
        'Strnad Alexander',
        'Brehm Christoph',
        'Hörning Tim',
    ]),
    ('Papierlager', 'Papierlager', [
        'Sendelbach Leon',
        'Kaufmann Sven (BSH)',
        'Kopietz Rene (BSH)',
        'Kaps Christian',
        'Gramer Aaron',
    ]),
    ('Fahrer', 'Fahrer', [
        'Cebir Tamer',
        'Diezel Ronny',
        'Geis Manuel',
    ]),
    ('Spedition/Versand', 'Spedition/Versand', [
        'Beck Carsten (BSH)',
        'Ordnung Sven (EH)',
    ]),
]

row = 4
emp_rows = {}  # name → row number (for VBA reference)

for dept_name, color_key, employees in SECTIONS:
    bg, fg = DEPT_COLORS[color_key]

    # Dept header
    ws.merge_cells(f'A{row}:G{row}')
    c = ws.cell(row=row, column=1, value=dept_name)
    c.font = Font(name='Arial', bold=True, size=12, color=fg)
    c.fill = PatternFill('solid', start_color=bg)
    c.alignment = Alignment(horizontal='center', vertical='center')
    ws.row_dimensions[row].height = 20
    dept_row = row
    row += 1

    # Column headers
    for ci, h in enumerate(['Mitarbeiter', 'Standardzeit'] + DAYS, 1):
        c = ws.cell(row=row, column=ci, value=h)
        c.font = Font(name='Arial', bold=True, size=9)
        c.fill = PatternFill('solid', start_color=COL_HDR_COLOR)
        c.alignment = Alignment(horizontal='center', vertical='center')
        s = Side(style='thin', color='AAAAAA')
        c.border = Border(left=s, right=s, top=s, bottom=s)
    ws.row_dimensions[row].height = 15
    row += 1

    # Employee rows
    for emp in employees:
        c = ws.cell(row=row, column=1, value=emp)
        c.font = Font(name='Arial', size=9)
        c.alignment = Alignment(horizontal='left', vertical='center')
        s = Side(style='thin', color='AAAAAA')
        c.border = Border(left=s, right=s, top=s, bottom=s)
        for ci in range(2, 8):
            ec = ws.cell(row=row, column=ci, value='')
            ec.font = Font(name='Arial', size=9)
            ec.alignment = Alignment(horizontal='center', vertical='center')
            ec.border = Border(left=s, right=s, top=s, bottom=s)
        ws.row_dimensions[row].height = 15
        emp_rows[emp] = row
        row += 1

    # Blank rows after section
    ws.row_dimensions[row].height = 6
    row += 1
    if dept_name in ('Zwischenlager', 'Fahrer'):
        ws.row_dimensions[row].height = 6
        row += 1

# ── Besonderheiten ──
row += 1  # extra blank
beson_row = row
s = Side(style='thin', color='AAAAAA')
# "Besonderheiten:" label
ws.merge_cells(f'A{beson_row}:C{beson_row}')
c = ws.cell(row=beson_row, column=1, value='Besonderheiten:')
c.font = Font(name='Arial', bold=True, size=10, color='FFFFFF')
c.fill = PatternFill('solid', start_color='FFC000')  # yellow/amber
c.alignment = Alignment(horizontal='center', vertical='center')
c.border = Border(left=s, right=s, top=s, bottom=s)

# "Abwesend" label
ws.merge_cells(f'D{beson_row}:E{beson_row}')
c2 = ws.cell(row=beson_row, column=4, value='Abwesend')
c2.font = Font(name='Arial', bold=True, size=9, color='FFFFFF')
c2.fill = PatternFill('solid', start_color='4472C4')
c2.alignment = Alignment(horizontal='center', vertical='center')
c2.border = Border(left=s, right=s, top=s, bottom=s)

# "Von.-Bis." label
ws.merge_cells(f'F{beson_row}:G{beson_row}')
c3 = ws.cell(row=beson_row, column=6, value='Von.-Bis.')
c3.font = Font(name='Arial', bold=True, size=9, color='FFFFFF')
c3.fill = PatternFill('solid', start_color='4472C4')
c3.alignment = Alignment(horizontal='center', vertical='center')
c3.border = Border(left=s, right=s, top=s, bottom=s)
ws.row_dimensions[beson_row].height = 18
row += 1

# 8 blank note rows
for i in range(8):
    ws.row_dimensions[row].height = 14
    row += 1

# ── Anwesenheitsliste (rechts, Spalte K/L) ──
anw_start = beson_row + 1
all_emps = sorted([e for _, _, emps in SECTIONS for e in emps])

for i, emp in enumerate(all_emps):
    r = anw_start + i
    c = ws.cell(row=r, column=11, value=emp)
    c.font = Font(name='Arial', size=8)
    c.alignment = Alignment(horizontal='left', vertical='center')
    ws.cell(row=r, column=12, value='').font = Font(name='Arial', size=8)
    ws.row_dimensions[r].height = 13

ws.column_dimensions['K'].width = 24
ws.column_dimensions['L'].width = 10

# Store metadata for VBA in hidden column Z
import json
meta = {
    'sections': [
        {'name': d, 'employees': emps}
        for d, _, emps in SECTIONS
    ],
    'emp_rows': emp_rows,
    'beson_row': beson_row,
    'anw_start': anw_start,
}
ws.cell(row=1, column=26, value=json.dumps(meta))
ws.column_dimensions['Z'].width = 1

wb.save(DST)

print("VORLAGE rebuilt. Employee rows:")
for emp, r in emp_rows.items():
    print(f"  Row {r}: {emp}")
print(f"  Besonderheiten: row {beson_row}")
print(f"  Anwesenheit starts: row {anw_start}")
