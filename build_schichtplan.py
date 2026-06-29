import openpyxl
from openpyxl import load_workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter
import copy

SRC = "/sessions/lucid-zealous-johnson/mnt/uploads/Schichtplan Neu Überarbeitet.xlsx"
DST = "/sessions/lucid-zealous-johnson/mnt/outputs/Schichtplan_Automatisiert.xlsx"

wb = load_workbook(SRC)

# ─────────────────────────────────────────────────────────────
# STYLES
# ─────────────────────────────────────────────────────────────
def hdr_style():
    return {
        'font': Font(name='Arial', bold=True, size=10),
        'fill': PatternFill('solid', start_color='1F3864'),
        'font2': Font(name='Arial', bold=True, size=10, color='FFFFFF'),
        'align': Alignment(horizontal='center', vertical='center', wrap_text=True),
    }

def dept_style():
    return PatternFill('solid', start_color='2E75B6')

def dept_font():
    return Font(name='Arial', bold=True, size=11, color='FFFFFF')

def col_hdr_fill():
    return PatternFill('solid', start_color='BDD7EE')

def col_hdr_font():
    return Font(name='Arial', bold=True, size=9)

def cell_align_center():
    return Alignment(horizontal='center', vertical='center')

def thin_border():
    side = Side(style='thin', color='B8B8B8')
    return Border(left=side, right=side, top=side, bottom=side)

def apply_cell(ws, row, col, value='', bold=False, fill=None, font_color='000000',
               font_size=10, align_h='left', wrap=False, border=False, number_format=None):
    cell = ws.cell(row=row, column=col, value=value)
    cell.font = Font(name='Arial', bold=bold, size=font_size, color=font_color)
    cell.alignment = Alignment(horizontal=align_h, vertical='center', wrap_text=wrap)
    if fill:
        cell.fill = fill
    if border:
        cell.border = thin_border()
    if number_format:
        cell.number_format = number_format
    return cell

# ─────────────────────────────────────────────────────────────
# UPDATE MITARBEITER SHEET (complete master list)
# ─────────────────────────────────────────────────────────────
EMPLOYEES = [
    # Name, Bereich, Standard (Rhythmus or fixed time), Rhythmus-Sheet, Col in Rhythmus, Vertretung
    ('Markovic Novo',              'Versand',           'Rhythmus', 'Rhytmus Versand',        2, ''),
    ('Mahler Joachim (EH)',        'Versand',           'Rhythmus', 'Rhytmus Versand',        3, ''),
    ('Knoops Jacobus',             'Versand',           '07:00-14:30', '',                   0, ''),
    ('Hörning Tim',                'Versand',           '07:00-15:30', '',                   0, 'Pascal/Alexander/Christoph'),
    ('Stamatie Bogdan-Francesco',  'Versand',           '07:00-14:30', '',                   0, ''),
    ('Siebert Pascal',             'Zwischenlager',     'Rhythmus', 'Rhytmus Zwischenlager',  2, ''),
    ('Brehm Christoph',            'Zwischenlager',     'Rhythmus', 'Rhytmus Zwischenlager',  3, ''),
    ('Strnad Alexander',           'Zwischenlager',     'Rhythmus', 'Rhytmus Zwischenlager',  4, ''),
    ('Sendelbach Leon',            'Papierlager',       '07:00-15:00', '',                   0, ''),
    ('Kaufmann Sven (BSH)',        'Papierlager',       'Rhythmus', 'Rhytmus Papierlager',    2, ''),
    ('Kopietz Rene (BSH)',         'Papierlager',       'Rhythmus', 'Rhytmus Papierlager',    3, ''),
    ('Gramer Aaron',               'Papierlager',       'Rhythmus', 'Rhytmus Papierlager',    4, ''),
    ('Kaps Christian',             'Papierlager',       'Rhythmus', 'Rhytmus Papierlager',    5, ''),
    ('Cebir Tamer',                'Fahrer',            'Rhythmus', 'Rhytmus Fahrer',         2, ''),
    ('Geis Manuel',                'Fahrer',            'Rhythmus', 'Rhytmus Fahrer',         3, ''),
    ('Diezel Ronny',               'Fahrer',            'Rhythmus', 'Rhytmus Fahrer',         4, ''),
    ('Beck Carsten (BSH)',         'Spedition/Versand', '07:00',    '',                       0, ''),
    ('Ordnung Sven (EH)',          'Spedition/Versand', '07:00',    '',                       0, ''),
]

# Delete and recreate Mitarbeiter sheet
if 'Mitarbeiter' in wb.sheetnames:
    del wb['Mitarbeiter']
ws_ma = wb.create_sheet('Mitarbeiter')
wb.move_sheet('Mitarbeiter', offset=len(wb.sheetnames)-1)

# Try to place it near end before utility sheets
header_row = ['Mitarbeiter', 'Bereich', 'Standard', 'Rhythmus-Sheet', 'Rhythmus-Spalte', 'Vertretung']
for c, h in enumerate(header_row, 1):
    apply_cell(ws_ma, 1, c, h, bold=True,
               fill=PatternFill('solid', start_color='1F3864'),
               font_color='FFFFFF', align_h='center', border=True)

for r, emp in enumerate(EMPLOYEES, 2):
    for c, val in enumerate(emp, 1):
        apply_cell(ws_ma, r, c, val, border=True,
                   fill=PatternFill('solid', start_color='EBF3FB' if r % 2 == 0 else 'FFFFFF'))

ws_ma.column_dimensions['A'].width = 28
ws_ma.column_dimensions['B'].width = 20
ws_ma.column_dimensions['C'].width = 15
ws_ma.column_dimensions['D'].width = 25
ws_ma.column_dimensions['E'].width = 16
ws_ma.column_dimensions['F'].width = 28

# ─────────────────────────────────────────────────────────────
# CREATE VORLAGE SHEET
# ─────────────────────────────────────────────────────────────
# Remove old VORLAGE if exists
for name in ['VORLAGE', 'Vorlage']:
    if name in wb.sheetnames:
        del wb[name]

ws_v = wb.create_sheet('VORLAGE', 0)  # insert at position 0

# Department sections: (dept_name, [(employee_name, rhythmus_type)])
SECTIONS = [
    ('Versand', [
        ('Markovic Novo',             'RHYTHMUS'),
        ('Mahler Joachim (EH)',       'RHYTHMUS'),
        ('Knoops Jacobus',            'FIXED'),
        ('Hörning Tim',               'FIXED'),
        ('Stamatie Bogdan-Francesco', 'FIXED'),
    ]),
    ('Zwischenlager', [
        ('Siebert Pascal',   'RHYTHMUS'),
        ('Brehm Christoph',  'RHYTHMUS'),
        ('Strnad Alexander', 'RHYTHMUS'),
    ]),
    ('Papierlager', [
        ('Sendelbach Leon',        'FIXED'),
        ('Kaufmann Sven (BSH)',    'RHYTHMUS'),
        ('Kopietz Rene (BSH)',     'RHYTHMUS'),
        ('Gramer Aaron',           'RHYTHMUS'),
        ('Kaps Christian',         'RHYTHMUS'),
    ]),
    ('Fahrer', [
        ('Cebir Tamer',  'RHYTHMUS'),
        ('Geis Manuel',  'RHYTHMUS'),
        ('Diezel Ronny', 'RHYTHMUS'),
    ]),
    ('Spedition/Versand', [
        ('Beck Carsten (BSH)',  'FIXED'),
        ('Ordnung Sven (EH)',   'FIXED'),
    ]),
]

# Set column widths
ws_v.column_dimensions['A'].width = 28
ws_v.column_dimensions['B'].width = 15
ws_v.column_dimensions['C'].width = 11
ws_v.column_dimensions['D'].width = 11
ws_v.column_dimensions['E'].width = 11
ws_v.column_dimensions['F'].width = 11
ws_v.column_dimensions['G'].width = 11
ws_v.row_dimensions[1].height = 22
ws_v.row_dimensions[2].height = 18

DAYS = ['Montag', 'Dienstag', 'Mittwoch', 'Donnerstag', 'Freitag']

# Row 1: Title
ws_v.merge_cells('A1:G1')
title_cell = ws_v.cell(row=1, column=1, value='Schichtplan Lager vom')
title_cell.font = Font(name='Arial', bold=True, size=14, color='1F3864')
title_cell.alignment = Alignment(horizontal='left', vertical='center')

# Row 2: Year, KW, Date range — VBA will fill these
apply_cell(ws_v, 2, 1, '')
apply_cell(ws_v, 2, 2, 'JAHR', bold=True, align_h='center')   # VBA fills year here
apply_cell(ws_v, 2, 3, 'KW',   bold=True, align_h='center')   # VBA fills KW here
apply_cell(ws_v, 2, 4, 'DATUM_MO', bold=True, align_h='center')  # VBA fills Monday
apply_cell(ws_v, 2, 5, 'bis',  align_h='center')
apply_cell(ws_v, 2, 6, 'DATUM_FR', bold=True, align_h='center')  # VBA fills Friday

# Track row mapping for VBA (section_row, [employee_rows])
# We'll write a comment with row numbers at top for VBA reference
row_map = {}  # section_name → {'header': r, 'col_hdr': r, 'emp_rows': [r,...]}

current_row = 3  # start after header rows

def write_dept_section(ws, dept_name, employees, start_row):
    row = start_row
    # blank separator
    ws.row_dimensions[row].height = 8
    row += 1

    # Dept header
    ws.merge_cells(f'A{row}:G{row}')
    dept_cell = ws.cell(row=row, column=1, value=dept_name)
    dept_cell.fill = PatternFill('solid', start_color='2E75B6')
    dept_cell.font = Font(name='Arial', bold=True, size=11, color='FFFFFF')
    dept_cell.alignment = Alignment(horizontal='left', vertical='center', indent=1)
    ws.row_dimensions[row].height = 20
    dept_header_row = row
    row += 1

    # Column headers
    col_hdrs = ['Mitarbeiter', 'Standardzeit'] + DAYS
    for c, h in enumerate(col_hdrs, 1):
        cell = ws.cell(row=row, column=c, value=h)
        cell.fill = PatternFill('solid', start_color='BDD7EE')
        cell.font = Font(name='Arial', bold=True, size=9)
        cell.alignment = Alignment(horizontal='center', vertical='center')
        cell.border = thin_border()
    ws.row_dimensions[row].height = 16
    col_hdr_row = row
    row += 1

    # Employee rows
    emp_rows = []
    for emp_name, emp_type in employees:
        # Name column
        nc = ws.cell(row=row, column=1, value=emp_name)
        nc.font = Font(name='Arial', size=9)
        nc.alignment = Alignment(horizontal='left', vertical='center')
        nc.border = thin_border()
        # Schichtzeit placeholder — VBA fills
        sc = ws.cell(row=row, column=2, value='')
        sc.font = Font(name='Arial', size=9)
        sc.alignment = Alignment(horizontal='center', vertical='center')
        sc.border = thin_border()
        # Day columns — VBA fills ✓ or absence reason
        for c in range(3, 8):
            dc = ws.cell(row=row, column=c, value='')
            dc.alignment = Alignment(horizontal='center', vertical='center')
            dc.font = Font(name='Arial', size=9)
            dc.border = thin_border()
        ws.row_dimensions[row].height = 16
        emp_rows.append(row)
        row += 1

    return row, {'name': dept_name, 'dept_row': dept_header_row, 'col_hdr': col_hdr_row, 'emp_rows': emp_rows}

row = 3
section_data = []
for dept_name, emps in SECTIONS:
    row, sdata = write_dept_section(ws_v, dept_name, emps, row)
    section_data.append(sdata)

# Blank row
row += 1

# Besonderheiten section
ws_v.cell(row=row, column=1, value='Besonderheiten:').font = Font(name='Arial', bold=True, size=10)
ws_v.cell(row=row, column=4, value='Abwesend').font = Font(name='Arial', bold=True, size=9)
ws_v.cell(row=row, column=5, value='Von - Bis').font = Font(name='Arial', bold=True, size=9)
beson_row = row
row += 1

# 5 blank note rows
for i in range(5):
    ws_v.row_dimensions[row].height = 14
    row += 1

row += 1

# Anwesenheitsliste section
anw_start_row = row
ws_v.cell(row=row, column=12, value='Anwesenheit').font = Font(name='Arial', bold=True, size=9)
row += 1

# All employees in alphabetical order for Anwesenheit
all_emp_names = sorted([e[0] for s in SECTIONS for e in s[1]])
for emp in all_emp_names:
    ws_v.cell(row=row, column=12, value=emp).font = Font(name='Arial', size=9)
    # Status placeholder — VBA fills
    ws_v.cell(row=row, column=13, value='').font = Font(name='Arial', size=9)
    ws_v.row_dimensions[row].height = 14
    row += 1

# Store section metadata as hidden named range or just in a special cell for VBA reference
# We'll store it as a JSON-like string in a far-right cell that VBA can parse
import json
meta = []
for sd in section_data:
    emp_list = []
    for sect_name, emps in SECTIONS:
        if sect_name == sd['name']:
            emp_list = [{'name': e[0], 'type': e[1]} for e in emps]
            break
    meta.append({
        'name': sd['name'],
        'dept_row': sd['dept_row'],
        'emp_rows': sd['emp_rows'],
        'employees': emp_list,
    })

# Store metadata in hidden area (column Z onward)
ws_v.cell(row=1, column=26, value='SECTION_META')
ws_v.cell(row=2, column=26, value=json.dumps(meta))
ws_v.column_dimensions['Z'].width = 5
ws_v.column_dimensions['Z'].hidden = True

# Store row references for VBA
ws_v.cell(row=3, column=26, value=f'BESON_ROW={beson_row}')
ws_v.cell(row=4, column=26, value=f'ANW_START={anw_start_row}')

wb.save(DST)
print("Saved:", DST)

# Print section data for VBA generation
print("\nSection data for VBA:")
for sd in meta:
    print(f"  {sd['name']}: dept_row={sd['dept_row']}, emp_rows={sd['emp_rows']}")
print(f"  beson_row={beson_row}, anw_start_row={anw_start_row}")
