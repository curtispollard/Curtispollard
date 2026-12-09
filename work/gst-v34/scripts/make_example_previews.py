# Payhip gallery previews WITH EXAMPLE DATA (Hermes review of the v3.16 previews: the BAS Summary showed all zeros
# and its first Checks label was cut off). Works on a COPY of the shipped tracker, which is never changed:
#   - fills one quarter (Q1 FY2026-27) with clearly fictional sample entries: 5 sales (one GST-free exported
#     service) and 7 purchases (one held back: no tax invoice yet, so its credit stays out of 1B and Checks flags it)
#   - business name reads "EXAMPLE DATA · Wattle Lane Design (fictional)", and every PNG carries an
#     "Example data" ribbon
#   - v3.17: the Start Here "Licensed to" field holds the same fictional name, so the BAS Summary shows
#     "Licensed to Wattle Lane Design (fictional) · Single-user licence · © 2026 Curtis Pollard" under the business line
#   - widens / wraps the label and note columns so no label is cut off, and crops the page margins
#   - recalculates with LibreOffice headless under faketime (today = 12 Oct 2026, so Q1 is "Due soon")
#   - renders with pdftoppm and scales each image to 1600 px wide
# Outputs (work/store-assets/for-curtis/): preview-v<VER>-cover.png, preview-v<VER>-bas-summary.png,
# preview-v<VER>-income.png, preview-v<VER>-expenses.png
#   python3 work/gst-v34/scripts/make_example_previews.py 3.19
import datetime as dt, os, shutil, subprocess, sys, tempfile, openpyxl
from openpyxl.styles import Alignment
from PIL import Image, ImageChops, ImageDraw, ImageFont

VERSION = sys.argv[1] if len(sys.argv) > 1 else '3.19'
TODAY = '2026-10-12'
HERE = os.path.dirname(os.path.abspath(__file__))
DIR = os.path.normpath(os.path.join(HERE, '..', '..', 'store-assets', 'for-curtis')) + os.sep
SRC = DIR + f'Sole-Trader GST & BAS Tracker FY2026-27 v{VERSION}.xlsx'
WIDTH = 1600
NOTES = {'expenses': 'Note: GST credits total $348.40, less $35.00 held back pending a tax invoice (the $385 proof prints) = 1B $313.40.'}
FONT = '/usr/share/fonts/opentype/inter/Inter-SemiBold.otf'
for tool in ('soffice', 'pdftoppm', 'pdftotext', 'faketime'):
    if not shutil.which(tool): sys.exit(f'missing tool: {tool}')
D = dt.datetime
SALES = [  # date, ref, customer, description, amount incl. GST, treatment
    (D(2026, 7, 3), 'INV-101', 'Harbourside Cafe', 'Logo refresh', 2200, 'Taxable (GST)'),
    (D(2026, 7, 18), 'INV-102', 'Gumleaf Yoga', 'Website banners', 1320, 'Taxable (GST)'),
    (D(2026, 8, 5), 'INV-103', 'Kestrel Books', 'Book cover design', 1650, 'Taxable (GST)'),
    (D(2026, 8, 22), 'INV-104', 'Studio North (NZ)', 'Brand guide (exported service)', 1800, 'GST-free'),
    (D(2026, 9, 9), 'INV-105', 'Kestrel Books', 'Illustration licence', 880, 'Taxable (GST)'),
]
BUYS = [  # date, supplier, description, category, amount, status, business use, capital, tax invoice
    (D(2026, 7, 4), 'Pixelworks Software', 'Design app, monthly', 'Software & subscriptions', 66, 'GST included', None, 'No', 'Yes'),
    (D(2026, 7, 12), 'Corner Stationers', 'Printer ink and paper', 'Office supplies', 132, 'GST included', None, 'No', 'Yes'),
    (D(2026, 8, 1), 'Tech Depot', 'Laptop', 'Tools & equipment', 2750, 'GST included', None, 'Yes', 'Yes'),
    (D(2026, 8, 15), 'Telco', 'Phone and internet, August', 'Phone & internet', 99, 'GST included', 0.6, 'No', 'Yes'),
    (D(2026, 9, 2), 'Proof Print House', 'Client proof prints', 'Materials & stock', 385, 'GST included', None, 'No', 'No'),
    (D(2026, 9, 20), 'Bank', 'Account fee', 'Bank & merchant fees', 10, 'Input-taxed (e.g. account fees, interest)', None, 'No', 'No'),
    (D(2026, 9, 25), 'Hive Co-working', 'Desk hire, September', 'Rent & workspace', 440, 'GST included', None, 'No', 'Yes'),
]

tmp = tempfile.mkdtemp()
wb = openpyxl.load_workbook(SRC)
wb['Settings']['C4'] = 'EXAMPLE DATA · Wattle Lane Design (fictional)'
LICENSED = 'Wattle Lane Design (fictional)'
if wb['Start Here']['B4'].value == 'Licensed to (your business name)':  # v3.17 and later
    wb['Start Here']['C4'] = LICENSED
inc, exp, bas = wb['Income'], wb['Expenses'], wb['BAS Summary']
for i, (d, ref, cust, desc, amt, tr) in enumerate(SALES):
    r = 5 + i
    for col, v in zip('ABCDEF', (d, ref, cust, desc, amt, tr)): inc[f'{col}{r}'] = v
for i, (d, sup, desc, cat, amt, st, use, cap, inv) in enumerate(BUYS):
    r = 5 + i
    for col, v in zip('ABCDEFGHI', (d, sup, desc, cat, amt, st, use, cap, inv)):
        if v is not None: exp[f'{col}{r}'] = v

def page(ws, area, tall=1):
    ws.print_area = area
    ws.page_setup.paperSize = 9; ws.page_setup.orientation = 'landscape'
    ws.sheet_properties.pageSetUpPr.fitToPage = True; ws.page_setup.fitToWidth = 1; ws.page_setup.fitToHeight = tall
    ws.print_title_rows = None
    ws.oddHeader.center.text = ws.oddFooter.center.text = None
    ws.page_margins.left = ws.page_margins.right = ws.page_margins.top = ws.page_margins.bottom = 0.3
    ws.page_margins.header = ws.page_margins.footer = 0

def wrap(ws, rng):
    for row in ws[rng]:
        for c in row:
            a = c.alignment
            c.alignment = Alignment(horizontal=a.horizontal, vertical='center', wrap_text=True, indent=a.indent)

page(wb['Cover'], 'A1:H20')
# BAS Summary: wider label and note columns, wrapped text, taller rows where a label needs two lines
bas.column_dimensions['A'].width = 64
bas.column_dimensions['G'].width = 92
wrap(bas, 'G7:G19'); wrap(bas, 'A22:A22'); wrap(bas, 'A29:A37')
for row in bas['A6:F19']:
    for c in row:
        a = c.alignment
        c.alignment = Alignment(horizontal=a.horizontal, vertical='center', wrap_text=a.wrap_text, indent=a.indent)
for r in (34, 37):  # long notes beside a check: wrap them across C:G instead of running off the page
    bas.merge_cells(f'C{r}:G{r}'); wrap(bas, f'C{r}:C{r}')
for r in (25, 26):
    for c in bas[f'A{r}:B{r}'][0]:
        a = c.alignment
        c.alignment = Alignment(horizontal=a.horizontal, vertical='center', wrap_text=a.wrap_text, indent=a.indent)
for r, h in {7: 30, 11: 30, 34: 30, 12: 44, 15: 58, 16: 58, 19: 30, 29: 66, 35: 30, 37: 58}.items():
    bas.row_dimensions[r].height = h
bas.column_dimensions['C'].width = 17
page(bas, 'A1:G41')
# Income and Expenses: the example rows only
inc.column_dimensions['J'].width = 24
page(inc, f'A1:L{5 + len(SALES) + 1}')
exp.column_dimensions['M'].width = 30
page(exp, f'A1:P{5 + len(BUYS) + 1}')
wb.save(f'{tmp}/preview.xlsx')

# recalculate (fixed "today") then print to PDF
subprocess.run(['faketime', f'{TODAY} 10:00:00', 'soffice', f'-env:UserInstallation=file://{tmp}/lo', '--headless',
                '--calc', '--convert-to', 'xlsx', '--outdir', f'{tmp}/calc', f'{tmp}/preview.xlsx'],
               check=True, capture_output=True, timeout=900)
calc = openpyxl.load_workbook(f'{tmp}/calc/preview.xlsx', data_only=True)['BAS Summary']
print('Q1  G1', calc['B8'].value, ' G2+G3', calc['B9'].value, ' 1A', calc['B11'].value, ' 1B', calc['B12'].value,
      ' net', calc['B13'].value, ' G10', calc['B15'].value, ' G11', calc['B16'].value, ' issues', calc['B33'].value,
      ' held back', calc['B34'].value, ' status', calc['B19'].value)
print('A4', calc['A4'].value)
subprocess.run(['faketime', f'{TODAY} 10:00:00', 'soffice', f'-env:UserInstallation=file://{tmp}/lo', '--headless',
                '--convert-to', 'pdf', '--outdir', tmp, f'{tmp}/preview.xlsx'], check=True, capture_output=True, timeout=900)
pdf = f'{tmp}/preview.pdf'

def first_page(title):
    n = 1
    while True:
        t = subprocess.run(['pdftotext', '-f', str(n), '-l', str(n), pdf, '-'], capture_output=True, text=True)
        if t.returncode: sys.exit(f'no page starts with {title!r}')
        if t.stdout.lstrip().startswith(title): return n
        n += 1

def finish(png, note=None):
    im = Image.open(png).convert('RGB')
    bg = Image.new('RGB', im.size, (255, 255, 255))
    box = ImageChops.difference(im, bg).getbbox()
    pad = 24
    im = im.crop((max(box[0] - pad, 0), max(box[1] - pad, 0), min(box[2] + pad, im.width), min(box[3] + pad, im.height)))
    im = im.resize((WIDTH, round(im.height * WIDTH / im.width)), Image.LANCZOS)
    # "Example data" ribbon above the sheet
    band = 64
    out = Image.new('RGB', (WIDTH, im.height + band), (255, 255, 255))
    out.paste(im, (0, band))
    dr = ImageDraw.Draw(out)
    dr.rectangle((0, 0, WIDTH, band - 10), fill=(232, 168, 48))
    f = ImageFont.truetype(FONT, 30)
    dr.text((24, (band - 10) // 2), 'EXAMPLE DATA  ·  fictional business and figures, to show how the tracker works',
            font=f, fill=(24, 58, 47), anchor='lm')
    if note:  # explanatory strip under the sheet
        f2 = ImageFont.truetype(FONT, 26)
        strip = Image.new('RGB', (WIDTH, 70), (244, 239, 228))
        ImageDraw.Draw(strip).text((24, 35), note, font=f2, fill=(24, 58, 47), anchor='lm')
        full = Image.new('RGB', (WIDTH, out.height + 70), (255, 255, 255))
        full.paste(out, (0, 0)); full.paste(strip, (0, out.height)); out = full
    out.save(png, optimize=True)

for name, title in (('cover', 'Sole-Trader GST & BAS Tracker'), ('bas-summary', 'BAS Summary'),
                    ('income', 'Income'), ('expenses', 'Expenses')):
    p = str(first_page(title))
    out = f'{DIR}preview-v{VERSION}-{name}'
    subprocess.run(['pdftoppm', '-r', '220', '-png', '-singlefile', '-f', p, '-l', p, pdf, out], check=True)
    finish(out + '.png', NOTES.get(name))
    print('saved', out + '.png')
shutil.rmtree(tmp)
