# v3.7.1: branding only. Cover tab + logo in each sheet's row-1 band + heading colours -> brand.
# No formula, value, validation, defined name or cell reference in the existing sheets is changed.
import copy, openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.drawing.image import Image as XLImage
from openpyxl.drawing.spreadsheet_drawing import OneCellAnchor, AnchorMarker
from openpyxl.drawing.xdr import XDRPositiveSize2D
from openpyxl.utils.units import pixels_to_EMU
from openpyxl.utils import get_column_letter as L

SP = '/tmp/claude-0/-home-user/c4d0ab43-6fbf-568d-a19e-3d9b1cb766a6/scratchpad/'
SRC = SP + 'store-assets/for-curtis/Sole-Trader GST & BAS Tracker FY2026-27 v3.7.xlsx'
OUT = SP + 'store-assets/for-curtis/Sole-Trader GST & BAS Tracker FY2026-27 v3.7.1.xlsx'
LOGO = SP + 'store-assets/brand-kit/logo/png/fgac-lockup-horizontal-reverse-512.png'
LW, LH = 512, 182

INK, GOLD, PAPER, SAND, SAGE, GDEEP = '00183A2F', '00E1A32A', '00F6F1E7', '00E9E1D0', '004F6B5F', '008A5B0C'
FILL_MAP = {'001F4D3A': INK}
FONT_MAP = {'001F4D3A': INK, '00E0A526': GOLD}
TAB_MAP = {'001F4D3A': INK, '00E0A526': GOLD}

wb = openpyxl.load_workbook(SRC)
orig = list(wb.sheetnames)

# 1. heading colours (styles only)
for ws in wb:
    for row in ws.iter_rows():
        for c in row:
            f = c.fill
            if f is not None and f.fill_type == 'solid' and f.fgColor.type == 'rgb' and f.fgColor.rgb in FILL_MAP:
                c.fill = PatternFill('solid', fgColor=FILL_MAP[f.fgColor.rgb])
            fo = c.font
            if fo is not None and fo.color is not None and fo.color.type == 'rgb' and fo.color.rgb in FONT_MAP:
                nf = copy.copy(fo); nf.color = FONT_MAP[fo.color.rgb]; c.font = nf
    tc = ws.sheet_properties.tabColor
    if tc is not None and tc.rgb in TAB_MAP:
        ws.sheet_properties.tabColor = TAB_MAP[tc.rgb]

def colpx(ws, i):
    w = ws.column_dimensions[L(i)].width or 8.43
    return int(w * 7 + 5)

def place(ws, col0, row0, xoff, yoff, w, h):
    img = XLImage(LOGO); img.width, img.height = w, h
    m = AnchorMarker(col=col0, colOff=pixels_to_EMU(xoff), row=row0, rowOff=pixels_to_EMU(yoff))
    img.anchor = OneCellAnchor(_from=m, ext=XDRPositiveSize2D(pixels_to_EMU(w), pixels_to_EMU(h)))
    ws.add_image(img)

# 2. small logo in the row-1 title band, right end (row 1 = 30pt = 40px; logo 28px tall, aspect kept)
H = 28; W = round(H * LW / LH)   # 79 x 28
for ws in wb:
    band = [c.column for c in ws[1] if c.fill.fill_type == 'solid' and c.fill.fgColor.rgb == INK]
    last = band[-1]
    # walk left from the band end until there is room for the logo + 10px margin
    need, col = W + 10, last
    acc = colpx(ws, col)
    while acc < need and col > 1:
        col -= 1; acc += colpx(ws, col)
    xoff = acc - need
    place(ws, col - 1, 0, xoff, 6, W, H)

# 3. Cover tab per cover-tab-spec.json
cv = wb.create_sheet('Cover', 0)
cv.sheet_properties.tabColor = INK
cv.sheet_view.showGridLines = False
cv.sheet_view.zoomScale = 100
for k, w in {'A': 3, 'B': 16, 'C': 16, 'D': 16, 'E': 16, 'F': 19, 'G': 19, 'H': 3}.items():
    cv.column_dimensions[k].width = w
paper = PatternFill('solid', fgColor=PAPER); ink = PatternFill('solid', fgColor=INK); sand = PatternFill('solid', fgColor=SAND)
for r in range(1, 41):
    for c in range(1, 9):
        cv.cell(r, c).fill = paper
for r in range(2, 10):
    for c in range(2, 8):
        cv.cell(r, c).fill = ink
for r, h in {2: 10, 3: 50, 4: 12, 5: 34, 6: 34, 7: 18, 8: 10, 9: 18, 12: 20, 13: 20}.items():
    cv.row_dimensions[r].height = h
place(cv, 1, 2, 0, 0, round(64 * LW / LH), 64)   # B3, 64px tall, 180x64
cv.merge_cells('B5:G6')
cv['B5'] = 'Sole-Trader GST & BAS Tracker'
cv['B5'].font = Font(name='Fraunces', size=26, bold=True, color=PAPER)
cv['B5'].alignment = Alignment(horizontal='left', vertical='bottom')
cv.merge_cells('B7:G7')
cv['B7'] = 'FY2026-27 · 1 Jul 2026 to 30 Jun 2027 · v3.7.1'
cv['B7'].font = Font(name='Manrope', size=10, color=PAPER)
cv['B7'].alignment = Alignment(horizontal='left', vertical='center')
dbl = Border(bottom=Side(style='double', color=GOLD))
cv['B8'].border = dbl; cv['C8'].border = dbl
cv['B11'] = 'START HERE'
cv['B11'].font = Font(name='Manrope', size=9, bold=True, color=GDEEP)
items = ['☐  Fill in Settings once (GST registration, accounting basis)',
         '☐  Record each sale on Income and each purchase on Expenses',
         '☐  Each quarter, check BAS Summary and its Checks section',
         '☐  Read Start Here and Rules & Sources before you lodge']
for i, t in enumerate(items):
    cell = cv.cell(12 + i, 2, t); cell.font = Font(name='Manrope', size=11, color=INK)
    cell.alignment = Alignment(vertical='center')
cv['F11'] = 'NEXT DUE'
cv['F11'].font = Font(name='Manrope', size=9, bold=True, color=GDEEP)
cv['F11'].fill = sand; cv['G11'].fill = sand
cv.merge_cells('F12:G13')
for r in (12, 13):
    for c in (6, 7):
        cv.cell(r, c).fill = sand
q = []
for i, col in enumerate('BCDE', 1):
    q.append((f"'BAS Summary'!{col}17", f"\"Q{i} BAS · \"&IFERROR(TEXT('BAS Summary'!{col}7,\"ddd d mmm yyyy\"),\"see Settings\")"))
f = '"All quarters lodged"'
for lod, txt in reversed(q):
    f = f'IF({lod}="",{txt},{f})'
cv['F12'] = f'=IF(GST_REG="No","Not GST-registered",{f})'
cv['F12'].font = Font(name='Fraunces', size=15, bold=True, color=INK)
cv['F12'].alignment = Alignment(horizontal='left', vertical='center', wrap_text=True)
cv.merge_cells('B17:G18')
cv['B17'] = 'A record-keeping and calculation tool for your own use. We are not a registered tax or BAS agent.'
cv['B17'].font = Font(name='Manrope', size=9, color=SAGE)
cv['B17'].alignment = Alignment(wrap_text=True, vertical='top')
cv.protection.sheet = False

for ws in wb:
    ws.sheet_view.tabSelected = False
cv.sheet_view.tabSelected = True
wb.active = 0
wb.calculation.fullCalcOnLoad = True
wb.save(OUT)
print(OUT)
