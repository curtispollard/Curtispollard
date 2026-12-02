"""Spreadsheet cover-tab style spec (JSON) + a reference workbook Daedalus can copy styles from.
Run after build_kit.py (it uses the rendered reverse lockup PNG)."""
import json, os
from openpyxl import Workbook
from openpyxl.styles import PatternFill, Font, Alignment, Border, Side
from openpyxl.drawing.image import Image as XLImage
from PIL import Image

KIT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
OUT = f"{KIT}/spreadsheet"; os.makedirs(OUT, exist_ok=True)
INK, GOLD, PAPER, SAND, SAGE, DEEP, WHITE = "183A2F", "E1A32A", "F6F1E7", "E9E1D0", "4F6B5F", "8A5B0C", "FFFFFF"
TITLE_FONT, BODY_FONT = "Fraunces", "Manrope"   # Excel fallback if not installed: Georgia / Arial

SPEC = {
  "applies_to": "Sole-Trader GST & BAS Tracker FY2026-27 (and every Fair Go Admin Co. workbook)",
  "fonts": {
    "title": {"family": "Fraunces", "weight": "SemiBold (600)", "excel_fallback": "Georgia", "google_sheets": "Fraunces (Font menu > More fonts)"},
    "body":  {"family": "Manrope", "weight": "Regular 400 / Bold 700", "excel_fallback": "Arial", "google_sheets": "Manrope (Font menu > More fonts)"},
    "note": "Customers may not have Fraunces/Manrope installed in Excel. The logo is an image, so it always renders exactly; text falls back cleanly to Georgia/Arial. Never use Comic, Calibri Light or decorative fonts."
  },
  "colours": {"ink": f"#{INK}", "gold": f"#{GOLD}", "paper": f"#{PAPER}", "sand": f"#{SAND}", "sage": f"#{SAGE}", "gold_deep": f"#{DEEP}", "white": f"#{WHITE}"},
  "cover_tab": {
    "tab": {"name": "Cover", "position": 1, "tab_colour": f"#{INK}", "gridlines": False, "zoom": 100, "freeze": None},
    "columns": {"A": 3, "B:E": 16, "F:G": 19, "H": 3, "unit": "Excel character widths"},
    "sheet_background": f"#{PAPER} (fill A1:H40)",
    "header_band": {
      "range": "B2:G9", "fill": f"#{INK}", "row_heights_pt": {"2": 10, "3": 50, "4": 12, "5": 34, "6": 34, "7": 18, "8": 10, "9": 18},
      "logo": {"file": "logo/png/fgac-lockup-horizontal-reverse-512.png", "anchor": "B3", "height_px": 64, "note": "Reverse lockup, transparent PNG, never stretched."},
      "title": {"cell": "B5 (merge B5:G6)", "text": "Sole-Trader GST & BAS Tracker", "font": "Fraunces 26 pt, SemiBold", "colour": f"#{PAPER}", "align": "left, vertical bottom"},
      "subtitle": {"cell": "B7 (merge B7:G7)", "text": "FY2026-27 · 1 Jul 2026 to 30 Jun 2027 · v3.3", "font": "Manrope 10 pt", "colour": f"#{PAPER}"},
      "double_rule": {"cells": "B8:C8", "border": "bottom, style DOUBLE", "colour": f"#{GOLD}",
                      "note": "The accountant's double rule: always two lines, always gold on the cover band, never wider than the title."}
    },
    "start_here": {"range": "B11:E15", "label": {"cell": "B11", "text": "START HERE", "font": "Manrope 9 pt Bold, letter-spaced caps", "colour": f"#{DEEP}"},
                   "items": {"font": "Manrope 11 pt", "colour": f"#{INK}", "checkbox": "Use real checkboxes (Insert > Checkbox) or a ☐ glyph"}},
    "next_due_card": {"range": "F11:G13", "fill": f"#{SAND}", "label": "NEXT DUE (Manrope 9 pt Bold, #{0})".format(DEEP),
                      "value": "Fraunces 15 pt SemiBold, ink; formula-driven from the BAS quarters tab"},
    "disclaimer": {"cell": "B17 (merge B17:G18)", "text": "A record-keeping and calculation tool for your own use. We are not a registered tax or BAS agent.",
                   "font": "Manrope 9 pt", "colour": f"#{SAGE}"}
  },
  "data_tabs": {
    "tab_colour": f"#{SAGE}",
    "table_header_row": {"fill": f"#{INK}", "font": "Manrope 10 pt Bold", "colour": f"#{PAPER}", "height_pt": 22, "freeze_below": True},
    "banding": [f"#{WHITE}", f"#{PAPER}"],
    "input_cells": {"fill": f"#{SAND}", "font_colour": f"#{INK}", "note": "Only cells the user types in are Sand; formula cells stay white/paper and are locked."},
    "totals_row": {"font": "Manrope 10 pt Bold", "border": f"top THIN #{INK}; bottom DOUBLE #{INK}", "note": "Double rule under every total that balances, the brand motif in working form."},
    "borders": f"Horizontal hairlines #{SAND} only; no vertical gridlines.",
    "number_formats": {"currency": "$#,##0.00;-$#,##0.00", "date": "d mmm yyyy", "percent": "0.0%"},
    "links": f"#{DEEP}, underlined"
  },
  "accessibility": "Ink on Paper 11.1:1, Paper on Ink 11.1:1, Wattle Deep on Paper 5.2:1, Gum Sage on Paper 5.2:1 (all WCAG AA). Wattle Gold is decorative only on light fills (1.97:1): never use it for text there.",
  "dont": ["No gradients, shadows or WordArt", "No gold text on paper/white", "Don't stretch the logo image", "Don't add a third rule or change the rule to single"]
}

def build():
    json.dump(SPEC, open(f"{OUT}/cover-tab-spec.json", "w"), indent=2, ensure_ascii=False)
    wb = Workbook(); ws = wb.active; ws.title = "Cover"
    ws.sheet_properties.tabColor = INK; ws.sheet_view.showGridLines = False
    fill = lambda c: PatternFill("solid", fgColor=c)
    ws.column_dimensions["A"].width = 3; ws.column_dimensions["H"].width = 3
    for c in "BCDE": ws.column_dimensions[c].width = 16
    for c in "FG": ws.column_dimensions[c].width = 19
    for r in range(1, 41):
        for c in "ABCDEFGH": ws[f"{c}{r}"].fill = fill(PAPER)
    for r, h in SPEC["cover_tab"]["header_band"]["row_heights_pt"].items(): ws.row_dimensions[int(r)].height = h
    for r in range(2, 10):
        for c in "BCDEFG": ws[f"{c}{r}"].fill = fill(INK)
    # logo
    src = f"{KIT}/logo/png/fgac-lockup-horizontal-reverse-512.png"
    im = Image.open(src); h = 64; w = round(im.width * h / im.height)
    tmp = f"{OUT}/_logo.png"; im.resize((w * 2, h * 2), Image.LANCZOS).save(tmp)
    xi = XLImage(tmp); xi.width, xi.height = w, h; ws.add_image(xi, "B3")
    ws.merge_cells("B5:G6"); ws["B5"] = "Sole-Trader GST & BAS Tracker"
    ws["B5"].font = Font(name=TITLE_FONT, size=26, bold=True, color=PAPER); ws["B5"].alignment = Alignment(vertical="bottom", indent=1)
    ws.merge_cells("B7:G7"); ws["B7"] = "FY2026-27 · 1 Jul 2026 to 30 Jun 2027 · v3.3"
    ws["B7"].font = Font(name=BODY_FONT, size=10, color=PAPER); ws["B7"].alignment = Alignment(indent=1, vertical="center")
    dbl = Side(style="double", color=GOLD)
    for c in "BC": ws[f"{c}8"].border = Border(bottom=dbl)
    ws["B11"] = "START HERE"; ws["B11"].font = Font(name=BODY_FONT, size=9, bold=True, color=DEEP)
    for i, t in enumerate(["☐  Enter your ABN details and GST start date", "☐  Log income and expenses as you go",
                           "☐  Check the BAS tab, then lodge with the ATO"]):
        ws[f"B{12+i}"] = t; ws[f"B{12+i}"].font = Font(name=BODY_FONT, size=11, color=INK)
    for r in range(11, 14):
        for c in "FG": ws[f"{c}{r}"].fill = fill(SAND)
    ws["F11"] = "NEXT DUE"; ws["F11"].font = Font(name=BODY_FONT, size=9, bold=True, color=DEEP); ws["F11"].alignment = Alignment(indent=1)
    ws.merge_cells("F12:G13"); ws["F12"] = "Q2 BAS · Mon 1 Mar 2027"
    ws["F12"].font = Font(name=TITLE_FONT, size=15, bold=True, color=INK); ws["F12"].alignment = Alignment(indent=1, vertical="center")
    ws.row_dimensions[12].height = 20; ws.row_dimensions[13].height = 20
    ws.merge_cells("B17:G18"); ws["B17"] = SPEC["cover_tab"]["disclaimer"]["text"]
    ws["B17"].font = Font(name=BODY_FONT, size=9, color=SAGE); ws["B17"].alignment = Alignment(wrap_text=True, vertical="top")
    # data-tab style sample
    d = wb.create_sheet("Style sample"); d.sheet_properties.tabColor = SAGE; d.sheet_view.showGridLines = False
    hdr = ["Date", "Description", "Amount", "GST", "Category"]
    for i, (h_, w_) in enumerate(zip(hdr, (14, 34, 14, 12, 18))):
        c = d.cell(row=1, column=i + 1, value=h_); c.fill = fill(INK); c.font = Font(name=BODY_FONT, size=10, bold=True, color=PAPER)
        c.alignment = Alignment(vertical="center", horizontal="right" if i in (2, 3) else "left")
        d.column_dimensions[c.column_letter].width = w_
    d.row_dimensions[1].height = 22; d.freeze_panes = "A2"
    hair = Side(style="thin", color=SAND)
    import datetime as _dt
    rows = [(_dt.date(2026, 7, 1), "Sample row (input)", 100, 0, "Sales"), (_dt.date(2026, 7, 2), "Sample row (input)", 50, 0, "Sales")]
    for r, row in enumerate(rows, start=2):
        for ci, v in enumerate(row, start=1):
            c = d.cell(row=r, column=ci, value=v); c.font = Font(name=BODY_FONT, size=10, color=INK)
            c.fill = fill(SAND if ci in (1, 2, 3, 5) else (WHITE if r % 2 == 0 else PAPER)); c.border = Border(bottom=hair)
            if ci in (3, 4): c.number_format = "$#,##0.00;-$#,##0.00"
            if ci == 1: c.number_format = "d mmm yyyy"
    t = 4
    d.cell(row=t, column=2, value="Total").font = Font(name=BODY_FONT, size=10, bold=True, color=INK)
    for ci, f in ((3, "=SUM(C2:C3)"), (4, "=SUM(D2:D3)")):
        c = d.cell(row=t, column=ci, value=f); c.number_format = "$#,##0.00;-$#,##0.00"
        c.font = Font(name=BODY_FONT, size=10, bold=True, color=INK)
    for ci in range(1, 6):
        d.cell(row=t, column=ci).border = Border(top=Side(style="thin", color=INK), bottom=Side(style="double", color=INK))
    d["A6"] = "Style sample only: Sand = input cells; totals carry the double rule. Not real data."
    d["A6"].font = Font(name=BODY_FONT, size=9, color=SAGE)
    for sh in (ws, d):
        sh.page_setup.orientation = "landscape"; sh.page_setup.fitToWidth = 1; sh.page_setup.fitToHeight = 0
        sh.sheet_properties.pageSetUpPr.fitToPage = True
    ws.print_area = "A1:H20"
    wb.save(f"{OUT}/cover-tab-reference.xlsx"); os.remove(tmp)

if __name__ == "__main__":
    build(); print("ok")
