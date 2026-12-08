# Store previews of the tracker (Athena QA of v3.15, Fix 92 item 3): Cover and BAS Summary as A4 landscape PNGs,
# rendered by LibreOffice headless (xlsx -> PDF) and pdftoppm (150 dpi), as the v3.9 previews were. Works on a copy:
# Cover fitted to one page, BAS Summary printed A1:G49 fitted to the page width (first page used), and Q1 marked
# lodged and paid on 20 Oct 2026 so the cover's "Next due" shows Q2, as in the earlier previews. The tracker itself
# is not changed.
#   python3 work/gst-v34/scripts/make_previews.py 3.16
import datetime as dt, os, shutil, subprocess, sys, tempfile, openpyxl

VERSION = sys.argv[1]
HERE = os.path.dirname(os.path.abspath(__file__))
DIR = os.path.normpath(os.path.join(HERE, '..', '..', 'store-assets', 'for-curtis')) + os.sep
SRC = DIR + f'Sole-Trader GST & BAS Tracker FY2026-27 v{VERSION}.xlsx'
for tool in ('soffice', 'pdftoppm', 'pdftotext'):
    if not shutil.which(tool): sys.exit(f'missing tool: {tool}')
tmp = tempfile.mkdtemp()
wb = openpyxl.load_workbook(SRC)
for n, tall in (('Cover', 1), ('BAS Summary', 0)):
    ws = wb[n]; ws.page_setup.paperSize = 9; ws.page_setup.orientation = 'landscape'
    ws.sheet_properties.pageSetUpPr.fitToPage = True; ws.page_setup.fitToWidth = 1; ws.page_setup.fitToHeight = tall
wb['BAS Summary'].print_area = 'A1:G49'
wb['BAS Summary']['B17'] = wb['BAS Summary']['B18'] = dt.datetime(2026, 10, 20)
wb.save(f'{tmp}/preview.xlsx')
subprocess.run(['soffice', f'-env:UserInstallation=file://{tmp}/lo', '--headless', '--convert-to', 'pdf',
                '--outdir', tmp, f'{tmp}/preview.xlsx'], check=True, capture_output=True, timeout=900)
pdf = f'{tmp}/preview.pdf'
def first_page(title):
    n = 1
    while True:
        t = subprocess.run(['pdftotext', '-f', str(n), '-l', str(n), pdf, '-'], capture_output=True, text=True)
        if t.returncode: sys.exit(f'no page starts with {title!r}')
        if t.stdout.startswith(title): return n
        n += 1
for name, title in (('cover', 'Sole-Trader GST & BAS Tracker'), ('bas-summary', 'BAS Summary')):
    p = str(first_page(title))
    subprocess.run(['pdftoppm', '-r', '150', '-png', '-singlefile', '-f', p, '-l', p, pdf,
                    f'{DIR}preview-v{VERSION}-{name}'], check=True)
    print('saved', f'{DIR}preview-v{VERSION}-{name}.png')
shutil.rmtree(tmp)
