# Cached formula results for a shipped tracker (Curtis, 9 Dec 2026: "Why in the example on the sheet does it show all
# zeros?"). openpyxl writes every formula with an empty cached value (<v></v>) and relies on fullCalcOnLoad, so Excel
# desktop and Google Sheets recalculate on open, but iPhone/iPad Quick Look (Mail, Files), Mac Quick Look and other
# viewers show 0 or blank. A plain LibreOffice round-trip (soffice --convert-to xlsx) rewrites the whole file: its own
# styles, fonts and colours, shared strings, data-validation and defined-name XML, column widths in its own units,
# docProps creator, and it drops openpyxl's inline rich text form. So instead this:
#   1  recalculates a COPY in LibreOffice headless (faketime, so TODAY() is fixed), and
#   2  injects only the computed results into the ORIGINAL file: each formula cell's empty <v></v> gets the value
#      (t="str" for text, t="b" for TRUE/FALSE, t="e" for an error value, plain for numbers and dates).
# Every other byte of every part (formulas, styles, validation, protection, names, print settings, footers,
# docProps, fullCalcOnLoad) is copied unchanged. Excel still recalculates on open (fullCalcOnLoad stays on).
#   python3 work/gst-v34/scripts/cache_values.py <in.xlsx> <out.xlsx> [YYYY-MM-DD]
import os, re, shutil, subprocess, sys, tempfile, zipfile
import xml.etree.ElementTree as ET
from xml.sax.saxutils import escape

NS = {'m': 'http://schemas.openxmlformats.org/spreadsheetml/2006/main',
      'r': 'http://schemas.openxmlformats.org/officeDocument/2006/relationships',
      'p': 'http://schemas.openxmlformats.org/package/2006/relationships'}

def sheet_parts(z):
    """sheet name -> part path (xl/worksheets/sheetN.xml), from workbook.xml and its rels."""
    wb = ET.fromstring(z.read('xl/workbook.xml'))
    rels = ET.fromstring(z.read('xl/_rels/workbook.xml.rels'))
    tgt = {r.get('Id'): r.get('Target') for r in rels.findall('p:Relationship', NS)}
    out = {}
    for s in wb.find('m:sheets', NS).findall('m:sheet', NS):
        t = tgt[s.get(f'{{{NS["r"]}}}id')].lstrip('/')
        out[s.get('name')] = t if t.startswith('xl/') else 'xl/' + t
    return out

def computed(path):
    """{sheet: {ref: (t, text)}} for every formula cell of a LibreOffice-saved xlsx."""
    with zipfile.ZipFile(path) as z:
        sst = []
        if 'xl/sharedStrings.xml' in z.namelist():
            for si in ET.fromstring(z.read('xl/sharedStrings.xml')).findall('m:si', NS):
                sst.append(''.join(t.text or '' for t in si.iter(f'{{{NS["m"]}}}t')))
        res = {}
        for name, part in sheet_parts(z).items():
            cells = {}
            for c in ET.fromstring(z.read(part)).iter(f'{{{NS["m"]}}}c'):
                if c.find('m:f', NS) is None: continue
                t, v = c.get('t', 'n'), c.find('m:v', NS)
                text = v.text if v is not None and v.text is not None else ''
                if t == 's': t, text = 'str', sst[int(text)]
                cells[c.get('r')] = (t, text)
            res[name] = cells
    return res

CELL = re.compile(r'<c r="([A-Z]+[0-9]+)"([^>]*)>(<f[^>]*>.*?</f>|<f[^>]*/>)<v>([^<]*)</v></c>', re.S)

def inject(src, dst, today='2026-12-09'):
    tmp = tempfile.mkdtemp()
    try:
        shutil.copy(src, f'{tmp}/in.xlsx')
        subprocess.run(['timeout', '900', 'faketime', f'{today} 10:00:00', 'soffice',
                        f'-env:UserInstallation=file://{tmp}/lo', '--headless', '--calc', '--convert-to', 'xlsx',
                        '--outdir', f'{tmp}/out', f'{tmp}/in.xlsx'], check=True, capture_output=True)
        vals = computed(f'{tmp}/out/in.xlsx')
        stats = {'formulas': 0, 'cached': 0, 'missing': []}
        with zipfile.ZipFile(src) as zin, zipfile.ZipFile(f'{tmp}/new.xlsx', 'w', zipfile.ZIP_DEFLATED) as zout:
            parts = {p: n for n, p in sheet_parts(zin).items()}
            for item in zin.infolist():
                data = zin.read(item.filename)
                if item.filename in parts:
                    sv = vals.get(parts[item.filename], {})
                    def fill(m):
                        ref, attrs, f, old = m.groups()
                        stats['formulas'] += 1
                        if ref not in sv:
                            stats['missing'].append((parts[item.filename], ref)); return m.group(0)
                        t, text = sv[ref]
                        attrs = re.sub(r'\s+t="[^"]*"', '', attrs)
                        if t == 'n':   tt = ''
                        elif t == 'b': tt = ' t="b"'
                        elif t == 'e': tt = ' t="e"'
                        else:          tt = ' t="str"'
                        stats['cached'] += 1
                        return f'<c r="{ref}"{attrs}{tt}>{f}<v>{escape(text)}</v></c>'
                    data = CELL.sub(fill, data.decode('utf-8')).encode('utf-8')
                zout.writestr(item, data)
        assert not stats['missing'], stats['missing'][:10]
        shutil.copy(f'{tmp}/new.xlsx', dst)
        return stats
    finally:
        shutil.rmtree(tmp)

if __name__ == '__main__':
    s = inject(sys.argv[1], sys.argv[2], *(sys.argv[3:4]))
    print('saved', sys.argv[2], f"formulas {s['formulas']}, cached {s['cached']}")
