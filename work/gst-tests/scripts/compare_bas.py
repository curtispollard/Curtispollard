# No-regression proof for a tracker change that must not move any BAS figure (v3.17: licence, metadata, notes, Checks).
# Compares two run_all.sh outputs (the run/ directory, copied after a run on the old and on the new tracker): for every
# recalculated case present in both, BAS Summary G1 (row 8), G2+G3 (9), input-taxed (10), 1A (11), 1B (12), net GST (13),
# G10 (15), G11 (16), G2 (44), G3 (45) and the whole-dollar G1/1A/1B (39-41), quarters Q1-Q4 and FY total (B:F).
# Cases only in the new run (the new version's own tests) are listed, not compared.
#   python3 work/gst-tests/scripts/compare_bas.py <old run dir> <new run dir>
import glob, os, sys, openpyxl
OLD, NEW = sys.argv[1], sys.argv[2]
ROWS = {8: 'G1', 9: 'G2+G3', 10: 'input-taxed', 11: '1A', 12: '1B', 13: 'net', 15: 'G10', 16: 'G11', 44: 'G2', 45: 'G3',
        39: 'G1 $', 40: '1A $', 41: '1B $'}
files = sorted(os.path.relpath(p, NEW) for p in glob.glob(f'{NEW}/**/*.xlsx', recursive=True)
               if '/calc' in p or '/rt/out/' in p)
n = cells = 0; diffs, only_new = [], []
for rel in files:
    if not os.path.exists(f'{OLD}/{rel}'): only_new.append(rel); continue
    a = openpyxl.load_workbook(f'{OLD}/{rel}', data_only=True, read_only=True)['BAS Summary']
    b = openpyxl.load_workbook(f'{NEW}/{rel}', data_only=True, read_only=True)['BAS Summary']
    av = {(r, c): x.value for r, row in enumerate(a.iter_rows(min_row=1, max_row=45, max_col=6), 1) for c, x in enumerate(row, 1)}
    bv = {(r, c): x.value for r, row in enumerate(b.iter_rows(min_row=1, max_row=45, max_col=6), 1) for c, x in enumerate(row, 1)}
    n += 1
    for r in ROWS:
        for c in range(2, 7):
            cells += 1
            if av.get((r, c)) != bv.get((r, c)): diffs.append((rel, ROWS[r], 'BCDEF'[c - 2], av.get((r, c)), bv.get((r, c))))
print(f'cases compared: {n}; label cells compared: {cells}; differences: {len(diffs)}')
for d in diffs[:40]: print('DIFF', *d)
print(f'new-only cases (not compared): {len(only_new)}', only_new)
print('RESULT', 'IDENTICAL' if not diffs and n else 'DIFFERENT')
