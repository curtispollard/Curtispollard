import openpyxl,sys
wb=openpyxl.load_workbook(sys.argv[1])
print(wb.sheetnames)
print('names:',{n:wb.defined_names[n].attr_text for n in wb.defined_names})
for ws in wb:
    print('=====',ws.title,ws.dimensions,'prot',ws.protection.sheet, 'freeze',ws.freeze_panes)
    print(' merged',list(ws.merged_cells.ranges)[:40])
    print(' dv',[(d.sqref, d.formula1, d.type) for d in ws.data_validations.dataValidation])
    print(' cf',[(str(k.sqref), [r.formula for r in v]) for k,v in ws.conditional_formatting._cf_rules.items()][:30])
    print(' tables', list(ws.tables.keys()))
    maxr = ws.max_row if ws.title not in ('Income','Expenses') else 8
    for row in ws.iter_rows(min_row=1,max_row=maxr):
        for c in row:
            if c.value is not None: print(f'  {c.coordinate}: {c.value!r}'[:400])
