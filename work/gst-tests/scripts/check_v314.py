# Checks the v3.14 fixes for the Tax & Compliance independent audit of v3.13 (Pass 95/100, 7 Dec 2026) on the
# recalculated files (today = 2 Dec 2026). Expected values are hand-worked here; nothing is read back from the
# sheet as an expectation.
#   F1  Full reporting: G2 = export sales, G3 = other GST-free sales (both GST-free, Div 38, and both inside G1).
#       Same rules as G1: sales marked Not reportable are left out; an earlier-quarter refund (Income L = Yes)
#       is not in G1, so not in G2/G3; a same-quarter refund (L blank) is netted. Row 9 stays G2 + G3.
#   F2  G10/G11 sit in the quarter the GST credit is claimed (Expenses P = quarter of the later of the purchase
#       date and the date a late tax invoice was received, s29-10(3)), the same quarter as 1B. G10/G11 amount =
#       business share of the GST-inclusive price (Expenses R). Credit = 1/11 x price x business use.
#   F3  A tax invoice with a total of $1,000 or more must also show the buyer's identity or ABN (ATO: Tax
#       invoices, checked 7 Dec 2026).
import openpyxl, os, re
RUN = os.environ['GST_RUN'] + '/ath/calc/'
C = {}
def v(f, s, c):
    if f not in C: C[f] = openpyxl.load_workbook(RUN + f + '.xlsx', data_only=True)
    return C[f][s][c].value
res = []
def case(tag, desc, checks):
    bad = []
    for f, s, c, exp in checks:
        got = v(f, s, c)
        if isinstance(exp, (int, float)) and not isinstance(exp, bool):
            ok = isinstance(got, (int, float)) and not isinstance(got, bool) and abs(got - exp) < 0.005
        else:
            ok = got == exp
        if not ok: bad.append(f'{f}!{s}!{c} got {got!r} exp {exp!r}')
    res.append((tag, not bad)); print('PASS' if not bad else 'FAIL', tag, desc, bad)
B, E = 'BAS Summary', 'Expenses'
def row(f, r, q1, q2, q3, q4):
    return [(f, B, f'{c}{r}', x) for c, x in zip('BCDEF', (q1, q2, q3, q4, q1 + q2 + q3 + q4))]
# ---- F1: G2 / G3
f = 'v14_g2g3_q1'
case('F1-1', 'Q1: taxable 1,100 + export 2,200 + GST-free 550: G2 2,200, G3 550, row 9 2,750, G1 3,850, 1A 100, whole-dollar G1 3,850',
     row(f, 44, 2200, 0, 0, 0) + row(f, 45, 550, 0, 0, 0) + row(f, 9, 2750, 0, 0, 0) + row(f, 8, 3850, 0, 0, 0)
     + [(f, B, 'B11', 100), (f, B, 'B39', 3850), (f, B, 'B40', 100), (f, B, 'B33', 1)])   # v3.23: +1, Q1 has entries and no Lodged on date and 2 Dec 2026 is past its due date (Athena final QA v3.22 obs 1)
f = 'v14_g2g3_mixed'
case('F1-2', 'Q2 export 3,300 less same-quarter refund 330 = 2,970 (earlier-quarter refund -110 with L = Yes left out); Q3 GST-free 440 (5,000 not reportable left out); Q4 export 880 + GST-free 660: G2 0/2,970/0/880, G3 0/0/440/660',
     row(f, 44, 0, 2970, 0, 880) + row(f, 45, 0, 0, 440, 660) + row(f, 9, 0, 2970, 440, 1540)
     + row(f, 8, 0, 2970, 440, 1540) + row(f, 11, 0, 0, 0, 0) + [(f, B, 'B33', 0)])
# ---- F2: G10 / G11 in the claim quarter
f = 'v14_late_noncap'
case('F2-1', 'Late invoice: $1,100 bought 25 Sep 2026 (Q1), tax invoice received 20 Oct 2026: credit 100 and G11 1,100 both in Q2, none in Q1',
     [(f, E, 'L5', 'Q1'), (f, E, 'P5', 'Q2'), (f, E, 'J5', 100)] + row(f, 16, 0, 1100, 0, 0) + row(f, 12, 0, 100, 0, 0)
     + row(f, 15, 0, 0, 0, 0))
f = 'v14_late_cap'
case('F2-2', 'Capital tool $5,500 bought 10 Mar 2027 (Q3), invoice received 5 May 2027: G10 5,500 and credit 500 in Q4; control $220 on 12 Mar 2027, invoice held: G11 220 and credit 20 in Q3',
     row(f, 15, 0, 0, 0, 5500) + row(f, 16, 0, 0, 220, 0) + row(f, 12, 0, 0, 20, 500))
f = 'v14_late_half'
case('F2-3', 'Phone $440 at 50% bought 28 Sep 2026, invoice received 3 Nov 2026: credit 440/11 x 50% = 20 and G11 220 both in Q2',
     row(f, 16, 0, 220, 0, 0) + row(f, 12, 0, 20, 0, 0))
f = 'v14_late_nextfy'
case('F2-4', '$330 bought 20 Jun 2027, invoice received 15 Jul 2027 (claimed in FY2027-28): no G11 and no credit in this year',
     row(f, 16, 0, 0, 0, 0) + row(f, 12, 0, 0, 0, 0))
# ---- Text, read from the tracker itself
wb = openpyxl.load_workbook(os.environ['GST_TRACKER'])
sh, rs, bs, cv = wb['Start Here'], wb['Rules & Sources'], wb['BAS Summary'], wb['Cover']
def flag(tag, desc, ok): res.append((tag, ok)); print('PASS' if ok else 'FAIL', tag, desc)
# v3.17 (licence): Start Here rows 4-45 moved down 3 for the "Licensed to" field, so the checklist line is B27 from v3.17.
B24 = 'B24' if sh['B4'].value == 'What this does' else 'B27'
flag('F3-1', f'Start Here {B24}: tax invoices over $82.50 kept, and a tax invoice of $1,000 or more must also show the buyer\'s identity or ABN',
     sh[B24].value == "☐  Tax invoices kept for every purchase over $82.50 (incl. GST) you claim GST on. A tax invoice of $1,000 or more (incl. GST) must also show the buyer's identity or ABN.")
# Citation changed in v3.15 (Tax & Compliance review of v3.14: cite s29-70(1)(c) from the Act; GSTR 2013/1 dropped as
# not verifiable). check_v315.py asserts the new C24:E24; here the rule text, row layout and "As at" date still hold.
INV = ('Tax invoice of $1,000 or more',
       "A tax invoice with a total price of $1,000 or more (incl. GST) must also show the buyer's identity or ABN",
       'GST Act s29-70(1)(c)', 'A New Tax System (Goods and Services Tax) Act 1999',
       'https://www.legislation.gov.au/C2004A00446/latest/text',
       '7 December 2026')
flag('F3-2', 'Rules & Sources row 24: the $1,000 rule with law, ATO source, URL and "As at" 7 December 2026, in the same format as row 23; edition line follows (row 25)',
     tuple(rs[f'{c}24'].value for c in 'ABCDEF') == INV and rs['A23'].value == 'Taxi and ride-share drivers'
     and rs['A4'].value == 'Rule' and rs['F4'].value == 'As at'
     and all(list(rs[f'{c}24']._style) == list(rs[f'{c}23']._style) for c in 'ABCDEF')
     and re.match(r'Edition: Version 3\.(?:1[4-9]|[2-9]\d)\b', str(rs['A25'].value))  # v3.20: 3.14 or later (was a '3.1' prefix)
     and str(rs['A26'].value).startswith('About this workbook.') and rs['A30'].value == 'Version'
     and '3.14' in [rs[f'A{r}'].value for r in range(31, 60)])  # v3.23: widened again (3.14 now at row 40)  # range widened in v3.17: each version adds a history row
flag('F-NOTES', 'Notes: G2 is the free-on-board value (G44); G10/G11 use the claim quarter, column P (G15, G16); disclaimer moved to A47 and names G2 and G3',
     'free-on-board (FOB) value' in str(bs['G44'].value) and bs['A44'].value.startswith('G2 ')
     and bs['A45'].value.startswith('G3 ') and all('claimed in (Expenses column P)' in str(bs[c].value) for c in ('G15', 'G16'))
     and 'A47:G49' in {str(r) for r in bs.merged_cells.ranges} and '(with G2, G3, G10 and G11 for reference)' in bs['A47'].value)
# From v3.15 the shown version is checked in check_v315.py; here: 3.14 is in the version history with its date.
flag('VER', 'Version 3.14 in the Rules & Sources version history (7 December 2026)',
     any(rs[f'A{r}'].value == '3.14' and rs[f'F{r}'].value == '7 December 2026' for r in range(31, 60)))  # v3.23: range widened
print('RESULT', sum(ok for _, ok in res), '/', len(res))
