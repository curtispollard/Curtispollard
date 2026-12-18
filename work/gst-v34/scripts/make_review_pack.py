# Tax-agent review pack for the tracker (replaces "Tax office pages to check - GST & BAS tracker v3.9.pdf", same idea:
# a registered tax or BAS agent opens each source, ticks each rule, and signs). Reads the Rules & Sources tab from the
# shipped tracker (read-only) and writes:
#   work/store-assets/for-curtis/Fair Go tracker v<VER> - tax agent review pack.pdf
#   python3 work/gst-v34/scripts/make_review_pack.py 3.24
# Worked example figures: case 1 = the Example tab (check.py case 47), case 2 = the example data in the Payhip previews
# (make_example_previews.py, recalculated by LibreOffice), case 3 = the v3.16 late-invoice tests (check_v316 G1-G5).
import hashlib, io, os, sys, openpyxl
from reportlab.lib import colors
from reportlab.lib.enums import TA_LEFT
from reportlab.lib.pagesizes import A4, landscape
from reportlab.lib.styles import ParagraphStyle
from reportlab.lib.units import mm
from reportlab.pdfbase import pdfmetrics
from reportlab.pdfbase.ttfonts import TTFont
from reportlab.platypus import (Flowable, KeepTogether, PageBreak, Paragraph, SimpleDocTemplate, Spacer, Table, TableStyle)

VER = sys.argv[1] if len(sys.argv) > 1 else '3.24'
BUILT = {'3.16': '8 December 2026', '3.17': '9 December 2026', '3.18': '9 December 2026', '3.19': '9 December 2026',
         '3.20': '11 December 2026', '3.21': '12 December 2026', '3.22': '13 December 2026', '3.23': '13 December 2026',
         '3.24': '18 December 2026'}[VER]   # the version's build date (Rules & Sources history)
HERE = os.path.dirname(os.path.abspath(__file__))
DIR = os.path.normpath(os.path.join(HERE, '..', '..', 'store-assets', 'for-curtis')) + os.sep
SRC = DIR + f'Sole-Trader GST & BAS Tracker FY2026-27 v{VER}.xlsx'
OUT = DIR + f'Fair Go tracker v{VER} - tax agent review pack.pdf'
MD5 = hashlib.md5(open(SRC, 'rb').read()).hexdigest()
PREPARED = {'3.20': '11 December 2026', '3.21': '12 December 2026', '3.22': '13 December 2026', '3.23': '13 December 2026',
            '3.24': '18 December 2026'}.get(VER, '9 December 2026')
REPLY_BY = 'Fri 15 January 2027'   # >= 10 business days, clear of the Christmas shutdown, before the Wed 20 Jan 2027 listing
REPLY_NOTE = 'Fri 18 December 2026'   # send after this date -> move REPLY_BY later
V24 = tuple(int(x) for x in VER.split('.')) >= (3, 24)   # v3.24: Q2 due Tue 2 Mar 2027 (WA Labour Day); rules checked 1–17 Dec
Q2_DUE = 'Tue 2 Mar 2027' if V24 else 'Mon 1 Mar 2027'
Q2_WHY = '28 Feb is a Sunday and Mon 1 Mar is WA Labour Day, a whole-state public holiday' if V24 else '28 Feb is a Sunday'
RULES_RANGE = '1–17 December 2026 (Rules &amp; Sources rows are dated 1, 2, 7 and 17 December 2026)' if V24 else \
    '1–7 December 2026 (Rules &amp; Sources rows are dated 1, 2 and 7 December 2026)'

pdfmetrics.registerFont(TTFont('DV', '/usr/share/fonts/truetype/dejavu/DejaVuSans.ttf'))
pdfmetrics.registerFont(TTFont('DVB', '/usr/share/fonts/truetype/dejavu/DejaVuSans-Bold.ttf'))
from reportlab.lib.fonts import addMapping
addMapping('DV', 0, 0, 'DV'); addMapping('DV', 1, 0, 'DVB'); addMapping('DV', 0, 1, 'DV'); addMapping('DV', 1, 1, 'DVB')
GREEN, GOLD, CREAM, GREY = colors.HexColor('#1B3A2F'), colors.HexColor('#E8A830'), colors.HexColor('#F4EFE4'), colors.HexColor('#5B6B63')
H1 = ParagraphStyle('h1', fontName='DVB', fontSize=17, leading=21, textColor=GREEN, spaceAfter=3)
H2 = ParagraphStyle('h2', fontName='DVB', fontSize=11.5, leading=15, textColor=GREEN, spaceBefore=7, spaceAfter=3)
B = ParagraphStyle('b', fontName='DV', fontSize=8.6, leading=11.4, alignment=TA_LEFT)
SM = ParagraphStyle('sm', parent=B, fontSize=7.4, leading=9.4)
SMB = ParagraphStyle('smb', parent=SM, fontName='DVB', textColor=colors.white)
NOTE = ParagraphStyle('n', parent=B, fontSize=7.6, leading=9.8, textColor=GREY)
BOX = ParagraphStyle('box', parent=B, fontSize=13, leading=15, alignment=1)
BUL = ParagraphStyle('bul', parent=B, leftIndent=10, bulletIndent=0)
P = lambda t, s=B: Paragraph(t, s)
DRAFT = 'Draft for professional review – not for sale'   # Athena QA v3.23: on page 1 and in every footer
DRAFT_BOX = ParagraphStyle('draft', parent=B, fontName='DVB', fontSize=11, leading=14, textColor=colors.HexColor('#8A1C1C'),
                           backColor=colors.HexColor('#FBE9D0'), borderColor=GOLD, borderWidth=1, borderPadding=4,
                           spaceBefore=2, spaceAfter=8)

# Page cross-references are computed, not typed: the story is built once to find the page each section lands on
# (Anchor flowables record it), then built again with those page numbers in the text.
PAGES = {}
class Anchor(Flowable):
    def __init__(self, key): super().__init__(); self.key = key; self.width = self.height = 0
    def wrap(self, aw, ah): return 0, 0
    def draw(self): PAGES.setdefault(self.key, []).append(self.canv.getPageNumber())
def pg(key, guess):   # 'page N' or 'pages N–M' for a section, from the previous pass
    got = sorted(set(LAST.get(key, [guess])))
    return f'page {got[0]}' if len(got) == 1 else f'pages {got[0]}–{got[-1]}'

def grid(data, widths, head=1, style=SM, extra=()):
    rows = [[P(str(c), SMB if i < head else style) if not isinstance(c, Paragraph) else c for c in r] for i, r in enumerate(data)]
    t = Table(rows, colWidths=widths, repeatRows=head)
    t.setStyle(TableStyle([('BACKGROUND', (0, 0), (-1, head - 1), GREEN), ('VALIGN', (0, 0), (-1, -1), 'TOP'),
                           ('GRID', (0, 0), (-1, -1), 0.4, colors.HexColor('#C9C2B2')),
                           ('ROWBACKGROUNDS', (0, head), (-1, -1), [colors.white, CREAM]),
                           ('LEFTPADDING', (0, 0), (-1, -1), 3), ('RIGHTPADDING', (0, 0), (-1, -1), 3),
                           ('TOPPADDING', (0, 0), (-1, -1), 2), ('BOTTOMPADDING', (0, 0), (-1, -1), 2), *extra]))
    return t

def frame(canvas, doc):
    canvas.saveState()
    w, h = doc.pagesize
    canvas.setFillColor(GREEN); canvas.rect(0, h - 9 * mm, w, 9 * mm, stroke=0, fill=1)
    canvas.setFillColor(GOLD); canvas.rect(0, h - 10 * mm, w, 1 * mm, stroke=0, fill=1)
    canvas.setFillColor(colors.white); canvas.setFont('DVB', 8.5)
    canvas.drawString(12 * mm, h - 6 * mm, f'Fair Go Admin Co.  ·  Sole-Trader GST & BAS Tracker FY2026-27 v{VER}  ·  Tax agent review pack')
    canvas.setFillColor(GREY); canvas.setFont('DV', 7)
    canvas.drawString(12 * mm, 7 * mm, f'Prepared {PREPARED} for a registered tax or BAS agent\'s review. Not advice. '
                      f'Tracker file MD5 {MD5}.')
    left_end = 12 * mm + canvas.stringWidth(f'Prepared {PREPARED} for a registered tax or BAS agent\'s review. Not advice. '
                                            f'Tracker file MD5 {MD5}.', 'DV', 7)
    canvas.drawRightString(w - 12 * mm, 7 * mm, f'Page {doc.page}')
    canvas.setFillColor(colors.HexColor('#8A1C1C')); canvas.setFont('DVB', 7)
    right_start = w - 12 * mm - canvas.stringWidth(f'Page {doc.page}', 'DV', 7) - 5 * mm
    assert right_start - canvas.stringWidth(DRAFT, 'DVB', 7) > left_end + 4 * mm, 'footer draft label overlaps'
    canvas.drawRightString(right_start, 7 * mm, DRAFT)
    canvas.restoreState()

W = landscape(A4)[0] - 24 * mm

def make_story():
  story = []

  # ---- 1. One-page summary -------------------------------------------------------------------------------------------
  story += [P(f'Fair Go tracker v{VER}: tax agent review pack', H1),
            P(DRAFT, DRAFT_BOX),
            P(f'Sole-Trader GST &amp; BAS Tracker FY2026-27, version {VER} ({BUILT}), rules checked {RULES_RANGE}. '
              f'Please review and tick the five questions on the last page by <b>{REPLY_BY}</b>. (Note for Curtis before sending: if this pack goes out after {REPLY_NOTE}, move this date later so the agent still has at least 10 business days outside the Christmas shutdown.) This pack replaces the v3.9 '
              f'"Tax office pages to check" sheet: the source list is now the tracker\'s own Rules &amp; Sources tab ({pg("rules_start", 2)}), '
              'with a tick box per rule.', B),
            P('What the tracker is', H2),
            P('A spreadsheet (Microsoft Excel and Google Sheets) that an Australian sole trader fills in to keep GST records and '
              'work out their quarterly GST figures. It is a record-keeping and calculation tool for the buyer\'s own use. It is '
              'general information, not tax, BAS or financial advice; the seller is not a registered tax or BAS agent and does not '
              'review, prepare or lodge anyone\'s BAS. It works only from the figures and GST choices the user enters.', B)]
  does = ['Simpler BAS: works out G1 (GST-inclusive, with the "includes GST" tick), 1A and 1B for each quarter of FY2026-27, '
          'and the whole-dollar figures to enter (cents left out). G2, G3, G10 and G11 are shown for full reporters only.',
          'Quarterly reporting only (GST turnover under $20m), sole traders only. Cash or accrual basis, chosen in Settings.',
          'GST = 1/11 of GST-inclusive prices; credits × business-use %; car credit capped at 1/11 of the $69,883 car limit.',
          'Holds back a credit over $82.50 (incl. GST) with no tax invoice, and moves it to the quarter the invoice is held '
          '(late-invoice date in Expenses column O; claim quarter in column P). G10/G11 follow the claim quarter (v3.16).',
          'Earlier-quarter customer refunds go to 1B and supplier credit notes to 1A as adjustments; negative labels are flagged '
          '(a negative G10 or G11 only when Settings "BAS reporting method" is Full reporting; v3.18).',
          'Shows each quarter\'s due date and online self-lodger date, a status, GST to keep aside, and the $75,000 GST '
          'turnover test (current and projected) for unregistered users.',
          'A Checks section counts entry problems (dates outside the year, values not from the list, missing tax invoices, '
          'error values, bad business-use %, sign errors).']
  doesnt = ['PAYG instalments (T7/5A, T1/T2/T11) or PAYG withholding (W1, W2, W4), including no-ABN 47% withholding.',
            'FBT, fuel tax credits, WET, LCT, GST instalments or annual GST returns, monthly reporters.',
            'Companies, partnerships and trusts; margin scheme, property, imports; entertainment and other special credit rules '
            '(entertainment is a note only); the car limit beyond the simple cap; income tax.',
            'It does not decide whether a sale is taxable, GST-free or input-taxed: the user picks the treatment. It does not '
            'check the content of a tax invoice (e.g. the $1,000 buyer-identity rule is a reminder only).']
  story += [P('What it does', H2)] + [Paragraph(t, BUL, bulletText='•') for t in does]
  story += [P('What it does not do', H2)] + [Paragraph(t, BUL, bulletText='•') for t in doesnt]
  story += [P('What we are asking', H2),
            P(f'A sanity tick, not sign-off of any person\'s BAS: (1) tick each rule on {pg("rules", 2)} that matches your understanding; '
              f'(2) glance at the three worked cases on {pg("cases", 4)}; (3) answer the five questions on {pg("questions", 7)}. No client or personal '
              'data is in this pack; every business and figure in the examples is fictional.', B),
            P('<b>Still to run:</b> the tracker has not yet been tested in Microsoft Excel (desktop) or Google Sheets; those runs '
              'are pending. All automated tests so far ran in LibreOffice.', B),
            PageBreak()]

  # ---- 2. Rules & Sources as a table ---------------------------------------------------------------------------------
  ws = openpyxl.load_workbook(SRC, read_only=True)['Rules & Sources']
  rows = [[ws.cell(r, c).value for c in range(1, 7)] for r in range(5, 25)]
  assert rows[0][0] == 'GST rate' and rows[-1][0].startswith('Tax invoice of $1,000'), 'Rules & Sources layout changed'
  data = [['✓', '#', 'Rule', 'Value used in the tracker', 'Law', 'Source and web address', 'As at']]
  for i, (rule, val, law, src, url, asat) in enumerate(rows, 1):
      urls = '<br/>'.join(u.strip().replace('/', '/​') for u in url.split(';'))
      data.append([P('☐', BOX), str(i), P(f'<b>{rule}</b>', SM), val, law, P(f'{src}<br/><font color="#5B6B63" size="6.3">{urls}</font>', SM), asat])
  story += [Anchor('rules_start'), Anchor('rules'), P(f'Rules &amp; Sources tab (v{VER}): please tick each rule', H1),
            P('Exactly as on the tracker\'s Rules &amp; Sources tab, rows 5–24. Legislation was read from legislation.gov.au. '
              'The ATO website blocks automated readers, so the ATO-sourced rows (6 Car limit, 11 Simpler BAS labels, 12–13 due dates, '
              '9 adjustments, 14 rounding) rest on ATO search-result text: please open those pages in particular.', NOTE), Spacer(1, 4),
            grid(data, [7 * mm, 7 * mm, 34 * mm, 78 * mm, 42 * mm, 83 * mm, 22 * mm],
                 extra=[('ALIGN', (0, 0), (1, -1), 'CENTER'), ('FONT', (0, 1), (0, -1), 'DV', 11)]),
            Anchor('rules'), PageBreak()]

  # ---- 3. Worked examples ------------------------------------------------------------------------------------------
  story += [Anchor('cases'), P('Three worked cases with the BAS figures', H1),
            P(f'All three are recalculated by the automated tests on the shipped v{VER} file (all PASS). Figures in dollars; '
              'whole dollars are what the tracker tells the user to enter (cents left out).', NOTE)]
  c1 = [['Label', 'Q2 figure', 'How it is made up'],
        ['G1', '7,645.00 → 7,645', 'Six taxable sales 660 + 1,650 + 880 + 3,300 + 660 + 495. The $2,000 owner transfer is "Not reportable".'],
        ['1A', '695.00 → 695', '1/11 of each taxable sale.'],
        ['1B', '721.30 → 721', 'Turf 110; fuel 1/11 of 98.45 × 80% = 7.16; phone 1/11 of 65 × 70% = 4.14; ride-on mower 500; insurance premium 95 '
         '(stamp duty 94.05 on a GST-free line); software 5. No credit: bank fee (input-taxed), mulch from an unregistered '
         'seller, and $110 fuel with no tax invoice (credit 8 held back).'],
        ['Net', '−26.30', f'Refund due. Lodge by {Q2_DUE} (no online extension for Q2). G10 would show the mower, 5,500.']]
  c2 = [['Label', 'Q1 figure', 'How it is made up'],
        ['G1', '7,850.00 → 7,850', 'Taxable 2,200 + 1,320 + 1,650 + 880 = 6,050, plus a 1,800 brand guide for a New Zealand client '
         'entered as "GST-free" (exported service, so G3 1,800; G2 0).'],
        ['1A', '550.00 → 550', '1/11 of 6,050.'],
        ['1B', '313.40 → 313', 'Software 6; stationery 12; laptop 250 (capital); phone 1/11 of 99 × 60% = 5.40; desk hire 40. Bank fee '
         'input-taxed (0). $385 of proof prints with no tax invoice: credit 35 held back and flagged in Checks (1 issue).'],
        ['Net', '236.60', 'Pay ATO; "Keep aside" shows 236.60. Due Wed 28 Oct 2026 (Wed 11 Nov 2026 if self-lodged online).'],
        ['G10 / G11', '2,750.00 / 707.40', 'G11 = 66 + 132 + 59.40 + 10 + 440; the held-back $385 is left out of G11 until '
         'its credit can be claimed (v3.16).']]
  c3 = [['Label', 'Q1', 'Q2', 'Q3', 'Q4'],
        ['G10', '0', '0', '2,200', '0'], ['G11', '396', '1,100', '0', '0'], ['1B', '36', '100', '200', '0'],
        ['1A', '0', '0', '0', '0'], ['Net GST', '−36', '−100', '−200', '0']]
  story += [P('Case 1. Saltbush Garden Care, Q2 (the tracker\'s Example tab): landscaper, cash basis', H2),
            grid(c1, [22 * mm, 34 * mm, W - 56 * mm]),
            P('Case 2. Wattle Lane Design, Q1 (the example data in the shop previews): graphic designer, cash basis', H2),
            grid(c2, [22 * mm, 34 * mm, W - 56 * mm]),
            KeepTogether([P('Case 3. Late tax invoice and the claim quarter (v3.16 test log V16 / check_v316 G1–G5), cash basis', H2),
                          P('$330 purchase on 5 Sep 2026 with its tax invoice and $66 on 6 Sep 2026 (under $82.50, no invoice needed). '
                            '$1,100 purchase on 20 Aug 2026 with no tax invoice when Q1 is lodged; the invoice arrives 15 Oct 2026 '
                            '(typed in column O), so its credit of 100 and its G11 of 1,100 go to Q2, counted once. $2,200 capital tool '
                            'bought 3 Nov 2026 with no invoice; invoice received 10 Jan 2027, so G10 2,200 and credit 200 are in Q3 only. '
                            'A $550 purchase of 10 Feb 2027 never gets an invoice: it is in no quarter\'s G10, G11 or 1B (credit 50 '
                            'held back, 1 issue). Year-end figures:', B), Spacer(1, 3),
                          grid(c3, [30 * mm] + [26 * mm] * 4, extra=[('ALIGN', (1, 1), (-1, -1), 'RIGHT')])]),
            PageBreak()]

  # ---- 4. Checks already done (internal) -----------------------------------------------------------------------------------------
  tests = [['Suite (re-runnable: bash work/gst-tests/run_all.sh)', 'What it covers', f'Result on v{VER}'],
           ['Original audit cases (check.py)', 'GST basics, rounding, tax invoices, private use, cars, G10/G11, quarterly BAS, '
            'adjustments, due dates, status, not registered, $75,000 test, keep aside, Example tab; 600-row random cross-check', '47 / 47'],
           ['E-series (check_e.py)', 'Free text and pasted values, cover "Next due" on fixed dates, error values in every input '
            'column, Athena repros', '62 / 62'],
           ['v3.10 suite', 'Error values in Settings and turnover inputs counted in Checks', '17 / 17'],
           ['v3.11 suite', 'Text in pre-July sales; "Registered for GST?" errors', '11 / 11'],
           ['v3.12 suite', 'Projected turnover as text or TRUE/FALSE; number-entry sweep', '19 / 19'],
           ['v3.13 suite', 'Negative projected turnover; accounting basis not Cash/Accrual; supported apps', '20 / 20'],
           ['v3.14 suite', 'G2/G3 split; G10/G11 claim quarter; $1,000 tax invoice rule', '10 / 10'],
           ['v3.15 suite', 'G2/G3 notes and the s29-70(1)(c) citation', '10 / 10'],
           ['v3.16 suite', 'Held-back purchases left out of G10/G11 until claimable; version footer on every tab', '23 / 23'],
           ['v3.17 suite', 'Single-user licence and "Licensed to" field (no effect on any figure); negative G10/G11 counted in '
            'Checks; file metadata; version footer', '36 / 36'],
           ['v3.18 suite', 'BAS reporting method: negative G10/G11 counted only on full reporting (Simpler BAS, clean year: 0 '
            'issues); "Licensed to" with only tabs or non-breaking spaces; bold licence lead-ins; every formula saved with its '
            'result', '26 / 26'],
           ['v3.19 suite', 'Cover "Next due" on a blank file reads "No entries yet" (not "due date passed") until the first '
            'entry or Lodged on date, then the due-date logic runs unchanged; no other formula changed; rules current to '
            '7 December 2026 in every footer', '20 / 20'],
           ['v3.20 suite', 'Text, TRUE or FALSE in each Lodged on / Paid on cell is never read as lodged or paid and counts 1 '
            'issue (keep aside stays); Stop alert on the date cells; "At or over 80%"; lodged but unpaid past the due date says '
            'so; rules checked 1–7 December 2026', '52 / 52'],
           ['v3.21 suite', 'A real early payment (e.g. 25 or 30 Jun 2026) counts as paid: keep aside 0, 0 issues; Lodged on '
            'before 1 Jul 2026 still flagged; each bound tested with real dates (Lodged on from 1 Jul 2026, Paid on from 1 Jan '
            '2020, both to 31 Dec 2036); all four quarters paid early', '42 / 42'],
           ['v3.22 suite', 'Paid but not lodged reads "Paid, not lodged" (with "due soon" or "due date passed"), on BAS Summary '
            'and the Cover; 1 issue only once the due date has passed and the quarter has entries; tested before, on and after '
            'each due date; lodged-not-paid, both dates and neither date unchanged', '55 / 55'],
           ['v3.23 suite', 'One rule for an overdue BAS: after its due date, a quarter with entries and no Lodged on date '
            'counts 1 issue whether or not it is paid (on the due date itself, 0); a bad date cell is still counted once; the '
            'Checks total names the cause ("BAS past due, not lodged: Q1 (see row 19)"); tested on, the day after and long after '
            'the due date', '57 / 57'],
           ['v3.24 suite', 'Q2 due date Tue 2 Mar 2027 (Sun 28 Feb, then Mon 1 Mar WA Labour Day): status, Checks and the '
            'Cover tested on 2 Dec 2026, 8 and 9 Feb 2027 (edge of the 21-day window), 1 Mar, 2 Mar (due, not passed) and '
            '3 Mar 2027 (passed), for open, paid-not-lodged, lodged-not-paid and done; the 8 wording and source fixes; no '
            'formula changed; rules checked 1–17 December 2026', '42 / 42']]
  # each version's pack lists the suites that existed for it (v3.19: suite added; totals summed, not typed)
  tests = tests[:1] + [t for t in tests[1:] if not t[0].startswith('v3.') or
                       tuple(int(x) for x in t[0].split()[0][1:].split('.')) <= tuple(int(x) for x in VER.split('.'))]
  TOTAL = sum(int(t[2].split(' / ')[0]) for t in tests[1:])
  tests.append([P('<b>Total automated tests</b>', SM), '', P(f'<b>{TOTAL} / {TOTAL} PASS</b>', SM)])
  reviews = [
      ('Athena QA (internal automated review by a separate AI review agent, v3.9 to v3.15)', 'Cold-use scenarios for Q1 and Q2 hand-worked and matched; '
       'free-text and pasted-value cases (E12); error-value repros (E14); the cover "Next due" card; each round\'s findings '
       'were fixed in the next version (v3.10 to v3.13) and are now in the test suites above.'),
      ('Tax & Compliance audits (internal automated review by a separate AI review agent)', 'v3.6 sign-off: 29 scenario cases (T1–T7, incl. negative 1B, '
       'credit-note and car-limit adjustments) and a 500-row random cross-check against its own Decimal model, 0 differences. '
       'v3.13 audit scripts: 95/100. v3.14 review: formulas correct, 186/186; notes-only fixes (G2/G3 notes, '
       's29-70(1)(c) citation) made in v3.15.'),
      ('Random cross-checks', 'Two 600-row random files (300 sales + 300 purchases each) against a separately written calculation: '
       '0 differences.'),
      ('What none of these is', 'These are internal automated reviews by separate AI review agents, plus the automated test '
       'suite below. None is independent, and none is by a registered tax or BAS agent. Legislation was read from '
       'legislation.gov.au; ATO pages from search-result text only. Your check is the independent one.')]
  story += [P('Checks already done (internal)', H1),
            P('Internal automated reviews by separate AI review agents, plus the automated test suite. Your review is the '
              'independent check.', NOTE), Spacer(1, 3),
            grid([['Check', 'What was done']] + [[P(f'<b>{a}</b>', SM), b] for a, b in reviews], [70 * mm, W - 70 * mm]),
            P(f'Automated tests (LibreOffice recalculation with a fixed "today"; run on the shipped v{VER} file, {BUILT})', H2),
            grid(tests, [70 * mm, W - 100 * mm, 30 * mm], extra=[('ALIGN', (2, 1), (2, -1), 'CENTER')]),
            PageBreak()]

  # ---- 5. Questions --------------------------------------------------------------------------------------------------
  qs = [
      ('G10/G11 claim quarter', 'The tracker reports a purchase at G10 or G11 in the quarter its GST credit is claimed (the quarter '
       'the tax invoice is held), not the quarter it was bought, and leaves a held-back purchase out of G10/G11 altogether until '
       'then (case 3). Is that the right treatment for a full reporter?'),
      ('The $82.50 rule', 'A credit over $82.50 incl. GST ($75 ex-GST) is held back from 1B until a tax invoice is held; at $82.50 '
       'or less it is claimed without one (GST Act s29-10(3), s29-80(1); GST Reg 29-80.01). A late invoice puts the credit in the '
       'first BAS lodged while it is held. Correct for FY2026-27?'),
      ('The $1,000 tax invoice rule', 'A reminder only: a tax invoice with a total price of $1,000 or more (incl. GST) must also '
       'show the buyer\'s identity or ABN (GST Act s29-70(1)(c)). The tracker does not check invoice content. Is the wording right, '
       'and is a reminder enough?'),
      ('G2 / G3 notes', 'G2 = exported goods at their free-on-board value. Overseas freight or insurance charged to the customer is '
       'entered as a separate "GST-free" line and goes to G3. Exported services (s38-190) go to G3. Both are inside G1. Correct?'),
      ('Due dates', f'Quarterly FY2026-27: Wed 28 Oct 2026, {Q2_DUE} ({Q2_WHY}), Wed 28 Apr 2027, Wed 28 Jul 2027. '
       'Self-lodging online: Wed 11 Nov 2026, Wed 12 May 2027, Wed 11 Aug 2027; no extra time for Q2. The status uses the standard '
       'date. Correct?')]
  qdata = [['#', 'Question', 'Agree', 'Disagree', 'Comment / correct treatment']]
  for i, (t, q) in enumerate(qs, 1):
      qdata.append([str(i), P(f'<b>{t}.</b> {q}', SM), P('☐', BOX), P('☐', BOX), ''])
  story += [Anchor('questions'), P('Five questions for you to tick', H1),
            P(f'Tick Agree or Disagree; where you disagree, a line on the correct treatment is all we need. Any other rule on {pg("rules", 2)} '
              'that differs can go in the box below.', NOTE), Spacer(1, 4),
            grid(qdata, [8 * mm, 140 * mm, 15 * mm, 17 * mm, W - 180 * mm],
                 extra=[('ALIGN', (2, 0), (3, -1), 'CENTER'), ('FONT', (2, 1), (3, -1), 'DV', 14),
                        ('VALIGN', (2, 1), (3, -1), 'MIDDLE'), ('BOTTOMPADDING', (0, 1), (-1, -1), 9)]),
            Spacer(1, 12),
            P('Any other rule that differs: ____________________________________________________________________________________________', B),
            Spacer(1, 14),
            P('Reviewer name: ______________________________     Registration no.: ____________________     '
              'Date: ______________     Signature: ______________________', B),
            Spacer(1, 10),
            P('Thank you. Your review is used to check the tracker\'s rules before it goes on sale; it is not a review of any person\'s '
              'BAS, and your name will not be published without your permission.', NOTE)]
  return story

def doc_for(target):
    return SimpleDocTemplate(target, pagesize=landscape(A4), leftMargin=12 * mm, rightMargin=12 * mm, topMargin=15 * mm,
                        bottomMargin=13 * mm, title=f'Fair Go tracker v{VER} - tax agent review pack',
                        author='Fair Go Admin Co.', subject='Tax agent review pack')

LAST = {}
for _ in range(5):   # dry runs until the page numbers in the text match where the sections land
    PAGES.clear()
    doc_for(io.BytesIO()).build(make_story(), onFirstPage=frame, onLaterPages=frame)
    if PAGES == LAST: break
    LAST = {k: list(v) for k, v in PAGES.items()}
else:
    sys.exit('page references did not settle')
PAGES.clear()
doc_for(OUT).build(make_story(), onFirstPage=frame, onLaterPages=frame)
assert PAGES == LAST, 'page references changed on the final build'
print('pages:', {k: sorted(set(v)) for k, v in LAST.items()})
print('saved', OUT)
