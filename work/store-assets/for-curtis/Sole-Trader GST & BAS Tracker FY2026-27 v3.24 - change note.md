# Tracker v3.24: change note (18 Dec 2026)

**File:** `Sole-Trader GST & BAS Tracker FY2026-27 v3.24.xlsx` (v3.23 is kept beside it)
**MD5:** b9a3d1c27ef508aa321d562a989b3fb7
**Built by:** `work/gst-v34/scripts/make_v324.py`, which starts from v3.23
**Source:** Tax & Compliance, "Fair Go BAS due-date check", 17 Dec 2026. All 8 of its tracker fixes are applied.

## Why

The Q2 2026-27 BAS is due **Tue 2 Mar 2027**, not Mon 1 Mar. The standard date, 28 Feb 2027, is a Sunday. The next day, Mon 1 Mar 2027, is Labour Day in WA, a public holiday for the whole state. Under ATO practice (the ATO page on weekends and public holidays, and PS LA 2011/15), a holiday for a whole state lets taxpayers in every state lodge and pay on the next business day. The ATO's 2027 table gives 2 March. In v3.23 the tracker treated Q2 as overdue on Tue 2 Mar, which is the real due date.

## What changed vs v3.23

| Fix | Cell | Change |
| --- | --- | --- |
| 1 | Settings E17 | The date changes from 1 Mar 2027 to **2 Mar 2027**. BAS Summary C7, the Cover "Next due", the status and Checks all read this cell. |
| 2 | Settings B20 | Now reads "Q2 gets no extra time: it already has a one-month extension. Its date is Tue 2 Mar 2027 (28 Feb is a Sunday and Mon 1 Mar is WA Labour Day)." |
| 3 | BAS Summary G7 | Now reads "(Q2: no extra time; due Tue 2 Mar 2027)". |
| 4 | Example C33 | Now reads "Lodge by Tue 2 Mar 2027". |
| 5 | Rules & Sources B16, D16, E16, F16 | B16 now says Tue 2 Mar 2027 and gives the WA Labour Day reason. The ATO weekends and public holidays page is added to the sources. The as-at date is now 17 December 2026. |
| 6 | Test log, E13 row | The Cover "Next due" is retested at 2 Dec 2026, 2 Mar 2027 and 3 Mar 2027. Q2 shows as due on 2 Mar and as overdue on 3 Mar. |
| 7 | Test log, V19 row | Now reads "Q2 BAS · Tue 2 Mar 2027". |
| 8 | Settings B21, Rules & Sources row 17 | B21 now reads "on a weekend, or on a public holiday for a whole state or territory anywhere in Australia". Fix 8's optional part is also applied: row 17 now cites the ATO's two-week lodgment concession terms page, as at 17 Dec 2026. |

**A follow-on change that fixes 5 and 8 force:** two rows are now dated 17 Dec, so "Rules checked 1–7 Dec 2026" becomes **"1–17 Dec 2026"** everywhere it appears. That covers the 7 print footers, Start Here B3, B43, B60 and the last line, BAS Summary A47, and Rules & Sources A2, A25 and A26. Since v3.20 the suite has required this range to match the real as-at dates (check_v319 and check_v320, R2).

**Housekeeping:** version 3.24 on the Cover, Start Here, the edition line and the footers. There is a new history row for 3.24 and a V24 test-log row.

**Not changed:** every formula is the same as in v3.23 (5,162 formulas, checked in check_v324 D1). No G1, 1A, 1B, G10 or G11 figure changes. The Q1, Q3 and Q4 dates are unchanged.

## Tests

- I ran `bash work/gst-tests/run_all.sh` (LibreOffice headless with a fixed "today"): **549/549 PASS**. The fuzz checks found 0 mismatches and the recalculated files have 0 formula errors.
- The new suite is `build_v324.py` plus `check_v324.py`, with **42 hand-worked checks**. They cover Q2 when it is open, paid but not lodged, lodged but not paid, and done. Each case is recalculated on 2 Dec 2026, 8 Feb 2027 (22 days out, "Upcoming"), 9 Feb (21 days, "Due soon"), 1 Mar (WA Labour Day), 2 Mar (due, not passed) and 3 Mar (passed, 1 issue). The suite also checks the 8 text fixes, a sweep for "Mon 1 Mar 2027", the formula parity, the version lines and the cached values.
- To show the new tests catch the old error, I ran check_v324 on v3.23: **3/42**. Only the controls passed (formula parity, C7 reference, no errors).
- Older expectations I changed, each marked "v3.24" in the script with its reason:
  - The Q2 date strings in check.py case 36, check_v310 S1-due, check_v319 (Q2), check_v321 (Q2), check_v322 (DUE, Q2-before) and check_e (Q2).
  - check_e E13: the dates move from 1 and 2 Mar to 2 and 3 Mar, as fix 6 asks.
  - The rules-range and version patterns in check_v315 to check_v323 now accept "1–17" and 3.24.
  - Positions: the test-log header is now at row 64, and the history rows each sit one row lower.
- run_all.sh now defaults to v3.24 and runs the e39 Cover cases at 2 Dec 2026 and 2 and 3 Mar 2027. It also adds the 6 dates for the v24 cases.

## Review pack

`Fair Go tracker v3.24 - tax agent review pack.pdf` is regenerated from v3.24. Q2 is Tue 2 Mar 2027 in Case 1 and in Question 5, which also gives the WA Labour Day reason. The pack also has the "1–17 December" range, a v3.24 suite row, a total of 549/549, and the v3.24 MD5. The reply-by date stays Fri 15 January 2027. Before sending, check the note on page 1: if the pack goes out after Fri 18 Dec 2026, move the reply-by date later.

## Still open

- Tax & Compliance asks for one check in a browser before Athena's QA on 8 Jan: open the ATO weekends and public holidays page and confirm the 1 March (WA) row in its 2027 table. Their sources were search extracts, because ato.gov.au blocked the automated reader.
- I did not regenerate the Payhip preview images (`preview-v3.23-*.png`). They still show v3.23.
