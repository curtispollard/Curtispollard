| # | Area | Case | Cells checked (v3.4 actual) | Result |
| --- | --- | --- | --- | --- |
| 1 | GST basics | Taxable sale \$1,100 | A Inc!G5 = 100; A Inc!H5 = 1000; A Inc!I5 = Q1 | PASS |
| 2 | GST-free | GST-free sale \$550 | A Inc!G6 = 0; A Inc!I6 = Q1; A BAS!B9 = 2750 | PASS |
| 3 | GST-free | Export \$2,200 | A Inc!G7 = 0; A Inc!I7 = Q1 | PASS |
| 4 | Input-taxed | Residential rent \$1,500 | A Inc!G8 = 0; A BAS!B10 = 1500 | PASS |
| 5 | Not a sale | Owner transfer \$5,000 | A Inc!G9 = 0; A BAS!B8 = 5350 | PASS |
| 6 | Input-taxed purchase | Bank fee \$10 | A Exp!J9 = 0 | PASS |
| 7 | Unregistered supplier | Mulch \$300 | A Exp!J10 = 0 | PASS |
| 8 | Mixed supply | \$330 taxable + \$70 GST-free | A Inc!G10 = 30; A Inc!G11 = 0 | PASS |
| 9 | Whole-invoice rounding | \$30.15 invoice total | A Inc!G12 = 2.74 | PASS |
| 10 | Rounding | \$0.06 and \$12.34 | A Inc!G13 = 0.01; A Inc!G14 = 1.12 | PASS |
| 11 | Mixed purchase | Insurance \$1,139.05, Q=\$95 | A Exp!J12 = 95 | PASS |
| 12 | Fuzz | 600 random rows (audit seed): rows + G1/1A/1B/G10/G11 x 4 quarters + whole dollars | 600 row GST values: 0 mismatches; 20 quarter totals (G1, 1A, 1B, G10, G11 × Q1–Q4) + 12 whole-dollar figures: 0 mismatches | PASS |
| 13 | Cash basis | Invoiced 28 Sep, paid 6 Oct | A Inc!I15 = Q2; A Inc!G15 = 40 | PASS |
| 14 | Accrual basis | Invoice 28 Sep | D Inc!I5 = Q1; D Inc!G5 = 40 | PASS |
| 15 | Part payments | \$1,650 Dec; \$3,300 Jan | A Inc!I17 = Q2; A Inc!G17 = 150; A Inc!I18 = Q3; A Inc!G18 = 300 | PASS |
| 16 | Late tax invoice | Q1 purchase \$440, invoice 5 Nov | A Exp!P16 = Q2; A Exp!J16 = 40 | PASS |
| 17 | Tax invoice rule | Fuel \$110 80% no invoice | A Exp!J8 = 8; A Exp!M8 = Need tax invoice (over \$82.50) | PASS |
| 18 | Tax invoice rule | \$82.50 no invoice | A Exp!J21 = 7.5; A Exp!M21 = OK | PASS |
| 19 | Tax invoice rule | \$82.51 no invoice | A Exp!M22 = Need tax invoice (over \$82.50) | PASS |
| 20 | Private use | Fuel 98.45@80%; phone 65@70% | A Exp!J6 = 7.16; A Exp!K6 = 71.6; A Exp!J7 = 4.14; A Exp!K7 = 41.36 | PASS |
| 21 | Bad input | Business use 150%; 0% | A Exp!J18 = (blank); A Exp!M18 = Business use must be 0% to 100%; A Exp!J19 = 0 | PASS |
| 22 | Bad input | Invoice GST \$15 on \$110 | A Exp!M20 = Invoice GST is more than 1/11 of the…; A BAS!B34 = 30.5 | PASS |
| 23 | Car limit | Car \$77,000 100%, no Q | A Exp!J14 = 6353; A Exp!M14 = OK: car limit applied | PASS |
| 24 | Car limit (E1) | Car \$91,242.80 50%, Q \$8,075.91; also 100% | A Exp!J15 = 3176.5; A Exp!M15 = OK: car limit applied; C100 Exp!J5 = 6353; C100 Exp!M5 = OK: car limit applied | PASS |
| 25 | G10 (E2) | Car \$77,000 100% | A BAS!C15 = 69883; A Exp!R14 = 69883 | PASS |
| 26 | G10 (E2) | Car \$91,242.80 50% | A BAS!D15 = 34941.5; A Exp!R15 = 34941.5; C100 BAS!D15 = 69883 | PASS |
| 27 | G10 | Capital tool \$5,500 | A BAS!B15 = 5500 | PASS |
| 28 | G11 | Q1 non-capital purchases | A BAS!B16 = 3466.55 | PASS |
| 29 | Q1 BAS | All Q1 rows | A BAS!B8 = 5350; A BAS!B11 = 100; A BAS!B12 = 716.3; A BAS!B39 = 5350; A BAS!B40 = 100; A BAS!B41 = 716 | PASS |
| 30 | Q2 BAS (E3) | Refund -\$220 of a Q1 sale | A BAS!C8 = 2532.55; A BAS!C11 = 223.87; A BAS!C12 = 6413; A BAS!C13 = -6189.13 | PASS |
| 31 | Q3 BAS (E1+E3) | Credit note -\$110 + car | A BAS!D11 = 310; A BAS!D12 = 3184; A BAS!D13 = -2874 | PASS |
| 32 | Q4 BAS (E3) | Q4 sales 3,630, -\$3,300 refund of Q3 sale | A BAS!E8 = 3630; A BAS!E11 = 330; A BAS!E12 = 330; A BAS!E13 = 0 | PASS |
| 33 | Whole dollars | Q2 2,532.55/223.87/6,413.00; -150.40 | A BAS!C39 = 2532; A BAS!C40 = 223; A BAS!C41 = 6413; N BAS!B8 = -150.4; N BAS!B39 = -150 | PASS |
| 34 | Year-end | 30 Jun 2027 23:30; 1 Jul 2027; 30 Jun 2026 | A Inc!I19 = Q4; A Inc!J20 = Date outside FY; A Inc!J21 = Date outside FY; A Exp!L23 = Q4; A Exp!M24 = Date outside FY | PASS |
| 35 | Blank / bad rows | Blank, no date, text amount, no treatment | A Inc!J25 = (blank); A Inc!J22 = Add a date; A Inc!J23 = Amount is not a number; A Inc!J24 = Pick GST treatment; A BAS!B33 = 10 | PASS |
| 36 | Due dates | Q1 to Q4 | A BAS!B7 = 2026-10-28; A BAS!C7 = 2027-3-1; A BAS!D7 = 2027-4-28; A BAS!E7 = 2027-7-28 | PASS |
| 37 | Online concession | Self-lodger online dates | A Set!F16 = 2026-11-11; A Set!F17 = No extra time (already extended); A Set!F18 = 2027-5-12; A Set!F19 = 2027-8-11 | PASS |
| 38 | Status | As at 1 Dec 2026 | A BAS!B19 = OVERDUE; A BAS!C19 = Upcoming | PASS |
| 39 | PAYG (out of scope) | Disclosed, not calculated | A BAS!C22 = The GST part of your BAS only. PAYG …; A Start!B43 = PAYG instalments (T7/5A or T1/T2/T11… | PASS |
| 40 | Not registered | Taxable sales; \$1,210 purchase no invoice | B1 Inc!G5 = 0; B1 Inc!H5 = 6000; B1 Exp!J5 = 0; B1 Exp!M5 = OK; B1 BAS!B19 = Not GST-registered: no GST to report | PASS |
| 41 | \$75k test | Current 74,999.99 | B1 BAS!B25 = 74999.99; B1 BAS!D25 = Over 80% of \$75,000 | PASS |
| 42 | \$75k test | +\$0.01 = 75,000.00 | B2 BAS!B25 = 75000; B2 BAS!D25 = At or over \$75,000: see the registra… | PASS |
| 43 | \$75k test | Projected 80,000 | B3 BAS!D25 = At or over \$75,000: see the registra… | PASS |
| 44 | Not registered (E4) | Enter on BAS rows 39-41 | B1 BAS!B39:E41 = n/a (all 12 cells); B1 BAS!A38 = "Not registered: no BAS GST labels to report…" | PASS |
| 45 | Turnover (registered) | Scenario A window | A BAS!B25 = 5858.68 | PASS |
| 46 | Keep aside | Accrual owes 40; A all refunds | D BAS!B22 = 40; A BAS!B22 = 0 | PASS |
| 47 | Example tab | Saltbush Q2 | A Ex!B29 = 7645; A Ex!B30 = 695; A Ex!B31 = 721.3; A Ex!B32 = -26.3 | PASS |