# Tax & Compliance review of tracker v3.14 (7 Dec 2026)
Verdict: Fix (notes only), 94/100. Formulas correct; 186/186.

1. Rules & Sources row 24 ($1,000 tax invoice rule)
   - C24: `GST Act s29-70(1)(c)`
   - D24: `A New Tax System (Goods and Services Tax) Act 1999`
   - E24: `https://www.legislation.gov.au/C2004A00446/latest/text`
   - Drop GSTR 2013/1 (not verifiable; ato.gov.au blocked).
2. G44: `Sales marked "Export (GST-free)": goods you export, at their free-on-board (FOB) value. If you charge the customer for overseas freight or insurance, enter that part as a separate "GST-free" line so it goes to G3. Exported services go to G3 too.`
3. G45: `Sales marked "GST-free", including exported services (s38-190) and overseas freight or insurance on exports. G2 + G3 = row 9`
   Income tab "Export (GST-free)" input prompt: `Exported goods only (FOB value). Exported services: pick "GST-free".`
4. check.py case 28: the description still says 3,405.36; update it to 2,965.36 (hand-checked: E1 1,210 + E2 78.76 + E3 45.50 + E4 88 + E5 10 + E6 300 + E7 94.05 + E8 1,139.05).

Sources: legislation.gov.au compilation of the GST Act (s29-70); MYOB G2/G3 guides (practice-support.myob.com/taxau2024/other-gst-free-sales-label-g3); ATO Step 1 Sales page (search extract only).
Lesson for Daedalus: when a primary site is blocked, cite the provision you can read and drop any unverified ruling. A label rule must cover everything a user may put in that category.
