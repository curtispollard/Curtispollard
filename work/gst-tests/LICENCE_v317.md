# Licence wording: Sole-Trader GST & BAS Tracker FY2026-27 (v3.17)

Australian Counsel · Wed 9 Dec 2026 · Approved scope: Curtis, 9 Dec 2026 (single-user licence and "Licensed to" field).
Fits with: Legal Register row "Fair Go Admin Co. store: tools-not-advice disclaimers, ACL refund wording, no-GST pricing, annual rate check" and Hermes' Fair Go launch pack (9 Dec 2026), sections 3 (Disclaimer, Refunds) and 6 (item 11).
General information, not legal advice. Nothing was published, sent or changed in Notion.

---

## 1. LICENCE_SHORT

*(Start Here tab, next to the "Licensed to" cell. 46 words.)*

> **Single-user licence.** One purchase covers one business: the one named here. Copies for your own backups and devices, and for your own bookkeeper or tax agent to work on your records, are fine. Please don't share, resell or repost this file. Full licence terms are below.

---

## 2. LICENCE_FULL

*(Start Here tab, below the set-up guide; also in the Payhip product description. 247 words including the heading, counted with `wc -w` on the text between the rules below.)*

---

**Licence**

© 2026 Curtis Pollard. All rights reserved.

**One business per purchase.** This licence lets you, as one sole trader, use the tracker for your own business's records.

**What's fine.** You may copy the file for your own backups and devices. You may also give a copy to your own bookkeeper, BAS or tax agent, or anyone helping with your books, so they can work on your records.

**What's not.** Please don't share, resell or repost the file or any part of it, or use it for another business's records. Each business needs its own copy.

**Updates.** If we fix a fault, or a rule the tracker uses changes during FY2026-27 (1 July 2026 to 30 June 2027), the updated file is free to buyers. Email support@fairgoadmin.com.au for the latest version.

**Tools, not advice.** The tracker is a calculation tool and general information, not tax, BAS or financial advice. See the disclaimer on this tab.

**"Licensed to".** Optional. It appears only in your copy.

**Your consumer rights.** Nothing in this licence excludes, restricts or modifies your rights under the Australian Consumer Law. Our goods come with guarantees that cannot be excluded under the Australian Consumer Law. You are entitled to a replacement or refund for a major failure and compensation for any other reasonably foreseeable loss or damage. You are also entitled to have the goods repaired or replaced if the goods fail to be of acceptable quality and the failure does not amount to a major failure.

---

**Copyright line, switch rule (for Daedalus):** use "© 2026 Curtis Pollard" until the ASIC business name "Fair Go Admin Co." is registered. Only after Curtis confirms registration, change it to "© 2026 Curtis Pollard trading as Fair Go Admin Co." in the file, the BAS Summary footer and the listing at the same time.

**"See the disclaimer on this tab"** points to the existing tools-not-advice disclaimer on Start Here (the same text as Hermes' launch pack, section 3). If the disclaimer sits on another tab in v3.17, change "on this tab" to that tab's name.

---

## 3. LICENCE_LISTING

*(Payhip product description, directly above or below the Refunds paragraph, and in the checkout or "terms" field if Payhip offers one. 48 words.)*

> **Single-user licence:** one purchase covers one sole trader's business. Copies for your own backups and devices, and for your own bookkeeper or tax agent, are fine; please don't share, resell or repost the file. Free FY2026-27 updates are included. Your rights under the Australian Consumer Law are not affected.

Placement note: the full licence (section 2) should also appear in the product description, so it is readily available before purchase (ACL s 24(3), transparency). Linking to a page that is not visible before checkout is weaker.

---

## 4. LICENSED_TO_PROMPT

**Cell label (Start Here):**

> Licensed to (your business name)

**Help text** (Excel: Data Validation, Input Message; Google Sheets: Data validation, "Show help text". Title is 22 characters, under Excel's 32-character limit; message is 220 characters, under Excel's 255-character limit):

- Title: `Licensed to (optional)`
- Message:

> Type your name or business name. It shows in a small footer on the BAS Summary, for example "Licensed to Sam Lee Landscaping · Single-user licence". It stays in your copy of the file and isn't sent to us or anyone else.

**Footer on BAS Summary (for Daedalus):**

- Put it in a cell inside the BAS Summary print area (an Excel page footer cannot read a cell without macros, and the file has none).
- When the cell is filled: `Licensed to [name] · Single-user licence · © 2026 Curtis Pollard`
- When it is blank: `Single-user licence · © 2026 Curtis Pollard` (no "Licensed to", no error, no nagging text).
- Small, grey, the same style as the existing print footer text. It must never change, hide or block any figure, check or formula.
- The example name "Sam Lee Landscaping" is fictional. Check it does not clash with the Example tab's fictional landscaper; if it does, use that business's name instead.

---

## 5. ACL and unfair-terms check (sources checked Wed 9 Dec 2026)

### Is the licence covered?

Yes, both ways. The A$29 purchase on Payhip is a standard form contract. Buyers are "consumers" for the consumer guarantees (goods, which include computer software, acquired for A$100,000 or less) and are also small businesses (well under 100 employees and A$10 million turnover). So the unfair contract terms rules (ACL Part 2-3) and the consumer guarantees (Part 3-2 Div 1) both apply. Since 9 Nov 2023, proposing an unfair term (s 23(2A)) or applying or relying on one (s 23(2C)) is a contravention, one per term (s 23(2B)), with civil penalties under s 224.

### Term-by-term check

The test (ACL s 24(1)): a term is unfair if "(a) it would cause a significant imbalance in the parties' rights and obligations arising under the contract; and (b) it is not reasonably necessary in order to protect the legitimate interests of the party who would be advantaged by the term; and (c) it would cause detriment (whether financial or otherwise) to a party if it were to be applied or relied on." Transparency counts (s 24(2)(b), (3)).

| Term | Risk | Why |
| --- | --- | --- |
| One business per purchase | Low | Defines what is bought (the main subject matter and upfront price are outside s 23 under s 26(1)(a), (b)). Protects a legitimate interest (copyright in the file). Matches the A$29 single-business pricing. |
| Backups, devices, own bookkeeper, BAS or tax agent, helper | Low (favours buyer) | Wider than the brief so a spouse or helper doing the books is not in breach. Also consistent with Copyright Act 1968 s 47C (back-up copies of a computer program), which s 47H says a contract cannot exclude or limit, to the extent the workbook is a computer program. |
| No sharing, reselling or reposting | Low | Narrow, plainly worded, reasonably necessary to protect copyright. No penalty, fee, termination, audit, licence-key check or "we may disable" term, so none of the s 25 examples (a)–(d), (h), (k) arise. |
| Updates for FY2026-27 | Low | A promise to the buyer, not a right for us to change the product (s 25(g)) or the terms (s 25(d)). Matches the listing ("an updated file is issued free to buyers"). No delivery mechanism is promised beyond email, because the update route is still open (launch pack, section 6, item 11). |
| "Licensed to" optional, stays in the file | Low | Not a condition of the licence, and no data is collected, so no Privacy Act collection issue arises from the field itself. |
| Tools, not advice | Low | Points to the existing disclaimer; adds no exclusion of liability. |
| Consumer rights sentence | Required | ACL s 64(1): a term is void "to the extent that the term purports to exclude, restrict or modify" the guarantees. Nothing here does. We do not use the s 64A option to limit remedies for business goods to repair or replacement; that would sit badly with the store's "fixed file or full refund, your choice" wording and the "fair or reasonable" test in s 64A(3). Stating the guarantees accurately also avoids a misleading representation about rights and remedies (s 29(1)(m)). |
| No penalties or threats | Clear | Nothing in the licence, label or footer threatens action, fees or disabling. Support macros should say the same in the same tone (ask, don't threaten). |

### Risk notes

1. **Warranty against defects (ACL s 102; Competition and Consumer Regulations 2010 reg 90). Medium, action needed.** "Free fixes" here, and the store's "we'll send a fixed file or give you a full refund, your choice", are likely a "warranty against defects" (a representation that the seller will repair, replace or refund if the goods are defective). Reg 90(2)'s goods text is therefore included word for word in LICENCE_FULL. Reg 90(1) also requires the warranty, in a transparent document, to state prominently the warrantor's name, business address, phone number and email, the period in which a defect must appear, how to claim, who pays the cost of claiming, and that the benefits are in addition to other rights and remedies. That belongs in the store refund policy page (on my list for Fri 8 Jan, launch pack item 4). **Curtis needs to decide on a business address and phone number for it** (a PO box and a mobile can be used; nothing personal goes in Notion). I could not read s 102(2)'s penalty wording today (the fetch was cut off), so I have not stated it.
2. **Copyright line.** "trading as Fair Go Admin Co." only after the ASIC business name is registered (Business Names Registration Act 2011 s 18; not re-read today). Note that Hermes' listing and file use "Fair Go Admin Co." as the seller name; that is fine only once the name is registered, which the launch timeline already requires before listing (step 4).
3. **Support email.** The licence names support@fairgoadmin.com.au, which does not exist until launch steps 5 and 6. Do not ship v3.17 to buyers before it works.
4. **Enforcement.** The licence relies on courtesy and copyright, not technical locks. If a shared copy is found, the response is a polite request to remove it, drafted for Curtis's yes; never a demand for money in support replies. Watch the unfair trading practices rules expected from 1 July 2027.
5. **The licence is not a protection against misuse of figures.** The accuracy gate (Athena's formula tests and the tax agent check) still applies to v3.17 before listing.

### Sources (checked Wed 9 Dec 2026)

- Competition and Consumer Act 2010 (Cth), Schedule 2 (Australian Consumer Law), compilation No. 165, 1 July 2026, legislation.gov.au: s 2 ("goods" includes computer software), s 23(1), (2A), (2B), (2C), s 24(1), (3), s 25, s 26(1), s 54(1), s 64(1), s 64A(1), (3), s 102(1). https://www.legislation.gov.au/C2004A00109/2026-07-01/2026-07-01/text/original/epub/OEBPS/document_4/document_4.html. The register shows a later compilation (C2026C00486, 27 Oct 2026) as the latest; I could read only its contents list, which shows the same section headings. Before sign-off on 8 Jan, confirm no change to these sections in that compilation.
- Competition and Consumer Regulations 2010 (Cth) reg 90 (requirements for warranties against defects, goods text in reg 90(2)), legislation.gov.au, compilation of 13 July 2025 read; the latest (F2026C00856, 1 Sep 2026) showed only its contents list. https://www.legislation.gov.au/F1996B01420/2025-07-13/2025-07-13/text/original/epub/OEBPS/document_1/document_1.html
- Copyright Act 1968 (Cth) ss 47C, 47H, legislation.gov.au (search of the register; the text read was the 11 Dec 2024 compilation). https://www.legislation.gov.au/C1968A00063/2024-12-11/2024-12-11/text/original/epub/OEBPS/document_1/document_1.html
- ACCC, "Businesses urged to remove unfair contract terms ahead of law changes" (media release): penalties from 9 Nov 2023; small business is fewer than 100 employees or turnover under A$10 million; maximum penalty for a company is the greatest of A$50 million, three times the benefit, or 30% of adjusted turnover. https://www.accc.gov.au/media-release/businesses-urged-to-remove-unfair-contract-terms-ahead-of-law-changes. (The ACCC's unfair contract terms and warranties guidance pages returned an access error today, so I relied on the Act, the regulations and this release.)
- Fair Go Legal Register row (2 Dec 2026) and Hermes' launch pack (9 Dec 2026), for wording to match.
