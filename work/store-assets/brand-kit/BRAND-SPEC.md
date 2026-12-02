# Fair Go Admin Co. brand kit: "Squared Away" (v1, 1 Dec 2026)

Logo A, chosen by Curtis on 1 Dec 2026, **subject to a clear trade mark check (Australian Counsel, in progress)**. Do not publish or register anything until that check clears and Curtis says yes.

The mark is a two-column ledger (money in, money out) closed by the accountant's double rule under a total that balances.

## Files

| Folder | Contents |
|---|---|
| `logo/svg/` | Mark: `fgac-mark` (ink tile), `-reverse` (paper tile, for dark grounds), `-mono-ink`, `-mono-black`, `-mono-white` (one colour, ledger knocked out). Lockups: `fgac-lockup-horizontal` and `fgac-lockup-stacked`, each in colour, `-reverse`, `-mono-ink` and `-mono-white`. All text is outlined; every SVG includes clear space x. |
| `logo/png/` | Every SVG above at 512, 1024 and 2048 px wide, transparent background. |
| `favicon/` | `favicon.ico` (16/32/48), `favicon-16/32/48.png` (pixel-snapped favicon cut), `favicon.svg`, `apple-touch-icon-180.png` (full bleed), `icon-512.png`, `icon-512-maskable.png`, `site.webmanifest`, `head-snippet.html`. |
| `social/` | `avatar-square-400/1024.png`, `avatar-circle-400/1024.png` (transparent outside the circle), `og-image-1200x630.png`. |
| `tokens/` | `colours.json` (hex, RGB, usage and the WCAG contrast table), `tokens.css`. |
| `spreadsheet/` | `cover-tab-spec.json` and `cover-tab-reference.xlsx` (Cover tab and a style-sample tab) for Daedalus. |
| `guide/` | One-page brand guide: `fgac-brand-guide.png` (1754 × 1240) and `fgac-brand-guide.pdf`. |
| `fonts/` | OFL 1.1 licence texts for Fraunces and Manrope. |
| `source/` | `build_kit.py` (all logo, favicon, social and guide assets), `build_sheet_spec.py`, `render.js`. Edit the geometry, colours or lockup spacing at the top of `build_kit.py` and rerun to regenerate everything. |

## Colour tokens

| Token | Name | Hex | RGB | Use |
|---|---|---|---|---|
| ink | Eucalypt Ink | #183A2F | 24, 58, 47 | Primary: mark tile, headings, header bands |
| gold | Wattle Gold | #E1A32A | 225, 163, 42 | Accent: the double rule, ADMIN CO., highlights on dark |
| paper | Ledger Paper | #F6F1E7 | 246, 241, 231 | Default light background |
| sand | Sand | #E9E1D0 | 233, 225, 208 | Panels, banding, input cells |
| sage | Gum Sage | #4F6B5F | 79, 107, 95 | Secondary text, captions |
| gold_deep | Wattle Deep | #8A5B0C | 138, 91, 12 | Gold for text and links on light grounds |
| white | White | #FFFFFF | 255, 255, 255 | Cards, sheet cells |

## Contrast (WCAG 2.1; AA text needs 4.5:1, large text and UI need 3:1)

| Foreground on background | Ratio | Result |
|---|---|---|
| Ink on Paper | 11.07 | AA text |
| Ink on White | 12.46 | AA text |
| Ink on Sand | 9.58 | AA text |
| Paper on Ink | 11.07 | AA text |
| Gold on Ink | 5.62 | AA text |
| Ink on Gold | 5.62 | AA text |
| Sage on Paper | 5.18 | AA text |
| Sage on White | 5.83 | AA text |
| Wattle Deep on Paper | 5.21 | AA text |
| Wattle Deep on White | 5.86 | AA text |
| Gold on Paper | 1.97 | Fails: decorative only |
| Gold on White | 2.22 | Fails: decorative only |

Logotypes are exempt from SC 1.4.3, so the gold ADMIN CO. in the positive lockup is fine as a logo. Never set running text in Wattle Gold on light grounds; use Wattle Deep.

## Type pairing

- **Fraunces** (display: headings, product names, the wordmark), weights 500 to 700; 600 is the default. Specimen: https://fonts.google.com/specimen/Fraunces
- **Manrope** (body, UI, tables and figures), weights 400 to 800. ADMIN CO. is Manrope 700, capitals, tracked +30%. Specimen: https://fonts.google.com/specimen/Manrope
- Web embed: `<link href="https://fonts.googleapis.com/css2?family=Fraunces:opsz,wght@9..144,500..700&family=Manrope:wght@400..800&display=swap" rel="stylesheet">`
- Licence: both fonts are under the **SIL Open Font License 1.1** (free for commercial use, including in products and logos; the fonts themselves cannot be sold on their own). Licence texts are in `fonts/`. Reference: https://openfontlicense.org
- Fallbacks: Georgia for Fraunces, Arial for Manrope (Excel, email).

## Clear space and minimum size

- Clear space x = the height of the double-rule band (12/64 of the mark height). Keep x clear on all sides. The SVG and PNG files already include it.
- Minimum sizes: horizontal lockup 120 px / 30 mm wide; stacked lockup 72 px / 20 mm wide; mark 24 px / 7 mm. Below 24 px, use the favicon cut (one entry, heavier double rule).

## Spreadsheet cover tab (for Daedalus)

Full spec: `spreadsheet/cover-tab-spec.json`. Working example: `spreadsheet/cover-tab-reference.xlsx`.

- Cover is the first tab, tab colour Ink, gridlines off, Paper background.
- Header band B2:G9 in Ink. Reverse horizontal lockup PNG at B3, 64 px tall, never stretched.
- Title in Fraunces 26 pt SemiBold, Paper colour. Subtitle in Manrope 10 pt, Paper colour.
- The double-rule motif: a gold (#E1A32A) DOUBLE bottom border on B8:C8, under the title, no wider than the title.
- START HERE label in Manrope 9 pt Bold, Wattle Deep. Items in Manrope 11 pt, Ink.
- NEXT DUE card: F11:G13 filled Sand, value in Fraunces 15 pt, formula-driven.
- Disclaimer in Manrope 9 pt, Sage: "A record-keeping and calculation tool for your own use. We are not a registered tax or BAS agent."
- Data tabs: header row filled Ink with Manrope 10 pt Bold in Paper; banding White and Paper; input cells Sand; totals rows get a thin Ink top border and a DOUBLE Ink bottom border; currency `$#,##0.00;-$#,##0.00`; dates `d mmm yyyy`.

## Voice

"Admin done right. Fair dinkum simple."
Plain, warm and exact. Say what the sheet does, then stop. No hype, fake numbers, scarcity or scare tactics. Australian spelling; dates as 1 Jul 2026.
