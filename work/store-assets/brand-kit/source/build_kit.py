"""Fair Go Admin Co. brand kit, logo A "Squared Away".

Editable source for every asset in the kit. Run:  python3 build_kit.py
Tweak the mark in MARK GEOMETRY, the colours in TOKENS, the lockup proportions in LOCKUPS.
Text is converted to outlines (paths) so the SVGs need no fonts installed.
"""
import io, json, math, os, shutil, subprocess, sys
from fontTools.ttLib import TTFont
from fontTools.pens.svgPathPen import SVGPathPen
from fontTools.pens.transformPen import TransformPen
import uharfbuzz as hb

HERE = os.path.dirname(os.path.abspath(__file__))
KIT = os.path.dirname(HERE)
SCR = "/tmp/claude-0/-home-user/c4d0ab43-6fbf-568d-a19e-3d9b1cb766a6/scratchpad"
FD = f"{SCR}/fonts"
FRA = lambda w: f"{FD}/fontsource-fraunces-5.3.0/package/files/fraunces-latin-{w}-normal.woff"
MAN = lambda w: f"{FD}/fontsource-manrope-5.3.0/package/files/manrope-latin-{w}-normal.woff"

# ------------------------------------------------------------------ TOKENS
T = {
    "ink":        ("#183A2F", "Eucalypt Ink",   "Primary. Mark tile, headings, header bands."),
    "gold":       ("#E1A32A", "Wattle Gold",    "Accent. Double rule, ADMIN CO. on dark, highlights. Not for small text on light."),
    "paper":      ("#F6F1E7", "Ledger Paper",   "Default light background."),
    "sand":       ("#E9E1D0", "Sand",           "Panels, table banding, input cells."),
    "sage":       ("#4F6B5F", "Gum Sage",       "Secondary text, captions, borders."),
    "gold_deep":  ("#8A5B0C", "Wattle Deep",    "Gold for text and links on light backgrounds (passes AA)."),
    "white":      ("#FFFFFF", "White",          "Cards and sheet cells."),
}
C = {k: v[0] for k, v in T.items()}

# ------------------------------------------------------------------ text to outlines
_cache = {}
def _load(p):
    if p not in _cache:
        tt = TTFont(p); tt.flavor = None
        b = io.BytesIO(); tt.save(b); data = b.getvalue()
        _cache[p] = (TTFont(io.BytesIO(data)), hb.Font(hb.Face(data)))
    return _cache[p]

def cap_h(p, size):
    tt, _ = _load(p); return tt["OS/2"].sCapHeight * size / tt["head"].unitsPerEm

def text(p, s, size, x, y, tracking=0.0, anchor="start", fill="#000"):
    tt, font = _load(p); upm = tt["head"].unitsPerEm
    buf = hb.Buffer(); buf.add_str(s); buf.guess_segment_properties()
    hb.shape(font, buf, {"kern": True, "liga": True})
    sc = size / upm; order = tt.getGlyphOrder(); gs = tt.getGlyphSet()
    px = 0; items = []; n = len(buf.glyph_infos)
    for i, (inf, pos) in enumerate(zip(buf.glyph_infos, buf.glyph_positions)):
        items.append((order[inf.codepoint], px + pos.x_offset))
        px += pos.x_advance + (tracking * upm if i < n - 1 else 0)
    w = px * sc
    ox = x - (w / 2 if anchor == "middle" else w if anchor == "end" else 0)
    d = []
    for g, gx in items:
        sp = SVGPathPen(gs); gs[g].draw(TransformPen(sp, (sc, 0, 0, -sc, ox + gx * sc, y))); d.append(sp.getCommands())
    return f'<path fill="{fill}" d="{" ".join(d)}"/>', w

# ------------------------------------------------------------------ MARK GEOMETRY (viewBox 0 0 64 64)
TILE_RX = 13
DIVIDER = (30.9, 11, 2.2, 24)                      # x, y, w, h  (column rule, 45% paper)
ENTRIES = [(14, 15, 11), (21, 10, 15), (28, 13, 8)]  # y, left length (right-aligned to x=27), right length (right-aligned to x=51)
ENTRY_H = 3.4
RULES = [(11, 40, 42, 4.4), (11, 47.6, 42, 4.4)]   # the accountant's double rule
# Small-size (favicon) simplification: one bold entry + a heavier double rule.
FAV_ENTRY = (28, 12, 24, 8)
FAV_RULES = [(12, 32, 40, 8), (12, 44, 40, 8)]

def rr(x, y, w, h, r, fill, op=None):
    o = f' fill-opacity="{op}"' if op is not None else ""
    return f'<rect x="{x}" y="{y}" width="{w}" height="{h}" rx="{r}" fill="{fill}"{o}/>'

def entries():
    out = []
    for y, l1, l2 in ENTRIES:
        out += [(27 - l1, y, l1, ENTRY_H), (51 - l2, y, l2, ENTRY_H)]
    return out

def mark(tile=None, line=None, rule=None, fav=False, tile_shape=True, full_bleed=False):
    """Colour mark. tile=None means no tile (lines only)."""
    tile = C["ink"] if tile is None and tile_shape else tile
    line = line or C["paper"]; rule = rule or C["gold"]
    s = ""
    if tile_shape:
        s += rr(0, 0, 64, 64, 0 if full_bleed else TILE_RX, tile)
    if fav:
        x, y, w, h = FAV_ENTRY; s += rr(x, y, w, h, 2, line)
        for x, y, w, h in FAV_RULES: s += rr(x, y, w, h, 1, rule)
        return s
    x, y, w, h = DIVIDER; s += rr(x, y, w, h, 1.1, line, 0.45)
    for x, y, w, h in entries(): s += rr(x, y, w, h, ENTRY_H / 2, line)
    for x, y, w, h in RULES: s += rr(x, y, w, h, 1, rule)
    return s

def _rrpath(x, y, w, h, r):
    r = min(r, w / 2, h / 2)
    return (f"M{x+r:.3f},{y:.3f}H{x+w-r:.3f}A{r},{r} 0 0 1 {x+w:.3f},{y+r:.3f}V{y+h-r:.3f}A{r},{r} 0 0 1 {x+w-r:.3f},{y+h:.3f}"
            f"H{x+r:.3f}A{r},{r} 0 0 1 {x:.3f},{y+h-r:.3f}V{y+r:.3f}A{r},{r} 0 0 1 {x+r:.3f},{y:.3f}Z")

def mark_mono(col, fav=False):
    """One-colour mark: the tile in one colour with the ledger knocked out (even-odd)."""
    d = _rrpath(0, 0, 64, 64, TILE_RX)
    if fav:
        d += _rrpath(*FAV_ENTRY, 2) + "".join(_rrpath(*r, 1) for r in FAV_RULES)
    else:
        d += _rrpath(*DIVIDER, 1.1) + "".join(_rrpath(*e, ENTRY_H / 2) for e in entries()) + "".join(_rrpath(*r, 1) for r in RULES)
    return f'<path fill="{col}" fill-rule="evenodd" d="{d}"/>'

# ------------------------------------------------------------------ LOCKUPS
M = 100.0                 # mark height in lockup units
CLEAR = M * 12 / 64       # clear space x = height of the double-rule band (12/64 of the mark)
WORD_F, SUB_F = FRA(600), MAN(700)
WORD_SIZE = 66            # Fair Go
SUB_SIZE = 15.5           # ADMIN CO.
SUB_TRACK = 0.30
GAP_MARK_TEXT = 22
GAP_WORD_SUB = 14

def svgdoc(w, h, body, bg=None):
    b = f'<rect width="{w:.2f}" height="{h:.2f}" fill="{bg}"/>' if bg else ""
    return (f'<svg xmlns="http://www.w3.org/2000/svg" width="{w:.0f}" height="{h:.0f}" viewBox="0 0 {w:.2f} {h:.2f}">'
            f'{b}{body}</svg>')

def place(inner, x, y, size):
    return f'<g transform="translate({x:.2f},{y:.2f}) scale({size/64:.5f})">{inner}</g>'

def horizontal(mk, word_col, sub_col, pad=CLEAR, bg=None):
    wc, sc_ = cap_h(WORD_F, WORD_SIZE), cap_h(SUB_F, SUB_SIZE)
    block = wc + GAP_WORD_SUB + sc_
    top = pad + (M - block) / 2
    tx = pad + M + GAP_MARK_TEXT
    w1, ww = text(WORD_F, "Fair Go", WORD_SIZE, tx - 1.5, top + wc, tracking=-0.01, fill=word_col)
    w2, sw = text(SUB_F, "ADMIN CO.", SUB_SIZE, tx + 1, top + block, tracking=SUB_TRACK, fill=sub_col)
    W = tx + max(ww, sw) + pad; H = M + 2 * pad
    return svgdoc(W, H, place(mk, pad, pad, M) + w1 + w2, bg), W, H

def stacked(mk, word_col, sub_col, pad=CLEAR, bg=None):
    ws, ss = WORD_SIZE * 1.0, SUB_SIZE * 1.0
    wc, sc_ = cap_h(WORD_F, ws), cap_h(SUB_F, ss)
    _, ww = text(WORD_F, "Fair Go", ws, 0, 0, tracking=-0.01)
    _, sw = text(SUB_F, "ADMIN CO.", ss, 0, 0, tracking=SUB_TRACK)
    W = max(ww, sw, M) + 2 * pad
    cx = W / 2
    y_word = pad + M + 30 + wc
    y_sub = y_word + GAP_WORD_SUB + sc_
    w1, _ = text(WORD_F, "Fair Go", ws, cx, y_word, tracking=-0.01, anchor="middle", fill=word_col)
    w2, _ = text(SUB_F, "ADMIN CO.", ss, cx, y_sub, tracking=SUB_TRACK, anchor="middle", fill=sub_col)
    H = y_sub + pad
    return svgdoc(W, H, place(mk, cx - M / 2, pad, M) + w1 + w2, bg), W, H

# ------------------------------------------------------------------ contrast
def lum(hx):
    r, g, b = (int(hx[i:i+2], 16) / 255 for i in (1, 3, 5))
    f = lambda c: c / 12.92 if c <= 0.03928 else ((c + 0.055) / 1.055) ** 2.4
    return 0.2126 * f(r) + 0.7152 * f(g) + 0.0722 * f(b)
def ratio(a, b):
    la, lb = sorted((lum(a), lum(b)), reverse=True); return (la + 0.05) / (lb + 0.05)
def rgb(hx): return tuple(int(hx[i:i+2], 16) for i in (1, 3, 5))

PAIRS = [("ink", "paper"), ("ink", "white"), ("ink", "sand"), ("paper", "ink"), ("gold", "ink"), ("ink", "gold"),
         ("sage", "paper"), ("sage", "white"), ("gold_deep", "paper"), ("gold_deep", "white"), ("gold", "paper"), ("gold", "white")]

# ------------------------------------------------------------------ build
def W_(path, s):
    os.makedirs(os.path.dirname(path), exist_ok=True); open(path, "w").write(s)

def main():
    L = f"{KIT}/logo"; FV = f"{KIT}/favicon"; SO = f"{KIT}/social"; G = f"{KIT}/guide"; TK = f"{KIT}/tokens"
    for d in (L, FV, SO, G, TK):
        shutil.rmtree(d, ignore_errors=True)
    jobs = []
    def png(svgpath, outbase, w, h, sizes=(512, 1024, 2048)):
        for s in sizes:
            hh = round(h * s / w)
            jobs.append(dict(src=svgpath, out=f"{outbase}-{s}.png", w=s, h=hh, transparent=True))

    ink, gold, paper = C["ink"], C["gold"], C["paper"]
    # --- marks
    marks = {
        "fgac-mark":            mark(),                                      # ink tile, paper ledger, gold rule
        "fgac-mark-reverse":    mark(tile=paper, line=ink),                  # paper tile for dark backgrounds
        "fgac-mark-mono-ink":   mark_mono(ink),
        "fgac-mark-mono-black": mark_mono("#000000"),
        "fgac-mark-mono-white": mark_mono("#FFFFFF"),
    }
    for k, inner in marks.items():
        p = f"{L}/svg/{k}.svg"; W_(p, svgdoc(64, 64, inner)); png(p, f"{L}/png/{k}", 64, 64)
    # --- lockups
    lock = {
        "fgac-lockup-horizontal":            horizontal(mark(), ink, gold),
        "fgac-lockup-horizontal-reverse":    horizontal(mark(tile=paper, line=ink), paper, gold),
        "fgac-lockup-horizontal-mono-ink":   horizontal(mark_mono(ink), ink, ink),
        "fgac-lockup-horizontal-mono-white": horizontal(mark_mono("#FFFFFF"), "#FFFFFF", "#FFFFFF"),
        "fgac-lockup-stacked":               stacked(mark(), ink, gold),
        "fgac-lockup-stacked-reverse":       stacked(mark(tile=paper, line=ink), paper, gold),
        "fgac-lockup-stacked-mono-ink":      stacked(mark_mono(ink), ink, ink),
        "fgac-lockup-stacked-mono-white":    stacked(mark_mono("#FFFFFF"), "#FFFFFF", "#FFFFFF"),
    }
    dims = {}
    for k, (s, w, h) in lock.items():
        p = f"{L}/svg/{k}.svg"; W_(p, s); png(p, f"{L}/png/{k}", w, h); dims[k] = (w, h)
    # --- favicons: simplified mark at 16/32/48, full mark at 180 (full bleed for iOS) and 512
    fav_small = f"{FV}/favicon.svg"; W_(fav_small, svgdoc(64, 64, mark(fav=True)))
    for s in (16, 32, 48):
        jobs.append(dict(src=fav_small, out=f"{FV}/favicon-{s}.png", w=s, h=s, transparent=True))
    at = f"{FV}/_apple-touch.svg"
    W_(at, svgdoc(64, 64, f'<rect width="64" height="64" fill="{ink}"/>' + place(mark(tile_shape=False), 6, 6, 52)))
    jobs.append(dict(src=at, out=f"{FV}/apple-touch-icon-180.png", w=180, h=180))
    jobs.append(dict(src=f"{L}/svg/fgac-mark.svg", out=f"{FV}/icon-512.png", w=512, h=512, transparent=True))
    mk = f"{FV}/_maskable.svg"
    W_(mk, svgdoc(64, 64, f'<rect width="64" height="64" fill="{ink}"/>' + place(mark(tile_shape=False), 12.8, 12.8, 38.4)))
    jobs.append(dict(src=mk, out=f"{FV}/icon-512-maskable.png", w=512, h=512))
    W_(f"{FV}/site.webmanifest", json.dumps({"name": "Fair Go Admin Co.", "short_name": "Fair Go", "icons": [
        {"src": "/icon-512.png", "sizes": "512x512", "type": "image/png"},
        {"src": "/icon-512-maskable.png", "sizes": "512x512", "type": "image/png", "purpose": "maskable"}],
        "theme_color": ink, "background_color": paper, "display": "standalone"}, indent=2))
    W_(f"{FV}/head-snippet.html",
       '<link rel="icon" href="/favicon.ico" sizes="16x16 32x32 48x48">\n'
       '<link rel="icon" href="/favicon.svg" type="image/svg+xml">\n'
       '<link rel="apple-touch-icon" href="/apple-touch-icon-180.png">\n'
       '<link rel="manifest" href="/site.webmanifest">\n'
       f'<meta name="theme-color" content="{ink}">\n')
    # --- social
    av = f"{SO}/_avatar-square.svg"
    W_(av, svgdoc(64, 64, f'<rect width="64" height="64" fill="{ink}"/>' + place(mark(tile_shape=False), 10, 10, 44)))
    avc = f"{SO}/_avatar-circle.svg"
    W_(avc, svgdoc(64, 64, f'<circle cx="32" cy="32" r="32" fill="{ink}"/>' + place(mark(tile_shape=False), 13, 12.4, 38)))
    for s in (400, 1024):
        jobs.append(dict(src=av, out=f"{SO}/avatar-square-{s}.png", w=s, h=s))
        jobs.append(dict(src=avc, out=f"{SO}/avatar-circle-{s}.png", w=s, h=s, transparent=True))
    # OG image (HTML, real fonts)
    hz = open(f"{L}/svg/fgac-lockup-horizontal.svg").read()
    W_(f"{HERE}/og.html", OG_HTML.format(**C).replace("%LOCKUP%", hz).replace("%FONTS%", FONT_CSS))
    jobs.append(dict(src=f"{HERE}/og.html", out=f"{SO}/og-image-1200x630.png", w=1200, h=630, html=True))
    # --- tokens + contrast
    rows = []
    for a, b in PAIRS:
        r_ = ratio(C[a], C[b])
        rows.append(dict(fg=a, bg=b, fg_hex=C[a], bg_hex=C[b], ratio=round(r_, 2),
                         normal_text_AA=r_ >= 4.5, large_text_AA=r_ >= 3.0, ui_graphics_AA=r_ >= 3.0))
    tok = {k: dict(name=v[1], hex=v[0], rgb=rgb(v[0]), use=v[2]) for k, v in T.items()}
    W_(f"{TK}/colours.json", json.dumps(dict(colours=tok, contrast_wcag21=rows), indent=2))
    W_(f"{TK}/tokens.css", ":root{\n" + "".join(f"  --fg-{k.replace('_','-')}: {v[0]}; /* {v[1]} rgb{rgb(v[0])} */\n" for k, v in T.items())
       + "  --fg-font-display: 'Fraunces', Georgia, serif;\n  --fg-font-body: 'Manrope', 'Segoe UI', Arial, sans-serif;\n}\n")
    # --- guide (HTML -> PNG + PDF)
    fav_svg = open(fav_small).read()
    guide = GUIDE_HTML.format(**C).replace("%FONTS%", FONT_CSS)
    rep = {"%HZ%": hz, "%ST%": open(f"{L}/svg/fgac-lockup-stacked.svg").read(),
           "%HZR%": open(f"{L}/svg/fgac-lockup-horizontal-reverse.svg").read(),
           "%HZM%": open(f"{L}/svg/fgac-lockup-horizontal-mono-ink.svg").read(),
           "%MK%": open(f"{L}/svg/fgac-mark.svg").read(), "%FAV%": fav_svg,
           "%CLEAR%": clear_space_svg(), "%DONTS%": donts_svg(), "%CONTRAST%": contrast_rows(rows)}
    for k, v in rep.items(): guide = guide.replace(k, v)
    W_(f"{HERE}/guide.html", guide)
    jobs.append(dict(src=f"{HERE}/guide.html", out=f"{G}/fgac-brand-guide.png", w=1754, h=1240, html=True,
                     pdf=f"{G}/fgac-brand-guide.pdf"))
    W_(f"{HERE}/jobs.json", json.dumps(jobs))
    subprocess.run(["node", f"{HERE}/render.js", f"{HERE}/jobs.json"], check=True)
    # .ico from the three hand-rendered sizes
    subprocess.run(["convert", f"{FV}/favicon-16.png", f"{FV}/favicon-32.png", f"{FV}/favicon-48.png", f"{FV}/favicon.ico"], check=True)
    for f in ("_apple-touch.svg", "_maskable.svg"): os.remove(f"{FV}/{f}")
    for f in ("_avatar-square.svg", "_avatar-circle.svg"): os.remove(f"{SO}/{f}")
    print(json.dumps({k: [round(w), round(h)] for k, (w, h) in dims.items()}))
    for r_ in rows: print(f'{r_["fg"]:>10} on {r_["bg"]:<6} {r_["ratio"]:>5}  AA-text {"PASS" if r_["normal_text_AA"] else "fail"}  AA-large/UI {"PASS" if r_["large_text_AA"] else "fail"}')

FONT_CSS = "\n".join(
    f"@font-face{{font-family:'{fam}';src:url('file://{p}2') format('woff2');font-weight:{w};}}"
    for fam, fn, ws in (("Fraunces", FRA, (400, 500, 600, 700)), ("Manrope", MAN, (400, 500, 600, 700, 800)))
    for w in ws for p in [fn(w)])

def clear_space_svg():
    s, _, _ = horizontal(mark(), C["ink"], C["gold"], pad=CLEAR)
    w = float(s.split('viewBox="0 0 ')[1].split(" ")[0]); h = M + 2 * CLEAR
    x = CLEAR
    inner = s.split(">", 1)[1].rsplit("</svg>", 1)[0]
    g = (f'<rect x="0" y="0" width="{w:.1f}" height="{h:.1f}" fill="none" stroke="{C["sage"]}" stroke-width="1.2" stroke-dasharray="5 4"/>'
         f'<rect x="{x}" y="{x}" width="{w-2*x:.1f}" height="{h-2*x:.1f}" fill="none" stroke="{C["sage"]}" stroke-opacity=".5" stroke-width="1"/>')
    for (cx, cy) in ((0, 0), (w - x, 0), (0, h - x), (w - x, h - x)):
        g += f'<rect x="{cx:.1f}" y="{cy:.1f}" width="{x:.2f}" height="{x:.2f}" fill="{C["gold"]}" fill-opacity=".28"/>'
    lab, _ = text(MAN(800), "x", 13, x / 2, x / 2 + 4.5, anchor="middle", fill=C["ink"])
    return (f'<svg viewBox="-2 -2 {w+4:.1f} {h+4:.1f}" style="width:100%;height:auto;display:block">{g}{inner}{lab}</svg>')

def donts_svg():
    """Four don'ts, drawn: recolour, stretch, rotate, effects."""
    cells = []
    mk = lambda inner: f'<svg viewBox="-8 -8 80 80" width="96" height="96">{inner}</svg>'
    cells.append(("Recolour the mark", mk(mark(tile="#2A5DB0", rule="#E0457B"))))
    cells.append(("Stretch or squash", mk(f'<g transform="translate(-6,10) scale(1.2,0.7)">{mark()}</g>')))
    cells.append(("Rotate or tilt", mk(f'<g transform="rotate(-14 32 32)">{mark()}</g>')))
    cells.append(("Add shadows or effects", mk(f'<defs><filter id="sh"><feDropShadow dx="3" dy="4" stdDeviation="2.5" flood-opacity=".55"/></filter></defs><g filter="url(#sh)">{mark()}</g>')))
    cells.append(("Drop the double rule", mk(mark().split('<rect x="11" y="40"')[0])))
    cells.append(("Set it on busy or low-contrast colour", mk(f'<rect x="-8" y="-8" width="80" height="80" fill="#3E6A55"/>{mark()}')))
    return "".join(f'<div class="dont">{svg}<div class="x"></div><span>{t}</span></div>' for t, svg in cells)

def contrast_rows(rows):
    nm = {k: v[1] for k, v in T.items()}
    out = ""
    for r_ in rows:
        v = "AA text" if r_["normal_text_AA"] else ("AA large / UI only" if r_["large_text_AA"] else "Decorative only")
        cls = "ok" if r_["normal_text_AA"] else ("mid" if r_["large_text_AA"] else "no")
        out += (f'<tr><td><span class="chip" style="background:{r_["bg_hex"]};color:{r_["fg_hex"]}">Aa</span></td>'
                f'<td>{nm[r_["fg"]]} on {nm[r_["bg"]]}</td><td class="num">{r_["ratio"]:.2f}:1</td><td class="{cls}">{v}</td></tr>')
    return out

OG_HTML = """<!doctype html><html><head><meta charset="utf-8"><style>%FONTS%
html,body{{margin:0;width:1200px;height:630px;overflow:hidden;background:{paper}}}
.wrap{{position:relative;width:1200px;height:630px;box-sizing:border-box;padding:86px 96px}}
.lock svg{{height:150px;width:auto;display:block;margin:-28px 0 0 -28px}}
h1{{font:600 64px/1.08 Fraunces;color:{ink};margin:58px 0 0;letter-spacing:-.01em}}
p{{font:500 26px/1.4 Manrope;color:{sage};margin:22px 0 0}}
.wm{{position:absolute;right:70px;top:86px;width:330px;height:330px}}
.rule{{position:absolute;left:96px;right:96px;bottom:70px}}
.rule i{{display:block;height:7px;background:{gold};border-radius:2px}} .rule i+i{{margin-top:7px}}
.band{{position:absolute;right:0;top:0;width:300px;height:630px;background:{ink}}}
.band svg{{position:absolute;left:50px;top:115px;width:200px;height:200px}}
</style></head><body><div class="wrap">
<svg class="wm" viewBox="8 8 48 48">%WM%</svg>
<div class="lock">%LOCKUP%</div>
<h1>Admin done right.<br>Fair dinkum simple.</h1>
<p>Spreadsheets for Australian money and life admin.</p>
<div class="rule"><i></i><i></i></div>
</div></body></html>"""

GUIDE_HTML = """<!doctype html><html><head><meta charset="utf-8"><style>%FONTS%
*{{box-sizing:border-box}}
html,body{{margin:0;width:1754px;height:1240px;overflow:hidden;background:{paper};color:{ink};font-family:Manrope}}
.page{{display:grid;grid-template-columns:520px 1fr;height:1240px}}
.side{{background:{ink};color:{paper};padding:64px 56px;display:flex;flex-direction:column}}
.eyebrow{{font:800 13px Manrope;letter-spacing:.24em;color:{gold};text-transform:uppercase}}
.side h1{{font:600 52px/1.05 Fraunces;margin:18px 0 0;letter-spacing:-.01em}}
.side .lock svg{{width:92%;height:auto;display:block;margin:22px 0 0 -16px}}
.voice{{margin-top:auto;border-top:1px solid rgba(246,241,231,.25);padding-top:28px}}
.voice q{{display:block;font:600 32px/1.2 Fraunces;margin-top:12px;color:{paper};quotes:none}}
.voice .rule i{{display:block;height:5px;width:190px;background:{gold};border-radius:1px;margin-top:5px}}
.voice .rule{{margin-top:18px}}
.voice p{{font:500 16px/1.55 Manrope;color:rgba(246,241,231,.82);margin:18px 0 0}}
.side .story{{font:500 16px/1.6 Manrope;color:rgba(246,241,231,.86);margin-top:22px}}
.stype{{margin-top:30px;border-top:1px solid rgba(246,241,231,.25);padding-top:24px}}
.stype .f{{font:600 34px/1.1 Fraunces;color:{paper};margin-top:12px}} .stype .m{{font:700 24px/1.2 Manrope;color:{paper};margin-top:16px}}
.stype p{{font:500 14px/1.55 Manrope;color:rgba(246,241,231,.8);margin:6px 0 0}}
.main{{padding:48px 56px;display:grid;grid-template-columns:1fr 1fr;grid-template-rows:auto auto auto;gap:24px 32px;align-content:start}}
.card{{background:#fff;border-radius:16px;padding:22px 26px}}
h2{{font:600 26px Fraunces;margin:0 0 6px}}
.sub{{font:500 14px/1.5 Manrope;color:{sage};margin:0 0 16px}}
.sizes{{display:flex;align-items:flex-end;gap:26px;margin-top:6px}}
.sizes div{{text-align:center;font:600 12px Manrope;color:{sage}}}
.sizes svg{{display:block;margin:0 auto 8px}}
.do ul{{margin:0;padding-left:20px;font:500 14px/1.6 Manrope}}
.donts{{display:grid;grid-template-columns:repeat(6,1fr);gap:12px}}
.dont{{position:relative;background:{paper};border-radius:12px;padding:12px 8px 12px;text-align:center}}
.dont svg{{display:block;margin:0 auto}}
.dont .x{{position:absolute;top:8px;right:8px;width:22px;height:22px;border-radius:11px;background:#B3261E}}
.dont .x:before,.dont .x:after{{content:"";position:absolute;left:10px;top:5px;width:2px;height:12px;background:#fff;transform:rotate(45deg)}}
.dont .x:after{{transform:rotate(-45deg)}}
.dont span{{display:block;font:600 12px/1.35 Manrope;color:{ink};margin-top:8px}}
.pal{{display:grid;grid-template-columns:repeat(3,1fr);gap:10px}}
.sw{{border-radius:10px;padding:12px 12px 10px;font:600 12px/1.45 Manrope;border:1px solid rgba(24,58,47,.12)}}
.sw b{{display:block;font:700 14px Manrope}}
table{{border-collapse:collapse;width:100%;font:500 13px Manrope}}
td{{padding:3px 6px;border-bottom:1px solid {sand}}}
td.num{{font-variant-numeric:tabular-nums;font-weight:700;text-align:right}}
td.ok{{color:#1E6B3A;font-weight:700}} td.mid{{color:{gold_deep};font-weight:700}} td.no{{color:#9A2A20;font-weight:700}}
.chip{{display:inline-block;width:34px;text-align:center;border-radius:6px;font:700 13px/22px Fraunces;border:1px solid rgba(0,0,0,.08)}}
.type .f{{font:600 40px/1.1 Fraunces}} .type .m{{font:500 18px/1.5 Manrope;margin-top:8px}}
.type .meta{{font:600 12px/1.6 Manrope;color:{sage};margin-top:12px}}
.span2{{grid-column:1 / span 2}}
.inuse{{margin-top:16px}} .hb{{background:{ink};border-radius:10px;padding:16px 20px 14px}}
.hb .t{{font:600 22px Fraunces;color:{paper}}} .hb .s{{font:500 12px Manrope;color:rgba(246,241,231,.8);margin-top:4px}}
.hb .dr{{margin-top:10px;width:150px}} .hb .dr i{{display:block;height:3px;background:{gold}}} .hb .dr i+i{{margin-top:3px}}
.inuse .cap{{font:500 12.5px/1.5 Manrope;color:{sage};margin-top:8px}}
</style></head><body><div class="page">
<div class="side">
  <div class="eyebrow">Brand guide · v1 · Dec 2026</div>
  <h1>Fair Go Admin Co.</h1>
  <div class="lock">%HZR%</div>
  <div class="story">The mark is a two-column ledger, money in and money out, closed by the double rule an accountant draws under a total that balances. Eucalypt green for trust, wattle gold for the finished total.</div>
  <div class="stype"><div class="eyebrow">Type pairing</div>
    <div class="f">Fraunces 600</div><p>Headings, product names, the wordmark. 500 to 700, never below 18 px.</p>
    <div class="m">Manrope 400 to 800</div><p>Body, UI, tables and figures (tabular numerals). ADMIN CO. is Manrope 700, capitals, tracked +30%.</p>
    <p style="margin-top:10px;color:{gold}">Both free on Google Fonts under the SIL Open Font License 1.1.</p></div>
  <div class="voice"><div class="eyebrow">Voice line</div>
    <q>Admin done right.<br>Fair dinkum simple.</q><div class="rule"><i></i><i></i></div>
    <p>Plain, warm, exact. Say what the sheet does and stop. No hype, no fake numbers, no scare tactics. Australian spelling; dates as 1 Jul 2026.</p></div>
</div>
<div class="main">
  <div class="card"><h2>Clear space</h2><p class="sub">Keep x clear on every side. x = the height of the double-rule band (12/64 of the mark).</p>%CLEAR%</div>
  <div class="card"><h2>Minimum size</h2><p class="sub">Below 24 px use the favicon cut (one entry, heavier rule).</p>
    <div class="sizes">
      <div><svg width="120" height="{{hzh120}}" viewBox="0 0 {{hzw}} {{hzh}}">%HZIN%</svg>Horizontal<br>120 px · 30 mm</div>
      <div><svg width="24" height="24" viewBox="0 0 64 64">%MKIN%</svg>Mark<br>24 px · 7 mm</div>
      <div><svg width="16" height="16" viewBox="0 0 64 64">%FAVIN%</svg>Favicon<br>16 px</div>
      <div><svg width="64" height="64" viewBox="0 0 64 64">%FAVIN%</svg>Favicon cut<br>(enlarged)</div>
    </div>
    <div class="do" style="margin-top:18px"><h2 style="font-size:20px">Do</h2><ul>
      <li>Use the supplied SVG or PNG files; never retype the wordmark.</li>
      <li>Ink tile on light grounds; reverse (paper tile) on Eucalypt Ink.</li>
      <li>One-colour version for stamps, embossing and single-ink print.</li>
    </ul></div></div>
  <div class="card span2"><h2>Don't</h2><p class="sub">The mark only works when the ledger reads as a ledger.</p><div class="donts">%DONTS%</div></div>
  <div class="card"><h2>Colour</h2><p class="sub">Hex · RGB. Wattle Gold is for the rule and accents; use Wattle Deep for gold text on light.</p>
    <div class="pal">
      <div class="sw" style="background:{ink};color:{paper}"><b>Eucalypt Ink</b>#183A2F<br>24 · 58 · 47</div>
      <div class="sw" style="background:{gold};color:{ink}"><b>Wattle Gold</b>#E1A32A<br>225 · 163 · 42</div>
      <div class="sw" style="background:{paper};color:{ink}"><b>Ledger Paper</b>#F6F1E7<br>246 · 241 · 231</div>
      <div class="sw" style="background:{sand};color:{ink}"><b>Sand</b>#E9E1D0<br>233 · 225 · 208</div>
      <div class="sw" style="background:{sage};color:#fff"><b>Gum Sage</b>#4F6B5F<br>79 · 107 · 95</div>
      <div class="sw" style="background:{gold_deep};color:#fff"><b>Wattle Deep</b>#8A5B0C<br>138 · 91 · 12</div>
    </div>
    <div class="inuse"><div class="hb"><div class="t">Sole-Trader GST &amp; BAS Tracker</div><div class="s">FY2026-27 · 1 Jul 2026 to 30 Jun 2027</div><div class="dr"><i></i><i></i></div></div>
      <div class="cap">In use: the spreadsheet cover band. Ink band, Fraunces title in paper, gold double rule under the title.</div></div></div>
  <div class="card"><h2>Contrast (WCAG 2.1)</h2><p class="sub">AA text needs 4.5:1; large text and UI need 3:1. Logos are exempt (SC 1.4.3), so gold ADMIN CO. stays in the logo only.</p>
    <table>%CONTRAST%</table></div>
</div></div></body></html>"""

if __name__ == "__main__":
    # Fill the inline pieces the templates need, then build.
    def _inner(s): return s.split(">", 1)[1].rsplit("</svg>", 1)[0]
    _hz, _w, _h = horizontal(mark(), C["ink"], C["gold"])
    GUIDE_HTML = (GUIDE_HTML.replace("{{hzw}}", f"{_w:.1f}").replace("{{hzh}}", f"{_h:.1f}").replace("{{hzh120}}", f"{120*_h/_w:.1f}")
                  .replace("%HZIN%", _inner(_hz)).replace("%MKIN%", mark()).replace("%FAVIN%", mark(fav=True)))
    OG_HTML = OG_HTML.replace("%WM%", mark(tile_shape=False, line=C["sand"], rule=C["sand"]))
    main()
