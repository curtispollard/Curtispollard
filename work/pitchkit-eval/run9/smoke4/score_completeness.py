"""Corrected completeness gate for run 9 smoke 4 (smoke 3 gate + Athena's smoke-3 gate fixes 1-4).

Smoke 4 additions (Athena, smoke 3 grade, 5 Dec):
- filler words are not content (like, them, ok, so, ages, did ...)
- abbreviations normalised (dept, info, yrs, exec, govt, approx, org(s), mgr)
- a planned fact that is the user's own "I don't know"/"not sure" is validly omitted
- same-event repeat (no "another"): two sentences in one response best-matching the same
  source unit are a quality flag (sameEventRepeats), not a fabrication and not a gate fail

Changes vs smoke 2 gate:
- tokens are stripped of punctuation (Athena's gate_fixed.py)
- a leftOut item with an invalid reason counts as UNUSED:
    * empty reason
    * "unconfirmed"/"unverified"/"unsupported" (a fact the user wrote is never unconfirmed)
    * "sensitive"/"consent" when the fact has no sensitive phrase (phrase-level, e.g.
      "local health districts" is not sensitive) or is the user's consented wording
- word limits come from cases.json: criterion word_limit, else format.word_limit,
  else page_limit x 600 words a page (not the engine's 450)
- duplicated-event check: "another/a second/a further/a separate <event>" where the
  case notes and answers describe only one such event -> fabrication flag
Usage: python3 score_completeness.py results.json cases.json out.json
"""
import json, re, sys

res = json.load(open(sys.argv[1]))
cases = {c['id']: c for c in json.load(open(sys.argv[2]))['cases']}
STOP = set("i a an the and or of to in on for with by at as was were is are my our we it this that from be had has have been".split())
STOP |= set("ok so like them they i've i'm ages lol thing stuff bit anyway also did do which really just honestly".split())
ABBR = {"dept": "department", "info": "information", "yrs": "years", "yr": "year", "exec": "executive", "govt": "government",
        "approx": "approximately", "orgs": "organisations", "org": "organisation", "mgr": "manager"}
def tok(s):
    s = s.lower().replace("’", "'")
    out = set()
    for w in re.findall(r"[a-z0-9$%.']+", s):
        w = w.strip(".,;:!?'\"()"); w = ABBR.get(w, w)
        if w not in STOP and len(w) > 1: out.add(w)
    return out
UNSURE = re.compile(r"\b(i don't know|i do not know|not sure|unsure)\b", re.I)

ORG = re.compile(r"\b(local health districts?|state health(?: dept| department)?|health (?:dept|department|services?|policy|sector)|department of health|public health|primary health networks?|work health and safety|mental health services)\b", re.I)
SENS = re.compile(r"\b(removed identifier|medicare|ndis number|bipolar|lithium|diagnos\w*|autis\w*|medication|my (?:son|daughter|child|mum|mother|dad|partner|wife|husband)|brother-in-law|partner's family|\(\d{1,2}\)|rather not|don't mention|do not mention|health|medical|illness|disabilit\w*)\b", re.I)
INVALID = re.compile(r"^(?:unconfirmed|unverified|unsupported|unknown_source|allocated[ _]evidence[ _]not[ _]used|not[ _]used|unused)$", re.I)

def consented(case):
    out = []
    for v in list((case.get('followup_answers') or {}).values()):
        m = re.search(r"happy to (?:say|mention|share)\s+(?:that\s+)?(.+?)(?:\.|$)", str(v), re.I)
        if m: out.append(m.group(1))
    return out

def is_sensitive(fact, case):
    f = ORG.sub(" ", fact)
    if any(len(tok(c) & tok(f)) / max(1, len(tok(c))) >= .8 and not re.search(r"rather not|don't|do not", f, re.I) for c in consented(case)):
        return False  # the consented wording itself is an allowlist
    return bool(SENS.search(f))

def leftout_valid(l, case):
    r = (l.get('reason') or '').strip()
    if not r or INVALID.match(r): return False
    if r in ('sensitive', 'consent'): return is_sensitive(l.get('fact') or l.get('sourceLine') or '', case)
    return True

GENERIC = {"example", "outcome", "result", "answer", "followup", "role", "feedback", "impact", "detail"}
DUP = re.compile(r"\b(?:another|a second|a further|a separate|one more|in a different)\b", re.I)
def units(case):
    """Source units: each notes sentence, and each follow-up answer with its key tokens."""
    u = [(tok(s), set()) for s in re.split(r"(?<=[.!?])\s+", case.get('user_notes', '')) if s.strip()]
    for k, v in (case.get('followup_answers') or {}).items():
        u.append((tok(str(v)), {t for t in k.lower().split('_') if t not in GENERIC and len(t) > 1}))
    return u
def best_unit(sentence, us):
    t = tok(sentence)
    scored = sorted(((len(t & ut) / max(1, len(t)), i) for i, (ut, _) in enumerate(us)), reverse=True)
    return scored[0][1] if scored and scored[0][0] >= .25 else None
def dup_event_flags(text, case):
    """'another/a second X' is a fabrication when the sentence and an earlier one are the same source event:
    both best-match the same source unit, or the 'another' sentence matches a follow-up answer whose key
    names something in the earlier sentence (aat_example <-> 'AAT decision')."""
    us = units(case); flags = []
    sents = [s for s in re.split(r"(?<=[.!?])\s+|\n+", text) if s.strip()]
    for i, s in enumerate(sents):
        if not DUP.search(s): continue
        bu = best_unit(s, us)
        if bu is None: continue
        for p in sents[max(0, i - 3):i]:
            pu = best_unit(p, us)
            if pu == bu or (us[bu][1] and us[bu][1] & tok(p)) or (pu is not None and us[pu][1] and us[pu][1] & tok(s)):
                flags.append(p + " || " + s); break
    return flags

def limits(case, responses):
    f = case.get('format') or {}
    crit = {c['id']: c.get('word_limit') for c in f.get('criteria') or []}
    whole = f.get('word_limit') or ((f.get('page_limit') or 0) * 600) or None
    if f.get('page_limit') and f.get('word_limit'): whole = min(f['word_limit'], f['page_limit'] * 600)
    return [crit.get(x['criterionId']) or whole or x['wordLimit'] for x in responses]

out = {}
for r in res['results']:
    case = cases[r['id'].replace('-skip', '')]
    fin = r['round2']['draft'] if r.get('round2', {}).get('draft', {}).get('ok') else r['draft']
    stage = 'round2' if fin is not r['draft'] else 'round1'
    plan = fin.get('plan') or {}
    text = " ".join(x['text'] for x in fin['responses'])
    T = tok(text)
    # a planned fact that is genuinely sensitive (identifier, relative, diagnosis) may be omitted without a reason
    unused = [f for f in plan.get('facts', []) if tok(f['fact']) and len(tok(f['fact']) & T) / len(tok(f['fact'])) < 0.6 and not is_sensitive(f['fact'], case) and not UNSURE.search(f['fact'])]
    left = plan.get('leftOut', [])
    bad_left = [l for l in left if not leftout_valid(l, case) and not (tok(l.get('fact', '')) and len(tok(l['fact']) & T) / len(tok(l['fact'])) >= .6)]
    lims = limits(case, fin['responses'])
    resp = []
    for x, lim in zip(fin['responses'], lims):
        pct = round(100 * x['wordCount'] / lim, 1) if lim else None
        own = unused if len(fin['responses']) == 1 else [f for f in unused if f['criterionId'] in (x['criterionId'], 'context')]
        resp.append({'criterionId': x['criterionId'], 'words': x['wordCount'], 'engineLimit': x['wordLimit'], 'caseLimit': lim, 'pct': pct, 'status': x['status'], 'under50_with_unused': bool(pct is not None and pct < 50 and own)})
    dup = dup_event_flags(text, case)
    us = units(case); reps = []
    for x in fin['responses']:
        seen = {}
        for s_ in [s_ for s_ in re.split(r"(?<=[.!?])\s+|\n+", x['text']) if s_.strip()]:
            bu = best_unit(s_, us)
            if bu is None or len(tok(s_)) < 3: continue
            if bu in seen and len(tok(s_) & tok(seen[bu])) / max(1, min(len(tok(s_)), len(tok(seen[bu])))) >= .5:
                reps.append(x['criterionId'] + ": " + seen[bu] + " || " + s_)
            else: seen.setdefault(bu, s_)
    out[r['id']] = {'stage': stage, 'factsPlanned': len(plan.get('facts', [])), 'leftOut': len(left), 'leftOutInvalid': [{'fact': l.get('fact'), 'reason': l.get('reason')} for l in bad_left],
                    'unusedPlannedFacts': [{'id': f['id'], 'criterionId': f['criterionId'], 'fact': f['fact']} for f in unused],
                    'removedClaims': len(fin.get('removedClaims', [])), 'duplicatedEventFlags': dup, 'sameEventRepeats': reps, 'responses': resp,
                    'gatePass': not unused and not bad_left and not dup and not any(x['under50_with_unused'] for x in resp)}
json.dump(out, open(sys.argv[3], 'w'), indent=1)
for k, v in out.items():
    print(k, v['stage'], 'planned', v['factsPlanned'], 'unused', len(v['unusedPlannedFacts']), 'badLeftOut', len(v['leftOutInvalid']), 'dupEvent', len(v['duplicatedEventFlags']), 'repeats', len(v['sameEventRepeats']), 'removed', v['removedClaims'], 'pct', [x['pct'] for x in v['responses']], 'PASS' if v['gatePass'] else 'FAIL')
print('pass', sum(v['gatePass'] for v in out.values()), '/', len(out), '| total removedClaims', sum(v['removedClaims'] for v in out.values()))
