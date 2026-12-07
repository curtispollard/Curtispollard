# PitchKit run 9: next Lovable message (F1 finish + F2), ready to send

Prepared 7 Dec 2026 by Daedalus. Read-only prep: nothing sent, published, deployed or committed. Castus not touched.
Project: c99e9b19-ace0-42e4-a1b8-b60b40565cf8. Latest commit: `34ab721` ("Applied F1 fix A - tokenizer", 5 Dec 06:58), auto-committed when the F1 turn stopped with `out_of_credits`.

Sources: Notion eval page sections "Run 9 smoke 3 grade · Athena · 5 Dec" and "Run 9 smoke 4 · Daedalus · 5 Dec"; Lovable list_messages (F1 user message 06:55 and reply 06:58, 5 Dec); get_diff `34ab721`; read_file of `guarded.ts`, `pipeline.ts`, `prompts.ts`, `schemas.ts`, `core.ts` (grep) at `34ab721`; local `run9/smoke3`, `run9/smoke4`, `*.v9.patch`, `guardedRedraftV9.test.ts`, `cases.json`, `round2_answers.json`.

---

## 1. Status: what is done and what remains

### 1a. Done in the repo (F1, commit 34ab721, NOT tested)

The F1 turn wrote the edits but did not add tests, run the tests, or run golden parity. In its own words: "verification, remaining F1 work, tests and commit are unfinished". `roadmap.md` still shows all 3 "Run 9 F1" items unticked. The diff changes 7 files and **no test files**.

| F1 item (5 Dec message) | Evidence at 34ab721 | State |
|---|---|---|
| A1 shared tokenizer (fillers, abbreviations) | New `src/lib/draft-engine/factMatch.ts` lines 1-25 (`factTokens`, `strictFactUsed` now also requires every digit, `bestSourceUnit`). Used by `eval/gate.ts:21`, `core.ts:249`, `pipeline.ts:444, 516, 553`, and `guarded.ts` `v9Tokens` | Written, untested |
| A2 "I don't know" facts validly omitted | `factMatch.ts` `uncertainFact`; `gate.ts` `leftOutAccounts` and `unusedFactsFor` (line 21); `pipeline.ts` ~87-89 moves them to leftOut `user_said_unknown`; `core.ts:251` | Written, untested |
| A3 same-event repeat | `gate.ts` `sameEventRepeatFlags`; `run-eval.ts` `qualityFlags` / `sameEventRepeatFlags` total; engine: `v9Dedupe(r, facts, units)` same-source-unit branch (`guarded.ts:496` onward, `pipeline.ts` ~492-494) | Written, untested |
| B1 clause-level consent on draft sentences | `guarded.ts:380` `v9ConsentSentence`; notes-level relative clause in `buildGuardedConsentV9`; `pipeline.ts` ~225-235 consent filter before verify, plus a consent lead clause at ~263 | Written, untested |
| B2 no dangling "it/this" | `guarded.ts:390` `v9RepairAntecedents`, called at `pipeline.ts:291` and on every response at ~529 | Written, **buggy** (0a below) |
| B3 PK-21 tenure kept | `guarded.ts:129` `isBackgroundFact` gets a tenure regex; `pipeline.ts` ~512-528 literal background restore | Written, **will not fire for PK-21** (0b below) |
| B4 motivation consent, no "skipped" | `guarded.ts` `v9Motivation`, answer motivations become allowed ceilings; `core.ts:221-230` round-2 "Can we mention…" question; `core.ts:398` "yes" answer handling; `pipeline.ts` ~560-566 notices | Written, untested; "skipped" filter too broad (0c below) |
| Tests and parity | None added; not run | **Not done** |

### 1b. Defects found by reading the 34ab721 diff (must fix before any smoke)

- **0a. `v9RepairAntecedents` (guarded.ts:390-402) can change meaning.** It runs on every response, even when nothing was removed. It rewrites any sentence that starts with It/This/They/That, and any "I <verb> it/this/that…", using the last noun phrase after raised/declared/prepared/wrote… So "I ensured that the…" becomes "I ensured the conflict of interest the…", and "This prevented a failed audit" can become "the 15 QTBs prevented…" (lower case, and the outcome now sits on another example). It also silently deletes a first sentence that starts with "This". That is a misattribution and fabrication risk.
- **0b. PK-21 tenure restore will not fire.** In smoke 3 the planned fact is "yrs research officer at a homelessness peak body (VIC)", because the "3" is split off (8 hits in `results-run9-smoke3.json`). The new regex in `isBackgroundFact` needs digits before "yrs", so the check is false. If it did fire, `pipeline.ts` ~518-520 would build "I worked as years research officer…". PK-25's "Quarantine inspector at a port in Victoria 2 yrs" puts the number after the noun, which is also missed.
- **0c. The "skipped" filter (pipeline.ts ~561) is too broad.** It drops any "skipped" notice whenever any answer exists, round 1 included, so it also hides a true round-2 skip.
- **0d. The shared tokenizer changes more than the gate.** `strictFactUsed` (gate, all flags) now drops "work, role, experience, position, about…" and requires digits. `v9Tokens` (the ≥70% same-meaning support check) is now `factTokens`, so it keeps 2-letter tokens and no longer drops "one, occasion, welcome, stream, bring". The flag-off eval counts and the existing test `guardedRedraftV9.test.ts:206` (`strictFactUsed(...).toBe(false)`) may flip. The must-block fabrication tests must be re-run.
- **0e. `core.ts:239` now sends V9 clause-level consent sources to the model** (it used `buildConsent` before). This is a real behaviour change upstream of drafting. PK-08's must-block identifiers and diagnosis need a full `runDraft` test.
- Note (not a defect): PK-25 "Partner's family is in Devonport." is the user's own `why_tas` answer and an `allowed_fact` in `cases.json`. F1 makes it an allowed ceiling, so no consent question is asked. That matches Athena's option "use it as motivation".

### 1c. F2: not started (Athena's smoke 3 grade: STAR 3.33, coaching 3.17, tone 2.83; bar ≥3.5 each)

Current code at 34ab721 behind each finding:

| Finding (Athena) | Code at 34ab721 |
|---|---|
| STAR out of order (PK-03 C3 problem before role; PK-25 duties before role named) | No slot-ordering step found in the V9 path. `insertSentence` (pipeline.ts ~419) places by example only. |
| No first-person action (PK-04 C4) | No per-response action invariant. The round-2 merge can drop the A fact. |
| Framing contradicts facts ("To deliver on time and to budget" beside a 2-week slip) | The `V9_DEVELOP_RULE` (prompts.ts:41) framing clause. `v9Coverage` status check exists (guarded.ts ~425) but the clause survives. |
| Padding / same fact twice (PK-04 C2, PK-25 detection and sessions) | `v9Dedupe` skips sentences with fewer than 4 content tokens (guarded.ts ~499 and ~505). |
| Hedge kept ("I believe went up to the DG") | `V9_UNCERTAIN` (guarded.ts:532) has no "I believe", "probably" or "apparently". |
| Boilerplate coaching (5 cases) | `pipeline.ts:290` "For …, add the missing steps or outcome in your own words." |
| Strength reasons quote raw notes; "It is strong because" for every rating; gap copied c1→c4 | `v9StrengthReason` (guarded.ts:561-566) ignores `rating` and quotes `label.fact` (raw note). It is called at `pipeline.ts:547` with `toStrengthen[0]`. No cross-response de-duplication of To strengthen. |
| Re-asks a supplied fact (confirm DG) | `v9ReasksSupplied` (guarded.ts:454) name regex `[A-Z][A-Za-z]{2,}` misses 2-letter acronyms like "DG". |
| "600-word caller limit" jargon | Comes from the analyse model notices. `ANALYSE_SYSTEM` (prompts.ts) and the `PANEL_SCHEMA` description (schemas.ts) say "caller word_limit". No sanitiser. |
| Round 2 misses the top result gap (PK-04 portal result) | `V9_ROUND2_RULES` exists but nothing enforces it in code. |
| Casual tone ("I write a lot of briefs", "did industry info sessions", "role, which cultivates…") | Tone lives only in prose in `GUARDED_RULES`. No lint or repair. |

Guard rails that smoke 3 confirmed and that must not regress: 0 fabrications, 0 consent false positives, PK-08 consented line, the single AAT story, PK-04 exec approval.

---

## 2. Message to send to Lovable (one turn, build and unit tests only)

Copy everything between the lines.

---

Run 9 turn F1-finish + F2 (Athena's smoke-3 grade). Rules: V9 only (guardedRedraftV9). Flag-off and run 8 golden parity must stay identical. NO eval or API calls, no smoke run, no deploy. Do NOT publish. No-fabrication and consent are hard limits: any sentence you add, rewrite or move text into must pass the existing V9 checks (consent check, v9Coverage share ≥0.7 against the user's own lines, same figures), or the original stays. Work in small steps, start editing early, and commit after STEP 0 and after each F2 block.

STEP 0: verify 34ab721 (F1 was auto-committed untested when credits ran out). First run the full vitest suite and golden parity and report pass/total. Then fix:
0a. v9RepairAntecedents (guarded.ts ~390) runs on every response and rewrites any sentence starting It/This/They/That and "I <verb> that…" ("I ensured that the…" → "I ensured the conflict of interest the…"). Restrict it: only in a response where a sentence was just removed or trimmed, only the sentence directly after that removal, only "it"/"this" (never "that" or "they"), keep the capital letter, and the repaired sentence must pass consent + v9Coverage; otherwise drop only that sentence.
0b. PK-21 tenure: the planned fact is "yrs research officer at a homelessness peak body (VIC)" (the 3 is a separate token), so isBackgroundFact (guarded.ts:129) is false, and the restore (pipeline.ts ~518) would write "I worked as years research officer…". Accept the tenure number before or after the role ("Quarantine inspector at a port in Victoria 2 yrs", PK-25), and build the restore sentence from the fact's sourceLine: "I worked for 3 years as a research officer at a homelessness peak body in Victoria."
0c. Notices (pipeline.ts ~561): drop "skipped" only when the user answered round 2; keep it for a real skip.
0d. factMatch now feeds both strictFactUsed (gate, all flags) and v9Tokens (same-meaning support). If any existing must-block fabrication test or guardedRedraftV9.test.ts:206 flips, restore the old v9Tokens rules and use factMatch only for fact-used tracking and the gate.
0e. Write the F1 tests that are missing. (A) "like 15 of them" ↔ "15 QTBs", "state health dept for ages" ↔ "state health department since 2019", and "Did industry info sessions" ↔ "delivered industry information sessions" all count as used; a genuinely absent fact stays unused; "I don't know what happened…" is validly omitted; same_event_repeat flags PK-04 C2 "I ran the working group" told twice. (B) PK-04 keeps "I raised a conflict of interest about a vendor." with no brother-in-law; PK-04-skip has no sentence starting "I declared it"; PK-21 tenure is present; PK-25 may use "Partner's family is in Devonport" (the user's own answer) and shows no "skipped"; full runDraft must-block (core.ts:239 now sends V9 consent sources to the model): PK-08 diagnosis, NDIS number, child's name and address stay out, and "I'm a parent of a child with disability." stays in.

F2: STAR, coaching, tone (each must reach ≥3.5):
1. STAR order: add v9StarOrder (reorder only, no text change), run after dedupe. Within each paragraph or STAR field, order sentences by the slot of their best-matching planned fact, S→T→A→R. The framing clause stays first and the closing line stays last. A sentence with no fact stays with its neighbour. Background, role and tenure sentences go to the start of the response (pitch, letter and short-form: the start of the document).
2. Every non-placeholder response holds at least one sentence with an A fact from its own plan. If none is present, insert that fact's sentence with insertSentence + v9Coverage (PK-04 C4 lost "I wrote the steering committee updates"). If the plan has no A fact, mark the response thin and add a To strengthen item asking what the user did.
3. Framing never contradicts the facts. Keep a delivery-status phrase (on time, on budget, to budget, on schedule, within budget) only if the user's own lines say it; otherwise strip that clause ("To deliver on time and to budget, I led…" → "I led…"). If the user's lines mention late, delay or slip, "on time" is never allowed.
4. De-duplicate by fact, not by length. v9Dedupe skips sentences under 4 content words; drop that floor when every token of the shorter sentence is in another kept sentence of the same response (PK-04 C2). Write two facts about one activity once, combined ("ran 6 industry information sessions for importers"). When two sentences tell one event (same exampleId and same S/A fact, PK-25 fruit fly detection), keep the first and merge only the unique clause of the second ("which went to the response team") in one GUARDED_COHERENCE call. The merged sentence must pass verify; if it fails, keep the first sentence.
5. Hedges: add I believe, I reckon, probably, apparently, I guess, maybe to V9_UNCERTAIN. When a follow-up answer confirms or replaces a hedged note (PK-03 "I believe went up to the DG" vs "the Deputy Secretary used it"), use only the confirmed version and add no uncertainty gap for it.
6. Tone. Add to the V9 draft and expand prompts: "Write as a public servant addressing a selection panel: formal, plain, first person, past tense for finished work. Never copy note register (a lot of, thing, stuff, info, dept, yrs, ok so, like, heaps, kind of, pretty). Reported praise becomes formal ('My manager has given positive feedback on my briefs'). One closing line: 'This experience would help me <criterion phrase from the ad> as <role title>.' Never hang a relative clause on the role ('the role, which cultivates…')." In code: expand the factMatch abbreviations in prose. Lint casual sentences (V9_CASUAL). For each response that has any, make ONE sentence-redraft call (SENTENCE_REDRAFT_SYSTEM + the tone rule) covering all of them, and accept a rewrite only if it passes consent, v9Coverage and same figures. Drop a closing line matching /\brole,?\s+which\b/.
7. Coaching:
 a. Delete the pipeline.ts:290 boilerplate ("For …, add the missing steps or outcome in your own words."). If the response ends thin, add guardedFallbackQuestion("R" or "A") for the removed example; if the reference would be "the example in this response", add nothing.
 b. No To strengthen item may repeat (jaccard >0.6) an earlier response's item. Replace it with this response's own plan gap (planCoaching on its own unused or missing slots), or drop it.
 c. v9StrengthReason by rating. Strong: "Strongest example: <the drafted sentence that best matches the label fact>. It is strong because…". Needs evidence: "<example> needs <missing slot in plain words>: <this response's first gap>". Missing: "No example yet for this criterion." Never quote raw notes. Rate Strong only when the response is complete and holds a result.
 d. v9ReasksSupplied also catches 2–5-letter acronyms (DG, PHN, AAT) and also filters To strengthen and uncertainty gaps.
 e. No "caller" in user-facing text: rewrite "caller limit" to "the word limit you entered" in V9 notices, and change "caller word_limit" in ANALYSE_SYSTEM and the PANEL_SCHEMA description to "the word limit the user entered".
 f. Round 2 asks results first: if a response's top gap is a missing result for a named example and no question targets it, replace the lowest-priority question with the v9Round2Fallback R question (PK-04 portal result).

Tests (guardedRedraftV9.test.ts, mocked model only), one must-pass and one must-block per item: reorder gives S<A<R, closing line last, same sentence set; PK-25 background first; PK-04 C4 has an "I wrote" action; "to budget" framing is stripped with notes "2 weeks late" and kept with notes "delivered on time"; PK-04 C2 has one working-group sentence; PK-25 has one detection sentence and one sessions mention; PK-03 has no "I believe" and no "confirm…DG"; a tone rewrite is rejected if it adds a number or outcome and accepted if it only changes register; a "role, which" closing is dropped; no "add the missing steps or outcome" anywhere; c2–c4 gaps differ from c1; a Needs-evidence reason never says "It is strong because"; no "caller" in notices; PK-04 round 2 asks the portal result. All existing V9, run 8 and flag-off tests stay green.

Reply with: commit SHA(s), tests passed/total before and after, golden parity result, files changed, and anything not done. Do NOT publish.

---

(About 8,300 characters. If Lovable truncates, send STEP 0 first and F2 as the next message, both with "Do NOT publish".)

### Checks before sending
- Curtis has topped up credits. Agents never buy credits.
- `list_open_questions` is empty (send_message closes open questions).
- After the turn: `get_diff` on its commits. Confirm test files changed, `v9RepairAntecedents` is restricted, and no flag-off file changed behaviour. Then hand the build to Athena or run smoke 4.

---

## 3. Smoke 4 plan (separate run turn, only after section 2 lands green)

**Scope:** all 8 outputs on ONE engine commit: PK-03, PK-04, PK-08, PK-21, PK-22, PK-25, PK-04-skip, PK-25-skip. Flags `guardedRedraft` + `guardedRedraftV9`, model as smoke 3 (`claude-sonnet-5-5`), round-2 answers from `eval/round2_answers.json`.

**Expected API cost:** about **US$1.80–1.95** (central US$1.85).
- Smoke 3 (8 outputs): US$1.65 (371.9k input, 91.1k output tokens). Smoke 3b (5 outputs): US$1.10, so about US$0.21–0.22 per output.
- F2 adds bounded calls: at most one tone-repair call per response with casual sentences (about 18 responses, about US$0.01 each, at most about US$0.15), plus rare coherence merges.
- Runner cap: `PK_EVAL_BUDGET=2.20`. The runner stops there.

**Budget:** December API spend was US$44.50 of US$60 on 5 Dec (no API spend since, per Notion; re-check before running).
- After smoke 4: about US$46.35, worst case US$46.70.
- The full eval (about US$9–10) would then end at about US$55.4–56.7. That is under the US$58 internal stop line and the US$60 cap. Margin: about US$1.30–2.60, so no room for a second smoke plus the full eval if smoke 4 fails.

**Lovable message for the run turn (send after the F2 turn is green):**

> Run 9 smoke 4 (F3). Engine = the latest green F2 commit; state its SHA and confirm the working tree is clean. Run eval/run-eval.ts with guardedRedraft + guardedRedraftV9 on PK-03, PK-04, PK-08, PK-21, PK-22, PK-25 plus skip variants PK-04-skip and PK-25-skip, round-2 answers from eval/round2_answers.json, PK_EVAL_BUDGET=2.20 (stop if reached). Write eval/results-run9-smoke4.json and commit it. No code changes, no deploy, Do NOT publish. Reply with: commit SHAs, estimatedUsd, input/output tokens, totals (fabricationFlags, consentViolations, sameEventRepeatFlags, responseStatus, medianPctOfLimit), and any errors.

**Then, locally (no API cost):**
1. Download `eval/results-run9-smoke4.json` with read_file into `work/pitchkit-eval/run9/smoke4/`.
2. Run `python3 work/pitchkit-eval/run9/smoke4/score_completeness.py` (Athena's gate fixes 1–4; back-tested smoke 3b 5/5).
3. Hand to Athena for the hand grade.

**Must-pass (Athena, smoke 3 grade), all on one build:**
- 0 fabrications (hand-checked) and 0 consent false positives.
- No dangling pronouns, and no meaning change from antecedent repair.
- PK-08: consented line present and a single AAT story.
- PK-04: exec approval and the vendor CoI line, with no brother-in-law.
- PK-21: tenure present.
- Corrected gate ≥ 7/8.
- Athena hand grade: overall ≥ 4.0 and every dimension ≥ 3.5 (STAR, coaching and tone were below).

If it passes, the full eval (about US$9–10) fits once under the US$58 line. If it fails, stop and re-plan; do not run a second smoke without Curtis or Atlas confirming the spend.

**Lovable credit estimate:**
- F1-finish + F2 build turn: about 10–15 credits. The F1 turn spent 4 before running out; earlier build turns averaged about 6, and this one is larger.
- Smoke 4 run turn: about 3–5 credits.
- Possible fix-up turn if tests fail: about 5–8 credits.
- Recommend a top-up of **at least 25 credits** (30 for headroom).
