Queued for the next PitchKit Lovable build message (do not send alone):
- "What panels generally look for" card under the /app framework dropdown when an option is selected.
- Content: scratchpad/pitchkit-assets/panel-cards.json (upload it with get_file_upload_url, copy to src/content/panel-cards.json verbatim; text exactly as written incl. footer line; do NOT render the "unverified" field, which is an internal note).
- Map ids: nsw-targeted-question->nsw, aps-selection-criterion->aps-criterion, aps-pitch->aps-pitch, vic-ksc->vic-ksc, qld-cover-letter->qld-letter, wa-statement->wa-statement, sa-criteria->sa-criteria, tas-short-form->tas-shortform, act-pitch->act-pitch, nt-one-page-summary->nt-summary.
- Compact card, phone-first, subtle fade-up (reduced-motion respected). One vitest per option asserting exact text + footer.
- Notion source: https://app.notion.com/p/429a7b7971918188a399f28c00eec40c

[DONE in 4352206: panel cards on /app]

Queued (Curtis, state highlights) for the next Lovable message:
1. JurisdictionMap tiles (src/components/site/LandingVisuals, index.tsx #states) become buttons with aria-pressed; click shows that jurisdiction's PanelGuidanceCard beside (desktop) / under (mobile) the map, smooth fade, NSW selected by default; APS shows tabs for criterion / pitch.
2. "Draft for {state}" link to /app?framework=<id>; /app reads ?framework to preset the dropdown (validate against FRAMEWORK_IDS).
3. On /app, card spans full fieldset width under the Framework/Level row.
4. Vitest: homepage tile click -> correct card; default NSW visible; ?framework preset. Do NOT publish.

[DONE in 49f83b7: homepage state cards + /app?framework preset]

QUEUED round A (send after run 4 is reported): 2-round coach feature + eval run 5
- If any response <70% of limit AND toStrengthen has gaps: optional round 2, max 3 targeted questions (one per biggest gap), easy to answer; skip button "Use my draft as is"; redraft with the same no-invention rule; max 2 question rounds; never pad.
- Runner: 2-round support; simulated user answers round 2 from scratchpad/pitchkit-eval/round2_answers.json (upload as eval/round2_answers.json; keyword match else "I don't know"); skip variant on PK-04, PK-12, PK-25; report length + completeness proxy before/after round 2. -> eval/results-run5.json.

QUEUED round B (HOLD until coordinator confirms Curtis's choices on Hermes card https://app.notion.com/p/429a7b797191810d9bbdd94520171913):
- Paid packs at launch; free tier = "Free preview" (no copy/export): (a) first response full, rest previewed and never sent to client until paid (server-side gating); (b) Stripe TEST mode only, 2 packs, secrets added by Curtis, never ask/log keys, never live; (c) email at checkout + optional "email me this preview"; (d) separate unticked newsletter opt-in with double opt-in. Reword every "free draft" line. Do NOT publish.

## Added 2 Dec (Curtis: "Add logos to all docs")
- Every PitchKit document a user receives carries The Grid logo (pitchkit-assets/logo-a.png): the downloadable draft (DOCX and PDF export header), the "Email me this preview" email, receipts, and The Panel Brief newsletter template. Brand colours per the PitchKit design v3 page. Logo top-left, small; no logo inside the answer text itself.
