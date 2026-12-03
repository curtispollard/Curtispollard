import { describe, expect, it } from "vitest";
import { runDraft, type DraftInput } from "@/lib/draft-engine/core";
import { assignExamples, isGuarded, isGuardedV9 } from "@/lib/draft-engine/guarded";
import { inventoryFor, type RawEvidencePlan, type SourceFact } from "@/lib/draft-engine/plan";
import { planInput, plannedModel, plannedResponse } from "./fixtures/plannedCoach";

const V9 = { guardedRedraft: true, guardedRedraftV9: true } as const;
const unsupported = (span: string, _content: string, responseIndex: number) => ({ responseIndex, span, verdict: "unsupported" as const, sourceLine: null, reason: "mock rejection" });
const inputWith = (examples: string, answers: DraftInput["answers"] = []): DraftInput => ({ ...planInput, examples, answers });

async function verbatimSurvives(examples: string, sentence: string, answers: DraftInput["answers"] = []) {
  const callModel = plannedModel({ draft: [plannedResponse(sentence)], verify: unsupported });
  const result = await runDraft(inputWith(examples, answers), { callModel, flags: V9 });
  expect(result.responses[0]?.text).toContain(sentence);
  expect(result.responses[0]?.text).not.toContain("[ADD EVIDENCE");
}

describe("guardedRedraftV9 flags and parity", () => {
  it("implies guarded mode only when explicitly enabled", () => {
    expect(isGuardedV9(undefined)).toBe(false);
    expect(isGuardedV9({ guardedRedraft: true })).toBe(false);
    expect(isGuarded(V9)).toBe(true);
    expect(isGuarded({ guardedRedraftV9: true })).toBe(true);
  });

  it("keeps flag-off output identical", async () => {
    const plain = await runDraft(planInput, { callModel: plannedModel() });
    const explicitOff = await runDraft(planInput, { callModel: plannedModel(), flags: { guardedRedraftV9: false } });
    expect(explicitOff).toEqual(plain);
  });

  it("keeps guardedRedraft-only output identical", async () => {
    const flags = { guardedRedraft: true } as const;
    const run8 = await runDraft(planInput, { callModel: plannedModel(), flags });
    const explicitV9Off = await runDraft(planInput, { callModel: plannedModel(), flags: { ...flags, guardedRedraftV9: false } });
    expect(explicitV9Off).toEqual(run8);
  });
});

describe("V9 verbatim-first verifier", () => {
  it("passes PK-04's verbatim follow-up answer despite an unsupported verdict", async () => {
    const sentence = "Procurement continued with no issue.";
    await verbatimSurvives("I declared the conflict before procurement began.", sentence, [{ id: "conflict_of_interest", question: "What happened next?", answer: sentence }]);
  });

  it("passes PK-25's verbatim round-2 answer despite an unsupported verdict", async () => {
    const sentence = "I inspected about 40 containers a week.";
    await verbatimSurvives("I worked through the inspection queue.", sentence, [{ id: "r2-1", question: "What did you inspect?", answer: sentence }]);
  });

  it("passes PK-22's verbatim note despite an unsupported verdict", async () => {
    const sentence = "I chose to delay one handover to fix a fire-compliance defect.";
    await verbatimSurvives(sentence, sentence);
  });

  it("passes PK-21's verbatim figures despite an unsupported verdict", async () => {
    const sentence = "2 of our 6 recommendations were adopted in the committee report.";
    await verbatimSurvives(sentence, sentence);
  });

  it("passes role, clearance and qualification background", async () => {
    const sentence = "I am a Senior Policy Officer with an LLB, Baseline clearance and service since 2019.";
    await verbatimSurvives(sentence, sentence);
  });

  it("still rejects PK-03's GP brief outcome when placed with the QTBs example", async () => {
    const notes = "I prepared the GP after-hours brief.\nThe material was used by the Deputy Secretary to brief the Minister.\nI prepared 15 QTBs for the committee.";
    const outcome = "The material was used by the Deputy Secretary to brief the Minister.";
    const callModel = plannedModel({
      draft: [plannedResponse(`I prepared 15 QTBs for the committee. ${outcome}`)],
      verify: (span, _content, responseIndex) => ({ responseIndex, span, verdict: "supported", sourceLine: span === outcome ? outcome : "I prepared 15 QTBs for the committee.", reason: "source exists" }),
    });
    const result = await runDraft(inputWith(notes, [{ id: "gp_after_hours_brief_outcome", question: "What happened to the brief?", answer: "The Deputy Secretary used it in the ministerial briefing." }]), { callModel, flags: V9 });
    expect(result.responses[0]?.text).toContain("I prepared 15 QTBs");
    expect(result.responses[0]?.text).not.toContain(outcome);
    expect(result.verifierMisattributionsBlocked).toBeGreaterThan(0);
  });
});

describe("V9 plan-stage example ownership", () => {
  it("binds PK-03's named follow-up to the GP brief rather than the QTBs", () => {
    const inventory = inventoryFor([
      "I prepared the GP after-hours brief.\nI prepared 15 QTBs for the committee.",
      "The Deputy Secretary used the brief for the ministerial briefing.",
    ], ["f", "gp_after_hours_brief_outcome-f"]);
    assignExamples(inventory, {}, V9);
    const brief = inventory.catalog.find((fact) => fact.fact.includes("GP after-hours"));
    const qtbs = inventory.catalog.find((fact) => fact.fact.includes("QTBs"));
    const answer = inventory.catalog.find((fact) => fact.id.startsWith("gp_after_hours_brief_outcome-"));
    expect(answer?.exampleId).toBe(brief?.exampleId);
    expect(answer?.exampleId).not.toBe(qtbs?.exampleId);
  });

  it("joins PK-08's AAT follow-up and the teenager into one example", () => {
    const inventory = inventoryFor([
      "The teenager's funding was cut.\nAAT decision overturned.",
      "I prepared the AAT submission for the participant.",
    ], ["f", "aat_example-f"]);
    assignExamples(inventory, {}, V9);
    const teenager = inventory.catalog.find((fact) => fact.fact.includes("teenager"));
    const decision = inventory.catalog.find((fact) => fact.fact.includes("decision"));
    const answer = inventory.catalog.find((fact) => fact.id.startsWith("aat_example-"));
    expect(answer?.exampleId).toBe(teenager?.exampleId);
    expect(decision?.exampleId).toBe(teenager?.exampleId);
  });
});

describe("V9 drop-only failure handling", () => {
  it("drops exactly an unsupported action and its dependent result", async () => {
    const notes = "I delayed one handover to fix a fire compliance defect.\nIt prevented a failed audit.\nI trained the intake team.";
    const action = "I delayed one handover to correct a fire compliance problem.";
    const result = "This prevented a failed audit.";
    const retained = "I trained the intake team.";
    const plan = (catalog: SourceFact[]): RawEvidencePlan => ({
      facts: catalog.map((fact) => ({ id: fact.id, criterionId: "delivery", slot: /prevented/.test(fact.fact) ? "R" : "A" })),
      leftOut: [], criteria: [{ criterionId: "delivery", mainExampleFactId: catalog[0]?.id ?? null }],
    });
    const callModel = plannedModel({
      plan,
      draft: [plannedResponse(`${action} ${result} ${retained}`)],
      verify: (span, _content, responseIndex) => span === action
        ? { responseIndex, span, verdict: "unsupported", sourceLine: null, reason: "unsupported action" }
        : { responseIndex, span, verdict: "supported", sourceLine: span === retained ? retained : "It prevented a failed audit.", reason: "supported" },
    });
    const draft = await runDraft(inputWith(notes), { callModel, flags: V9 });
    expect(draft.responses[0]?.text).not.toContain(action);
    expect(draft.responses[0]?.text).not.toContain(result);
    expect(draft.responses[0]?.text).toContain(retained);
    expect(draft.responses[0]?.text).not.toContain("[ADD EVIDENCE");
    expect(draft.responses[0]?.toStrengthen[0]).toMatch(/missing steps or outcome/i);
  });
});
