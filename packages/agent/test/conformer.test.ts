import path from "node:path";
import type { QuestionAnswer, RunEvent, WordSnapshot } from "@counsel/shared";
import { afterEach, describe, expect, it, vi } from "vitest";
import { loadAgentCatalog, type AgentDefinition } from "../src/catalog/agentCatalog";
import { packageDir } from "../src/config";
import type { Library, LibraryDocument } from "../src/library/library";
import {
  answerOf,
  doneStepLabels,
  harness,
  library,
  ofType,
  runMock,
  shapeOf,
  withPlantedTermSheet,
  type Harness,
} from "./helpers/runHarness";
import { paragraph, snapshotOf } from "./helpers/snapshots";

const catalog = loadAgentCatalog(path.join(packageDir, "agents"));

function shippedConformer(): AgentDefinition & { mock: NonNullable<AgentDefinition["mock"]> } {
  const agent = catalog.get("term-sheet-conformer");
  if (agent?.mock === undefined) throw new Error("the shipped term-sheet-conformer has no mock script");
  return { ...agent, mock: agent.mock };
}

function termSheet(): LibraryDocument {
  const document = library.get("northwind-term-sheet-v3");
  if (document === undefined) throw new Error("the library has no northwind-term-sheet-v3");
  return document;
}

async function conform(
  opts: {
    prompt?: string;
    sources?: LibraryDocument[];
    snapshot?: WordSnapshot;
    agent?: AgentDefinition;
    matterId?: string;
    answers?: Record<string, QuestionAnswer>;
    library?: Library;
  } = {},
): Promise<Harness> {
  const h = harness({ prompt: "Conform this", agent: shippedConformer(), ...opts });
  await runMock(h);
  return h;
}

/** A run with Term Sheet v3 attached, so it asks nothing. */
const conformToV3 = (opts: Parameters<typeof conform>[0] = {}): Promise<Harness> =>
  conform({ sources: [termSheet()], ...opts });

const suggestionsOf = (h: Harness) => ofType(h.events, "suggestion").map((event) => event.suggestion);

const suggestionTitles = (events: RunEvent[]): string[] =>
  ofType(events, "suggestion").map((event) => event.suggestion.title);

const NEEDS_TERM_SHEET = "I need a term sheet to run this agent. Attach one from the Library and run again.";

const NOTHING_FOUND = { type: "run.completed", stats: { toolCalls: 0, citations: 0, edits: 0, findings: 0 } };

afterEach(() => {
  vi.useRealTimers();
});

describe("the mock Term Sheet Conformer", () => {
  it("warns of instructions planted in the term sheet chosen through its question", async () => {
    const { library: planted, planted: sheet } = withPlantedTermSheet();
    const h = await conform({ library: planted, answers: { "source-1": { optionId: sheet.id } } });

    expect(ofType(h.events, "warning")).toEqual([{ type: "warning", code: "injection_suspected", detail: "1" }]);
    const shape = shapeOf(h.events);
    expect(shape.indexOf("warning")).toBe(shape.indexOf("step:source-1:done") + 1);
    expect(h.events.at(-1)?.type).toBe("run.completed");

    const clean = await conform({ library: planted, answers: { "source-1": { optionId: "northwind-term-sheet-v3" } } });
    expect(ofType(clean.events, "warning")).toEqual([]);
  });

  it("asks which term sheet to use when none is attached", async () => {
    const h = await conform({ answers: { "source-1": { optionId: "northwind-term-sheet-v3" } } });
    const { events } = h;
    expect(ofType(events, "question")).toEqual([
      {
        type: "question",
        questionId: "source-1",
        index: 1,
        total: 1,
        prompt: "Which term sheet should I use?",
        options: [
          { id: "northwind-term-sheet-v3", label: "Term Sheet v3" },
          { id: "northwind-term-sheet-v2", label: "Term Sheet v2" },
        ],
        allowFreeText: false,
      },
    ]);
    expect(doneStepLabels(events)).toEqual([
      "Asking 1 clarifying question",
      "Using Term Sheet v3.pdf",
      "Read the whole document · 12 paragraphs",
      "Compared with Term Sheet v3.pdf",
    ]);
    const suggestions = suggestionsOf(h);
    expect(suggestions.map((s) => [s.title, s.kind, s.pid])).toEqual([
      ["Payment terms to Net 45", "edit", "nw-payment"],
      ["Renewal isn't in the term sheet", "flag", "nw-renewal"],
      ["Cap liability at 12 months' fees", "edit", "nw-liability"],
    ]);
    expect(suggestions.map((s) => s.id)).toEqual(["run-1-s1", "run-1-s2", "run-1-s3"]);
    expect(suggestions[0]).toMatchObject({
      quote: "thirty (30)",
      risk: "low",
      riskTags: [],
      ops: [
        { start: 39, end: 45, insert: "forty-five" },
        { start: 47, end: 49, insert: "45" },
      ],
      sourceQuote: {
        docId: "northwind-term-sheet-v3",
        title: "Term Sheet v3",
        quote: "Payment terms: Net 45 from receipt of invoice.",
      },
    });
    expect(suggestions[1]).toMatchObject({
      quote: "renews automatically for successive one-year periods",
      risk: "low",
      riskTags: [],
      ops: [],
    });
    expect(suggestions[1]).not.toHaveProperty("sourceQuote");
    expect(suggestions[2]?.ops).toEqual([
      { start: 128, end: 131, insert: "twelve" },
      { start: 133, end: 134, insert: "12" },
    ]);
    expect(suggestions[2]).toMatchObject({ risk: "low", riskTags: [] });
    expect(answerOf(events)).toBe(
      "I compared this draft with Term Sheet v3.pdf. " +
        "Each point is drafted below; nothing in the document has changed yet.",
    );

    const deltas = ofType(events, "answer.delta");
    expect(shapeOf(events)).toEqual([
      "step:ask-1:started",
      "question",
      "step:ask-1:done",
      "step:source-1:started",
      "step:source-1:done",
      "step:step-1:started",
      "step:step-1:done",
      "step:step-2:started",
      "step:step-2:done",
      ...deltas.map(() => "answer.delta"),
      "suggestion",
      "suggestion",
      "suggestion",
      "run.completed",
    ]);
    expect(ofType(events, "agent.step").find((step) => step.stepId === "source-1")?.kind).toBe("tool");
    expect(events.at(-1)).toEqual({
      type: "run.completed",
      stats: { toolCalls: 0, citations: 0, edits: 3, findings: 0 },
    });
    expect(h.logs).toEqual([]);
  });

  it("an attached term sheet means no question", async () => {
    const h = await conformToV3();
    expect(ofType(h.events, "question")).toEqual([]);
    expect(doneStepLabels(h.events)).toEqual([
      "Read the whole document · 12 paragraphs",
      "Compared with Term Sheet v3.pdf",
    ]);
    expect(suggestionTitles(h.events)).toEqual([
      "Payment terms to Net 45",
      "Renewal isn't in the term sheet",
      "Cap liability at 12 months' fees",
    ]);
  });

  it("choosing Term Sheet v2 drops the rules it doesn't back", async () => {
    const h = await conform({ answers: { "source-1": { optionId: "northwind-term-sheet-v2" } } });
    expect(doneStepLabels(h.events)).toEqual([
      "Asking 1 clarifying question",
      "Using Term Sheet v2.pdf",
      "Read the whole document · 12 paragraphs",
      "Compared with Term Sheet v2.pdf",
    ]);
    // v2 has Net 60 and a six-month cap: neither edit's quote is in it.
    expect(suggestionsOf(h).map((s) => [s.id, s.title])).toEqual([["run-1-s1", "Renewal isn't in the term sheet"]]);
    expect(h.logs.map((entry) => entry.details)).toEqual([
      { runId: "run-1", ruleId: "payment-terms", reason: "source_quote_not_found" },
      { runId: "run-1", ruleId: "liability-cap", reason: "source_quote_not_found" },
    ]);
  });

  it("skipping the question says a term sheet is needed and suggests nothing", async () => {
    const h = await conform({ answers: { "source-1": { skipped: true } } });
    expect(doneStepLabels(h.events)).toEqual(["Asking 1 clarifying question"]);
    expect(answerOf(h.events)).toBe(NEEDS_TERM_SHEET);
    expect(ofType(h.events, "suggestion")).toEqual([]);
    expect(h.events.at(-1)).toEqual(NOTHING_FOUND);
  });

  it("with no term sheet in the Library, it says one is needed without asking", async () => {
    const h = harness({ prompt: "Conform this", agent: shippedConformer() });
    h.ctx.library = { ...library, ofType: () => [] };
    await runMock(h);
    expect(shapeOf(h.events)).toEqual([...ofType(h.events, "answer.delta").map(() => "answer.delta"), "run.completed"]);
    expect(answerOf(h.events)).toBe(NEEDS_TERM_SHEET);
    expect(h.events.at(-1)).toEqual(NOTHING_FOUND);
  });

  it("looks for term sheets in the request's matter and firm-wide", async () => {
    const ofTypeSpy = vi.fn((): LibraryDocument[] => []);
    const h = harness({ prompt: "Conform this", agent: shippedConformer(), matterId: "harbor-lane" });
    h.ctx.library = { ...library, ofType: ofTypeSpy };
    await runMock(h);
    expect(ofTypeSpy).toHaveBeenCalledWith("termSheet", "harbor-lane");

    // Neither Harbor Lane nor the firm has a term sheet, so there is nothing to offer.
    const real = await conform({ matterId: "harbor-lane" });
    expect(ofType(real.events, "question")).toEqual([]);
    expect(answerOf(real.events)).toBe(NEEDS_TERM_SHEET);
  });

  it("offers at most six documents", async () => {
    const many = Array.from({ length: 8 }, (_, i) => ({ ...termSheet(), id: `ts-${i + 1}`, title: `TS ${i + 1}` }));
    const h = harness({
      prompt: "Conform this",
      agent: shippedConformer(),
      answers: { "source-1": { skipped: true } },
    });
    h.ctx.library = { ...library, ofType: () => many };
    await runMock(h);
    expect(ofType(h.events, "question")[0]?.options.map((option) => option.id)).toEqual(
      many.slice(0, 6).map((document) => document.id),
    );
  });

  it("an attached deal email still gets the question; each rule cites the first source with its quote", async () => {
    const email: LibraryDocument = {
      id: "deal-email",
      title: "Deal email",
      fileName: "Deal email.eml",
      matter: "northwind",
      type: "other",
      text: "Agreed: Payment terms: Net 45 from receipt of invoice.",
    };
    const h = await conform({ sources: [email], answers: { "source-1": { optionId: "northwind-term-sheet-v2" } } });
    expect(doneStepLabels(h.events)).toEqual([
      "Asking 1 clarifying question",
      "Using Term Sheet v2.pdf",
      "Read the whole document · 12 paragraphs",
      "Compared with Deal email.eml",
    ]);
    // Neither the email nor v2 has the twelve-month cap, so its edit is dropped.
    expect(suggestionsOf(h).map((s) => [s.id, s.title, s.sourceQuote?.docId])).toEqual([
      ["run-1-s1", "Payment terms to Net 45", "deal-email"],
      ["run-1-s2", "Renewal isn't in the term sheet", undefined],
    ]);
    expect(answerOf(h.events)).toMatch(/^I compared this draft with Deal email\.eml\. /);
  });

  it("stopping while the question is open ends the run with the stop's reason and nothing more", async () => {
    const h = harness({
      prompt: "Conform this",
      agent: shippedConformer(),
      onEvent: (event, abort) => {
        if (event.type === "question") setTimeout(abort, 0);
      },
    });
    const error = await runMock(h).catch((reason: unknown) => reason);
    expect(h.ctx.signal.aborted).toBe(true);
    expect(error).toBe(h.ctx.signal.reason);
    expect(shapeOf(h.events)).toEqual(["step:ask-1:started", "question"]);
  });

  it("a document without matches gets the no-findings answer and no suggestions", async () => {
    const snapshot = snapshotOf([
      paragraph("f1", 0, "Lorem ipsum dolor sit amet."),
      paragraph("f2", 1, "Customer shall pay each invoice within sixty (60) days of receipt."),
    ]);
    const h = await conformToV3({ snapshot });
    expect(doneStepLabels(h.events)).toEqual([
      "Read the whole document · 2 paragraphs",
      "Compared with Term Sheet v3.pdf",
    ]);
    expect(answerOf(h.events)).toBe("I didn't find anything to change against Term Sheet v3.pdf.");
    expect(ofType(h.events, "suggestion")).toEqual([]);
    expect(h.events.at(-1)).toEqual(NOTHING_FOUND);
  });

  it("a rule whose sourceQuote isn't in the source is dropped, and only its id is logged", async () => {
    const shipped = shippedConformer();
    const badQuote = "Payment terms: Net 30 from receipt of invoice.";
    const rules = shipped.mock.rules.map((rule) =>
      rule.id === "payment-terms" ? { ...rule, sourceQuote: badQuote } : rule,
    );
    const h = await conformToV3({ agent: { ...shipped, mock: { ...shipped.mock, rules } } });

    expect(suggestionsOf(h).map((s) => [s.id, s.title])).toEqual([
      ["run-1-s1", "Renewal isn't in the term sheet"],
      ["run-1-s2", "Cap liability at 12 months' fees"],
    ]);
    expect(answerOf(h.events)).toMatch(/^I compared this draft with Term Sheet v3\.pdf\. /);
    expect(h.events.at(-1)).toMatchObject({ type: "run.completed", stats: { edits: 2 } });
    expect(h.logs).toEqual([
      {
        details: { runId: "run-1", ruleId: "payment-terms", reason: "source_quote_not_found" },
        message: expect.any(String) as string,
      },
    ]);
    expect(JSON.stringify(h.logs)).not.toMatch(/Net 30|thirty|Payment/);
  });

  it("edits the occurrence the rule matched", async () => {
    const text = "Notices are due thirty (30) days ahead, and Customer shall pay within thirty (30) days.";
    const h = await conformToV3({ snapshot: snapshotOf([paragraph("p1", 0, text)]) });
    const at = text.lastIndexOf("thirty");
    expect(suggestionsOf(h)[0]?.ops).toEqual([
      { start: at, end: at + 6, insert: "forty-five" },
      { start: at + 8, end: at + 10, insert: "45" },
    ]);
  });

  it("the error scenario fails with provider_error after the script's first step", async () => {
    const h = harness({ agent: shippedConformer(), sources: [termSheet()], scenario: "error", runId: "run-err" });
    await runMock(h);
    const label = "Read the whole document · 12 paragraphs";
    const step = { type: "agent.step", stepId: "step-1", kind: "thinking", label };
    expect(h.events).toEqual([
      { ...step, status: "started" },
      { ...step, status: "done" },
      {
        type: "run.failed",
        error: { code: "provider_error", message: expect.any(String) as string, correlationId: "run-err" },
      },
    ]);
  });

  it("slow waits 5 s before the first step; suggestions arrive suggestionDelayMs apart", async () => {
    vi.useFakeTimers();
    const h = harness({ agent: shippedConformer(), sources: [termSheet()], scenario: "slow" });
    const done = runMock(h, { deltaDelayMs: 0, stepDelayMs: 0, suggestionDelayMs: 150 });
    const suggestionCount = (): number => ofType(h.events, "suggestion").length;

    await vi.advanceTimersByTimeAsync(4_999);
    expect(h.events).toEqual([]);
    await vi.advanceTimersByTimeAsync(1);
    expect(suggestionCount()).toBe(1);
    await vi.advanceTimersByTimeAsync(149);
    expect(suggestionCount()).toBe(1);
    await vi.advanceTimersByTimeAsync(1);
    expect(suggestionCount()).toBe(2);
    await vi.advanceTimersByTimeAsync(150);
    await done;
    expect(suggestionCount()).toBe(3);
    expect(h.events.at(-1)?.type).toBe("run.completed");
  });

  it("stops promptly when signal aborts", async () => {
    const h = harness({
      agent: shippedConformer(),
      sources: [termSheet()],
      onEvent: (event, abort) => {
        if (event.type === "suggestion") setTimeout(abort, 0);
      },
    });
    // A delay that isn't cut short by the abort would outlast the test timeout.
    await runMock(h, { deltaDelayMs: 0, stepDelayMs: 0, suggestionDelayMs: 60_000 });

    expect(ofType(h.events, "suggestion")).toHaveLength(1);
    expect(h.events.at(-1)?.type).toBe("suggestion");
  });
});
