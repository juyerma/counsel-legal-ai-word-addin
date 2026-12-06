import path from "node:path";
import type { WordSnapshot } from "@counsel/shared";
import { afterEach, describe, expect, it, vi } from "vitest";
import { loadAgentCatalog, type AgentDefinition } from "../src/catalog/agentCatalog";
import { packageDir } from "../src/config";
import type { LibraryDocument } from "../src/library/library";
import {
  answerOf,
  doneStepLabels,
  harness,
  library,
  ofType,
  runMock,
  shapeOf,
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
  opts: { prompt?: string; sources?: LibraryDocument[]; snapshot?: WordSnapshot; agent?: AgentDefinition } = {},
): Promise<Harness> {
  const h = harness({ prompt: "Conform this", agent: shippedConformer(), ...opts });
  await runMock(h);
  return h;
}

const suggestionsOf = (h: Harness) => ofType(h.events, "suggestion").map((event) => event.suggestion);

const USING = "Using Term Sheet v3.pdf from Northwind · Supply MSA";

afterEach(() => {
  vi.useRealTimers();
});

describe("the mock Term Sheet Conformer", () => {
  it("conforms the MSA to the default term sheet", async () => {
    const h = await conform();
    const { events } = h;
    expect(doneStepLabels(events)).toEqual([
      USING,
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
      "I found 3 points to review against Term Sheet v3.pdf. " +
        "Each is drafted below; nothing in the document has changed yet.",
    );

    const deltas = ofType(events, "answer.delta");
    expect(shapeOf(events)).toEqual([
      "step:source:started",
      "step:source:done",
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
    expect(events.at(-1)).toEqual({
      type: "run.completed",
      stats: { toolCalls: 0, citations: 0, edits: 3, findings: 0 },
    });
    expect(h.logs).toEqual([]);
  });

  it("an attached source replaces the default (no 'Using' step)", async () => {
    const attached = await conform({ sources: [termSheet()] });
    expect(doneStepLabels(attached.events)).toEqual([
      "Read the whole document · 12 paragraphs",
      "Compared with Term Sheet v3.pdf",
    ]);
    expect(suggestionsOf(attached)).toHaveLength(3);

    const email: LibraryDocument = {
      id: "deal-email",
      title: "Deal email",
      fileName: "Deal email.eml",
      matter: "northwind",
      type: "other",
      text: "Agreed: Payment terms: Net 45 from receipt of invoice.",
    };
    const h = await conform({ sources: [email] });
    expect(doneStepLabels(h.events)).toEqual([
      "Read the whole document · 12 paragraphs",
      "Compared with Deal email.eml",
    ]);
    // The liability cap isn't in the email, so its edit is dropped.
    expect(suggestionsOf(h).map((s) => [s.id, s.title, s.sourceQuote?.docId])).toEqual([
      ["run-1-s1", "Payment terms to Net 45", "deal-email"],
      ["run-1-s2", "Renewal isn't in the term sheet", undefined],
    ]);
    expect(answerOf(h.events)).toMatch(/^I found 2 points to review against Deal email\.eml\. /);
  });

  it("a document without matches gets the no-findings answer and no suggestions", async () => {
    const snapshot = snapshotOf([
      paragraph("f1", 0, "Lorem ipsum dolor sit amet."),
      paragraph("f2", 1, "Customer shall pay each invoice within sixty (60) days of receipt."),
    ]);
    const h = await conform({ snapshot });
    expect(doneStepLabels(h.events)).toEqual([
      USING,
      "Read the whole document · 2 paragraphs",
      "Compared with Term Sheet v3.pdf",
    ]);
    expect(answerOf(h.events)).toBe("I didn't find anything to change against Term Sheet v3.pdf.");
    expect(ofType(h.events, "suggestion")).toEqual([]);
    expect(h.events.at(-1)).toEqual({
      type: "run.completed",
      stats: { toolCalls: 0, citations: 0, edits: 0, findings: 0 },
    });
  });

  it("a rule whose sourceQuote isn't in the source is dropped, and only its id is logged", async () => {
    const shipped = shippedConformer();
    const badQuote = "Payment terms: Net 30 from receipt of invoice.";
    const rules = shipped.mock.rules.map((rule) =>
      rule.id === "payment-terms" ? { ...rule, sourceQuote: badQuote } : rule,
    );
    const h = await conform({ agent: { ...shipped, mock: { ...shipped.mock, rules } } });

    expect(suggestionsOf(h).map((s) => [s.id, s.title])).toEqual([
      ["run-1-s1", "Renewal isn't in the term sheet"],
      ["run-1-s2", "Cap liability at 12 months' fees"],
    ]);
    expect(answerOf(h.events)).toMatch(/^I found 2 points /);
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
    const h = await conform({ snapshot: snapshotOf([paragraph("p1", 0, text)]) });
    const at = text.lastIndexOf("thirty");
    expect(suggestionsOf(h)[0]?.ops).toEqual([
      { start: at, end: at + 6, insert: "forty-five" },
      { start: at + 8, end: at + 10, insert: "45" },
    ]);
  });

  it("fails when the agent needs a source and the Library has none to fall back on", async () => {
    const h = harness({ agent: shippedConformer(), runId: "run-none" });
    h.ctx.library = { ...library, firstOfType: () => undefined };
    await runMock(h);
    expect(h.events).toEqual([
      {
        type: "run.failed",
        error: { code: "server_error", message: expect.any(String) as string, correlationId: "run-none" },
      },
    ]);
  });

  it("the error scenario fails with provider_error after the first step", async () => {
    const h = harness({ agent: shippedConformer(), scenario: "error", runId: "run-err" });
    await runMock(h);
    const step = { type: "agent.step", stepId: "source", kind: "tool", label: USING };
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
    const h = harness({ agent: shippedConformer(), scenario: "slow" });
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
