import {
  GetOutlineArgs,
  hashText,
  ReadParagraphsArgs,
  ReadParagraphsResult,
  RunEvent,
  type CreateRunRequest,
  type OutlineResult,
  type PaneToolName,
  type ParagraphRead,
} from "@counsel/shared";
import { afterEach, describe, expect, it, vi } from "vitest";
import { validateCitation } from "../src/runner/citations";
import { createMockRunner } from "../src/runner/mock/mockRunner";
import type { RunContext, ServedTexts, ToolOutcome } from "../src/runner/types";

const baseRequest: CreateRunRequest = {
  mode: "ask",
  instruction: "What are the payment terms?",
  scope: { kind: "document" },
  prefs: { applyMode: "reviewFirst" },
  host: { app: "word", platform: "Mac", build: "16.0", capabilities: { minimumMet: true } },
};

interface FakeDocument {
  outline: OutlineResult;
  paragraphs: ParagraphRead[];
}

function paragraph(pid: string, ordinal: number, text: string): ParagraphRead {
  return { pid, ordinal, text, textHash: hashText(text), kind: "body" };
}

/** One outline item per clause, with pids p1, p2, … */
function documentWith(clauses: { label: string; text: string }[]): FakeDocument {
  return {
    outline: {
      paragraphCount: clauses.length,
      items: clauses.map((clause, i) => ({
        pid: `p${i + 1}`,
        ordinal: i,
        label: clause.label,
        firstLine: clause.text.slice(0, 120),
        level: 0,
      })),
      truncated: false,
    },
    paragraphs: clauses.map((clause, i) => paragraph(`p${i + 1}`, i, clause.text)),
  };
}

const sixClauses = documentWith([
  { label: "1.", text: "The Supplier shall deliver the Goods on the Delivery Date. Delivery is DDP." },
  { label: "2.", text: "The Customer shall pay each invoice within 30 days! Interest accrues on late payments." },
  { label: "3.", text: "Each party shall keep the other's information secret. This survives termination." },
  { label: "4.", text: "Is either party liable for indirect loss? No, neither party is." },
  { label: "5.", text: "The Supplier indemnifies the Customer against third-party claims. Notice is required." },
  { label: "6.", text: "This Agreement is governed by English law" },
]);

type Pane = (name: PaneToolName, args: unknown) => ToolOutcome;

const INVALID_ARGS: ToolOutcome = { ok: false, code: "invalid_args", message: "Invalid arguments." };

/** Answers tool calls the way the task pane's executor does, including argument validation. */
function fakePane(doc: FakeDocument): Pane {
  return (name, args) => {
    switch (name) {
      case "get_outline":
        return GetOutlineArgs.safeParse(args).success ? { ok: true, result: doc.outline } : INVALID_ARGS;
      case "read_paragraphs": {
        const parsed = ReadParagraphsArgs.safeParse(args);
        if (!parsed.success) return INVALID_ARGS;
        const read = parsed.data;
        const paragraphs =
          "pids" in read
            ? read.pids.map((pid) => doc.paragraphs.find((p) => p.pid === pid) ?? { pid, missing: true as const })
            : doc.paragraphs.filter((p) => p.ordinal >= read.fromOrdinal && p.ordinal < read.fromOrdinal + read.count);
        return { ok: true, result: { paragraphs } };
      }
      default:
        return { ok: false, code: "unsupported", message: "Unsupported." };
    }
  };
}

interface Harness {
  ctx: RunContext;
  events: RunEvent[];
  calls: { name: PaneToolName; args: unknown }[];
  abort(): void;
}

function harness(opts: {
  pane: Pane;
  instruction?: string;
  scenario?: string;
  runId?: string;
  onEvent?: (event: RunEvent, abort: () => void) => void;
}): Harness {
  const runId = opts.runId ?? "run-1";
  const events: RunEvent[] = [];
  const calls: Harness["calls"] = [];
  const controller = new AbortController();
  const abort = (): void => controller.abort();
  const texts = new Map<string, { text: string; hash: string }>();
  const served: ServedTexts = {
    record: (p) => void texts.set(p.pid, { text: p.text, hash: p.textHash }),
    get: (pid) => texts.get(pid),
  };
  const emit = (event: RunEvent): void => {
    events.push(RunEvent.parse(event));
    opts.onEvent?.(event, abort);
  };
  const ctx: RunContext = {
    runId,
    request: { ...baseRequest, instruction: opts.instruction ?? baseRequest.instruction },
    scenario: opts.scenario,
    emit,
    fail: (code, message) => emit({ type: "run.failed", error: { code, message, correlationId: runId } }),
    callTool: (name, args) => {
      calls.push({ name, args });
      const outcome = opts.pane(name, args);
      // Like the tool bridge: served texts are recorded before the call resolves.
      if (outcome.ok && name === "read_paragraphs") {
        for (const p of ReadParagraphsResult.parse(outcome.result).paragraphs) if (!("missing" in p)) served.record(p);
      }
      return Promise.resolve(outcome);
    },
    served,
    signal: controller.signal,
  };
  return { ctx, events, calls, abort };
}

const runMock = (h: Harness, deltaDelayMs = 0): Promise<void> => createMockRunner({ deltaDelayMs }).run(h.ctx);

function ofType<T extends RunEvent["type"]>(events: RunEvent[], type: T): Extract<RunEvent, { type: T }>[] {
  return events.filter((event): event is Extract<RunEvent, { type: T }> => event.type === type);
}

const answerOf = (events: RunEvent[]): string =>
  ofType(events, "answer.delta")
    .map((delta) => delta.text)
    .join("");

/** `step:<id>:<status>` for steps, the event type otherwise. */
const shapeOf = (events: RunEvent[]): string[] =>
  events.map((event) => (event.type === "agent.step" ? `step:${event.stepId}:${event.status}` : event.type));

function readPids(h: Harness): string[] {
  const args = ReadParagraphsArgs.parse(h.calls[1]?.args);
  if (!("pids" in args)) throw new Error("expected a read by pids");
  return args.pids;
}

afterEach(() => {
  vi.useRealTimers();
});

describe("validateCitation", () => {
  it("accepts a non-empty substring of the served text for that pid only", () => {
    const h = harness({ pane: fakePane(sixClauses) });
    const [first] = sixClauses.paragraphs;
    if (first === undefined) throw new Error("fixture");
    h.ctx.served.record(first);

    expect(validateCitation(h.ctx.served, "p1", "deliver the Goods")).toBe(true);
    expect(validateCitation(h.ctx.served, "p1", first.text)).toBe(true);
    expect(validateCitation(h.ctx.served, "p1", "deliver the goods")).toBe(false);
    expect(validateCitation(h.ctx.served, "p2", "deliver the Goods")).toBe(false);
    expect(validateCitation(h.ctx.served, "p1", "")).toBe(false);
  });
});

describe("MockRunner", () => {
  it("happy path emits steps → citations → deltas → completed", async () => {
    const h = harness({ pane: fakePane(sixClauses) });
    await runMock(h);

    expect(h.calls[0]).toEqual({ name: "get_outline", args: { maxItems: 50 } });
    expect(h.calls.map((call) => call.name)).toEqual(["get_outline", "read_paragraphs"]);
    const pids = readPids(h);
    expect(pids.length).toBeGreaterThanOrEqual(2);
    expect(pids.length).toBeLessThanOrEqual(4);
    const start = sixClauses.outline.items.findIndex((item) => item.pid === pids[0]);
    expect(pids).toEqual(sixClauses.outline.items.slice(start, start + pids.length).map((item) => item.pid));

    const citations = ofType(h.events, "citation");
    const deltas = ofType(h.events, "answer.delta");
    expect(shapeOf(h.events)).toEqual([
      "step:outline:started",
      "step:outline:done",
      "step:read:started",
      "step:read:done",
      "step:write:started",
      ...pids.map(() => "citation"),
      ...deltas.map(() => "answer.delta"),
      "step:write:done",
      "run.completed",
    ]);

    const steps = ofType(h.events, "agent.step");
    const labelOf = (pid: string | undefined): string | undefined =>
      sixClauses.outline.items.find((item) => item.pid === pid)?.label;
    expect(steps.map((step) => [step.stepId, step.kind, step.label])).toEqual([
      ["outline", "tool", "Reading the outline"],
      ["outline", "tool", "Reading the outline"],
      ["read", "tool", `Reading clauses ${labelOf(pids[0])}–${labelOf(pids.at(-1))}`],
      ["read", "tool", `Reading clauses ${labelOf(pids[0])}–${labelOf(pids.at(-1))}`],
      ["write", "writing", "Writing the answer"],
      ["write", "writing", "Writing the answer"],
    ]);

    expect(citations.map((citation) => citation.pid)).toEqual(pids);
    expect(new Set(citations.map((citation) => citation.citationId)).size).toBe(citations.length);
    expect(answerOf(h.events)).toBe(
      `Based on the clauses I read: ${citations.map((citation) => citation.quote).join(" … ")}`,
    );
    expect(deltas.length).toBeGreaterThan(1);
    for (const delta of deltas.slice(0, -1)) {
      expect(delta.text.length).toBeGreaterThanOrEqual(20);
      expect(delta.text.length).toBeLessThanOrEqual(60);
    }
    expect(deltas.at(-1)?.text.length).toBeLessThanOrEqual(60);

    expect(h.events.at(-1)).toEqual({
      type: "run.completed",
      stats: { toolCalls: 2, citations: citations.length, edits: 0, findings: 0 },
    });
  });

  it("is deterministic for the same instruction", async () => {
    const withoutIds = (events: RunEvent[]): RunEvent[] =>
      events.map((event) => (event.type === "citation" ? { ...event, citationId: "" } : event));
    const a = harness({ pane: fakePane(sixClauses), runId: "run-a" });
    const b = harness({ pane: fakePane(sixClauses), runId: "run-b" });
    await runMock(a);
    await runMock(b);
    expect(withoutIds(b.events)).toEqual(withoutIds(a.events));
    expect(b.calls).toEqual(a.calls);

    // The choice depends on the instruction.
    const choices = new Set<string>();
    for (const instruction of ["a", "b", "c", "d", "e", "f", "g", "h"]) {
      const h = harness({ pane: fakePane(sixClauses), instruction });
      await runMock(h);
      choices.add(readPids(h).join(","));
    }
    expect(choices.size).toBeGreaterThan(1);
  });

  it("every citation quote is a substring of served text", async () => {
    const longSentence = `The Customer shall ${"really ".repeat(50)}pay. Then it ends.`;
    const doc = documentWith([
      { label: "1.", text: "  The Supplier indemnifies the Customer. Notice is required." },
      { label: "2.", text: longSentence },
    ]);
    const h = harness({ pane: fakePane(doc) });
    await runMock(h);

    const citations = ofType(h.events, "citation");
    expect(citations.map(({ pid, quote }) => ({ pid, quote }))).toEqual([
      { pid: "p1", quote: "The Supplier indemnifies the Customer." },
      { pid: "p2", quote: longSentence.slice(0, 255) },
    ]);
    for (const citation of citations) expect(h.ctx.served.get(citation.pid)?.text).toContain(citation.quote);
  });

  it("skips missing paragraphs without failing", async () => {
    const doc = documentWith([
      { label: "1.", text: "Gone. Deleted after the outline was read." },
      { label: "2.", text: "The Customer shall pay within 30 days. Interest accrues." },
    ]);
    const h = harness({ pane: fakePane({ ...doc, paragraphs: doc.paragraphs.slice(1) }) });
    await runMock(h);

    expect(readPids(h)).toEqual(["p1", "p2"]);
    expect(ofType(h.events, "citation").map(({ pid, quote }) => ({ pid, quote }))).toEqual([
      { pid: "p2", quote: "The Customer shall pay within 30 days." },
    ]);
    expect(ofType(h.events, "run.failed")).toEqual([]);
    expect(answerOf(h.events)).toBe("Based on the clauses I read: The Customer shall pay within 30 days.");
    expect(h.events.at(-1)).toEqual({
      type: "run.completed",
      stats: { toolCalls: 2, citations: 1, edits: 0, findings: 0 },
    });
  });

  it("tool-error scenario sends invalid outline args and fails with provider_error", async () => {
    const h = harness({ pane: fakePane(sixClauses), scenario: "tool-error", runId: "run-err" });
    await runMock(h);

    expect(h.calls).toEqual([{ name: "get_outline", args: { maxItems: 0 } }]);
    expect(h.events).toEqual([
      { type: "agent.step", stepId: "outline", kind: "tool", label: "Reading the outline", status: "started" },
      { type: "agent.step", stepId: "outline", kind: "tool", label: "Reading the outline", status: "failed" },
      {
        type: "run.failed",
        error: { code: "provider_error", message: "Could not read the document outline.", correlationId: "run-err" },
      },
    ]);
  });

  it("an outline tool_timeout fails the run with tool_timeout", async () => {
    const h = harness({
      pane: () => ({ ok: false, code: "tool_timeout", message: "The task pane did not answer in time." }),
      scenario: "tool-timeout",
    });
    await runMock(h);

    expect(shapeOf(h.events)).toEqual(["step:outline:started", "step:outline:failed", "run.failed"]);
    expect(ofType(h.events, "run.failed")[0]?.error).toEqual({
      code: "tool_timeout",
      message: "Word didn't respond in time.",
      correlationId: "run-1",
    });
  });

  it("a failed read fails the run with provider_error", async () => {
    const pane = fakePane(sixClauses);
    const h = harness({
      pane: (name, args) =>
        name === "read_paragraphs" ? { ok: false, code: "office_error", message: "error.office" } : pane(name, args),
    });
    await runMock(h);

    expect(shapeOf(h.events)).toEqual([
      "step:outline:started",
      "step:outline:done",
      "step:read:started",
      "step:read:failed",
      "run.failed",
    ]);
    expect(ofType(h.events, "run.failed")[0]?.error).toMatchObject({
      code: "provider_error",
      message: "Could not read the clauses.",
    });
  });

  it("a cancelled tool call ends the runner without further events", async () => {
    const h = harness({ pane: () => ({ ok: false, code: "cancelled", message: "The run has ended." }) });
    await runMock(h);

    expect(shapeOf(h.events)).toEqual(["step:outline:started"]);
  });

  it("stops promptly when signal aborts", async () => {
    const h = harness({
      pane: fakePane(sixClauses),
      onEvent: (event, abort) => {
        // Aborts while the runner waits before the next delta.
        if (event.type === "answer.delta") setTimeout(abort, 0);
      },
    });
    // A delay that isn't cut short by the abort would outlast the test timeout.
    await runMock(h, 60_000);

    expect(ofType(h.events, "answer.delta")).toHaveLength(1);
    expect(h.events.at(-1)?.type).toBe("answer.delta");
  });

  it("slow waits 5 s before the first step and spaces deltas 3× apart", async () => {
    vi.useFakeTimers();
    const h = harness({ pane: fakePane(sixClauses), scenario: "slow" });
    const done = runMock(h, 10);
    const deltaCount = (): number => ofType(h.events, "answer.delta").length;

    await vi.advanceTimersByTimeAsync(4_999);
    expect(h.events).toEqual([]);
    await vi.advanceTimersByTimeAsync(1);
    expect(deltaCount()).toBe(1);
    await vi.advanceTimersByTimeAsync(29);
    expect(deltaCount()).toBe(1);
    await vi.advanceTimersByTimeAsync(1);
    expect(deltaCount()).toBe(2);

    await vi.runAllTimersAsync();
    await done;
    expect(h.events.at(-1)?.type).toBe("run.completed");
  });

  it("slow emits nothing when aborted during the initial wait", async () => {
    const h = harness({ pane: fakePane(sixClauses), scenario: "slow" });
    const done = runMock(h);
    h.abort();
    await done;

    expect(h.events).toEqual([]);
    expect(h.calls).toEqual([]);
  });

  it("reads from the first paragraph when the outline has no items", async () => {
    const doc = documentWith([
      { label: "", text: "Plain first paragraph. More." },
      { label: "", text: "Plain second paragraph. More." },
      { label: "", text: "Plain third paragraph. More." },
    ]);
    const h = harness({ pane: fakePane({ ...doc, outline: { ...doc.outline, items: [] } }) });
    await runMock(h);

    const args = ReadParagraphsArgs.parse(h.calls[1]?.args);
    if (!("fromOrdinal" in args)) throw new Error("expected a read by ordinal");
    expect(args.fromOrdinal).toBe(0);
    expect([2, 3]).toContain(args.count);
    expect(ofType(h.events, "agent.step")[2]?.label).toBe(`Reading paragraphs 1–${args.count}`);
    expect(ofType(h.events, "citation")).toHaveLength(args.count);
    expect(h.events.at(-1)?.type).toBe("run.completed");
  });

  it("answers without reading when the document is empty", async () => {
    const h = harness({
      pane: fakePane({ outline: { paragraphCount: 0, items: [], truncated: false }, paragraphs: [] }),
    });
    await runMock(h);

    expect(h.calls.map((call) => call.name)).toEqual(["get_outline"]);
    expect(ofType(h.events, "citation")).toEqual([]);
    expect(answerOf(h.events)).toBe("I couldn't find any clause text to quote.");
    expect(h.events.at(-1)).toEqual({
      type: "run.completed",
      stats: { toolCalls: 1, citations: 0, edits: 0, findings: 0 },
    });
  });

  it("names a single clause when the outline has one item", async () => {
    const h = harness({ pane: fakePane(documentWith([{ label: "1.", text: "Only clause. Here." }])) });
    await runMock(h);

    expect(readPids(h)).toEqual(["p1"]);
    expect(ofType(h.events, "agent.step")[2]?.label).toBe("Reading clause 1.");
  });

  it("keeps the read step label within 120 characters", async () => {
    const h = harness({
      pane: fakePane(
        documentWith([
          { label: "A".repeat(100), text: "First. More." },
          { label: "B".repeat(100), text: "Second. More." },
        ]),
      ),
    });
    await runMock(h);

    const label = ofType(h.events, "agent.step")[2]?.label ?? "";
    expect(label).toHaveLength(120);
    expect(label.startsWith(`Reading clauses ${"A".repeat(100)}`)).toBe(true);
  });
});
