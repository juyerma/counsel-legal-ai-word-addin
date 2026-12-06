import path from "node:path";
import { RunEvent, type WordSnapshot } from "@counsel/shared";
import { afterEach, describe, expect, it, vi } from "vitest";
import { packageDir } from "../src/config";
import { loadLibrary } from "../src/library/library";
import { validateCitation } from "../src/runner/citations";
import { createMockRunner, type MockRunnerOptions } from "../src/runner/mock/mockRunner";
import type { RunContext } from "../src/runner/types";
import { createSnapshotIndex } from "../src/runs/snapshotIndex";
import { northwindLike, paragraph, snapshotOf, startRequest } from "./helpers/snapshots";

const library = loadLibrary(path.join(packageDir, "library"));

interface Harness {
  ctx: RunContext;
  events: RunEvent[];
  abort(): void;
}

function harness(
  opts: {
    snapshot?: WordSnapshot;
    prompt?: string;
    scenario?: string;
    runId?: string;
    onEvent?: (event: RunEvent, abort: () => void) => void;
  } = {},
): Harness {
  const runId = opts.runId ?? "run-1";
  const events: RunEvent[] = [];
  const controller = new AbortController();
  const abort = (): void => controller.abort();
  const request = startRequest({
    ...(opts.prompt === undefined ? {} : { prompt: opts.prompt }),
    ...(opts.snapshot === undefined ? {} : { snapshot: opts.snapshot }),
  });
  const emit = (event: RunEvent): void => {
    events.push(RunEvent.parse(event));
    opts.onEvent?.(event, abort);
  };
  const ctx: RunContext = {
    runId,
    request,
    sources: [],
    library,
    snapshot: createSnapshotIndex(request.snapshot),
    scenario: opts.scenario,
    emit,
    fail: (code, message) => emit({ type: "run.failed", error: { code, message, correlationId: runId } }),
    signal: controller.signal,
  };
  return { ctx, events, abort };
}

const NO_DELAYS: MockRunnerOptions = { deltaDelayMs: 0, stepDelayMs: 0, suggestionDelayMs: 0 };

const runMock = (h: Harness, opts: MockRunnerOptions = NO_DELAYS): Promise<void> =>
  createMockRunner(opts).run(h.ctx);

function ofType<T extends RunEvent["type"]>(events: RunEvent[], type: T): Extract<RunEvent, { type: T }>[] {
  return events.filter((event): event is Extract<RunEvent, { type: T }> => event.type === type);
}

const answerOf = (events: RunEvent[]): string =>
  ofType(events, "answer.delta")
    .map((delta) => delta.text)
    .join("");

const doneStepLabels = (events: RunEvent[]): string[] =>
  ofType(events, "agent.step")
    .filter((step) => step.status === "done")
    .map((step) => step.label);

/** `step:<id>:<status>` for steps, the event type otherwise. */
const shapeOf = (events: RunEvent[]): string[] =>
  events.map((event) => (event.type === "agent.step" ? `step:${event.stepId}:${event.status}` : event.type));

const citedPids = (events: RunEvent[]): string[] => ofType(events, "citation").map((citation) => citation.pid);

const textOf = (snapshot: WordSnapshot, pid: string): string | undefined =>
  snapshot.paragraphs.find((p) => p.pid === pid)?.text;

const numberedPids = (snapshot: WordSnapshot): string[] =>
  snapshot.paragraphs.filter((p) => p.headingLevel !== undefined || p.listString !== undefined).map((p) => p.pid);

afterEach(() => {
  vi.useRealTimers();
});

describe("createSnapshotIndex and validateCitation", () => {
  const snapshot = snapshotOf([
    paragraph("p1", 0, "The Supplier shall deliver the Goods. Delivery is DDP."),
    paragraph("p2", 1, "Other text."),
  ]);
  const index = createSnapshotIndex(snapshot);

  it("finds each paragraph's text and ordinal by pid", () => {
    expect(index.paragraphs).toEqual(snapshot.paragraphs);
    expect(index.get("p2")).toEqual({ text: "Other text.", ordinal: 1 });
    expect(index.get("p9")).toBeUndefined();
  });

  it("accepts a non-empty substring of the snapshot text for that pid only", () => {
    expect(validateCitation(index, "p1", "deliver the Goods")).toBe(true);
    expect(validateCitation(index, "p1", "The Supplier shall deliver the Goods. Delivery is DDP.")).toBe(true);
    expect(validateCitation(index, "p1", "deliver the goods")).toBe(false);
    expect(validateCitation(index, "p2", "deliver the Goods")).toBe(false);
    expect(validateCitation(index, "p9", "deliver the Goods")).toBe(false);
    expect(validateCitation(index, "p1", "")).toBe(false);
  });
});

describe("MockRunner general assistant", () => {
  it("the general assistant cites 2–4 numbered or heading paragraphs from the snapshot", async () => {
    const h = harness({ prompt: "What are the payment terms?" });
    await runMock(h);

    expect(doneStepLabels(h.events)).toEqual(["Read the whole document · 12 paragraphs", "Writing the answer"]);
    const citations = ofType(h.events, "citation");
    expect(citations.length).toBeGreaterThanOrEqual(2);
    expect(citations.length).toBeLessThanOrEqual(4);
    // Consecutive among the numbered and heading paragraphs.
    const numbered = numberedPids(northwindLike);
    const start = numbered.indexOf(citations[0]?.pid ?? "");
    expect(start).toBeGreaterThanOrEqual(0);
    expect(citedPids(h.events)).toEqual(numbered.slice(start, start + citations.length));
    for (const c of citations) expect(textOf(northwindLike, c.pid)).toContain(c.quote);
    expect(new Set(citations.map((c) => c.citationId)).size).toBe(citations.length);
    expect(answerOf(h.events)).toMatch(/^Based on the clauses I read: /);
    expect(answerOf(h.events)).toBe(`Based on the clauses I read: ${citations.map((c) => c.quote).join(" … ")}`);

    const deltas = ofType(h.events, "answer.delta");
    expect(shapeOf(h.events)).toEqual([
      "step:read:started",
      "step:read:done",
      "step:write:started",
      ...citations.map(() => "citation"),
      ...deltas.map(() => "answer.delta"),
      "step:write:done",
      "run.completed",
    ]);
    for (const delta of deltas.slice(0, -1)) {
      expect(delta.text.length).toBeGreaterThanOrEqual(20);
      expect(delta.text.length).toBeLessThanOrEqual(60);
    }
    expect(h.events.at(-1)).toEqual({
      type: "run.completed",
      stats: { toolCalls: 0, citations: citations.length, edits: 0, findings: 0 },
    });
  });

  it("cites each paragraph's first sentence, trimmed and cut at 255 characters", async () => {
    const h = harness({
      snapshot: snapshotOf([
        paragraph("a", 0, "  Customer shall pay monthly. Supplier shall invoice.", { listString: "1." }),
        paragraph("b", 1, `The Customer shall ${"really ".repeat(50)}pay. Then it ends.`, { listString: "2." }),
      ]),
    });
    await runMock(h);
    expect(ofType(h.events, "citation").map(({ pid, quote }) => ({ pid, quote }))).toEqual([
      { pid: "a", quote: "Customer shall pay monthly." },
      { pid: "b", quote: `The Customer shall ${"really ".repeat(50)}pay. Then it ends.`.slice(0, 255) },
    ]);
  });

  it("is deterministic for the same prompt, and the choice depends on the prompt", async () => {
    const withoutIds = (events: RunEvent[]): RunEvent[] =>
      events.map((event) => (event.type === "citation" ? { ...event, citationId: "" } : event));
    const a = harness({ runId: "run-a" });
    const b = harness({ runId: "run-b" });
    await runMock(a);
    await runMock(b);
    expect(withoutIds(b.events)).toEqual(withoutIds(a.events));

    const choices = new Set<string>();
    for (const prompt of ["a", "b", "c", "d", "e", "f", "g", "h"]) {
      const h = harness({ prompt });
      await runMock(h);
      choices.add(citedPids(h.events).join(","));
    }
    expect(choices.size).toBeGreaterThan(1);
  });

  it("cites headings as well as list items, and never a blank paragraph", async () => {
    const snapshot = snapshotOf([
      paragraph("title", 0, "Services Agreement", { style: "Title" }),
      paragraph("blank-heading", 1, "   ", { headingLevel: 1, style: "Heading 1" }),
      paragraph("h-payment", 2, "Payment", { headingLevel: 1, style: "Heading 1" }),
      paragraph("body", 3, "Invoices are due monthly."),
      paragraph("blank-item", 4, "", { listString: "1.", listLevel: 0 }),
      paragraph("item", 5, "Fees are fixed. They never change.", { listString: "2.", listLevel: 0 }),
    ]);
    const h = harness({ snapshot });
    await runMock(h);

    expect(citedPids(h.events)).toEqual(["h-payment", "item"]);
    expect(answerOf(h.events)).toBe("Based on the clauses I read: Payment … Fees are fixed.");
  });

  it("falls back to the first paragraphs when none is numbered or a heading", async () => {
    const snapshot = snapshotOf([
      paragraph("p1", 0, "Plain first paragraph. More."),
      paragraph("p2", 1, "Plain second paragraph. More."),
      paragraph("p3", 2, "Plain third paragraph. More."),
      paragraph("p4", 3, "Plain fourth paragraph. More."),
      paragraph("p5", 4, "Plain fifth paragraph. More."),
    ]);
    const h = harness({ snapshot });
    await runMock(h);

    const pids = citedPids(h.events);
    expect(pids.length).toBeGreaterThanOrEqual(2);
    expect(pids.length).toBeLessThanOrEqual(4);
    expect(pids).toEqual(["p1", "p2", "p3", "p4"].slice(0, pids.length));
    expect(h.events.at(-1)?.type).toBe("run.completed");
  });

  it("answers without citations when the document has no text, and names one paragraph in the singular", async () => {
    const empty = harness({ snapshot: snapshotOf([]) });
    await runMock(empty);
    expect(doneStepLabels(empty.events)).toEqual(["Read the whole document · 0 paragraphs", "Writing the answer"]);
    expect(ofType(empty.events, "citation")).toEqual([]);
    expect(answerOf(empty.events)).toBe("I couldn't find any clause text to quote.");
    expect(empty.events.at(-1)).toEqual({
      type: "run.completed",
      stats: { toolCalls: 0, citations: 0, edits: 0, findings: 0 },
    });

    const blank = harness({ snapshot: snapshotOf([paragraph("p1", 0, " ")]) });
    await runMock(blank);
    expect(doneStepLabels(blank.events)[0]).toBe("Read the whole document · 1 paragraph");
    expect(answerOf(blank.events)).toBe("I couldn't find any clause text to quote.");
  });

  it("the error scenario fails with provider_error after the first step", async () => {
    const h = harness({ scenario: "error", runId: "run-err" });
    await runMock(h);

    const read = { type: "agent.step", stepId: "read", kind: "thinking", label: "Read the whole document · 12 paragraphs" };
    expect(h.events).toEqual([
      { ...read, status: "started" },
      { ...read, status: "done" },
      {
        type: "run.failed",
        error: { code: "provider_error", message: expect.any(String) as string, correlationId: "run-err" },
      },
    ]);
  });

  it("paces the read step by stepDelayMs", async () => {
    vi.useFakeTimers();
    const h = harness();
    const done = runMock(h, { deltaDelayMs: 0, stepDelayMs: 300 });

    await vi.advanceTimersByTimeAsync(0);
    expect(shapeOf(h.events)).toEqual(["step:read:started"]);
    await vi.advanceTimersByTimeAsync(299);
    expect(shapeOf(h.events)).toEqual(["step:read:started"]);
    await vi.advanceTimersByTimeAsync(1);
    await done;
    expect(h.events.at(-1)?.type).toBe("run.completed");
  });

  it("stops promptly when signal aborts", async () => {
    const h = harness({
      onEvent: (event, abort) => {
        // Aborts while the runner waits before the next delta.
        if (event.type === "answer.delta") setTimeout(abort, 0);
      },
    });
    // A delay that isn't cut short by the abort would outlast the test timeout.
    await runMock(h, { deltaDelayMs: 60_000, stepDelayMs: 0 });

    expect(ofType(h.events, "answer.delta")).toHaveLength(1);
    expect(h.events.at(-1)?.type).toBe("answer.delta");
  });

  it("slow waits 5 s before the first step and spaces deltas 3× apart", async () => {
    vi.useFakeTimers();
    const h = harness({ scenario: "slow" });
    const done = runMock(h, { deltaDelayMs: 10, stepDelayMs: 0 });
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
    const h = harness({ scenario: "slow" });
    const done = runMock(h);
    h.abort();
    await done;

    expect(h.events).toEqual([]);
  });
});
