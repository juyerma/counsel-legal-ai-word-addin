import {
  CounselError,
  createFakeWordDocument,
  mutualNda,
  WriteQueue,
  type Capabilities,
  type FakeWordDocument,
} from "@counsel/office-gateway";
import type { RunEvent, ToolCallEvent } from "@counsel/shared";
import { describe, expect, it, vi } from "vitest";
import type { ApiClient, StreamedEvent } from "../src/api/apiClient";
import type { HostContext } from "../src/boot/boot";
import { createRunStore, type RunStatus } from "../src/run/runStore";
import { createServedTextRegister } from "../src/run/servedTexts";

const RUN_ID = "run-1";

const caps: Capabilities = {
  host: "word",
  platform: "Mac",
  build: "16.90",
  minimumMet: true,
  word: { getTextOptions: true, highlight: true, annotations: true, positions: false },
};

const started: RunEvent = { type: "run.started", runId: RUN_ID, mode: "ask", provider: "mock" };
const completed: RunEvent = { type: "run.completed", stats: { toolCalls: 0, citations: 0, edits: 0, findings: 0 } };
const cancelled: RunEvent = { type: "run.cancelled" };
const delta = (text: string): RunEvent => ({ type: "answer.delta", text });
const failed = (code: "tool_timeout" | "budget_exceeded", correlationId: string): RunEvent => ({
  type: "run.failed",
  error: { code, message: "Server-side detail", correlationId },
});
const toolCall = (callId: string, name: ToolCallEvent["name"], args: unknown): RunEvent => ({
  type: "tool.call",
  callId,
  name,
  args,
  timeoutMs: 20_000,
});

/** Lets every pending promise chain run. */
const settle = () => new Promise<void>((resolve) => setTimeout(resolve, 0));

function deferred<T = void>() {
  let resolve!: (value: T) => void;
  let reject!: (error: unknown) => void;
  const promise = new Promise<T>((res, rej) => {
    resolve = res;
    reject = rej;
  });
  return { promise, resolve, reject };
}

/** A run's event stream that the test feeds. Like the real client, it throws the abort reason once aborted. */
function createFeed() {
  const queue: StreamedEvent[] = [];
  let failure: Error | undefined;
  let ended = false;
  let wake: (() => void) | undefined;
  const notify = () => {
    wake?.();
    wake = undefined;
  };
  return {
    push(...events: [number, RunEvent][]) {
      for (const [id, event] of events) queue.push({ id, event });
      notify();
    },
    fail(error: Error) {
      failure = error;
      notify();
    },
    end() {
      ended = true;
      notify();
    },
    async *iterate(signal: AbortSignal): AsyncGenerator<StreamedEvent> {
      signal.addEventListener("abort", notify);
      try {
        for (;;) {
          signal.throwIfAborted();
          const next = queue.shift();
          if (next !== undefined) {
            yield next;
            continue;
          }
          if (failure !== undefined) throw failure;
          if (ended) return;
          await new Promise<void>((resolve) => {
            wake = resolve;
          });
        }
      } finally {
        signal.removeEventListener("abort", notify);
      }
    },
  };
}

/** Collects `raf` callbacks; `runFrame` plays them like the browser's next frame. */
function manualFrames() {
  let pending: (() => void)[] = [];
  return {
    raf: (cb: () => void) => pending.push(cb),
    get pending() {
      return pending.length;
    },
    runFrame() {
      const callbacks = pending;
      pending = [];
      for (const cb of callbacks) cb();
    },
  };
}

function setup(opts: { scenario?: string; document?: FakeWordDocument } = {}) {
  const feeds = new Map<string, ReturnType<typeof createFeed>>();
  const feed = (runId = RUN_ID) => {
    let f = feeds.get(runId);
    if (f === undefined) {
      f = createFeed();
      feeds.set(runId, f);
    }
    return f;
  };
  let runs = 0;
  const api = {
    createRun: vi.fn<ApiClient["createRun"]>(() => Promise.resolve({ runId: `run-${++runs}` })),
    streamEvents: vi.fn<ApiClient["streamEvents"]>((runId, { signal }) => feed(runId).iterate(signal)),
    postToolResult: vi.fn<ApiClient["postToolResult"]>(() => Promise.resolve()),
    cancelRun: vi.fn<ApiClient["cancelRun"]>(() => Promise.resolve()),
    getProviders: vi.fn<ApiClient["getProviders"]>(() => Promise.reject(new Error("unused"))),
  } satisfies ApiClient;
  const document = opts.document ?? createFakeWordDocument(mutualNda);
  const host: HostContext = { mode: "fake", caps, document, queue: new WriteQueue(), theme: "light" };
  const served = createServedTextRegister();
  const frames = manualFrames();
  const store = createRunStore({ api, host, served, scenario: opts.scenario, raf: frames.raf });
  /** The AbortSignal the store passed to `streamEvents` for its nth run. */
  const streamSignal = (n = 0) => {
    const call = api.streamEvents.mock.calls[n];
    if (call === undefined) throw new Error(`streamEvents was not called ${n + 1} times`);
    return call[1].signal;
  };
  return { api, feed, document, served, frames, store, streamSignal };
}

/** Starts an Ask and waits until the store is streaming; `done` settles when the run stops streaming. */
async function startStreaming(ctx: ReturnType<typeof setup>, scope: "document" | "selection" = "document") {
  const done = ctx.store.getState().startAsk("What is the term?", scope);
  await settle();
  expect(ctx.store.getState().status).toBe("streaming");
  return { done };
}

describe("run store", () => {
  it("happy run: idle → starting → streaming → completed; answer concatenates deltas; citations collected", async () => {
    const ctx = setup({ scenario: "happy" });
    const { store, api, feed } = ctx;
    const statuses: RunStatus[] = [store.getState().status];
    store.subscribe((state, previous) => {
      if (state.status !== previous.status) statuses.push(state.status);
    });

    const done = store.getState().startAsk("What is the term?", "document");
    expect(store.getState().status).toBe("starting");
    await settle();
    feed().push(
      [1, started],
      [2, { type: "agent.step", stepId: "read", kind: "tool", label: "Reading clauses", status: "started" }],
      [3, delta("The term is ")],
      [4, { type: "citation", citationId: "c1", pid: "nda-05", quote: "two years" }],
      [5, delta("two years.")],
      [6, { type: "agent.step", stepId: "read", kind: "tool", label: "Reading clauses", status: "done" }],
      [7, completed],
    );
    await done;

    expect(statuses).toEqual(["idle", "starting", "streaming", "completed"]);
    const state = store.getState();
    expect(state.runId).toBe(RUN_ID);
    expect(state.answer).toBe("The term is two years.");
    expect(state.citations).toEqual([{ citationId: "c1", pid: "nda-05", quote: "two years" }]);
    expect(state.steps).toEqual([{ stepId: "read", kind: "tool", label: "Reading clauses", status: "done" }]);
    expect(state.lastEventId).toBe(7);
    expect(state.error).toBeUndefined();
    expect(api.createRun).toHaveBeenCalledWith(
      {
        mode: "ask",
        instruction: "What is the term?",
        scope: { kind: "document" },
        prefs: { applyMode: "reviewFirst" },
        host: {
          app: "word",
          platform: "Mac",
          build: "16.90",
          capabilities: {
            minimumMet: true,
            getTextOptions: true,
            highlight: true,
            annotations: true,
            positions: false,
          },
        },
      },
      { scenario: "happy" },
    );
  });

  it("appends answer deltas once per animation frame", async () => {
    const ctx = setup();
    const { store, feed, frames } = ctx;
    const { done } = await startStreaming(ctx);

    feed().push([1, delta("a")], [2, delta("b")]);
    await settle();
    expect(store.getState().answer).toBe("");
    expect(frames.pending).toBe(1);

    frames.runFrame();
    expect(store.getState().answer).toBe("ab");

    feed().push([3, delta("c")], [4, completed]);
    await done;
    // The terminal event flushes the buffer without waiting for a frame.
    expect(store.getState().answer).toBe("abc");
  });

  it("ignores events at or below lastEventId", async () => {
    const ctx = setup();
    const { done } = await startStreaming(ctx);

    ctx.feed().push([1, started], [2, delta("Hello")], [2, delta("Hello")], [1, delta("Hello")], [3, completed]);
    await done;

    expect(ctx.store.getState().answer).toBe("Hello");
    expect(ctx.store.getState().lastEventId).toBe(3);
  });

  it("rejects startAsk while active", async () => {
    const ctx = setup();
    const { store, api, feed } = ctx;
    const creating = deferred<{ runId: string }>();
    api.createRun.mockImplementationOnce(() => creating.promise);

    const done = store.getState().startAsk("first", "document");
    expect(store.getState().status).toBe("starting");
    expect(() => store.getState().startAsk("second", "document")).toThrow("run already active");

    creating.resolve({ runId: RUN_ID });
    await settle();
    expect(store.getState().status).toBe("streaming");
    expect(() => store.getState().startAsk("second", "document")).toThrow("run already active");

    feed().push([1, completed]);
    await done;
    expect(api.createRun).toHaveBeenCalledTimes(1);
  });

  it("a new run after the previous one ends starts fresh and drops the previous run's served texts", async () => {
    const ctx = setup();
    const { store, feed, served } = ctx;
    const { done: first } = await startStreaming(ctx);
    feed("run-1").push(
      [1, toolCall("t1", "read_paragraphs", { pids: ["nda-05"] })],
      [2, delta("one")],
      [3, { type: "citation", citationId: "c1", pid: "nda-05", quote: "means" }],
    );
    await settle();
    expect(served.get("run-1", "nda-05")).toBeDefined();
    feed("run-1").push([4, failed("tool_timeout", "corr-1")]);
    await first;

    const second = store.getState().startAsk("again", "document");
    const fresh = store.getState();
    expect(fresh).toMatchObject({ status: "starting", answer: "", citations: [], steps: [], lastEventId: 0 });
    expect(fresh.error).toBeUndefined();
    expect(fresh.runId).toBeUndefined();
    expect(served.get("run-1", "nda-05")).toBeUndefined();

    await settle();
    feed("run-2").push([1, delta("two")], [2, completed]);
    await second;
    expect(store.getState()).toMatchObject({ runId: "run-2", status: "completed", answer: "two", lastEventId: 2 });
  });

  it("selection scope sends the selected pids", async () => {
    const ctx = setup();
    ctx.document.setSelection(["nda-05", "nda-06"]);

    await startStreaming(ctx, "selection");

    expect(ctx.api.createRun.mock.calls[0]?.[0].scope).toEqual({ kind: "selection", pids: ["nda-05", "nda-06"] });
  });

  it("a collapsed selection (Word's caret, no text) asks about the whole document", async () => {
    const ctx = setup();
    expect((await ctx.document.getSelection()).pids).toHaveLength(1);

    await startStreaming(ctx, "selection");

    expect(ctx.api.createRun.mock.calls[0]?.[0].scope).toEqual({ kind: "document" });
  });

  it("tool calls run one at a time", async () => {
    const ctx = setup();
    const { api, document, feed } = ctx;
    const firstPost = deferred();
    api.postToolResult.mockImplementationOnce(() => firstPost.promise);
    const outline = vi.spyOn(document, "getOutline");
    const search = vi.spyOn(document, "searchDocument");
    await startStreaming(ctx);

    feed().push(
      [1, toolCall("t1", "get_outline", {})],
      [2, toolCall("t2", "search_document", { query: "Confidential" })],
    );
    await settle();
    expect(outline).toHaveBeenCalledTimes(1);
    expect(api.postToolResult).toHaveBeenCalledTimes(1);
    expect(search).not.toHaveBeenCalled();

    firstPost.resolve();
    await settle();
    expect(search).toHaveBeenCalledTimes(1);
    expect(api.postToolResult.mock.calls.map(([runId, payload]) => [runId, payload.callId, payload.ok])).toEqual([
      [RUN_ID, "t1", true],
      [RUN_ID, "t2", true],
    ]);
  });

  it("a failed result post doesn't stop later tool calls", async () => {
    const ctx = setup();
    const { api, feed } = ctx;
    api.postToolResult.mockRejectedValueOnce(
      new CounselError({ kind: "api", userMessageKey: "run.failed.server_error", debug: { code: "server_error" } }),
    );
    await startStreaming(ctx);

    feed().push([1, toolCall("t1", "get_outline", {})], [2, toolCall("t2", "get_selection", {})]);
    await settle();

    expect(api.postToolResult.mock.calls.map(([, payload]) => payload.callId)).toEqual(["t1", "t2"]);
    expect(ctx.store.getState().status).toBe("streaming");
  });

  it("a result post that can't reach the agent fails the run as service lost", async () => {
    const ctx = setup();
    const { api, feed, store } = ctx;
    api.postToolResult.mockRejectedValueOnce(
      new CounselError({ kind: "network", userMessageKey: "run.failed.unavailable" }),
    );
    const { done } = await startStreaming(ctx);

    feed().push([1, toolCall("t1", "get_outline", {})]);
    await done;

    expect(store.getState()).toMatchObject({
      status: "failed",
      serviceLost: true,
      error: { key: "boot.serviceUnavailable" },
    });
    expect(ctx.streamSignal().aborted).toBe(true);
  });

  it("cancel calls cancelRun; the status becomes cancelled when run.cancelled arrives", async () => {
    const ctx = setup();
    const { store, api, feed } = ctx;
    const { done } = await startStreaming(ctx);

    await store.getState().cancel();
    expect(api.cancelRun).toHaveBeenCalledWith(RUN_ID);
    expect(store.getState().status).toBe("streaming");

    feed().push([1, delta("partial")], [2, cancelled]);
    await done;
    expect(store.getState().status).toBe("cancelled");
    expect(store.getState().answer).toBe("partial");
  });

  it("cancel before the run is created cancels it once it is", async () => {
    const ctx = setup();
    const { store, api, feed } = ctx;
    const creating = deferred<{ runId: string }>();
    api.createRun.mockImplementationOnce(() => creating.promise);

    const done = store.getState().startAsk("first", "document");
    await store.getState().cancel();
    expect(api.cancelRun).not.toHaveBeenCalled();

    creating.resolve({ runId: RUN_ID });
    await settle();
    expect(api.cancelRun).toHaveBeenCalledWith(RUN_ID);

    feed().push([1, cancelled]);
    await done;
    expect(store.getState().status).toBe("cancelled");
  });

  it("no tool call runs against the document after cancel", async () => {
    const ctx = setup();
    const { store, api, document, feed } = ctx;
    const cancelling = deferred();
    api.cancelRun.mockImplementationOnce(() => cancelling.promise);
    const read = vi.spyOn(document, "readParagraphs");
    const { done } = await startStreaming(ctx);

    const cancel = store.getState().cancel();
    // A call that arrives while the cancel request is in flight waits for its outcome.
    feed().push([1, toolCall("t1", "read_paragraphs", { pids: ["nda-05"] })]);
    await settle();
    expect(read).not.toHaveBeenCalled();

    cancelling.resolve();
    await cancel;
    feed().push([2, toolCall("t2", "read_paragraphs", { pids: ["nda-06"] })], [3, cancelled]);
    await done;
    await settle();

    expect(read).not.toHaveBeenCalled();
    expect(api.postToolResult).not.toHaveBeenCalled();
    expect(store.getState().status).toBe("cancelled");
  });

  it("tool calls still queued when the run ends are never executed", async () => {
    const ctx = setup();
    const { store, api, document, feed } = ctx;
    const outlineGate = deferred();
    vi.spyOn(document, "getOutline").mockImplementationOnce(async () => {
      await outlineGate.promise;
      return { paragraphCount: 0, items: [], truncated: false };
    });
    const read = vi.spyOn(document, "readParagraphs");
    const { done } = await startStreaming(ctx);

    feed().push(
      [1, toolCall("t1", "get_outline", {})],
      [2, toolCall("t2", "read_paragraphs", { pids: ["nda-05"] })],
      [3, failed("tool_timeout", "corr-1")],
    );
    await done;
    outlineGate.resolve();
    await settle();

    expect(store.getState().status).toBe("failed");
    expect(read).not.toHaveBeenCalled();
    // The agent rejects results for a finished run, so none is posted.
    expect(api.postToolResult).not.toHaveBeenCalled();
  });

  it("a failed cancel sets an error, keeps streaming and keeps executing tool calls", async () => {
    const ctx = setup();
    const { store, api, document, feed } = ctx;
    const cancelling = deferred();
    api.cancelRun.mockImplementationOnce(() => cancelling.promise);
    const read = vi.spyOn(document, "readParagraphs");
    const { done } = await startStreaming(ctx);

    const cancel = store.getState().cancel();
    feed().push([1, toolCall("t1", "read_paragraphs", { pids: ["nda-05"] })]);
    await settle();
    expect(read).not.toHaveBeenCalled();

    cancelling.reject(
      new CounselError({
        kind: "api",
        userMessageKey: "run.failed.server_error",
        debug: { status: 500, code: "server_error", correlationId: "corr-cancel" },
      }),
    );
    await cancel;
    await settle();

    expect(store.getState().status).toBe("streaming");
    expect(store.getState().error).toEqual({ key: "run.failed.generic", correlationId: "corr-cancel" });
    expect(read).toHaveBeenCalledTimes(1);
    expect(api.postToolResult.mock.calls.map(([, payload]) => payload.callId)).toEqual(["t1"]);

    feed().push([2, completed]);
    await done;
    expect(store.getState().status).toBe("completed");
  });

  it.each([
    ["completed", completed],
    ["cancelled", cancelled],
  ] as const)("a failed cancel's error clears when the run ends %s", async (status, terminal) => {
    const ctx = setup();
    const { store, api, feed } = ctx;
    api.cancelRun.mockRejectedValueOnce(
      new CounselError({ kind: "api", userMessageKey: "run.failed.server_error", debug: { correlationId: "corr-x" } }),
    );
    const { done } = await startStreaming(ctx);
    await store.getState().cancel();
    expect(store.getState().error).toEqual({ key: "run.failed.generic", correlationId: "corr-x" });

    feed().push([1, terminal]);
    await done;

    expect(store.getState().status).toBe(status);
    expect(store.getState().error).toBeUndefined();
  });

  it("run.failed tool_timeout sets error key run.failed.tool_timeout with correlationId", async () => {
    const ctx = setup();
    const { done } = await startStreaming(ctx);

    ctx.feed().push([1, delta("Partial answer")], [2, failed("tool_timeout", "corr-1")]);
    await done;

    expect(ctx.store.getState()).toMatchObject({
      status: "failed",
      answer: "Partial answer",
      error: { key: "run.failed.tool_timeout", correlationId: "corr-1" },
    });
  });

  it("run.failed with a code that has no string falls back to run.failed.generic", async () => {
    const ctx = setup();
    const { done } = await startStreaming(ctx);

    ctx.feed().push([1, failed("budget_exceeded", "corr-2")]);
    await done;

    expect(ctx.store.getState().error).toEqual({ key: "run.failed.generic", correlationId: "corr-2" });
  });

  it("a createRun failure fails the run with its correlation id", async () => {
    const ctx = setup();
    ctx.api.createRun.mockRejectedValueOnce(
      new CounselError({
        kind: "api",
        userMessageKey: "run.failed.rate_limited",
        debug: { status: 429, code: "rate_limited", correlationId: "corr-3" },
      }),
    );

    await ctx.store.getState().startAsk("What is the term?", "document");

    expect(ctx.store.getState()).toMatchObject({
      status: "failed",
      serviceLost: false,
      error: { key: "run.failed.generic", correlationId: "corr-3" },
    });
    expect(ctx.api.streamEvents).not.toHaveBeenCalled();
  });

  it.each([
    [
      "rejects the token (the agent restarted)",
      new CounselError({
        kind: "api",
        userMessageKey: "run.failed.unauthenticated",
        debug: { status: 401, code: "unauthenticated", correlationId: "corr-401" },
      }),
    ],
    ["can't reach the agent", new CounselError({ kind: "network", userMessageKey: "run.failed.unavailable" })],
  ])("a createRun that %s fails the run as service lost", async (_, error) => {
    const ctx = setup();
    ctx.api.createRun.mockRejectedValueOnce(error);

    await ctx.store.getState().startAsk("What is the term?", "document");

    expect(ctx.store.getState()).toMatchObject({
      status: "failed",
      serviceLost: true,
      error: { key: "boot.serviceUnavailable" },
    });
  });

  it("a stream that fails for good (network, after its reconnects) fails the run as service lost", async () => {
    const ctx = setup();
    const { done } = await startStreaming(ctx);

    ctx.feed().push([1, delta("Part")]);
    ctx.feed().fail(new CounselError({ kind: "network", userMessageKey: "run.failed.unavailable" }));
    await done;

    expect(ctx.store.getState()).toMatchObject({
      status: "failed",
      answer: "Part",
      serviceLost: true,
      error: { key: "boot.serviceUnavailable" },
    });
  });

  it("a new run clears service lost", async () => {
    const ctx = setup();
    ctx.api.createRun.mockRejectedValueOnce(
      new CounselError({ kind: "network", userMessageKey: "run.failed.unavailable" }),
    );
    await ctx.store.getState().startAsk("What is the term?", "document");
    expect(ctx.store.getState().serviceLost).toBe(true);

    void ctx.store.getState().startAsk("Again?", "document");

    expect(ctx.store.getState()).toMatchObject({ status: "starting", serviceLost: false, error: undefined });
  });

  it("a stream that ends without a terminal event fails the run", async () => {
    const ctx = setup();
    const { done } = await startStreaming(ctx);

    ctx.feed().push([1, delta("Part")]);
    ctx.feed().end();
    await done;

    expect(ctx.store.getState()).toMatchObject({
      status: "failed",
      answer: "Part",
      error: { key: "run.failed.generic" },
    });
  });

  it("a failed selection read fails the run with its message key", async () => {
    const ctx = setup();
    vi.spyOn(ctx.document, "getSelection").mockRejectedValueOnce(
      new CounselError({ kind: "office", userMessageKey: "office.generic", officeCode: "GeneralException" }),
    );

    await ctx.store.getState().startAsk("What is the term?", "selection");

    expect(ctx.store.getState()).toMatchObject({ status: "failed", error: { key: "office.generic" } });
    expect(ctx.api.createRun).not.toHaveBeenCalled();
  });

  it("stops consuming the stream when the run ends", async () => {
    const ctx = setup();
    const { done } = await startStreaming(ctx);
    expect(ctx.streamSignal().aborted).toBe(false);

    ctx.feed().push([1, completed], [2, delta("late")]);
    await done;

    expect(ctx.streamSignal().aborted).toBe(true);
    expect(ctx.store.getState().answer).toBe("");
  });

  it("dispose while the run is being created never streams it", async () => {
    const ctx = setup();
    const creating = deferred<{ runId: string }>();
    ctx.api.createRun.mockImplementationOnce(() => creating.promise);

    const done = ctx.store.getState().startAsk("What is the term?", "document");
    ctx.store.getState().dispose();
    creating.resolve({ runId: RUN_ID });
    await done;

    expect(ctx.api.streamEvents).not.toHaveBeenCalled();
    expect(ctx.store.getState().runId).toBeUndefined();
  });

  it("dispose aborts the active stream", async () => {
    const ctx = setup();
    const { done } = await startStreaming(ctx);

    ctx.store.getState().dispose();
    await done;

    expect(ctx.streamSignal().aborted).toBe(true);
    expect(ctx.store.getState().error).toBeUndefined();
  });
});
