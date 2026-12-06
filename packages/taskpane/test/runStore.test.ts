import {
  CounselError,
  createFakeWordDocument,
  mutualNda,
  northwindMsa,
  WriteQueue,
  type Capabilities,
  type FakeWordDocument,
} from "@counsel/office-gateway";
import type { RunEvent } from "@counsel/shared";
import { describe, expect, it, vi } from "vitest";
import type { ApiClient, StreamedEvent } from "../src/api/apiClient";
import type { HostContext } from "../src/boot/boot";
import { createRunStore, type RunStatus } from "../src/run/runStore";

const RUN_ID = "run-1";

const caps: Capabilities = {
  host: "word",
  platform: "Mac",
  build: "16.90",
  minimumMet: true,
  word: { getTextOptions: true, highlight: true, annotations: true, positions: false },
};

const started: RunEvent = { type: "run.started", runId: RUN_ID, provider: "mock" };
const completed: RunEvent = { type: "run.completed", stats: { toolCalls: 0, citations: 0, edits: 0, findings: 0 } };
const cancelled: RunEvent = { type: "run.cancelled" };
const delta = (text: string): RunEvent => ({ type: "answer.delta", text });
const failed = (code: "provider_error" | "budget_exceeded", correlationId: string): RunEvent => ({
  type: "run.failed",
  error: { code, message: "Server-side detail", correlationId },
});
const citation = (citationId: string, pid: string, quote: string): RunEvent => ({
  type: "citation",
  citationId,
  pid,
  quote,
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
    cancelRun: vi.fn<ApiClient["cancelRun"]>(() => Promise.resolve()),
    getProviders: vi.fn<ApiClient["getProviders"]>(() => Promise.reject(new Error("unused"))),
  } satisfies ApiClient;
  const document = opts.document ?? createFakeWordDocument(mutualNda);
  const host: HostContext = { mode: "fake", caps, document, queue: new WriteQueue(), theme: "light" };
  const frames = manualFrames();
  const store = createRunStore({ api, host, scenario: opts.scenario, raf: frames.raf });
  /** The AbortSignal the store passed to `streamEvents` for its nth run. */
  const streamSignal = (n = 0) => {
    const call = api.streamEvents.mock.calls[n];
    if (call === undefined) throw new Error(`streamEvents was not called ${n + 1} times`);
    return call[1].signal;
  };
  return { api, feed, document, frames, store, streamSignal };
}

/** Starts a run and waits until the store is streaming; `done` settles when the run stops streaming. */
async function startStreaming(ctx: ReturnType<typeof setup>) {
  const done = ctx.store.getState().start({ prompt: "What is the term?" });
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

    const done = store.getState().start({ prompt: "What is the term?" });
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
        prompt: "What is the term?",
        sourceIds: [],
        snapshot: await ctx.document.captureSnapshot(),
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

  it("rejects start while active", async () => {
    const ctx = setup();
    const { store, api, feed } = ctx;
    const creating = deferred<{ runId: string }>();
    api.createRun.mockImplementationOnce(() => creating.promise);

    const done = store.getState().start({ prompt: "first" });
    expect(store.getState().status).toBe("starting");
    expect(() => store.getState().start({ prompt: "second" })).toThrow("run already active");

    creating.resolve({ runId: RUN_ID });
    await settle();
    expect(store.getState().status).toBe("streaming");
    expect(() => store.getState().start({ prompt: "second" })).toThrow("run already active");

    feed().push([1, completed]);
    await done;
    expect(api.createRun).toHaveBeenCalledTimes(1);
  });

  it("start captures the snapshot and sends it with the agent id", async () => {
    const ctx = setup({ document: createFakeWordDocument(northwindMsa) });
    ctx.document.setSelection(["nw-payment"]);
    const capture = vi.spyOn(ctx.document, "captureSnapshot");

    void ctx.store.getState().start({ prompt: "Conform", agentId: "term-sheet-conformer" });
    await settle();

    expect(capture).toHaveBeenCalledTimes(1);
    expect(ctx.api.createRun).toHaveBeenCalledWith(
      expect.objectContaining({
        prompt: "Conform",
        agentId: "term-sheet-conformer",
        sourceIds: [],
        snapshot: expect.objectContaining({ kind: "word", selectedPids: ["nw-payment"] }) as unknown,
      }),
      expect.anything(),
    );
    const sent = ctx.api.createRun.mock.calls[0]?.[0];
    expect(sent?.snapshot.paragraphs).toHaveLength(northwindMsa.paragraphs.length);
  });

  it("citation ordinals come from the snapshot", async () => {
    const ctx = setup({ document: createFakeWordDocument(northwindMsa) });
    const paymentOrdinal = northwindMsa.paragraphs.findIndex((p) => p.pid === "nw-payment");
    expect(paymentOrdinal).toBeGreaterThan(0);
    const { done } = await startStreaming(ctx);
    // The document changes after the capture: the chip still numbers the paragraph as the agent read it.
    ctx.document.deleteParagraph("nw-01");

    ctx.feed().push(
      [1, citation("c1", "nw-payment", "Customer shall pay")],
      [2, citation("c2", "nowhere", "Invented")],
      [3, completed],
    );
    await done;

    expect(ctx.store.getState().ordinals).toEqual({ "nw-payment": paymentOrdinal });
  });

  it("a new run after the previous one ends starts fresh", async () => {
    const ctx = setup();
    const { store, feed } = ctx;
    const { done: first } = await startStreaming(ctx);
    feed("run-1").push([1, delta("one")], [2, citation("c1", "nda-05", "means")]);
    await settle();
    expect(store.getState().ordinals).toEqual({ "nda-05": 4 });
    feed("run-1").push([3, failed("provider_error", "corr-1")]);
    await first;

    const second = store.getState().start({ prompt: "again" });
    const fresh = store.getState();
    expect(fresh).toMatchObject({ status: "starting", answer: "", citations: [], ordinals: {}, steps: [], lastEventId: 0 });
    expect(fresh.error).toBeUndefined();
    expect(fresh.runId).toBeUndefined();

    await settle();
    feed("run-2").push([1, delta("two")], [2, completed]);
    await second;
    expect(store.getState()).toMatchObject({ runId: "run-2", status: "completed", answer: "two", lastEventId: 2 });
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

  it("Stop during snapshot capture sends nothing and ends the run cancelled", async () => {
    const ctx = setup();
    const { store, api, document } = ctx;
    const capturing = deferred<Awaited<ReturnType<FakeWordDocument["captureSnapshot"]>>>();
    vi.spyOn(document, "captureSnapshot").mockImplementationOnce(() => capturing.promise);

    const done = store.getState().start({ prompt: "first" });
    await store.getState().cancel();
    expect(store.getState().status).toBe("starting");
    capturing.resolve(await createFakeWordDocument(mutualNda).captureSnapshot());
    await done;

    expect(api.createRun).not.toHaveBeenCalled();
    expect(api.cancelRun).not.toHaveBeenCalled();
    expect(api.streamEvents).not.toHaveBeenCalled();
    expect(store.getState()).toMatchObject({ status: "cancelled", runId: undefined });
    expect(store.getState().error).toBeUndefined();
  });

  it("cancel after the snapshot is sent but before the run is created cancels it once it is", async () => {
    const ctx = setup();
    const { store, api, feed } = ctx;
    const creating = deferred<{ runId: string }>();
    api.createRun.mockImplementationOnce(() => creating.promise);

    const done = store.getState().start({ prompt: "first" });
    await settle();
    expect(api.createRun).toHaveBeenCalledTimes(1);
    await store.getState().cancel();
    expect(api.cancelRun).not.toHaveBeenCalled();

    creating.resolve({ runId: RUN_ID });
    await settle();
    expect(api.cancelRun).toHaveBeenCalledWith(RUN_ID);

    feed().push([1, cancelled]);
    await done;
    expect(store.getState().status).toBe("cancelled");
  });

  it("a failed cancel sets an error and the run keeps streaming", async () => {
    const ctx = setup();
    const { store, api, feed } = ctx;
    const cancelling = deferred();
    api.cancelRun.mockImplementationOnce(() => cancelling.promise);
    const { done } = await startStreaming(ctx);

    const cancel = store.getState().cancel();
    cancelling.reject(
      new CounselError({
        kind: "api",
        userMessageKey: "run.failed.server_error",
        debug: { status: 500, code: "server_error", correlationId: "corr-cancel" },
      }),
    );
    await cancel;
    feed().push([1, delta("more")]);
    await settle();

    expect(store.getState().status).toBe("streaming");
    expect(store.getState().error).toEqual({ key: "run.failed.generic", correlationId: "corr-cancel" });

    feed().push([2, completed]);
    await done;
    expect(store.getState()).toMatchObject({ status: "completed", answer: "more" });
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

  it("run.failed provider_error sets error key run.failed.provider_error with correlationId", async () => {
    const ctx = setup();
    const { done } = await startStreaming(ctx);

    ctx.feed().push([1, delta("Partial answer")], [2, failed("provider_error", "corr-1")]);
    await done;

    expect(ctx.store.getState()).toMatchObject({
      status: "failed",
      answer: "Partial answer",
      error: { key: "run.failed.provider_error", correlationId: "corr-1" },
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

    await ctx.store.getState().start({ prompt: "What is the term?" });

    expect(ctx.store.getState()).toMatchObject({
      status: "failed",
      serviceLost: false,
      error: { key: "run.failed.generic", correlationId: "corr-3" },
    });
    expect(ctx.api.streamEvents).not.toHaveBeenCalled();
  });

  it.each([
    [413, "payload_too_large"],
    [400, "protocol_error"],
  ] as const)("a snapshot the service rejects (%i %s) fails the run with the generic message", async (status, code) => {
    const ctx = setup();
    ctx.api.createRun.mockRejectedValueOnce(
      new CounselError({
        kind: "api",
        userMessageKey: `run.failed.${code}`,
        debug: { status, code, correlationId: "corr-big" },
      }),
    );

    await ctx.store.getState().start({ prompt: "Review this" });

    expect(ctx.store.getState()).toMatchObject({
      status: "failed",
      serviceLost: false,
      error: { key: "run.failed.generic", correlationId: "corr-big" },
    });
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

    await ctx.store.getState().start({ prompt: "What is the term?" });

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
    await ctx.store.getState().start({ prompt: "What is the term?" });
    expect(ctx.store.getState().serviceLost).toBe(true);

    void ctx.store.getState().start({ prompt: "Again?" });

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

  it("a failed snapshot capture fails the run with its message key and sends nothing", async () => {
    const ctx = setup();
    vi.spyOn(ctx.document, "captureSnapshot").mockRejectedValueOnce(
      new CounselError({ kind: "office", userMessageKey: "office.generic", officeCode: "GeneralException" }),
    );

    await ctx.store.getState().start({ prompt: "What is the term?" });

    expect(ctx.store.getState()).toMatchObject({ status: "failed", error: { key: "office.generic" } });
    expect(ctx.api.createRun).not.toHaveBeenCalled();
  });

  it("dispose while the snapshot is being captured never creates the run", async () => {
    const ctx = setup();
    const capturing = deferred<Awaited<ReturnType<FakeWordDocument["captureSnapshot"]>>>();
    vi.spyOn(ctx.document, "captureSnapshot").mockImplementationOnce(() => capturing.promise);

    const done = ctx.store.getState().start({ prompt: "What is the term?" });
    ctx.store.getState().dispose();
    capturing.resolve(await createFakeWordDocument(mutualNda).captureSnapshot());
    await done;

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

    const done = ctx.store.getState().start({ prompt: "What is the term?" });
    await settle();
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
