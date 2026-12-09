import { CounselError, createFakeWordDocument, northwindMsa, type FakeWordDocument } from "@counsel/office-gateway";
import type { ApiErrorCode, RunEvent } from "@counsel/shared";
import { describe, expect, it, vi } from "vitest";
import { createApiClient } from "../src/api/apiClient";
import type { RunnerSettings } from "../src/settings/settingsStore";
import { t } from "../src/strings/t";
import { DOC_KEY_SETTING } from "../src/thread/docKey";
import { createSuggestionActions } from "../src/thread/suggestionActions";
import { canStartNewThread, openQuestions, type RunStatus } from "../src/thread/threadStore";
import {
  askingStep,
  cancelled,
  citation,
  completed,
  conformer,
  deferred,
  delta,
  liabilitySuggestion,
  ordinalOf,
  paymentSuggestion,
  questionEvent,
  savedRun,
  savedThread,
  settle,
  setupThread,
  sourceOf,
  suggestionEvent,
  termSheetOptions,
  termSheetV2,
  termSheetV3,
  THREAD_ID,
} from "./threadHarness";

const RUN_ID = "run-1";

const started: RunEvent = { type: "run.started", runId: RUN_ID, provider: "mock" };
const failed = (code: ApiErrorCode, correlationId: string): RunEvent => ({
  type: "run.failed",
  error: { code, message: "Server-side detail", correlationId },
});

type Ctx = ReturnType<typeof setupThread>;

/** Sends a prompt and waits until its run is streaming; `done` settles when the run stops streaming. */
async function startStreaming(ctx: Ctx, prompt = "What is the term?") {
  const done = ctx.store.getState().send({ prompt });
  await settle();
  expect(ctx.run().status).toBe("streaming");
  return { done };
}

const snapshotOf = (doc: FakeWordDocument) => doc.captureSnapshot();

describe("thread store", () => {
  it("happy run: starting → streaming → completed; answer concatenates deltas; citations collected", async () => {
    const ctx = setupThread({ scenario: "happy" });
    const { store, api, feed } = ctx;
    const statuses: RunStatus[] = [];
    store.subscribe((state) => {
      const status = state.runs[0]?.status;
      if (status !== undefined && status !== statuses.at(-1)) statuses.push(status);
    });
    expect(store.getState()).toMatchObject({ runs: [], active: false, serviceLost: false });

    const done = store.getState().send({ prompt: "What is the term?" });
    expect(ctx.run()).toMatchObject({ prompt: "What is the term?", status: "starting" });
    expect(store.getState().active).toBe(true);
    await settle();
    feed().push(
      [1, started],
      [2, { type: "agent.step", stepId: "read", kind: "tool", label: "Reading clauses", status: "started" }],
      [3, delta("The term is ")],
      [4, citation("c1", "nw-13", "three (3) years")],
      [5, delta("three years.")],
      [6, { type: "agent.step", stepId: "read", kind: "tool", label: "Reading clauses", status: "done" }],
      [7, completed],
    );
    await done;

    expect(statuses).toEqual(["starting", "streaming", "completed"]);
    expect(store.getState().active).toBe(false);
    const run = ctx.run();
    expect(run.runId).toBe(RUN_ID);
    expect(run.answer).toBe("The term is three years.");
    expect(run.citations).toEqual([{ citationId: "c1", pid: "nw-13", quote: "three (3) years" }]);
    expect(run.steps).toEqual([{ stepId: "read", kind: "tool", label: "Reading clauses", status: "done" }]);
    expect(run.suggestions).toEqual([]);
    expect(run.error).toBeUndefined();
    expect(api.createRun).toHaveBeenCalledWith(
      {
        docKey: ctx.host.settings.get(DOC_KEY_SETTING),
        prompt: "What is the term?",
        sourceIds: [],
        snapshot: await snapshotOf(ctx.document),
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

  it("send captures the snapshot and posts it with the agent id", async () => {
    const ctx = setupThread();
    ctx.document.setSelection(["nw-payment"]);
    const capture = vi.spyOn(ctx.document, "captureSnapshot");

    void ctx.store.getState().send({ prompt: "Conform", agent: conformer });
    await settle();

    expect(capture).toHaveBeenCalledTimes(1);
    expect(ctx.run().agent).toEqual(conformer);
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
    expect(sent).not.toHaveProperty("matterId");
    expect(ctx.run().sources).toEqual([]);
  });

  it("send posts the sources' ids and the matter; the run keeps its sources", async () => {
    const ctx = setupThread();
    const sources = [sourceOf(termSheetV3), sourceOf(termSheetV2)];

    void ctx.store.getState().send({ prompt: "Conform", agent: conformer, sources, matterId: "northwind" });
    await settle();

    expect(ctx.run().sources).toEqual(sources);
    expect(ctx.api.createRun).toHaveBeenCalledWith(
      expect.objectContaining({
        agentId: "term-sheet-conformer",
        sourceIds: ["northwind-term-sheet-v3", "northwind-term-sheet-v2"],
        matterId: "northwind",
      }),
      expect.anything(),
    );
  });

  it("suggestion events land in the run as pending items", async () => {
    const ctx = setupThread();
    const { done } = await startStreaming(ctx, "Conform");

    ctx.feed().push(
      [1, suggestionEvent(paymentSuggestion)],
      [2, suggestionEvent(liabilitySuggestion)],
      // The same suggestion twice is kept once.
      [3, suggestionEvent(paymentSuggestion)],
      [4, completed],
    );
    await done;

    expect(ctx.run().suggestions).toEqual([
      { suggestion: paymentSuggestion, status: "pending" },
      { suggestion: liabilitySuggestion, status: "pending" },
    ]);
  });

  it("a follow-up keeps earlier runs; send throws while active", async () => {
    const ctx = setupThread();
    const { store, feed } = ctx;
    const { done: first } = await startStreaming(ctx, "first");
    expect(() => store.getState().send({ prompt: "too soon" })).toThrow("run already active");
    feed("run-1").push([1, delta("one")], [2, suggestionEvent(paymentSuggestion)], [3, completed]);
    await first;

    const second = store.getState().send({ prompt: "second" });
    expect(store.getState().runs.map((r) => [r.prompt, r.status])).toEqual([
      ["first", "completed"],
      ["second", "starting"],
    ]);
    const fresh = ctx.run();
    expect(fresh).toMatchObject({
      answer: "",
      citations: [],
      ordinals: {},
      steps: [],
      suggestions: [],
      questions: [],
    });
    expect(fresh.runId).toBeUndefined();
    expect(fresh.localId).not.toBe(ctx.run(0).localId);

    await settle();
    feed("run-2").push([1, delta("two")], [2, completed]);
    await second;
    expect(ctx.run(0)).toMatchObject({ runId: "run-1", answer: "one", status: "completed" });
    expect(ctx.run(0).suggestions).toHaveLength(1);
    expect(ctx.run(1)).toMatchObject({ runId: "run-2", answer: "two", status: "completed" });
  });

  it("send throws while the run is being created and while it streams", async () => {
    const ctx = setupThread();
    const { store, api, feed } = ctx;
    const creating = deferred<{ runId: string }>();
    api.createRun.mockImplementationOnce(() => creating.promise);

    const done = store.getState().send({ prompt: "first" });
    expect(() => store.getState().send({ prompt: "second" })).toThrow("run already active");

    creating.resolve({ runId: RUN_ID });
    await settle();
    expect(ctx.run().status).toBe("streaming");
    expect(() => store.getState().send({ prompt: "second" })).toThrow("run already active");

    feed().push([1, completed]);
    await done;
    expect(api.createRun).toHaveBeenCalledTimes(1);
    expect(store.getState().runs).toHaveLength(1);
  });

  it("newThread clears the runs, and does nothing while a run is active", async () => {
    const ctx = setupThread();
    const { done } = await startStreaming(ctx);

    ctx.store.getState().newThread();
    expect(ctx.store.getState().runs).toHaveLength(1);

    ctx.feed().push([1, completed]);
    await done;
    ctx.store.getState().newThread();
    expect(ctx.store.getState()).toMatchObject({ runs: [], active: false });
  });

  it("New thread waits while any suggestion is applying", async () => {
    const ctx = setupThread();
    const { done } = await startStreaming(ctx);
    ctx.feed().push([1, suggestionEvent(paymentSuggestion)], [2, completed]);
    await done;
    expect(canStartNewThread(ctx.store.getState())).toBe(true);

    ctx.store.getState().patchSuggestion(ctx.run().localId, "r-s1", { status: "applying" });
    expect(canStartNewThread(ctx.store.getState())).toBe(false);
    ctx.store.getState().newThread();
    expect(ctx.store.getState().runs).toHaveLength(1);

    ctx.store.getState().patchSuggestion(ctx.run().localId, "r-s1", { status: "applied" });
    expect(canStartNewThread(ctx.store.getState())).toBe(true);
    ctx.store.getState().newThread();
    expect(ctx.store.getState().runs).toHaveLength(0);
  });

  it("patchSuggestion patches one item of one run", async () => {
    const ctx = setupThread();
    const { done } = await startStreaming(ctx);
    ctx.feed().push([1, suggestionEvent(paymentSuggestion)], [2, suggestionEvent(liabilitySuggestion)], [3, completed]);
    await done;

    ctx.store.getState().patchSuggestion(ctx.run().localId, "r-s3", { status: "discarded" });

    expect(ctx.run().suggestions.map((item) => item.status)).toEqual(["pending", "discarded"]);
  });

  it("appends answer deltas once per animation frame", async () => {
    const ctx = setupThread();
    const { feed, frames } = ctx;
    const { done } = await startStreaming(ctx);

    feed().push([1, delta("a")], [2, delta("b")]);
    await settle();
    expect(ctx.run().answer).toBe("");
    expect(frames.pending).toBe(1);

    frames.runFrame();
    expect(ctx.run().answer).toBe("ab");

    feed().push([3, delta("c")], [4, completed]);
    await done;
    // The terminal event flushes the buffer without waiting for a frame.
    expect(ctx.run().answer).toBe("abc");
  });

  it("ignores events at or below the last event id", async () => {
    const ctx = setupThread();
    const { done } = await startStreaming(ctx);

    ctx.feed().push([1, started], [2, delta("Hello")], [2, delta("Hello")], [1, delta("Hello")], [3, completed]);
    await done;

    expect(ctx.run().answer).toBe("Hello");
  });

  it("citation ordinals come from the snapshot", async () => {
    const ctx = setupThread();
    const paymentOrdinal = ordinalOf("nw-payment");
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

    expect(ctx.run().ordinals).toEqual({ "nw-payment": paymentOrdinal });
  });

  it("cancel calls cancelRun; the status becomes cancelled when run.cancelled arrives", async () => {
    const ctx = setupThread();
    const { store, api, feed } = ctx;
    const { done } = await startStreaming(ctx);

    await store.getState().cancel();
    expect(api.cancelRun).toHaveBeenCalledWith(RUN_ID);
    expect(ctx.run().status).toBe("streaming");
    expect(store.getState().active).toBe(true);

    feed().push([1, delta("partial")], [2, cancelled]);
    await done;
    expect(ctx.run()).toMatchObject({ status: "cancelled", answer: "partial" });
    expect(store.getState().active).toBe(false);
  });

  it("Stop during snapshot capture sends nothing and ends the run cancelled", async () => {
    const ctx = setupThread();
    const { store, api, document } = ctx;
    const capturing = deferred<Awaited<ReturnType<FakeWordDocument["captureSnapshot"]>>>();
    vi.spyOn(document, "captureSnapshot").mockImplementationOnce(() => capturing.promise);

    const done = store.getState().send({ prompt: "first" });
    await store.getState().cancel();
    expect(ctx.run().status).toBe("starting");
    capturing.resolve(await snapshotOf(createFakeWordDocument(northwindMsa)));
    await done;

    expect(api.createRun).not.toHaveBeenCalled();
    expect(api.cancelRun).not.toHaveBeenCalled();
    expect(api.streamEvents).not.toHaveBeenCalled();
    expect(ctx.run().status).toBe("cancelled");
    expect(ctx.run().runId).toBeUndefined();
    expect(ctx.run().error).toBeUndefined();
    expect(store.getState().active).toBe(false);
  });

  it("cancel after the snapshot is sent but before the run is created cancels it once it is", async () => {
    const ctx = setupThread();
    const { store, api, feed } = ctx;
    const creating = deferred<{ runId: string }>();
    api.createRun.mockImplementationOnce(() => creating.promise);

    const done = store.getState().send({ prompt: "first" });
    await settle();
    expect(api.createRun).toHaveBeenCalledTimes(1);
    await store.getState().cancel();
    expect(api.cancelRun).not.toHaveBeenCalled();

    creating.resolve({ runId: RUN_ID });
    await settle();
    expect(api.cancelRun).toHaveBeenCalledWith(RUN_ID);

    feed().push([1, cancelled]);
    await done;
    expect(ctx.run().status).toBe("cancelled");
  });

  it("a failed cancel sets an error and the run keeps streaming", async () => {
    const ctx = setupThread();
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

    expect(ctx.run().status).toBe("streaming");
    expect(ctx.run().error).toEqual({ key: "run.failed.generic", correlationId: "corr-cancel" });

    feed().push([2, completed]);
    await done;
    expect(ctx.run()).toMatchObject({ status: "completed", answer: "more" });
  });

  it.each([
    ["completed", completed],
    ["cancelled", cancelled],
  ] as const)("a failed cancel's error clears when the run ends %s", async (status, terminal) => {
    const ctx = setupThread();
    const { store, api, feed } = ctx;
    api.cancelRun.mockRejectedValueOnce(
      new CounselError({ kind: "api", userMessageKey: "run.failed.server_error", debug: { correlationId: "corr-x" } }),
    );
    const { done } = await startStreaming(ctx);
    await store.getState().cancel();
    expect(ctx.run().error).toEqual({ key: "run.failed.generic", correlationId: "corr-x" });

    feed().push([1, terminal]);
    await done;

    expect(ctx.run().status).toBe(status);
    expect(ctx.run().error).toBeUndefined();
  });

  it("run.failed provider_error sets error key run.failed.provider_error with correlationId", async () => {
    const ctx = setupThread();
    const { done } = await startStreaming(ctx);

    ctx.feed().push([1, delta("Partial answer")], [2, failed("provider_error", "corr-1")]);
    await done;

    expect(ctx.run()).toMatchObject({
      status: "failed",
      answer: "Partial answer",
      error: { key: "run.failed.provider_error", correlationId: "corr-1" },
    });
    expect(ctx.store.getState().active).toBe(false);
  });

  it("run.failed with a code that has no string falls back to run.failed.generic", async () => {
    const ctx = setupThread();
    const { done } = await startStreaming(ctx);

    ctx.feed().push([1, failed("server_error", "corr-2")]);
    await done;

    expect(ctx.run().error).toEqual({ key: "run.failed.generic", correlationId: "corr-2" });
  });

  it.each([
    ["provider_unavailable", "Copilot isn't signed in on this machine. Sign in from Settings."],
    ["rate_limited", "Copilot is busy right now. Try again in a minute."],
    ["budget_exceeded", "Counsel read as much as it could. Select a section to go further."],
    ["unavailable", "Counsel couldn't reach Copilot. Check your connection and try again."],
    ["sign_in_renewed", "GitHub renewed Counsel's sign-in. Try again."],
    ["token_rejected", "GitHub refused GITHUB_TOKEN. Replace it in the service's settings."],
    [
      "forbidden",
      "This GitHub account can't use Copilot. Check its Copilot subscription or your organization's policy.",
    ],
    ["quota_exceeded", "You've reached your Copilot request limit. Try again later or check your Copilot plan."],
  ] as const)("a Copilot run that fails with %s says why", async (code, message) => {
    const ctx = setupThread({ runner: () => ({ provider: "copilot" }) });
    const { done } = await startStreaming(ctx);

    ctx.feed().push([1, failed(code, "corr-4")]);
    await done;

    expect(ctx.run().error).toEqual({ key: `run.failed.${code}`, correlationId: "corr-4" });
    expect(t(`run.failed.${code}`)).toBe(message);
  });

  it("a Mock run that fails with unavailable never mentions Copilot", async () => {
    const ctx = setupThread({ runner: () => ({ provider: "mock" }) });
    const { done } = await startStreaming(ctx);

    ctx.feed().push([1, failed("unavailable", "corr-6")]);
    await done;
    expect(ctx.run().error).toEqual({ key: "run.failed.generic", correlationId: "corr-6" });

    for (const code of ["sign_in_renewed", "token_rejected", "forbidden", "quota_exceeded"] as const) {
      const other = setupThread({ runner: () => ({ provider: "mock" }) });
      const streaming = await startStreaming(other);
      other.feed().push([1, failed(code, "corr-8")]);
      await streaming.done;
      expect(other.run().error).toEqual({ key: "run.failed.generic", correlationId: "corr-8" });
    }

    // Refused as it starts, too.
    ctx.api.createRun.mockRejectedValueOnce(
      new CounselError({
        kind: "api",
        userMessageKey: "run.failed.unavailable",
        debug: { status: 503, code: "unavailable", correlationId: "corr-7" },
      }),
    );
    await ctx.store.getState().send({ prompt: "And the renewal?" });
    expect(ctx.run()).toMatchObject({
      status: "failed",
      error: { key: "run.failed.generic", correlationId: "corr-7" },
    });
  });

  it("a Copilot run the service refuses signed out says so", async () => {
    const ctx = setupThread({ runner: () => ({ provider: "copilot" }) });
    ctx.api.createRun.mockRejectedValueOnce(
      new CounselError({
        kind: "api",
        userMessageKey: "run.failed.provider_unavailable",
        debug: { status: 400, code: "provider_unavailable", correlationId: "corr-5" },
      }),
    );

    await ctx.store.getState().send({ prompt: "What is the term?" });

    expect(ctx.run()).toMatchObject({
      status: "failed",
      error: { key: "run.failed.provider_unavailable", correlationId: "corr-5" },
    });
  });

  it("a failed cancel that can't reach the service doesn't blame Copilot", async () => {
    const ctx = setupThread({ runner: () => ({ provider: "copilot" }) });
    const { done } = await startStreaming(ctx);
    const unreachable = createApiClient({
      baseUrl: "/api/v1",
      token: "dev-token",
      fetchImpl: () => Promise.reject(new TypeError("Failed to fetch")),
    });
    ctx.api.cancelRun.mockImplementationOnce((runId) => unreachable.cancelRun(runId));

    await ctx.store.getState().cancel();

    expect(ctx.run()).toMatchObject({ status: "streaming", error: { key: "run.failed.generic" } });
    ctx.feed().push([1, completed]);
    await done;
  });

  it("each run asks for the runner chosen when it was sent", async () => {
    let runner: RunnerSettings = { provider: "copilot", model: "gpt-5" };
    const ctx = setupThread({ runner: () => runner });
    const sent = (n: number) => ctx.api.createRun.mock.calls[n]?.[0];

    const first = ctx.store.getState().send({ prompt: "What is the term?" });
    // Chosen while the run starts: it applies to the next one.
    runner = { provider: "mock", model: "gpt-5" };
    await settle();
    expect(sent(0)).toMatchObject({ provider: "copilot", model: "gpt-5" });
    ctx.feed("run-1").push([1, completed]);
    await first;

    // Only Copilot is sent a model.
    const second = ctx.store.getState().send({ prompt: "And the renewal?" });
    await settle();
    expect(sent(1)).toMatchObject({ provider: "mock" });
    expect(sent(1)).not.toHaveProperty("model");
    ctx.feed("run-2").push([1, completed]);
    await second;

    // Copilot's default model: none is sent.
    runner = { provider: "copilot" };
    const third = ctx.store.getState().send({ prompt: "And the notices?" });
    await settle();
    expect(sent(2)).toMatchObject({ provider: "copilot" });
    expect(sent(2)).not.toHaveProperty("model");
    ctx.feed("run-3").push([1, completed]);
    await third;
  });

  it("a createRun failure fails the run with its correlation id", async () => {
    const ctx = setupThread();
    ctx.api.createRun.mockRejectedValueOnce(
      new CounselError({
        kind: "api",
        userMessageKey: "run.failed.server_error",
        debug: { status: 500, code: "server_error", correlationId: "corr-3" },
      }),
    );

    await ctx.store.getState().send({ prompt: "What is the term?" });

    expect(ctx.run()).toMatchObject({ status: "failed", error: { key: "run.failed.generic", correlationId: "corr-3" } });
    expect(ctx.store.getState()).toMatchObject({ serviceLost: false, active: false });
    expect(ctx.api.streamEvents).not.toHaveBeenCalled();
  });

  it.each([
    [413, "payload_too_large"],
    [400, "protocol_error"],
  ] as const)("a snapshot the service rejects (%i %s) fails the run with the generic message", async (status, code) => {
    const ctx = setupThread();
    ctx.api.createRun.mockRejectedValueOnce(
      new CounselError({
        kind: "api",
        userMessageKey: `run.failed.${code}`,
        debug: { status, code, correlationId: "corr-big" },
      }),
    );

    await ctx.store.getState().send({ prompt: "Review this" });

    expect(ctx.run()).toMatchObject({
      status: "failed",
      error: { key: "run.failed.generic", correlationId: "corr-big" },
    });
    expect(ctx.store.getState().serviceLost).toBe(false);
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
    ["can't reach the agent", new CounselError({ kind: "network", userMessageKey: "run.failed.generic" })],
  ])("a createRun that %s fails the run as service lost", async (_, error) => {
    const ctx = setupThread();
    ctx.api.createRun.mockRejectedValueOnce(error);

    await ctx.store.getState().send({ prompt: "What is the term?" });

    expect(ctx.run()).toMatchObject({ status: "failed", error: { key: "run.serviceLost" } });
    expect(ctx.store.getState()).toMatchObject({ serviceLost: true, active: false });
  });

  it("a run the service stopped for shutting down fails as service lost", async () => {
    const ctx = setupThread({ runner: () => ({ provider: "copilot" }) });
    const { done } = await startStreaming(ctx);

    ctx.feed().push([1, delta("Part")], [2, failed("service_stopped", "corr-9")]);
    await done;

    expect(ctx.run()).toMatchObject({
      status: "failed",
      answer: "Part",
      error: { key: "run.serviceLost", correlationId: "corr-9" },
    });
    expect(ctx.store.getState()).toMatchObject({ serviceLost: true, active: false });
  });

  it("a stream that fails for good (network, after its reconnects) fails the run as service lost", async () => {
    const ctx = setupThread();
    const { done } = await startStreaming(ctx);

    ctx.feed().push([1, delta("Part")]);
    ctx.feed().fail(new CounselError({ kind: "network", userMessageKey: "run.failed.generic" }));
    await done;

    expect(ctx.run()).toMatchObject({ status: "failed", answer: "Part", error: { key: "run.serviceLost" } });
    expect(ctx.store.getState().serviceLost).toBe(true);
  });

  it("a new run clears service lost", async () => {
    const ctx = setupThread();
    ctx.api.createRun.mockRejectedValueOnce(
      new CounselError({ kind: "network", userMessageKey: "run.failed.generic" }),
    );
    await ctx.store.getState().send({ prompt: "What is the term?" });
    expect(ctx.store.getState().serviceLost).toBe(true);

    void ctx.store.getState().send({ prompt: "Again?" });

    expect(ctx.store.getState()).toMatchObject({ serviceLost: false, active: true });
    expect(ctx.run().status).toBe("starting");
    expect(ctx.run().error).toBeUndefined();
  });

  it("service lost outlasts New thread; serviceRestored clears it and keeps the runs", async () => {
    const ctx = setupThread();
    ctx.api.createRun.mockRejectedValueOnce(
      new CounselError({ kind: "network", userMessageKey: "run.failed.generic" }),
    );
    await ctx.store.getState().send({ prompt: "What is the term?" });
    expect(ctx.store.getState().serviceLost).toBe(true);

    ctx.store.getState().serviceRestored();
    expect(ctx.store.getState()).toMatchObject({ serviceLost: false, runs: [{ prompt: "What is the term?" }] });

    ctx.api.createRun.mockRejectedValueOnce(
      new CounselError({ kind: "network", userMessageKey: "run.failed.generic" }),
    );
    await ctx.store.getState().send({ prompt: "Again?" });
    ctx.store.getState().newThread();
    expect(ctx.store.getState()).toMatchObject({ runs: [], serviceLost: true });
  });

  it("a stream that ends without a terminal event fails the run", async () => {
    const ctx = setupThread();
    const { done } = await startStreaming(ctx);

    ctx.feed().push([1, delta("Part")]);
    ctx.feed().end();
    await done;

    expect(ctx.run()).toMatchObject({ status: "failed", answer: "Part", error: { key: "run.failed.generic" } });
  });

  it("a failed snapshot capture fails the run with its message key and sends nothing", async () => {
    const ctx = setupThread();
    vi.spyOn(ctx.document, "captureSnapshot").mockRejectedValueOnce(
      new CounselError({ kind: "office", userMessageKey: "office.generic", officeCode: "GeneralException" }),
    );

    await ctx.store.getState().send({ prompt: "What is the term?" });

    expect(ctx.run()).toMatchObject({ status: "failed", error: { key: "office.generic" } });
    expect(ctx.api.createRun).not.toHaveBeenCalled();
  });

  it("dispose while the snapshot is being captured never creates the run", async () => {
    const ctx = setupThread();
    const capturing = deferred<Awaited<ReturnType<FakeWordDocument["captureSnapshot"]>>>();
    vi.spyOn(ctx.document, "captureSnapshot").mockImplementationOnce(() => capturing.promise);

    const done = ctx.store.getState().send({ prompt: "What is the term?" });
    ctx.store.getState().dispose();
    capturing.resolve(await snapshotOf(createFakeWordDocument(northwindMsa)));
    await done;

    expect(ctx.api.createRun).not.toHaveBeenCalled();
  });

  it("stops consuming the stream when the run ends", async () => {
    const ctx = setupThread();
    const { done } = await startStreaming(ctx);
    expect(ctx.streamSignal().aborted).toBe(false);

    ctx.feed().push([1, completed], [2, delta("late")]);
    await done;

    expect(ctx.streamSignal().aborted).toBe(true);
    expect(ctx.run().answer).toBe("");
  });

  it("dispose while the run is being created never streams it", async () => {
    const ctx = setupThread();
    const creating = deferred<{ runId: string }>();
    ctx.api.createRun.mockImplementationOnce(() => creating.promise);

    const done = ctx.store.getState().send({ prompt: "What is the term?" });
    await settle();
    ctx.store.getState().dispose();
    creating.resolve({ runId: RUN_ID });
    await done;

    expect(ctx.api.streamEvents).not.toHaveBeenCalled();
    expect(ctx.run().runId).toBeUndefined();
  });

  it("dispose aborts the active stream", async () => {
    const ctx = setupThread();
    const { done } = await startStreaming(ctx);

    ctx.store.getState().dispose();
    await done;

    expect(ctx.streamSignal().aborted).toBe(true);
    expect(ctx.run().error).toBeUndefined();
  });
});

describe("saved threads", () => {
  const UUID = /^[0-9a-f]{8}-[0-9a-f]{4}-4[0-9a-f]{3}-[89ab][0-9a-f]{3}-[0-9a-f]{12}$/;
  const OTHER_THREAD = "7d1e4c2a-9b3f-4e8d-a6c5-1f2e3d4c5b6a";
  const DOCUMENT_URL = "https://contoso.sharepoint.com/sites/legal/Shared Documents/Northwind MSA.docx";

  /** Sends `prompt` and lets its run (the thread's nth) complete. */
  async function completeRun(ctx: Ctx, n: number, prompt = "What is the term?") {
    const done = ctx.store.getState().send({ prompt });
    await settle();
    ctx.feed(`run-${n}`).push([1, completed]);
    await done;
  }

  const createdWith = (ctx: Ctx) => ctx.api.createRun.mock.calls.map(([body]) => body);

  it("send passes the document key and, after the first run, the thread id", async () => {
    const ctx = setupThread();
    expect(ctx.store.getState().threadId).toBeUndefined();

    await completeRun(ctx, 1, "first");
    const docKey = ctx.host.settings.get(DOC_KEY_SETTING);
    expect(docKey).toMatch(UUID);
    expect(ctx.store.getState().threadId).toBe(THREAD_ID);
    await completeRun(ctx, 2, "second");

    const [first, second] = createdWith(ctx);
    expect(first).toMatchObject({ docKey, prompt: "first" });
    expect(first).not.toHaveProperty("threadId");
    expect(second).toMatchObject({ docKey, threadId: THREAD_ID, prompt: "second" });
  });

  it("a document key that can't be saved stays the same for every run", async () => {
    const ctx = setupThread();
    const set = vi.spyOn(ctx.host.settings, "set").mockRejectedValue(new Error("Document settings weren't saved"));

    await completeRun(ctx, 1);
    await completeRun(ctx, 2);

    const [first, second] = createdWith(ctx);
    expect(first?.docKey).toMatch(UUID);
    expect(second?.docKey).toBe(first?.docKey);
    expect(set).toHaveBeenCalledTimes(1);
  });

  it("a document key lookup that failed is tried again by the next run", async () => {
    const ctx = setupThread();
    vi.spyOn(ctx.host.settings, "get").mockImplementationOnce(() => {
      throw new Error("Document settings can't be read");
    });

    await ctx.store.getState().send({ prompt: "first" });
    expect(ctx.run()).toMatchObject({ status: "failed", error: { key: "run.failed.generic" } });
    expect(ctx.api.createRun).not.toHaveBeenCalled();

    await completeRun(ctx, 1, "second");
    const docKey = ctx.host.settings.get(DOC_KEY_SETTING);
    expect(docKey).toMatch(UUID);
    expect(createdWith(ctx)).toMatchObject([{ docKey, prompt: "second" }]);
  });

  it("a run sent into a thread that was deleted fails with its own message and keeps the thread", async () => {
    const ctx = setupThread();
    await completeRun(ctx, 1);
    ctx.api.createRun.mockRejectedValueOnce(
      new CounselError({
        kind: "api",
        userMessageKey: "run.failed.thread_not_found",
        message: "Counsel service error thread_not_found (404)",
        debug: { status: 404, code: "thread_not_found", correlationId: "corr-404" },
      }),
    );

    await ctx.store.getState().send({ prompt: "And the renewal?" });

    expect(ctx.run()).toMatchObject({
      status: "failed",
      error: { key: "run.failed.thread_not_found", correlationId: "corr-404" },
    });
    expect(t("run.failed.thread_not_found")).toBe(
      "This thread was deleted, so Counsel can't add to it. Start a new thread to continue.",
    );
    expect(ctx.store.getState()).toMatchObject({ threadId: THREAD_ID, serviceLost: false });
    expect(ctx.store.getState().runs).toHaveLength(2);
  });

  it("knownDocKey never makes a key: the saved one, else the document's URL, else none", async () => {
    const ctx = setupThread();
    const set = vi.spyOn(ctx.host.settings, "set");
    expect(await ctx.store.getState().knownDocKey()).toBeUndefined();

    ctx.host.documentUrl = DOCUMENT_URL;
    expect(await ctx.store.getState().knownDocKey()).toBe(DOCUMENT_URL);
    ctx.host.documentUrl = `https://contoso.sharepoint.com/${"folder/".repeat(30)}Northwind MSA.docx`;
    expect(await ctx.store.getState().knownDocKey()).toBeUndefined();
    expect(set).not.toHaveBeenCalled();
    expect(ctx.host.settings.get(DOC_KEY_SETTING)).toBeUndefined();

    set.mockRestore();
    await ctx.host.settings.set(DOC_KEY_SETTING, "saved-key");
    expect(await ctx.store.getState().knownDocKey()).toBe("saved-key");
  });

  it("knownDocKey is the key the runs used, even when the document holds another it couldn't save", async () => {
    const ctx = setupThread();
    ctx.host.documentUrl = DOCUMENT_URL;
    // As Office does: the new value stays in memory, but saving the document's settings fails.
    const save = ctx.host.settings.set.bind(ctx.host.settings);
    vi.spyOn(ctx.host.settings, "set").mockImplementation(async (key, value) => {
      await save(key, value);
      throw new Error("Document settings weren't saved");
    });

    await completeRun(ctx, 1);

    expect(createdWith(ctx)[0]?.docKey).toBe(DOCUMENT_URL);
    expect(ctx.host.settings.get(DOC_KEY_SETTING)).toMatch(UUID);
    expect(await ctx.store.getState().knownDocKey()).toBe(DOCUMENT_URL);
  });

  it("a reply without a thread id keeps the store's", async () => {
    const ctx = setupThread();
    await completeRun(ctx, 1);
    ctx.api.createRun.mockResolvedValueOnce({ runId: "run-2" });

    await completeRun(ctx, 2);

    expect(ctx.store.getState().threadId).toBe(THREAD_ID);
  });

  it("the thread title comes from the first run", async () => {
    const ctx = setupThread();
    const { store, feed } = ctx;
    expect(store.getState().title).toBeUndefined();

    const first = store.getState().send({ prompt: "Conform", agent: conformer });
    await settle();
    expect(store.getState().title).toBe("Term Sheet Conformer");
    feed("run-1").push([1, completed]);
    await first;
    await completeRun(ctx, 2, "And the renewal?");
    expect(store.getState().title).toBe("Term Sheet Conformer");

    // A run the service never created doesn't name the thread: the first one it creates does, as the service does.
    store.getState().newThread();
    expect(store.getState().title).toBeUndefined();
    ctx.api.createRun.mockRejectedValueOnce(new Error("refused"));
    await store.getState().send({ prompt: "Lost" });
    expect(store.getState().title).toBeUndefined();
    await completeRun(ctx, 3, "What is the term?\nAnd the renewal?");
    expect(store.getState().title).toBe("What is the term?");
  });

  it("open is ignored while a run is active", async () => {
    const ctx = setupThread();
    const thread = savedThread([savedRun({ prompt: "Saved prompt" })], { id: OTHER_THREAD, title: "Saved title" });
    const { done } = await startStreaming(ctx, "live");

    ctx.store.getState().open(thread, [conformer]);
    expect(ctx.store.getState().runs.map((run) => run.prompt)).toEqual(["live"]);
    expect(ctx.store.getState().threadId).toBe(THREAD_ID);

    ctx.feed().push([1, completed]);
    await done;
    ctx.store.getState().open(thread, [conformer]);
    expect(ctx.store.getState()).toMatchObject({ threadId: OTHER_THREAD, title: "Saved title", active: false });
    expect(ctx.store.getState().runs.map((run) => [run.prompt, run.agent?.id])).toEqual([
      ["Saved prompt", conformer.id],
    ]);
  });

  it("newThread clears the thread id", () => {
    const ctx = setupThread();
    ctx.store.getState().open(savedThread([savedRun()]), [conformer]);
    expect(ctx.store.getState()).toMatchObject({ threadId: THREAD_ID, title: "Term Sheet Conformer" });

    ctx.store.getState().newThread();

    expect(ctx.store.getState().runs).toEqual([]);
    expect(ctx.store.getState().threadId).toBeUndefined();
    expect(ctx.store.getState().title).toBeUndefined();
  });

  it("a run sent after open continues the saved thread", async () => {
    const ctx = setupThread();
    ctx.store.getState().open(savedThread([savedRun()], { id: OTHER_THREAD }), [conformer]);
    ctx.api.createRun.mockResolvedValueOnce({ runId: "run-1", threadId: OTHER_THREAD });

    await completeRun(ctx, 1, "And the renewal?");

    expect(createdWith(ctx)[0]).toMatchObject({ threadId: OTHER_THREAD });
    expect(ctx.store.getState().runs.map((run) => run.prompt)).toEqual([conformer.starterPrompt, "And the renewal?"]);
    expect(ctx.store.getState()).toMatchObject({ threadId: OTHER_THREAD, title: "Term Sheet Conformer" });
  });

  it("opening a saved thread restores records that reject", async () => {
    // A previous pane applied the conformer's payment change; the document was saved and reopened.
    const before = createFakeWordDocument(northwindMsa);
    const original = before.paragraphText("nw-payment");
    const { id: suggestionId, pid, baseText, ordinal, ops } = paymentSuggestion;
    const [result] = await before.apply([{ kind: "edit", suggestionId, pid, baseText, ordinal, ops, mode: "rebase" }]);
    if (result?.status !== "applied") throw new Error("The payment change wasn't applied");
    const reopened = createFakeWordDocument(northwindMsa, { state: before.state() });
    expect(reopened.paragraphText("nw-payment")).toContain("forty-five (45)");
    const { verified, record, appliedOps } = result;
    const thread = savedThread([
      savedRun({ suggestions: [{ suggestion: paymentSuggestion, status: "applied", verified, record, appliedOps }] }),
    ]);

    const ctx = setupThread({ document: reopened });
    ctx.store.getState().open(thread, [conformer]);
    const actions = createSuggestionActions({ store: ctx.store, host: ctx.host });
    await actions.rejectRun(ctx.run().localId);

    expect(ctx.run().suggestions.map((item) => item.status)).toEqual(["rejected"]);
    expect(ctx.run().rejectNotice).toBeUndefined();
    expect(reopened.paragraphText("nw-payment")).toBe(original);
    expect(reopened.trackedChanges("nw-payment")).toEqual([]);
    actions.dispose();
  });
});

/** The agent's error for a request it refused with `status` and `code`. */
const refusal = (status: number, code: string) =>
  new CounselError({
    kind: "api",
    userMessageKey: `run.failed.${code}`,
    debug: { status, code, correlationId: "corr-answer" },
  });

describe("clarifying questions", () => {
  const renewal = questionEvent("q2", {
    index: 2,
    total: 2,
    prompt: "How should renewal work?",
    options: [{ id: "annual", label: "Renews every year" }],
    allowFreeText: true,
  });

  /** A streaming run that has asked which term sheet to use (q1) and how renewal should work (q2). */
  async function asking() {
    const ctx = setupThread();
    const { done } = await startStreaming(ctx, "Conform");
    ctx.feed().push([1, askingStep(2)], [2, questionEvent("q1", { index: 1, total: 2 })], [3, renewal]);
    await settle();
    return { ...ctx, done, localId: ctx.run().localId };
  }

  const statusOf = (ctx: Awaited<ReturnType<typeof asking>>, questionId: string) =>
    ctx.run().questions.find((q) => q.questionId === questionId)?.status;

  it("a question event adds an open question to the run", async () => {
    const ctx = await asking();

    expect(ctx.run().questions).toEqual([
      {
        questionId: "q1",
        index: 1,
        total: 2,
        prompt: "Which term sheet should I use?",
        options: termSheetOptions,
        allowFreeText: false,
        status: "open",
      },
      {
        questionId: "q2",
        index: 2,
        total: 2,
        prompt: "How should renewal work?",
        options: [{ id: "annual", label: "Renews every year" }],
        allowFreeText: true,
        status: "open",
      },
    ]);
    expect(openQuestions(ctx.run()).map((q) => q.questionId)).toEqual(["q1", "q2"]);
    expect(ctx.run().steps).toEqual([
      { stepId: "ask-1", kind: "thinking", label: "Asking 2 clarifying questions", status: "started" },
    ]);
    expect(ctx.run().status).toBe("streaming");

    ctx.feed().push([4, completed]);
    await ctx.done;
  });

  it("answerQuestion posts the answer and marks it answered", async () => {
    const ctx = await asking();
    const posting = deferred();
    ctx.api.answerQuestion.mockReturnValueOnce(posting.promise);

    const answering = ctx.store.getState().answerQuestion(ctx.localId, "q1", { optionId: "v3" });
    expect(statusOf(ctx, "q1")).toBe("sending");
    expect(openQuestions(ctx.run()).map((q) => q.questionId)).toEqual(["q2"]);
    expect(ctx.api.answerQuestion).toHaveBeenCalledWith("run-1", { questionId: "q1", optionId: "v3" });

    // A second answer while the first is on its way sends nothing.
    await ctx.store.getState().answerQuestion(ctx.localId, "q1", { optionId: "v2" });
    expect(ctx.api.answerQuestion).toHaveBeenCalledTimes(1);

    posting.resolve();
    await answering;
    expect(ctx.run().questions[0]).toMatchObject({ status: "answered", answer: { optionId: "v3" } });
    expect(ctx.run().actionError).toBeUndefined();

    await ctx.store.getState().answerQuestion(ctx.localId, "q2", { text: "Only if both agree" });
    expect(ctx.api.answerQuestion).toHaveBeenLastCalledWith("run-1", { questionId: "q2", text: "Only if both agree" });
    expect(ctx.run().questions[1]).toMatchObject({ status: "answered", answer: { text: "Only if both agree" } });
    expect(openQuestions(ctx.run())).toEqual([]);
  });

  it.each([
    ["the service fails", refusal(500, "server_error")],
    ["the service refuses the answer (400)", refusal(400, "protocol_error")],
    ["the service can't be reached", new CounselError({ kind: "network", userMessageKey: "run.failed.generic" })],
  ])("a failed answer reopens the question and says so (%s)", async (_, error) => {
    const ctx = await asking();
    ctx.api.answerQuestion.mockRejectedValueOnce(error);

    await ctx.store.getState().answerQuestion(ctx.localId, "q1", { optionId: "v3" });

    expect(ctx.run().questions[0]?.status).toBe("open");
    expect(ctx.run().questions[0]?.answer).toBeUndefined();
    expect(ctx.run().actionError).toEqual({ key: "question.failed" });
    expect(ctx.run().status).toBe("streaming");

    // Trying again sends it and clears the error.
    await ctx.store.getState().answerQuestion(ctx.localId, "q1", { optionId: "v3" });
    expect(ctx.api.answerQuestion).toHaveBeenCalledTimes(2);
    expect(statusOf(ctx, "q1")).toBe("answered");
    expect(ctx.run().actionError).toBeUndefined();
  });

  it("an answer refused because the run ended leaves no open question", async () => {
    const ctx = await asking();
    const posting = deferred();
    ctx.api.answerQuestion.mockReturnValueOnce(posting.promise);

    const answering = ctx.store.getState().answerQuestion(ctx.localId, "q1", { optionId: "v3" });
    // The run is stopped while the answer is on its way.
    ctx.feed().push([4, cancelled]);
    await ctx.done;
    posting.reject(refusal(409, "run_finished"));
    await answering;

    expect(ctx.run().status).toBe("cancelled");
    expect(ctx.run().questions[0]).toMatchObject({ status: "answered", answer: { skipped: true } });
    expect(ctx.run().questions.some((q) => q.status === "sending")).toBe(false);
    expect(ctx.run().actionError).toBeUndefined();

    ctx.api.answerQuestion.mockRejectedValueOnce(refusal(409, "run_finished"));
    await ctx.store.getState().answerQuestion(ctx.localId, "q2", { text: "Annually" });
    expect(openQuestions(ctx.run())).toEqual([]);
    expect(ctx.run().actionError).toBeUndefined();
  });

  it("an answer the service already has (409, not open) counts as answered", async () => {
    const ctx = await asking();
    ctx.api.answerQuestion.mockRejectedValueOnce(refusal(409, "protocol_error"));

    await ctx.store.getState().answerQuestion(ctx.localId, "q1", { optionId: "v2" });

    expect(ctx.run().questions[0]).toMatchObject({ status: "answered", answer: { optionId: "v2" } });
    expect(ctx.run().actionError).toBeUndefined();
  });

  it("skipQuestions skips every open question", async () => {
    const ctx = await asking();

    await ctx.store.getState().skipQuestions(ctx.localId);

    expect(ctx.api.answerQuestion.mock.calls).toEqual([
      ["run-1", { questionId: "q1", skipped: true }],
      ["run-1", { questionId: "q2", skipped: true }],
    ]);
    expect(ctx.run().questions.map((q) => [q.status, q.answer])).toEqual([
      ["answered", { skipped: true }],
      ["answered", { skipped: true }],
    ]);

    // Nothing is left to skip.
    await ctx.store.getState().skipQuestions(ctx.localId);
    expect(ctx.api.answerQuestion).toHaveBeenCalledTimes(2);
  });

  it("questions replayed after a reconnect aren't duplicated", async () => {
    const ctx = await asking();
    await ctx.store.getState().answerQuestion(ctx.localId, "q1", { optionId: "v3" });

    ctx.feed().push([4, questionEvent("q1", { index: 1, total: 2 })], [5, renewal]);
    await settle();

    expect(ctx.run().questions.map((q) => [q.questionId, q.status])).toEqual([
      ["q1", "answered"],
      ["q2", "open"],
    ]);
  });
});
