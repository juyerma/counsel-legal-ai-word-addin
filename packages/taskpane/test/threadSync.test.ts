import { CounselError } from "@counsel/office-gateway";
import type { RunEvent, Suggestion } from "@counsel/shared";
import { describe, expect, it } from "vitest";
import { createSuggestionActions } from "../src/thread/suggestionActions";
import { createThreadSync, NOT_FOUND_RETRIES, NOT_FOUND_RETRY_MS } from "../src/thread/threadSync";
import {
  completed,
  conformer,
  deferred,
  liabilitySuggestion,
  paymentSuggestion,
  renewalFlag,
  savedRun,
  savedThread,
  settle,
  setupThread,
  suggestionEvent,
  THREAD_ID,
} from "./threadHarness";

const OTHER_THREAD = "7d1e4c2a-9b3f-4e8d-a6c5-1f2e3d4c5b6a";

/** The service's reply to a status for a suggestion it hasn't saved (yet). */
const notFound = () =>
  new CounselError({
    kind: "api",
    userMessageKey: "run.failed.protocol_error",
    message: "Counsel service error protocol_error (404)",
    debug: { status: 404, code: "protocol_error", correlationId: "corr-404" },
  });

const serverError = () =>
  new CounselError({
    kind: "api",
    userMessageKey: "run.failed.server_error",
    message: "Counsel service error server_error (500)",
    debug: { status: 500, code: "server_error", correlationId: "corr-500" },
  });

/** A thread store with its suggestion actions and the status sync; the sync's waits are recorded, not waited. */
function setupSync() {
  const ctx = setupThread();
  const waits: number[] = [];
  let wait: () => Promise<void> = () => Promise.resolve();
  const sync = createThreadSync({
    store: ctx.store,
    api: ctx.api,
    sleep: (ms) => {
      waits.push(ms);
      return wait();
    },
  });
  const actions = createSuggestionActions({ store: ctx.store, host: ctx.host });
  const posts = () => ctx.api.updateSuggestion.mock.calls;
  return {
    ...ctx,
    sync,
    actions,
    waits,
    posts,
    /** Makes the sync's next waits wait for `until`. */
    waitFor(until: Promise<void>) {
      wait = () => until;
    },
  };
}

type SyncCtx = ReturnType<typeof setupSync>;

/** Runs the conformer to completion with `suggestions`; returns the run's local id. */
async function runWith(ctx: SyncCtx, suggestions: Suggestion[]): Promise<string> {
  const done = ctx.store.getState().send({ prompt: "Conform", agent: conformer });
  await settle();
  ctx.feed(`run-${ctx.store.getState().runs.length}`).push(
    ...suggestions.map((s, i): [number, RunEvent] => [i + 1, suggestionEvent(s)]),
    [suggestions.length + 1, completed],
  );
  await done;
  return ctx.run().localId;
}

const itemOf = (ctx: SyncCtx, id: string) => {
  const found = ctx.run().suggestions.find((item) => item.suggestion.id === id);
  if (found === undefined) throw new Error(`No suggestion ${id}`);
  return found;
};

describe("thread sync", () => {
  it("the sync posts a settled status once and never applying", async () => {
    const ctx = setupSync();
    const run = await runWith(ctx, [paymentSuggestion, liabilitySuggestion]);

    const applying = ctx.actions.apply(run, ["r-s1"]);
    expect(itemOf(ctx, "r-s1").status).toBe("applying");
    await applying;
    await settle();

    const { record, appliedOps } = itemOf(ctx, "r-s1");
    expect(record).toBeDefined();
    expect(ctx.posts()).toEqual([[THREAD_ID, "r-s1", { status: "applied", verified: true, record, appliedOps }]]);

    // Other changes post only what changed.
    ctx.actions.discard(run, "r-s3");
    await settle();
    expect(ctx.posts()).toEqual([
      [THREAD_ID, "r-s1", { status: "applied", verified: true, record, appliedOps }],
      [THREAD_ID, "r-s3", { status: "discarded" }],
    ]);

    await ctx.actions.rejectRun(run);
    await settle();
    expect(ctx.posts().at(-1)).toEqual([THREAD_ID, "r-s1", { status: "rejected", verified: true, record, appliedOps }]);
    expect(ctx.posts()).toHaveLength(3);
    ctx.actions.dispose();
    ctx.sync.dispose();
  });

  it("the sync doesn't post arrivals or restored values", async () => {
    const ctx = setupSync();
    await runWith(ctx, [paymentSuggestion, renewalFlag]);
    await settle();
    expect(ctx.posts()).toEqual([]);

    ctx.store.getState().newThread();
    const thread = savedThread(
      [
        savedRun({
          suggestions: [
            { suggestion: paymentSuggestion, status: "discarded" },
            { suggestion: renewalFlag, status: "conflict" },
          ],
        }),
      ],
      { id: OTHER_THREAD },
    );
    ctx.store.getState().open(thread, [conformer]);
    await settle();
    expect(ctx.posts()).toEqual([]);

    ctx.actions.undoDiscard(ctx.run().localId, "r-s1");
    await settle();
    expect(ctx.posts()).toEqual([[OTHER_THREAD, "r-s1", { status: "pending" }]]);
    ctx.actions.dispose();
    ctx.sync.dispose();
  });

  it("nothing is posted without a saved thread", async () => {
    const ctx = setupSync();
    ctx.api.createRun.mockResolvedValueOnce({ runId: "run-1" });
    const run = await runWith(ctx, [paymentSuggestion]);
    expect(ctx.store.getState().threadId).toBeUndefined();

    ctx.actions.discard(run, "r-s1");
    await settle();

    expect(ctx.posts()).toEqual([]);
    ctx.actions.dispose();
    ctx.sync.dispose();
  });

  it("one request per suggestion at a time; the latest view wins", async () => {
    const ctx = setupSync();
    const run = await runWith(ctx, [paymentSuggestion, renewalFlag]);
    const first = deferred();
    ctx.api.updateSuggestion.mockImplementationOnce(() => first.promise);

    ctx.actions.discard(run, "r-s1");
    ctx.actions.undoDiscard(run, "r-s1");
    ctx.actions.discard(run, "r-s1");
    ctx.actions.undoDiscard(run, "r-s1");
    // Another suggestion doesn't wait for this one.
    ctx.actions.discard(run, "r-s2");
    await settle();
    expect(ctx.posts()).toEqual([
      [THREAD_ID, "r-s1", { status: "discarded" }],
      [THREAD_ID, "r-s2", { status: "discarded" }],
    ]);

    first.resolve();
    await settle();
    expect(ctx.posts()).toEqual([
      [THREAD_ID, "r-s1", { status: "discarded" }],
      [THREAD_ID, "r-s2", { status: "discarded" }],
      [THREAD_ID, "r-s1", { status: "pending" }],
    ]);
    ctx.actions.dispose();
    ctx.sync.dispose();
  });

  it("a failed post is dropped; the next change sends the full view again", async () => {
    const ctx = setupSync();
    const run = await runWith(ctx, [paymentSuggestion]);
    ctx.api.updateSuggestion.mockRejectedValueOnce(serverError());

    await ctx.actions.apply(run, ["r-s1"]);
    await settle();
    expect(ctx.posts()).toHaveLength(1);
    expect(ctx.waits).toEqual([]);

    await ctx.actions.rejectRun(run);
    await settle();
    const { record, appliedOps } = itemOf(ctx, "r-s1");
    expect(ctx.posts()).toHaveLength(2);
    expect(ctx.posts()[1]).toEqual([THREAD_ID, "r-s1", { status: "rejected", verified: true, record, appliedOps }]);
    ctx.actions.dispose();
    ctx.sync.dispose();
  });

  it(`a 404 is tried again ${NOT_FOUND_RETRIES} times, ${NOT_FOUND_RETRY_MS} ms apart, then dropped`, async () => {
    const ctx = setupSync();
    const run = await runWith(ctx, [paymentSuggestion, renewalFlag]);
    expect([NOT_FOUND_RETRIES, NOT_FOUND_RETRY_MS]).toEqual([3, 250]);

    // The service saves the suggestion before the third try.
    ctx.api.updateSuggestion.mockRejectedValueOnce(notFound()).mockRejectedValueOnce(notFound());
    ctx.actions.discard(run, "r-s1");
    await settle();
    expect(ctx.posts()).toEqual([
      [THREAD_ID, "r-s1", { status: "discarded" }],
      [THREAD_ID, "r-s1", { status: "discarded" }],
      [THREAD_ID, "r-s1", { status: "discarded" }],
    ]);
    expect(ctx.waits).toEqual([250, 250]);

    // It never is: four tries, then the status is dropped.
    ctx.api.updateSuggestion.mockClear();
    ctx.waits.length = 0;
    ctx.api.updateSuggestion.mockRejectedValue(notFound());
    ctx.actions.discard(run, "r-s2");
    await settle();
    expect(ctx.posts()).toHaveLength(4);
    expect(ctx.waits).toEqual([250, 250, 250]);
    ctx.actions.dispose();
    ctx.sync.dispose();
  });

  it("a retry sends the latest view", async () => {
    const ctx = setupSync();
    const run = await runWith(ctx, [paymentSuggestion]);
    const waited = deferred();
    ctx.waitFor(waited.promise);
    ctx.api.updateSuggestion.mockRejectedValueOnce(notFound());

    ctx.actions.discard(run, "r-s1");
    await settle();
    expect(ctx.posts()).toEqual([[THREAD_ID, "r-s1", { status: "discarded" }]]);

    // The lawyer changes their mind while the sync waits to try again.
    ctx.actions.undoDiscard(run, "r-s1");
    waited.resolve();
    await settle();

    expect(ctx.posts()).toEqual([
      [THREAD_ID, "r-s1", { status: "discarded" }],
      [THREAD_ID, "r-s1", { status: "pending" }],
    ]);
    ctx.actions.dispose();
    ctx.sync.dispose();
  });

  it("dispose stops posting", async () => {
    const ctx = setupSync();
    const run = await runWith(ctx, [paymentSuggestion]);

    ctx.sync.dispose();
    ctx.actions.discard(run, "r-s1");
    await settle();

    expect(ctx.posts()).toEqual([]);
    ctx.actions.dispose();
  });
});
