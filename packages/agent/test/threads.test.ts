import { randomUUID } from "node:crypto";
import fs from "node:fs";
import path from "node:path";
import { Writable } from "node:stream";
import {
  ApiError,
  CreateRunResponse,
  Thread,
  ThreadsResponse,
  type RunEvent,
  type StartRunRequest,
  type Suggestion,
  type SuggestionStatusUpdate,
  type ThreadRunRecord,
} from "@counsel/shared";
import type { FastifyInstance, FastifyServerOptions } from "fastify";
import { afterEach, describe, expect, test, vi } from "vitest";
import { ZodError } from "zod";
import { buildApp } from "../src/app";
import { loadAgentCatalog } from "../src/catalog/agentCatalog";
import { loadConfig, packageDir } from "../src/config";
import { createMockRunner } from "../src/runner/mock/mockRunner";
import { MOCK_ERROR_MESSAGE } from "../src/runner/mock/pacing";
import { createRunnerRegistry } from "../src/runner/registry";
import { Run } from "../src/runs/run";
import { createSnapshotIndex } from "../src/runs/snapshotIndex";
import { recordRun } from "../src/threads/recorder";
import type { ThreadStore } from "../src/threads/threadStore";
import { testAuth } from "./helpers/githubAuth";
import { library, NO_DELAYS } from "./helpers/runHarness";
import { northwindLike, startRequest } from "./helpers/snapshots";
import { tempThreads, type TempThreads } from "./helpers/threads";

const TOKEN = "dGVzdC10b2tlbi10aGF0LWlzLTQzLWNoYXJzLWxvbmc";
const auth = { authorization: `Bearer ${TOKEN}` };
const catalog = loadAgentCatalog(path.join(packageDir, "agents"));
const snapshot = createSnapshotIndex(northwindLike);
const TERM_SHEET = "northwind-term-sheet-v3";

let app: FastifyInstance | undefined;
let threads: TempThreads | undefined;
const runs: Run[] = [];

afterEach(async () => {
  for (const run of runs.splice(0)) run.cancel();
  // Closing waits for the runs' last thread writes, so none lands after the directory is gone.
  await app?.close();
  app = undefined;
  threads?.remove();
  threads = undefined;
});

/** An app running the mock agents without delays, saving threads under a temporary directory. */
function makeApp(logger?: FastifyServerOptions["logger"]): FastifyInstance {
  threads = tempThreads();
  app = buildApp({
    config: loadConfig({}),
    token: TOKEN,
    auth: testAuth(),
    copilotModels: { list: () => Promise.resolve([]) },
    runners: createRunnerRegistry({ mock: createMockRunner(NO_DELAYS) }),
    catalog,
    library,
    threads: threads.store,
    logger,
  });
  return app;
}

function current(): FastifyInstance {
  if (app === undefined) throw new Error("no app");
  return app;
}

/** A logger stream that keeps every line written to it. */
function captureLogs(): { stream: Writable; text: () => string } {
  let text = "";
  const stream = new Writable({
    write(chunk: Buffer, _encoding, done) {
      text += chunk.toString();
      done();
    },
  });
  return { stream, text: () => text };
}

const request = (method: "GET" | "POST" | "DELETE", url: string, payload?: object) =>
  current().inject({ method, url, headers: auth, ...(payload === undefined ? {} : { payload }) });

async function startRun(
  overrides: Partial<StartRunRequest> = {},
  headers: Record<string, string> = {},
): Promise<{ runId: string; threadId: string }> {
  const res = await current().inject({
    method: "POST",
    url: "/v1/runs",
    headers: { ...auth, ...headers },
    payload: startRequest(overrides),
  });
  expect(res.statusCode).toBe(201);
  const { runId, threadId } = CreateRunResponse.parse(res.json());
  if (threadId === undefined) throw new Error("the run joined no thread");
  return { runId, threadId };
}

async function getThread(id: string): Promise<Thread> {
  const res = await request("GET", `/v1/threads/${id}`);
  expect(res.statusCode).toBe(200);
  return Thread.parse(res.json());
}

/** Run `runId` of thread `threadId` as saved, once `ready` holds for it (the recorder writes in the background). */
function savedRun(
  threadId: string,
  runId: string,
  ready: (run: ThreadRunRecord) => boolean,
): Promise<ThreadRunRecord> {
  return vi.waitFor(
    async () => {
      const run = (await getThread(threadId)).runs.find((candidate) => candidate.runId === runId);
      if (run === undefined || !ready(run)) throw new Error("not saved yet");
      return run;
    },
    { timeout: 3_000, interval: 10 },
  );
}

const finished = (run: ThreadRunRecord): boolean => run.status !== "running";

function expectApiError(res: { statusCode: number; json(): unknown }, status: number, code: string): ApiError {
  expect(res.statusCode).toBe(status);
  const body = ApiError.parse(res.json());
  expect(body.code).toBe(code);
  return body;
}

/** The saved view of `suggestion` after the pane applied it. */
function applied(suggestion: Suggestion): SuggestionStatusUpdate {
  const postText = suggestion.baseText.replace("thirty (30)", "forty-five (45)");
  return {
    status: "applied",
    verified: true,
    record: {
      kind: "text",
      suggestionId: suggestion.id,
      pid: suggestion.pid,
      fingerprints: [
        { type: "Deleted", text: "thirty (30)" },
        { type: "Added", text: "forty-five (45)" },
      ],
      commentIds: [],
      preText: suggestion.baseText,
      postText,
      keyCounts: { "Deleted:thirty (30)": 1, "Added:forty-five (45)": 1 },
    },
    appliedOps: suggestion.ops,
  };
}

describe("runs join threads", () => {
  test("the recorder folds steps, answer, citations with ordinals, questions, answers and suggestions", async () => {
    makeApp();
    const { runId, threadId } = await startRun({ agentId: "term-sheet-conformer", prompt: "Conform this" });
    await savedRun(threadId, runId, (run) => run.questions.length === 1);
    const answered = await request("POST", `/v1/runs/${runId}/answers`, {
      questionId: "source-1",
      optionId: TERM_SHEET,
    });
    expect(answered.statusCode).toBe(202);

    const conformed = await savedRun(threadId, runId, finished);
    expect(conformed).toMatchObject({
      status: "completed",
      answer:
        "I compared this draft with Term Sheet v3.pdf. Each point is drafted below; nothing in the document has " +
        "changed yet.",
    });
    expect(conformed.steps).toEqual([
      { stepId: "ask-1", kind: "thinking", label: "Asking 1 clarifying question", status: "done" },
      { stepId: "source-1", kind: "tool", label: "Using Term Sheet v3.pdf", status: "done" },
      { stepId: "step-1", kind: "thinking", label: "Read the whole document · 12 paragraphs", status: "done" },
      { stepId: "step-2", kind: "thinking", label: "Compared with Term Sheet v3.pdf", status: "done" },
    ]);
    expect(conformed.questions).toEqual([
      {
        questionId: "source-1",
        index: 1,
        total: 1,
        prompt: "Which term sheet should I use?",
        options: [
          { id: TERM_SHEET, label: "Term Sheet v3" },
          { id: "northwind-term-sheet-v2", label: "Term Sheet v2" },
        ],
        allowFreeText: false,
        answer: { optionId: TERM_SHEET },
      },
    ]);
    expect(conformed.suggestions.map(({ suggestion, status }) => [suggestion.title, suggestion.runId, status])).toEqual(
      [
        ["Payment terms to Net 45", runId, "pending"],
        ["Renewal isn't in the term sheet", runId, "pending"],
        ["Cap liability at 12 months' fees", runId, "pending"],
      ],
    );

    const second = await startRun({ threadId, agentId: "key-terms-summary" });
    const summarized = await savedRun(threadId, second.runId, finished);
    expect(summarized.citations.map(({ pid, ordinal }) => [pid, ordinal])).toEqual([
      ["nw-02", 1],
      ["nw-13", 3],
      ["nw-renewal", 4],
      ["nw-16", 6],
      ["nw-payment", 7],
      ["nw-liability", 10],
    ]);
    expect(summarized.citations[0]).toEqual({
      citationId: `${second.runId}-c1`,
      pid: "nw-02",
      quote: "January 4, 2027",
      ordinal: 1,
    });
    expect((await getThread(threadId)).runs.map((run) => run.runId)).toEqual([runId, second.runId]);
  });

  test("a failed run is recorded with its error", async () => {
    makeApp();
    const { runId, threadId } = await startRun({}, { "x-mock-scenario": "error" });
    const failed = await savedRun(threadId, runId, finished);
    expect(failed).toMatchObject({
      status: "failed",
      error: { code: "provider_error", message: MOCK_ERROR_MESSAGE, correlationId: runId },
    });
    expect(failed.steps).toEqual([
      { stepId: "read", kind: "thinking", label: "Read the whole document · 12 paragraphs", status: "done" },
    ]);
  });

  test("a cancelled run is recorded as cancelled", async () => {
    makeApp();
    const { runId, threadId } = await startRun({}, { "x-mock-scenario": "slow" });
    expect((await request("POST", `/v1/runs/${runId}/cancel`)).statusCode).toBe(202);
    const cancelled = await savedRun(threadId, runId, finished);
    expect(cancelled).toMatchObject({ status: "cancelled", answer: "", steps: [] });
    expect(cancelled).not.toHaveProperty("error");
  });
});

describe("thread routes", () => {
  test("GET /v1/threads filters by docKey and agentId", async () => {
    makeApp();
    const first = await startRun({ docKey: "doc-1", agentId: "key-terms-summary" });
    const second = await startRun({ docKey: "doc-1" });
    const third = await startRun({ docKey: "doc-2", agentId: "key-terms-summary" });
    const list = async (query: string): Promise<string[]> => {
      const res = await request("GET", `/v1/threads${query}`);
      expect(res.statusCode).toBe(200);
      return ThreadsResponse.parse(res.json())
        .threads.map((thread) => thread.id)
        .sort();
    };
    const ids = (...started: { threadId: string }[]): string[] => started.map((run) => run.threadId).sort();

    expect(await list("")).toEqual(ids(first, second, third));
    expect(await list("?docKey=doc-1")).toEqual(ids(first, second));
    expect(await list("?agentId=key-terms-summary")).toEqual(ids(first, third));
    expect(await list("?docKey=doc-1&agentId=key-terms-summary")).toEqual(ids(first));
    expect(await list("?docKey=doc-3")).toEqual([]);
  });

  test("POST a suggestion status stores the record", async () => {
    makeApp();
    const { runId, threadId } = await startRun({ agentId: "term-sheet-conformer", sourceIds: [TERM_SHEET] });
    const [saved] = (await savedRun(threadId, runId, finished)).suggestions;
    if (saved === undefined) throw new Error("the run suggested nothing");
    const update = applied(saved.suggestion);

    const res = await request("POST", `/v1/threads/${threadId}/suggestions/${saved.suggestion.id}`, update);
    expect(res.statusCode).toBe(204);
    expect(res.body).toBe("");
    const [stored, ...others] = (await getThread(threadId)).runs[0]?.suggestions ?? [];
    expect(stored).toEqual({ suggestion: saved.suggestion, ...update });
    expect(others.map((other) => other.status)).toEqual(["pending", "pending"]);
  });

  test("POST a status for an unknown suggestion is 404", async () => {
    makeApp();
    const { threadId } = await startRun();
    const body = { status: "discarded" };
    const unknown = await request("POST", `/v1/threads/${threadId}/suggestions/nope`, body);
    expect(expectApiError(unknown, 404, "protocol_error").message).toBe("Unknown suggestion");
    expectApiError(await request("POST", `/v1/threads/${randomUUID()}/suggestions/s1`, body), 404, "thread_not_found");
    const url = `/v1/threads/${threadId}/suggestions/s1`;
    expectApiError(await request("POST", url, { status: "applying" }), 400, "protocol_error");
    expectApiError(await request("POST", url), 400, "protocol_error");
  });

  test("DELETE removes the file", async () => {
    makeApp();
    const { runId, threadId } = await startRun();
    await savedRun(threadId, runId, finished);
    const file = path.join(threads?.dir ?? "", `${threadId}.json`);
    expect(fs.existsSync(file)).toBe(true);

    const res = await request("DELETE", `/v1/threads/${threadId}`);
    expect(res.statusCode).toBe(204);
    expect(res.body).toBe("");
    expect(fs.existsSync(file)).toBe(false);
    expectApiError(await request("GET", `/v1/threads/${threadId}`), 404, "thread_not_found");
    expectApiError(await request("DELETE", `/v1/threads/${threadId}`), 404, "thread_not_found");
  });

  test("thread routes never log titles or prompts", async () => {
    const logs = captureLogs();
    makeApp({ stream: logs.stream });
    const { threadId } = await startRun({ prompt: "Confidential merger with Contoso", docKey: "doc-secret-key" });
    const { runId } = await startRun({
      threadId,
      agentId: "term-sheet-conformer",
      sourceIds: [TERM_SHEET],
      prompt: "Conform the Contoso draft",
    });
    const [saved] = (await savedRun(threadId, runId, finished)).suggestions;
    if (saved === undefined) throw new Error("the run suggested nothing");
    expect((await getThread(threadId)).title).toBe("Confidential merger with Contoso");

    const listed = await request("GET", "/v1/threads?docKey=doc-secret-key&agentId=term-sheet-conformer");
    expect(ThreadsResponse.parse(listed.json()).threads).toHaveLength(1);
    const url = `/v1/threads/${threadId}/suggestions/${saved.suggestion.id}`;
    expect((await request("POST", url, applied(saved.suggestion))).statusCode).toBe(204);
    expect((await request("POST", url, { status: "Contoso" })).statusCode).toBe(400);
    expect((await request("DELETE", `/v1/threads/${threadId}`)).statusCode).toBe(204);

    expect(logs.text()).toContain("/v1/threads");
    expect(logs.text()).toContain(threadId);
    expect(logs.text()).not.toMatch(/Confidential|Contoso|doc-secret-key|thirty|forty-five/);
  });
});

describe("recordRun", () => {
  const THREAD_ID = randomUUID();
  const completed: RunEvent = { type: "run.completed", stats: { toolCalls: 0, citations: 0, edits: 0, findings: 0 } };
  const reading = (status: "started" | "done"): RunEvent => ({
    type: "agent.step",
    stepId: "read",
    kind: "thinking",
    label: "Reading",
    status,
  });

  function newRun(): Run {
    const run = new Run({
      id: randomUUID(),
      provider: "mock",
      paneDisconnectMs: 60_000,
      onTerminal: () => undefined,
      log: { warn: () => undefined },
    });
    runs.push(run);
    return run;
  }

  function runRecord(runId: string): ThreadRunRecord {
    return {
      runId,
      startedAt: "2026-12-06T10:00:00.000Z",
      prompt: "Conform this",
      sources: [],
      status: "running",
      steps: [],
      answer: "",
      citations: [],
      questions: [],
      suggestions: [],
    };
  }

  /** A store whose only working method is `updateRun`. */
  function storeWith(updateRun: ThreadStore["updateRun"]): ThreadStore {
    const unexpected = (): never => {
      throw new Error("unexpected call");
    };
    return {
      create: unexpected,
      get: unexpected,
      list: unexpected,
      delete: unexpected,
      addRun: unexpected,
      updateRun,
      updateSuggestion: unexpected,
    };
  }

  test("writes are coalesced: one at a time, the latest state wins, and the terminal state is written", async () => {
    const run = newRun();
    let saved = runRecord(run.id);
    const writes: ThreadRunRecord[] = [];
    const releases: (() => void)[] = [];
    let inFlight = 0;
    let mostInFlight = 0;
    const updateRun = vi.fn<ThreadStore["updateRun"]>(async (_threadId, _runId, update) => {
      inFlight += 1;
      mostInFlight = Math.max(mostInFlight, inFlight);
      const next = update(saved);
      writes.push(next);
      await new Promise<void>((resolve) => releases.push(resolve));
      saved = next;
      inFlight -= 1;
      return true;
    });
    const recording = recordRun(storeWith(updateRun), THREAD_ID, run.id, run, snapshot, { error: vi.fn() });

    run.emit(reading("started"));
    run.emit({ type: "answer.delta", text: "Net " });
    run.emit({ type: "answer.delta", text: "45" });
    run.emit(reading("done"));
    run.emit(completed);
    expect(updateRun).toHaveBeenCalledTimes(1);
    releases.shift()?.();
    await vi.waitFor(() => expect(updateRun).toHaveBeenCalledTimes(2));
    releases.shift()?.();
    await recording.done;

    expect(updateRun).toHaveBeenCalledTimes(2);
    expect(updateRun.mock.calls.map(([threadId, runId]) => [threadId, runId])).toEqual([
      [THREAD_ID, run.id],
      [THREAD_ID, run.id],
    ]);
    expect(mostInFlight).toBe(1);
    expect(writes[0]).toMatchObject({ status: "running", answer: "", steps: [{ stepId: "read", status: "started" }] });
    expect(saved).toEqual({
      ...runRecord(run.id),
      status: "completed",
      answer: "Net 45",
      steps: [{ stepId: "read", kind: "thinking", label: "Reading", status: "done" }],
    });
  });

  test("events the run logged before recording began are recorded too", async () => {
    const run = newRun();
    let saved = runRecord(run.id);
    const updateRun = vi.fn<ThreadStore["updateRun"]>((_threadId, _runId, update) => {
      saved = update(saved);
      return Promise.resolve(true);
    });
    run.emit({ type: "answer.delta", text: "Early" });
    run.fail("unavailable", "The agent service is shutting down.");
    await recordRun(storeWith(updateRun), THREAD_ID, run.id, run, snapshot, { error: vi.fn() }).done;
    expect(saved).toMatchObject({
      status: "failed",
      answer: "Early",
      error: { code: "unavailable", correlationId: run.id },
    });
  });

  test("a status the pane saves during the run survives the recorder's later writes", async () => {
    threads = tempThreads();
    const { store } = threads;
    const thread = await store.create({ title: "Conform this" });
    const run = newRun();
    await store.addRun(thread.id, runRecord(run.id));
    const recording = recordRun(store, thread.id, run.id, run, snapshot, { error: vi.fn() });
    const baseText = "Customer shall pay each invoice within thirty (30) days of receipt.";
    const start = baseText.indexOf("thirty (30)");
    const suggestion: Suggestion = {
      id: `${run.id}-s1`,
      runId: run.id,
      kind: "edit",
      title: "Payment terms to Net 45",
      risk: "low",
      riskTags: [],
      pid: "nw-payment",
      ordinal: 7,
      quote: "thirty (30)",
      baseText,
      ops: [{ start, end: start + "thirty (30)".length, insert: "forty-five (45)" }],
    };

    run.emit({ type: "suggestion", suggestion });
    await vi.waitFor(async () => expect((await store.get(thread.id))?.runs[0]?.suggestions).toHaveLength(1));
    const update = applied(suggestion);
    expect(await store.updateSuggestion(thread.id, suggestion.id, update)).toBe("ok");
    run.emit({ type: "answer.delta", text: "Drafted below." });
    run.emit(completed);
    await recording.done;

    const saved = (await store.get(thread.id))?.runs[0];
    expect(saved).toMatchObject({ status: "completed", answer: "Drafted below." });
    expect(saved?.suggestions).toEqual([{ suggestion, ...update }]);
  });

  test("a thread deleted mid-run stops the recording silently", async () => {
    threads = tempThreads();
    const { store, dir } = threads;
    const thread = await store.create({ title: "Conform this" });
    const run = newRun();
    await store.addRun(thread.id, runRecord(run.id));
    const updateRun = vi.fn<ThreadStore["updateRun"]>((...args) => store.updateRun(...args));
    const error = vi.fn();
    const recording = recordRun({ ...store, updateRun }, thread.id, run.id, run, snapshot, { error });

    run.emit(reading("started"));
    await vi.waitFor(async () => expect((await store.get(thread.id))?.runs[0]?.steps).toHaveLength(1));
    expect(await store.delete(thread.id)).toBe(true);
    run.emit(reading("done"));
    // The write that finds the thread gone ends the recording, before the run ends.
    await recording.done;
    const writes = updateRun.mock.calls.length;
    run.emit({ type: "answer.delta", text: "More" });
    run.emit(completed);

    expect(updateRun).toHaveBeenCalledTimes(writes);
    expect(run.status).toBe("completed");
    expect(fs.readdirSync(dir)).toEqual([]);
    expect(error).not.toHaveBeenCalled();
  });

  test("a failed write is logged by ids and code only and never stops the run", async () => {
    const run = newRun();
    const failures: Error[] = [
      Object.assign(new Error("secret clause text"), { code: "ENOSPC" }),
      new ZodError([{ code: "custom", message: "secret clause text", path: ["answer"], input: "secret answer" }]),
    ];
    const updateRun = vi.fn<ThreadStore["updateRun"]>(() => Promise.reject(failures.shift() ?? new Error("more")));
    const error = vi.fn();
    const recording = recordRun(storeWith(updateRun), THREAD_ID, run.id, run, snapshot, { error });

    run.emit(reading("started"));
    run.emit({ type: "answer.delta", text: "secret answer" });
    run.emit(completed);
    await recording.done;

    expect(run.status).toBe("completed");
    expect(updateRun).toHaveBeenCalledTimes(2);
    expect(error.mock.calls).toEqual([
      [{ threadId: THREAD_ID, runId: run.id, code: "ENOSPC" }, "thread write failed"],
      [{ threadId: THREAD_ID, runId: run.id, code: "ZodError" }, "thread write failed"],
    ]);
    expect(JSON.stringify(error.mock.calls)).not.toContain("secret");
  });
});
