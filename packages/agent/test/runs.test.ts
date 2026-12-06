import path from "node:path";
import {
  ApiError,
  CreateRunResponse,
  hashText,
  RunEvent,
  SseParser,
  type CreateRunRequest,
  type OutlineResult,
  type ParagraphRead,
} from "@counsel/shared";
import type { FastifyInstance } from "fastify";
import { afterEach, describe, expect, it, vi } from "vitest";
import { buildApp } from "../src/app";
import { loadAgentCatalog } from "../src/catalog/agentCatalog";
import { loadConfig, packageDir, type AgentConfig } from "../src/config";
import { loadLibrary } from "../src/library/library";
import { createRunnerRegistry } from "../src/runner/registry";
import type { AgentRunner, RunContext, ToolOutcome } from "../src/runner/types";

const TOKEN = "dGVzdC10b2tlbi10aGF0LWlzLTQzLWNoYXJzLWxvbmc";
const auth = { authorization: `Bearer ${TOKEN}` };
const catalog = loadAgentCatalog(path.join(packageDir, "agents"));
const library = loadLibrary(path.join(packageDir, "library"));

const runRequest: CreateRunRequest = {
  mode: "ask",
  instruction: "Who indemnifies whom?",
  scope: { kind: "document" },
  prefs: { applyMode: "reviewFirst" },
  host: { app: "word", platform: "Mac", build: "16.0", capabilities: { minimumMet: true } },
};

const outline: OutlineResult = {
  paragraphCount: 2,
  items: [{ pid: "p1", ordinal: 0, label: "1.", firstLine: "Indemnity", level: 0 }],
  truncated: false,
};

const paragraphText = "The Supplier shall indemnify the Customer.";
const paragraph: ParagraphRead = {
  pid: "p1",
  ordinal: 0,
  text: paragraphText,
  textHash: hashText(paragraphText),
  kind: "body",
};

/** Each test sets the script the registered `mock` runner runs. */
let script: (ctx: RunContext) => Promise<void> = () => Promise.resolve();
const runner: AgentRunner = { run: (ctx) => script(ctx) };

let app: FastifyInstance | undefined;
let base = "";
const cleanups: (() => void)[] = [];

afterEach(async () => {
  for (const cleanup of cleanups.splice(0)) cleanup();
  await app?.close();
  app = undefined;
  script = () => Promise.resolve();
});

async function start(overrides: Partial<AgentConfig> = {}): Promise<FastifyInstance> {
  const started = buildApp({
    config: loadConfig({}, { heartbeatMs: 60_000, toolTimeoutMs: 10_000, paneDisconnectMs: 60_000, ...overrides }),
    token: TOKEN,
    runners: createRunnerRegistry({ mock: runner }),
    catalog,
    library,
  });
  app = started;
  await started.listen({ port: 0, host: "127.0.0.1" });
  const address = started.server.address();
  if (address === null || typeof address === "string") throw new Error("not listening");
  base = `http://127.0.0.1:${address.port}`;
  return started;
}

function deferred<T = void>(): { promise: Promise<T>; resolve: (value: T) => void } {
  let resolve: (value: T) => void = () => undefined;
  const promise = new Promise<T>((r) => (resolve = r));
  return { promise, resolve };
}

/** A promise the runner awaits; released at the latest by afterEach. */
function gate(): { promise: Promise<void>; open: () => void } {
  const d = deferred();
  cleanups.push(() => d.resolve());
  return { promise: d.promise, open: () => d.resolve() };
}

function aborted(signal: AbortSignal): Promise<void> {
  return signal.aborted
    ? Promise.resolve()
    : new Promise((resolve) => signal.addEventListener("abort", () => resolve(), { once: true }));
}

function post(path: string, body?: unknown, headers: Record<string, string> = {}): Promise<Response> {
  return fetch(`${base}${path}`, {
    method: "POST",
    headers: body === undefined ? { ...auth, ...headers } : { ...auth, "content-type": "application/json", ...headers },
    ...(body === undefined ? {} : { body: JSON.stringify(body) }),
  });
}

async function createRun(headers: Record<string, string> = {}): Promise<string> {
  const res = await post("/v1/runs", runRequest, headers);
  expect(res.status).toBe(201);
  return CreateRunResponse.parse(await res.json()).runId;
}

const postResult = (runId: string, payload: unknown): Promise<Response> =>
  post(`/v1/runs/${runId}/tool-results`, payload);
const cancel = (runId: string): Promise<Response> => post(`/v1/runs/${runId}/cancel`);

async function expectApiError(res: Response, status: number, code: string): Promise<ApiError> {
  expect(res.status).toBe(status);
  const body = ApiError.parse(await res.json());
  expect(body.code).toBe(code);
  expect(res.headers.get("x-correlation-id")).toBe(body.correlationId);
  return body;
}

interface Received<E extends RunEvent = RunEvent> {
  id: number | null;
  event: E;
}

class EventStream {
  raw = "";
  private readonly parser = new SseParser();
  private readonly decoder = new TextDecoder();
  private readonly queue: Received[] = [];

  constructor(
    readonly response: Response,
    private readonly reader: ReadableStreamDefaultReader<Uint8Array>,
    private readonly controller: AbortController,
  ) {}

  /** Reads one chunk; false once the server has ended the stream. */
  private async pull(): Promise<boolean> {
    const { done, value } = await this.reader.read();
    if (done) return false;
    const text = this.decoder.decode(value, { stream: true });
    this.raw += text;
    for (const { id, data } of this.parser.push(text)) {
      this.queue.push({ id, event: RunEvent.parse(JSON.parse(data)) });
    }
    return true;
  }

  async next(): Promise<Received | undefined> {
    while (this.queue.length === 0) if (!(await this.pull())) return undefined;
    return this.queue.shift();
  }

  async until<T extends RunEvent["type"]>(type: T): Promise<Received<Extract<RunEvent, { type: T }>>> {
    for (;;) {
      const received = await this.next();
      if (received === undefined) throw new Error(`stream ended before ${type}`);
      if (received.event.type === type) return received as Received<Extract<RunEvent, { type: T }>>;
    }
  }

  /** Every remaining event, once the server ends the stream. */
  async rest(): Promise<Received[]> {
    const all: Received[] = [];
    for (let received = await this.next(); received !== undefined; received = await this.next()) all.push(received);
    return all;
  }

  async waitForRaw(text: string): Promise<void> {
    while (!this.raw.includes(text)) if (!(await this.pull())) throw new Error(`stream ended before ${text}`);
  }

  close(): void {
    this.controller.abort();
  }
}

async function openEvents(runId: string, lastEventId?: number): Promise<EventStream> {
  const controller = new AbortController();
  const headers: Record<string, string> = { ...auth };
  if (lastEventId !== undefined) headers["last-event-id"] = String(lastEventId);
  const response = await fetch(`${base}/v1/runs/${runId}/events`, { headers, signal: controller.signal });
  expect(response.status).toBe(200);
  if (response.body === null) throw new Error("no body");
  const stream = new EventStream(response, response.body.getReader(), controller);
  cleanups.push(() => stream.close());
  return stream;
}

describe("POST /v1/runs", () => {
  it("invalid run request → 400 protocol_error", async () => {
    await start();
    const res = await post("/v1/runs", { ...runRequest, instruction: "" });
    await expectApiError(res, 400, "protocol_error");
  });

  it("provider without a registered runner → 400 provider_unavailable", async () => {
    await start();
    const res = await post("/v1/runs", { ...runRequest, provider: "openai" });
    await expectApiError(res, 400, "provider_unavailable");
  });

  it("passes the parsed request and the x-mock-scenario header to the runner", async () => {
    await start();
    const seen = deferred<RunContext>();
    script = (ctx) => {
      seen.resolve(ctx);
      return Promise.resolve();
    };
    const runId = await createRun({ "x-mock-scenario": "slow" });
    const ctx = await seen.promise;
    expect(ctx.runId).toBe(runId);
    expect(ctx.scenario).toBe("slow");
    expect(ctx.request).toEqual(runRequest);
  });
});

describe("GET /v1/runs/:id/events", () => {
  it("streams run.started first, then runner events, and ends after run.completed", async () => {
    await start();
    const go = gate();
    script = async (ctx) => {
      await go.promise;
      ctx.emit({ type: "agent.step", stepId: "s1", kind: "thinking", label: "Reading", status: "started" });
      ctx.emit({ type: "answer.delta", text: "The Supplier" });
      ctx.emit({ type: "run.completed", stats: { toolCalls: 0, citations: 0, edits: 0, findings: 0 } });
      ctx.emit({ type: "answer.delta", text: "after the end" });
    };
    const runId = await createRun();
    const stream = await openEvents(runId);
    expect(stream.response.headers.get("content-type")).toMatch(/^text\/event-stream/);
    expect(stream.response.headers.get("cache-control")).toBe("no-cache");
    expect(stream.response.headers.get("x-accel-buffering")).toBe("no");
    expect(stream.response.headers.get("x-correlation-id")).toMatch(/^[0-9a-f-]{36}$/);

    expect(await stream.next()).toEqual({
      id: 1,
      event: { type: "run.started", runId, mode: "ask", provider: "mock" },
    });
    go.open();
    const rest = await stream.rest();
    expect(rest.map((r) => [r.id, r.event.type])).toEqual([
      [2, "agent.step"],
      [3, "answer.delta"],
      [4, "run.completed"],
    ]);
  });

  it("resumes without duplicates", async () => {
    await start();
    const go = gate();
    script = async (ctx) => {
      for (const label of ["a", "b", "c", "d"]) {
        ctx.emit({ type: "agent.step", stepId: label, kind: "thinking", label, status: "done" });
      }
      await go.promise;
      ctx.emit({ type: "answer.delta", text: "live" });
    };
    const runId = await createRun();

    const first = await openEvents(runId);
    for (let received = await first.next(); received?.id !== 3; received = await first.next()) {
      if (received === undefined) throw new Error("stream ended early");
    }
    first.close();

    const second = await openEvents(runId, 3);
    expect((await second.next())?.id).toBe(4);
    expect((await second.next())?.id).toBe(5);
    go.open();
    const rest = await second.rest();
    expect(rest.map((r) => [r.id, r.event.type])).toEqual([
      [6, "answer.delta"],
      [7, "run.completed"],
    ]);
  });

  it("malformed Last-Event-ID → 400 protocol_error", async () => {
    await start();
    const runId = await createRun();
    const res = await fetch(`${base}/v1/runs/${runId}/events`, { headers: { ...auth, "last-event-id": "abc" } });
    await expectApiError(res, 400, "protocol_error");
  });

  it("heartbeat while idle", async () => {
    await start({ heartbeatMs: 50 });
    const go = gate();
    script = () => go.promise;
    const stream = await openEvents(await createRun());
    await stream.waitForRaw(": hb\n\n");
  });
});

describe("unknown runs", () => {
  it("unknown run → 404 run_not_found on every run endpoint", async () => {
    await start();
    const id = "00000000-0000-4000-8000-000000000000";
    await expectApiError(await fetch(`${base}/v1/runs/${id}/events`, { headers: auth }), 404, "run_not_found");
    await expectApiError(
      await postResult(id, { callId: "c1", ok: true, result: outline }),
      404,
      "run_not_found",
    );
    await expectApiError(await cancel(id), 404, "run_not_found");
  });
});

describe("tool bridge", () => {
  it("tool call round trip", async () => {
    await start({ toolTimeoutMs: 10_000 });
    const outcome = deferred<ToolOutcome>();
    script = async (ctx) => outcome.resolve(await ctx.callTool("get_outline", { maxItems: 10 }));
    const runId = await createRun();
    const stream = await openEvents(runId);

    const call = await stream.until("tool.call");
    expect(call.event).toMatchObject({ name: "get_outline", args: { maxItems: 10 }, timeoutMs: 10_000 });
    expect(call.event.callId).toMatch(/^[0-9a-f-]{36}$/);

    const res = await postResult(runId, { callId: call.event.callId, ok: true, result: { ...outline, extra: "x" } });
    expect(res.status).toBe(204);
    // The runner gets the parsed result, with unknown fields stripped.
    expect(await outcome.promise).toEqual({ ok: true, result: outline });
    expect((await stream.until("run.completed")).event.stats.toolCalls).toBe(1);
  });

  it("duplicate result → 409; unknown callId → 404", async () => {
    await start();
    const answered = deferred();
    const go = gate();
    script = async (ctx) => {
      await ctx.callTool("get_outline", { maxItems: 10 });
      answered.resolve();
      await go.promise;
    };
    const runId = await createRun();
    const stream = await openEvents(runId);
    const { callId } = (await stream.until("tool.call")).event;

    expect((await postResult(runId, { callId, ok: true, result: outline })).status).toBe(204);
    await answered.promise;
    await expectApiError(await postResult(runId, { callId, ok: true, result: outline }), 409, "protocol_error");
    await expectApiError(
      await postResult(runId, { callId: "not-a-call", ok: true, result: outline }),
      404,
      "protocol_error",
    );
  });

  it("malformed tool result body → 400 protocol_error", async () => {
    await start();
    const go = gate();
    script = () => go.promise;
    const runId = await createRun();
    await expectApiError(await postResult(runId, { callId: "c1", ok: "yes" }), 400, "protocol_error");
  });

  it("pane error result reaches the runner as ok: false with the pane's code", async () => {
    await start();
    const outcome = deferred<ToolOutcome>();
    script = async (ctx) => outcome.resolve(await ctx.callTool("get_outline", { maxItems: 10 }));
    const runId = await createRun();
    const stream = await openEvents(runId);
    const { callId } = (await stream.until("tool.call")).event;

    const error = { code: "office_error", message: "Word is busy" };
    expect((await postResult(runId, { callId, ok: false, error })).status).toBe(204);
    expect(await outcome.promise).toEqual({ ok: false, ...error });
  });

  it("tool timeout", async () => {
    await start({ toolTimeoutMs: 50 });
    const outcome = deferred<ToolOutcome>();
    const go = gate();
    script = async (ctx) => {
      outcome.resolve(await ctx.callTool("get_outline", { maxItems: 10 }));
      await go.promise;
    };
    const runId = await createRun();
    const stream = await openEvents(runId);
    const { callId } = (await stream.until("tool.call")).event;

    expect(await outcome.promise).toMatchObject({ ok: false, code: "tool_timeout" });
    // A late answer is for a call that has already been resolved.
    await expectApiError(await postResult(runId, { callId, ok: true, result: outline }), 409, "protocol_error");
  });

  it("served register records read_paragraphs results and skips missing", async () => {
    await start();
    const seen = deferred<{ ok: boolean; p1: unknown; p2: unknown }>();
    script = async (ctx) => {
      const { ok } = await ctx.callTool("read_paragraphs", { pids: ["p1", "p2"] });
      seen.resolve({ ok, p1: ctx.served.get("p1"), p2: ctx.served.get("p2") });
    };
    const runId = await createRun();
    const stream = await openEvents(runId);
    const { callId } = (await stream.until("tool.call")).event;

    const result = { paragraphs: [paragraph, { pid: "p2", missing: true }] };
    expect((await postResult(runId, { callId, ok: true, result })).status).toBe(204);
    expect(await seen.promise).toEqual({
      ok: true,
      p1: { text: paragraphText, hash: paragraph.textHash },
      p2: undefined,
    });
  });

  it("invalid result payload resolves the call with protocol_error", async () => {
    await start();
    const outcome = deferred<ToolOutcome>();
    script = async (ctx) => outcome.resolve(await ctx.callTool("get_outline", { maxItems: 10 }));
    const runId = await createRun();
    const stream = await openEvents(runId);
    const { callId } = (await stream.until("tool.call")).event;

    const res = await postResult(runId, { callId, ok: true, result: { items: "not an outline" } });
    expect(res.status).toBe(204);
    expect(await outcome.promise).toMatchObject({ ok: false, code: "protocol_error" });
  });
});

describe("run completion", () => {
  it("a runner that returns without a terminal event gets run.completed with stats from the event log", async () => {
    await start({ toolTimeoutMs: 50 });
    script = async (ctx) => {
      await ctx.callTool("get_outline", { maxItems: 10 });
      await ctx.callTool("get_selection", {});
      ctx.emit({ type: "citation", citationId: "c1", pid: "p1", quote: "The Supplier" });
    };
    const stream = await openEvents(await createRun());
    const done = await stream.until("run.completed");
    expect(done.event.stats).toEqual({ toolCalls: 2, citations: 1, edits: 0, findings: 0 });
    expect(await stream.next()).toBeUndefined();
  });

  it("runner exception → run.failed server_error with correlationId = runId", async () => {
    await start();
    script = () => Promise.reject(new Error("secret clause text"));
    const runId = await createRun();
    const stream = await openEvents(runId);
    const events = await stream.rest();
    expect(events.map((r) => r.event)).toEqual([
      { type: "run.started", runId, mode: "ask", provider: "mock" },
      { type: "run.failed", error: { code: "server_error", message: "Unexpected error", correlationId: runId } },
    ]);
    expect(stream.raw).not.toContain("secret clause text");
  });

  it("terminal runs are deleted runRetentionMs after they finish", async () => {
    await start({ runRetentionMs: 300 });
    const runId = await createRun();
    await (await openEvents(runId)).until("run.completed");
    await vi.waitFor(
      async () => {
        const res = await fetch(`${base}/v1/runs/${runId}/events`, { headers: auth });
        await res.body?.cancel();
        expect(res.status).toBe(404);
      },
      { timeout: 3_000, interval: 25 },
    );
  });
});

describe("POST /v1/runs/:id/cancel", () => {
  it("409 after cancel", async () => {
    await start();
    const outcome = deferred<ToolOutcome>();
    let signal: AbortSignal | undefined;
    script = async (ctx) => {
      signal = ctx.signal;
      outcome.resolve(await ctx.callTool("get_outline", { maxItems: 10 }));
    };
    const runId = await createRun();
    const stream = await openEvents(runId);
    const { callId } = (await stream.until("tool.call")).event;

    expect((await cancel(runId)).status).toBe(202);
    expect(await outcome.promise).toMatchObject({ ok: false, code: "cancelled" });
    expect(signal?.aborted).toBe(true);
    await expectApiError(await postResult(runId, { callId, ok: true, result: outline }), 409, "run_finished");

    const rest = await stream.rest();
    expect(rest.at(-1)?.event).toEqual({ type: "run.cancelled" });
  });

  it("is idempotent and emits run.cancelled once", async () => {
    await start();
    const go = gate();
    script = () => go.promise;
    const runId = await createRun();
    expect((await cancel(runId)).status).toBe(202);
    expect((await cancel(runId)).status).toBe(202);
    const events = await (await openEvents(runId)).rest();
    expect(events.map((r) => r.event.type)).toEqual(["run.started", "run.cancelled"]);
  });
});

describe("pane presence", () => {
  it("pane disconnect", async () => {
    await start({ paneDisconnectMs: 100 });
    let signal: AbortSignal | undefined;
    script = async (ctx) => {
      signal = ctx.signal;
      await ctx.callTool("get_outline", { maxItems: 10 });
    };
    const runId = await createRun();
    const stream = await openEvents(runId);
    const call = await stream.until("tool.call");
    const closedAt = performance.now();
    stream.close();

    if (signal === undefined) throw new Error("runner did not start");
    await aborted(signal);
    expect(performance.now() - closedAt).toBeGreaterThanOrEqual(90);

    const resumed = await openEvents(runId, call.id ?? 0);
    const events = await resumed.rest();
    expect(events.map((r) => r.event)).toEqual([
      {
        type: "run.failed",
        error: { code: "pane_disconnected", message: expect.any(String) as string, correlationId: runId },
      },
    ]);
  });

  it("a run that no pane ever connects to fails with pane_disconnected", async () => {
    await start({ paneDisconnectMs: 100 });
    const signal = deferred<AbortSignal>();
    script = (ctx) => {
      signal.resolve(ctx.signal);
      return aborted(ctx.signal);
    };
    const runId = await createRun();
    await aborted(await signal.promise);
    const failed = await (await openEvents(runId)).until("run.failed");
    expect(failed.event.error.code).toBe("pane_disconnected");
  });

  it("the run stays alive past paneDisconnectMs while any events stream is open", async () => {
    await start({ paneDisconnectMs: 100 });
    const go = gate();
    let signal: AbortSignal | undefined;
    script = async (ctx) => {
      signal = ctx.signal;
      await go.promise;
    };
    const runId = await createRun();
    const kept = await openEvents(runId);
    const dropped = await openEvents(runId);
    await kept.until("run.started");
    await dropped.until("run.started");
    dropped.close();

    await new Promise((resolve) => setTimeout(resolve, 300));
    expect(signal?.aborted).toBe(false);
    go.open();
    expect((await kept.rest()).map((r) => r.event.type)).toEqual(["run.completed"]);
  });
});

describe("shutdown", () => {
  it("app.close() resolves while an SSE stream is open", async () => {
    const started = await start();
    const go = gate();
    script = () => go.promise;
    const stream = await openEvents(await createRun());
    await stream.until("run.started");

    let timer: NodeJS.Timeout | undefined;
    const outcome = await Promise.race([
      started.close().then(() => "closed"),
      new Promise((resolve) => (timer = setTimeout(() => resolve("timed out"), 2_000))),
    ]);
    clearTimeout(timer);
    app = undefined;
    expect(outcome).toBe("closed");
    const failed = await stream.until("run.failed");
    expect(failed.event.error.code).toBe("unavailable");
  });
});
