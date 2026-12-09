import { CounselError } from "@counsel/office-gateway";
import { encodeSseEvent, type RunEvent, type StartRunRequest } from "@counsel/shared";
import { describe, expect, it, vi } from "vitest";
import { correlationIdOf, createApiClient, createSwitchableApiClient } from "../src/api/apiClient";
import { fakeService, savedRun, savedThread, THREAD_ID } from "./threadHarness";

const TOKEN = "test-token";

const started: RunEvent = { type: "run.started", runId: "r1", provider: "mock" };
const delta = (text: string): RunEvent => ({ type: "answer.delta", text });
const completed: RunEvent = {
  type: "run.completed",
  stats: { toolCalls: 0, citations: 0, edits: 0, findings: 0 },
};

const runRequest: StartRunRequest = {
  agentId: "term-sheet-conformer",
  prompt: "What are the payment terms?",
  sourceIds: [],
  snapshot: {
    kind: "word",
    paragraphs: [
      {
        pid: "p1",
        ordinal: 0,
        text: "Customer shall pay each invoice within thirty (30) days.",
        listString: "5.2",
        listLevel: 1,
        inTable: false,
        flags: { trackedChanges: false, lockedControl: false },
      },
    ],
    selectedPids: [],
  },
  host: { app: "word", platform: "Fake", build: "fake", capabilities: { minimumMet: true } },
};

/** A response whose body delivers `chunks` (strings are UTF-8 encoded) and then closes. */
function streamResponse(chunks: (string | Uint8Array)[]): Response {
  const encoder = new TextEncoder();
  const body = new ReadableStream<Uint8Array>({
    start(controller) {
      for (const chunk of chunks) controller.enqueue(typeof chunk === "string" ? encoder.encode(chunk) : chunk);
      controller.close();
    },
  });
  return new Response(body, { status: 200, headers: { "content-type": "text/event-stream" } });
}

function splitBytes(text: string, size: number): Uint8Array[] {
  const bytes = new TextEncoder().encode(text);
  const parts: Uint8Array[] = [];
  for (let i = 0; i < bytes.length; i += size) parts.push(bytes.slice(i, i + size));
  return parts;
}

/** A `fetch` mock that serves `responses` in order and records each request. */
function mockFetch(responses: (() => Response | Promise<Response>)[]) {
  const calls: { url: string; init: RequestInit }[] = [];
  const fetchImpl = vi.fn((input: RequestInfo | URL, init?: RequestInit) => {
    calls.push({ url: urlOf(input), init: init ?? {} });
    const next = responses[calls.length - 1];
    if (!next) throw new Error(`unexpected request ${calls.length}`);
    return Promise.resolve(next());
  });
  return { fetchImpl: fetchImpl as unknown as typeof fetch, calls };
}

function urlOf(input: RequestInfo | URL): string {
  if (typeof input === "string") return input;
  return input instanceof URL ? input.href : input.url;
}

function bodyOf(init: RequestInit): unknown {
  return JSON.parse(init.body as string);
}

function headerOf(init: RequestInit, name: string): string | null {
  return new Headers(init.headers).get(name);
}

function client(fetchImpl: typeof fetch, delays: number[] = []) {
  return createApiClient({
    baseUrl: "/api/v1",
    token: TOKEN,
    fetchImpl,
    sleep: (ms) => {
      delays.push(ms);
      return Promise.resolve();
    },
  });
}

async function collect(iterable: AsyncIterable<{ id: number; event: RunEvent }>) {
  const out: { id: number; event: RunEvent }[] = [];
  for await (const item of iterable) out.push(item);
  return out;
}

const signal = () => new AbortController().signal;

async function rejection(promise: Promise<unknown>): Promise<CounselError> {
  const error: unknown = await promise.then(
    () => undefined,
    (e: unknown) => e,
  );
  if (!(error instanceof CounselError)) throw new Error(`expected a CounselError, got ${String(error)}`);
  return error;
}

describe("streamEvents", () => {
  it("parses events across chunk boundaries", async () => {
    const text =
      encodeSseEvent(1, started) +
      ": hb\n\n" +
      encodeSseEvent(2, delta("Payment is due within 30 days — net, “as invoiced”.")) +
      encodeSseEvent(3, completed);
    // 5-byte chunks split lines, CRLF-free fields and the multi-byte dash and quotes.
    const { fetchImpl, calls } = mockFetch([() => streamResponse(splitBytes(text, 5))]);

    const events = await collect(client(fetchImpl).streamEvents("r1", { signal: signal() }));

    expect(events).toEqual([
      { id: 1, event: started },
      { id: 2, event: delta("Payment is due within 30 days — net, “as invoiced”.") },
      { id: 3, event: completed },
    ]);
    expect(calls).toHaveLength(1);
    expect(calls[0]?.url).toBe("/api/v1/runs/r1/events");
    expect(headerOf(calls[0]?.init ?? {}, "authorization")).toBe(`Bearer ${TOKEN}`);
    expect(headerOf(calls[0]?.init ?? {}, "last-event-id")).toBeNull();
  });

  it("resumes without duplicates", async () => {
    const delays: number[] = [];
    const { fetchImpl, calls } = mockFetch([
      () => streamResponse([encodeSseEvent(1, started), encodeSseEvent(2, delta("a"))]),
      () =>
        streamResponse([
          encodeSseEvent(2, delta("a")),
          encodeSseEvent(3, delta("b")),
          encodeSseEvent(4, completed),
        ]),
    ]);

    const events = await collect(client(fetchImpl, delays).streamEvents("r1", { signal: signal() }));

    expect(events.map((e) => e.id)).toEqual([1, 2, 3, 4]);
    expect(calls).toHaveLength(2);
    expect(headerOf(calls[1]?.init ?? {}, "last-event-id")).toBe("2");
    expect(delays).toEqual([500]);
  });

  it("starts from the given lastEventId", async () => {
    const { fetchImpl, calls } = mockFetch([
      () => streamResponse([encodeSseEvent(5, delta("old")), encodeSseEvent(6, completed)]),
    ]);

    const events = await collect(client(fetchImpl).streamEvents("r1", { lastEventId: 5, signal: signal() }));

    expect(events.map((e) => e.id)).toEqual([6]);
    expect(headerOf(calls[0]?.init ?? {}, "last-event-id")).toBe("5");
  });

  it("reconnects with a fresh parser and decoder", async () => {
    const dash = new TextEncoder().encode("—");
    const { fetchImpl } = mockFetch([
      // The first stream ends mid-event, and mid-character (the first byte of an em dash).
      () => streamResponse([encodeSseEvent(1, started), 'id: 2\ndata: {"type":"answer.delta","text":"x', dash.slice(0, 1)]),
      () => streamResponse([encodeSseEvent(2, delta("y")), encodeSseEvent(3, completed)]),
    ]);

    const events = await collect(client(fetchImpl).streamEvents("r1", { signal: signal() }));

    expect(events).toEqual([
      { id: 1, event: started },
      { id: 2, event: delta("y") },
      { id: 3, event: completed },
    ]);
  });

  it("gives up after 3 reconnects with network CounselError", async () => {
    const delays: number[] = [];
    const fail = () => Promise.reject(new TypeError("Failed to fetch"));
    const { fetchImpl, calls } = mockFetch([fail, fail, fail, fail]);

    const error = await rejection(collect(client(fetchImpl, delays).streamEvents("r1", { signal: signal() })));

    expect(error.kind).toBe("network");
    expect(calls).toHaveLength(4);
    expect(delays).toEqual([500, 1000, 2000]);
  });

  it("resets the reconnect budget once the stream makes progress", async () => {
    const delays: number[] = [];
    const fail = () => Promise.reject(new TypeError("Failed to fetch"));
    const { fetchImpl } = mockFetch([
      () => streamResponse([encodeSseEvent(1, started)]),
      fail,
      fail,
      () => streamResponse([encodeSseEvent(2, delta("a"))]),
      fail,
      fail,
      () => streamResponse([encodeSseEvent(3, completed)]),
    ]);

    const events = await collect(client(fetchImpl, delays).streamEvents("r1", { signal: signal() }));

    expect(events.map((e) => e.id)).toEqual([1, 2, 3]);
    expect(delays).toEqual([500, 1000, 2000, 500, 1000, 2000]);
  });

  it("treats a response without an ApiError body as a network failure and retries", async () => {
    const { fetchImpl, calls } = mockFetch([
      // What the dev proxy answers while the agent is down.
      () => new Response("", { status: 500, headers: { "content-type": "text/plain" } }),
      () => streamResponse([encodeSseEvent(1, started), encodeSseEvent(2, completed)]),
    ]);

    const events = await collect(client(fetchImpl).streamEvents("r1", { signal: signal() }));

    expect(events.map((e) => e.id)).toEqual([1, 2]);
    expect(calls).toHaveLength(2);
  });

  it("invalid event → protocol CounselError", async () => {
    const { fetchImpl, calls } = mockFetch([
      () => streamResponse([encodeSseEvent(1, started), encodeSseEvent(2, { type: "answer.delta", text: 42 })]),
    ]);
    const seen: number[] = [];

    const error = await rejection(
      (async () => {
        for await (const { id } of client(fetchImpl).streamEvents("r1", { signal: signal() })) seen.push(id);
      })(),
    );

    expect(error.kind).toBe("protocol");
    expect(seen).toEqual([1]);
    expect(calls).toHaveLength(1);
  });

  it("stops without reconnecting when aborted", async () => {
    const controller = new AbortController();
    const { fetchImpl, calls } = mockFetch([
      () => streamResponse([encodeSseEvent(1, started)]),
      () => Promise.reject(new DOMException("Aborted", "AbortError")),
    ]);
    const seen: number[] = [];

    const outcome = await (async () => {
      for await (const { id } of client(fetchImpl).streamEvents("r1", { signal: controller.signal })) {
        seen.push(id);
        controller.abort();
      }
    })().then(
      () => "done",
      (e: unknown) => (e instanceof CounselError ? e.kind : (e as Error).name),
    );

    expect(seen).toEqual([1]);
    expect(outcome).toBe("AbortError");
    expect(calls).toHaveLength(1);
  });
});

describe("requests", () => {
  it("createRun posts JSON with the bearer token and x-mock-scenario", async () => {
    const { fetchImpl, calls } = mockFetch([() => Response.json({ runId: "r1" }, { status: 201 })]);

    const res = await client(fetchImpl).createRun(runRequest, { scenario: "error" });

    expect(res).toEqual({ runId: "r1" });
    const init = calls[0]?.init ?? {};
    expect(calls[0]?.url).toBe("/api/v1/runs");
    expect(init.method).toBe("POST");
    expect(headerOf(init, "authorization")).toBe(`Bearer ${TOKEN}`);
    expect(headerOf(init, "content-type")).toBe("application/json");
    expect(headerOf(init, "x-mock-scenario")).toBe("error");
    expect(bodyOf(init)).toEqual(runRequest);
  });

  it("createRun omits x-mock-scenario without a scenario", async () => {
    const { fetchImpl, calls } = mockFetch([() => Response.json({ runId: "r1" }, { status: 201 })]);

    await client(fetchImpl).createRun(runRequest);

    expect(headerOf(calls[0]?.init ?? {}, "x-mock-scenario")).toBeNull();
  });

  it("cancelRun posts without a body or content-type", async () => {
    const { fetchImpl, calls } = mockFetch([() => new Response(null, { status: 202 })]);

    await client(fetchImpl).cancelRun("r1");

    const init = calls[0]?.init ?? {};
    expect(calls[0]?.url).toBe("/api/v1/runs/r1/cancel");
    expect(init.method).toBe("POST");
    expect(init.body).toBeUndefined();
    expect(headerOf(init, "content-type")).toBeNull();
    expect(headerOf(init, "authorization")).toBe(`Bearer ${TOKEN}`);
  });

  it("answerQuestion posts the answer as JSON with the bearer token", async () => {
    const { fetchImpl, calls } = mockFetch([() => Response.json({}, { status: 202 })]);

    await client(fetchImpl).answerQuestion("run 1", { questionId: "q1", optionId: "v3" });

    const init = calls[0]?.init ?? {};
    expect(calls[0]?.url).toBe("/api/v1/runs/run%201/answers");
    expect(init.method).toBe("POST");
    expect(headerOf(init, "authorization")).toBe(`Bearer ${TOKEN}`);
    expect(headerOf(init, "content-type")).toBe("application/json");
    expect(bodyOf(init)).toEqual({ questionId: "q1", optionId: "v3" });
  });

  it("answerQuestion rejects with the service's status and code", async () => {
    const body = { code: "run_finished", message: "The run has finished", correlationId: "req-9" };
    const { fetchImpl } = mockFetch([() => Response.json(body, { status: 409 })]);

    const error = await rejection(client(fetchImpl).answerQuestion("r1", { questionId: "q1", skipped: true }));

    expect(error.kind).toBe("api");
    expect(error.debug).toEqual({ status: 409, code: "run_finished", correlationId: "req-9" });
  });

  it("getAgents gets the agent catalog with the bearer token", async () => {
    const catalog = {
      agents: [
        {
          id: "term-sheet-conformer",
          name: "Term Sheet Conformer",
          category: "Transactional",
          description: "Conforms a draft to the agreed terms",
          about: "Conforms the open draft to the term sheet.",
          hosts: ["word"],
          produces: ["suggestions", "answer"],
          needs: [{ kind: "source", label: "A term sheet", required: true }],
          starterPrompt: "Conform this document to the attached term sheet.",
          instructions: ["Change only terms the term sheet covers."],
        },
      ],
    };
    const { fetchImpl, calls } = mockFetch([() => Response.json(catalog)]);

    const res = await client(fetchImpl).getAgents();

    expect(res).toEqual(catalog);
    const init = calls[0]?.init ?? {};
    expect(calls[0]?.url).toBe("/api/v1/agents");
    expect(init.method ?? "GET").toBe("GET");
    expect(headerOf(init, "authorization")).toBe(`Bearer ${TOKEN}`);
  });

  it("getAgents rejects a catalog that isn't one", async () => {
    const { fetchImpl } = mockFetch([() => Response.json({ agents: [{ id: "x" }] })]);

    const error = await rejection(client(fetchImpl).getAgents());

    expect(error.kind).toBe("protocol");
  });

  it("getProviders gets each provider's models by id and name, and rejects bare model names", async () => {
    const providers = {
      default: "copilot",
      providers: [
        { id: "mock", available: true, models: [] },
        { id: "copilot", available: true, models: [{ id: "gpt-5", name: "GPT-5" }] },
      ],
    };
    const bareNames = { default: "copilot", providers: [{ id: "copilot", available: true, models: ["gpt-5"] }] };
    const { fetchImpl, calls } = mockFetch([() => Response.json(providers), () => Response.json(bareNames)]);

    expect(await client(fetchImpl).getProviders()).toEqual(providers);
    expect(calls[0]?.url).toBe("/api/v1/providers");
    expect((await rejection(client(fetchImpl).getProviders())).kind).toBe("protocol");
  });

  it("an ApiError response → api CounselError with message key and correlation id", async () => {
    const body = { code: "unauthenticated", message: "Missing or invalid token", correlationId: "req-7" };
    const { fetchImpl } = mockFetch([() => Response.json(body, { status: 401, headers: { "x-correlation-id": "req-7" } })]);

    const error = await rejection(client(fetchImpl).getProviders());

    expect(error.kind).toBe("api");
    expect(error.userMessageKey).toBe("run.failed.unauthenticated");
    expect(error.message).not.toContain("Missing or invalid token");
    expect(correlationIdOf(error)).toBe("req-7");
  });

  it("an invalid response body → protocol CounselError", async () => {
    const { fetchImpl } = mockFetch([() => Response.json({ default: "nope", providers: [] })]);

    const error = await rejection(client(fetchImpl).getProviders());

    expect(error.kind).toBe("protocol");
  });

  it("a failed request → network CounselError", async () => {
    const { fetchImpl } = mockFetch([() => Promise.reject(new TypeError("Failed to fetch"))]);

    const error = await rejection(client(fetchImpl).createRun(runRequest));

    expect(error.kind).toBe("network");
  });
});

describe("Library", () => {
  const termSheet = {
    id: "northwind-term-sheet-v3",
    title: "Term Sheet v3",
    fileName: "Term Sheet v3.pdf",
    matter: "northwind",
    type: "termSheet",
    date: "2026-11-02",
  } as const;
  const searchResponse = { results: [{ ...termSheet, snippet: { text: "Payment: Net 45.", marks: [[9, 12]] } }] };

  /** The request's query parameters, in order. */
  const paramsOf = (url: string | undefined) => [...new URL(url ?? "", "https://pane.test").searchParams];

  it("getMatters gets the matters with the bearer token", async () => {
    const body = { matters: [{ id: "northwind", name: "Northwind · MSA" }] };
    const { fetchImpl, calls } = mockFetch([() => Response.json(body)]);

    const res = await client(fetchImpl).getMatters();

    expect(res).toEqual(body);
    const init = calls[0]?.init ?? {};
    expect(calls[0]?.url).toBe("/api/v1/library/matters");
    expect(init.method ?? "GET").toBe("GET");
    expect(headerOf(init, "authorization")).toBe(`Bearer ${TOKEN}`);
  });

  it("searchLibrary sends q, matter, type and limit as query parameters", async () => {
    const { fetchImpl, calls } = mockFetch([() => Response.json(searchResponse)]);
    const query = { q: "net 45 & co", matter: "northwind", type: "termSheet", limit: 5 } as const;

    const res = await client(fetchImpl).searchLibrary(query);

    expect(res).toEqual(searchResponse);
    expect(calls[0]?.url.split("?")[0]).toBe("/api/v1/library/search");
    expect(paramsOf(calls[0]?.url)).toEqual([
      ["q", "net 45 & co"],
      ["matter", "northwind"],
      ["type", "termSheet"],
      ["limit", "5"],
    ]);
    expect(headerOf(calls[0]?.init ?? {}, "authorization")).toBe(`Bearer ${TOKEN}`);
  });

  it("searchLibrary always sends q and leaves out the filters it isn't given", async () => {
    const none = () => Response.json({ results: [] });
    const { fetchImpl, calls } = mockFetch([none, none]);

    await client(fetchImpl).searchLibrary({ q: "" });
    await client(fetchImpl).searchLibrary({ q: "nda", matter: "" });

    expect(paramsOf(calls[0]?.url)).toEqual([["q", ""]]);
    expect(paramsOf(calls[1]?.url)).toEqual([["q", "nda"]]);
  });

  it("searchLibrary rejects results that aren't valid", async () => {
    const invalid = { results: [{ ...termSheet, snippet: { text: "Net 45", marks: [[3, 99]] } }] };
    const { fetchImpl } = mockFetch([() => Response.json(invalid)]);

    const error = await rejection(client(fetchImpl).searchLibrary({ q: "net" }));

    expect(error.kind).toBe("protocol");
  });

  it("getLibraryDoc gets the document by its id", async () => {
    const doc = { ...termSheet, id: "term sheet/v3", text: "Payment: Net 45." };
    const { fetchImpl, calls } = mockFetch([() => Response.json(doc)]);

    const res = await client(fetchImpl).getLibraryDoc("term sheet/v3");

    expect(res).toEqual(doc);
    expect(calls[0]?.url).toBe("/api/v1/library/docs/term%20sheet%2Fv3");
    expect(headerOf(calls[0]?.init ?? {}, "authorization")).toBe(`Bearer ${TOKEN}`);
  });

  it("the switchable client sends the Library calls to the client it uses now", async () => {
    const before = fakeService().api;
    const after = fakeService().api;
    after.getLibraryDoc.mockResolvedValue({ ...termSheet, text: "Payment: Net 45." });
    const api = createSwitchableApiClient(before);
    api.use(after);

    await api.getMatters();
    await api.searchLibrary({ q: "net", limit: 3 });
    await api.getLibraryDoc("northwind-term-sheet-v3");

    expect(after.getMatters).toHaveBeenCalledTimes(1);
    expect(after.searchLibrary).toHaveBeenCalledWith({ q: "net", limit: 3 });
    expect(after.getLibraryDoc).toHaveBeenCalledWith("northwind-term-sheet-v3");
    expect(before.getMatters).not.toHaveBeenCalled();
    expect(before.searchLibrary).not.toHaveBeenCalled();
    expect(before.getLibraryDoc).not.toHaveBeenCalled();
  });
});

describe("threads", () => {
  const thread = savedThread([savedRun()]);
  const summary = {
    id: thread.id,
    docKey: thread.docKey,
    title: thread.title,
    createdAt: thread.createdAt,
    updatedAt: thread.updatedAt,
    runs: [
      { runId: "run-1", agentId: "term-sheet-conformer", startedAt: "2026-12-01T10:00:00.000Z", status: "completed" },
    ],
  };

  /** The request's query parameters, in order. */
  const paramsOf = (url: string | undefined) => [...new URL(url ?? "", "https://pane.test").searchParams];

  it("createRun resolves the thread the run joined", async () => {
    const created = () => Response.json({ runId: "r1", threadId: THREAD_ID }, { status: 201 });
    const { fetchImpl, calls } = mockFetch([created]);
    const request: StartRunRequest = { ...runRequest, threadId: THREAD_ID, docKey: "doc-key-1" };

    const res = await client(fetchImpl).createRun(request);

    expect(res).toEqual({ runId: "r1", threadId: THREAD_ID });
    expect(bodyOf(calls[0]?.init ?? {})).toEqual(request);
  });

  it("listThreads gets the threads, sending only the filters it is given", async () => {
    const listed = () => Response.json({ threads: [summary] });
    const { fetchImpl, calls } = mockFetch([listed, listed, listed]);

    const res = await client(fetchImpl).listThreads();
    await client(fetchImpl).listThreads({ docKey: "doc key/1", agentId: "" });
    await client(fetchImpl).listThreads({ docKey: "doc-key-1", agentId: "term-sheet-conformer" });

    expect(res).toEqual({ threads: [summary] });
    expect(calls.map((call) => call.url.split("?")[0])).toEqual(Array(3).fill("/api/v1/threads"));
    expect(calls.map((call) => paramsOf(call.url))).toEqual([
      [],
      [["docKey", "doc key/1"]],
      [
        ["docKey", "doc-key-1"],
        ["agentId", "term-sheet-conformer"],
      ],
    ]);
    expect(headerOf(calls[0]?.init ?? {}, "authorization")).toBe(`Bearer ${TOKEN}`);
  });

  it("getThread gets the thread by its id, and rejects one that isn't valid", async () => {
    const { fetchImpl, calls } = mockFetch([
      () => Response.json(thread),
      () => Response.json({ ...thread, runs: [{ runId: "run-1" }] }),
    ]);

    expect(await client(fetchImpl).getThread(THREAD_ID)).toEqual(thread);
    expect(calls[0]?.url).toBe(`/api/v1/threads/${THREAD_ID}`);
    expect(headerOf(calls[0]?.init ?? {}, "authorization")).toBe(`Bearer ${TOKEN}`);

    const error = await rejection(client(fetchImpl).getThread(THREAD_ID));
    expect(error.kind).toBe("protocol");
  });

  it("deleteThread sends DELETE without a body", async () => {
    const { fetchImpl, calls } = mockFetch([() => new Response(null, { status: 204 })]);

    await client(fetchImpl).deleteThread(THREAD_ID);

    const init = calls[0]?.init ?? {};
    expect(calls[0]?.url).toBe(`/api/v1/threads/${THREAD_ID}`);
    expect(init.method).toBe("DELETE");
    expect(init.body).toBeUndefined();
    expect(headerOf(init, "content-type")).toBeNull();
    expect(headerOf(init, "authorization")).toBe(`Bearer ${TOKEN}`);
  });

  it("updateSuggestion posts the suggestion's view as JSON", async () => {
    const { fetchImpl, calls } = mockFetch([() => new Response(null, { status: 204 })]);

    const view = { status: "failed", messageKey: "suggestion.failed.office_error" } as const;
    await client(fetchImpl).updateSuggestion(THREAD_ID, "r-s1 /x", view);

    const init = calls[0]?.init ?? {};
    expect(calls[0]?.url).toBe(`/api/v1/threads/${THREAD_ID}/suggestions/r-s1%20%2Fx`);
    expect(init.method).toBe("POST");
    expect(headerOf(init, "content-type")).toBe("application/json");
    expect(headerOf(init, "authorization")).toBe(`Bearer ${TOKEN}`);
    expect(bodyOf(init)).toEqual(view);
  });

  it("updateSuggestion rejects with the service's status and code", async () => {
    const body = { code: "protocol_error", message: "Unknown suggestion", correlationId: "req-4" };
    const { fetchImpl } = mockFetch([() => Response.json(body, { status: 404 })]);

    const error = await rejection(client(fetchImpl).updateSuggestion(THREAD_ID, "r-s9", { status: "discarded" }));

    expect(error.kind).toBe("api");
    expect(error.debug).toEqual({ status: 404, code: "protocol_error", correlationId: "req-4" });
  });

  it("the switchable client sends the thread calls to the client it uses now", async () => {
    const before = fakeService().api;
    const after = fakeService().api;
    after.getThread.mockResolvedValue(thread);
    const api = createSwitchableApiClient(before);
    api.use(after);

    await api.listThreads({ agentId: "term-sheet-conformer" });
    await api.getThread(THREAD_ID);
    await api.deleteThread(THREAD_ID);
    await api.updateSuggestion(THREAD_ID, "r-s1", { status: "discarded" });

    expect(after.listThreads).toHaveBeenCalledWith({ agentId: "term-sheet-conformer" });
    expect(after.getThread).toHaveBeenCalledWith(THREAD_ID);
    expect(after.deleteThread).toHaveBeenCalledWith(THREAD_ID);
    expect(after.updateSuggestion).toHaveBeenCalledWith(THREAD_ID, "r-s1", { status: "discarded" });
    for (const fn of [before.listThreads, before.getThread, before.deleteThread, before.updateSuggestion]) {
      expect(fn).not.toHaveBeenCalled();
    }
  });
});

describe("GitHub sign-in", () => {
  const pending = {
    state: "pending",
    userCode: "WDJB-MJHT",
    verificationUri: "https://github.com/login/device",
    expiresAt: "2026-12-08T16:15:00.000Z",
  } as const;

  it("reads, starts, cancels and signs out of the service's GitHub sign-in, without a body", async () => {
    const { fetchImpl, calls } = mockFetch([
      () => Response.json({ state: "signed_out", error: "denied" }),
      () => Response.json(pending),
      () => Response.json({ state: "signed_out" }),
      () => Response.json({ state: "signed_out" }),
    ]);
    const api = client(fetchImpl);

    expect(await api.getGitHubAuth()).toEqual({ state: "signed_out", error: "denied" });
    expect(await api.startGitHubSignIn()).toEqual(pending);
    expect(await api.cancelGitHubSignIn()).toEqual({ state: "signed_out" });
    expect(await api.signOutGitHub()).toEqual({ state: "signed_out" });

    expect(calls.map(({ url, init }) => [init.method ?? "GET", url])).toEqual([
      ["GET", "/api/v1/auth/github"],
      ["POST", "/api/v1/auth/github/device"],
      ["DELETE", "/api/v1/auth/github/device"],
      ["DELETE", "/api/v1/auth/github"],
    ]);
    for (const { init } of calls) {
      expect(init.body).toBeUndefined();
      expect(headerOf(init, "content-type")).toBeNull();
      expect(headerOf(init, "authorization")).toBe(`Bearer ${TOKEN}`);
    }
  });

  it("rejects a status that isn't one, and the service's refusal with its status", async () => {
    const refused = { code: "protocol_error", message: "Already signed in to GitHub", correlationId: "req-9" };
    const { fetchImpl } = mockFetch([
      () => Response.json({ state: "signed_in", token: 42, login: "x".repeat(101) }),
      () => Response.json(refused, { status: 409 }),
    ]);

    expect((await rejection(client(fetchImpl).getGitHubAuth())).kind).toBe("protocol");
    const error = await rejection(client(fetchImpl).startGitHubSignIn());
    expect(error.kind).toBe("api");
    expect(error.debug).toEqual({ status: 409, code: "protocol_error", correlationId: "req-9" });
  });

  it("the switchable client sends the sign-in calls to the client it uses now", async () => {
    const before = fakeService().api;
    const after = fakeService().api;
    after.startGitHubSignIn.mockResolvedValue(pending);
    const api = createSwitchableApiClient(before);
    api.use(after);

    await api.getGitHubAuth();
    await api.startGitHubSignIn();
    await api.cancelGitHubSignIn();
    await api.signOutGitHub();

    const calls = (client: typeof before) =>
      [client.getGitHubAuth, client.startGitHubSignIn, client.cancelGitHubSignIn, client.signOutGitHub].map(
        (fn) => fn.mock.calls.length,
      );
    expect(calls(after)).toEqual([1, 1, 1, 1]);
    expect(calls(before)).toEqual([0, 0, 0, 0]);
  });
});
