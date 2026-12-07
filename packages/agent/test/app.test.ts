import path from "node:path";
import { Writable } from "node:stream";
import {
  AgentsResponse,
  ApiError,
  LibraryDoc,
  LibrarySearchResponse,
  MattersResponse,
  ProvidersResponse,
  ThreadsResponse,
} from "@counsel/shared";
import type { FastifyInstance } from "fastify";
import { afterEach, describe, expect, it } from "vitest";
import { buildApp } from "../src/app";
import { loadAgentCatalog } from "../src/catalog/agentCatalog";
import { loadConfig, packageDir } from "../src/config";
import { loadLibrary } from "../src/library/library";
import { createRunnerRegistry } from "../src/runner/registry";
import type { AgentRunner, RunnerRegistry } from "../src/runner/types";
import { tempThreads, type TempThreads } from "./helpers/threads";

const TOKEN = "dGVzdC10b2tlbi10aGF0LWlzLTQzLWNoYXJzLWxvbmc";
const runner: AgentRunner = { run: () => Promise.resolve() };
const catalog = loadAgentCatalog(path.join(packageDir, "agents"));
const library = loadLibrary(path.join(packageDir, "library"));

let app: FastifyInstance | undefined;
let threads: TempThreads | undefined;

function makeApp(
  env: NodeJS.ProcessEnv = {},
  runners: RunnerRegistry = createRunnerRegistry({ mock: runner }),
): FastifyInstance {
  threads = tempThreads();
  app = buildApp({ config: loadConfig(env), token: TOKEN, runners, catalog, library, threads: threads.store });
  return app;
}

const auth = { authorization: `Bearer ${TOKEN}` };

afterEach(async () => {
  await app?.close();
  app = undefined;
  threads?.remove();
  threads = undefined;
});

function expectApiError(
  res: { statusCode: number; headers: Record<string, unknown>; json(): unknown },
  status: number,
  code: string,
): ApiError {
  expect(res.statusCode).toBe(status);
  const body = ApiError.parse(res.json());
  expect(body.code).toBe(code);
  expect(typeof body.correlationId).toBe("string");
  expect(body.correlationId.length).toBeGreaterThan(0);
  expect(res.headers["x-correlation-id"]).toBe(body.correlationId);
  return body;
}

describe("dev-token auth", () => {
  it("401 without token", async () => {
    const res = await makeApp().inject({ method: "GET", url: "/v1/health" });
    expectApiError(res, 401, "unauthenticated");
  });

  it("401 with wrong token", async () => {
    const res = await makeApp().inject({
      method: "GET",
      url: "/v1/health",
      headers: { authorization: `Bearer ${TOKEN.slice(0, -1)}x` },
    });
    expectApiError(res, 401, "unauthenticated");
  });

  it("401 for a percent-encoded /v1 path without token", async () => {
    // Fastify routes "/%761/health" to "/v1/health" while request.url stays encoded.
    const res = await makeApp().inject({ method: "GET", url: "/%761/health" });
    expectApiError(res, 401, "unauthenticated");
  });

  it("200 with token", async () => {
    const res = await makeApp().inject({ method: "GET", url: "/v1/health", headers: auth });
    expect(res.statusCode).toBe(200);
    expect(res.json()).toEqual({ ok: true });
    expect(typeof res.headers["x-correlation-id"]).toBe("string");
  });
});

describe("error bodies", () => {
  it("unknown /v1 route → 404 ApiError", async () => {
    const res = await makeApp().inject({ method: "GET", url: "/v1/nope", headers: auth });
    expectApiError(res, 404, "protocol_error");
  });

  it("malformed URL → 400 protocol_error without echoing the path", async () => {
    const res = await makeApp().inject({ method: "GET", url: "/v1/%zz", headers: auth });
    expectApiError(res, 400, "protocol_error");
    expect(res.body).not.toContain("%zz");
  });

  it("thrown error → 500 server_error without echoing the error message", async () => {
    const a = makeApp();
    a.get("/v1/boom", () => {
      throw new Error("secret clause text");
    });
    const res = await a.inject({ method: "GET", url: "/v1/boom", headers: auth });
    const body = expectApiError(res, 500, "server_error");
    expect(res.body).not.toContain("secret clause text");
    expect(body.message).toBe("Unexpected error");
  });

  it("malformed JSON body → 400 protocol_error", async () => {
    const a = makeApp();
    a.post("/v1/echo", (req) => req.body);
    const res = await a.inject({
      method: "POST",
      url: "/v1/echo",
      headers: { ...auth, "content-type": "application/json" },
      payload: '{"text": "secret clause text"',
    });
    expectApiError(res, 400, "protocol_error");
    expect(res.body).not.toContain("secret clause text");
  });

  it("oversized body → 413 payload_too_large", async () => {
    const a = makeApp();
    a.post("/v1/echo", (req) => req.body);
    const res = await a.inject({
      method: "POST",
      url: "/v1/echo",
      headers: { ...auth, "content-type": "application/json" },
      payload: JSON.stringify({ text: "x".repeat(2 * 1024 * 1024) }),
    });
    expectApiError(res, 413, "payload_too_large");
  });
});

describe("GET /v1/providers", () => {
  it("providers: mock available, configured-but-unregistered anthropic unavailable", async () => {
    const res = await makeApp({ ANTHROPIC_API_KEY: "sk-test", COUNSEL_ANTHROPIC_MODEL: "claude-test" }).inject({
      method: "GET",
      url: "/v1/providers",
      headers: auth,
    });
    expect(res.statusCode).toBe(200);
    expect(ProvidersResponse.parse(res.json())).toEqual({
      default: "mock",
      providers: [
        { id: "mock", available: true, models: [] },
        { id: "copilot", available: false, models: [] },
        { id: "anthropic", available: false, models: ["claude-test"] },
        { id: "openai", available: false, models: [] },
      ],
    });
  });

  it("a provider needs both configuration and a registered runner", async () => {
    const res = await makeApp(
      { ANTHROPIC_API_KEY: "sk-test", COUNSEL_ANTHROPIC_MODEL: "claude-test", COUNSEL_PROVIDER: "anthropic" },
      createRunnerRegistry({ anthropic: runner, openai: runner }),
    ).inject({ method: "GET", url: "/v1/providers", headers: auth });
    expect(ProvidersResponse.parse(res.json())).toEqual({
      default: "anthropic",
      providers: [
        { id: "mock", available: false, models: [] },
        { id: "copilot", available: false, models: [] },
        { id: "anthropic", available: true, models: ["claude-test"] },
        { id: "openai", available: false, models: [] },
      ],
    });
  });
});

describe("GET /v1/agents", () => {
  it("lists the five agents without their mock scripts", async () => {
    const res = await makeApp().inject({ method: "GET", url: "/v1/agents", headers: auth });
    expect(res.statusCode).toBe(200);
    expect(AgentsResponse.parse(res.json()).agents.map((agent) => agent.name)).toEqual([
      "Clause Benchmarking",
      "Document Review",
      "Key Terms Summary",
      "NDA Review",
      "Term Sheet Conformer",
    ]);
    expect(res.body).not.toContain("rules");
  });
});

describe("Library routes", () => {
  it("GET /v1/library/matters lists the matters", async () => {
    const res = await makeApp().inject({ method: "GET", url: "/v1/library/matters", headers: auth });
    expect(res.statusCode).toBe(200);
    expect(MattersResponse.parse(res.json()).matters[0]).toEqual({ id: "northwind", name: "Northwind · Supply MSA" });
  });

  it("GET /v1/library/search returns results with snippets", async () => {
    const res = await makeApp().inject({
      method: "GET",
      url: "/v1/library/search?q=NET%2045&matter=northwind&type=termSheet&limit=5",
      headers: auth,
    });
    expect(res.statusCode).toBe(200);
    const [result, ...rest] = LibrarySearchResponse.parse(res.json()).results;
    expect(rest).toEqual([]);
    expect(result).toMatchObject({ id: "northwind-term-sheet-v3", matter: "northwind", type: "termSheet" });
    const { text, marks } = result!.snippet;
    expect(marks.map(([s, e]) => text.slice(s, e))).toEqual(["Net", "45"]);
    expect(res.json()).not.toHaveProperty("results.0.text");
  });

  it("GET /v1/library/search without a query lists the documents", async () => {
    const res = await makeApp().inject({ method: "GET", url: "/v1/library/search", headers: auth });
    expect(res.statusCode).toBe(200);
    expect(LibrarySearchResponse.parse(res.json()).results.map((result) => result.id)).toContain(
      "northwind-term-sheet-v3",
    );
  });

  it.each([
    ["an unknown type", "type=memo"],
    ["an empty type", "type="],
    ["a limit of 0", "limit=0"],
    ["a limit over 50", "limit=51"],
    ["a fractional limit", "limit=2.5"],
    ["a limit that isn't a number", "limit=ten"],
    ["a query over 200 characters", `q=${"a".repeat(201)}`],
    ["a repeated query", "q=net&q=45"],
  ])("GET /v1/library/search with %s is 400", async (_name, params) => {
    const res = await makeApp().inject({ method: "GET", url: `/v1/library/search?${params}`, headers: auth });
    expectApiError(res, 400, "protocol_error");
  });

  it("GET /v1/library/search doesn't log the query", async () => {
    let logs = "";
    const stream = new Writable({
      write(chunk: Buffer, _encoding, done) {
        logs += chunk.toString();
        done();
      },
    });
    threads = tempThreads();
    app = buildApp({
      config: loadConfig({}),
      token: TOKEN,
      runners: createRunnerRegistry({ mock: runner }),
      catalog,
      library,
      threads: threads.store,
      logger: { stream },
    });
    const res = await app.inject({ method: "GET", url: "/v1/library/search?q=confidential%20merger", headers: auth });
    expect(res.statusCode).toBe(200);
    expect(logs).toContain("/v1/library/search");
    expect(logs).not.toMatch(/confidential|merger/);
  });

  it("GET /v1/library/docs/:id returns the text; an unknown id is 404", async () => {
    const a = makeApp();
    const res = await a.inject({ method: "GET", url: "/v1/library/docs/northwind-term-sheet-v3", headers: auth });
    expect(res.statusCode).toBe(200);
    const document = LibraryDoc.parse(res.json());
    expect(document).toMatchObject({
      id: "northwind-term-sheet-v3",
      fileName: "Term Sheet v3.pdf",
      matter: "northwind",
    });
    expect(document.text).toContain("Payment terms: Net 45 from receipt of invoice.");

    const missing = await a.inject({ method: "GET", url: "/v1/library/docs/unknown", headers: auth });
    expect(expectApiError(missing, 404, "protocol_error").message).toBe("Unknown document");
  });
});

describe("thread routes", () => {
  it("GET /v1/threads with no threads saved is empty", async () => {
    const res = await makeApp().inject({ method: "GET", url: "/v1/threads", headers: auth });
    expect(res.statusCode).toBe(200);
    expect(ThreadsResponse.parse(res.json())).toEqual({ threads: [] });
  });

  it.each([
    ["an empty docKey", "docKey="],
    ["an empty agentId", "agentId="],
    ["a repeated docKey", "docKey=a&docKey=b"],
    ["a docKey over 200 characters", `docKey=${"k".repeat(201)}`],
  ])("GET /v1/threads with %s is 400", async (_name, params) => {
    const res = await makeApp().inject({ method: "GET", url: `/v1/threads?${params}`, headers: auth });
    expectApiError(res, 400, "protocol_error");
  });

  it.each([
    ["isn't a UUID", "not-a-uuid"],
    ["climbs out of the threads folder", "..%2F..%2Fdev-token"],
    ["is unknown", "00000000-0000-4000-8000-000000000000"],
  ])("a thread id that %s is 404 thread_not_found", async (_name, id) => {
    const a = makeApp();
    expectApiError(await a.inject({ method: "GET", url: `/v1/threads/${id}`, headers: auth }), 404, "thread_not_found");
    expectApiError(
      await a.inject({ method: "DELETE", url: `/v1/threads/${id}`, headers: auth }),
      404,
      "thread_not_found",
    );
    expectApiError(
      await a.inject({
        method: "POST",
        url: `/v1/threads/${id}/suggestions/s1`,
        headers: auth,
        payload: { status: "discarded" },
      }),
      404,
      "thread_not_found",
    );
  });
});
