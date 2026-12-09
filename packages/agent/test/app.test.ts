import fs from "node:fs/promises";
import path from "node:path";
import { Writable } from "node:stream";
import { fileURLToPath } from "node:url";
import {
  AgentsResponse,
  ApiError,
  GitHubAuthStatus,
  LibraryDoc,
  LibrarySearchResponse,
  MattersResponse,
  ProvidersResponse,
  ThreadsResponse,
} from "@counsel/shared";
import type { FastifyInstance } from "fastify";
import { afterEach, describe, expect, it, vi } from "vitest";
import { buildApp } from "../src/app";
import type { PollResult } from "../src/auth/deviceFlow";
import type { GitHubAuth } from "../src/auth/githubAuth";
import { createMemoryStore } from "../src/auth/secretStore";
import { loadAgentCatalog } from "../src/catalog/agentCatalog";
import { loadConfig, packageDir } from "../src/config";
import { loadLibrary } from "../src/library/library";
import { createModelCatalog, type ModelCatalog } from "../src/runner/copilot/models";
import { createRunnerRegistry } from "../src/runner/registry";
import type { AgentRunner, RunnerRegistry } from "../src/runner/types";
import { fakeCopilotSdk } from "./helpers/fakeCopilotSdk";
import { DEVICE_CODE, fakeOAuth, LOGIN, testAuth, tokens, USER_CODE } from "./helpers/githubAuth";
import { tempThreads, type TempThreads } from "./helpers/threads";

const testDir = path.dirname(fileURLToPath(import.meta.url));
const TOKEN = "dGVzdC10b2tlbi10aGF0LWlzLTQzLWNoYXJzLWxvbmc";
const runner: AgentRunner = { run: () => Promise.resolve() };
const catalog = loadAgentCatalog(path.join(packageDir, "agents"));
const library = loadLibrary(path.join(packageDir, "library"));
const noModels: ModelCatalog = { list: () => Promise.resolve([]) };

let app: FastifyInstance | undefined;
let threads: TempThreads | undefined;
let github: GitHubAuth | undefined;

/** An app whose GitHub sign-in takes `GITHUB_TOKEN` from `env`, as the service's does. */
function makeApp(
  env: NodeJS.ProcessEnv = {},
  runners: RunnerRegistry = createRunnerRegistry({ mock: runner }),
  signIn: GitHubAuth = testAuth({ envToken: loadConfig(env).github.envToken }),
  copilotModels: ModelCatalog = noModels,
): FastifyInstance {
  threads = tempThreads();
  github = signIn;
  app = buildApp({
    config: loadConfig(env),
    token: TOKEN,
    runners,
    auth: signIn,
    copilotModels,
    catalog,
    library,
    threads: threads.store,
  });
  return app;
}

const auth = { authorization: `Bearer ${TOKEN}` };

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

afterEach(async () => {
  await app?.close();
  app = undefined;
  await github?.close();
  github = undefined;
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
        { id: "anthropic", available: false, models: [{ id: "claude-test", name: "claude-test" }] },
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
        { id: "anthropic", available: true, models: [{ id: "claude-test", name: "claude-test" }] },
        { id: "openai", available: false, models: [] },
      ],
    });
  });

  it.each<[string, NodeJS.ProcessEnv, string | undefined, boolean, boolean]>([
    ["signed out", {}, undefined, true, false],
    ["signed in", {}, JSON.stringify({ ...tokens(Date.now()), login: LOGIN }), true, true],
    ["using GITHUB_TOKEN", { GITHUB_TOKEN: "ghp_test" }, undefined, true, true],
    ["signed in, but no Copilot runner", { GITHUB_TOKEN: "ghp_test" }, undefined, false, false],
  ])("providers reports copilot available only when signed in: %s", async (_name, env, saved, registered, ready) => {
    const runners = createRunnerRegistry(registered ? { mock: runner, copilot: runner } : { mock: runner });
    const signIn = testAuth({ envToken: env.GITHUB_TOKEN, store: createMemoryStore(saved) });
    const list = vi.fn(() => Promise.resolve([{ id: "gpt-5", name: "GPT-5" }]));
    const res = await makeApp(env, runners, signIn, { list }).inject({
      method: "GET",
      url: "/v1/providers",
      headers: auth,
    });
    const copilot = ProvidersResponse.parse(res.json()).providers.find((provider) => provider.id === "copilot");
    expect(copilot).toEqual({ id: "copilot", available: ready, models: ready ? [{ id: "gpt-5", name: "GPT-5" }] : [] });
    expect(list).toHaveBeenCalledTimes(ready ? 1 : 0);
  });

  it("copilot lists the account's models, cached, and the env default", async () => {
    const tmpParent = await fs.mkdtemp(path.join(testDir, ".tmp-models-"));
    try {
      const env = { GITHUB_TOKEN: "ghp_test", COUNSEL_COPILOT_MODEL: "o3-firm" };
      const config = loadConfig(env);
      const signIn = testAuth({ envToken: config.github.envToken });
      const fake = fakeCopilotSdk({
        models: [
          { id: "gpt-5", name: "GPT-5", maxPromptTokens: 128_000 },
          { id: "claude-sonnet-4.5", name: "Claude Sonnet 4.5" },
        ],
      });
      const copilotModels = createModelCatalog({
        sdk: fake.sdk,
        auth: signIn,
        tmpParent,
        defaultModel: config.providers.copilot.model,
        log: { info: () => undefined, warn: () => undefined },
      });
      const a = makeApp(env, createRunnerRegistry({ mock: runner, copilot: runner }), signIn, copilotModels);

      const listed: unknown[] = [];
      for (let call = 0; call < 2; call += 1) {
        const res = await a.inject({ method: "GET", url: "/v1/providers", headers: auth });
        expect(res.body).not.toContain("ghp_test");
        listed.push(ProvidersResponse.parse(res.json()).providers.find((provider) => provider.id === "copilot"));
      }

      const copilot = {
        id: "copilot",
        available: true,
        models: [
          { id: "gpt-5", name: "GPT-5" },
          { id: "claude-sonnet-4.5", name: "Claude Sonnet 4.5" },
          { id: "o3-firm", name: "o3-firm" },
        ],
      };
      expect(listed).toEqual([copilot, copilot]);
      expect(fake.starts.map((start) => start.token)).toEqual(["ghp_test"]);
    } finally {
      await fs.rm(tmpParent, { recursive: true, force: true });
    }
  });
});

describe("GitHub sign-in routes", () => {
  it.each([
    ["GET", "/v1/auth/github"],
    ["POST", "/v1/auth/github/device"],
    ["DELETE", "/v1/auth/github/device"],
    ["DELETE", "/v1/auth/github"],
  ] as const)("%s %s needs the dev token", async (method, url) => {
    expectApiError(await makeApp().inject({ method, url }), 401, "unauthenticated");
  });

  it("signs in with the device flow, cancels and signs out", async () => {
    const a = makeApp();
    const get = async () =>
      GitHubAuthStatus.parse((await a.inject({ method: "GET", url: "/v1/auth/github", headers: auth })).json());

    expect(await get()).toEqual({ state: "signed_out" });
    const started = await a.inject({ method: "POST", url: "/v1/auth/github/device", headers: auth });
    expect(started.statusCode).toBe(200);
    expect(GitHubAuthStatus.parse(started.json())).toMatchObject({ state: "pending", userCode: USER_CODE });
    const cancelled = await a.inject({ method: "DELETE", url: "/v1/auth/github/device", headers: auth });
    expect(GitHubAuthStatus.parse(cancelled.json())).toEqual({ state: "signed_out" });

    const signedOut = await a.inject({ method: "DELETE", url: "/v1/auth/github", headers: auth });
    expect(GitHubAuthStatus.parse(signedOut.json())).toEqual({ state: "signed_out" });
  });

  it.each<[string, NodeJS.ProcessEnv, string | undefined]>([
    ["signed in", {}, JSON.stringify(tokens(Date.now()))],
    ["using GITHUB_TOKEN", { GITHUB_TOKEN: "ghp_test" }, undefined],
  ])("POST /v1/auth/github/device is 409 when %s", async (_name, env, saved) => {
    const signIn = testAuth({ envToken: env.GITHUB_TOKEN, store: createMemoryStore(saved) });
    const res = await makeApp(env, undefined, signIn).inject({
      method: "POST",
      url: "/v1/auth/github/device",
      headers: auth,
    });
    expectApiError(res, 409, "protocol_error");
  });

  it("no auth route or log line contains a token or device code", async () => {
    const logs = captureLogs();
    const warnings: unknown[] = [];
    const pollOnce = vi.fn(
      (): Promise<PollResult> =>
        Promise.resolve(
          pollOnce.mock.calls.length === 1
            ? { kind: "failed", code: "network_error" }
            : { kind: "token", tokens: tokens(Date.now()) },
        ),
    );
    const signIn = testAuth({
      oauth: fakeOAuth({ pollOnce }),
      log: { warn: (details, message) => warnings.push({ details, message }) },
    });
    threads = tempThreads();
    github = signIn;
    app = buildApp({
      config: loadConfig({}),
      token: TOKEN,
      runners: createRunnerRegistry({ mock: runner }),
      auth: signIn,
      copilotModels: noModels,
      catalog,
      library,
      threads: threads.store,
      logger: { stream: logs.stream },
    });
    const a = app;
    const bodies: string[] = [];
    const call = async (method: "GET" | "POST" | "DELETE", url: string) => {
      const res = await a.inject({ method, url, headers: auth });
      bodies.push(res.body);
      return GitHubAuthStatus.parse(res.json());
    };

    expect(await call("POST", "/v1/auth/github/device")).toMatchObject({ state: "pending", userCode: USER_CODE });
    await vi.waitFor(async () => expect(await call("GET", "/v1/auth/github")).toMatchObject({ state: "signed_in" }));
    expect(await call("GET", "/v1/auth/github")).toEqual({ state: "signed_in", login: LOGIN, saved: true });
    expect(await call("DELETE", "/v1/auth/github")).toEqual({ state: "signed_out" });

    const secrets = [DEVICE_CODE, "ghu_access", "ghr_refresh"];
    for (const secret of secrets) expect(bodies.join("\n")).not.toContain(secret);
    expect(warnings).toEqual([{ details: { code: "network_error" }, message: expect.any(String) as string }]);
    const logged = `${logs.text()}\n${JSON.stringify(warnings)}`;
    expect(logged).toContain("/v1/auth/github");
    for (const secret of [...secrets, USER_CODE, LOGIN]) expect(logged).not.toContain(secret);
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
      auth: testAuth(),
      copilotModels: noModels,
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
