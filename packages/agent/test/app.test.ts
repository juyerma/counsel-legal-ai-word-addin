import path from "node:path";
import { AgentsResponse, ApiError, ProvidersResponse } from "@counsel/shared";
import type { FastifyInstance } from "fastify";
import { afterEach, describe, expect, it } from "vitest";
import { buildApp } from "../src/app";
import { loadAgentCatalog } from "../src/catalog/agentCatalog";
import { loadConfig, packageDir } from "../src/config";
import { loadLibrary } from "../src/library/library";
import { createRunnerRegistry } from "../src/runner/registry";
import type { AgentRunner, RunnerRegistry } from "../src/runner/types";

const TOKEN = "dGVzdC10b2tlbi10aGF0LWlzLTQzLWNoYXJzLWxvbmc";
const runner: AgentRunner = { run: () => Promise.resolve() };
const catalog = loadAgentCatalog(path.join(packageDir, "agents"));
const library = loadLibrary(path.join(packageDir, "library"));

let app: FastifyInstance | undefined;

function makeApp(
  env: NodeJS.ProcessEnv = {},
  runners: RunnerRegistry = createRunnerRegistry({ mock: runner }),
): FastifyInstance {
  app = buildApp({ config: loadConfig(env), token: TOKEN, runners, catalog, library });
  return app;
}

const auth = { authorization: `Bearer ${TOKEN}` };

afterEach(async () => {
  await app?.close();
  app = undefined;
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
  it("lists agents without their mock scripts", async () => {
    const res = await makeApp().inject({ method: "GET", url: "/v1/agents", headers: auth });
    expect(res.statusCode).toBe(200);
    expect(AgentsResponse.parse(res.json()).agents[0]?.name).toBe("Term Sheet Conformer");
    expect(res.body).not.toContain("rules");
  });
});
