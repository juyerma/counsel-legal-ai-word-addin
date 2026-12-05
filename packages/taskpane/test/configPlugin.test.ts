// @vitest-environment node
import fs from "node:fs/promises";
import http from "node:http";
import type { AddressInfo } from "node:net";
import path from "node:path";
import { fileURLToPath } from "node:url";
import { afterEach, beforeEach, describe, expect, it } from "vitest";
import { configMiddleware, devTokenFile } from "../src/boot/configPlugin";

const testDir = path.dirname(fileURLToPath(import.meta.url));
const expectedRepoRoot = path.resolve(testDir, "../../..");

let dir: string;
let tokenFile: string;
let servers: http.Server[] = [];

beforeEach(async () => {
  dir = await fs.mkdtemp(path.join(testDir, ".tmp-config-"));
  tokenFile = path.join(dir, "dev-token");
});

afterEach(async () => {
  for (const s of servers) {
    s.closeAllConnections();
    await new Promise((resolve) => s.close(resolve));
  }
  servers = [];
  await fs.rm(dir, { recursive: true, force: true });
});

async function listen(handler: http.RequestListener): Promise<string> {
  const s = http.createServer(handler);
  servers.push(s);
  await new Promise<void>((resolve) => s.listen(0, "127.0.0.1", resolve));
  return `http://127.0.0.1:${(s.address() as AddressInfo).port}`;
}

/** A stand-in agent: `/v1/health` answers 200 for `Bearer <accepted token>` and 401 otherwise, like the agent. */
async function fakeAgent(accepted: Set<string>) {
  const authorizations: (string | undefined)[] = [];
  const origin = await listen((req, res) => {
    authorizations.push(req.headers.authorization);
    const token = /^Bearer (\S+)$/.exec(req.headers.authorization ?? "")?.[1];
    res.statusCode = req.url === "/v1/health" && token !== undefined && accepted.has(token) ? 200 : 401;
    res.end();
  });
  return { origin, authorizations };
}

/** Serves `configMiddleware`, falling through to a 418 so pass-through is visible. */
function serve(opts: { agentOrigin: string; timeoutMs?: number }): Promise<string> {
  const middleware = configMiddleware(tokenFile, opts);
  return listen((req, res) =>
    middleware(req, res, () => {
      res.statusCode = 418;
      res.end();
    }),
  );
}

/** An origin that refuses connections: a port that was just released. */
async function deadOrigin(): Promise<string> {
  const s = http.createServer();
  await new Promise<void>((resolve) => s.listen(0, "127.0.0.1", resolve));
  const { port } = s.address() as AddressInfo;
  await new Promise((resolve) => s.close(resolve));
  return `http://127.0.0.1:${port}`;
}

describe("configMiddleware", () => {
  it("serves the API base and the current token, re-read on every request, once the agent accepts it", async () => {
    const agent = await fakeAgent(new Set(["first-token", "second-token"]));
    const base = await serve({ agentOrigin: agent.origin });

    await fs.writeFile(tokenFile, "first-token");
    const first = await fetch(`${base}/config.json`);
    expect(first.status).toBe(200);
    expect(first.headers.get("cache-control")).toBe("no-store");
    expect(await first.json()).toEqual({ apiBase: "/api/v1", devToken: "first-token" });

    await fs.writeFile(tokenFile, "second-token\n");
    const second = await fetch(`${base}/config.json?t=1`);
    expect(await second.json()).toEqual({ apiBase: "/api/v1", devToken: "second-token" });
    expect(agent.authorizations).toEqual(["Bearer first-token", "Bearer second-token"]);
  });

  it("answers 404 when the token file is missing, without asking the agent", async () => {
    const agent = await fakeAgent(new Set());
    const base = await serve({ agentOrigin: agent.origin });

    const res = await fetch(`${base}/config.json`);

    expect(res.status).toBe(404);
    expect(await res.text()).not.toContain("token");
    expect(agent.authorizations).toEqual([]);
  });

  it("answers 404 when the agent rejects the token in the file (a stale token from an earlier agent)", async () => {
    const agent = await fakeAgent(new Set(["current-token"]));
    await fs.writeFile(tokenFile, "stale-token");
    const base = await serve({ agentOrigin: agent.origin });

    const res = await fetch(`${base}/config.json`);

    expect(res.status).toBe(404);
    expect(await res.text()).not.toContain("stale-token");
    expect(agent.authorizations).toEqual(["Bearer stale-token"]);
  });

  it("answers 404 when the agent is unreachable (it was killed and left its token file)", async () => {
    await fs.writeFile(tokenFile, "orphan-token");
    const base = await serve({ agentOrigin: await deadOrigin() });

    const res = await fetch(`${base}/config.json`);

    expect(res.status).toBe(404);
    expect(await res.text()).not.toContain("orphan-token");
  });

  it("answers 404 when the agent doesn't answer within the timeout", async () => {
    const hung = await listen(() => undefined);
    await fs.writeFile(tokenFile, "tok");
    const base = await serve({ agentOrigin: hung, timeoutMs: 50 });

    const res = await fetch(`${base}/config.json`);

    expect(res.status).toBe(404);
  });

  it("passes other paths through", async () => {
    await fs.writeFile(tokenFile, "tok");
    const agent = await fakeAgent(new Set(["tok"]));
    const base = await serve({ agentOrigin: agent.origin });

    expect((await fetch(`${base}/word.html`)).status).toBe(418);
  });
});

describe("devTokenFile", () => {
  it("defaults to <repoRoot>/.counsel/dev-token", () => {
    expect(devTokenFile({})).toBe(path.join(expectedRepoRoot, ".counsel", "dev-token"));
  });

  it("honours COUNSEL_DEV_TOKEN_FILE relative to the repo root, like the agent", () => {
    expect(devTokenFile({ COUNSEL_DEV_TOKEN_FILE: "tmp/token" })).toBe(path.join(expectedRepoRoot, "tmp", "token"));
    expect(devTokenFile({ COUNSEL_DEV_TOKEN_FILE: "/abs/token" })).toBe("/abs/token");
  });
});
