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
let server: http.Server | undefined;

beforeEach(async () => {
  dir = await fs.mkdtemp(path.join(testDir, ".tmp-config-"));
  tokenFile = path.join(dir, "dev-token");
});

afterEach(async () => {
  if (server) await new Promise((resolve) => server?.close(resolve));
  server = undefined;
  await fs.rm(dir, { recursive: true, force: true });
});

/** Serves `configMiddleware(tokenFile)`, falling through to a 418 so pass-through is visible. */
async function serve(): Promise<string> {
  const middleware = configMiddleware(tokenFile);
  const s = http.createServer((req, res) =>
    middleware(req, res, () => {
      res.statusCode = 418;
      res.end();
    }),
  );
  server = s;
  await new Promise<void>((resolve) => s.listen(0, "127.0.0.1", resolve));
  return `http://127.0.0.1:${(s.address() as AddressInfo).port}`;
}

describe("configMiddleware", () => {
  it("serves the API base and the current token, re-read on every request", async () => {
    const base = await serve();

    await fs.writeFile(tokenFile, "first-token");
    const first = await fetch(`${base}/config.json`);
    expect(first.status).toBe(200);
    expect(first.headers.get("cache-control")).toBe("no-store");
    expect(await first.json()).toEqual({ apiBase: "/api/v1", devToken: "first-token" });

    await fs.writeFile(tokenFile, "second-token\n");
    const second = await fetch(`${base}/config.json?t=1`);
    expect(await second.json()).toEqual({ apiBase: "/api/v1", devToken: "second-token" });
  });

  it("answers 404 when the token file is missing", async () => {
    const base = await serve();

    const res = await fetch(`${base}/config.json`);

    expect(res.status).toBe(404);
    expect(await res.text()).not.toContain("token");
  });

  it("passes other paths through", async () => {
    await fs.writeFile(tokenFile, "tok");
    const base = await serve();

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
