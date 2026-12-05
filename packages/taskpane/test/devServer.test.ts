// @vitest-environment node
import fs from "node:fs/promises";
import type { IncomingHttpHeaders } from "node:http";
import https from "node:https";
import type { AddressInfo } from "node:net";
import path from "node:path";
import { fileURLToPath } from "node:url";
import { createServer, type ViteDevServer } from "vite";
import { afterAll, beforeAll, describe, expect, it, vi } from "vitest";

/**
 * Runs the dev server from the real `vite.config.ts` (with `COUNSEL_INSECURE=1`, as `dev:fake` and e2e do) on a
 * free port, and checks what another local origin can get from it: the pane and `/api` share one origin, so none
 * of its responses may be readable cross-origin, and the agent's token file must never be served.
 */

const testDir = path.dirname(fileURLToPath(import.meta.url));
const packageDir = path.resolve(testDir, "..");
const TOKEN = "dev-server-test-token";
/** Another page on a local origin; Vite's default CORS policy trusts every one of them. */
const OTHER_ORIGIN = "http://evil.localhost:8080";

let dir: string;
let tokenFile: string;
let server: ViteDevServer;
let port: number;

beforeAll(async () => {
  dir = await fs.mkdtemp(path.join(testDir, ".tmp-devserver-"));
  tokenFile = path.join(dir, ".counsel", "dev-token");
  await fs.mkdir(path.dirname(tokenFile));
  await fs.writeFile(tokenFile, TOKEN);
  vi.stubEnv("COUNSEL_INSECURE", "1");
  vi.stubEnv("COUNSEL_DEV_TOKEN_FILE", tokenFile);
  server = await createServer({
    configFile: path.join(packageDir, "vite.config.ts"),
    root: packageDir,
    logLevel: "silent",
    server: { port: 0, watch: null },
    optimizeDeps: { noDiscovery: true },
  });
  await server.listen();
  port = (server.httpServer?.address() as AddressInfo).port;
});

afterAll(async () => {
  await server.close();
  vi.unstubAllEnvs();
  await fs.rm(dir, { recursive: true, force: true });
});

type Reply = { status: number; headers: IncomingHttpHeaders; body: string };

function request(pathname: string, init: { method?: string; headers?: Record<string, string> } = {}): Promise<Reply> {
  return new Promise((resolve, reject) => {
    const options = { host: "localhost", port, path: pathname, method: init.method, headers: init.headers };
    // basic-ssl's throwaway certificate.
    const req = https.request({ ...options, rejectUnauthorized: false }, (res) => {
      let body = "";
      res.setEncoding("utf8");
      res.on("data", (chunk: string) => (body += chunk));
      res.on("end", () => resolve({ status: res.statusCode ?? 0, headers: res.headers, body }));
    });
    req.on("error", reject);
    req.end();
  });
}

describe("dev server", () => {
  it("doesn't let another origin read /config.json", async () => {
    const res = await request("/config.json", { headers: { origin: OTHER_ORIGIN } });

    expect(res.headers["access-control-allow-origin"]).toBeUndefined();
  });

  it("doesn't answer another origin's preflight for /api", async () => {
    const res = await request("/api/v1/runs", {
      method: "OPTIONS",
      headers: {
        origin: OTHER_ORIGIN,
        "access-control-request-method": "POST",
        "access-control-request-headers": "authorization,content-type",
      },
    });

    expect(res.headers["access-control-allow-origin"]).toBeUndefined();
  });

  it.each(["", "?raw"])("doesn't serve the dev token file through /@fs (%s)", async (query) => {
    const res = await request(`/@fs${tokenFile}${query}`);

    expect(res.status).toBe(403);
    expect(res.body).not.toContain(TOKEN);
  });
});
