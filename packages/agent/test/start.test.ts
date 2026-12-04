import fs from "node:fs/promises";
import net from "node:net";
import path from "node:path";
import { fileURLToPath } from "node:url";
import { afterEach, beforeEach, describe, expect, it } from "vitest";
import { loadConfig } from "../src/config";
import { createRunnerRegistry } from "../src/runner/registry";
import { startAgent, type RunningAgent } from "../src/startAgent";

const testDir = path.dirname(fileURLToPath(import.meta.url));

let dir: string;
let tokenFile: string;
let agent: RunningAgent | undefined;
let blocker: net.Server | undefined;

beforeEach(async () => {
  dir = await fs.mkdtemp(path.join(testDir, ".tmp-start-"));
  tokenFile = path.join(dir, "dev-token");
});

afterEach(async () => {
  await agent?.stop();
  agent = undefined;
  if (blocker) await new Promise((resolve) => blocker?.close(resolve));
  blocker = undefined;
  await fs.rm(dir, { recursive: true, force: true });
});

function start(port: number): Promise<RunningAgent> {
  return startAgent({
    config: loadConfig({}, { port, devTokenFile: tokenFile }),
    runners: createRunnerRegistry({}),
  });
}

function occupyPort(): Promise<number> {
  return new Promise((resolve, reject) => {
    const server = net.createServer();
    blocker = server;
    server.once("error", reject);
    server.listen(0, "127.0.0.1", () => {
      const address = server.address();
      if (address === null || typeof address === "string") reject(new Error("no port"));
      else resolve(address.port);
    });
  });
}

function portOf(running: RunningAgent): number {
  const address = running.app.server.address();
  if (address === null || typeof address === "string") throw new Error("not listening");
  return address.port;
}

describe("startAgent", () => {
  it("writes a 0600 token file once listening, serves with it, and stop removes it", async () => {
    agent = await start(0);
    const token = await fs.readFile(tokenFile, "utf8");
    expect(token).toMatch(/^[A-Za-z0-9_-]{43}$/);
    expect((await fs.stat(tokenFile)).mode & 0o777).toBe(0o600);

    const res = await fetch(`http://127.0.0.1:${portOf(agent)}/v1/health`, {
      headers: { authorization: `Bearer ${token}` },
    });
    expect(res.status).toBe(200);

    await agent.stop();
    agent = undefined;
    await expect(fs.access(tokenFile)).rejects.toThrow();
  });

  it("listen failure (port in use) leaves the running instance's token file alone", async () => {
    const port = await occupyPort();
    await fs.writeFile(tokenFile, "running-instance-token", { mode: 0o600 });

    await expect(start(port)).rejects.toMatchObject({ code: "EADDRINUSE" });

    expect(await fs.readFile(tokenFile, "utf8")).toBe("running-instance-token");
  });

  it("stop leaves a token file this process did not write", async () => {
    agent = await start(0);
    await fs.writeFile(tokenFile, "newer-token");

    await agent.stop();
    agent = undefined;

    expect(await fs.readFile(tokenFile, "utf8")).toBe("newer-token");
  });
});
