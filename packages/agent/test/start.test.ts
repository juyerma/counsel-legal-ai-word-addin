import { EventEmitter } from "node:events";
import fs from "node:fs/promises";
import net from "node:net";
import path from "node:path";
import { fileURLToPath } from "node:url";
import { CreateRunResponse, Thread } from "@counsel/shared";
import { afterEach, beforeEach, describe, expect, it, vi } from "vitest";
import { loadAgentCatalog } from "../src/catalog/agentCatalog";
import { loadConfig, packageDir } from "../src/config";
import { loadLibrary } from "../src/library/library";
import { createMockRunner } from "../src/runner/mock/mockRunner";
import { createRunnerRegistry } from "../src/runner/registry";
import type { RunnerRegistry } from "../src/runner/types";
import { handleShutdownSignals } from "../src/shutdown";
import { startAgent, type RunningAgent } from "../src/startAgent";
import { testAuth } from "./helpers/githubAuth";
import { startRequest } from "./helpers/snapshots";

const testDir = path.dirname(fileURLToPath(import.meta.url));
const catalog = loadAgentCatalog(path.join(packageDir, "agents"));
const library = loadLibrary(path.join(packageDir, "library"));

let dir: string;
let tokenFile: string;
let threadsDir: string;
let agent: RunningAgent | undefined;
let blocker: net.Server | undefined;

beforeEach(async () => {
  dir = await fs.mkdtemp(path.join(testDir, ".tmp-start-"));
  tokenFile = path.join(dir, "dev-token");
  threadsDir = path.join(dir, "threads");
});

afterEach(async () => {
  await agent?.stop();
  agent = undefined;
  if (blocker) await new Promise((resolve) => blocker?.close(resolve));
  blocker = undefined;
  await fs.rm(dir, { recursive: true, force: true });
});

function start(
  port: number,
  runners: RunnerRegistry = createRunnerRegistry({}),
  auth = testAuth(),
): Promise<RunningAgent> {
  return startAgent({
    config: loadConfig({}, { port, devTokenFile: tokenFile, threadsDir }),
    runners,
    auth,
    copilotModels: { list: () => Promise.resolve([]) },
    catalog,
    library,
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

  it("saves runs as threads under threadsDir; stop saves a live run's final state", async () => {
    agent = await start(0, createRunnerRegistry({ mock: createMockRunner() }));
    const token = await fs.readFile(tokenFile, "utf8");
    const res = await fetch(`http://127.0.0.1:${portOf(agent)}/v1/runs`, {
      method: "POST",
      headers: { authorization: `Bearer ${token}`, "content-type": "application/json", "x-mock-scenario": "slow" },
      body: JSON.stringify(startRequest()),
    });
    expect(res.status).toBe(201);
    const { runId, threadId } = CreateRunResponse.parse(await res.json());
    const file = path.join(threadsDir, `${threadId}.json`);
    const saved = async (): Promise<Thread> => Thread.parse(JSON.parse(await fs.readFile(file, "utf8")));
    expect((await saved()).runs).toMatchObject([{ runId, status: "running" }]);

    await agent.stop();
    agent = undefined;
    expect((await saved()).runs).toMatchObject([{ runId, status: "failed", error: { code: "service_stopped" } }]);
  });

  it("stop waits for the GitHub sign-in to finish saving", async () => {
    let saved = (): void => undefined;
    const close = vi.fn(() => new Promise<void>((resolve) => (saved = resolve)));
    agent = await start(0, undefined, { ...testAuth(), close });
    let stopped = false;
    const stopping = agent.stop().then(() => (stopped = true));
    agent = undefined;
    await new Promise((resolve) => setTimeout(resolve, 20));

    expect(close).toHaveBeenCalledTimes(1);
    expect(stopped).toBe(false);
    saved();
    await stopping;
    expect(stopped).toBe(true);
  });

  it("stop ends a GitHub sign-in in progress", async () => {
    const auth = testAuth();
    agent = await start(0, undefined, auth);
    const token = await fs.readFile(tokenFile, "utf8");
    const res = await fetch(`http://127.0.0.1:${portOf(agent)}/v1/auth/github/device`, {
      method: "POST",
      headers: { authorization: `Bearer ${token}` },
    });
    expect(await res.json()).toMatchObject({ state: "pending" });

    await agent.stop();
    agent = undefined;
    expect(await auth.status()).toEqual({ state: "signed_out" });
  });

  it("stop leaves a token file this process did not write", async () => {
    agent = await start(0);
    await fs.writeFile(tokenFile, "newer-token");

    await agent.stop();
    agent = undefined;

    expect(await fs.readFile(tokenFile, "utf8")).toBe("newer-token");
  });
});

/** A stand-in for `process`: like Node, a signal that finds no listener kills it. */
function fakeProcess() {
  const emitter = new EventEmitter();
  const exits: number[] = [];
  let killedBy: NodeJS.Signals | undefined;
  return {
    on: (signal: NodeJS.Signals, listener: () => void) => emitter.on(signal, listener),
    exit: (code: number) => {
      exits.push(code);
    },
    deliver(signal: NodeJS.Signals) {
      if (!emitter.emit(signal)) killedBy ??= signal;
    },
    exits,
    get killedBy() {
      return killedBy;
    },
  };
}

describe("handleShutdownSignals", () => {
  it("survives repeated signals (Ctrl-C, then concurrently -k) until its token file is gone; exits once", async () => {
    agent = await start(0);
    const proc = fakeProcess();
    handleShutdownSignals(proc, agent);

    proc.deliver("SIGINT");
    proc.deliver("SIGINT");
    proc.deliver("SIGTERM");
    await vi.waitFor(() => expect(proc.exits).toEqual([0]));
    agent = undefined;

    expect(proc.killedBy).toBeUndefined();
    await expect(fs.access(tokenFile)).rejects.toThrow();
  });
});
