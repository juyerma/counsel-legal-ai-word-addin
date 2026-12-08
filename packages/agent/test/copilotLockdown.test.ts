import { existsSync } from "node:fs";
import { mkdir, mkdtemp, readdir, rm } from "node:fs/promises";
import { createRequire } from "node:module";
import os from "node:os";
import path from "node:path";
import { fileURLToPath } from "node:url";
import type { SessionEvent } from "@microsoft/copilot-sdk";
import { afterEach, beforeEach, expect, test } from "vitest";
import { createRunRoot, runtimeEnv, sessionOptions } from "../src/runner/copilot/lockdown";
import {
  createCopilotSdk,
  toSdkTools,
  type CopilotClientPort,
  type CopilotSessionPort,
  type StopOutcome,
} from "../src/runner/copilot/sdk";
import { COUNSEL_TOOL_NAMES, createCounselTools } from "../src/runner/copilot/tools";
import { harness } from "./helpers/runHarness";

const testDir = path.dirname(fileURLToPath(import.meta.url));

/** The Copilot runtime the SDK spawns on this machine, shipped as an optional dependency per platform. */
const RUNTIME_PACKAGE = `@microsoft/copilot-sdk-${process.platform}-${process.arch}`;
const COUNSEL_TOOLS = [...COUNSEL_TOOL_NAMES].sort();

let parent: string;

beforeEach(async () => {
  parent = await mkdtemp(path.join(testDir, ".tmp-lockdown-"));
});

afterEach(async () => {
  await rm(parent, { recursive: true, force: true });
});

function installed(name: string): boolean {
  try {
    createRequire(import.meta.url).resolve(`${name}/package.json`);
    return true;
  } catch {
    return false;
  }
}

/** Where a Copilot runtime keeps its state when it isn't given a home of its own. */
function copilotHomes(): string[] {
  const homes = [path.join(os.homedir(), ".copilot"), process.env.COPILOT_HOME];
  return [...new Set(homes.filter((home): home is string => Boolean(home)).map((home) => path.resolve(home)))];
}

/** The entries of `dirs` (relative to `home`) named for the session `id`, relative to `home`. */
async function namedFor(id: string, home: string, dirs: readonly string[]): Promise<string[]> {
  const found = await Promise.all(
    dirs.map(async (dir) => {
      const names = await readdir(path.join(home, dir)).catch((): string[] => []);
      return names.filter((name) => name.includes(id)).map((name) => path.join(dir, name));
    }),
  );
  return found.flat();
}

interface Observed {
  /** The tools the session offered the model, read twice. */
  advertised: string[][];
  sessionId: string;
  stopped: StopOutcome | undefined;
}

/**
 * Starts the runtime under `root` with no token, so nothing is signed in and no model can be called, and opens a
 * session with Counsel's options and tools. Disconnects the session and stops the runtime however that went.
 */
async function openKeylessSession(root: string): Promise<Observed> {
  const workingDirectory = path.join(root, "work");
  await mkdir(workingDirectory);
  let sessionId: string | undefined;
  const onEvent = (event: SessionEvent): void => {
    if (event.type === "session.start") sessionId = event.data.sessionId;
  };
  const tools = createCounselTools(
    harness().ctx,
    { suggestions: 0, citations: 0, toolCalls: 0, drafting: false },
    { context: "", allowQuestions: true, onFirstSuggestion: () => undefined },
  );
  let client: CopilotClientPort | undefined;
  let session: CopilotSessionPort | undefined;
  let stopped: StopOutcome | undefined;
  const advertised: string[][] = [];
  try {
    // An empty token reaches the runtime as none at all, and the environment holds no credential either.
    client = await createCopilotSdk().start({ token: "", baseDirectory: root, env: runtimeEnv(process.env) });
    session = await client.createSession(
      sessionOptions({
        workingDirectory,
        systemPrompt: "You are Counsel, a careful legal assistant.",
        tools: toSdkTools(tools),
        onEvent,
      }),
    );
    advertised.push(await session.advertisedTools());
    // The tools are initialized by now, so validating them again must leave the list as it is.
    advertised.push(await session.advertisedTools());
  } finally {
    await session?.disconnect().catch(() => undefined);
    stopped = await client?.stop();
  }
  if (sessionId === undefined) throw new Error("The runtime didn't report the session's id.");
  return { advertised, sessionId, stopped };
}

test(
  "a Copilot session offers the model only Counsel's tools and keeps its files in the run's root",
  { timeout: 60_000 },
  async ({ skip }) => {
    skip(!installed(RUNTIME_PACKAGE), `${RUNTIME_PACKAGE} isn't installed, so there is no Copilot runtime to start`);
    const root = await createRunRoot(parent);
    try {
      const { advertised, sessionId, stopped } = await openKeylessSession(root);
      expect(advertised).toEqual([COUNSEL_TOOLS, COUNSEL_TOOLS]);
      expect(stopped).toBe("stopped");

      // The runtime names the session's state for the session's id, under its home: the root...
      const named = (await readdir(root, { recursive: true })).filter((entry) =>
        path.basename(entry).includes(sessionId),
      );
      expect(named, "files named for the session in the root").not.toEqual([]);
      // ...and not in a Copilot home, where it puts them or at the top, nor next to the root.
      const dirs = [...new Set([".", ...named.map((entry) => path.dirname(entry))])];
      for (const home of copilotHomes()) {
        expect(await namedFor(sessionId, home, dirs), `files named for the session in ${home}`).toEqual([]);
      }
      expect(await readdir(parent)).toEqual([path.basename(root)]);
    } finally {
      await rm(root, { recursive: true, force: true });
    }
    expect(existsSync(root)).toBe(false);
  },
);
