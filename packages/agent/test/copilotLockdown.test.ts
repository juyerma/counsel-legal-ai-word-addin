import { existsSync, readFileSync } from "node:fs";
import { mkdir, mkdtemp, readdir, rm } from "node:fs/promises";
import { createRequire } from "node:module";
import path from "node:path";
import { fileURLToPath } from "node:url";
import type { SessionEvent } from "@microsoft/copilot-sdk";
import { afterEach, beforeEach, expect, test, vi } from "vitest";
import { createRunRoot, sessionOptions } from "../src/runner/copilot/lockdown";
import { CopilotRuntime } from "../src/runner/copilot/runtime";
import { createCopilotSdk, toSdkTools, type CopilotSessionPort } from "../src/runner/copilot/sdk";
import { COUNSEL_TOOL_NAMES, createCounselTools } from "../src/runner/copilot/tools";
import { harness } from "./helpers/runHarness";

const testDir = path.dirname(fileURLToPath(import.meta.url));
const nodeRequire = createRequire(import.meta.url);
const COUNSEL_TOOLS = [...COUNSEL_TOOL_NAMES].sort();

let parent: string;

beforeEach(async () => {
  parent = await mkdtemp(path.join(testDir, ".tmp-lockdown-"));
});

afterEach(async () => {
  vi.unstubAllEnvs();
  await rm(parent, { recursive: true, force: true });
});

/** The directory of the installed package `name`, found as Node finds it from here; undefined if it isn't installed. */
function installedPackage(name: string): string | undefined {
  return (nodeRequire.resolve.paths(name) ?? [])
    .map((base) => path.join(base, name))
    .find((dir) => existsSync(path.join(dir, "package.json")));
}

/** The package of the runtime the SDK spawns on this machine: one per platform, musl Linux having its own. */
function runtimePackage(): string {
  const { platform, arch } = process;
  if (platform !== "linux") return `@microsoft/copilot-sdk-${platform}-${arch}`;
  const { header } = process.report.getReport() as { header?: { glibcVersionRuntime?: string } };
  return `@microsoft/copilot-sdk-${header?.glibcVersionRuntime === undefined ? "linuxmusl" : "linux"}-${arch}`;
}

/** The version of the runtime the SDK pins and ships. */
function pinnedRuntimeVersion(): string {
  const sdk = installedPackage("@microsoft/copilot-sdk");
  if (sdk === undefined) throw new Error("The Copilot SDK isn't installed.");
  const { copilotCliVersion } = JSON.parse(readFileSync(path.join(sdk, "package.json"), "utf8")) as {
    copilotCliVersion?: string;
  };
  if (copilotCliVersion === undefined) throw new Error("The Copilot SDK doesn't name the runtime it pins.");
  return copilotCliVersion;
}

/**
 * Points every home the runtime could fall back on, outside its root, at `home`: the user's, and the places for
 * config, state, caches and data on Linux, macOS and Windows.
 */
function homeEnv(home: string): NodeJS.ProcessEnv {
  return {
    HOME: home,
    USERPROFILE: home,
    APPDATA: path.join(home, "AppData", "Roaming"),
    LOCALAPPDATA: path.join(home, "AppData", "Local"),
    XDG_CONFIG_HOME: path.join(home, ".config"),
    XDG_STATE_HOME: path.join(home, ".local", "state"),
    XDG_CACHE_HOME: path.join(home, ".cache"),
    XDG_DATA_HOME: path.join(home, ".local", "share"),
  };
}

interface Observed {
  /** The tools the session offered the model, read twice. */
  advertised: string[][];
  sessionId: string;
  /** The version of the runtime that ran the session, as it reports it. */
  runtimeVersion: string;
}

/**
 * Starts `runtime` with no token, so nothing is signed in and no model can be called, and opens a session with
 * Counsel's options and tools. Disconnects the session however that went; the runtime is left for its teardown.
 */
async function openKeylessSession(runtime: CopilotRuntime): Promise<Observed> {
  const workingDirectory = path.join(runtime.root, "work");
  await mkdir(workingDirectory);
  let started: { sessionId: string; copilotVersion: string } | undefined;
  const onEvent = (event: SessionEvent): void => {
    if (event.type === "session.start") started = event.data;
  };
  const tools = createCounselTools(
    harness().ctx,
    { suggestions: 0, citations: 0, toolCalls: 0, drafting: false },
    { context: "", allowQuestions: true, onFirstSuggestion: () => undefined },
  );
  let session: CopilotSessionPort | undefined;
  const advertised: string[][] = [];
  try {
    // An empty token reaches the runtime as none at all.
    const started = await runtime.start(createCopilotSdk(), "", 60_000);
    if (started.kind !== "done") throw new Error(`The runtime didn't start: ${started.kind}.`);
    session = await started.value.createSession(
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
  }
  if (started === undefined) throw new Error("The runtime didn't report the session's start.");
  return { advertised, sessionId: started.sessionId, runtimeVersion: started.copilotVersion };
}

test(
  "a Copilot session offers the model only Counsel's tools and keeps its files in the run's root",
  { timeout: 60_000 },
  async ({ skip }) => {
    const runtimeName = runtimePackage();
    skip(
      installedPackage(runtimeName) === undefined,
      `${runtimeName} isn't installed, so there is no Copilot runtime to start`,
    );
    // As in a shell running the Copilot CLI, which sets that CLI's binary, homes and flags: the run inherits none of
    // them, so the SDK's own runtime runs, and writes only in the run's root.
    vi.stubEnv("COPILOT_CLI_PATH", path.join(parent, "no-copilot-here"));
    vi.stubEnv("COPILOT_HOME", path.join(parent, "shell-copilot-home"));
    vi.stubEnv("COPILOT_CACHE_HOME", path.join(parent, "shell-copilot-cache"));
    vi.stubEnv("COPILOT_CLI_ENABLED_FEATURE_FLAGS", "COUNSEL_TEST_FLAG");
    vi.stubEnv("COPILOT_AGENT_SESSION_ID", "shell-session");
    // With a home of its own that the test can read all of; the run strips its credentials as for any run.
    const home = await mkdtemp(path.join(parent, "home-"));
    for (const [name, value] of Object.entries(homeEnv(home))) vi.stubEnv(name, value);
    const root = await createRunRoot(parent);
    const teardownFailures: unknown[] = [];
    const runtime = new CopilotRuntime({ root, log: { warn: (details) => teardownFailures.push(details) } });
    try {
      const { advertised, sessionId, runtimeVersion } = await openKeylessSession(runtime);
      expect(runtimeVersion).toBe(pinnedRuntimeVersion());
      expect(advertised).toEqual([COUNSEL_TOOLS, COUNSEL_TOOLS]);

      // The runtime names the session's state for the session's id, under its Copilot home: the root...
      const named = (await readdir(root, { recursive: true })).filter((entry) =>
        path.basename(entry).includes(sessionId),
      );
      expect(named, "files named for the session in the root").not.toEqual([]);
      // ...and nothing for the session or the run anywhere else: not in its home, nor next to the root. The root's
      // random name is in every path the runtime was given.
      const markers = [sessionId, path.basename(root)];
      const leaked = (await readdir(home, { recursive: true })).filter((entry) =>
        markers.some((marker) => path.basename(entry).includes(marker)),
      );
      expect(leaked, "files named for the session or the run in the runtime's home").toEqual([]);
      expect((await readdir(parent)).sort()).toEqual([path.basename(home), path.basename(root)].sort());
    } finally {
      // As a run ends: the runtime is stopped and its root deleted.
      await runtime.teardown();
      await rm(home, { recursive: true, force: true });
    }
    expect(existsSync(root)).toBe(false);
    // A slow machine may need the forced stop; what must never fail is removing the root.
    expect(teardownFailures).not.toContainEqual(expect.objectContaining({ step: "remove_root" }));
  },
);
