import type { Dirent } from "node:fs";
import { mkdtemp, readdir, realpath, rm } from "node:fs/promises";
import path from "node:path";
import type { CreateSessionOptions, PermissionHandler, SessionEvent } from "@microsoft/copilot-sdk";
import type { ToolDefinitions } from "./sdk";
import { COUNSEL_TOOL_NAMES } from "./tools";

/** Credentials the runtime could pick up from its environment; the token reaches it only through its options. */
const CREDENTIAL_VARS: readonly string[] = [
  "GITHUB_TOKEN",
  "GH_TOKEN",
  "COPILOT_GITHUB_TOKEN",
  "ANTHROPIC_API_KEY",
  "OPENAI_API_KEY",
];
/**
 * The runtime's own settings, which a shell running the Copilot CLI sets for that CLI: another binary to spawn
 * (`COPILOT_CLI_PATH`), other homes and caches, feature flags. The SDK sets the ones a run needs itself, such as
 * `COPILOT_HOME` from the run's root.
 */
const COPILOT_PREFIX = "COPILOT_";
/** Each run's root is a directory named `counsel-copilot-<random>`. */
const ROOT_PREFIX = "counsel-copilot-";
const NOT_PERMITTED = "This operation is not permitted in Counsel.";
const COUNSEL_TOOLS: readonly string[] = COUNSEL_TOOL_NAMES;

/**
 * `env` without any credential and without any Copilot setting, so the SDK spawns the runtime it pins, configured only
 * by the run; with the runtime's telemetry turned off.
 */
export function runtimeEnv(env: NodeJS.ProcessEnv): NodeJS.ProcessEnv {
  const kept = Object.entries(env).filter(([name]) => {
    const upper = name.toUpperCase();
    return !upper.startsWith(COPILOT_PREFIX) && !CREDENTIAL_VARS.includes(upper);
  });
  return { ...Object.fromEntries(kept), COPILOT_TELEMETRY_DISABLED: "true" };
}

/**
 * Approves each call of one of Counsel's tools, once, and refuses everything else: the shell, files, URLs, MCP,
 * memory, hooks and any other tool.
 */
export const permissionHandler: PermissionHandler = (request) =>
  request.kind === "custom-tool" && COUNSEL_TOOLS.includes(request.toolName)
    ? { kind: "approve-once" }
    : { kind: "reject", feedback: NOT_PERMITTED };

export interface SessionInput {
  /** Omitted, the runtime picks its default. */
  model?: string;
  /** A directory of the run's own, inside its root. */
  workingDirectory: string;
  /** Replaces the runtime's own system prompt entirely. */
  systemPrompt: string;
  /** Counsel's tools, the only ones the session offers. */
  tools: ToolDefinitions;
  token?: string;
  onEvent: (event: SessionEvent) => void;
}

/**
 * A session that can do nothing but answer and call `tools`: Counsel's system prompt in place of the runtime's,
 * only `tools` offered, every other permission refused, no memory shared with other sessions and no telemetry.
 * Throws if `tools` holds anything but Counsel's own tools.
 */
export function sessionOptions(input: SessionInput): CreateSessionOptions {
  const { model, workingDirectory, systemPrompt, tools, token, onEvent } = input;
  const names = tools.map((tool) => tool.name);
  const foreign = names.filter((name) => !COUNSEL_TOOLS.includes(name));
  if (foreign.length > 0) throw new Error(`A Copilot session offers only Counsel's tools, not ${foreign.join(", ")}.`);
  return {
    ...(model === undefined ? {} : { model }),
    workingDirectory,
    systemMessage: { mode: "replace", content: systemPrompt },
    tools: { definitions: tools, availableTools: names },
    permissions: { onRequest: permissionHandler },
    state: { infiniteSessions: { enabled: true }, enableCrossSessionStore: false },
    github: { telemetryEnabled: false, ...(token === undefined ? {} : { token }) },
    events: { streaming: true, onEvent },
  };
}

/** Makes a run's root under `parent`: a new `counsel-copilot-*` directory only its owner can read. */
export async function createRunRoot(parent: string): Promise<string> {
  // The real path, as the runtime resolves the paths it is given.
  return realpath(await mkdtemp(path.join(parent, ROOT_PREFIX)));
}

/**
 * Deletes the run roots directly under `parent` that a run didn't get to delete (the service stopped mid-run, or
 * crashed), and returns how many it deleted. Only directories named `counsel-copilot-*` are touched.
 */
export async function removeStaleRoots(parent: string): Promise<number> {
  let entries: Dirent[];
  try {
    entries = await readdir(parent, { withFileTypes: true });
  } catch {
    return 0;
  }
  const stale = entries.filter((entry) => entry.isDirectory() && entry.name.startsWith(ROOT_PREFIX));
  const removed = await Promise.all(
    stale.map((entry) =>
      rm(path.join(parent, entry.name), { recursive: true, force: true }).then(
        () => true,
        () => false,
      ),
    ),
  );
  return removed.filter(Boolean).length;
}
