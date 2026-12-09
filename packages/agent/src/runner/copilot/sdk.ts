import {
  CopilotClient,
  RuntimeConnection,
  defineTool,
  type CopilotClientOptions,
  type CopilotSession,
  type CreateSessionOptions,
} from "@microsoft/copilot-sdk";
import type { CounselTool } from "./tools";

export type ToolDefinitions = NonNullable<NonNullable<CreateSessionOptions["tools"]>["definitions"]>;

export type ModelSummary = { id: string; name: string; maxPromptTokens?: number };

/** One Copilot session, as the runner uses it. */
export interface CopilotSessionPort {
  /** Sends the lawyer's prompt; resolves once the runtime has accepted it, not when the turn ends. */
  send(prompt: string): Promise<void>;
  /** Rejects rather than hang past a few seconds. */
  abort(): Promise<void>;
  /** Rejects rather than hang past a few seconds. */
  disconnect(): Promise<void>;
  /** The names of the tools the session offers the model, sorted. */
  advertisedTools(): Promise<string[]>;
}

/** How a runtime stopped: cleanly; killed, as it didn't stop cleanly in time; or not at all, as the kill failed too. */
export type StopOutcome = "stopped" | "forced" | "failed";

/** A running Copilot runtime. */
export interface CopilotClientPort {
  createSession(options: CreateSessionOptions): Promise<CopilotSessionPort>;
  /** The models the signed-in account may use: those its policy hasn't disabled. */
  listModels(): Promise<ModelSummary[]>;
  /** Stops the runtime, killing it if it doesn't stop cleanly in time. Never rejects. */
  stop(): Promise<StopOutcome>;
}

export interface CopilotStartOptions {
  token: string;
  /** The runtime's home: everything it writes goes under this directory. */
  baseDirectory: string;
  /** The runtime's whole environment. */
  env: NodeJS.ProcessEnv;
}

export interface CopilotSdk {
  /** Rejects, the runtime killed, if it fails to start or takes longer than a minute. */
  start(options: CopilotStartOptions): Promise<CopilotClientPort>;
}

/** How long a runtime gets to start before it is killed. */
const START_TIMEOUT_MS = 60_000;
/** How long a session gets to abort or disconnect. */
const SESSION_CALL_TIMEOUT_MS = 5_000;
/** How long a runtime gets to stop before it is killed. */
const STOP_TIMEOUT_MS = 10_000;

/** Counsel's tools as the SDK declares them: always offered up front, never left for the model to search for. */
export function toSdkTools(tools: readonly CounselTool[]): ToolDefinitions {
  return tools.map((tool) =>
    defineTool(tool.name, {
      description: tool.description,
      parameters: tool.parameters,
      handler: (args) => tool.handler(args),
      defer: "never",
    }),
  );
}

/**
 * A client for a runtime of its own: spawned over stdio with `baseDirectory` as its home and the directory it starts
 * in, and `env` as its whole environment, with no defaults filled in, signed in with `token` and never with the
 * machine's own GitHub user.
 */
export function clientOptions({ token, baseDirectory, env }: CopilotStartOptions): CopilotClientOptions {
  return {
    mode: "empty",
    runtime: RuntimeConnection.forSpawnedStdio({ baseDirectory, env, workingDirectory: baseDirectory }),
    github: { token, useLoggedInUser: false },
  };
}

function within<T>(promise: Promise<T>, ms: number): Promise<T> {
  let timer: NodeJS.Timeout | undefined;
  const timeout = new Promise<never>((_, reject) => {
    timer = setTimeout(() => reject(new Error(`timed out after ${ms} ms`)), ms);
  });
  return Promise.race([promise, timeout]).finally(() => clearTimeout(timer));
}

function sessionPort(session: CopilotSession): CopilotSessionPort {
  return {
    async send(prompt) {
      await session.send({ prompt });
    },
    abort: () => within(session.abort(), SESSION_CALL_TIMEOUT_MS),
    disconnect: () => within(session.disconnect(), SESSION_CALL_TIMEOUT_MS),
    async advertisedTools() {
      await session.rpc.tools.initializeAndValidate();
      const { tools } = await session.rpc.tools.getCurrentMetadata();
      if (!tools) throw new Error("The session's tools aren't initialized.");
      return tools.map((tool) => tool.name).sort();
    },
  };
}

function clientPort(client: CopilotClient): CopilotClientPort {
  return {
    createSession: async (options) => sessionPort(await client.createSession(options)),
    async listModels() {
      const models = await client.listModels();
      return models
        .filter((model) => model.policy?.state !== "disabled")
        .map(({ id, name, capabilities }) => {
          const maxPromptTokens = capabilities.limits?.max_prompt_tokens;
          return { id, name, ...(maxPromptTokens === undefined ? {} : { maxPromptTokens }) };
        });
    },
    async stop() {
      try {
        const errors = await within(client.stop(), STOP_TIMEOUT_MS);
        if (errors.length === 0) return "stopped";
      } catch {
        // Killed below.
      }
      try {
        await client.forceStop();
        return "forced";
      } catch {
        return "failed";
      }
    },
  };
}

/** The Copilot SDK. Each `start` spawns a runtime of its own (see `clientOptions`). */
export function createCopilotSdk(): CopilotSdk {
  return {
    async start(options) {
      const client = new CopilotClient(clientOptions(options));
      try {
        await within(client.start(), START_TIMEOUT_MS);
      } catch (error) {
        await client.forceStop().catch(() => undefined);
        throw error;
      }
      return clientPort(client);
    },
  };
}
