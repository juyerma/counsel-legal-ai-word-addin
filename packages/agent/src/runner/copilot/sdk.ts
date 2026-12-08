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
  abort(): Promise<void>;
  disconnect(): Promise<void>;
  /** The names of the tools the session offers the model, sorted. */
  advertisedTools(): Promise<string[]>;
}

/** A running Copilot runtime. */
export interface CopilotClientPort {
  createSession(options: CreateSessionOptions): Promise<CopilotSessionPort>;
  /** The models the signed-in account may use: those its policy hasn't disabled. */
  listModels(): Promise<ModelSummary[]>;
  /** Stops the runtime, forcing it if it doesn't stop cleanly. Never rejects. */
  stop(): Promise<void>;
}

export interface CopilotStartOptions {
  token: string;
  /** The runtime's home: everything it writes goes under this directory. */
  baseDirectory: string;
  /** The runtime's whole environment. */
  env: NodeJS.ProcessEnv;
}

export interface CopilotSdk {
  start(options: CopilotStartOptions): Promise<CopilotClientPort>;
}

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
 * A client for a runtime of its own: spawned over stdio with `baseDirectory` as its home and `env` as its whole
 * environment, with no defaults filled in, signed in with `token` and never with the machine's own GitHub user.
 */
export function clientOptions({ token, baseDirectory, env }: CopilotStartOptions): CopilotClientOptions {
  return {
    mode: "empty",
    runtime: RuntimeConnection.forSpawnedStdio({ baseDirectory, env }),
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
    abort: () => session.abort(),
    disconnect: () => session.disconnect(),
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
        if (errors.length > 0) await client.forceStop();
      } catch {
        await client.forceStop().catch(() => undefined);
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
        await client.start();
      } catch (error) {
        await client.forceStop().catch(() => undefined);
        throw error;
      }
      return clientPort(client);
    },
  };
}
