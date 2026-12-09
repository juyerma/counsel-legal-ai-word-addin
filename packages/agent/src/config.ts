import path from "node:path";
import { fileURLToPath } from "node:url";
import { ProviderId } from "@counsel/shared";
import { DEFAULT_GITHUB_CLIENT_ID } from "./auth/githubApp";

/** The `packages/agent` directory, derived from this module's location rather than the working directory. */
export const packageDir = path.resolve(path.dirname(fileURLToPath(import.meta.url)), "..");
export const repoRoot = path.resolve(packageDir, "../..");

export interface AgentConfig {
  host: "127.0.0.1";
  port: number;
  devTokenFile: string;
  /** Where saved threads live, one `<id>.json` file each. */
  threadsDir: string;
  defaultProvider: ProviderId;
  /** Signing in to GitHub, whose token Copilot runs with. */
  github: {
    /** The GitHub App the device flow signs in to. */
    clientId: string;
    baseUrl: string;
    apiBaseUrl: string;
    /** `GITHUB_TOKEN`: when set, it is used instead of a sign-in from the pane. */
    envToken?: string;
    /** Where the sign-in is kept: the OS keychain, or memory (lost on restart) for tests and CI. */
    secretStore: "keychain" | "memory";
  };
  providers: {
    /**
     * `timeoutMs`: a Copilot run still going after this long is stopped. `sectionTokens`: a run whose system prompt
     * would be longer than this many tokens reviews the document in sections; by default, a limit from the model.
     */
    copilot: { model?: string; timeoutMs: number; sectionTokens?: number };
    anthropic?: { apiKey: string; model: string };
    openai?: { apiKey: string; model: string };
  };
  paneDisconnectMs: number;
  heartbeatMs: number;
  runRetentionMs: number;
}

/** Empty or whitespace-only values (e.g. `KEY=` lines in `.env`) count as unset. */
function read(env: NodeJS.ProcessEnv, name: string): string | undefined {
  const value = env[name]?.trim();
  return value ? value : undefined;
}

function readUrl(env: NodeJS.ProcessEnv, name: string): string | undefined {
  const value = read(env, name);
  if (value === undefined) return undefined;
  const protocol = URL.canParse(value) ? new URL(value).protocol : undefined;
  if (protocol !== "http:" && protocol !== "https:") throw new Error(`${name} must be an http(s) URL.`);
  return value;
}

function readGitHub(env: NodeJS.ProcessEnv): AgentConfig["github"] {
  const secretStore = read(env, "COUNSEL_SECRET_STORE") ?? "keychain";
  if (secretStore !== "keychain" && secretStore !== "memory") {
    throw new Error("COUNSEL_SECRET_STORE must be one of: keychain, memory.");
  }
  const envToken = read(env, "GITHUB_TOKEN");
  return {
    clientId: read(env, "COUNSEL_GITHUB_CLIENT_ID") ?? DEFAULT_GITHUB_CLIENT_ID,
    baseUrl: readUrl(env, "COUNSEL_GITHUB_URL") ?? "https://github.com",
    apiBaseUrl: readUrl(env, "COUNSEL_GITHUB_API_URL") ?? "https://api.github.com",
    ...(envToken !== undefined && { envToken }),
    secretStore,
  };
}

/** Ten minutes. */
const DEFAULT_COPILOT_TIMEOUT_MS = 600_000;
/**
 * An hour. A run starts with a token that has at least 90 minutes left (the sign-in renews it sooner), so a run
 * this long still ends on a token that works.
 */
const MAX_COPILOT_TIMEOUT_MS = 3_600_000;

function readCopilotTimeoutMs(env: NodeJS.ProcessEnv): number {
  const value = read(env, "COUNSEL_COPILOT_TIMEOUT_MS");
  if (value === undefined) return DEFAULT_COPILOT_TIMEOUT_MS;
  const ms = /^\d+$/.test(value) ? Number(value) : NaN;
  if (!(ms > 0 && ms <= MAX_COPILOT_TIMEOUT_MS)) {
    throw new Error(
      `COUNSEL_COPILOT_TIMEOUT_MS must be a whole number of milliseconds from 1 to ${MAX_COPILOT_TIMEOUT_MS}.`,
    );
  }
  return ms;
}

function readSectionTokens(env: NodeJS.ProcessEnv): number | undefined {
  const value = read(env, "COUNSEL_SECTION_TOKENS");
  if (value === undefined) return undefined;
  const tokens = /^\d+$/.test(value) ? Number(value) : NaN;
  if (!(tokens > 0 && Number.isSafeInteger(tokens))) {
    throw new Error("COUNSEL_SECTION_TOKENS must be a whole number of tokens, 1 or more.");
  }
  return tokens;
}

function readProviders(env: NodeJS.ProcessEnv): AgentConfig["providers"] {
  const copilotModel = read(env, "COUNSEL_COPILOT_MODEL");
  const timeoutMs = readCopilotTimeoutMs(env);
  const sectionTokens = readSectionTokens(env);
  const providers: AgentConfig["providers"] = {
    copilot: {
      ...(copilotModel === undefined ? {} : { model: copilotModel }),
      timeoutMs,
      ...(sectionTokens === undefined ? {} : { sectionTokens }),
    },
  };

  const anthropicKey = read(env, "ANTHROPIC_API_KEY");
  const anthropicModel = read(env, "COUNSEL_ANTHROPIC_MODEL");
  if (anthropicKey && anthropicModel) providers.anthropic = { apiKey: anthropicKey, model: anthropicModel };

  const openaiKey = read(env, "OPENAI_API_KEY");
  const openaiModel = read(env, "COUNSEL_OPENAI_MODEL");
  if (openaiKey && openaiModel) providers.openai = { apiKey: openaiKey, model: openaiModel };

  return providers;
}

export function loadConfig(env: NodeJS.ProcessEnv, overrides: Partial<AgentConfig> = {}): AgentConfig {
  const host = read(env, "COUNSEL_HOST");
  if (host !== undefined && host !== "127.0.0.1") {
    throw new Error("COUNSEL_HOST must be 127.0.0.1: the agent only listens on loopback.");
  }

  const defaultProvider = ProviderId.safeParse(read(env, "COUNSEL_PROVIDER") ?? "mock");
  if (!defaultProvider.success) {
    throw new Error(`COUNSEL_PROVIDER must be one of: ${ProviderId.options.join(", ")}.`);
  }

  const tokenFile = read(env, "COUNSEL_DEV_TOKEN_FILE");
  const threadsDir = read(env, "COUNSEL_THREADS_DIR");

  return {
    host: "127.0.0.1",
    port: 4000,
    devTokenFile: tokenFile ? path.resolve(repoRoot, tokenFile) : path.join(repoRoot, ".counsel", "dev-token"),
    threadsDir: threadsDir ? path.resolve(repoRoot, threadsDir) : path.join(repoRoot, ".counsel", "threads"),
    defaultProvider: defaultProvider.data,
    github: readGitHub(env),
    providers: readProviders(env),
    paneDisconnectMs: 30_000,
    heartbeatMs: 15_000,
    runRetentionMs: 600_000,
    ...overrides,
  };
}
