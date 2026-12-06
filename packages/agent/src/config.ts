import path from "node:path";
import { fileURLToPath } from "node:url";
import { ProviderId } from "@counsel/shared";

/** The `packages/agent` directory, derived from this module's location rather than the working directory. */
export const packageDir = path.resolve(path.dirname(fileURLToPath(import.meta.url)), "..");
export const repoRoot = path.resolve(packageDir, "../..");

/** The Library matter runs fall back on (its term sheet when an agent needs a source and none is attached). */
export const DEFAULT_MATTER = "northwind";

export interface AgentConfig {
  host: "127.0.0.1";
  port: number;
  devTokenFile: string;
  defaultProvider: ProviderId;
  providers: {
    copilot?: { token: string; model?: string };
    anthropic?: { apiKey: string; model: string };
    openai?: { apiKey: string; model: string };
  };
  toolTimeoutMs: number;
  paneDisconnectMs: number;
  heartbeatMs: number;
  runRetentionMs: number;
}

/** Empty or whitespace-only values (e.g. `KEY=` lines in `.env`) count as unset. */
function read(env: NodeJS.ProcessEnv, name: string): string | undefined {
  const value = env[name]?.trim();
  return value ? value : undefined;
}

function readProviders(env: NodeJS.ProcessEnv): AgentConfig["providers"] {
  const providers: AgentConfig["providers"] = {};

  const githubToken = read(env, "GITHUB_TOKEN");
  if (githubToken) {
    const model = read(env, "COUNSEL_COPILOT_MODEL");
    providers.copilot = model ? { token: githubToken, model } : { token: githubToken };
  }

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

  return {
    host: "127.0.0.1",
    port: 4000,
    devTokenFile: tokenFile ? path.resolve(repoRoot, tokenFile) : path.join(repoRoot, ".counsel", "dev-token"),
    defaultProvider: defaultProvider.data,
    providers: readProviders(env),
    toolTimeoutMs: 20_000,
    paneDisconnectMs: 30_000,
    heartbeatMs: 15_000,
    runRetentionMs: 600_000,
    ...overrides,
  };
}
