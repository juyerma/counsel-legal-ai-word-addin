import { ProviderId, type ProviderInfo, type ProvidersResponse } from "@counsel/shared";
import type { FastifyInstance } from "fastify";
import type { GitHubAuth } from "../auth/githubAuth";
import type { AgentConfig } from "../config";
import type { RunnerRegistry } from "../runner/types";

/**
 * A provider is available when it is ready to run (mock always is; Copilot once signed in to GitHub, or given
 * `GITHUB_TOKEN`; the others once configured) and a runner is registered for it.
 */
export async function listProviders(
  config: AgentConfig,
  runners: RunnerRegistry,
  auth: Pick<GitHubAuth, "status">,
): Promise<ProvidersResponse> {
  const { state } = await auth.status();
  const signedIn = state === "signed_in" || state === "env";
  const providers = ProviderId.options.map((id): ProviderInfo => {
    const settings = id === "mock" ? undefined : config.providers[id];
    const ready = id === "mock" || (id === "copilot" ? signedIn : settings !== undefined);
    return {
      id,
      available: ready && runners.get(id) !== undefined,
      models: settings?.model ? [settings.model] : [],
    };
  });
  return { default: config.defaultProvider, providers };
}

export function registerProviderRoutes(
  app: FastifyInstance,
  deps: { config: AgentConfig; runners: RunnerRegistry; auth: GitHubAuth },
): void {
  app.get("/v1/providers", (): Promise<ProvidersResponse> => listProviders(deps.config, deps.runners, deps.auth));
}
