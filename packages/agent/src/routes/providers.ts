import { ProviderId, type ProviderInfo, type ProvidersResponse } from "@counsel/shared";
import type { FastifyInstance } from "fastify";
import type { GitHubAuth } from "../auth/githubAuth";
import type { AgentConfig } from "../config";
import type { ModelCatalog } from "../runner/copilot/models";
import type { RunnerRegistry } from "../runner/types";

/**
 * A provider is available when it is ready to run (mock always is; Copilot once signed in to GitHub, or given
 * `GITHUB_TOKEN`; the others once configured) and a runner is registered for it. Copilot's models are listed only
 * when it is available; the others offer their configured model.
 */
export async function listProviders(
  config: AgentConfig,
  runners: RunnerRegistry,
  auth: Pick<GitHubAuth, "status">,
  copilotModels: ModelCatalog,
): Promise<ProvidersResponse> {
  const { state } = await auth.status();
  const signedIn = state === "signed_in" || state === "env";
  const providers = await Promise.all(
    ProviderId.options.map(async (id): Promise<ProviderInfo> => {
      const settings = id === "mock" ? undefined : config.providers[id];
      const ready = id === "mock" || (id === "copilot" ? signedIn : settings !== undefined);
      const available = ready && runners.get(id) !== undefined;
      if (id === "copilot") return { id, available, models: available ? await copilotModels.list() : [] };
      return { id, available, models: settings?.model ? [{ id: settings.model, name: settings.model }] : [] };
    }),
  );
  return { default: config.defaultProvider, providers };
}

export function registerProviderRoutes(
  app: FastifyInstance,
  deps: { config: AgentConfig; runners: RunnerRegistry; auth: GitHubAuth; copilotModels: ModelCatalog },
): void {
  app.get(
    "/v1/providers",
    (): Promise<ProvidersResponse> => listProviders(deps.config, deps.runners, deps.auth, deps.copilotModels),
  );
}
