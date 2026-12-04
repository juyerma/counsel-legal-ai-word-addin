import { ProviderId, type ProviderInfo, type ProvidersResponse } from "@counsel/shared";
import type { FastifyInstance } from "fastify";
import type { AgentConfig } from "../config";
import type { RunnerRegistry } from "../runner/types";

/** A provider is available when it is configured (mock always is) and a runner is registered for it. */
export function listProviders(config: AgentConfig, runners: RunnerRegistry): ProvidersResponse {
  const providers = ProviderId.options.map((id): ProviderInfo => {
    const settings = id === "mock" ? undefined : config.providers[id];
    const configured = id === "mock" || settings !== undefined;
    return {
      id,
      available: configured && runners.get(id) !== undefined,
      models: settings?.model ? [settings.model] : [],
    };
  });
  return { default: config.defaultProvider, providers };
}

export function registerProviderRoutes(
  app: FastifyInstance,
  deps: { config: AgentConfig; runners: RunnerRegistry },
): void {
  app.get("/v1/providers", (): ProvidersResponse => listProviders(deps.config, deps.runners));
}
