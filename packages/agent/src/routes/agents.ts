import type { AgentsResponse } from "@counsel/shared";
import type { FastifyInstance } from "fastify";
import type { AgentCatalog } from "../catalog/agentCatalog";

export function registerAgentRoutes(app: FastifyInstance, deps: { catalog: AgentCatalog }): void {
  app.get("/v1/agents", (): AgentsResponse => ({ agents: deps.catalog.list() }));
}
