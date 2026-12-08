import { createHash, randomUUID, timingSafeEqual } from "node:crypto";
import Fastify, { type FastifyInstance, type FastifyServerOptions } from "fastify";
import type { GitHubAuth } from "./auth/githubAuth";
import type { AgentCatalog } from "./catalog/agentCatalog";
import type { AgentConfig } from "./config";
import { sendApiError } from "./http/apiError";
import type { Library } from "./library/library";
import { registerAgentRoutes } from "./routes/agents";
import { registerAuthRoutes } from "./routes/auth";
import { registerLibraryRoutes } from "./routes/library";
import { registerProviderRoutes } from "./routes/providers";
import { registerThreadRoutes } from "./routes/threads";
import { registerRunRoutes } from "./runs/routes";
import type { ModelCatalog } from "./runner/copilot/models";
import type { RunnerRegistry } from "./runner/types";
import type { ThreadStore } from "./threads/threadStore";

export interface AppDeps {
  config: AgentConfig;
  token: string;
  runners: RunnerRegistry;
  /** The GitHub sign-in Copilot runs with. */
  auth: GitHubAuth;
  /** The Copilot models runs may name. */
  copilotModels: ModelCatalog;
  catalog: AgentCatalog;
  library: Library;
  /** Where runs are saved as threads. */
  threads: ThreadStore;
  /** Fastify logger options; off unless the caller turns it on (server.ts does). */
  logger?: FastifyServerOptions["logger"];
}

const sha256 = (value: string): Buffer => createHash("sha256").update(value).digest();

/** Compares fixed-length digests so the comparison is constant-time whatever the presented token's length. */
function isAuthorized(header: string | undefined, expected: Buffer): boolean {
  const presented = /^Bearer (\S+)$/i.exec(header ?? "")?.[1];
  return presented !== undefined && timingSafeEqual(sha256(presented), expected);
}

function errorFacts(error: unknown): { statusCode?: number; code?: string } {
  if (typeof error !== "object" || error === null) return {};
  const { statusCode, code } = error as { statusCode?: unknown; code?: unknown };
  return {
    ...(typeof statusCode === "number" ? { statusCode } : {}),
    ...(typeof code === "string" ? { code } : {}),
  };
}

export function buildApp(deps: AppDeps): FastifyInstance {
  if (deps.token.length === 0) throw new Error("buildApp needs a non-empty dev token.");
  const expected = sha256(deps.token);

  const app = Fastify({
    logger: deps.logger ?? false,
    genReqId: () => randomUUID(),
    requestIdHeader: false,
    // SSE responses stay open; `close()` must not wait for them (the run store also ends them in preClose).
    forceCloseConnections: true,
    // Malformed URLs (e.g. "/v1/%zz") are rejected before onRequest and the error handler run.
    frameworkErrors: (error, request, reply) => {
      request.log.info({ errCode: error.code }, "rejected request");
      reply.header("x-correlation-id", request.id);
      void sendApiError(reply, 400, "protocol_error", "Invalid request");
    },
  });

  // Every route lives under /v1, so the token is checked on every request. Matching on request.url instead
  // would be bypassable: the router decodes "/%761/health" to "/v1/health" but request.url stays encoded.
  app.addHook("onRequest", async (request, reply) => {
    reply.header("x-correlation-id", request.id);
    if (!isAuthorized(request.headers.authorization, expected)) {
      return sendApiError(reply, 401, "unauthenticated", "Missing or invalid dev token");
    }
  });

  // Error messages can quote request bodies, so neither responses nor logs repeat them.
  app.setErrorHandler((error, request, reply) => {
    const { statusCode, code } = errorFacts(error);
    if (statusCode === 413) return sendApiError(reply, 413, "payload_too_large", "Request body is too large");
    if (statusCode !== undefined && statusCode >= 400 && statusCode < 500) {
      request.log.info({ errCode: code, statusCode }, "rejected request");
      return sendApiError(reply, statusCode, "protocol_error", "Invalid request");
    }
    request.log.error({ errCode: code }, "unexpected error");
    return sendApiError(reply, 500, "server_error", "Unexpected error");
  });

  app.setNotFoundHandler((_request, reply) => sendApiError(reply, 404, "protocol_error", "Unknown endpoint"));

  app.get("/v1/health", () => ({ ok: true }));
  registerAuthRoutes(app, deps);
  registerProviderRoutes(app, deps);
  registerAgentRoutes(app, deps);
  registerLibraryRoutes(app, deps);
  registerThreadRoutes(app, deps);
  registerRunRoutes(app, deps);

  return app;
}
