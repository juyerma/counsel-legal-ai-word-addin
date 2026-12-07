import { StartRunRequest, SuggestionStatusUpdate, type ThreadsResponse } from "@counsel/shared";
import type { FastifyInstance } from "fastify";
import { z } from "zod";
import { sendApiError } from "../http/apiError";
import { withoutQuery } from "../http/requestLog";
import type { ThreadStore } from "../threads/threadStore";

// An empty parameter is invalid: the pane leaves out the ones it doesn't set.
const ListQuery = z.object({
  docKey: StartRunRequest.shape.docKey,
  agentId: StartRunRequest.shape.agentId,
});

interface ThreadParams {
  Params: { id: string };
}

interface SuggestionParams {
  Params: { id: string; sid: string };
}

/** Request logs leave out the query string; titles, prompts and bodies are never logged. */
const logPathOnly = { logSerializers: { req: withoutQuery } };

/** Saved threads. The store treats any id that isn't one of its UUIDs as not found, so no path is built from one. */
export function registerThreadRoutes(app: FastifyInstance, deps: { threads: ThreadStore }): void {
  const { threads } = deps;

  app.get("/v1/threads", logPathOnly, async (request, reply) => {
    const parsed = ListQuery.safeParse(request.query);
    if (!parsed.success) return sendApiError(reply, 400, "protocol_error", "Invalid thread filter");
    const response: ThreadsResponse = { threads: await threads.list(parsed.data) };
    return response;
  });

  app.get<ThreadParams>("/v1/threads/:id", logPathOnly, async (request, reply) => {
    const thread = await threads.get(request.params.id);
    if (thread === undefined) return sendApiError(reply, 404, "thread_not_found", "Thread not found");
    return thread;
  });

  app.delete<ThreadParams>("/v1/threads/:id", logPathOnly, async (request, reply) => {
    if (!(await threads.delete(request.params.id))) {
      return sendApiError(reply, 404, "thread_not_found", "Thread not found");
    }
    request.log.info({ threadId: request.params.id }, "thread deleted");
    return reply.code(204).send();
  });

  app.post<SuggestionParams>("/v1/threads/:id/suggestions/:sid", logPathOnly, async (request, reply) => {
    const parsed = SuggestionStatusUpdate.safeParse(request.body);
    if (!parsed.success) return sendApiError(reply, 400, "protocol_error", "Invalid suggestion status");
    const { id, sid } = request.params;
    const outcome = await threads.updateSuggestion(id, sid, parsed.data);
    if (outcome === "thread_not_found") return sendApiError(reply, 404, "thread_not_found", "Thread not found");
    if (outcome === "suggestion_not_found") return sendApiError(reply, 404, "protocol_error", "Unknown suggestion");
    request.log.info({ threadId: id, suggestionId: sid, status: parsed.data.status }, "suggestion status saved");
    return reply.code(204).send();
  });
}
