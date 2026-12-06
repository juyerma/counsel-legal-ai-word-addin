import {
  LibraryDocumentType,
  type LibraryDoc,
  type LibrarySearchResponse,
  type MattersResponse,
} from "@counsel/shared";
import type { FastifyInstance, FastifyRequest } from "fastify";
import { z } from "zod";
import { sendApiError } from "../http/apiError";
import type { Library } from "../library/library";

const SearchQuery = z.object({
  q: z.string().max(200).default(""),
  matter: z.string().min(1).max(100).optional(),
  type: LibraryDocumentType.optional(),
  limit: z.coerce.number().int().min(1).max(50).optional(),
});

/** Fastify's request log line, without the query string: a Library search query is never logged. */
const withoutQuery = (request: FastifyRequest) => ({
  method: request.method,
  url: request.url.split("?")[0],
  host: request.host,
  remoteAddress: request.ip,
  remotePort: request.socket.remotePort,
});

export function registerLibraryRoutes(app: FastifyInstance, deps: { library: Library }): void {
  const { library } = deps;

  app.get("/v1/library/matters", (): MattersResponse => ({ matters: library.matters() }));

  app.get("/v1/library/search", { logSerializers: { req: withoutQuery } }, (request, reply) => {
    const parsed = SearchQuery.safeParse(request.query);
    if (!parsed.success) return sendApiError(reply, 400, "protocol_error", "Invalid search request");
    const response: LibrarySearchResponse = { results: library.search(parsed.data) };
    return response;
  });

  app.get<{ Params: { id: string } }>("/v1/library/docs/:id", (request, reply) => {
    const document: LibraryDoc | undefined = library.get(request.params.id);
    if (document === undefined) return sendApiError(reply, 404, "protocol_error", "Unknown document");
    return document;
  });
}
