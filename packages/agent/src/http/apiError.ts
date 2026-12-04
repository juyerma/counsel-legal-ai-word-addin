import type { ApiError, ApiErrorCode } from "@counsel/shared";
import type { FastifyReply } from "fastify";

/** Sends an `ApiError` body that repeats the request's correlation id. */
export function sendApiError(reply: FastifyReply, status: number, code: ApiErrorCode, message: string): FastifyReply {
  const body: ApiError = { code, message, correlationId: reply.request.id };
  return reply.code(status).send(body);
}
