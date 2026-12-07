import type { FastifyRequest } from "fastify";

/** Fastify's request log line, without the query string: a route that takes one never logs it. */
export const withoutQuery = (request: FastifyRequest) => ({
  method: request.method,
  url: request.url.split("?")[0],
  host: request.host,
  remoteAddress: request.ip,
  remotePort: request.socket.remotePort,
});
