import { z } from "zod";

export const ApiErrorCode = z.enum([
  "unauthenticated",
  "forbidden",
  "rate_limited",
  "payload_too_large",
  "run_not_found",
  "run_finished",
  "thread_not_found",
  "server_error",
  "unavailable",
  "protocol_error",
  "pane_disconnected",
  "tool_timeout",
  "provider_unavailable",
  "provider_error",
  "budget_exceeded",
  "sign_in_renewed",
  "token_rejected",
  "quota_exceeded",
  "service_stopped",
]);
export type ApiErrorCode = z.infer<typeof ApiErrorCode>;

export const ApiError = z.object({
  code: ApiErrorCode,
  message: z.string(),
  retryAfterSec: z.number().nonnegative().optional(),
  correlationId: z.string(),
});
export type ApiError = z.infer<typeof ApiError>;
