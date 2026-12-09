import type { SessionEvent } from "@microsoft/copilot-sdk";

type SessionError = Extract<SessionEvent, { type: "session.error" }>["data"];

/**
 * Why Copilot failed: the fields of a `session.error` the runner acts on. The runtime's calls (its start, creating a
 * session, sending a prompt, listing models) reject with an error that carries the same fields in its `data`.
 */
export type CopilotProblem = Pick<SessionError, "errorType" | "errorCode" | "statusCode">;

/**
 * What the lawyer can do about a problem: the token was refused (401); the account may not use Copilot (403); it has
 * used up its requests (402); Copilot is rate-limiting it (429); Copilot couldn't be reached; anything else.
 */
export type ProblemKind = "token_refused" | "forbidden" | "quota" | "busy" | "unreachable" | "other";

/** Error types a model call reports when it got no HTTP answer at all. */
const NO_ANSWER_TYPES = new Set(["query", "network", "connection", "timeout"]);
const NETWORK_CODES = new Set(["ECONNREFUSED", "ECONNRESET", "ENOTFOUND", "EAI_AGAIN", "ETIMEDOUT", "ENETUNREACH"]);
/** Gateways answering for a Copilot they couldn't reach. */
const GATEWAY_STATUSES = new Set([502, 503, 504]);

/** The problem a rejected runtime call reports in its error's `data`; undefined when it reports none. */
export function problemOf(error: unknown): CopilotProblem | undefined {
  if (typeof error !== "object" || error === null) return undefined;
  const { data } = error as { data?: unknown };
  if (typeof data !== "object" || data === null) return undefined;
  const { errorType, errorCode, statusCode } = data as Record<string, unknown>;
  if (typeof errorType !== "string" && typeof statusCode !== "number") return undefined;
  return {
    errorType: typeof errorType === "string" ? errorType : "other",
    ...(typeof errorCode === "string" && { errorCode }),
    ...(typeof statusCode === "number" && { statusCode }),
  };
}

/** The HTTP status decides when there is one; otherwise the error type does. */
export function kindOf({ errorType, errorCode, statusCode }: CopilotProblem): ProblemKind {
  if (statusCode === 403 || (statusCode === undefined && errorType === "authorization")) return "forbidden";
  if (statusCode === 401 || errorType === "authentication") return "token_refused";
  if (statusCode === 402 || errorType === "quota") return "quota";
  if (statusCode === 429 || errorType === "rate_limit") return "busy";
  const unreachable =
    statusCode === undefined
      ? NO_ANSWER_TYPES.has(errorType) || NETWORK_CODES.has(errorCode ?? "")
      : GATEWAY_STATUSES.has(statusCode);
  return unreachable ? "unreachable" : "other";
}

/** The problem's error type, which is a short code; anything else is logged as "other". */
export const errorTypeOf = ({ errorType }: CopilotProblem): string =>
  /^[a-z][a-z0-9_]{0,39}$/i.test(errorType) ? errorType : "other";
