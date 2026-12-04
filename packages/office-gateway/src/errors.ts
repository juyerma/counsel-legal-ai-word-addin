export type CounselErrorKind = "office" | "network" | "api" | "protocol" | "unknown";

export type CounselErrorInit = {
  kind: CounselErrorKind;
  userMessageKey: string;
  retryable?: boolean;
  officeCode?: string;
  /** Diagnostics only (raw host/server messages, debug info). Never shown to the user. */
  debug?: unknown;
  /** Developer-facing message; must not contain raw Office messages or document text. */
  message?: string;
};

export class CounselError extends Error {
  readonly kind: CounselErrorKind;
  readonly officeCode?: string;
  readonly retryable: boolean;
  readonly userMessageKey: string;
  readonly debug?: unknown;

  constructor(init: CounselErrorInit) {
    super(init.message ?? (init.officeCode ? `${init.kind} error ${init.officeCode}` : `${init.kind} error`));
    this.name = "CounselError";
    this.kind = init.kind;
    this.officeCode = init.officeCode;
    this.retryable = init.retryable ?? false;
    this.userMessageKey = init.userMessageKey;
    this.debug = init.debug;
  }
}

const RETRYABLE_OFFICE_CODES = new Set([
  "ActivityLimitReached",
  "GeneralException",
  "RequestAborted",
  "ServiceNotAvailable",
  "Conflict",
  "InsertDeleteConflict",
  "RequestPayloadSizeLimitExceeded",
  "ResponsePayloadSizeLimitExceeded",
]);

type OfficeExtensionErrorLike = { name: string; code: string; message?: unknown; debugInfo?: unknown };

// The typings name it "OfficeExtension.Error"; errors thrown by Office at runtime report "RichApi.Error".
function isOfficeExtensionError(e: unknown): e is OfficeExtensionErrorLike {
  if (typeof e !== "object" || e === null) return false;
  const { name, code } = e as { name?: unknown; code?: unknown };
  return (name === "OfficeExtension.Error" || name === "RichApi.Error") && typeof code === "string";
}

export function toCounselError(e: unknown, label?: string): CounselError {
  if (e instanceof CounselError) return e;
  if (isOfficeExtensionError(e)) {
    return new CounselError({
      kind: "office",
      officeCode: e.code,
      retryable: RETRYABLE_OFFICE_CODES.has(e.code),
      userMessageKey: "office.generic",
      message: label ? `${label}: office error ${e.code}` : undefined,
      debug: { label, message: e.message, debugInfo: e.debugInfo },
    });
  }
  return new CounselError({
    kind: "unknown",
    userMessageKey: "office.generic",
    message: label ? `${label}: unknown error` : undefined,
    debug: { label, error: e },
  });
}
