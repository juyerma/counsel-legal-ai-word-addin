import type { SerializedError } from "./types";

function stackLines(e: Error): string[] | undefined {
  return e.stack?.split("\n").slice(0, 6).map((l) => l.trim());
}

function isOfficeExtensionError(e: unknown): e is OfficeExtension.Error {
  return typeof OfficeExtension !== "undefined" && typeof OfficeExtension.Error === "function" && e instanceof OfficeExtension.Error;
}

/** Office.AsyncResult errors are plain objects shaped like Office.Error. */
function isOfficeAsyncError(e: unknown): e is Office.Error {
  if (typeof e !== "object" || e === null) return false;
  const r = e as Record<string, unknown>;
  return typeof r.code === "number" && typeof r.name === "string" && typeof r.message === "string";
}

export function serializeError(e: unknown): SerializedError {
  if (isOfficeExtensionError(e)) {
    const d = e.debugInfo;
    return {
      kind: "OfficeExtension.Error",
      name: e.name,
      code: e.code,
      message: e.message,
      debugInfo: d
        ? {
            code: d.code,
            message: d.message,
            errorLocation: d.errorLocation,
            statement: d.statement,
            surroundingStatements: d.surroundingStatements,
            innerError: d.innerError,
          }
        : undefined,
    };
  }
  if (e instanceof AsyncCallError) {
    return { kind: "Office.Error", name: e.officeName, code: e.officeCode, message: e.message };
  }
  if (isOfficeAsyncError(e)) {
    return { kind: "Office.Error", name: e.name, code: e.code, message: e.message };
  }
  if (e instanceof Error) {
    const code = (e as Error & { code?: unknown }).code;
    return {
      kind: "Error",
      name: e.name,
      code: typeof code === "string" || typeof code === "number" ? code : undefined,
      message: e.message,
      stack: stackLines(e),
    };
  }
  return { kind: "unknown", message: String(e) };
}

export function errorCode(e: unknown): string {
  const s = serializeError(e);
  return String(s.code ?? s.name ?? "unknown");
}

/** Error thrown by promisified Office.AsyncResult calls, preserving the Office error fields. */
export class AsyncCallError extends Error {
  constructor(
    readonly officeCode: number | undefined,
    readonly officeName: string | undefined,
    message: string,
  ) {
    super(message);
    this.name = "AsyncCallError";
  }
}

export class TimeoutError extends Error {
  constructor(label: string, ms: number) {
    super(`${label} timed out after ${ms} ms`);
    this.name = "TimeoutError";
  }
}

export type Attempt<T> = { ok: true; value: T; ms: number } | { ok: false; error: SerializedError; ms: number };

/** Runs fn and captures either its value or a serialized error, with timing. */
export async function attempt<T>(fn: () => Promise<T> | T): Promise<Attempt<T>> {
  const t0 = performance.now();
  try {
    const value = await fn();
    return { ok: true, value, ms: round(performance.now() - t0) };
  } catch (e) {
    return { ok: false, error: serializeError(e), ms: round(performance.now() - t0) };
  }
}

export function round(n: number, digits = 1): number {
  const f = 10 ** digits;
  return Math.round(n * f) / f;
}

export function withTimeout<T>(p: Promise<T>, ms: number, label: string): Promise<T> {
  return new Promise<T>((resolve, reject) => {
    const timer = setTimeout(() => reject(new TimeoutError(label, ms)), ms);
    p.then(
      (v) => {
        clearTimeout(timer);
        resolve(v);
      },
      (e: unknown) => {
        clearTimeout(timer);
        reject(e);
      },
    );
  });
}

const PARTIAL = Symbol("probePartialData");

/**
 * Runs fn; if it throws, attaches `data` (whatever the probe collected so far) to the error so the
 * runner can still record it alongside the error.
 */
export async function withPartialData<T>(data: unknown, fn: () => Promise<T>): Promise<T> {
  try {
    return await fn();
  } catch (e) {
    if (typeof e === "object" && e !== null) {
      try {
        Object.defineProperty(e, PARTIAL, { value: data, enumerable: false, configurable: true });
      } catch {
        throw new PartialDataError(e, data);
      }
      throw e;
    }
    throw new PartialDataError(e, data);
  }
}

class PartialDataError extends Error {
  constructor(
    readonly inner: unknown,
    readonly data: unknown,
  ) {
    super(String(inner));
  }
}

export function partialDataOf(e: unknown): { error: unknown; data: unknown } {
  if (e instanceof PartialDataError) return { error: e.inner, data: e.data };
  if (typeof e === "object" && e !== null && PARTIAL in e) {
    return { error: e, data: (e as Record<symbol, unknown>)[PARTIAL] };
  }
  return { error: e, data: null };
}
