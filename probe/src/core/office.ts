import { AsyncCallError } from "./errors";

export function isSetSupported(name: string, version: string): boolean {
  try {
    return !!Office.context?.requirements?.isSetSupported(name, version);
  } catch {
    return false;
  }
}

function range(name: string, from: number, to: number): Array<[string, string]> {
  const out: Array<[string, string]> = [];
  for (let v = from; v <= to; v++) out.push([name, `1.${v}`]);
  return out;
}

/** The requirement sets checked by env.capabilities and recorded in every results file. */
export const REQUIREMENT_SETS: ReadonlyArray<[string, string]> = [
  ...range("WordApi", 1, 10),
  ...range("WordApiDesktop", 1, 5),
  ...range("WordApiHiddenDocument", 3, 6),
  ["WordApiOnline", "1.1"],
  ...range("Mailbox", 1, 16),
  ...range("DialogApi", 1, 2),
  ["DialogOrigin", "1.1"],
  ["NestedAppAuth", "1.1"],
  ["IdentityAPI", "1.3"],
  ["SharedRuntime", "1.1"],
  ["RibbonApi", "1.1"],
  ["DocumentEvents", "1.1"],
];

export function requirementSetMatrix(): Record<string, boolean> {
  const out: Record<string, boolean> = {};
  for (const [name, version] of REQUIREMENT_SETS) out[`${name} ${version}`] = isSetSupported(name, version);
  return out;
}

/** Promisifies a callback-style Office API (Common or Mailbox). */
export function asyncCall<T>(invoke: (callback: (result: Office.AsyncResult<T>) => void) => void): Promise<T> {
  return new Promise<T>((resolve, reject) => {
    try {
      invoke((result) => {
        if (result.status === Office.AsyncResultStatus.Succeeded) resolve(result.value);
        else reject(new AsyncCallError(result.error?.code, result.error?.name, result.error?.message ?? "Async call failed"));
      });
    } catch (e) {
      reject(e);
    }
  });
}

export interface OfficeInfo {
  host: string;
  platform: string;
  officeVersion: string;
}

export function officeInfo(fallbackHost: string): OfficeInfo {
  const diag = Office.context?.diagnostics;
  const mailboxDiag = Office.context?.mailbox?.diagnostics;
  return {
    host: String(diag?.host ?? (mailboxDiag ? "Outlook" : fallbackHost)),
    platform: String(diag?.platform ?? "unknown"),
    officeVersion: String(diag?.version ?? mailboxDiag?.hostVersion ?? "unknown"),
  };
}

export function sleep(ms: number): Promise<void> {
  return new Promise((r) => setTimeout(r, ms));
}

export function yieldToEventLoop(): Promise<void> {
  return new Promise((r) => setTimeout(r, 0));
}
