export type HostKind = "word" | "outlook";
export type ProbeHost = HostKind | "both";
export type ProbeStatus = "pass" | "fail" | "info" | "skip" | "error";

export interface ProbeOutcome {
  status: ProbeStatus;
  summary: string;
  data: unknown;
}

export interface SerializedError {
  kind: "OfficeExtension.Error" | "Office.Error" | "Error" | "unknown";
  name?: string;
  code?: string | number;
  message: string;
  debugInfo?: {
    code?: string;
    message?: string;
    errorLocation?: string;
    statement?: string;
    surroundingStatements?: string[];
    innerError?: unknown;
  };
  stack?: string[];
}

export interface ProbeContext {
  readonly host: HostKind;
  /** Short progress line shown in the UI while the probe runs. */
  status(message: string): void;
  /**
   * Shows instructions with a Start/Skip prompt and resolves true when the user clicks Start,
   * false on Skip or timeout.
   */
  prompt(instructions: string, opts?: { timeoutMs?: number; startLabel?: string }): Promise<boolean>;
  /** Shows a countdown while waiting (non-interactive). */
  wait(ms: number, label?: string): Promise<void>;
  readonly origin: string;
}

export interface Probe {
  id: string;
  title: string;
  host: ProbeHost;
  group: string;
  description?: string;
  requires?: ReadonlyArray<readonly [setName: string, version: string]>;
  interactive?: { instructions: string; timeoutMs?: number };
  heavy?: boolean;
  /** Excluded from "Run all automatic" and unchecked by default (e.g. cleanup). */
  manual?: boolean;
  run(ctx: ProbeContext): Promise<ProbeOutcome>;
}

export interface ProbeResult {
  id: string;
  title: string;
  status: ProbeStatus;
  ms: number;
  summary: string;
  data: unknown;
  error?: SerializedError;
  startedAt: string;
}

export interface ResultsDoc {
  schema: 1;
  probeVersion: string;
  runId: string;
  startedAt: string;
  finishedAt: string;
  host: string;
  platform: string;
  officeVersion: string;
  userAgent: string;
  requirementSets: Record<string, boolean>;
  results: ProbeResult[];
}

export const PROBE_VERSION = "0.1.0";
