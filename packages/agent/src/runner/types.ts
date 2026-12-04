import type {
  ApiErrorCode,
  CreateRunRequest,
  PaneToolName,
  ParagraphRead,
  ProviderId,
  RunEvent,
} from "@counsel/shared";

export type ToolOutcome = { ok: true; result: unknown } | { ok: false; code: string; message: string };

export interface ServedTexts {
  record(p: ParagraphRead): void;
  get(pid: string): { text: string; hash: string } | undefined;
}

export interface RunContext {
  runId: string;
  request: CreateRunRequest;
  /** From the `x-mock-scenario` header; only MockRunner reads it. */
  scenario?: string;
  /** Appends to the run's event log. */
  emit(event: RunEvent): void;
  /** Emits `run.failed` with `correlationId = runId`. */
  fail(code: ApiErrorCode, message: string): void;
  callTool(name: PaneToolName, args: unknown): Promise<ToolOutcome>;
  /** Recorded from `read_paragraphs` results. */
  served: ServedTexts;
  /** Aborted on cancel or pane disconnect. */
  signal: AbortSignal;
}

export interface AgentRunner {
  run(ctx: RunContext): Promise<void>;
}

export interface RunnerRegistry {
  get(id: ProviderId): AgentRunner | undefined;
  ids(): ProviderId[];
}
