import type { ApiErrorCode, ProviderId, RunEvent } from "@counsel/shared";
import { createQuestionBridge, type QuestionBridge } from "./questions";

export type RunStatus = "running" | "completed" | "failed" | "cancelled";

export interface LoggedEvent {
  id: number;
  event: RunEvent;
}

export interface RunInit {
  id: string;
  provider: ProviderId;
  scenario?: string;
  paneDisconnectMs: number;
  /** Called once, after the terminal event has reached every listener. */
  onTerminal: (run: Run) => void;
}

const terminalStatus: Partial<Record<RunEvent["type"], RunStatus>> = {
  "run.completed": "completed",
  "run.failed": "failed",
  "run.cancelled": "cancelled",
};

export const isTerminalEvent = (event: RunEvent): boolean => terminalStatus[event.type] !== undefined;

/**
 * One run: an append-only event log (ids start at 1), live listeners, pane presence and its clarifying questions.
 * After the terminal event, later events are dropped, the signal is aborted, the questions are closed with the
 * signal's reason and the run holds no timers. The run doesn't keep its request: the snapshot lives only as long as
 * the runner needs it.
 */
export class Run {
  readonly id: string;
  readonly provider: ProviderId;
  readonly scenario: string | undefined;
  readonly events: LoggedEvent[] = [];
  readonly startedAt = performance.now();
  readonly questions: QuestionBridge = createQuestionBridge((event) => this.emit(event));

  private runStatus: RunStatus = "running";
  private readonly controller = new AbortController();
  private readonly listeners = new Set<(entry: LoggedEvent) => void>();
  private readonly paneDisconnectMs: number;
  private readonly onTerminal: (run: Run) => void;
  private connections = 0;
  private disconnectTimer: NodeJS.Timeout | undefined;

  constructor(init: RunInit) {
    this.id = init.id;
    this.provider = init.provider;
    this.scenario = init.scenario;
    this.paneDisconnectMs = init.paneDisconnectMs;
    this.onTerminal = init.onTerminal;
    // No pane is connected yet, so the disconnect clock starts at creation.
    this.armDisconnectTimer();
  }

  get signal(): AbortSignal {
    return this.controller.signal;
  }

  get status(): RunStatus {
    return this.runStatus;
  }

  get terminal(): boolean {
    return this.runStatus !== "running";
  }

  emit(event: RunEvent): void {
    if (this.terminal) return;
    const entry: LoggedEvent = { id: this.events.length + 1, event };
    this.events.push(entry);
    const status = terminalStatus[event.type];
    if (status !== undefined) this.runStatus = status;

    for (const listener of [...this.listeners]) listener(entry);

    if (status !== undefined) {
      clearTimeout(this.disconnectTimer);
      this.disconnectTimer = undefined;
      this.controller.abort();
      this.questions.close(this.signal.reason as Error);
      this.onTerminal(this);
    }
  }

  fail(code: ApiErrorCode, message: string): void {
    this.emit({ type: "run.failed", error: { code, message, correlationId: this.id } });
  }

  cancel(): void {
    this.emit({ type: "run.cancelled" });
  }

  subscribe(listener: (entry: LoggedEvent) => void): () => void {
    this.listeners.add(listener);
    return () => this.listeners.delete(listener);
  }

  /** An events response opened: the pane is present. */
  attach(): void {
    this.connections += 1;
    clearTimeout(this.disconnectTimer);
    this.disconnectTimer = undefined;
  }

  /** An events response closed; with none left open, the disconnect clock restarts. */
  detach(): void {
    this.connections -= 1;
    if (this.connections === 0) this.armDisconnectTimer();
  }

  private armDisconnectTimer(): void {
    if (this.terminal) return;
    this.disconnectTimer = setTimeout(() => {
      this.disconnectTimer = undefined;
      this.fail("pane_disconnected", "The task pane disconnected.");
    }, this.paneDisconnectMs);
  }
}
