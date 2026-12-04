import type { ApiErrorCode, CreateRunRequest, PaneToolName, ProviderId, RunEvent } from "@counsel/shared";
import type { ServedTexts, ToolOutcome } from "../runner/types";

export type RunStatus = "running" | "completed" | "failed" | "cancelled";

export interface LoggedEvent {
  id: number;
  event: RunEvent;
}

export interface PendingCall {
  name: PaneToolName;
  resolve(outcome: ToolOutcome): void;
  timer: NodeJS.Timeout;
}

export interface RunInit {
  id: string;
  request: CreateRunRequest;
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

const RUN_ENDED: ToolOutcome = { ok: false, code: "cancelled", message: "The run has ended." };

function createServedTexts(): ServedTexts {
  const texts = new Map<string, { text: string; hash: string }>();
  return {
    record(p) {
      texts.set(p.pid, { text: p.text, hash: p.textHash });
    },
    get: (pid) => texts.get(pid),
  };
}

/**
 * One run: an append-only event log (ids start at 1), live listeners, pending pane tool calls and pane presence.
 * After the terminal event, later events are dropped, the signal is aborted, pending tool calls resolve with
 * `cancelled`, and the run holds no timers.
 */
export class Run {
  readonly id: string;
  readonly request: CreateRunRequest;
  readonly provider: ProviderId;
  readonly scenario: string | undefined;
  readonly served = createServedTexts();
  readonly events: LoggedEvent[] = [];
  readonly startedAt = performance.now();

  private runStatus: RunStatus = "running";
  private readonly controller = new AbortController();
  private readonly listeners = new Set<(entry: LoggedEvent) => void>();
  private readonly pending = new Map<string, PendingCall>();
  private readonly settled = new Set<string>();
  private readonly paneDisconnectMs: number;
  private readonly onTerminal: (run: Run) => void;
  private connections = 0;
  private disconnectTimer: NodeJS.Timeout | undefined;

  constructor(init: RunInit) {
    this.id = init.id;
    this.request = init.request;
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
      for (const callId of [...this.pending.keys()]) this.settleCall(callId, RUN_ENDED);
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

  addPendingCall(callId: string, call: PendingCall): void {
    this.pending.set(callId, call);
  }

  pendingCallName(callId: string): PaneToolName | undefined {
    return this.pending.get(callId)?.name;
  }

  /** True when `callId` was issued by this run and has already been resolved (answered, timed out or ended). */
  wasSettled(callId: string): boolean {
    return this.settled.has(callId);
  }

  settleCall(callId: string, outcome: ToolOutcome): void {
    const call = this.pending.get(callId);
    if (call === undefined) return;
    this.pending.delete(callId);
    this.settled.add(callId);
    clearTimeout(call.timer);
    call.resolve(outcome);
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
