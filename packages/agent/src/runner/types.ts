import type {
  ApiErrorCode,
  ProviderId,
  QuestionAnswer,
  RunEvent,
  StartRunRequest,
  ThreadRunRecord,
} from "@counsel/shared";
import type { AgentDefinition } from "../catalog/agentCatalog";
import type { Library, LibraryDocument } from "../library/library";
import type { QuestionSpec } from "../runs/questions";
import type { SnapshotIndex } from "../runs/snapshotIndex";

/** Ids, counts and codes only: never document text, prompts, quotes or suggestions. */
export interface RunLog {
  info(details: Record<string, unknown>, message: string): void;
  warn(details: Record<string, unknown>, message: string): void;
}

export interface RunContext {
  runId: string;
  request: StartRunRequest;
  /** The agent `request.agentId` names; undefined for the general assistant. */
  agent?: AgentDefinition;
  /** The Library documents `request.sourceIds` names, in that order. */
  sources: LibraryDocument[];
  /** The thread's earlier runs, oldest first, as saved when this run started; empty for a new thread. */
  history: ThreadRunRecord[];
  library: Library;
  /** `request.snapshot`, indexed by pid. */
  snapshot: SnapshotIndex;
  /** From the `x-mock-scenario` header; only MockRunner reads it. */
  scenario?: string;
  /** Appends to the run's event log. */
  emit(event: RunEvent): void;
  /** Emits `run.failed` with `correlationId = runId`. */
  fail(code: ApiErrorCode, message: string): void;
  /**
   * Asks the lawyer one round of clarifying questions: emits the asking step ("ask-<round>") and a `question` event
   * per question, and resolves with every answer keyed by question id once all are answered. `ask([])` resolves to
   * an empty map at once. Rejects with `signal.reason` if the run ends while waiting.
   */
  ask(questions: QuestionSpec[]): Promise<Map<string, QuestionAnswer>>;
  /** Aborted on cancel or pane disconnect. */
  signal: AbortSignal;
  log: RunLog;
}

export interface AgentRunner {
  run(ctx: RunContext): Promise<void>;
}

export interface RunnerRegistry {
  get(id: ProviderId): AgentRunner | undefined;
  ids(): ProviderId[];
}
