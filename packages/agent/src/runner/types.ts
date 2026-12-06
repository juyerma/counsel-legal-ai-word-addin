import type { ApiErrorCode, ProviderId, RunEvent, StartRunRequest } from "@counsel/shared";
import type { AgentDefinition } from "../catalog/agentCatalog";
import type { Library, LibraryDocument } from "../library/library";
import type { SnapshotIndex } from "../runs/snapshotIndex";

export interface RunContext {
  runId: string;
  request: StartRunRequest;
  /** The agent `request.agentId` names; undefined for the general assistant. */
  agent?: AgentDefinition;
  /** The Library documents `request.sourceIds` names, in that order. */
  sources: LibraryDocument[];
  library: Library;
  /** `request.snapshot`, indexed by pid. */
  snapshot: SnapshotIndex;
  /** From the `x-mock-scenario` header; only MockRunner reads it. */
  scenario?: string;
  /** Appends to the run's event log. */
  emit(event: RunEvent): void;
  /** Emits `run.failed` with `correlationId = runId`. */
  fail(code: ApiErrorCode, message: string): void;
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
