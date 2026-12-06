import { CounselError, type Capabilities } from "@counsel/office-gateway";
import type { AgentStepEvent, CitationEvent, HostInfo, RunEvent } from "@counsel/shared";
import { createStore, type StoreApi } from "zustand/vanilla";
import { correlationIdOf, isServiceLost, type ApiClient } from "../api/apiClient";
import type { HostContext } from "../boot/boot";
import { hasString } from "../strings/t";
import { createFrameBatcher, type FrameBatcher, type Raf } from "./frameBatcher";

export type RunStatus = "idle" | "starting" | "streaming" | "completed" | "failed" | "cancelled";
export type RunStep = Pick<AgentStepEvent, "stepId" | "kind" | "label" | "status">;
export type RunCitation = Pick<CitationEvent, "citationId" | "pid" | "quote">;
/** `key` is a string key for `t`. */
export type RunError = { key: string; correlationId?: string };

export type RunState = {
  runId?: string;
  status: RunStatus;
  steps: RunStep[];
  answer: string;
  citations: RunCitation[];
  /** pid → ordinal in the run's snapshot, for the cited paragraphs. */
  ordinals: Record<string, number>;
  error?: RunError;
  /**
   * The run failed because the Counsel service is gone (unreachable, or it rejects the pane's token since it
   * restarted): asking again needs a fresh service config.
   */
  serviceLost: boolean;
  lastEventId: number;
  /**
   * Captures the whole document and starts a run on it. Throws while a run is `starting` or `streaming`. The
   * promise settles once the run stops streaming and never rejects: failures land in `status` and `error`.
   */
  start(input: { prompt: string; agentId?: string }): Promise<void>;
  /**
   * Asks the agent to cancel the active run; `status` becomes `cancelled` when `run.cancelled` arrives. During the
   * snapshot capture nothing has been sent yet, so the run ends `cancelled` without creating it. If the request
   * fails, `error` is set (until the run completes or is cancelled) and the run carries on. Never rejects.
   */
  cancel(): Promise<void>;
  /** Stops consuming the active run's events (on unmount). The run's state is left as it was. */
  dispose(): void;
};

export type RunStoreDeps = {
  api: ApiClient;
  host: HostContext;
  /** Mock runner scenario, sent as `x-mock-scenario`. */
  scenario?: string;
  raf?: Raf;
};

export type RunStore = StoreApi<RunState>;

const GENERIC_ERROR_KEY = "run.failed.generic";
const SERVICE_LOST_KEY = "boot.serviceUnavailable";

const failedEventKey = (code: string): string => {
  const key = `run.failed.${code}`;
  return hasString(key) ? key : GENERIC_ERROR_KEY;
};

const thrownError = (error: unknown): RunError => ({
  key: error instanceof CounselError && hasString(error.userMessageKey) ? error.userMessageKey : GENERIC_ERROR_KEY,
  correlationId: correlationIdOf(error),
});

/** How a run that threw `error` ends. */
const thrownFailure = (error: unknown): Partial<RunState> =>
  isServiceLost(error)
    ? { status: "failed", serviceLost: true, error: { key: SERVICE_LOST_KEY } }
    : { status: "failed", error: thrownError(error) };

function hostInfo(caps: Capabilities): HostInfo {
  return {
    app: caps.host === "outlook" ? "outlook" : "word",
    platform: caps.platform,
    build: caps.build,
    capabilities: { minimumMet: caps.minimumMet, ...(caps.word ?? {}) },
  };
}

/** One run's private bookkeeping; `start` replaces it. */
type Session = {
  runId?: string;
  lastEventId: number;
  readonly controller: AbortController;
  readonly batcher: FrameBatcher;
  /** pid → ordinal in the snapshot sent with the run. */
  snapshotOrdinals: ReadonlyMap<string, number>;
  /**
   * `cancel()` came before the run id was known: during capture the run is never created; once the snapshot is
   * sent, the run is cancelled as soon as its id is known.
   */
  cancelOnCreate: boolean;
  /** The in-flight cancel request. */
  cancelling?: Promise<void>;
  /** The agent accepted the cancel. */
  cancelled: boolean;
  /** Terminal, failed or disposed: the session no longer touches the store, the document or the agent. */
  ended: boolean;
};

/**
 * The task pane's run engine: captures the whole document, starts a run on it and consumes the run's events. The
 * agent reads only that snapshot, so citation ordinals come from it too.
 */
export function createRunStore(deps: RunStoreDeps): RunStore {
  const { api, host, scenario, raf } = deps;
  let session: Session | undefined;

  return createStore<RunState>()((set, get) => {
    /** Applies `patch` only while `s` is the live session. */
    const update = (s: Session, patch: Partial<RunState>) => {
      if (session === s && !s.ended) set(patch);
    };

    /** Flushes buffered answer text, applies the final `patch` and stops consuming events. */
    const end = (s: Session, patch: Partial<RunState>) => {
      if (s.ended) return;
      s.batcher.flush();
      update(s, patch);
      s.ended = true;
      s.controller.abort();
    };

    const requestCancel = (s: Session, runId: string): Promise<void> => {
      const cancelling = api
        .cancelRun(runId)
        .then(
          () => {
            s.cancelled = true;
          },
          (error: unknown) => update(s, { error: thrownError(error) }),
        )
        .finally(() => {
          s.cancelling = undefined;
        });
      s.cancelling = cancelling;
      return cancelling;
    };

    const handle = (s: Session, event: RunEvent) => {
      switch (event.type) {
        case "run.started":
        case "warning":
          return;
        case "agent.step": {
          const step: RunStep = { stepId: event.stepId, kind: event.kind, label: event.label, status: event.status };
          const { steps } = get();
          const known = steps.some((existing) => existing.stepId === step.stepId);
          update(s, {
            steps: known
              ? steps.map((existing) => (existing.stepId === step.stepId ? step : existing))
              : [...steps, step],
          });
          return;
        }
        case "answer.delta":
          s.batcher.push(event.text);
          return;
        case "citation": {
          const ordinal = s.snapshotOrdinals.get(event.pid);
          update(s, {
            citations: [...get().citations, { citationId: event.citationId, pid: event.pid, quote: event.quote }],
            ...(ordinal === undefined ? {} : { ordinals: { ...get().ordinals, [event.pid]: ordinal } }),
          });
          return;
        }
        // A failed cancel's error is stale once the run completes or is cancelled.
        case "run.completed":
          end(s, { status: "completed", error: undefined });
          return;
        case "run.failed":
          end(s, {
            status: "failed",
            error: { key: failedEventKey(event.error.code), correlationId: event.error.correlationId },
          });
          return;
        case "run.cancelled":
          end(s, { status: "cancelled", error: undefined });
          return;
      }
    };

    const run = async (s: Session, input: { prompt: string; agentId?: string }): Promise<void> => {
      try {
        const snapshot = await host.document.captureSnapshot();
        if (s.ended) return;
        // Stop came while the document was being captured: nothing has left the pane, so there is nothing to cancel.
        if (s.cancelOnCreate) {
          end(s, { status: "cancelled", error: undefined });
          return;
        }
        s.snapshotOrdinals = new Map(snapshot.paragraphs.map((p) => [p.pid, p.ordinal]));
        // A snapshot the service rejects (too large, or past the contract's limits) fails the run like any other
        // rejected request: the generic message, and nothing was written.
        const { runId } = await api.createRun(
          {
            ...(input.agentId === undefined ? {} : { agentId: input.agentId }),
            prompt: input.prompt,
            sourceIds: [],
            snapshot,
            host: hostInfo(host.caps),
          },
          { scenario },
        );
        if (s.ended) return;
        s.runId = runId;
        update(s, { runId, status: "streaming" });
        if (s.cancelOnCreate) void requestCancel(s, runId);

        const events = api.streamEvents(runId, { lastEventId: s.lastEventId, signal: s.controller.signal });
        for await (const { id, event } of events) {
          if (s.ended) break;
          if (id <= s.lastEventId) continue;
          s.lastEventId = id;
          update(s, { lastEventId: id });
          handle(s, event);
          if (s.ended) break;
        }
        // The client only stops early by throwing, so this is a protocol fault.
        end(s, { status: "failed", error: { key: failedEventKey("protocol_error") } });
      } catch (error) {
        end(s, thrownFailure(error));
      }
    };

    return {
      status: "idle",
      steps: [],
      answer: "",
      citations: [],
      ordinals: {},
      serviceLost: false,
      lastEventId: 0,

      start(input) {
        const { status } = get();
        if (status === "starting" || status === "streaming") throw new Error("run already active");
        const s: Session = {
          lastEventId: 0,
          controller: new AbortController(),
          batcher: createFrameBatcher((text) => update(s, { answer: get().answer + text }), raf),
          snapshotOrdinals: new Map(),
          cancelOnCreate: false,
          cancelled: false,
          ended: false,
        };
        session = s;
        set({
          runId: undefined,
          status: "starting",
          steps: [],
          answer: "",
          citations: [],
          ordinals: {},
          error: undefined,
          serviceLost: false,
          lastEventId: 0,
        });
        return run(s, input);
      },

      cancel() {
        const s = session;
        if (s === undefined || s.ended || s.cancelled) return Promise.resolve();
        if (s.cancelling !== undefined) return s.cancelling;
        if (s.runId === undefined) {
          s.cancelOnCreate = true;
          return Promise.resolve();
        }
        return requestCancel(s, s.runId);
      },

      dispose() {
        const s = session;
        if (s === undefined || s.ended) return;
        s.ended = true;
        s.controller.abort();
      },
    };
  });
}
