import { CounselError, type Capabilities } from "@counsel/office-gateway";
import type { AgentStepEvent, CitationEvent, HostInfo, RunEvent, RunScope, ToolCallEvent } from "@counsel/shared";
import { createStore, type StoreApi } from "zustand/vanilla";
import { correlationIdOf, isServiceLost, type ApiClient } from "../api/apiClient";
import type { HostContext } from "../boot/boot";
import { hasString } from "../strings/t";
import { createFrameBatcher, type FrameBatcher, type Raf } from "./frameBatcher";
import type { ServedTextRegister } from "./servedTexts";
import { executeTool } from "./toolExecutor";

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
  error?: RunError;
  /**
   * The run failed because the Counsel service is gone (unreachable, or it rejects the pane's token since it
   * restarted): asking again needs a fresh service config.
   */
  serviceLost: boolean;
  lastEventId: number;
  /**
   * Starts an Ask run. Throws while a run is `starting` or `streaming`. The promise settles once the run stops
   * streaming and never rejects: failures land in `status` and `error`.
   */
  startAsk(instruction: string, scope: "document" | "selection"): Promise<void>;
  /**
   * Asks the agent to cancel the active run; `status` becomes `cancelled` when `run.cancelled` arrives. If the
   * request fails, `error` is set (until the run completes or is cancelled) and the run carries on. Never rejects.
   */
  cancel(): Promise<void>;
  /** Stops consuming the active run's events (on unmount). The run's state is left as it was. */
  dispose(): void;
};

export type RunStoreDeps = {
  api: ApiClient;
  host: HostContext;
  served: ServedTextRegister;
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

/** One run's private bookkeeping; `startAsk` replaces it. */
type Session = {
  runId?: string;
  lastEventId: number;
  readonly controller: AbortController;
  readonly batcher: FrameBatcher;
  /** The tail of the serial tool-call chain. */
  tools: Promise<void>;
  /** `cancel()` came before the run id was known: cancel as soon as it is. */
  cancelOnCreate: boolean;
  /** The in-flight cancel request. */
  cancelling?: Promise<void>;
  /** The agent accepted the cancel. */
  cancelled: boolean;
  /** Terminal, failed or disposed: the session no longer touches the store, the document or the agent. */
  ended: boolean;
};

/**
 * The task pane's run engine: starts an Ask run, consumes its events, executes the model's document tool calls
 * one at a time in arrival order and posts their results back.
 *
 * Tool calls are executed only while the run is live and no cancel is pending or accepted. A call that arrives
 * while a cancel request is in flight waits for its outcome. Once the run has ended or the agent has accepted
 * the cancel, calls are dropped without touching the document and without a reply: the agent has already
 * settled them (it ends pending calls with `cancelled` when the run ends) and rejects results for a finished run.
 */
export function createRunStore(deps: RunStoreDeps): RunStore {
  const { api, host, served, scenario, raf } = deps;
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

    const mayRunTools = async (s: Session): Promise<boolean> => {
      if (s.cancelling !== undefined) await s.cancelling;
      return !s.ended && !s.cancelled;
    };

    const runTool = async (s: Session, runId: string, call: ToolCallEvent): Promise<void> => {
      if (!(await mayRunTools(s))) return;
      const result = await executeTool(call, { document: host.document, served, runId });
      if (!(await mayRunTools(s))) return;
      try {
        await api.postToolResult(runId, result);
      } catch (error) {
        // The agent settles an unanswered call itself (tool_timeout), and the stream reports how the run ends,
        // unless the agent is gone: then nothing will.
        if (isServiceLost(error)) end(s, thrownFailure(error));
      }
    };

    const enqueueTool = (s: Session, call: ToolCallEvent) => {
      const { runId } = s;
      if (runId === undefined) return;
      // executeTool never rejects; the catch keeps one unexpected failure from stalling every later call.
      s.tools = s.tools.then(() => runTool(s, runId, call)).catch(() => undefined);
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
        case "citation":
          update(s, {
            citations: [...get().citations, { citationId: event.citationId, pid: event.pid, quote: event.quote }],
          });
          return;
        case "tool.call":
          enqueueTool(s, event);
          return;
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

    const scopeFor = async (scope: "document" | "selection"): Promise<RunScope> => {
      if (scope === "document") return { kind: "document" };
      const { pids, text } = await host.document.getSelection();
      // Word always reports the caret's paragraph: a selection without text is just the caret.
      return text.trim() !== "" && pids.length > 0 ? { kind: "selection", pids } : { kind: "document" };
    };

    const run = async (s: Session, instruction: string, scope: "document" | "selection"): Promise<void> => {
      try {
        const { runId } = await api.createRun(
          {
            mode: "ask",
            instruction,
            scope: await scopeFor(scope),
            prefs: { applyMode: "reviewFirst" },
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
      serviceLost: false,
      lastEventId: 0,

      startAsk(instruction, scope) {
        const { status } = get();
        if (status === "starting" || status === "streaming") throw new Error("run already active");
        if (session?.runId !== undefined) served.clear(session.runId);
        const s: Session = {
          lastEventId: 0,
          controller: new AbortController(),
          batcher: createFrameBatcher((text) => update(s, { answer: get().answer + text }), raf),
          tools: Promise.resolve(),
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
          error: undefined,
          serviceLost: false,
          lastEventId: 0,
        });
        return run(s, instruction, scope);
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
