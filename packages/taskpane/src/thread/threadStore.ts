import { CounselError, type AppliedRecord, type Capabilities } from "@counsel/office-gateway";
import {
  threadTitle,
  type AgentInfo,
  type AgentStepEvent,
  type CitationEvent,
  type HostInfo,
  type ProviderId,
  type QuestionAnswer,
  type QuestionEvent,
  type RunEvent,
  type StartRunRequest,
  type Suggestion,
  type SuggestionStatus,
  type TextOp,
  type Thread,
  type WarningEvent,
} from "@counsel/shared";
import { createStore, type StoreApi } from "zustand/vanilla";
import { correlationIdOf, isServiceLost, type ApiClient, type ApiErrorDebug } from "../api/apiClient";
import type { HostContext } from "../boot/boot";
import type { SourceRef } from "../composer/composerStore";
import { createFrameBatcher, type FrameBatcher, type Raf } from "../run/frameBatcher";
import type { RunnerSettings } from "../settings/settingsStore";
import { hasString } from "../strings/t";
import { ensureDocKey, existingDocKey } from "./docKey";
import { restoreRuns } from "./restore";

export type RunStatus = "idle" | "starting" | "streaming" | "completed" | "failed" | "cancelled";
export type RunStep = Pick<AgentStepEvent, "stepId" | "kind" | "label" | "status">;
export type RunCitation = Pick<CitationEvent, "citationId" | "pid" | "quote">;
/** `key` is a string key for `t`. */
export type RunError = { key: string; correlationId?: string };
/** What the service noticed in what the run was given, such as text that looks like instructions to an AI. */
export type RunWarning = Pick<WarningEvent, "code" | "detail">;

/** The shared contract's statuses: a saved thread holds every one but `applying`. */
export type { SuggestionStatus };

/**
 * A suggestion and where it stands. `verified`, `record` and `appliedOps` come from the apply that wrote it;
 * `messageKey` (a string key for `t`) explains a `failed`, `blocked` or unverified `rejected` item.
 */
export type SuggestionItem = {
  suggestion: Suggestion;
  status: SuggestionStatus;
  verified?: boolean;
  record?: AppliedRecord;
  appliedOps?: TextOp[];
  messageKey?: string;
};

export type QuestionStatus = "open" | "sending" | "answered";

/**
 * A clarifying question the run asked, and where its answer stands. `answer` is what was sent (while `sending`) or what
 * the run got (once `answered`; `{ skipped: true }` when the run ended first).
 */
export type RunQuestion = Pick<
  QuestionEvent,
  "questionId" | "index" | "total" | "prompt" | "options" | "allowFreeText"
> & {
  status: QuestionStatus;
  answer?: QuestionAnswer;
};

/** What the last Reject this run couldn't do cleanly, as numbers of suggestions. */
export type RejectNotice = { leftAlone: number; unverified: number; commentsKept: number };

export type ThreadRun = {
  /** The pane's id for the run, known before the service creates it. */
  localId: string;
  runId?: string;
  prompt: string;
  agent?: AgentInfo;
  /** The Library documents attached to the prompt, in the order they were added. */
  sources: SourceRef[];
  status: RunStatus;
  steps: RunStep[];
  answer: string;
  citations: RunCitation[];
  /** pid → ordinal in the run's snapshot, for the cited paragraphs. */
  ordinals: Record<string, number>;
  /** In the order they arrived. */
  suggestions: SuggestionItem[];
  /** The clarifying questions it asked, in the order they arrived, each once. */
  questions: RunQuestion[];
  /** In the order they arrived. */
  warnings: RunWarning[];
  error?: RunError;
  /**
   * Set by Reject this run when some suggestions were left alone, rejected without the text reading as before, or
   * kept a comment the lawyer replied to; unset when it rejected everything cleanly.
   */
  rejectNotice?: RejectNotice;
  /**
   * An action on the run's suggestions failed as a whole, or an answer to one of its questions couldn't be sent
   * (`question.failed`); the next action, or answer, that succeeds clears it.
   */
  actionError?: RunError;
};

/** What the lawyer sends: the prompt, the agent chosen, the attached documents and the document's matter. */
export type SendInput = { prompt: string; agent?: AgentInfo; sources?: SourceRef[]; matterId?: string };

export type ThreadState = {
  /** Oldest first. */
  runs: ThreadRun[];
  /**
   * The saved thread the runs belong to: the one the service put the first run in, or the one opened. Every run sent
   * continues it.
   */
  threadId?: string;
  /** The thread's title: the saved thread's, or computed like the service's (`threadTitle`) from its first run. */
  title?: string;
  /**
   * A run, or saving a suggestion's status, found the Counsel service gone (unreachable, or it rejects the pane's token
   * since it restarted): asking again needs a fresh service config. The thread and its suggestions stay usable
   * meanwhile.
   */
  serviceLost: boolean;
  /** The last run is starting or streaming. */
  active: boolean;
  /**
   * The suggestion actions are writing to the document (an apply or a Reject this run is in flight). Set by
   * `createSuggestionActions`.
   */
  actionsBusy: boolean;
  /**
   * Captures the whole document and starts a run on it after the thread's earlier runs, with the sources' ids and the
   * matter, the document's key (see `ensureDocKey`; found once per store), the saved thread's id once there is one,
   * and the runner chosen as it is sent. Throws while a run is active. The promise settles once the run stops
   * streaming and never rejects: failures land in the run's `status` and `error`.
   */
  send(input: SendInput): Promise<void>;
  /**
   * Asks the agent to cancel the active run; its `status` becomes `cancelled` when `run.cancelled` arrives. During
   * the snapshot capture nothing has been sent yet, so the run ends `cancelled` without creating it. If the request
   * fails, the run's `error` is set (until it completes or is cancelled) and it carries on. Never rejects.
   */
  cancel(): Promise<void>;
  /**
   * Empties the thread and forgets the saved one it was. Does nothing unless `canStartNewThread`. A lost service stays
   * lost.
   */
  newThread(): void;
  /**
   * Shows the saved `thread` in place of this one, its runs as they were saved (see `restoreRuns`), with `agents`
   * the catalog that names their agents; runs sent next continue it. Does nothing unless `canStartNewThread`.
   */
  open(thread: Thread, agents: readonly AgentInfo[]): void;
  /**
   * The document's key as far as it is known, without making one: the key this store's runs found (which can differ
   * from the saved one when saving it failed), else `existingDocKey`; undefined without any. Never writes the
   * document's settings, and never rejects.
   */
  knownDocKey(): Promise<string | undefined>;
  /** The pane has a fresh service config: asking works again. */
  serviceRestored(): void;
  /**
   * Something other than a run found the Counsel service gone (saving a suggestion's status, say): as when a run
   * finds it gone, asking needs a fresh service config.
   */
  serviceLostDetected(): void;
  /** Stops consuming the active run's events (on unmount). The thread is left as it was. */
  dispose(): void;
  patchSuggestion(runLocalId: string, id: string, patch: Partial<SuggestionItem>): void;
  /**
   * Sends the lawyer's answer to an open question of the run `runLocalId`: `open` → `sending` → `answered`. A 409 is
   * final: when the run has ended the question counts as skipped, otherwise (the service has its answer already) as
   * sent. Any other failure reopens it and sets the run's `actionError` to `question.failed`. Does nothing unless the
   * question is open. Never rejects.
   */
  answerQuestion(runLocalId: string, questionId: string, answer: QuestionAnswer): Promise<void>;
  /** Skips every open question of the run `runLocalId`. Never rejects. */
  skipQuestions(runLocalId: string): Promise<void>;
};

export type ThreadStoreDeps = {
  api: ApiClient;
  host: HostContext;
  /** Mock runner scenario, sent as `x-mock-scenario`. */
  scenario?: string;
  /** The runner each run asks for, read as it is sent. Without it, runs leave the choice to the service. */
  runner?: () => RunnerSettings;
  raf?: Raf;
};

const GENERIC_ERROR_KEY = "run.failed.generic";
const SERVICE_LOST_KEY = "run.serviceLost";
export const QUESTION_FAILED_KEY = "question.failed";

/** Messages about Copilot and the GitHub account it runs on, which only a run sent to Copilot can show. */
const COPILOT_ONLY_KEYS: ReadonlySet<string> = new Set(
  ["unavailable", "sign_in_renewed", "token_rejected", "forbidden", "quota_exceeded"].map(
    (code) => `run.failed.${code}`,
  ),
);
/** The service stopped while the run was live: the pane has lost it, as when it can't be reached. */
const SERVICE_STOPPED = "service_stopped";

/** The key a run sent to `provider` (if known) shows for the message key `key`: the generic one if it has no string. */
const runErrorKey = (key: string, provider: ProviderId | undefined): string =>
  !hasString(key) || (COPILOT_ONLY_KEYS.has(key) && provider !== "copilot") ? GENERIC_ERROR_KEY : key;

/** The message key for a run sent to `provider` (if known) that failed with the service's error `code`. */
export const failedEventKey = (code: string, provider?: ProviderId): string =>
  code === SERVICE_STOPPED ? SERVICE_LOST_KEY : runErrorKey(`run.failed.${code}`, provider);

const thrownError = (error: unknown, provider: ProviderId | undefined): RunError => ({
  key: error instanceof CounselError ? runErrorKey(error.userMessageKey, provider) : GENERIC_ERROR_KEY,
  correlationId: correlationIdOf(error),
});

type RunPatch = Partial<ThreadRun>;

/** How a run sent to `provider` that threw `error` ends, and whether the service is gone. */
const thrownFailure = (error: unknown, provider: ProviderId | undefined): { patch: RunPatch; serviceLost: boolean } =>
  isServiceLost(error)
    ? { patch: { status: "failed", error: { key: SERVICE_LOST_KEY } }, serviceLost: true }
    : { patch: { status: "failed", error: thrownError(error, provider) }, serviceLost: false };

/** The error code of a 409 from the service: it refused the request for good, so sending it again can't help. */
function conflictCode(error: unknown): string | undefined {
  if (!(error instanceof CounselError) || error.kind !== "api" || typeof error.debug !== "object") return undefined;
  const debug = error.debug as ApiErrorDebug | null;
  return debug?.status === 409 ? debug.code : undefined;
}

/** What a run sends for `runner`: the provider, and Copilot's model when one is chosen. */
function runnerRequest({ provider, model }: RunnerSettings): Pick<StartRunRequest, "provider" | "model"> {
  return provider === "copilot" && model !== undefined ? { provider, model } : { provider };
}

function hostInfo(caps: Capabilities): HostInfo {
  return {
    app: caps.host === "outlook" ? "outlook" : "word",
    platform: caps.platform,
    build: caps.build,
    capabilities: { minimumMet: caps.minimumMet, ...(caps.word ?? {}) },
  };
}

/** The active run's private bookkeeping; `send` replaces it. */
type Session = {
  readonly localId: string;
  /** The runner chosen when it was sent; undefined leaves the choice to the service. */
  readonly runner?: RunnerSettings;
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
 * Whether the thread can be emptied: no run is active and nothing is being written to the document. Emptying it while
 * a suggestion is applying or a reject is in flight would lose the records Reject this run needs.
 */
export function canStartNewThread(state: Pick<ThreadState, "active" | "actionsBusy" | "runs">): boolean {
  return (
    !state.active &&
    !state.actionsBusy &&
    !state.runs.some((run) => run.suggestions.some((item) => item.status === "applying"))
  );
}

/** The run's questions still waiting for the lawyer's answer, in the order they were asked. */
export function openQuestions(run: ThreadRun): RunQuestion[] {
  return run.questions.filter((question) => question.status === "open");
}

/** `runs` with `fn(run)` merged into the run `localId`. */
export function mapRun(runs: ThreadRun[], localId: string, fn: (run: ThreadRun) => RunPatch): ThreadRun[] {
  return runs.map((run) => (run.localId === localId ? { ...run, ...fn(run) } : run));
}

/**
 * The task pane's thread: its runs, oldest first, and the saved thread the service keeps them in. Each run captures
 * the whole document, starts on it and consumes its events; only the last can be active. The agent reads only that
 * snapshot, so citation ordinals come from it too.
 */
export function createThreadStore(deps: ThreadStoreDeps): StoreApi<ThreadState> {
  const { api, host, scenario, runner, raf } = deps;
  let session: Session | undefined;
  let runCount = 0;
  let docKey: Promise<string> | undefined;
  /** The document's key, found or made on the first run and kept for every later one; a lookup that failed isn't. */
  const documentKey = (): Promise<string> => {
    if (docKey === undefined) {
      const lookup = ensureDocKey({ settings: host.settings, documentUrl: host.documentUrl });
      docKey = lookup;
      lookup.catch(() => {
        if (docKey === lookup) docKey = undefined;
      });
    }
    return docKey;
  };
  /** See `ThreadState.knownDocKey`. */
  const knownDocKey = async (): Promise<string | undefined> => {
    const found = await docKey?.catch(() => undefined);
    if (found !== undefined) return found;
    try {
      return existingDocKey({ settings: host.settings, documentUrl: host.documentUrl });
    } catch {
      return undefined;
    }
  };

  return createStore<ThreadState>()((set, get) => {
    /** Merges `fn(run)` into the session's run only while `s` is the live session. */
    const update = (s: Session, fn: (run: ThreadRun) => RunPatch) => {
      if (session === s && !s.ended) set({ runs: mapRun(get().runs, s.localId, fn) });
    };

    /** Flushes buffered answer text, applies the final `patch` and stops consuming events. */
    const end = (s: Session, patch: RunPatch, serviceLost = false) => {
      if (s.ended) return;
      s.batcher.flush();
      if (session === s) {
        set({
          runs: mapRun(get().runs, s.localId, () => patch),
          active: false,
          ...(serviceLost ? { serviceLost: true } : {}),
        });
      }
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
          (error: unknown) => update(s, () => ({ error: thrownError(error, s.runner?.provider) })),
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
          return;
        case "warning": {
          const warning: RunWarning = { code: event.code, detail: event.detail };
          update(s, ({ warnings }) => ({ warnings: [...warnings, warning] }));
          return;
        }
        case "agent.step": {
          const step: RunStep = { stepId: event.stepId, kind: event.kind, label: event.label, status: event.status };
          update(s, ({ steps }) => ({
            steps: steps.some((existing) => existing.stepId === step.stepId)
              ? steps.map((existing) => (existing.stepId === step.stepId ? step : existing))
              : [...steps, step],
          }));
          return;
        }
        case "answer.delta":
          s.batcher.push(event.text);
          return;
        case "citation": {
          const ordinal = s.snapshotOrdinals.get(event.pid);
          update(s, (run) => ({
            citations: [...run.citations, { citationId: event.citationId, pid: event.pid, quote: event.quote }],
            ...(ordinal === undefined ? {} : { ordinals: { ...run.ordinals, [event.pid]: ordinal } }),
          }));
          return;
        }
        case "question": {
          const { questionId, index, total, prompt, options, allowFreeText } = event;
          const question: RunQuestion = { questionId, index, total, prompt, options, allowFreeText, status: "open" };
          // A question the stream replays (after a reconnect) is already here, maybe answered.
          update(s, ({ questions }) =>
            questions.some((existing) => existing.questionId === questionId)
              ? {}
              : { questions: [...questions, question] },
          );
          return;
        }
        case "suggestion": {
          const { suggestion } = event;
          update(s, ({ suggestions }) =>
            suggestions.some((item) => item.suggestion.id === suggestion.id)
              ? {}
              : { suggestions: [...suggestions, { suggestion, status: "pending" }] },
          );
          return;
        }
        // A failed cancel's error is stale once the run completes or is cancelled.
        case "run.completed":
          end(s, { status: "completed", error: undefined });
          return;
        case "run.failed":
          end(
            s,
            {
              status: "failed",
              error: {
                key: failedEventKey(event.error.code, s.runner?.provider),
                correlationId: event.error.correlationId,
              },
            },
            event.error.code === SERVICE_STOPPED,
          );
          return;
        case "run.cancelled":
          end(s, { status: "cancelled", error: undefined });
          return;
      }
    };

    const run = async (s: Session, input: SendInput): Promise<void> => {
      try {
        const snapshot = await host.document.captureSnapshot();
        const key = await documentKey();
        if (s.ended) return;
        // Stop came while the document was being captured: nothing has left the pane, so there is nothing to cancel.
        if (s.cancelOnCreate) {
          end(s, { status: "cancelled", error: undefined });
          return;
        }
        s.snapshotOrdinals = new Map(snapshot.paragraphs.map((p) => [p.pid, p.ordinal]));
        // A snapshot the service rejects (too large, or past the contract's limits) fails the run like any other
        // rejected request: the generic message, and nothing was written.
        const { threadId } = get();
        const created = await api.createRun(
          {
            ...(threadId === undefined ? {} : { threadId }),
            docKey: key,
            ...(input.agent === undefined ? {} : { agentId: input.agent.id }),
            ...(input.matterId === undefined ? {} : { matterId: input.matterId }),
            prompt: input.prompt,
            sourceIds: (input.sources ?? []).map((source) => source.id),
            snapshot,
            ...(s.runner === undefined ? {} : runnerRequest(s.runner)),
            host: hostInfo(host.caps),
          },
          { scenario },
        );
        if (s.ended) return;
        const { runId } = created;
        s.runId = runId;
        // The service names the thread after the first run it creates in it; a reply without a thread id keeps ours.
        if (session === s) {
          set({
            runs: mapRun(get().runs, s.localId, () => ({ runId, status: "streaming" })),
            ...(created.threadId === undefined ? {} : { threadId: created.threadId }),
            ...(get().title === undefined
              ? { title: threadTitle({ prompt: input.prompt, agentName: input.agent?.name }) }
              : {}),
          });
        }
        if (s.cancelOnCreate) void requestCancel(s, runId);

        const events = api.streamEvents(runId, { lastEventId: s.lastEventId, signal: s.controller.signal });
        for await (const { id, event } of events) {
          if (s.ended) break;
          if (id <= s.lastEventId) continue;
          s.lastEventId = id;
          handle(s, event);
          if (s.ended) break;
        }
        // The client only stops early by throwing, so this is a protocol fault.
        end(s, { status: "failed", error: { key: failedEventKey("protocol_error") } });
      } catch (error) {
        const failure = thrownFailure(error, s.runner?.provider);
        end(s, failure.patch, failure.serviceLost);
      }
    };

    /** Merges `patch` into the question `questionId` of the run `runLocalId`, and `runPatch(run)` into the run. */
    const patchQuestion = (
      runLocalId: string,
      questionId: string,
      patch: Partial<RunQuestion>,
      runPatch: (run: ThreadRun) => RunPatch = () => ({}),
    ) =>
      set({
        runs: mapRun(get().runs, runLocalId, (run) => ({
          questions: run.questions.map((q) => (q.questionId === questionId ? { ...q, ...patch } : q)),
          ...runPatch(run),
        })),
      });

    const clearQuestionFailed = (run: ThreadRun): RunPatch =>
      run.actionError?.key === QUESTION_FAILED_KEY ? { actionError: undefined } : {};

    // Not tied to the session: an answer still settles after its run has ended.
    const answerQuestion = async (runLocalId: string, questionId: string, answer: QuestionAnswer): Promise<void> => {
      const target = get().runs.find((run) => run.localId === runLocalId);
      const runId = target?.runId;
      const open = target?.questions.some((q) => q.questionId === questionId && q.status === "open") ?? false;
      if (runId === undefined || !open) return;
      patchQuestion(runLocalId, questionId, { status: "sending", answer });
      try {
        await api.answerQuestion(runId, { questionId, ...answer });
        patchQuestion(runLocalId, questionId, { status: "answered" }, clearQuestionFailed);
      } catch (error) {
        const conflict = conflictCode(error);
        if (conflict === "run_finished") {
          patchQuestion(runLocalId, questionId, { status: "answered", answer: { skipped: true } }, clearQuestionFailed);
        } else if (conflict !== undefined) {
          // Not open any more: an earlier send whose reply was lost got there.
          patchQuestion(runLocalId, questionId, { status: "answered" }, clearQuestionFailed);
        } else {
          patchQuestion(runLocalId, questionId, { status: "open", answer: undefined }, () => ({
            actionError: { key: QUESTION_FAILED_KEY },
          }));
        }
      }
    };

    return {
      runs: [],
      serviceLost: false,
      active: false,
      actionsBusy: false,

      send(input) {
        if (get().active) throw new Error("run already active");
        const localId = `local-${++runCount}`;
        const chosen = runner?.();
        const s: Session = {
          localId,
          ...(chosen === undefined ? {} : { runner: chosen }),
          lastEventId: 0,
          controller: new AbortController(),
          batcher: createFrameBatcher((text) => update(s, ({ answer }) => ({ answer: answer + text })), raf),
          snapshotOrdinals: new Map(),
          cancelOnCreate: false,
          cancelled: false,
          ended: false,
        };
        session = s;
        const created: ThreadRun = {
          localId,
          prompt: input.prompt,
          ...(input.agent === undefined ? {} : { agent: input.agent }),
          sources: input.sources ?? [],
          status: "starting",
          steps: [],
          answer: "",
          citations: [],
          ordinals: {},
          suggestions: [],
          questions: [],
          warnings: [],
        };
        set({ runs: [...get().runs, created], active: true, serviceLost: false });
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

      newThread() {
        if (!canStartNewThread(get())) return;
        set({ runs: [], threadId: undefined, title: undefined });
      },

      open(thread, agents) {
        if (!canStartNewThread(get())) return;
        set({ runs: restoreRuns(thread, agents), threadId: thread.id, title: thread.title });
      },

      knownDocKey,

      serviceRestored() {
        set({ serviceLost: false });
      },

      serviceLostDetected() {
        if (!get().serviceLost) set({ serviceLost: true });
      },

      dispose() {
        const s = session;
        if (s === undefined || s.ended) return;
        s.ended = true;
        s.controller.abort();
      },

      patchSuggestion(runLocalId, id, patch) {
        set({
          runs: mapRun(get().runs, runLocalId, ({ suggestions }) => ({
            suggestions: suggestions.map((item) => (item.suggestion.id === id ? { ...item, ...patch } : item)),
          })),
        });
      },

      answerQuestion,

      async skipQuestions(runLocalId) {
        const target = get().runs.find((run) => run.localId === runLocalId);
        if (target === undefined) return;
        const skips = openQuestions(target).map((q) => answerQuestion(runLocalId, q.questionId, { skipped: true }));
        await Promise.all(skips);
      },
    };
  });
}
