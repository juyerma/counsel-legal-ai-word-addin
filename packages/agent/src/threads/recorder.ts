import type { QuestionAnswer, RunEvent, ThreadRunRecord } from "@counsel/shared";
import type { Run } from "../runs/run";
import type { SnapshotIndex } from "../runs/snapshotIndex";
import type { ThreadStore } from "./threadStore";

/** The part of a run's record its events fill in; the rest is written once, when the run joins the thread. */
type Folded = Pick<ThreadRunRecord, "status" | "steps" | "answer" | "citations" | "questions" | "suggestions"> & {
  warnings: NonNullable<ThreadRunRecord["warnings"]>;
  error?: ThreadRunRecord["error"];
};

/** Ids and codes only: a failed write's message can quote the record. */
export interface RecorderLog {
  error(details: Record<string, unknown>, message: string): void;
}

export interface RunRecording {
  /** Saves the lawyer's answer on its question; call it once the run has accepted the answer. */
  recordAnswer(questionId: string, answer: QuestionAnswer): void;
  /** Settles once recording has ended: the terminal state written (or its write failed), or the thread gone. */
  readonly done: Promise<void>;
}

/** The error's errno code, else its name (`ZodError` for a record the contract refuses). */
function errorCode(error: unknown): string {
  const { code, name } = (typeof error === "object" && error !== null ? error : {}) as {
    code?: unknown;
    name?: unknown;
  };
  if (typeof code === "string") return code;
  return typeof name === "string" ? name : typeof error;
}

/**
 * Folds run `runId`'s events, those already logged and those to come, into its record in thread `threadId`. Writes
 * are coalesced: at most one at a time, each saving the latest state, so the terminal state is always written last.
 * Statuses the pane has saved for suggestions meanwhile are kept. A thread deleted mid-run ends recording silently;
 * a failed write is logged and never affects the run.
 */
export function recordRun(
  store: ThreadStore,
  threadId: string,
  runId: string,
  run: Run,
  snapshot: SnapshotIndex,
  log: RecorderLog,
): RunRecording {
  const state: Folded = {
    status: "running",
    steps: [],
    answer: "",
    citations: [],
    questions: [],
    suggestions: [],
    warnings: [],
  };
  let dirty = false;
  let writing = false;
  let stopped = false;
  let unsubscribe = (): void => undefined;
  let finish = (): void => undefined;
  const done = new Promise<void>((resolve) => (finish = resolve));

  /** False for events a record doesn't keep. */
  function fold(event: RunEvent): boolean {
    switch (event.type) {
      case "agent.step": {
        const step = { stepId: event.stepId, kind: event.kind, label: event.label, status: event.status };
        const index = state.steps.findIndex((saved) => saved.stepId === step.stepId);
        if (index === -1) state.steps.push(step);
        else state.steps[index] = step;
        return true;
      }
      case "answer.delta":
        state.answer += event.text;
        return true;
      case "citation": {
        const citation = { citationId: event.citationId, pid: event.pid, quote: event.quote };
        const ordinal = snapshot.get(citation.pid)?.ordinal;
        state.citations.push(ordinal === undefined ? citation : { ...citation, ordinal });
        return true;
      }
      case "question": {
        const { questionId, index, total, prompt, options, allowFreeText } = event;
        state.questions.push({ questionId, index, total, prompt, options, allowFreeText });
        return true;
      }
      case "suggestion":
        state.suggestions.push({ suggestion: event.suggestion, status: "pending" });
        return true;
      case "warning":
        state.warnings.push({ code: event.code, detail: event.detail });
        return true;
      case "run.completed":
        state.status = "completed";
        return true;
      case "run.failed":
        state.status = "failed";
        state.error = event.error;
        return true;
      case "run.cancelled":
        state.status = "cancelled";
        return true;
      default:
        return false;
    }
  }

  function merge(saved: ThreadRunRecord): ThreadRunRecord {
    const savedSuggestions = new Map(saved.suggestions.map((entry) => [entry.suggestion.id, entry]));
    return {
      ...saved,
      status: state.status,
      steps: [...state.steps],
      answer: state.answer,
      citations: [...state.citations],
      questions: [...state.questions],
      // A status the pane saved while the run went on wins over the "pending" the run emitted.
      suggestions: state.suggestions.map((entry) => savedSuggestions.get(entry.suggestion.id) ?? entry),
      ...(state.warnings.length === 0 ? {} : { warnings: [...state.warnings] }),
      ...(state.error === undefined ? {} : { error: state.error }),
    };
  }

  function stop(): void {
    stopped = true;
    unsubscribe();
    finish();
  }

  async function write(): Promise<void> {
    writing = true;
    while (dirty && !stopped) {
      dirty = false;
      try {
        // Reads the state when the store applies it, so a write that waited saves everything folded meanwhile.
        if (!(await store.updateRun(threadId, runId, merge))) stop();
      } catch (error) {
        log.error({ threadId, runId, code: errorCode(error) }, "thread write failed");
      }
    }
    writing = false;
    if (state.status !== "running") stop();
  }

  function changed(): void {
    dirty = true;
    if (!writing && !stopped) void write();
  }

  let replayed = false;
  for (const { event } of run.events) replayed = fold(event) || replayed;
  if (!run.terminal) {
    unsubscribe = run.subscribe(({ event }) => {
      if (fold(event)) changed();
    });
  }
  if (replayed) changed();

  return {
    recordAnswer(questionId, answer) {
      if (stopped) return;
      // A later round may reuse an id; the open question is the latest one asked.
      for (let index = state.questions.length - 1; index >= 0; index -= 1) {
        const question = state.questions[index];
        if (question?.questionId !== questionId) continue;
        state.questions[index] = { ...question, answer };
        changed();
        return;
      }
    },
    done,
  };
}
