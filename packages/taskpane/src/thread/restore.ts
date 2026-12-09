import type { AgentInfo, Thread, ThreadRunRecord, ThreadSuggestion } from "@counsel/shared";
import {
  failedEventKey,
  type RunError,
  type RunQuestion,
  type RunStatus,
  type RunStep,
  type SuggestionItem,
  type ThreadRun,
} from "./threadStore";

/** A run the service saved as still running: the pane that ran it went away before it ended. */
const INTERRUPTED_KEY = "run.interrupted";

let restoredRuns = 0;

/** How a saved run ended, as a live one shows it; one still running was interrupted. */
function errorOf({ status, error }: ThreadRunRecord): RunError | undefined {
  if (status === "running") return { key: INTERRUPTED_KEY };
  if (status !== "failed") return undefined;
  // Saved without its error: the generic message, as for an error code that has no message of its own.
  if (error === undefined) return { key: failedEventKey("generic") };
  // A saved run doesn't record its runner, so it never shows an error only a Copilot run shows.
  return { key: failedEventKey(error.code), correlationId: error.correlationId };
}

const stepOf = ({ stepId, kind, label, status }: ThreadRunRecord["steps"][number]): RunStep => ({
  stepId,
  kind,
  label,
  status,
});

function itemOf({ suggestion, status, verified, record, appliedOps, messageKey }: ThreadSuggestion): SuggestionItem {
  return {
    suggestion,
    status,
    ...(verified === undefined ? {} : { verified }),
    ...(record === undefined ? {} : { record }),
    ...(appliedOps === undefined ? {} : { appliedOps }),
    ...(messageKey === undefined ? {} : { messageKey }),
  };
}

/** Its questions, each once (as the live pane keeps them): answered, or skipped if the run never got an answer. */
function questionsOf(record: ThreadRunRecord): RunQuestion[] {
  const seen = new Set<string>();
  return record.questions.flatMap(({ questionId, index, total, prompt, options, allowFreeText, answer }) => {
    if (seen.has(questionId)) return [];
    seen.add(questionId);
    return [
      {
        questionId,
        index,
        total,
        prompt,
        options,
        allowFreeText,
        status: "answered" as const,
        answer: answer ?? { skipped: true },
      },
    ];
  });
}

function runOf(record: ThreadRunRecord, agents: readonly AgentInfo[]): ThreadRun {
  const agent = record.agentId === undefined ? undefined : agents.find((candidate) => candidate.id === record.agentId);
  const error = errorOf(record);
  const status: RunStatus = record.status === "running" ? "failed" : record.status;
  return {
    localId: `saved-${++restoredRuns}`,
    runId: record.runId,
    prompt: record.prompt,
    ...(agent === undefined ? {} : { agent }),
    sources: record.sources.map(({ id, title, fileName, type }) => ({ id, title, fileName, type })),
    status,
    steps: record.steps.map(stepOf),
    answer: record.answer,
    citations: record.citations.map(({ citationId, pid, quote }) => ({ citationId, pid, quote })),
    ordinals: Object.fromEntries(
      record.citations.flatMap(({ pid, ordinal }) => (ordinal === undefined ? [] : [[pid, ordinal] as const])),
    ),
    suggestions: record.suggestions.map(itemOf),
    questions: questionsOf(record),
    warnings: (record.warnings ?? []).map(({ code, detail }) => ({ code, detail })),
    ...(error === undefined ? {} : { error }),
  };
}

/**
 * A saved thread's runs as the pane shows them, each with a new local id. Suggestions keep their saved status and
 * what Apply wrote, so Apply and Reject this run work on them again. A run saved as still running is interrupted:
 * it reads as failed, with its saved suggestions. Questions all read as answered, those the run never got an answer
 * to as skipped. Warnings stay, so a run whose document looked like it held instructions to an AI still says so. A
 * run's agent is the catalog's, if `agents` still has it.
 */
export function restoreRuns(thread: Thread, agents: readonly AgentInfo[]): ThreadRun[] {
  return thread.runs.map((record) => runOf(record, agents));
}
