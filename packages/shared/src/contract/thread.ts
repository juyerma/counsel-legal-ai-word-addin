import { z } from "zod";
import { TextOp } from "./edits";
import { ApiError } from "./errors";
import { AgentStepEvent, CitationEvent, WarningEvent } from "./events";
import { LibraryDocSummary } from "./library";
import { QuestionAnswer, QuestionEvent } from "./questions";
import { StartRunRequest } from "./run";
import { AppliedRecord, SavedSuggestionStatus, Suggestion } from "./suggestions";

/**
 * A suggestion as a thread saves it, with its last settled status. `record` and `appliedOps` are what Apply wrote,
 * so Reject this run and a later Apply still work after a reopen; `messageKey` is the row's message, if any.
 */
export const ThreadSuggestion = z.object({
  suggestion: Suggestion,
  status: SavedSuggestionStatus,
  verified: z.boolean().optional(),
  record: AppliedRecord.optional(),
  appliedOps: z.array(TextOp).optional(),
  messageKey: z.string().min(1).max(100).optional(),
});
export type ThreadSuggestion = z.infer<typeof ThreadSuggestion>;

/** The body of `POST /v1/threads/:id/suggestions/:sid`. */
export const SuggestionStatusUpdate = ThreadSuggestion.omit({ suggestion: true });
export type SuggestionStatusUpdate = z.infer<typeof SuggestionStatusUpdate>;

const ThreadQuestion = z
  .object(QuestionEvent.shape)
  .omit({ type: true })
  .extend({ answer: QuestionAnswer.optional() })
  .refine((question) => question.index <= question.total, { message: "index must be ≤ total", path: ["index"] });

/** One run of a thread as the service recorded it from the run's events. */
export const ThreadRunRecord = z.object({
  runId: z.string(),
  startedAt: z.iso.datetime(),
  prompt: StartRunRequest.shape.prompt,
  agentId: StartRunRequest.shape.agentId,
  matterId: StartRunRequest.shape.matterId,
  sources: z.array(LibraryDocSummary.pick({ id: true, title: true, fileName: true, type: true })),
  status: z.enum(["running", "completed", "failed", "cancelled"]),
  steps: z.array(AgentStepEvent.omit({ type: true })),
  answer: z.string(),
  citations: z.array(CitationEvent.omit({ type: true }).extend({ ordinal: z.number().int().min(0).optional() })),
  questions: z.array(ThreadQuestion),
  suggestions: z.array(ThreadSuggestion),
  /** Absent when the run raised no warning, as in files written before runs could. */
  warnings: z.array(WarningEvent.omit({ type: true })).optional(),
  error: ApiError.optional(),
});
export type ThreadRunRecord = z.infer<typeof ThreadRunRecord>;

/**
 * A saved thread, stored as `.counsel/threads/<id>.json`. `docKey` names the document it ran on. `version` is the
 * file format: the service writes 1, and a file without it predates versioning and reads as 1.
 */
export const Thread = z.object({
  version: z.literal(1).optional(),
  id: z.uuid(),
  docKey: StartRunRequest.shape.docKey,
  title: z.string().min(1).max(120),
  matterId: StartRunRequest.shape.matterId,
  createdAt: z.iso.datetime(),
  updatedAt: z.iso.datetime(),
  runs: z.array(ThreadRunRecord),
});
export type Thread = z.infer<typeof Thread>;

export const ThreadSummary = Thread.pick({ id: true, docKey: true, title: true, createdAt: true, updatedAt: true })
  .extend({ runs: z.array(ThreadRunRecord.pick({ runId: true, agentId: true, startedAt: true, status: true })) });
export type ThreadSummary = z.infer<typeof ThreadSummary>;

export const ThreadsResponse = z.object({ threads: z.array(ThreadSummary) });
export type ThreadsResponse = z.infer<typeof ThreadsResponse>;
