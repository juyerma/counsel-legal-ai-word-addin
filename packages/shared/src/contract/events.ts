import { z } from "zod";
import { ApiError } from "./errors";
import { ProviderId } from "./providers";
import { RunMode } from "./run";
import { Suggestion } from "./suggestions";
import { PaneToolName } from "./tools";

const Count = z.number().int().min(0);

export const RunStartedEvent = z.object({
  type: z.literal("run.started"),
  runId: z.string(),
  mode: RunMode.optional(),
  agentId: z.string().optional(),
  provider: ProviderId,
  model: z.string().optional(),
});
export type RunStartedEvent = z.infer<typeof RunStartedEvent>;

export const AgentStepEvent = z.object({
  type: z.literal("agent.step"),
  stepId: z.string(),
  kind: z.enum(["thinking", "tool", "writing"]),
  label: z.string().max(120),
  status: z.enum(["started", "done", "failed"]),
});
export type AgentStepEvent = z.infer<typeof AgentStepEvent>;

export const AnswerDeltaEvent = z.object({
  type: z.literal("answer.delta"),
  text: z.string(),
});
export type AnswerDeltaEvent = z.infer<typeof AnswerDeltaEvent>;

export const CitationEvent = z.object({
  type: z.literal("citation"),
  citationId: z.string(),
  pid: z.string(),
  quote: z.string().min(1).max(255),
});
export type CitationEvent = z.infer<typeof CitationEvent>;

export const ToolCallEvent = z.object({
  type: z.literal("tool.call"),
  callId: z.string(),
  name: PaneToolName,
  args: z.unknown(),
  timeoutMs: z.number().int().positive(),
});
export type ToolCallEvent = z.infer<typeof ToolCallEvent>;

export const WarningEvent = z.object({
  type: z.literal("warning"),
  code: z.enum(["injection_suspected", "hidden_text", "truncated_input"]),
  detail: z.string(),
});
export type WarningEvent = z.infer<typeof WarningEvent>;

export const SuggestionEvent = z.object({
  type: z.literal("suggestion"),
  suggestion: Suggestion,
});
export type SuggestionEvent = z.infer<typeof SuggestionEvent>;

export const RunCompletedEvent = z.object({
  type: z.literal("run.completed"),
  stats: z.object({ toolCalls: Count, citations: Count, edits: Count, findings: Count }),
});
export type RunCompletedEvent = z.infer<typeof RunCompletedEvent>;

export const RunFailedEvent = z.object({
  type: z.literal("run.failed"),
  error: ApiError,
});
export type RunFailedEvent = z.infer<typeof RunFailedEvent>;

export const RunCancelledEvent = z.object({
  type: z.literal("run.cancelled"),
});
export type RunCancelledEvent = z.infer<typeof RunCancelledEvent>;

export const RunEvent = z.discriminatedUnion("type", [
  RunStartedEvent,
  AgentStepEvent,
  AnswerDeltaEvent,
  CitationEvent,
  ToolCallEvent,
  WarningEvent,
  SuggestionEvent,
  RunCompletedEvent,
  RunFailedEvent,
  RunCancelledEvent,
]);
export type RunEvent = z.infer<typeof RunEvent>;
