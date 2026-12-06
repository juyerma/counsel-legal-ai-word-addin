import { z } from "zod";
import { ProviderId } from "./providers";
import { WordSnapshot } from "./snapshot";

export const RunMode = z.enum([
  "ask",
  "edit",
  "review",
  "draft",
  "outlook.summarize",
  "outlook.reviewAttachment",
  "outlook.draftReply",
  "outlook.revise",
]);
export type RunMode = z.infer<typeof RunMode>;

export const RunScope = z.discriminatedUnion("kind", [
  z.object({ kind: z.literal("document") }),
  z.object({ kind: z.literal("selection"), pids: z.array(z.string()).min(1).max(500) }),
]);
export type RunScope = z.infer<typeof RunScope>;

export const ApplyMode = z.enum(["reviewFirst", "applyAsTheyArrive"]);
export type ApplyMode = z.infer<typeof ApplyMode>;

export const HostInfo = z.object({
  app: z.enum(["word", "outlook"]),
  platform: z.string(),
  build: z.string(),
  capabilities: z.record(z.string(), z.boolean()),
});
export type HostInfo = z.infer<typeof HostInfo>;

export const CreateRunRequest = z.object({
  mode: RunMode,
  instruction: z.string().min(1).max(4000),
  scope: RunScope,
  playbookId: z.string().optional(),
  provider: ProviderId.optional(),
  model: z.string().optional(),
  prefs: z.object({ applyMode: ApplyMode }),
  host: HostInfo,
});
export type CreateRunRequest = z.infer<typeof CreateRunRequest>;

export const StartRunRequest = z.object({
  agentId: z.string().min(1).max(100).optional(),
  prompt: z.string().min(1).max(4000),
  sourceIds: z.array(z.string()).max(10).default([]),
  snapshot: WordSnapshot,
  provider: ProviderId.optional(),
  model: z.string().optional(),
  host: HostInfo,
});
export type StartRunRequest = z.infer<typeof StartRunRequest>;

export const CreateRunResponse = z.object({ runId: z.string() });
export type CreateRunResponse = z.infer<typeof CreateRunResponse>;
