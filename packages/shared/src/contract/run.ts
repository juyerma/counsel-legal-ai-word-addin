import { z } from "zod";
import { ProviderId } from "./providers";
import { WordSnapshot } from "./snapshot";

export const HostInfo = z.object({
  app: z.enum(["word", "outlook"]),
  platform: z.string(),
  build: z.string(),
  capabilities: z.record(z.string(), z.boolean()),
});
export type HostInfo = z.infer<typeof HostInfo>;

/** `threadId` names the saved thread the run continues; without it the run starts a new thread. */
export const StartRunRequest = z.object({
  threadId: z.uuid().optional(),
  docKey: z.string().min(1).max(200).optional(),
  agentId: z.string().min(1).max(100).optional(),
  matterId: z.string().min(1).max(100).optional(),
  prompt: z.string().min(1).max(4000),
  sourceIds: z.array(z.string()).max(10).default([]),
  snapshot: WordSnapshot,
  provider: ProviderId.optional(),
  model: z.string().optional(),
  host: HostInfo,
});
export type StartRunRequest = z.infer<typeof StartRunRequest>;

/** `threadId` is the saved thread the run joined; the pane sends it back to continue that thread. */
export const CreateRunResponse = z.object({ runId: z.string(), threadId: z.uuid().optional() });
export type CreateRunResponse = z.infer<typeof CreateRunResponse>;
