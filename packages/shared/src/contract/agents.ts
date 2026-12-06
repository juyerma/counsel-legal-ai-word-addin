import { z } from "zod";
import { LibraryDocumentType } from "./library";

export const AgentHost = z.enum(["word", "outlook-read", "outlook-compose"]);
export type AgentHost = z.infer<typeof AgentHost>;

export const AgentOutput = z.enum(["answer", "suggestions", "brief", "reply"]);
export type AgentOutput = z.infer<typeof AgentOutput>;

export const AgentInfo = z.object({
  id: z.string(),
  name: z.string(),
  category: z.string(),
  description: z.string(),
  about: z.string(),
  hosts: z.array(AgentHost).min(1),
  produces: z.array(AgentOutput).min(1),
  needs: z.array(
    z.object({
      kind: z.literal("source"),
      label: z.string(),
      required: z.boolean(),
      docType: LibraryDocumentType.optional(),
      question: z.string().min(1).max(200).optional(),
    }),
  ),
  starterPrompt: z.string(),
  instructions: z.array(z.string()),
});
export type AgentInfo = z.infer<typeof AgentInfo>;

export const AgentsResponse = z.object({ agents: z.array(AgentInfo) });
export type AgentsResponse = z.infer<typeof AgentsResponse>;
