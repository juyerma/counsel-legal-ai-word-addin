import { z } from "zod";

export const ProviderId = z.enum(["mock", "copilot", "anthropic", "openai"]);
export type ProviderId = z.infer<typeof ProviderId>;

export const ProviderInfo = z.object({
  id: ProviderId,
  available: z.boolean(),
  models: z.array(z.string()),
});
export type ProviderInfo = z.infer<typeof ProviderInfo>;

export const ProvidersResponse = z.object({
  default: ProviderId,
  providers: z.array(ProviderInfo),
});
export type ProvidersResponse = z.infer<typeof ProvidersResponse>;
