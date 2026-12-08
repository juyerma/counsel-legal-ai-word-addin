import { z } from "zod";

export const ProviderId = z.enum(["mock", "copilot", "anthropic", "openai"]);
export type ProviderId = z.infer<typeof ProviderId>;

/** A model a run may name: `id` is what the run sends, `name` what the lawyer reads. */
export const ModelInfo = z.object({ id: z.string(), name: z.string() });
export type ModelInfo = z.infer<typeof ModelInfo>;

/** An empty `models` leaves the choice to the provider's default. */
export const ProviderInfo = z.object({
  id: ProviderId,
  available: z.boolean(),
  models: z.array(ModelInfo),
});
export type ProviderInfo = z.infer<typeof ProviderInfo>;

export const ProvidersResponse = z.object({
  default: ProviderId,
  providers: z.array(ProviderInfo),
});
export type ProvidersResponse = z.infer<typeof ProvidersResponse>;
