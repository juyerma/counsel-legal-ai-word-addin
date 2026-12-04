import { ProviderId } from "@counsel/shared";
import type { AgentRunner, RunnerRegistry } from "./types";

export function createRunnerRegistry(entries: Partial<Record<ProviderId, AgentRunner>>): RunnerRegistry {
  const runners = { ...entries };
  return {
    get: (id) => runners[id],
    ids: () => ProviderId.options.filter((id) => runners[id] !== undefined),
  };
}
