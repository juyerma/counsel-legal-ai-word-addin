import { randomUUID } from "node:crypto";
import type { CreateRunRequest, ProviderId } from "@counsel/shared";
import type { FastifyBaseLogger } from "fastify";
import type { AgentConfig } from "../config";
import { Run } from "./run";

export interface RunStore {
  create(input: { request: CreateRunRequest; provider: ProviderId; scenario?: string }): Run;
  get(id: string): Run | undefined;
  /** Fails every live run with `unavailable` (which ends its streams) and clears all timers. */
  shutdown(): void;
}

export function createRunStore(
  config: Pick<AgentConfig, "paneDisconnectMs" | "runRetentionMs">,
  log: FastifyBaseLogger,
): RunStore {
  const runs = new Map<string, Run>();
  const retention = new Map<string, NodeJS.Timeout>();
  let closed = false;

  function onTerminal(run: Run): void {
    log.info(
      {
        runId: run.id,
        status: run.status,
        events: run.events.length,
        durationMs: Math.round(performance.now() - run.startedAt),
      },
      "run finished",
    );
    if (closed) return;
    const timer = setTimeout(() => {
      retention.delete(run.id);
      runs.delete(run.id);
    }, config.runRetentionMs);
    retention.set(run.id, timer);
  }

  function failForShutdown(run: Run): void {
    run.fail("unavailable", "The agent service is shutting down.");
  }

  return {
    create({ request, provider, scenario }) {
      const run = new Run({
        id: randomUUID(),
        request,
        provider,
        scenario,
        paneDisconnectMs: config.paneDisconnectMs,
        onTerminal,
      });
      runs.set(run.id, run);
      // A request that was already being handled when shutdown began must not leave a live run behind.
      if (closed) failForShutdown(run);
      return run;
    },
    get: (id) => runs.get(id),
    shutdown() {
      closed = true;
      for (const run of runs.values()) failForShutdown(run);
      for (const timer of retention.values()) clearTimeout(timer);
      retention.clear();
    },
  };
}
