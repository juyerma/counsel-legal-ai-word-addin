import type { RunningAgent } from "./startAgent";

/** The slice of `process` that signal handling uses. */
export interface SignalTarget {
  on(signal: NodeJS.Signals, listener: () => void): unknown;
  exit(code: number): void;
}

/**
 * On SIGINT or SIGTERM, stops the agent (which removes its token file) and exits. The handlers stay installed:
 * further signals while stopping (Ctrl-C reaches the agent, then `concurrently -k` signals it again) are ignored
 * rather than falling through to Node's default action, which would exit before the token file is removed.
 */
export function handleShutdownSignals(proc: SignalTarget, agent: Pick<RunningAgent, "app" | "stop">): void {
  let stopping = false;
  async function shutdown(signal: NodeJS.Signals): Promise<void> {
    if (stopping) return;
    stopping = true;
    agent.app.log.info({ signal }, "shutting down");
    await agent.stop();
    proc.exit(0);
  }

  for (const signal of ["SIGINT", "SIGTERM"] as const) {
    proc.on(signal, () => {
      shutdown(signal).catch((error: unknown) => {
        agent.app.log.error({ errName: error instanceof Error ? error.name : typeof error }, "shutdown failed");
        proc.exit(1);
      });
    });
  }
}
