import { rm } from "node:fs/promises";
import { runtimeEnv } from "./lockdown";
import type { CopilotClientPort, CopilotSdk, StopOutcome } from "./sdk";

/** How a call settled (`error`: what it rejected with), or why the caller stopped waiting: out of time, or halted. */
export type Raced<T> =
  | { kind: "done"; value: T }
  | { kind: "failed"; error: unknown }
  | { kind: "timeout" }
  | { kind: "halted" };

/** Waits for `promise`, but no longer than `limitMs`, and not once `halt` aborts. Never rejects. */
export function race<T>(promise: Promise<T>, limitMs: number, halt?: AbortSignal): Promise<Raced<T>> {
  return new Promise((resolve) => {
    const done = (raced: Raced<T>): void => {
      clearTimeout(timer);
      halt?.removeEventListener("abort", halted);
      resolve(raced);
    };
    const halted = (): void => done({ kind: "halted" });
    const timer = setTimeout(() => done({ kind: "timeout" }), limitMs);
    if (halt?.aborted) halted();
    else halt?.addEventListener("abort", halted, { once: true });
    promise.then(
      (value) => done({ kind: "done", value }),
      (error: unknown) => done({ kind: "failed", error }),
    );
  });
}

/** How long stopping the runtime may take, the kill that follows a stop that doesn't finish included. */
const STOP_LIMIT_MS = 15_000;

export interface CopilotRuntimeOptions {
  /** The runtime's home, a run root from `createRunRoot`; deleted at teardown. */
  root: string;
  /** Where teardown failures are logged. */
  log: { warn(details: Record<string, unknown>, message: string): void };
  /** The run the runtime serves, for the log; none for a runtime that only lists models. */
  runId?: string;
}

/**
 * A Copilot runtime of its own, from its start to its teardown: spawned with the stripped environment and `root` as
 * its home, then stopped and `root` deleted, each teardown step bounded in time and logged by name if it fails.
 */
export class CopilotRuntime {
  readonly root: string;
  private readonly log: CopilotRuntimeOptions["log"];
  private readonly runId: string | undefined;
  /** The runtime's start, which may still be going when the caller gives up on it. */
  private starting?: Promise<CopilotClientPort>;
  private client?: CopilotClientPort;

  constructor({ root, log, runId }: CopilotRuntimeOptions) {
    this.root = root;
    this.log = log;
    this.runId = runId;
  }

  /**
   * Starts the runtime signed in with `token`, waiting no longer than `limitMs` and not once `halt` aborts. A runtime
   * that comes up after that is stopped at teardown.
   */
  async start(
    sdk: CopilotSdk,
    token: string,
    limitMs: number,
    halt?: AbortSignal,
  ): Promise<Raced<CopilotClientPort>> {
    this.starting = sdk.start({ token, baseDirectory: this.root, env: runtimeEnv(process.env) });
    const started = await race(this.starting, limitMs, halt);
    if (started.kind === "done") this.client = started.value;
    return started;
  }

  /** Stops the runtime, or the one still starting once it is up, and deletes the root. Never rejects. */
  async teardown(): Promise<void> {
    const { client, starting } = this;
    if (client !== undefined) {
      await this.stop(client);
    } else if (starting !== undefined) {
      // A runtime that comes up late is stopped, then the root it may have written to removed again.
      void starting.then(
        async (late) => {
          await this.stop(late);
          await this.removeRoot();
        },
        () => undefined,
      );
    }
    await this.removeRoot();
  }

  /** Logs which teardown step failed, never why: an error's message can quote the conversation. */
  failed(step: string): void {
    const run = this.runId === undefined ? {} : { runId: this.runId };
    this.log.warn({ ...run, step }, "Copilot teardown step failed");
  }

  private async stop(client: CopilotClientPort): Promise<void> {
    const stopped = await race(client.stop(), STOP_LIMIT_MS);
    const outcome: StopOutcome | undefined = stopped.kind === "done" ? stopped.value : undefined;
    if (outcome === "stopped") return;
    this.failed("stop");
    if (outcome === "failed") this.failed("forceStop");
  }

  private async removeRoot(): Promise<void> {
    try {
      await rm(this.root, { recursive: true, force: true });
    } catch {
      this.failed("remove_root");
    }
  }
}
