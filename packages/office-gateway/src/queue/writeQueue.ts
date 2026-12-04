export type WritePriority = "user" | "stream" | "maintenance";

export type WriteJob<T> = {
  label: string;
  priority: WritePriority;
  run: () => Promise<T>;
  signal?: AbortSignal;
};

type Lane = WritePriority | "read";

type Entry = {
  label: string;
  lane: Lane;
  /** Runs the job and settles its promise; never rejects. */
  start(): Promise<void>;
};

const LANE_ORDER: readonly Lane[] = ["user", "read", "stream", "maintenance"];
const LANE_ORDER_PAUSED: readonly Lane[] = ["user", "read"];

const abortError = () => new DOMException("Aborted", "AbortError");

/**
 * The single writer for one document. Every Word write (or read-then-write) and every lane read goes
 * through it, and only one job runs at a time. A running job is never preempted or interrupted.
 */
export class WriteQueue {
  #pending: Entry[] = [];
  #running = false;
  #pausedReason: string | null = null;

  get pausedReason(): string | null {
    return this.#pausedReason;
  }

  /** Jobs waiting to start, across both lanes. */
  get pending(): number {
    return this.#pending.length;
  }

  write<T>(job: WriteJob<T>): Promise<T> {
    return this.#enqueue(job.label, job.priority, job.run, job.signal);
  }

  read<T>(label: string, run: () => Promise<T>): Promise<T> {
    return this.#enqueue(label, "read", run, undefined);
  }

  /** Holds `stream` and `maintenance` writes; `user` writes and reads still run. */
  pause(reason: string): void {
    this.#pausedReason = reason;
  }

  resume(): void {
    this.#pausedReason = null;
    this.#pump();
  }

  #enqueue<T>(label: string, lane: Lane, run: () => Promise<T>, signal: AbortSignal | undefined): Promise<T> {
    return new Promise<T>((resolve, reject) => {
      if (signal?.aborted) {
        reject(abortError());
        return;
      }
      const onAbort = () => {
        const i = this.#pending.indexOf(entry);
        if (i >= 0) this.#pending.splice(i, 1);
        reject(abortError());
      };
      const entry: Entry = {
        label,
        lane,
        start: () => {
          signal?.removeEventListener("abort", onAbort);
          if (signal?.aborted) {
            reject(abortError());
            return Promise.resolve();
          }
          // The executor turns a synchronous throw from `run` into a rejection.
          return new Promise<T>((r) => r(run())).then(resolve, reject);
        },
      };
      signal?.addEventListener("abort", onAbort, { once: true });
      this.#pending.push(entry);
      this.#pump();
    });
  }

  #pump(): void {
    if (this.#running) return;
    const entry = this.#takeNext();
    if (!entry) return;
    this.#running = true;
    void entry.start().finally(() => {
      this.#running = false;
      this.#pump();
    });
  }

  #takeNext(): Entry | undefined {
    for (const lane of this.#pausedReason === null ? LANE_ORDER : LANE_ORDER_PAUSED) {
      const i = this.#pending.findIndex((e) => e.lane === lane);
      if (i >= 0) return this.#pending.splice(i, 1)[0];
    }
    return undefined;
  }
}
