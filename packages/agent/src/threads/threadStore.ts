import { randomUUID } from "node:crypto";
import fs from "node:fs/promises";
import path from "node:path";
import { Thread, ThreadSummary, type SuggestionStatusUpdate, type ThreadRunRecord } from "@counsel/shared";

/** The most threads `list` returns. */
const LIST_LIMIT = 100;
/** How many thread files `list` reads at once. */
const READ_BATCH = 32;

/**
 * Saved threads, one `<id>.json` file each. Ids are UUIDs the store generates; any other id is not found, so no
 * path is ever built from one. A file that doesn't parse as a `Thread` reads as not found and is logged by name.
 * Threads are written and read as version 1, including files saved before threads carried a version.
 */
export interface ThreadStore {
  create(input: { docKey?: string; matterId?: string; title: string }): Promise<Thread>;
  get(id: string): Promise<Thread | undefined>;
  /** Most recently updated first, at most 100; `docKey` keeps that document's threads, `agentId` those it ran in. */
  list(filter?: { docKey?: string; agentId?: string }): Promise<ThreadSummary[]>;
  /** False when there was no such thread. */
  delete(id: string): Promise<boolean>;
  /** False when there is no such thread. */
  addRun(threadId: string, run: ThreadRunRecord): Promise<boolean>;
  /** False when there is no such thread or run. */
  updateRun(threadId: string, runId: string, update: (run: ThreadRunRecord) => ThreadRunRecord): Promise<boolean>;
  /** Replaces the suggestion's saved view (everything but the suggestion itself) with `update`. */
  updateSuggestion(
    threadId: string,
    suggestionId: string,
    update: SuggestionStatusUpdate,
  ): Promise<"ok" | "thread_not_found" | "suggestion_not_found">;
}

export interface ThreadStoreDeps {
  dir: string;
  log: { warn(details: object, message: string): void };
  now?: () => Date;
}

const isThreadId = (id: string): boolean => Thread.shape.id.safeParse(id).success;

const errorCode = (error: unknown): string | undefined =>
  error instanceof Error ? (error as NodeJS.ErrnoException).code : undefined;

function parseJson(text: string): unknown {
  try {
    return JSON.parse(text);
  } catch {
    return undefined;
  }
}

export function createThreadStore({ dir, log, now = () => new Date() }: ThreadStoreDeps): ThreadStore {
  const chains = new Map<string, Promise<void>>();

  const fileOf = (id: string): string => path.join(dir, `${id}.json`);

  /** Runs `task` once every earlier write to thread `id` has settled, so one thread's writes never interleave. */
  function serialize<T>(id: string, task: () => Promise<T>): Promise<T> {
    const result = (chains.get(id) ?? Promise.resolve()).then(task);
    const settled = result.then(
      () => undefined,
      () => undefined,
    );
    chains.set(id, settled);
    void settled.then(() => {
      if (chains.get(id) === settled) chains.delete(id);
    });
    return result;
  }

  /** Thread `id` as saved; undefined when there's no file or it doesn't parse (logged by file name only). */
  async function read(id: string): Promise<Thread | undefined> {
    let text: string;
    try {
      text = await fs.readFile(fileOf(id), "utf8");
    } catch (error) {
      if (errorCode(error) === "ENOENT") return undefined;
      throw error;
    }
    const parsed = Thread.safeParse(parseJson(text));
    if (parsed.success) return { ...parsed.data, version: 1 };
    log.warn({ file: `${id}.json` }, "unreadable thread file");
    return undefined;
  }

  /** `read` for `list`: a file that can't be read is skipped, logged by name and error code. */
  async function readListed(id: string): Promise<Thread | undefined> {
    try {
      return await read(id);
    } catch (error) {
      log.warn({ file: `${id}.json`, code: errorCode(error) }, "unreadable thread file");
      return undefined;
    }
  }

  /** Validates `thread`, writes it as version 1 to a fresh 0600 temporary file and renames that over `<id>.json`. */
  async function write(thread: Thread): Promise<void> {
    const text = JSON.stringify(Thread.parse({ ...thread, version: 1 }));
    await fs.mkdir(dir, { recursive: true, mode: 0o700 });
    const file = fileOf(thread.id);
    const temp = `${file}.tmp`;
    try {
      // writeFile's mode only applies when it creates the file, so drop any leftover and create exclusively.
      await fs.rm(temp, { force: true });
      await fs.writeFile(temp, text, { mode: 0o600, flag: "wx" });
      await fs.rename(temp, file);
    } catch (error) {
      await fs.rm(temp, { force: true });
      throw error;
    }
  }

  /**
   * Reads thread `id`, lets `change` edit it in place and saves it with a new `updatedAt`, unless `change` returns
   * false (nothing found to change).
   */
  function modify(id: string, change: (thread: Thread) => boolean): Promise<"missing" | "unchanged" | "written"> {
    if (!isThreadId(id)) return Promise.resolve("missing");
    return serialize(id, async () => {
      const thread = await read(id);
      if (thread === undefined) return "missing";
      if (!change(thread)) return "unchanged";
      await write({ ...thread, updatedAt: now().toISOString() });
      return "written";
    });
  }

  return {
    async create({ docKey, matterId, title }) {
      const at = now().toISOString();
      const thread: Thread = {
        version: 1,
        id: randomUUID(),
        ...(docKey === undefined ? {} : { docKey }),
        title,
        ...(matterId === undefined ? {} : { matterId }),
        createdAt: at,
        updatedAt: at,
        runs: [],
      };
      await serialize(thread.id, () => write(thread));
      return thread;
    },

    get: (id) => (isThreadId(id) ? read(id) : Promise.resolve(undefined)),

    async list({ docKey, agentId } = {}) {
      let names: string[];
      try {
        names = await fs.readdir(dir);
      } catch (error) {
        if (errorCode(error) === "ENOENT") return [];
        throw error;
      }
      const ids = names
        .filter((name) => name.endsWith(".json"))
        .map((name) => name.slice(0, -".json".length))
        .filter(isThreadId);
      const threads: Thread[] = [];
      for (let start = 0; start < ids.length; start += READ_BATCH) {
        const batch = await Promise.all(ids.slice(start, start + READ_BATCH).map(readListed));
        for (const thread of batch) {
          if (thread === undefined) continue;
          if (docKey !== undefined && thread.docKey !== docKey) continue;
          if (agentId !== undefined && !thread.runs.some((run) => run.agentId === agentId)) continue;
          threads.push(thread);
        }
      }
      return threads
        .sort((a, b) => Date.parse(b.updatedAt) - Date.parse(a.updatedAt))
        .slice(0, LIST_LIMIT)
        .map((thread) => ThreadSummary.parse(thread));
    },

    delete(id) {
      if (!isThreadId(id)) return Promise.resolve(false);
      return serialize(id, async () => {
        try {
          await fs.unlink(fileOf(id));
          return true;
        } catch (error) {
          if (errorCode(error) === "ENOENT") return false;
          throw error;
        }
      });
    },

    async addRun(threadId, run) {
      const outcome = await modify(threadId, (thread) => {
        thread.runs.push(run);
        return true;
      });
      return outcome === "written";
    },

    async updateRun(threadId, runId, update) {
      const outcome = await modify(threadId, (thread) => {
        const index = thread.runs.findIndex((run) => run.runId === runId);
        const run = thread.runs[index];
        if (run === undefined) return false;
        thread.runs[index] = update(run);
        return true;
      });
      return outcome === "written";
    },

    async updateSuggestion(threadId, suggestionId, update) {
      const outcome = await modify(threadId, (thread) => {
        for (const run of thread.runs) {
          const index = run.suggestions.findIndex((saved) => saved.suggestion.id === suggestionId);
          const saved = run.suggestions[index];
          if (saved === undefined) continue;
          run.suggestions[index] = { ...update, suggestion: saved.suggestion };
          return true;
        }
        return false;
      });
      if (outcome === "missing") return "thread_not_found";
      return outcome === "unchanged" ? "suggestion_not_found" : "ok";
    },
  };
}
