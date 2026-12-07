import { CounselError } from "@counsel/office-gateway";
import type { SuggestionStatusUpdate } from "@counsel/shared";
import type { StoreApi } from "zustand/vanilla";
import type { ApiClient, ApiErrorDebug } from "../api/apiClient";
import type { SuggestionItem, ThreadState } from "./threadStore";

/**
 * How many more times a status the service answers 404 to is sent before it's dropped: the service may not have
 * saved a suggestion that just arrived.
 */
export const NOT_FOUND_RETRIES = 3;
/** How long the sync waits before sending such a status again. */
export const NOT_FOUND_RETRY_MS = 250;

export type ThreadSyncDeps = {
  store: StoreApi<ThreadState>;
  api: ApiClient;
  /** Waits before a status is sent again; injectable for tests. */
  sleep?: (ms: number) => Promise<void>;
};

export type ThreadSync = {
  /** Stops following the store; a request in flight still completes, but nothing more is sent. */
  dispose(): void;
};

/** What a thread saves of a suggestion; undefined while it's `applying`, which is never saved. */
function savedView(item: SuggestionItem): SuggestionStatusUpdate | undefined {
  const { status, verified, record, appliedOps, messageKey } = item;
  if (status === "applying") return undefined;
  return {
    status,
    ...(verified === undefined ? {} : { verified }),
    ...(record === undefined ? {} : { record }),
    ...(appliedOps === undefined ? {} : { appliedOps }),
    ...(messageKey === undefined ? {} : { messageKey }),
  };
}

/** Equal views have equal keys. */
const keyOf = (view: SuggestionStatusUpdate | undefined): string => JSON.stringify(view ?? null);

function isNotFound(error: unknown): boolean {
  if (!(error instanceof CounselError) || error.kind !== "api") return false;
  const debug = error.debug as ApiErrorDebug | null | undefined;
  return typeof debug === "object" && debug?.status === 404;
}

const defaultSleep = (ms: number) => new Promise<void>((resolve) => setTimeout(resolve, ms));

/** A suggestion the sync follows. */
type Entry = {
  readonly threadId: string;
  readonly suggestionId: string;
  /** The suggestion as the store has it now. */
  item: SuggestionItem;
  /**
   * The key of the view the thread has: the one last sent, or the one it arrived or was restored with; undefined
   * once a send failed, when it's unknown.
   */
  sentKey: string | undefined;
  /** A request for it is in flight, or waits to be tried again. */
  busy: boolean;
};

/**
 * Saves each suggestion's status in its thread. After every store change, each suggestion of a run with a `runId`,
 * in a thread with a `threadId`, whose saved view (`status`, `verified`, `record`, `appliedOps`, `messageKey`) differs
 * from the one the thread has is posted whole with `updateSuggestion` (the service replaces what it saved), unless
 * it's `applying`. What a suggestion arrives with from the stream, or is restored with, the thread has already. One
 * request per suggestion at a time, sending its latest view. A 404 is tried again (`NOT_FOUND_RETRIES` times,
 * `NOT_FOUND_RETRY_MS` apart, with the latest view); any other failure drops the view, and the suggestion's next
 * change sends it whole again.
 */
export function createThreadSync(deps: ThreadSyncDeps): ThreadSync {
  const { store, api, sleep = defaultSleep } = deps;
  /** By run (local id) and suggestion id. */
  const entries = new Map<string, Entry>();
  let disposed = false;

  const post = async (entry: Entry): Promise<void> => {
    entry.busy = true;
    let retries = 0;
    try {
      while (!disposed) {
        const { item } = entry;
        const view = savedView(item);
        const key = keyOf(view);
        if (view === undefined || key === entry.sentKey) return;
        try {
          await api.updateSuggestion(entry.threadId, entry.suggestionId, view);
          entry.sentKey = key;
          retries = 0;
        } catch (error) {
          entry.sentKey = undefined;
          if (isNotFound(error) && retries < NOT_FOUND_RETRIES) {
            retries += 1;
            await sleep(NOT_FOUND_RETRY_MS);
            continue;
          }
          retries = 0;
          // Dropped, unless it changed meanwhile: then its latest view goes now.
          if (entry.item === item) return;
        }
      }
    } finally {
      entry.busy = false;
    }
  };

  const observe = (state: ThreadState) => {
    const { threadId } = state;
    const live = new Set<string>();
    if (threadId !== undefined) {
      for (const run of state.runs) {
        if (run.runId === undefined) continue;
        for (const item of run.suggestions) {
          const key = `${run.localId}\n${item.suggestion.id}`;
          live.add(key);
          const entry = entries.get(key);
          if (entry === undefined) {
            const sentKey = keyOf(savedView(item));
            entries.set(key, { threadId, suggestionId: item.suggestion.id, item, sentKey, busy: false });
          } else if (entry.item !== item) {
            entry.item = item;
            if (!entry.busy) void post(entry);
          }
        }
      }
    }
    // Runs that left the store (New thread, or another thread opened) keep only their requests in flight.
    for (const [key, entry] of entries) {
      if (!live.has(key) && !entry.busy) entries.delete(key);
    }
  };

  const unsubscribe = store.subscribe(observe);
  observe(store.getState());

  return {
    dispose() {
      disposed = true;
      unsubscribe();
    },
  };
}
