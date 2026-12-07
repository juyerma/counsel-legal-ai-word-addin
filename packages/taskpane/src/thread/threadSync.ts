import type { SuggestionStatusUpdate } from "@counsel/shared";
import type { StoreApi } from "zustand/vanilla";
import { isNotFound, isServiceLost, type ApiClient } from "../api/apiClient";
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

const defaultSleep = (ms: number) => new Promise<void>((resolve) => setTimeout(resolve, ms));

/** A suggestion the sync follows, in the thread and run it belongs to. */
type Entry = {
  readonly threadId: string;
  readonly runId: string;
  readonly suggestionId: string;
  /** The store's local id for its run, the last time the run was in the store. */
  runLocalId: string;
  /** The suggestion as the store has it now; once its run has left the store, as the store last had it. */
  item: SuggestionItem;
  /**
   * The key of the view the thread has: the one last sent, or the one it arrived or was restored with; undefined
   * once a send failed, when it's unknown.
   */
  sentKey: string | undefined;
  /** A request for it is in flight, or waits to be tried again. */
  busy: boolean;
  /** Its run is in the store. */
  live: boolean;
};

const entryKey = (threadId: string, runId: string, suggestionId: string) => `${threadId}\n${runId}\n${suggestionId}`;

/** Its view differs from the one the thread is known to have. */
function unsent(entry: Entry): boolean {
  const view = savedView(entry.item);
  return view !== undefined && keyOf(view) !== entry.sentKey;
}

/** The parts of a suggestion item its saved view holds, every one present (undefined when absent), to patch with. */
function viewFields({ status, verified, record, appliedOps, messageKey }: SuggestionItem): Partial<SuggestionItem> {
  return { status, verified, record, appliedOps, messageKey };
}

/**
 * Saves each suggestion's status in its thread. After every store change, each suggestion of a run with a `runId`,
 * in a thread with a `threadId`, whose saved view (`status`, `verified`, `record`, `appliedOps`, `messageKey`) differs
 * from the one the thread has is posted whole with `updateSuggestion` (the service replaces what it saved), unless
 * it's `applying`. What a suggestion arrives with from the stream, or is restored with, the thread has already. One
 * request per suggestion at a time, sending its latest view.
 *
 * A 404 is tried again (`NOT_FOUND_RETRIES` times, `NOT_FOUND_RETRY_MS` apart, with the latest view), then given up:
 * the service has no such suggestion. A failure that finds the service gone (`isServiceLost`) marks the store
 * `serviceLost`, so the pane offers Retry. Any other failure leaves the view unsent, unless it changed meanwhile: then
 * its latest view goes at once. A view the service hasn't taken is kept even once its run leaves the store (New
 * thread, another thread opened), until it is sent: the next change sends it, and when `serviceLost` goes from true to
 * false every such view is sent. A thread opened again whose restored view differs from such a view (the service
 * didn't get it) shows this pane's view again, and sends it.
 */
export function createThreadSync(deps: ThreadSyncDeps): ThreadSync {
  const { store, api, sleep = defaultSleep } = deps;
  /** By thread, run and suggestion id. */
  const entries = new Map<string, Entry>();
  let disposed = false;
  let lost = store.getState().serviceLost;

  /** Forgets an entry whose run left the store once the thread has its view. */
  const forgetIfDone = (key: string, entry: Entry) => {
    if (!entry.live && !entry.busy && !unsent(entry)) entries.delete(key);
  };

  const post = async (key: string, entry: Entry): Promise<void> => {
    entry.busy = true;
    let retries = 0;
    try {
      while (!disposed) {
        const { item } = entry;
        const view = savedView(item);
        const viewKey = keyOf(view);
        if (view === undefined || viewKey === entry.sentKey) return;
        try {
          await api.updateSuggestion(entry.threadId, entry.suggestionId, view);
          entry.sentKey = viewKey;
          retries = 0;
        } catch (error) {
          entry.sentKey = undefined;
          if (isNotFound(error)) {
            if (retries < NOT_FOUND_RETRIES) {
              retries += 1;
              await sleep(NOT_FOUND_RETRY_MS);
              continue;
            }
            // The service has no such thread or suggestion: sending this view again can't help.
            entry.sentKey = viewKey;
          } else if (isServiceLost(error)) {
            // Sent once the service is back.
            store.getState().serviceLostDetected();
            return;
          }
          retries = 0;
          // Unsent, unless it changed meanwhile: then its latest view goes now.
          if (entry.item === item) return;
        }
      }
    } finally {
      entry.busy = false;
      forgetIfDone(key, entry);
    }
  };

  const send = (key: string, entry: Entry) => {
    if (!entry.busy) void post(key, entry);
  };

  const observe = (state: ThreadState) => {
    const restored = lost && !state.serviceLost;
    lost = state.serviceLost;
    const { threadId } = state;
    const live = new Set<Entry>();
    /** Runs opened again whose restored view differs from this pane's: the pane's view shows again. */
    const reshown: { runLocalId: string; mine: SuggestionItem }[] = [];
    if (threadId !== undefined) {
      for (const run of state.runs) {
        const { runId, localId } = run;
        if (runId === undefined) continue;
        for (const item of run.suggestions) {
          const suggestionId = item.suggestion.id;
          const key = entryKey(threadId, runId, suggestionId);
          const entry = entries.get(key);
          if (entry === undefined) {
            const created: Entry = {
              threadId,
              runId,
              suggestionId,
              runLocalId: localId,
              item,
              sentKey: keyOf(savedView(item)),
              busy: false,
              live: true,
            };
            entries.set(key, created);
            live.add(created);
            continue;
          }
          live.add(entry);
          entry.live = true;
          if (entry.runLocalId !== localId) {
            // Its thread was opened again: the restored item has what the service had, which may lack this pane's
            // latest view if that wasn't sent, or is in flight.
            const mine = entry.item;
            const mayLack = entry.busy || unsent(entry);
            entry.runLocalId = localId;
            entry.item = item;
            entry.sentKey = keyOf(savedView(item));
            const view = savedView(mine);
            if (mayLack && view !== undefined && keyOf(view) !== entry.sentKey) {
              reshown.push({ runLocalId: localId, mine });
            }
          } else if (entry.item !== item) {
            entry.item = item;
            send(key, entry);
          }
        }
      }
    }
    // Runs that left the store (New thread, or another thread opened) keep only what the thread doesn't have yet.
    for (const [key, entry] of entries) {
      if (live.has(entry)) continue;
      entry.live = false;
      forgetIfDone(key, entry);
    }
    // Each patch comes back here as a change, which sends it.
    for (const { runLocalId, mine } of reshown) {
      store.getState().patchSuggestion(runLocalId, mine.suggestion.id, viewFields(mine));
    }
    if (restored) for (const [key, entry] of entries) if (unsent(entry)) send(key, entry);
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
