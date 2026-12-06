import type { AgentInfo } from "@counsel/shared";
import { z } from "zod";
import { createStore, type StoreApi } from "zustand/vanilla";
import type { ApiClient } from "../api/apiClient";
import type { KeyValueStore } from "../platform/storage";

/** How long the composer waits for the agent catalog before it lets the lawyer type without it. */
export const AGENTS_WAIT_MS = 2000;

/** Where the lawyer's agent prefs are kept; bump the version if their shape changes. */
const PREFS_KEY = "counsel.agents.v1";

/** The lawyer's starred agents and how often and when they ran each one, by agent id. Never prompts or text. */
export type AgentPrefs = { starred: string[]; usage: Record<string, { runs: number; lastUsedAt: string }> };

const StoredPrefs = z.object({
  starred: z.array(z.string()),
  usage: z.record(z.string(), z.object({ runs: z.number().int().min(0), lastUsedAt: z.iso.datetime() })),
});

export type AgentsState = {
  /**
   * The service's catalog: undefined while it loads, for at most the wait; empty if it can't load (asking without an
   * agent still works). A catalog that arrives late still replaces the empty one.
   */
  agents?: AgentInfo[];
  prefs: AgentPrefs;
  /**
   * Loads the catalog; call it again after a reconnect, which keeps the current catalog until the new one arrives.
   * Only the last load's catalog applies. Settles once the request does; never rejects.
   */
  load(): Promise<void>;
  toggleStar(id: string): void;
  /** Counts a run of the agent, now. */
  recordRun(id: string): void;
};

export type AgentsStoreDeps = {
  api: ApiClient;
  store: KeyValueStore;
  now?: () => Date;
  /** How long `agents` stays undefined without a catalog; `AGENTS_WAIT_MS` by default. */
  waitMs?: number;
};

/** Prefs that are missing, aren't JSON or aren't prefs read as none. */
function readPrefs(store: KeyValueStore): AgentPrefs {
  const stored = store.get(PREFS_KEY);
  if (stored !== undefined) {
    try {
      const parsed = StoredPrefs.safeParse(JSON.parse(stored));
      if (parsed.success) return parsed.data;
    } catch {
      // Not JSON: the defaults.
    }
  }
  return { starred: [], usage: {} };
}

export function createAgentsStore(deps: AgentsStoreDeps): StoreApi<AgentsState> {
  const { api, store, now = () => new Date(), waitMs = AGENTS_WAIT_MS } = deps;
  let loads = 0;
  return createStore<AgentsState>()((set, get) => {
    const savePrefs = (prefs: AgentPrefs) => {
      set({ prefs });
      store.set(PREFS_KEY, JSON.stringify(prefs));
    };
    return {
      prefs: readPrefs(store),
      async load() {
        const load = ++loads;
        const isLatest = () => load === loads;
        const giveUp = () => {
          if (isLatest() && get().agents === undefined) set({ agents: [] });
        };
        const timer = setTimeout(giveUp, waitMs);
        try {
          const { agents } = await api.getAgents();
          if (isLatest()) set({ agents });
        } catch {
          giveUp();
        } finally {
          clearTimeout(timer);
        }
      },
      toggleStar(id) {
        const { starred, usage } = get().prefs;
        savePrefs({ starred: starred.includes(id) ? starred.filter((s) => s !== id) : [...starred, id], usage });
      },
      recordRun(id) {
        const { starred, usage } = get().prefs;
        const runs = Object.hasOwn(usage, id) ? (usage[id]?.runs ?? 0) : 0;
        savePrefs({ starred, usage: { ...usage, [id]: { runs: runs + 1, lastUsedAt: now().toISOString() } } });
      },
    };
  });
}

/**
 * The catalog's agents the lawyer ran, the last used first, at most `limit`. A new array on every call: select it with
 * `useShallow`, or compute it in a memo.
 */
export function recentAgents(
  state: { agents?: readonly AgentInfo[]; prefs: AgentPrefs },
  limit = 3,
): AgentInfo[] {
  const { usage } = state.prefs;
  return (state.agents ?? [])
    .flatMap((agent) => {
      const used = Object.hasOwn(usage, agent.id) ? usage[agent.id] : undefined;
      return used === undefined ? [] : [{ agent, at: Date.parse(used.lastUsedAt) }];
    })
    .sort((a, b) => b.at - a.at)
    .slice(0, limit)
    .map(({ agent }) => agent);
}
