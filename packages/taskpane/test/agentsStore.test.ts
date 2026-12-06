import type { AgentInfo, AgentsResponse } from "@counsel/shared";
import { afterEach, describe, expect, it, vi } from "vitest";
import { createAgentsStore, recentAgents } from "../src/agents/agentsStore";
import { createLocalStore, type KeyValueStore } from "../src/platform/storage";
import { conformer, deferred, fakeService } from "./threadHarness";

const PREFS_KEY = "counsel.agents.v1";

const agent = (id: string, name: string): AgentInfo => ({ ...conformer, id, name });
const ndaReview = agent("nda-review", "NDA Review");
const documentReview = agent("document-review", "Document Review");
const benchmarking = agent("clause-benchmarking", "Clause Benchmarking");
const keyTerms = agent("key-terms-summary", "Key Terms Summary");

/** Local storage whose every call throws, as in some Office webviews and in private browsing. */
function throwingStorage(): Storage {
  const fail = (): never => {
    throw new DOMException("The operation is insecure.", "SecurityError");
  };
  return {
    get length() {
      return fail();
    },
    clear: fail,
    getItem: fail,
    key: fail,
    removeItem: fail,
    setItem: fail,
  };
}

/** Local storage that works, in memory. */
function workingStorage(): Storage {
  const values = new Map<string, string>();
  return {
    get length() {
      return values.size;
    },
    clear: () => values.clear(),
    getItem: (key) => values.get(key) ?? null,
    key: (index) => [...values.keys()][index] ?? null,
    removeItem: (key) => void values.delete(key),
    setItem: (key, value) => void values.set(key, value),
  };
}

/** Local storage that is full: every write throws. */
function fullStorage(): Storage {
  return {
    ...workingStorage(),
    setItem: () => {
      throw new DOMException("The quota has been exceeded.", "QuotaExceededError");
    },
  };
}

/** Runs `fn` with the page's `localStorage` defined by `descriptor`. */
function withPageStorage(descriptor: PropertyDescriptor, fn: () => void) {
  const original = Object.getOwnPropertyDescriptor(globalThis, "localStorage");
  Object.defineProperty(globalThis, "localStorage", { configurable: true, ...descriptor });
  try {
    fn();
  } finally {
    if (original === undefined) Reflect.deleteProperty(globalThis, "localStorage");
    else Object.defineProperty(globalThis, "localStorage", original);
  }
}

function memoryStore(initial: Record<string, string> = {}): KeyValueStore {
  const values = new Map(Object.entries(initial));
  return { get: (key) => values.get(key), set: (key, value) => void values.set(key, value) };
}

describe("createLocalStore", () => {
  it("keeps values in the page's local storage", () => {
    const storage = workingStorage();
    withPageStorage({ value: storage }, () => {
      createLocalStore().set("k", "v");

      expect(storage.getItem("k")).toBe("v");
      expect(createLocalStore().get("k")).toBe("v");
      expect(createLocalStore().get("missing")).toBeUndefined();
    });
  });

  it("a storage that throws falls back to memory", () => {
    const store = createLocalStore(throwingStorage());

    expect(store.get("k")).toBeUndefined();
    store.set("k", "v");
    expect(store.get("k")).toBe("v");
  });

  it("a full storage keeps the value in memory", () => {
    const store = createLocalStore(fullStorage());

    store.set("k", "v");

    expect(store.get("k")).toBe("v");
  });

  it("local storage that can't be reached falls back to memory", () => {
    const denied = () => {
      throw new DOMException("Access is denied.", "SecurityError");
    };
    withPageStorage({ get: denied }, () => {
      const store = createLocalStore();

      store.set("k", "v");

      expect(store.get("k")).toBe("v");
    });
  });
});

describe("agents store", () => {
  afterEach(() => {
    vi.useRealTimers();
  });

  it("corrupt prefs load the defaults", () => {
    const corrupt = ["{oops", "null", "[]", '{"starred":"nda-review","usage":{}}', '{"starred":[],"usage":{"x":1}}'];
    for (const stored of corrupt) {
      const store = createAgentsStore({ api: fakeService().api, store: memoryStore({ [PREFS_KEY]: stored }) });

      expect(store.getState().prefs, stored).toEqual({ starred: [], usage: {} });
    }
  });

  it("toggleStar and recordRun persist", () => {
    const kv = memoryStore();
    let now = new Date("2026-12-06T09:00:00.000Z");
    const first = createAgentsStore({ api: fakeService().api, store: kv, now: () => now });

    first.getState().toggleStar("nda-review");
    first.getState().toggleStar("document-review");
    first.getState().toggleStar("nda-review");
    first.getState().recordRun("nda-review");
    now = new Date("2026-12-06T10:30:00.000Z");
    first.getState().recordRun("nda-review");

    const prefs = {
      starred: ["document-review"],
      usage: { "nda-review": { runs: 2, lastUsedAt: "2026-12-06T10:30:00.000Z" } },
    };
    expect(first.getState().prefs).toEqual(prefs);
    expect(JSON.parse(kv.get(PREFS_KEY) ?? "")).toEqual(prefs);
    expect(createAgentsStore({ api: fakeService().api, store: kv }).getState().prefs).toEqual(prefs);
  });

  it("stars and runs work for the session when local storage throws", () => {
    const store = createAgentsStore({ api: fakeService().api, store: createLocalStore(throwingStorage()) });

    store.getState().toggleStar("nda-review");
    store.getState().recordRun("nda-review");

    expect(store.getState().prefs.starred).toEqual(["nda-review"]);
    expect(store.getState().prefs.usage["nda-review"]?.runs).toBe(1);
  });

  it("recent agents are the last used first, at most three", async () => {
    const { api } = fakeService([ndaReview, documentReview, benchmarking, keyTerms]);
    const usage = (lastUsedAt: string) => ({ runs: 1, lastUsedAt });
    const prefs = {
      starred: [],
      usage: {
        "nda-review": usage("2026-12-01T09:00:00.000Z"),
        "document-review": usage("2026-12-04T09:00:00.000Z"),
        "clause-benchmarking": usage("2026-12-02T09:00:00Z"),
        "key-terms-summary": usage("2026-12-03T09:00:00.000Z"),
        // No longer in the catalog.
        "retired-agent": usage("2026-12-05T09:00:00.000Z"),
      },
    };
    const store = createAgentsStore({ api, store: memoryStore({ [PREFS_KEY]: JSON.stringify(prefs) }) });
    expect(recentAgents(store.getState())).toEqual([]);

    await store.getState().load();

    expect(recentAgents(store.getState())).toEqual([documentReview, keyTerms, benchmarking]);
    expect(recentAgents(store.getState(), 10)).toEqual([documentReview, keyTerms, benchmarking, ndaReview]);
  });

  it("agents are [] after waitMs and a late catalog replaces them", async () => {
    vi.useFakeTimers();
    const { api } = fakeService();
    const catalog = deferred<AgentsResponse>();
    api.getAgents.mockReturnValueOnce(catalog.promise);
    const store = createAgentsStore({ api, store: memoryStore(), waitMs: 2000 });

    const loaded = store.getState().load();
    expect(store.getState().agents).toBeUndefined();
    vi.advanceTimersByTime(1999);
    expect(store.getState().agents).toBeUndefined();
    vi.advanceTimersByTime(1);
    expect(store.getState().agents).toEqual([]);

    catalog.resolve({ agents: [ndaReview] });
    await loaded;
    expect(store.getState().agents).toEqual([ndaReview]);
  });

  it("a catalog that fails to load is [] at once", async () => {
    const { api } = fakeService();
    api.getAgents.mockRejectedValueOnce(new Error("unavailable"));
    const store = createAgentsStore({ api, store: memoryStore() });

    await store.getState().load();

    expect(store.getState().agents).toEqual([]);
  });

  it("loading again keeps the current catalog until the new one arrives, and the last load wins", async () => {
    vi.useFakeTimers();
    const { api } = fakeService();
    const store = createAgentsStore({ api, store: memoryStore(), waitMs: 2000 });
    api.getAgents.mockResolvedValueOnce({ agents: [ndaReview] });
    await store.getState().load();

    const older = deferred<AgentsResponse>();
    const newer = deferred<AgentsResponse>();
    api.getAgents.mockReturnValueOnce(older.promise).mockReturnValueOnce(newer.promise);
    const loads = [store.getState().load(), store.getState().load()];
    vi.advanceTimersByTime(2000);
    expect(store.getState().agents).toEqual([ndaReview]);

    newer.resolve({ agents: [documentReview] });
    older.resolve({ agents: [benchmarking] });
    await Promise.all(loads);
    expect(store.getState().agents).toEqual([documentReview]);
  });
});
