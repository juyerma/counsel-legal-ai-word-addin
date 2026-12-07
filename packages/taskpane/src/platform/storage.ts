/** Strings the pane keeps across sessions. */
export interface KeyValueStore {
  /** The value, or undefined when it isn't set. */
  get(key: string): string | undefined;
  set(key: string, value: string): void;
}

function pageStorage(name: "localStorage" | "sessionStorage"): Storage | undefined {
  try {
    return globalThis[name];
  } catch {
    return undefined;
  }
}

/**
 * Local storage (`storage`, or the page's). From the first time local storage throws (some Office webviews and private
 * browsing refuse access to it, or it's full), the store keeps every value in memory for the rest of the session
 * instead. It never throws.
 */
export function createLocalStore(storage?: Storage): KeyValueStore {
  return storeFallingBackToMemory(storage ?? pageStorage("localStorage"));
}

/**
 * The page's session storage, which lasts as long as the tab: a reload keeps it. Like `createLocalStore`, it falls
 * back to memory and never throws.
 */
export function createSessionStore(): KeyValueStore {
  return storeFallingBackToMemory(pageStorage("sessionStorage"));
}

function storeFallingBackToMemory(storage: Storage | undefined): KeyValueStore {
  let web = storage;
  const memory = new Map<string, string>();
  return {
    get(key) {
      if (web !== undefined) {
        try {
          return web.getItem(key) ?? undefined;
        } catch {
          web = undefined;
        }
      }
      return memory.get(key);
    },
    set(key, value) {
      if (web !== undefined) {
        try {
          web.setItem(key, value);
          return;
        } catch {
          web = undefined;
        }
      }
      memory.set(key, value);
    },
  };
}
