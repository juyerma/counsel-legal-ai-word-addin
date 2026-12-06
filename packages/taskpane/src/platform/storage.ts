/** Strings the pane keeps across sessions. */
export interface KeyValueStore {
  /** The value, or undefined when it isn't set. */
  get(key: string): string | undefined;
  set(key: string, value: string): void;
}

function pageLocalStorage(): Storage | undefined {
  try {
    return globalThis.localStorage;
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
  let local = storage ?? pageLocalStorage();
  const memory = new Map<string, string>();
  return {
    get(key) {
      if (local !== undefined) {
        try {
          return local.getItem(key) ?? undefined;
        } catch {
          local = undefined;
        }
      }
      return memory.get(key);
    },
    set(key, value) {
      if (local !== undefined) {
        try {
          local.setItem(key, value);
          return;
        } catch {
          local = undefined;
        }
      }
      memory.set(key, value);
    },
  };
}
