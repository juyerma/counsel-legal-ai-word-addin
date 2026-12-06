import type { LibrarySearchResult } from "@counsel/shared";
import { createStore, type StoreApi } from "zustand/vanilla";
import type { ApiClient } from "../api/apiClient";

/** The most documents the service lists at once. */
const LIST_LIMIT = 50;

/** Every Library document, for the composer's picker. */
export type LibraryState = {
  /** Undefined until they load. */
  docs?: LibrarySearchResult[];
  /** The last load failed; a failed reload keeps the documents it had. */
  failed: boolean;
  /** Loads every document; never rejects. */
  load(): Promise<void>;
};

export function createLibraryStore(deps: { api: ApiClient }): StoreApi<LibraryState> {
  const { api } = deps;
  return createStore<LibraryState>()((set) => ({
    failed: false,
    async load() {
      set({ failed: false });
      try {
        const { results } = await api.searchLibrary({ q: "", limit: LIST_LIMIT });
        set({ docs: results });
      } catch {
        set({ failed: true });
      }
    },
  }));
}
