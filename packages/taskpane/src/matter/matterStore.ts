import type { DocumentSettingsPort } from "@counsel/office-gateway";
import type { Matter } from "@counsel/shared";
import { createStore, type StoreApi } from "zustand/vanilla";
import type { ApiClient } from "../api/apiClient";

/** The document setting that holds the matter's id: the only thing Counsel keeps in the document. */
const MATTER_SETTING = "counsel.matter";

export type MatterState = {
  /** The Library's matters: undefined until they load; empty if they couldn't. */
  matters?: Matter[];
  /** The document's matter; undefined for none (also when the document names a matter the Library doesn't know). */
  matterId?: string;
  /** The last choice couldn't be saved in the document: it applies until the document closes. */
  saveFailed: boolean;
  /**
   * Loads the matters, then the document's matter, unless the lawyer chose one in this session. A failed reload keeps
   * the matters it had. Never rejects.
   */
  load(): Promise<void>;
  /** Makes `id` (undefined for none) the document's matter at once, then saves it in the document. Never rejects. */
  select(id: string | undefined): Promise<void>;
};

export function createMatterStore(deps: { api: ApiClient; settings: DocumentSettingsPort }): StoreApi<MatterState> {
  const { api, settings } = deps;
  /** The lawyer chose a matter in this session: it stands even if it couldn't be saved. */
  let chosen = false;
  let saves = 0;
  return createStore<MatterState>()((set, get) => ({
    saveFailed: false,
    async load() {
      let matters: Matter[];
      try {
        ({ matters } = await api.getMatters());
      } catch {
        if (get().matters === undefined) set({ matters: [] });
        return;
      }
      const id = chosen ? get().matterId : settings.get(MATTER_SETTING);
      set({ matters, matterId: matters.some((m) => m.id === id) ? id : undefined });
    },
    async select(id) {
      chosen = true;
      const save = ++saves;
      set({ matterId: id });
      let saveFailed = false;
      try {
        // Office's `settings.set` can throw before `set` returns a promise, so it's awaited inside the try.
        await settings.set(MATTER_SETTING, id);
      } catch {
        saveFailed = true;
      }
      // A quicker choice made since then says whether the matter now shown was saved.
      if (save === saves) set({ saveFailed });
    },
  }));
}
