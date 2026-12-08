import type { ModelInfo } from "@counsel/shared";
import { z } from "zod";
import { createStore, type StoreApi } from "zustand/vanilla";
import { createLocalStore, type KeyValueStore } from "../platform/storage";

/** Where the runner choice is kept, on this machine only; bump the key if its shape changes. */
const RUNNER_KEY = "counsel.runner";

/** The runners the lawyer can choose. */
export type RunnerProvider = "mock" | "copilot";

/** The runner each run asks for. `model` is Copilot's: without it, Copilot uses its default. */
export type RunnerSettings = { provider: RunnerProvider; model?: string };

const StoredRunner = z.object({ provider: z.enum(["mock", "copilot"]), model: z.string().min(1).optional() });

export type SettingsState = {
  runner: RunnerSettings;
  /** Chooses the runner for the runs sent from now on; Copilot's model stays chosen. */
  setProvider(provider: RunnerProvider): void;
  /** Chooses Copilot's model; undefined for its default. */
  setModel(model: string | undefined): void;
  /**
   * Copilot's models as the service lists them: a chosen model no longer among them falls back to the default. An
   * empty list (signed out, or the models couldn't be listed) says nothing about the model, which stays chosen.
   */
  modelsListed(models: readonly ModelInfo[]): void;
};

/** A choice that is missing, isn't JSON or isn't a runner reads as the mock. */
function readRunner(storage: KeyValueStore): RunnerSettings {
  const stored = storage.get(RUNNER_KEY);
  if (stored !== undefined) {
    try {
      const parsed = StoredRunner.safeParse(JSON.parse(stored));
      if (parsed.success) return parsed.data;
    } catch {
      // Not JSON: the default.
    }
  }
  return { provider: "mock" };
}

/** The lawyer's runner choice, kept in `storage` (the page's local storage by default). */
export function createSettingsStore(storage: KeyValueStore = createLocalStore()): StoreApi<SettingsState> {
  return createStore<SettingsState>()((set, get) => {
    const save = (runner: RunnerSettings) => {
      set({ runner });
      storage.set(RUNNER_KEY, JSON.stringify(runner));
    };
    return {
      runner: readRunner(storage),
      setProvider(provider) {
        if (provider !== get().runner.provider) save({ ...get().runner, provider });
      },
      setModel(model) {
        const { provider } = get().runner;
        save(model === undefined ? { provider } : { provider, model });
      },
      modelsListed(models) {
        const { model } = get().runner;
        if (model === undefined || models.length === 0) return;
        if (!models.some((listed) => listed.id === model)) get().setModel(undefined);
      },
    };
  });
}
