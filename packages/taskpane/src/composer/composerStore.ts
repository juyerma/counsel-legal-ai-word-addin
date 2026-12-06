import type { AgentInfo, LibraryDocumentType } from "@counsel/shared";
import { createStore, type StoreApi } from "zustand/vanilla";

/** A Library document attached to the prompt. */
export type SourceRef = { id: string; title: string; fileName: string; type: LibraryDocumentType };

/** The most documents a prompt can have attached. */
export const MAX_SOURCES = 10;

/** What the lawyer is composing: the prompt, the agent chip and the source chips. */
export type ComposerState = {
  text: string;
  agent?: AgentInfo;
  /** In the order they were added. */
  sources: SourceRef[];
  setText(text: string): void;
  /** Sets the agent chip, or removes it without an agent. */
  setAgent(agent?: AgentInfo): void;
  /** Attaches the document; false (and nothing changes) when it's already attached or `MAX_SOURCES` are. */
  addSource(source: SourceRef): boolean;
  removeSource(id: string): void;
  /** Empties the composer: no text, agent or sources. */
  reset(): void;
};

export function createComposerStore(): StoreApi<ComposerState> {
  return createStore<ComposerState>()((set, get) => ({
    text: "",
    sources: [],
    setText: (text) => set({ text }),
    setAgent: (agent) => set({ agent }),
    addSource(source) {
      const { sources } = get();
      if (sources.length >= MAX_SOURCES || sources.some((s) => s.id === source.id)) return false;
      set({ sources: [...sources, source] });
      return true;
    },
    removeSource: (id) => set({ sources: get().sources.filter((s) => s.id !== id) }),
    reset: () => set({ text: "", agent: undefined, sources: [] }),
  }));
}
