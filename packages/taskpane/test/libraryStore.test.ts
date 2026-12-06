import type { LibrarySearchResult } from "@counsel/shared";
import { describe, expect, it } from "vitest";
import { createLibraryStore } from "../src/library/libraryStore";
import { fakeService } from "./threadHarness";

const termSheet: LibrarySearchResult = {
  id: "northwind-term-sheet-v3",
  title: "Term Sheet v3",
  fileName: "Term Sheet v3.pdf",
  matter: "northwind",
  type: "termSheet",
  snippet: { text: "Payment: Net 45.", marks: [] },
};

describe("library store", () => {
  it("load lists every document", async () => {
    const { api } = fakeService();
    api.searchLibrary.mockResolvedValue({ results: [termSheet] });
    const store = createLibraryStore({ api });
    expect(store.getState().docs).toBeUndefined();

    await store.getState().load();

    expect(api.searchLibrary).toHaveBeenCalledWith({ q: "", limit: 50 });
    expect(store.getState().docs).toEqual([termSheet]);
    expect(store.getState().failed).toBe(false);
  });

  it("a failed load says so, and loading again clears it", async () => {
    const { api } = fakeService();
    api.searchLibrary.mockRejectedValueOnce(new Error("unavailable")).mockResolvedValueOnce({ results: [termSheet] });
    const store = createLibraryStore({ api });

    await store.getState().load();
    expect(store.getState().failed).toBe(true);
    expect(store.getState().docs).toBeUndefined();

    const retry = store.getState().load();
    expect(store.getState().failed).toBe(false);
    await retry;
    expect(store.getState().docs).toEqual([termSheet]);
  });
});
