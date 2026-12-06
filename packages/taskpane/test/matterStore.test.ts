import { createMemoryDocumentSettings, type DocumentSettingsPort } from "@counsel/office-gateway";
import { describe, expect, it, vi } from "vitest";
import { createMatterStore } from "../src/matter/matterStore";
import { deferred, fakeService } from "./threadHarness";

const SETTING = "counsel.matter";
const matters = [
  { id: "northwind", name: "Northwind · MSA" },
  { id: "harbor-lane", name: "Harbor Lane · Mutual NDA" },
];

function setup(settings: DocumentSettingsPort = createMemoryDocumentSettings()) {
  const { api } = fakeService();
  api.getMatters.mockResolvedValue({ matters });
  return { api, settings, store: createMatterStore({ api, settings }) };
}

/** Document settings that keep `stored` but can't save: `set` fails as `failure` says. */
function unsavedSettings(stored: Record<string, string>, failure: "throws" | "rejects"): DocumentSettingsPort {
  const settings = createMemoryDocumentSettings(stored);
  return {
    get: (key) => settings.get(key),
    set: () => {
      const error = new Error("Document settings weren't saved");
      if (failure === "throws") throw error;
      return Promise.reject(error);
    },
  };
}

describe("matter store", () => {
  it("the matter comes from the document settings; an unknown id reads as none", async () => {
    const known = setup(createMemoryDocumentSettings({ [SETTING]: "harbor-lane" }));
    expect(known.store.getState().matters).toBeUndefined();
    expect(known.store.getState().matterId).toBeUndefined();

    await known.store.getState().load();

    expect(known.store.getState().matters).toEqual(matters);
    expect(known.store.getState().matterId).toBe("harbor-lane");

    const unknown = setup(createMemoryDocumentSettings({ [SETTING]: "closed-matter" }));
    await unknown.store.getState().load();
    expect(unknown.store.getState().matterId).toBeUndefined();
    expect(unknown.settings.get(SETTING)).toBe("closed-matter");
  });

  it("select saves the matter id in the document, and No matter removes it", async () => {
    const { store, settings } = setup();
    await store.getState().load();

    await store.getState().select("northwind");
    expect(store.getState().matterId).toBe("northwind");
    expect(settings.get(SETTING)).toBe("northwind");

    await store.getState().select(undefined);
    expect(store.getState().matterId).toBeUndefined();
    expect(settings.get(SETTING)).toBeUndefined();
    expect(store.getState().saveFailed).toBe(false);
  });

  it("select changes the matter before the save finishes", async () => {
    const saved = deferred();
    const settings = createMemoryDocumentSettings();
    const { store } = setup({ get: (key) => settings.get(key), set: () => saved.promise });
    await store.getState().load();

    const selecting = store.getState().select("northwind");

    expect(store.getState().matterId).toBe("northwind");
    saved.resolve();
    await selecting;
    expect(store.getState().saveFailed).toBe(false);
  });

  it.each(["throws", "rejects"] as const)("a failed save keeps the matter and sets saveFailed (set %s)", async (how) => {
    const { store } = setup(unsavedSettings({ [SETTING]: "northwind" }, how));
    await store.getState().load();

    await store.getState().select("harbor-lane");

    expect(store.getState().matterId).toBe("harbor-lane");
    expect(store.getState().saveFailed).toBe(true);
  });

  it("a later save that succeeds clears saveFailed", async () => {
    const settings = createMemoryDocumentSettings();
    const set = vi.fn<DocumentSettingsPort["set"]>().mockRejectedValueOnce(new Error("not saved"));
    set.mockImplementation((key, value) => settings.set(key, value));
    const { store } = setup({ get: (key) => settings.get(key), set });
    await store.getState().load();

    await store.getState().select("northwind");
    expect(store.getState().saveFailed).toBe(true);
    await store.getState().select("harbor-lane");

    expect(store.getState().saveFailed).toBe(false);
    expect(settings.get(SETTING)).toBe("harbor-lane");
  });

  it("only the last choice's save says whether it failed", async () => {
    const first = deferred();
    const set = vi.fn<DocumentSettingsPort["set"]>().mockReturnValueOnce(first.promise).mockResolvedValueOnce();
    const { store } = setup({ get: () => undefined, set });
    await store.getState().load();

    const selections = [store.getState().select("northwind"), store.getState().select("harbor-lane")];
    first.reject(new Error("not saved"));
    await Promise.all(selections);

    expect(store.getState().matterId).toBe("harbor-lane");
    expect(store.getState().saveFailed).toBe(false);
  });

  it("a reload keeps the matter chosen in this session", async () => {
    const { api, store } = setup(unsavedSettings({ [SETTING]: "northwind" }, "throws"));
    await store.getState().load();
    await store.getState().select("harbor-lane");

    await store.getState().load();

    expect(api.getMatters).toHaveBeenCalledTimes(2);
    expect(store.getState().matterId).toBe("harbor-lane");
  });

  it("matters that fail to load read as none until a reload, which keeps them if it fails", async () => {
    const { api, store } = setup(createMemoryDocumentSettings({ [SETTING]: "northwind" }));
    api.getMatters.mockRejectedValueOnce(new Error("unavailable"));

    await store.getState().load();
    expect(store.getState().matters).toEqual([]);
    expect(store.getState().matterId).toBeUndefined();

    await store.getState().load();
    expect(store.getState().matters).toEqual(matters);
    expect(store.getState().matterId).toBe("northwind");

    api.getMatters.mockRejectedValueOnce(new Error("unavailable"));
    await store.getState().load();
    expect(store.getState().matters).toEqual(matters);
    expect(store.getState().matterId).toBe("northwind");
  });
});
