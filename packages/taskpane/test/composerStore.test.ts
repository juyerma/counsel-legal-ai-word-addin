import { describe, expect, it } from "vitest";
import { createComposerStore, MAX_SOURCES, type SourceRef } from "../src/composer/composerStore";
import { conformer } from "./threadHarness";

const source = (n: number): SourceRef => ({
  id: `doc-${n}`,
  title: `Precedent ${n}`,
  fileName: `Precedent ${n}.docx`,
  type: "precedent",
});

describe("composer store", () => {
  it("addSource ignores a duplicate and stops at ten", () => {
    const store = createComposerStore();

    expect(store.getState().addSource(source(1))).toBe(true);
    expect(store.getState().addSource({ ...source(1), title: "Another title" })).toBe(false);
    expect(store.getState().sources).toEqual([source(1)]);

    for (let n = 2; n <= MAX_SOURCES; n++) expect(store.getState().addSource(source(n))).toBe(true);
    expect(store.getState().addSource(source(11))).toBe(false);
    expect(store.getState().sources).toHaveLength(10);
    expect(store.getState().sources.at(-1)).toEqual(source(10));
  });

  it("removeSource frees a place for another", () => {
    const store = createComposerStore();
    for (let n = 1; n <= MAX_SOURCES; n++) store.getState().addSource(source(n));

    store.getState().removeSource("doc-3");

    expect(store.getState().sources.map((s) => s.id)).not.toContain("doc-3");
    expect(store.getState().addSource(source(11))).toBe(true);
    expect(store.getState().sources).toHaveLength(10);
  });

  it("reset clears text, agent and sources", () => {
    const store = createComposerStore();
    store.getState().setText("Check the payment terms");
    store.getState().setAgent(conformer);
    store.getState().addSource(source(1));

    store.getState().reset();

    expect(store.getState().text).toBe("");
    expect(store.getState().agent).toBeUndefined();
    expect(store.getState().sources).toEqual([]);
  });

  it("setAgent without an agent removes the chip", () => {
    const store = createComposerStore();
    store.getState().setAgent(conformer);
    expect(store.getState().agent).toBe(conformer);

    store.getState().setAgent(undefined);

    expect(store.getState().agent).toBeUndefined();
  });
});
