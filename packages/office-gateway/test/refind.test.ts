import { expect, test } from "vitest";
import { locateParagraphsOrText } from "../src/word/locate";
import { refindByText, type ParagraphWant } from "../src/word/refind";
import { createFakeWord, type FakeParagraph, type FakeWordInit } from "./helpers/fakeWord";
import { P7_CANONICAL, P7_TEXT, wordCaps } from "./helpers/wordFixtures";

const listed = (...entries: [string, number][]) =>
  entries.map(([text, ordinal]) => ({ key: `k${ordinal}`, text, ordinal }));

test("one exact match is found", () => {
  const paragraphs = listed(["Net 30.", 0], ["Net 45.", 1], ["Net 45. ", 2]);
  expect(refindByText(paragraphs, { text: "Net 45." })).toEqual({ kind: "found", key: "k1" });
  expect(refindByText(paragraphs, { text: "Net 60." })).toEqual({ kind: "none" });
});

test("the nearest of several matches is found when it is strictly nearest", () => {
  const paragraphs = listed(["Net 45.", 3], ["Other.", 4], ["Net 45.", 9]);
  expect(refindByText(paragraphs, { text: "Net 45.", ordinal: 4 })).toEqual({ kind: "found", key: "k3" });
  expect(refindByText(paragraphs, { text: "Net 45.", ordinal: 8 })).toEqual({ kind: "found", key: "k9" });
});

test("two equally near matches are a conflict", () => {
  const paragraphs = listed(["Net 45.", 3], ["Net 45.", 5]);
  expect(refindByText(paragraphs, { text: "Net 45.", ordinal: 4 })).toEqual({ kind: "ambiguous" });
  expect(refindByText(paragraphs, { text: "Net 45." })).toEqual({ kind: "ambiguous" });
});

test("empty text is never found", () => {
  expect(refindByText(listed(["", 0]), { text: "", ordinal: 0 })).toEqual({ kind: "none" });
});

test("a paragraph deleted as a tracked change is found by the text it reads marked as deleted", () => {
  const paragraphs = [
    { key: "k0", text: "Net 45.", ordinal: 0 },
    { key: "k1", text: "", deletedText: "Net 45.", ordinal: 1 },
    { key: "k2", text: "", ordinal: 2 },
    { key: "k3", text: "", deletedText: "Net 60.", ordinal: 3 },
  ];
  expect(refindByText(paragraphs, { deletedText: "Net 45." })).toEqual({ kind: "found", key: "k1" });
  expect(refindByText(paragraphs, { text: "Net 45." })).toEqual({ kind: "found", key: "k0" });
  expect(refindByText(paragraphs, { deletedText: "Net 30." })).toEqual({ kind: "none" });
  expect(refindByText(paragraphs, { deletedText: "" })).toEqual({ kind: "none" });

  // Several, as for text: the one strictly nearest the ordinal, else ambiguous.
  const twice = [...paragraphs, { key: "k5", text: "", deletedText: "Net 45.", ordinal: 5 }];
  expect(refindByText(twice, { deletedText: "Net 45.", ordinal: 2 })).toEqual({ kind: "found", key: "k1" });
  expect(refindByText(twice, { deletedText: "Net 45.", ordinal: 3 })).toEqual({ kind: "ambiguous" });
  expect(refindByText(twice, { deletedText: "Net 45." })).toEqual({ kind: "ambiguous" });
});

const para = (pid: string, text: string): FakeParagraph => ({ pid, text });

async function locate(init: FakeWordInit, wants: ParagraphWant[], pageSize?: number, caps = wordCaps()) {
  const fake = createFakeWord(init);
  const found = await fake.run(async (ctx) => {
    const located = await locateParagraphsOrText(ctx, () => ctx.sync(), caps, wants, "uniqueLocalId", pageSize);
    return new Map(
      [...located].map(([pid, l]) => [
        pid,
        l === "ambiguous" ? l : { id: l.paragraph.uniqueLocalId, ordinal: l.ordinal, refound: l.refound },
      ]),
    );
  });
  return { found, log: fake.log };
}

test("when every id is found, no paragraph's text is read", async () => {
  const { found, log } = await locate({ paragraphs: [para("a", "One."), para("b", "Two.")] }, [
    { pid: "b", text: "Two.", ordinal: 1 },
  ]);
  expect(found).toEqual(new Map([["b", { id: "b", ordinal: 1, refound: false }]]));
  expect(log.syncs).toBe(1);
  expect(log.bodyPageLoads).toHaveLength(1);
  expect(log.getTextCalls).toEqual([]);
});

test("a missing id is found again by its canonical text; one without text is absent", async () => {
  const paragraphs = [para("a", "One."), { pid: "b2", text: P7_TEXT, canonical: P7_CANONICAL }, para("c", "Three.")];
  const { found, log } = await locate({ paragraphs }, [
    { pid: "b", text: P7_CANONICAL },
    { pid: "x", text: P7_TEXT },
    { pid: "y" },
  ]);
  expect(found).toEqual(new Map([["b", { id: "b2", ordinal: 1, refound: true }]]));
  // One page by id, then one page to load and one to read every paragraph's text.
  expect(log.syncs).toBe(3);
  expect(log.getTextCalls).toHaveLength(3);
});

test("a missing id without text never pages again", async () => {
  const { found, log } = await locate({ paragraphs: [para("a", "One.")] }, [
    { pid: "gone" },
    { pid: "empty", text: "" },
  ]);
  expect(found).toEqual(new Map());
  expect(log.syncs).toBe(1);
});

test("a missing id Counsel deleted is found again by the text it reads marked as deleted", async () => {
  // b2 is deleted as a tracked change: Paragraph.text keeps its text, its canonical text is "".
  const paragraphs = [para("a", "Net 45."), { pid: "b2", text: "Net 45.", canonical: "" }, para("c", "")];
  const { found, log } = await locate({ paragraphs }, [{ pid: "b", deletedText: "Net 45." }]);
  expect(found).toEqual(new Map([["b", { id: "b2", ordinal: 1, refound: true }]]));
  expect(log.getTextCalls).toContainEqual({ includeHiddenText: false, includeTextMarkedAsDeleted: true });
  // One page by id, then one page to load and one to read every paragraph's text, with and without deletions.
  expect(log.syncs).toBe(3);

  // Below WordApi 1.7 a paragraph's text can't be read without its deletions: a deleted paragraph isn't found.
  const legacyCaps = wordCaps({ getTextOptions: false });
  const legacy = await locate({ paragraphs }, [{ pid: "b", deletedText: "Net 45." }], undefined, legacyCaps);
  expect(legacy.found).toEqual(new Map());
  expect(legacy.log.syncs).toBe(1);
});

test("on Mac, where getText ends with the paragraph mark, a missing id is found by its text or deleted text", async () => {
  const paragraphs = [para("a", "Net 30."), { pid: "b2", text: "Net 45.", canonical: "" }, para("c2", "Net 60.")];
  const { found } = await locate({ paragraphs, paragraphMark: "\r" }, [
    { pid: "b", deletedText: "Net 45." },
    { pid: "c", text: "Net 60." },
  ]);
  expect(found).toEqual(
    new Map([
      ["b", { id: "b2", ordinal: 1, refound: true }],
      ["c", { id: "c2", ordinal: 2, refound: true }],
    ]),
  );
});

test("a paragraph another want names is ambiguous, even when it is the nearest", async () => {
  const paragraphs = [para("a", "Net 45."), para("b", "Net 60."), para("c", "Net 90."), para("d", "Net 90.")];
  const { found } = await locate({ paragraphs }, [
    { pid: "a", text: "Net 45." },
    { pid: "c", text: "Net 90." },
    // Re-finds a, the first want's paragraph.
    { pid: "gone1", text: "Net 45." },
    // Both re-find b.
    { pid: "gone2", text: "Net 60." },
    { pid: "gone3", text: "Net 60." },
    // Its ordinal points at c, the second want's paragraph, not at d.
    { pid: "gone4", text: "Net 90.", ordinal: 2 },
    // Its ordinal points at d.
    { pid: "gone5", text: "Net 90.", ordinal: 3 },
  ]);
  expect(found).toEqual(
    new Map<string, unknown>([
      ["a", { id: "a", ordinal: 0, refound: false }],
      ["c", { id: "c", ordinal: 2, refound: false }],
      ["gone1", "ambiguous"],
      ["gone2", "ambiguous"],
      ["gone3", "ambiguous"],
      ["gone4", "ambiguous"],
      ["gone5", { id: "d", ordinal: 3, refound: true }],
    ]),
  );
});

test("re-finding pages through the whole document and checks each paragraph's identity", async () => {
  const paragraphs = Array.from({ length: 5 }, (_, i) => para(`n${i}`, `Paragraph ${i}.`));
  const healthy = await locate({ paragraphs }, [{ pid: "gone", text: "Paragraph 3.", ordinal: 3 }], 2);
  expect(healthy.found).toEqual(new Map([["gone", { id: "n3", ordinal: 3, refound: true }]]));
  // Three pages by id, then three pages of two syncs each.
  expect(healthy.log.syncs).toBe(9);

  await expect(
    locate({ paragraphs, relativeSkipIndexes: true }, [{ pid: "gone", text: "Paragraph 3." }], 2),
  ).rejects.toMatchObject({ officeCode: "ParagraphIndexMismatch" });
});
