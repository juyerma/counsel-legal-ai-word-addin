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

const para = (pid: string, text: string): FakeParagraph => ({ pid, text });

async function locate(
  init: FakeWordInit,
  wants: ParagraphWant[],
  opts: { pageSize?: number; others?: ParagraphWant[] } = {},
) {
  const fake = createFakeWord(init);
  const found = await fake.run(async (ctx) => {
    const located = await locateParagraphsOrText(ctx, () => ctx.sync(), wordCaps(), wants, "uniqueLocalId", opts);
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

test("a paragraph another want names by its id is never re-found; one two wants re-find is ambiguous", async () => {
  const paragraphs = [para("a", "Net 45."), para("b", "Net 60."), para("c", "Net 90."), para("d", "Net 90.")];
  const { found } = await locate({ paragraphs }, [
    { pid: "a", text: "Net 45." },
    { pid: "c", text: "Net 90." },
    // Only a reads it, and a is the first want's.
    { pid: "gone1", text: "Net 45." },
    // Both re-find b.
    { pid: "gone2", text: "Net 60." },
    { pid: "gone3", text: "Net 60." },
    // c is nearer, but it is the second want's.
    { pid: "gone4", text: "Net 90.", ordinal: 2 },
  ]);
  expect(found).toEqual(
    new Map<string, unknown>([
      ["a", { id: "a", ordinal: 0, refound: false }],
      ["c", { id: "c", ordinal: 2, refound: false }],
      ["gone2", "ambiguous"],
      ["gone3", "ambiguous"],
      ["gone4", { id: "d", ordinal: 3, refound: true }],
    ]),
  );
});

test("wants located elsewhere count: what they name is never re-found, what they re-find is ambiguous", async () => {
  const paragraphs = [para("q", "Net 45."), para("y", "Net 60."), para("z", "Net 90.")];
  const { found, log } = await locate(
    { paragraphs },
    [
      { pid: "gone1", text: "Net 45." },
      { pid: "gone2", text: "Net 60." },
      { pid: "gone4", text: "Net 90." },
    ],
    {
      others: [
        { pid: "q", text: "Net 30." },
        { pid: "gone3", text: "Net 60." },
        // The same pid as a want: the want counts.
        { pid: "gone4", text: "Net 90." },
      ],
    },
  );
  expect(found).toEqual(
    new Map<string, unknown>([
      ["gone2", "ambiguous"],
      ["gone4", { id: "z", ordinal: 2, refound: true }],
    ]),
  );
  // Never paged for by id: one page for the wants' ids, then one to load and one to read the text.
  expect(log.syncs).toBe(3);
});

test("re-finding pages through the whole document and checks each paragraph's identity", async () => {
  const paragraphs = Array.from({ length: 5 }, (_, i) => para(`n${i}`, `Paragraph ${i}.`));
  const healthy = await locate({ paragraphs }, [{ pid: "gone", text: "Paragraph 3.", ordinal: 3 }], { pageSize: 2 });
  expect(healthy.found).toEqual(new Map([["gone", { id: "n3", ordinal: 3, refound: true }]]));
  // Three pages by id, then three pages of two syncs each.
  expect(healthy.log.syncs).toBe(9);

  await expect(
    locate({ paragraphs, relativeSkipIndexes: true }, [{ pid: "gone", text: "Paragraph 3." }], { pageSize: 2 }),
  ).rejects.toMatchObject({ officeCode: "ParagraphIndexMismatch" });
});
