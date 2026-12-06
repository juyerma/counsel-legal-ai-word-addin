import {
  hashText,
  OutlineResult,
  ReadParagraphsResult,
  SearchResult,
  SelectionResult,
  WordSnapshot,
  type ParagraphRead,
} from "@counsel/shared";
import { afterEach, expect, test, vi } from "vitest";
import { createFakeWordDocument, type FakeDocument } from "../src/fake/fakeWordDocument";
import { mutualNda, northwindMsa } from "../src/fake/fixtures";

const THIRTY_DAYS = "thirty (30) days";

function read(result: ReadParagraphsResult, i: number): ParagraphRead {
  const p = result.paragraphs[i];
  if (!p || "missing" in p) throw new Error(`paragraph ${i} is missing`);
  return p;
}

afterEach(() => {
  vi.useRealTimers();
});

test("outline of mutualNda has 9 items", async () => {
  const doc = createFakeWordDocument(mutualNda);
  const outline = await doc.getOutline({ maxItems: 200 });
  expect(OutlineResult.parse(outline)).toEqual(outline);
  expect(outline.items.map((i) => [i.label, i.level])).toEqual(
    ["1.", "2.", "3.", "4.", "5.", "6.", "7.", "8.", "9."].map((label) => [label, 0]),
  );
  expect(outline.items[0]?.firstLine).toBe("Definitions");
  expect(outline.items[8]?.firstLine).toBe("Governing Law");
  expect(outline.paragraphCount).toBe(mutualNda.paragraphs.length);
  expect(outline.truncated).toBe(false);
});

test("missing pid after deleteParagraph", async () => {
  const doc = createFakeWordDocument(mutualNda);
  const before = await doc.readParagraphs({ fromOrdinal: 3, count: 2 });
  const deleted = read(before, 0);
  const next = read(before, 1);

  doc.deleteParagraph(deleted.pid);

  expect(await doc.readParagraphs({ pids: [deleted.pid, next.pid] })).toEqual({
    paragraphs: [{ pid: deleted.pid, missing: true }, { ...next, ordinal: 3 }],
  });
  expect(await doc.selectCitation(deleted.pid, deleted.text)).toBe("missing");
  expect((await doc.getOutline({ maxItems: 200 })).paragraphCount).toBe(mutualNda.paragraphs.length - 1);
});

test("readParagraphs reflects replaceText (textHash changes)", async () => {
  const doc = createFakeWordDocument(mutualNda);
  const pid = read(await doc.readParagraphs({ fromOrdinal: 4, count: 1 }), 0).pid;
  const edited = "The parties agree to the revised terms.";

  doc.replaceText(pid, edited);

  const after = read(await doc.readParagraphs({ pids: [pid] }), 0);
  expect(after.text).toBe(edited);
  expect(after.textHash).toBe(hashText(edited));
  // Each document gets its own copy of the paragraphs: the shared fixture is untouched.
  const fresh = read(await createFakeWordDocument(mutualNda).readParagraphs({ pids: [pid] }), 0);
  expect(fresh.text).not.toBe(edited);
  expect(fresh.textHash).not.toBe(after.textHash);
});

test(`search finds "${THIRTY_DAYS}" with its ordinal`, async () => {
  const doc = createFakeWordDocument(mutualNda);
  const ordinal = mutualNda.paragraphs.findIndex((p) => p.text.includes(THIRTY_DAYS));
  expect(ordinal).toBeGreaterThan(0);

  const result = await doc.searchDocument({ query: "THIRTY (30) DAYS", max: 20 });

  expect(SearchResult.parse(result)).toEqual(result);
  expect(result.truncated).toBe(false);
  expect(result.hits).toHaveLength(1);
  expect(result.hits[0]).toMatchObject({ pid: mutualNda.paragraphs[ordinal]?.pid, ordinal });
  expect(result.hits[0]?.snippet).toContain(THIRTY_DAYS);
  expect(await doc.searchDocument({ query: "THIRTY (30) DAYS", matchCase: true, max: 20 })).toEqual({
    hits: [],
    truncated: false,
  });
});

test("search uses the Office snippet, max and truncated rules", async () => {
  const before = "a".repeat(100);
  const after = "b".repeat(150);
  const doc = createFakeWordDocument({
    paragraphs: [
      { pid: "x1", text: `${before}Party${after}` },
      { pid: "x2", text: "Party one and Party two" },
      { pid: "x3", text: "no hits here" },
    ],
  });

  expect(await doc.searchDocument({ query: "party", max: 3 })).toEqual({
    hits: [
      { pid: "x1", ordinal: 0, snippet: `${"a".repeat(80)}Party${"b".repeat(80)}` },
      { pid: "x2", ordinal: 1, snippet: "Party one and Party two" },
      { pid: "x2", ordinal: 1, snippet: "Party one and Party two" },
    ],
    truncated: false,
  });
  const capped = await doc.searchDocument({ query: "party", max: 2 });
  expect(capped.hits.map((h) => h.pid)).toEqual(["x1", "x2"]);
  expect(capped.truncated).toBe(true);
});

test("selectCitation records lastSelected; returns textChanged after replaceText removes the quote", async () => {
  const doc = createFakeWordDocument(mutualNda);
  const pid = mutualNda.paragraphs.find((p) => p.text.includes(THIRTY_DAYS))?.pid ?? "";
  expect(doc.lastSelected).toBeNull();

  expect(await doc.selectCitation(pid, THIRTY_DAYS)).toBe("selected");
  expect(doc.lastSelected).toEqual({ pid, quote: THIRTY_DAYS });

  doc.replaceText(pid, "The Receiving Party shall return all materials promptly.");
  expect(await doc.selectCitation(pid, THIRTY_DAYS)).toBe("textChanged");
  expect(doc.lastSelected).toEqual({ pid, quote: null });

  expect(await doc.selectCitation("no-such-pid", THIRTY_DAYS)).toBe("missing");
  expect(doc.lastSelected).toEqual({ pid, quote: null });
});

test("readParagraphs derives kind, list and table like the Office implementation", async () => {
  const doc: FakeDocument = {
    paragraphs: [
      { pid: "h", text: "Title", styleBuiltIn: "Heading1", listLevel: 0, listString: "1." },
      { pid: "l", text: "Item", listLevel: 2, tableNesting: 1 },
      { pid: "t", text: "Cell", tableNesting: 2 },
      { pid: "b", text: "Body", styleBuiltIn: "Normal", tableNesting: 0 },
    ],
  };
  const result = await createFakeWordDocument(doc).readParagraphs({ fromOrdinal: 0, count: 10 });
  expect(ReadParagraphsResult.parse(result)).toEqual(result);
  expect(result.paragraphs).toEqual([
    { pid: "h", ordinal: 0, text: "Title", textHash: hashText("Title"), kind: "heading", list: { level: 0, marker: "1." } },
    { pid: "l", ordinal: 1, text: "Item", textHash: hashText("Item"), kind: "listItem", list: { level: 2, marker: "" }, table: { nesting: 1 } },
    { pid: "t", ordinal: 2, text: "Cell", textHash: hashText("Cell"), kind: "tableCell", table: { nesting: 2 } },
    { pid: "b", ordinal: 3, text: "Body", textHash: hashText("Body"), kind: "body" },
  ]);
});

test("getSelection returns the setSelection paragraphs in document order, text cut at 20000", async () => {
  const long = "x".repeat(15_000);
  const doc = createFakeWordDocument({
    paragraphs: [
      { pid: "a", text: long },
      { pid: "b", text: "middle" },
      { pid: "c", text: long },
    ],
  });
  doc.setSelection(["b", "a"]);
  expect(await doc.getSelection()).toEqual({ pids: ["a", "b"], text: `${long}\nmiddle`, truncated: false });

  doc.setSelection(["a", "b", "c"]);
  const result = await doc.getSelection();
  expect(SelectionResult.parse(result)).toEqual(result);
  expect(result.pids).toEqual(["a", "b", "c"]);
  expect(result.text).toBe(`${long}\nmiddle\n${long}`.slice(0, 20_000));
  expect(result.truncated).toBe(true);

  doc.deleteParagraph("b");
  expect((await doc.getSelection()).pids).toEqual(["a", "c"]);
});

test("without a selection, getSelection reports Word's collapsed caret, in the last paragraph selected", async () => {
  const doc = createFakeWordDocument({
    paragraphs: [
      { pid: "a", text: "first" },
      { pid: "b", text: "middle" },
      { pid: "c", text: "last" },
    ],
  });
  expect(await doc.getSelection()).toEqual({ pids: ["a"], text: "", truncated: false });

  doc.setSelection(["c", "b"]);
  expect(await doc.getSelection()).toEqual({ pids: ["b", "c"], text: "middle\nlast", truncated: false });

  doc.setSelection([]);
  expect(await doc.getSelection()).toEqual({ pids: ["c"], text: "", truncated: false });
});

test("edits and selection reject unknown pids", () => {
  const doc = createFakeWordDocument({ paragraphs: [{ pid: "a", text: "only" }] });
  expect(() => doc.replaceText("z", "new")).toThrow(/z/);
  expect(() => doc.deleteParagraph("z")).toThrow(/z/);
  expect(() => doc.setSelection(["a", "z"])).toThrow(/z/);
});

test("the mutual NDA fixture has an NBSP-and-tab paragraph and a Receiving Party clause", async () => {
  const doc = createFakeWordDocument(mutualNda);
  const ids = mutualNda.paragraphs.map((p) => p.pid);
  expect(new Set(ids).size).toBe(ids.length);
  expect(ids.every((pid) => /^nda-\d{2}$/.test(pid))).toBe(true);
  expect(mutualNda.paragraphs.length).toBeGreaterThanOrEqual(28);
  expect(mutualNda.paragraphs.length).toBeLessThanOrEqual(34);
  expect(mutualNda.paragraphs.some((p) => p.text.includes("\u00a0") && p.text.includes("\t"))).toBe(true);
  expect((await doc.searchDocument({ query: "Receiving Party", matchCase: true, max: 50 })).hits.length).toBeGreaterThan(0);
});

test("the fake captures the Northwind fixture with list strings and flags", async () => {
  const snap = await createFakeWordDocument(northwindMsa).captureSnapshot();
  expect(WordSnapshot.parse(snap)).toEqual(snap);
  expect(snap.paragraphs).toHaveLength(northwindMsa.paragraphs.length);
  expect(snap.paragraphs.find((p) => p.pid === "nw-payment")).toMatchObject({
    listString: "5.2",
    listLevel: 1,
    text: "Customer shall pay each invoice within thirty (30) days of receipt.",
    inTable: false,
    flags: { trackedChanges: false, lockedControl: false },
  });
  expect(snap.paragraphs[0]).toMatchObject({ pid: "nw-01", ordinal: 0, text: "Master Supply Agreement", style: "Title" });
  expect(snap.paragraphs.filter((p) => p.inTable).map((p) => p.pid)).toEqual(["nw-32"]);
  expect(snap.selectedPids).toEqual([]);
});

test("the fake snapshot takes flags from the fixture and treats a blank selection as a caret", async () => {
  const doc = createFakeWordDocument({
    paragraphs: [
      { pid: "h", text: "Heading", styleBuiltIn: "Heading2" },
      { pid: "t", text: "tracked", trackedChanges: true },
      { pid: "l", text: "locked", lockedControl: true },
      { pid: "e", text: " " },
    ],
  });
  const first = await doc.captureSnapshot();
  expect(first.paragraphs.map((p) => [p.pid, p.flags])).toEqual([
    ["h", { trackedChanges: false, lockedControl: false }],
    ["t", { trackedChanges: true, lockedControl: false }],
    ["l", { trackedChanges: false, lockedControl: true }],
    ["e", { trackedChanges: false, lockedControl: false }],
  ]);
  expect(first.paragraphs[0]).toEqual({
    pid: "h",
    ordinal: 0,
    text: "Heading",
    style: "Heading2",
    headingLevel: 2,
    inTable: false,
    flags: { trackedChanges: false, lockedControl: false },
  });

  doc.setSelection(["l", "t"]);
  expect((await doc.captureSnapshot()).selectedPids).toEqual(["t", "l"]);
  doc.setSelection(["e"]);
  expect((await doc.captureSnapshot()).selectedPids).toEqual([]);
});

test("latencyMs delays each call", async () => {
  vi.useFakeTimers();
  const doc = createFakeWordDocument({ paragraphs: [{ pid: "a", text: "only" }] }, { latencyMs: 50 });
  let done = false;
  const pending = doc.getSelection().then(() => {
    done = true;
  });
  await vi.advanceTimersByTimeAsync(49);
  expect(done).toBe(false);
  await vi.advanceTimersByTimeAsync(1);
  await pending;
  expect(done).toBe(true);
});
