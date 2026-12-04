import { hashText, OutlineResult, ReadParagraphsResult, SearchResult, SelectionResult } from "@counsel/shared";
import { expect, test } from "vitest";
import type { Capabilities } from "../src/capabilities";
import { CounselError } from "../src/errors";
import { WriteQueue } from "../src/queue/writeQueue";
import { createOfficeWordDocument } from "../src/word/officeWordDocument";
import type { WordRunMetrics } from "../src/word/runWord";
import { createFakeWord, type FakeParagraph, type FakeWordInit } from "./helpers/fakeWord";

/** `Paragraph.text` includes the tracked deletion "sixty (60) "; the canonical text doesn't. */
const P7_TEXT = "The Receiving Party shall return all materials within thirty (30) sixty (60) days.";
const P7_CANONICAL = "The Receiving Party shall return all materials within thirty (30) days.";
const P4_TEXT = "\u201cConfidential Information\u201d means all non-public information disclosed by a party.";

/** 12 paragraphs: 2 headings, 6 list items, 1 table-cell paragraph and 3 body paragraphs. */
const NDA: FakeParagraph[] = [
  { pid: "p1", text: "Mutual Non-Disclosure Agreement", styleBuiltIn: "Heading1", style: "Heading 1" },
  { pid: "p2", text: "This Agreement is made between Acme Corp and Beta LLC." },
  { pid: "p3", text: "Definitions", list: { level: 0, listString: "1." } },
  { pid: "p4", text: P4_TEXT, list: { level: 1, listString: "1.1" } },
  { pid: "p5", text: "\u201cReceiving Party\u201d means the party that receives information.", list: { level: 2, listString: "(a)" } },
  { pid: "p6", text: "Obligations", list: { level: 0, listString: "2." } },
  { pid: "p7", text: P7_TEXT, canonical: P7_CANONICAL, list: { level: 1, listString: "2.1" } },
  { pid: "p8", text: "Schedule A", styleBuiltIn: "Heading2", style: "Heading 2" },
  { pid: "p9", text: "Approved purpose", tableNestingLevel: 1 },
  { pid: "p10", text: "Evaluating a potential business relationship.", list: { level: 4, listString: "(i)" } },
  { pid: "p11", text: "Signed by the parties on the date below." },
  { pid: "p12", text: "Acme Corp ^ Beta LLC" },
];

function wordCaps(word: Partial<NonNullable<Capabilities["word"]>> = {}): Capabilities {
  return {
    host: "word",
    platform: "PC",
    build: "16.0.19000.10000",
    minimumMet: true,
    word: { getTextOptions: true, highlight: true, annotations: true, positions: false, ...word },
  };
}

function open(init: FakeWordInit, caps: Capabilities = wordCaps(), queue = new WriteQueue()) {
  const fake = createFakeWord(init);
  const metrics: WordRunMetrics[] = [];
  const doc = createOfficeWordDocument({ caps, queue, run: fake.run, onRun: (m) => metrics.push(m) });
  return { doc, log: fake.log, metrics };
}

const settle = () => new Promise<void>((r) => setTimeout(r, 0));

test("readParagraphs by range returns canonical text, kind and textHash = hashText(text)", async () => {
  const { doc } = open({ paragraphs: NDA });
  const result = await doc.readParagraphs({ fromOrdinal: 5, count: 5 });
  expect(ReadParagraphsResult.parse(result)).toEqual(result);
  expect(result.paragraphs).toEqual([
    { pid: "p6", ordinal: 5, text: "Obligations", textHash: hashText("Obligations"), kind: "listItem", list: { level: 0, marker: "2." } },
    { pid: "p7", ordinal: 6, text: P7_CANONICAL, textHash: hashText(P7_CANONICAL), kind: "listItem", list: { level: 1, marker: "2.1" } },
    { pid: "p8", ordinal: 7, text: "Schedule A", textHash: hashText("Schedule A"), kind: "heading" },
    { pid: "p9", ordinal: 8, text: "Approved purpose", textHash: hashText("Approved purpose"), kind: "tableCell", table: { nesting: 1 } },
    {
      pid: "p10",
      ordinal: 9,
      text: "Evaluating a potential business relationship.",
      textHash: hashText("Evaluating a potential business relationship."),
      kind: "listItem",
      list: { level: 4, marker: "(i)" },
    },
  ]);
});

test("a range read stops at the end of the document", async () => {
  const { doc } = open({ paragraphs: NDA });
  expect((await doc.readParagraphs({ fromOrdinal: 10, count: 80 })).paragraphs.map((p) => p.pid)).toEqual(["p11", "p12"]);
  expect(await doc.readParagraphs({ fromOrdinal: 50, count: 10 })).toEqual({ paragraphs: [] });
});

test("kind precedence is heading > listItem > tableCell > body", async () => {
  const { doc } = open({
    paragraphs: [
      { pid: "h", text: "H", styleBuiltIn: "Other", style: "Heading Custom", list: { level: 0, listString: "1." }, tableNestingLevel: 1 },
      { pid: "l", text: "L", list: { level: 1, listString: "a)" }, tableNestingLevel: 2 },
      { pid: "t", text: "T", tableNestingLevel: 1 },
      { pid: "b", text: "B" },
    ],
  });
  const { paragraphs } = await doc.readParagraphs({ fromOrdinal: 0, count: 4 });
  expect(paragraphs).toEqual([
    { pid: "h", ordinal: 0, text: "H", textHash: hashText("H"), kind: "heading", list: { level: 0, marker: "1." }, table: { nesting: 1 } },
    { pid: "l", ordinal: 1, text: "L", textHash: hashText("L"), kind: "listItem", list: { level: 1, marker: "a)" }, table: { nesting: 2 } },
    { pid: "t", ordinal: 2, text: "T", textHash: hashText("T"), kind: "tableCell", table: { nesting: 1 } },
    { pid: "b", ordinal: 3, text: "B", textHash: hashText("B"), kind: "body" },
  ]);
});

test("missing pid", async () => {
  const { doc } = open({ paragraphs: NDA });
  expect(await doc.readParagraphs({ pids: ["p3", "gone"] })).toEqual({
    paragraphs: [
      { pid: "p3", ordinal: 2, text: "Definitions", textHash: hashText("Definitions"), kind: "listItem", list: { level: 0, marker: "1." } },
      { pid: "gone", missing: true },
    ],
  });
  const reordered = await doc.readParagraphs({ pids: ["p12", "gone", "p1"] });
  expect(reordered.paragraphs.map((p) => [p.pid, "ordinal" in p ? p.ordinal : "missing"])).toEqual([
    ["p12", 11],
    ["gone", "missing"],
    ["p1", 0],
  ]);
});

test("uses getText options when supported and Paragraph.text otherwise", async () => {
  const modern = open({ paragraphs: NDA }, wordCaps({ getTextOptions: true }));
  expect((await modern.doc.readParagraphs({ pids: ["p7"] })).paragraphs[0]).toMatchObject({
    text: P7_CANONICAL,
    textHash: hashText(P7_CANONICAL),
  });
  expect(modern.log.getTextCalls).toEqual([{ includeHiddenText: false, includeTextMarkedAsDeleted: false }]);
  expect(modern.log.textReads).toBe(0);
  expect(modern.log.fieldLoads["Paragraph.text"]).toBeUndefined();

  const legacy = open({ paragraphs: NDA }, wordCaps({ getTextOptions: false }));
  expect((await legacy.doc.readParagraphs({ pids: ["p7"] })).paragraphs[0]).toMatchObject({
    text: P7_TEXT,
    textHash: hashText(P7_TEXT),
  });
  expect(legacy.log.getTextCalls).toEqual([]);
  expect(legacy.log.textReads).toBe(1);
});

test("no more than 2 syncs per page", async () => {
  const paragraphs = Array.from({ length: 1000 }, (_, i): FakeParagraph => ({
    pid: `g${i}`,
    text: `Paragraph ${i}`,
    ...(i % 7 === 0 ? { list: { level: i % 3, listString: `${i}.` } } : {}),
    ...(i % 50 === 0 ? { styleBuiltIn: "Heading1", style: "Heading 1" } : {}),
  }));
  const { doc, log, metrics } = open({ paragraphs });
  const pages = 3;

  const outline = await doc.getOutline({ maxItems: 500 });
  expect(outline.paragraphCount).toBe(1000);
  expect(outline.items.length).toBeGreaterThan(100);
  const read = await doc.readParagraphs({ pids: ["g999", "g0"] });
  expect(read.paragraphs.map((p) => p.pid)).toEqual(["g999", "g0"]);
  await doc.readParagraphs({ fromOrdinal: 900, count: 80 });

  expect(metrics.map((m) => m.label)).toEqual(["get_outline", "read_paragraphs", "read_paragraphs"]);
  expect(metrics[0]?.syncs).toBeLessThanOrEqual(2 * pages);
  expect(metrics[1]?.syncs).toBeLessThanOrEqual(2 * pages);
  expect(metrics[2]?.syncs).toBeLessThanOrEqual(2);
  expect(log.bodyPageLoads.map((l) => [l.top, l.skip])).toEqual([
    [400, 0],
    [400, 400],
    [400, 800],
    [400, 0],
    [400, 400],
    [400, 800],
    [80, 900],
  ]);
});

test("a paragraph proxy from a skip page that reaches another paragraph fails the read instead of returning its text", async () => {
  const paragraphs = Array.from({ length: 1000 }, (_, i): FakeParagraph => ({
    pid: `g${i}`,
    text: `Paragraph ${i}`,
    ...(i % 7 === 0 ? { list: { level: i % 2, listString: `${i}.` } } : {}),
  }));
  const mismatch = {
    kind: "office",
    officeCode: "ParagraphIndexMismatch",
    retryable: false,
    userMessageKey: "office.generic",
  };

  const broken = open({ paragraphs, relativeSkipIndexes: true });
  const rangeError: unknown = await broken.doc.readParagraphs({ fromOrdinal: 450, count: 5 }).catch((e: unknown) => e);
  expect(rangeError).toBeInstanceOf(CounselError);
  expect(rangeError).toMatchObject(mismatch);
  const { message, debug } = rangeError as CounselError;
  expect(JSON.stringify({ message, debug })).not.toMatch(/Paragraph \d/);
  await expect(broken.doc.readParagraphs({ pids: ["g450"] })).rejects.toMatchObject(mismatch);
  await expect(broken.doc.selectCitation("g450", "Paragraph 450")).rejects.toMatchObject(mismatch);
  expect(broken.log.selected).toBeNull();
  await expect(broken.doc.getOutline({ maxItems: 500 })).rejects.toMatchObject(mismatch);

  const healthy = open({ paragraphs });
  const range = await healthy.doc.readParagraphs({ fromOrdinal: 450, count: 2 });
  expect(range.paragraphs).toMatchObject([
    { pid: "g450", ordinal: 450, text: "Paragraph 450" },
    { pid: "g451", ordinal: 451, text: "Paragraph 451" },
  ]);
  expect(await healthy.doc.readParagraphs({ pids: ["g450"] })).toMatchObject({
    paragraphs: [{ pid: "g450", ordinal: 450, text: "Paragraph 450" }],
  });
  await expect(healthy.doc.selectCitation("g450", "Paragraph 450")).resolves.toBe("selected");
  expect(healthy.log.selected).toEqual({ pid: "g450", text: "Paragraph 450" });
  expect((await healthy.doc.getOutline({ maxItems: 500 })).paragraphCount).toBe(1000);
  expect(healthy.metrics.map((m) => [m.label, m.syncs])).toEqual([
    ["read_paragraphs", 2],
    ["read_paragraphs", 3],
    ["select_citation", 5],
    ["get_outline", 6],
  ]);
});

test("getOutline lists headings and level ≤1 list items with the paragraph count", async () => {
  const { doc } = open({ paragraphs: NDA });
  const outline = await doc.getOutline({ maxItems: 200 });
  expect(OutlineResult.parse(outline)).toEqual(outline);
  expect(outline).toEqual({
    paragraphCount: 12,
    truncated: false,
    items: [
      { pid: "p1", ordinal: 0, label: "Mutual Non-Disclosure Agreement", firstLine: "Mutual Non-Disclosure Agreement", level: 0 },
      { pid: "p3", ordinal: 2, label: "1.", firstLine: "Definitions", level: 0 },
      { pid: "p4", ordinal: 3, label: "1.1", firstLine: P4_TEXT, level: 1 },
      { pid: "p6", ordinal: 5, label: "2.", firstLine: "Obligations", level: 0 },
      { pid: "p7", ordinal: 6, label: "2.1", firstLine: P7_CANONICAL, level: 1 },
      { pid: "p8", ordinal: 7, label: "Schedule A", firstLine: "Schedule A", level: 1 },
    ],
  });
});

test("searchDocument returns hits with ordinals and ±80-character snippets, truncated past max", async () => {
  const far = `needle ${"z".repeat(150)} needle end`;
  const { doc, log } = open({
    paragraphs: [
      { pid: "s0", text: "Nothing here." },
      { pid: "s1", text: `${"x".repeat(100)}Needle${"y".repeat(100)}` },
      { pid: "s2", text: far },
      { pid: "s3", text: "Price: 5^2 needles" },
    ],
  });

  const result = await doc.searchDocument({ query: "needle", max: 3 });
  expect(SearchResult.parse(result)).toEqual(result);
  expect(result).toEqual({
    truncated: true,
    hits: [
      { pid: "s1", ordinal: 1, snippet: `${"x".repeat(80)}Needle${"y".repeat(80)}` },
      { pid: "s2", ordinal: 2, snippet: `needle ${"z".repeat(79)}` },
      { pid: "s2", ordinal: 2, snippet: `${"z".repeat(79)} needle end` },
    ],
  });
  expect(log.bodyPageLoads).toContainEqual({ select: ["uniqueLocalId"], top: 1000, skip: 0 });

  expect(await doc.searchDocument({ query: "Needle", matchCase: true, max: 20 })).toEqual({
    truncated: false,
    hits: [{ pid: "s1", ordinal: 1, snippet: `${"x".repeat(80)}Needle${"y".repeat(80)}` }],
  });
  expect(await doc.searchDocument({ query: "5^2", max: 20 })).toEqual({
    truncated: false,
    hits: [{ pid: "s3", ordinal: 3, snippet: "Price: 5^2 needles" }],
  });
  expect(log.searches.at(-1)).toEqual({ scope: "body", text: "5^^2", options: { matchCase: false } });
  expect(await doc.searchDocument({ query: "absent", max: 20 })).toEqual({ hits: [], truncated: false });
});

test("getSelection returns the selected pids and text cut at 20,000 characters", async () => {
  const text = `Definitions\r${P4_TEXT}`;
  const small = await open({ paragraphs: NDA, selection: { pids: ["p3", "p4"], text } }).doc.getSelection();
  expect(SelectionResult.parse(small)).toEqual(small);
  expect(small).toEqual({ pids: ["p3", "p4"], text, truncated: false });

  const long = "w".repeat(20_001);
  const big = await open({ paragraphs: NDA, selection: { pids: ["p11"], text: long } }).doc.getSelection();
  expect(big).toEqual({ pids: ["p11"], text: long.slice(0, 20_000), truncated: true });
});

test("selectCitation returns missing / textChanged / selected", async () => {
  const { doc, log } = open({ paragraphs: NDA });

  await expect(doc.selectCitation("gone", "anything")).resolves.toBe("missing");
  expect(log.selected).toBeNull();

  await expect(doc.selectCitation("p7", "sixty (60) days")).resolves.toBe("textChanged");
  expect(log.selected).toEqual({ pid: "p7", text: P7_CANONICAL });
  expect(log.highlighted).toBeNull();

  await expect(doc.selectCitation("p7", "thirty (30) days")).resolves.toBe("selected");
  expect(log.searches.at(-1)).toEqual({ scope: "p7", text: "thirty (30) days", options: { matchCase: true } });
  expect(log.selected).toEqual({ pid: "p7", text: "thirty (30) days" });
  expect(log.highlighted).toEqual({ pid: "p7", text: "thirty (30) days" });

  await expect(doc.selectCitation("p12", "Corp ^ Beta")).resolves.toBe("selected");
  expect(log.selected).toEqual({ pid: "p12", text: "Corp ^ Beta" });
});

test("selectCitation highlights only when WordApi 1.8 is supported", async () => {
  const { doc, log } = open({ paragraphs: NDA }, wordCaps({ highlight: false }));
  await expect(doc.selectCitation("p7", "thirty (30) days")).resolves.toBe("selected");
  expect(log.selected).toEqual({ pid: "p7", text: "thirty (30) days" });
  expect(log.highlighted).toBeNull();
});

test("document reads wait for the write queue", async () => {
  const queue = new WriteQueue();
  let release!: () => void;
  const write = queue.write({
    label: "edit",
    priority: "user",
    run: () =>
      new Promise<void>((r) => {
        release = r;
      }),
  });
  const { doc, log } = open({ paragraphs: NDA }, wordCaps(), queue);

  const outline = doc.getOutline({ maxItems: 10 });
  await settle();
  expect(log.runs).toBe(0);

  release();
  await write;
  expect((await outline).paragraphCount).toBe(12);
  expect(log.runs).toBe(1);
});
