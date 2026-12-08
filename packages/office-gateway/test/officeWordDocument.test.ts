import type { WordSnapshot } from "@counsel/shared";
import { expect, test } from "vitest";
import type { Capabilities } from "../src/capabilities";
import { CounselError } from "../src/errors";
import { WriteQueue } from "../src/queue/writeQueue";
import { createOfficeWordDocument } from "../src/word/officeWordDocument";
import type { WordRunMetrics } from "../src/word/runWord";
import { createFakeWord, type FakeParagraph, type FakeWordInit } from "./helpers/fakeWord";
import { NDA, P7_CANONICAL, P7_TEXT, wordCaps } from "./helpers/wordFixtures";

function open(init: FakeWordInit, caps: Capabilities = wordCaps(), queue = new WriteQueue()) {
  const fake = createFakeWord(init);
  const metrics: WordRunMetrics[] = [];
  const doc = createOfficeWordDocument({ caps, queue, run: fake.run, onRun: (m) => metrics.push(m) });
  return { doc, log: fake.log, metrics };
}

const settle = () => new Promise<void>((r) => setTimeout(r, 0));

const textOf = (snapshot: WordSnapshot, pid: string) => snapshot.paragraphs.find((p) => p.pid === pid)?.text;

test("captures canonical text with getText options when supported and Paragraph.text otherwise", async () => {
  const modern = open({ paragraphs: NDA }, wordCaps({ getTextOptions: true }));
  expect(textOf(await modern.doc.captureSnapshot(), "p7")).toBe(P7_CANONICAL);
  expect(modern.log.getTextCalls).toHaveLength(NDA.length);
  for (const options of modern.log.getTextCalls) {
    expect(options).toEqual({ includeHiddenText: false, includeTextMarkedAsDeleted: false });
  }
  expect(modern.log.textReads).toBe(0);
  expect(modern.log.fieldLoads["Paragraph.text"]).toBeUndefined();

  const legacy = open({ paragraphs: NDA }, wordCaps({ getTextOptions: false }));
  expect(textOf(await legacy.doc.captureSnapshot(), "p7")).toBe(P7_TEXT);
  expect(legacy.log.getTextCalls).toEqual([]);
  expect(legacy.log.textReads).toBe(NDA.length);
});

test.each(["\r", "\n"] as const)("drops the one paragraph mark (%j) getText ends with, as on Mac", async (mark) => {
  // Word for Mac (16.120) reads "…Party.\r" where Paragraph.text and the web read "…Party.". Only the mark goes: a
  // line break before it stays.
  const paragraphs: FakeParagraph[] = [...NDA, { pid: "br", text: "Signed.\n" }, { pid: "empty", text: "" }];
  const mac = open({ paragraphs, paragraphMark: mark });
  const snapshot = await mac.doc.captureSnapshot();
  expect(snapshot.paragraphs.map((p) => p.text)).toEqual(paragraphs.map((p) => p.canonical ?? p.text));
});

test("a paragraph proxy from a skip page that reaches another paragraph fails selectCitation instead of selecting it", async () => {
  const paragraphs = Array.from({ length: 1000 }, (_, i): FakeParagraph => ({ pid: `g${i}`, text: `Paragraph ${i}` }));
  const mismatch = {
    kind: "office",
    officeCode: "ParagraphIndexMismatch",
    retryable: false,
    userMessageKey: "office.generic",
  };

  const broken = open({ paragraphs, relativeSkipIndexes: true });
  const error: unknown = await broken.doc.selectCitation("g450", "Paragraph 450").catch((e: unknown) => e);
  expect(error).toBeInstanceOf(CounselError);
  expect(error).toMatchObject(mismatch);
  const { message, debug } = error as CounselError;
  expect(JSON.stringify({ message, debug })).not.toMatch(/Paragraph \d/);
  expect(broken.log.selected).toBeNull();

  const healthy = open({ paragraphs });
  await expect(healthy.doc.selectCitation("g450", "Paragraph 450")).resolves.toBe("selected");
  expect(healthy.log.selected).toEqual({ pid: "g450", text: "Paragraph 450" });
  expect(healthy.metrics.map((m) => [m.label, m.syncs])).toEqual([["select_citation", 5]]);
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

test("selectCitation finds a paragraph whose id changed by the text it wants, as Apply does", async () => {
  const renumbered = NDA.map((p) => ({ ...p, pid: `${p.pid}~r1` }));
  const { doc, log } = open({ paragraphs: [...renumbered, { pid: "copy", text: "Signed by the parties on the date below." }] });

  await expect(doc.selectCitation("p7", "thirty (30) days", { text: P7_CANONICAL, ordinal: 6 })).resolves.toBe(
    "selected",
  );
  expect(log.selected).toEqual({ pid: "p7~r1", text: "thirty (30) days" });
  await expect(doc.selectCitation("p7", "sixty (60) days", { text: P7_CANONICAL })).resolves.toBe("textChanged");
  expect(log.selected).toEqual({ pid: "p7~r1", text: P7_CANONICAL });

  // Two paragraphs read it and no ordinal tells them apart; another text is nowhere. Neither searches the body.
  log.selected = null;
  const searches = log.searches.length;
  await expect(doc.selectCitation("p11", "Signed", { text: "Signed by the parties on the date below." })).resolves.toBe(
    "missing",
  );
  await expect(doc.selectCitation("p7", "thirty (30) days", { text: "Gone." })).resolves.toBe("missing");
  expect(log.selected).toBeNull();
  expect(log.searches).toHaveLength(searches);
});

test("selectCitation shows a paragraph Counsel deleted, found by its deleted text", async () => {
  const { doc, log } = open({ paragraphs: [...NDA, { pid: "d~r1", text: "Old clause.", canonical: "" }] });
  await expect(doc.selectCitation("d", "", { deletedText: "Old clause.", ordinal: 12 })).resolves.toBe("selected");
  expect(log.selected).toEqual({ pid: "d~r1", text: "" });
});

test("a citation whose paragraph is gone is selected where its quote is the body's only match", async () => {
  const { doc, log } = open({ paragraphs: NDA });

  await expect(doc.selectCitation("gone", "thirty (30) days")).resolves.toBe("selected");
  expect(log.searches.at(-1)).toEqual({ scope: "body", text: "thirty (30) days", options: { matchCase: true } });
  expect(log.selected).toEqual({ pid: "p7", text: "thirty (30) days" });
  expect(log.highlighted).toEqual({ pid: "p7", text: "thirty (30) days" });

  // Several matches, or a quote longer than Word searches: nothing is selected.
  log.selected = null;
  await expect(doc.selectCitation("gone", "Acme Corp")).resolves.toBe("missing");
  const searches = log.searches.length;
  await expect(doc.selectCitation("gone", "x".repeat(256))).resolves.toBe("missing");
  expect(log.searches).toHaveLength(searches);
  expect(log.selected).toBeNull();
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

  const snapshot = doc.captureSnapshot();
  await settle();
  expect(log.runs).toBe(0);

  release();
  await write;
  expect((await snapshot).paragraphs).toHaveLength(12);
  expect(log.runs).toBe(1);
});
