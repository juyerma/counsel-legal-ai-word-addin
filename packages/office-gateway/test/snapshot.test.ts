import { WordSnapshot } from "@counsel/shared";
import { expect, test } from "vitest";
import { WriteQueue } from "../src/queue/writeQueue";
import { createOfficeWordDocument } from "../src/word/officeWordDocument";
import { createFakeWord, type FakeParagraph, type FakeWord } from "./helpers/fakeWord";
import { NDA, P7_CANONICAL, wordCaps } from "./helpers/wordFixtures";

function docFor(fake: FakeWord) {
  return createOfficeWordDocument({ caps: wordCaps(), queue: new WriteQueue(), run: fake.run });
}

/** p7 holds a tracked deletion, p9 sits in a locked content control and p11 in an editable one. */
const NDA_WITH_FLAGS: FakeParagraph[] = NDA.map((p) => {
  if (p.pid === "p7") return { ...p, trackedChanges: [{ type: "Deleted", text: "sixty (60) " }] };
  if (p.pid === "p9") return { ...p, lockedControl: true };
  if (p.pid === "p11") return { ...p, lockedControl: false };
  return p;
});

test("captures every paragraph in pages of 400 without syncing per paragraph", async () => {
  const paragraphs = Array.from({ length: 900 }, (_, i) => ({ pid: `p${i}`, text: `Clause ${i}.` }));
  const fake = createFakeWord({ paragraphs });
  const snap = await docFor(fake).captureSnapshot();
  expect(WordSnapshot.parse(snap)).toEqual(snap);
  expect(snap.paragraphs).toHaveLength(900);
  expect(snap.paragraphs[899]).toEqual({
    pid: "p899",
    ordinal: 899,
    text: "Clause 899.",
    inTable: false,
    flags: { trackedChanges: false, lockedControl: false },
  });
  expect(fake.log.bodyPageLoads.map((l) => l.skip ?? 0)).toEqual([0, 400, 800]);
  expect(fake.log.syncs).toBeLessThanOrEqual(3 * 2 + 3);
});

test("uses canonical text and reports heading, list, table and flags", async () => {
  const snap = await docFor(createFakeWord({ paragraphs: NDA_WITH_FLAGS })).captureSnapshot();
  expect(WordSnapshot.parse(snap)).toEqual(snap);
  const byPid = new Map(snap.paragraphs.map((p) => [p.pid, p]));
  expect(byPid.get("p1")).toMatchObject({ headingLevel: 1, style: "Heading 1" });
  expect(byPid.get("p8")).toMatchObject({ headingLevel: 2, style: "Heading 2" });
  expect(byPid.get("p4")).toMatchObject({ listString: "1.1", listLevel: 1 });
  expect(byPid.get("p7")).toMatchObject({ text: P7_CANONICAL, flags: { trackedChanges: true, lockedControl: false } });
  expect(byPid.get("p9")).toMatchObject({ inTable: true, flags: { trackedChanges: false, lockedControl: true } });
  expect(byPid.get("p11")).toMatchObject({ flags: { trackedChanges: false, lockedControl: false } });
  expect(snap.paragraphs.filter((p) => p.flags.trackedChanges || p.flags.lockedControl).map((p) => p.pid)).toEqual([
    "p7",
    "p9",
  ]);
});

const flagged = (snap: WordSnapshot, flag: "trackedChanges" | "lockedControl") =>
  snap.paragraphs.filter((p) => p.flags[flag]).map((p) => p.pid);

test("flags every paragraph a tracked change spans, in at most 2 syncs after the pages", async () => {
  const fake = createFakeWord({
    paragraphs: [
      { pid: "a", text: "Before." },
      { pid: "b", text: "Inserted clause.", trackedChanges: [{ type: "Added", text: "Inserted clause.\rAnd more.", spans: 2 }] },
      { pid: "c", text: "And more." },
      { pid: "d", text: "Edited.", trackedChanges: [{ type: "Deleted", text: "old " }] },
      { pid: "e", text: "After." },
    ],
  });
  const snap = await docFor(fake).captureSnapshot();
  expect(flagged(snap, "trackedChanges")).toEqual(["b", "c", "d"]);
  // One page: its load and its details, then the flags phase.
  expect(fake.log.syncs).toBeLessThanOrEqual(2 + 2);
});

test("flags paragraphs in locked content controls of every type, not only rich text", async () => {
  const fake = createFakeWord({
    paragraphs: [
      { pid: "rich", text: "Rich.", lockedControl: true },
      { pid: "plain", text: "Plain.", lockedControl: true, controlType: "PlainText" },
      { pid: "box", text: "Box.", lockedControl: true, controlType: "CheckBox" },
      { pid: "list", text: "List.", lockedControl: false, controlType: "DropDownList" },
      { pid: "none", text: "None." },
    ],
  });
  const snap = await docFor(fake).captureSnapshot();
  expect(flagged(snap, "lockedControl")).toEqual(["rich", "plain", "box"]);
  expect(fake.log.syncs).toBeLessThanOrEqual(2 + 2);
});

test("selectedPids are empty for a caret and list the selected paragraphs otherwise", async () => {
  const caret = createFakeWord({ paragraphs: NDA, selection: { pids: ["p2"], text: "" } });
  expect((await docFor(caret).captureSnapshot()).selectedPids).toEqual([]);
  const blank = createFakeWord({ paragraphs: NDA, selection: { pids: ["p2"], text: " \r" } });
  expect((await docFor(blank).captureSnapshot()).selectedPids).toEqual([]);
  const range = createFakeWord({ paragraphs: NDA, selection: { pids: ["p2", "p3"], text: "This…" } });
  expect((await docFor(range).captureSnapshot()).selectedPids).toEqual(["p2", "p3"]);
});

test("a paragraph proxy from a skip page that reaches another paragraph fails the snapshot", async () => {
  const paragraphs = Array.from({ length: 500 }, (_, i) => ({ pid: `p${i}`, text: `Clause ${i}.` }));
  await expect(docFor(createFakeWord({ paragraphs, relativeSkipIndexes: true })).captureSnapshot()).rejects.toMatchObject({
    kind: "office",
    officeCode: "ParagraphIndexMismatch",
  });
});

test("omits the Normal style and keeps style names and list strings within the contract's limits", async () => {
  const longStyle = "S".repeat(250);
  const longList = "1.".repeat(40);
  const snap = await docFor(
    createFakeWord({
      paragraphs: [
        { pid: "n", text: "Body" },
        { pid: "c", text: "Custom", styleBuiltIn: "Other", style: longStyle, list: { level: 8, listString: longList } },
      ],
    }),
  ).captureSnapshot();
  expect(WordSnapshot.parse(snap)).toEqual(snap);
  expect(snap.paragraphs[0]).not.toHaveProperty("style");
  expect(snap.paragraphs[1]).toMatchObject({ style: longStyle.slice(0, 200), listString: longList.slice(0, 50), listLevel: 8 });
});
