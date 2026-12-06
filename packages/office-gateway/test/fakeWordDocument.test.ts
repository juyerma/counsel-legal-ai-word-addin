import { WordSnapshot } from "@counsel/shared";
import { afterEach, expect, test, vi } from "vitest";
import { createFakeWordDocument } from "../src/fake/fakeWordDocument";
import { mutualNda, northwindMsa } from "../src/fake/fixtures";

const THIRTY_DAYS = "thirty (30) days";

afterEach(() => {
  vi.useRealTimers();
});

test("deleteParagraph removes the paragraph and later ordinals shift down", async () => {
  const doc = createFakeWordDocument(mutualNda);
  const before = (await doc.captureSnapshot()).paragraphs;
  const deleted = before[3];
  const next = before[4];
  if (!deleted || !next) throw new Error("fixture");

  doc.deleteParagraph(deleted.pid);

  const after = (await doc.captureSnapshot()).paragraphs;
  expect(after).toHaveLength(before.length - 1);
  expect(after.map((p) => p.pid)).not.toContain(deleted.pid);
  expect(after[3]).toEqual({ ...next, ordinal: 3 });
  expect(await doc.selectCitation(deleted.pid, deleted.text)).toBe("missing");
});

test("replaceText changes the snapshot text and never the shared fixture", async () => {
  const doc = createFakeWordDocument(mutualNda);
  const pid = mutualNda.paragraphs[4]?.pid ?? "";
  const edited = "The parties agree to the revised terms.";

  doc.replaceText(pid, edited);

  expect((await doc.captureSnapshot()).paragraphs[4]).toMatchObject({ pid, text: edited });
  // Each document gets its own copy of the paragraphs: the shared fixture is untouched.
  expect((await createFakeWordDocument(mutualNda).captureSnapshot()).paragraphs[4]?.text).not.toBe(edited);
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

test("edits and selection reject unknown pids", () => {
  const doc = createFakeWordDocument({ paragraphs: [{ pid: "a", text: "only" }] });
  expect(() => doc.replaceText("z", "new")).toThrow(/z/);
  expect(() => doc.deleteParagraph("z")).toThrow(/z/);
  expect(() => doc.setSelection(["a", "z"])).toThrow(/z/);
});

test("the mutual NDA fixture has an NBSP-and-tab paragraph and a Receiving Party clause", () => {
  const ids = mutualNda.paragraphs.map((p) => p.pid);
  expect(new Set(ids).size).toBe(ids.length);
  expect(ids.every((pid) => /^nda-\d{2}$/.test(pid))).toBe(true);
  expect(mutualNda.paragraphs.length).toBeGreaterThanOrEqual(28);
  expect(mutualNda.paragraphs.length).toBeLessThanOrEqual(34);
  expect(mutualNda.paragraphs.some((p) => p.text.includes("\u00a0") && p.text.includes("\t"))).toBe(true);
  expect(mutualNda.paragraphs.some((p) => p.text.includes("Receiving Party"))).toBe(true);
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
  const pending = doc.captureSnapshot().then(() => {
    done = true;
  });
  await vi.advanceTimersByTimeAsync(49);
  expect(done).toBe(false);
  await vi.advanceTimersByTimeAsync(1);
  await pending;
  expect(done).toBe(true);
});
