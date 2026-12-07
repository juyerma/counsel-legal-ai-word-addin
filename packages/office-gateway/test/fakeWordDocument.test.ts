import { WordSnapshot, type TextOp } from "@counsel/shared";
import { afterEach, expect, test, vi } from "vitest";
import {
  createFakeWordDocument,
  type FakeParagraph,
  type FakeState,
  type FakeWordDocument,
} from "../src/fake/fakeWordDocument";
import { parseFakeState } from "../src/fake/fakeState";
import { mutualNda, northwindMsa } from "../src/fake/fixtures";
import type { ApplyResult, ApplyTarget, HighlightTarget } from "../src/word/editor/editorPort";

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

test("selectCitation finds a paragraph whose id changed by the text it wants, or a citation by its quote alone", async () => {
  const doc = createFakeWordDocument(mutualNda);
  doc.renumber();
  const terms = "means any non-public";
  const definition = mutualNda.paragraphs.find((p) => p.pid === "nda-05")?.text ?? "";

  expect(await doc.selectCitation("nda-05", terms, { text: definition, ordinal: 4 })).toBe("selected");
  expect(doc.lastSelected).toEqual({ pid: "nda-05~r1", quote: terms });
  expect(await doc.selectCitation("nda-05", terms, { text: "Gone." })).toBe("missing");

  // A citation has no text to find its paragraph by: its quote is, when the body has it once.
  expect(await doc.selectCitation("nda-05", terms)).toBe("selected");
  expect(doc.lastSelected).toEqual({ pid: "nda-05~r1", quote: terms });
  expect(await doc.selectCitation("nda-05", "Receiving Party")).toBe("missing");
  expect(await doc.selectCitation("nda-05", `${definition} ${"x".repeat(255)}`)).toBe("missing");
});

test("selectCitation shows a paragraph Counsel deleted, found by its deleted text", async () => {
  const doc = createFakeWordDocument({ paragraphs: [clause(), payment()] });
  await doc.apply([remove()]);
  doc.renumber();
  expect(await doc.selectCitation("p1", "", { deletedText: PAYMENT, ordinal: 1 })).toBe("selected");
  expect(doc.lastSelected).toEqual({ pid: "p1~r1", quote: null });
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

const PAYMENT = "Customer shall pay each invoice within thirty (30) days of receipt.";
const PAYMENT_45 = "Customer shall pay each invoice within forty-five (45) days of receipt.";
const PAY_OPS: TextOp[] = [
  { start: 39, end: 45, insert: "forty-five" },
  { start: 47, end: 49, insert: "45" },
];
const payTo45 = (over: Partial<Extract<ApplyTarget, { kind: "edit" }>> = {}): ApplyTarget => ({
  kind: "edit",
  suggestionId: "s1",
  pid: "nw-payment",
  baseText: PAYMENT,
  ops: PAY_OPS,
  mode: "rebase",
  ...over,
});

test("the fake applies, records fingerprints and keeps the lawyer's later edits", async () => {
  const doc = createFakeWordDocument(northwindMsa);
  const pid = "nw-payment";
  const comment = "Counsel: Term Sheet v3 sets payment at Net 45.";

  const [r] = await doc.apply([payTo45({ comment })]);
  expect(r).toMatchObject({
    status: "applied",
    verified: true,
    record: {
      pid,
      preText: PAYMENT,
      postText: PAYMENT_45,
      commentIds: ["c1"],
      keyCounts: { "Deleted:thirty": 1, "Added:forty-five": 1, "Deleted:30": 1, "Added:45": 1 },
    },
  });
  expect(doc.paragraphText(pid)).toBe(PAYMENT_45);
  expect(doc.trackedChanges(pid)).toEqual([
    { type: "Deleted", text: "thirty" },
    { type: "Added", text: "forty-five" },
    { type: "Deleted", text: "30" },
    { type: "Added", text: "45" },
  ]);
  expect(doc.comments(pid)).toEqual([{ id: "c1", text: comment }]);
  const flags = (await doc.captureSnapshot()).paragraphs.find((p) => p.pid === pid)?.flags;
  expect(flags).toEqual({ trackedChanges: true, lockedControl: false });

  // The lawyer edits the paragraph; a suggestion read before both edits is rebased onto them.
  doc.replaceText(pid, `Promptly, ${PAYMENT_45}`);
  const at = PAYMENT.indexOf("receipt");
  const [second] = await doc.apply([
    payTo45({ suggestionId: "s2", ops: [{ start: at, end: at + 7, insert: "the invoice date" }] }),
  ]);
  const expected = `Promptly, ${PAYMENT_45.replace("receipt", "the invoice date")}`;
  expect(second).toMatchObject({
    status: "applied",
    record: { fingerprints: [{ type: "Deleted", text: "receipt" }, { type: "Added", text: "the invoice date" }] },
  });
  expect(doc.paragraphText(pid)).toBe(expected);
  expect(doc.trackedChanges(pid)).toHaveLength(6);
});

test("the fake decides conflict, blocked and not_placed as Word does, and a flag only comments", async () => {
  const doc = createFakeWordDocument({
    paragraphs: [
      { pid: "a", text: PAYMENT },
      { pid: "l", text: PAYMENT, lockedControl: true },
      { pid: "t", text: "Pay\tthirty (30) days." },
    ],
  });
  const flag = (quote: string): ApplyTarget => ({
    kind: "flag",
    suggestionId: "f1",
    pid: "a",
    baseText: PAYMENT,
    quote,
    comment: "Counsel: The term sheet sets Net 45.",
  });
  const results = await doc.apply([
    payTo45({ pid: "gone" }),
    payTo45({ pid: "l" }),
    payTo45({ pid: "t", baseText: "Pay\tthirty (30) days.", ops: [{ start: 0, end: 10, insert: "Pay forty-five" }] }),
    flag("sixty (60) days"),
    flag("thirty (30) days"),
  ]);
  expect(results).toEqual([
    { suggestionId: "s1", status: "conflict" },
    { suggestionId: "s1", status: "blocked", reason: "locked" },
    { suggestionId: "s1", status: "failed", reason: "not_placed" },
    { suggestionId: "f1", status: "conflict" },
    {
      suggestionId: "f1",
      status: "applied",
      verified: true,
      appliedOps: [],
      record: {
        kind: "text",
        suggestionId: "f1",
        pid: "a",
        fingerprints: [],
        commentIds: ["c1"],
        preText: PAYMENT,
        postText: PAYMENT,
        keyCounts: {},
      },
    },
  ]);
  expect(doc.paragraphText("a")).toBe(PAYMENT);
  expect(doc.trackedChanges("a")).toEqual([]);
  expect(doc.comments("a")).toEqual([{ id: "c1", text: "Counsel: The term sheet sets Net 45." }]);
  expect(doc.paragraphText("l")).toBe(PAYMENT);
});

function recordOf(r: ApplyResult | undefined) {
  if (r?.status !== "applied") throw new Error(`expected applied, got ${r?.status}`);
  return r.record;
}

test("the fake rejects a run: Counsel's changes and comment go, the lawyer's edit stays", async () => {
  const doc = createFakeWordDocument(northwindMsa);
  const pid = "nw-payment";
  const record = recordOf((await doc.apply([payTo45({ comment: "Counsel: Net 45." })]))[0]);
  doc.replaceText(pid, `Promptly, ${PAYMENT_45}`);

  expect(await doc.rejectRun([record])).toEqual({ restored: ["s1"], leftAlone: [], unverified: [], commentsKept: [] });
  expect(doc.paragraphText(pid)).toBe(`Promptly, ${PAYMENT}`);
  expect(doc.trackedChanges(pid)).toEqual([]);
  expect(doc.comments(pid)).toEqual([]);
  // Its changes are gone, so rejecting again leaves it alone.
  expect(await doc.rejectRun([record])).toEqual({ restored: [], leftAlone: ["s1"], unverified: [], commentsKept: [] });
});

test("the fake undoes several records in a paragraph and leaves an overwritten one alone", async () => {
  const doc = createFakeWordDocument({
    paragraphs: [
      { pid: "a", text: PAYMENT },
      { pid: "b", text: PAYMENT },
    ],
  });
  const at = PAYMENT.indexOf("receipt");
  const results = await doc.apply([
    payTo45({ pid: "a" }),
    payTo45({ suggestionId: "s2", pid: "a", ops: [{ start: at, end: at + 7, insert: "the invoice date" }] }),
    { kind: "flag", suggestionId: "f1", pid: "a", baseText: PAYMENT, quote: "each invoice", comment: "Counsel: Hm." },
    payTo45({ suggestionId: "s3", pid: "b" }),
  ]);
  // The lawyer types over Counsel's "forty-five" in b: in Word its fingerprint no longer matches.
  doc.replaceText("b", PAYMENT_45.replace("forty-five", "fifty"));

  expect(await doc.rejectRun(results.map(recordOf))).toEqual({
    restored: ["s1", "s2", "f1"],
    leftAlone: ["s3"],
    unverified: [],
    commentsKept: [],
  });
  expect(doc.paragraphText("a")).toBe(PAYMENT);
  expect(doc.trackedChanges("a")).toEqual([]);
  expect(doc.comments("a")).toEqual([]);
  expect(doc.paragraphText("b")).toBe(PAYMENT_45.replace("forty-five", "fifty"));
  expect(doc.trackedChanges("b")).toHaveLength(4);
});

test("the fake highlights pending targets and clears them", async () => {
  const doc = createFakeWordDocument(northwindMsa);
  const target: HighlightTarget = { pid: "nw-payment", baseText: PAYMENT, ops: PAY_OPS, quote: THIRTY_DAYS };
  await doc.highlight([target, { ...target, ops: [] }, { ...target, baseText: "stale" }, { ...target, pid: "gone" }]);
  expect(doc.highlights()).toEqual(["thirty", "30", THIRTY_DAYS]);
  await doc.clearHighlights([target]);
  expect(doc.highlights()).toEqual([]);
});

test("after renumber, apply finds the clause by its text", async () => {
  const doc = createFakeWordDocument(northwindMsa);
  doc.renumber();
  const pids = (await doc.captureSnapshot()).paragraphs.map((p) => p.pid);
  expect(pids).toEqual(northwindMsa.paragraphs.map((p) => `${p.pid}~r1`));

  const [r] = await doc.apply([payTo45()]);
  expect(r).toMatchObject({
    status: "applied",
    record: { pid: "nw-payment~r1", preText: PAYMENT, postText: PAYMENT_45 },
  });
  expect(doc.paragraphText("nw-payment~r1")).toBe(PAYMENT_45);
  expect(doc.trackedChanges("nw-payment~r1")).toHaveLength(4);
  expect(() => doc.paragraphText("nw-payment")).toThrow(/nw-payment/);
});

test("renumber keeps tracked changes and comments; reject and highlight find the paragraph by its text", async () => {
  const doc = createFakeWordDocument({ paragraphs: [{ pid: "a", text: PAYMENT }] });
  const record = recordOf((await doc.apply([payTo45({ pid: "a", comment: "Counsel: Net 45." })]))[0]);
  doc.renumber();
  doc.renumber();
  expect(doc.trackedChanges("a~r1~r2")).toHaveLength(4);
  expect(doc.comments("a~r1~r2")).toEqual([{ id: "c1", text: "Counsel: Net 45." }]);

  expect(await doc.rejectRun([record])).toEqual({ restored: ["s1"], leftAlone: [], unverified: [], commentsKept: [] });
  expect(doc.paragraphText("a~r1~r2")).toBe(PAYMENT);
  expect(doc.trackedChanges("a~r1~r2")).toEqual([]);
  expect(doc.comments("a~r1~r2")).toEqual([]);

  await doc.highlight([{ pid: "a", baseText: PAYMENT, ops: PAY_OPS, quote: THIRTY_DAYS }]);
  expect(doc.highlights()).toEqual(["thirty", "30"]);
});

test("after renumber, a clause whose text two paragraphs share is found only when its ordinal settles it", async () => {
  const doc = createFakeWordDocument({
    paragraphs: [
      { pid: "a", text: PAYMENT },
      { pid: "b", text: "Other." },
      { pid: "c", text: PAYMENT },
    ],
  });
  doc.renumber();
  expect(await doc.apply([payTo45({ pid: "a" })])).toEqual([{ suggestionId: "s1", status: "conflict" }]);
  expect(await doc.apply([payTo45({ pid: "a", ordinal: 1 })])).toEqual([{ suggestionId: "s1", status: "conflict" }]);
  expect(doc.paragraphText("a~r1")).toBe(PAYMENT);
  const [r] = await doc.apply([payTo45({ pid: "c", ordinal: 2 })]);
  expect(r).toMatchObject({ status: "applied", record: { pid: "c~r1" } });
  expect(doc.paragraphText("a~r1")).toBe(PAYMENT);
});

test("after renumber, the fake leaves alone records whose post-apply text two paragraphs read", async () => {
  const doc = createFakeWordDocument({
    paragraphs: [
      { pid: "a", text: PAYMENT },
      { pid: "b", text: PAYMENT },
    ],
  });
  const records = (await doc.apply([payTo45({ pid: "a" }), payTo45({ suggestionId: "s2", pid: "b" })])).map(recordOf);
  doc.renumber();
  expect(await doc.rejectRun(records)).toEqual({
    restored: [],
    leftAlone: ["s1", "s2"],
    unverified: [],
    commentsKept: [],
  });
  expect(doc.trackedChanges("a~r1")).toHaveLength(4);
  expect(doc.trackedChanges("b~r1")).toHaveLength(4);
});

test("the fake leaves alone records sharing an identical change and keeps a comment with replies", async () => {
  const doc = createFakeWordDocument({
    paragraphs: [
      { pid: "a", text: PAYMENT },
      { pid: "b", text: PAYMENT },
    ],
  });
  const at = PAYMENT.indexOf("receipt");
  const results = await doc.apply([
    payTo45({ pid: "a" }),
    payTo45({ suggestionId: "s2", pid: "a", ops: [{ start: at, end: at + 7, insert: "45" }] }),
    payTo45({ suggestionId: "s3", pid: "b", comment: "Counsel: Net 45." }),
  ]);
  const [, , withComment] = results.map(recordOf);
  doc.replyToComment(withComment?.commentIds[0] ?? "", "Lawyer: agreed.");

  expect(await doc.rejectRun(results.map(recordOf))).toEqual({
    restored: ["s3"],
    leftAlone: ["s1", "s2"],
    unverified: [],
    commentsKept: ["s3"],
  });
  expect(doc.trackedChanges("a")).toHaveLength(6);
  expect(doc.paragraphText("b")).toBe(PAYMENT);
  expect(doc.comments("b")).toEqual([{ id: "c1", text: "Counsel: Net 45.", replies: ["Lawyer: agreed."] }]);
});

const CLAUSE = "The Supplier shall keep the Customer's data confidential.";
const NOTICE = "The Supplier shall notify the Customer of any breach within 72 hours.";
const AUDIT = "The Customer may audit the Supplier once a year.";
type InsertTarget = Extract<ApplyTarget, { kind: "insertParagraph" }>;
type DeleteTarget = Extract<ApplyTarget, { kind: "deleteParagraph" }>;
const insert = (over: Partial<InsertTarget> = {}): ApplyTarget => ({
  kind: "insertParagraph",
  suggestionId: "i1",
  pid: "a",
  baseText: CLAUSE,
  position: "after",
  text: NOTICE,
  ...over,
});
const remove = (over: Partial<DeleteTarget> = {}): ApplyTarget => ({
  kind: "deleteParagraph",
  suggestionId: "d1",
  pid: "p1",
  baseText: PAYMENT,
  ...over,
});
const clause = (over: Partial<FakeParagraph> = {}): FakeParagraph => ({ pid: "a", text: CLAUSE, ...over });
const payment = (over: Partial<FakeParagraph> = {}): FakeParagraph => ({ pid: "p1", text: PAYMENT, ...over });
const textsOf = async (doc: FakeWordDocument) => (await doc.captureSnapshot()).paragraphs.map((p) => [p.pid, p.text]);

test("inserts a tracked paragraph after the anchor and rejects it", async () => {
  const doc = createFakeWordDocument({
    paragraphs: [clause({ styleBuiltIn: "ListParagraph", listLevel: 1, listString: "2.1" }), payment()],
  });
  const comment = "Counsel: The DPA requires notice of a breach.";
  const [r] = await doc.apply([insert({ comment })]);
  expect(r).toEqual({
    suggestionId: "i1",
    status: "applied",
    verified: true,
    appliedOps: [],
    record: {
      kind: "insertParagraph",
      suggestionId: "i1",
      pid: "a+1",
      fingerprints: [{ type: "Added", text: NOTICE }],
      commentIds: ["c1"],
      preText: "",
      postText: NOTICE,
      keyCounts: { [`Added:${NOTICE}`]: 1 },
    },
  });
  expect(await textsOf(doc)).toEqual([
    ["a", CLAUSE],
    ["a+1", NOTICE],
    ["p1", PAYMENT],
  ]);
  // It takes the anchor's style and list level, but not its number.
  expect((await doc.captureSnapshot()).paragraphs[1]).toMatchObject({
    style: "ListParagraph",
    listLevel: 1,
    listString: "",
    flags: { trackedChanges: true, lockedControl: false },
  });
  expect(doc.trackedChanges("a+1")).toEqual([{ type: "Added", text: NOTICE }]);
  expect(doc.comments("a+1")).toEqual([{ id: "c1", text: comment }]);

  expect(await doc.rejectRun([recordOf(r)])).toEqual({
    restored: ["i1"],
    leftAlone: [],
    unverified: [],
    commentsKept: [],
  });
  expect(await textsOf(doc)).toEqual([
    ["a", CLAUSE],
    ["p1", PAYMENT],
  ]);
  expect(() => doc.paragraphText("a+1")).toThrow(/a\+1/);
});

test("inserts before the anchor, at the start of the document too", async () => {
  const doc = createFakeWordDocument({ paragraphs: [clause(), payment()] });
  const [r] = await doc.apply([insert({ pid: "p1", baseText: PAYMENT, position: "before" })]);
  expect(r).toMatchObject({ status: "applied", record: { kind: "insertParagraph", pid: "p1+1" } });
  const [first] = await doc.apply([insert({ suggestionId: "i2", position: "before", text: AUDIT })]);
  expect(first).toMatchObject({ status: "applied", record: { pid: "a+2" } });
  expect(await textsOf(doc)).toEqual([
    ["a+2", AUDIT],
    ["a", CLAUSE],
    ["p1+1", NOTICE],
    ["p1", PAYMENT],
  ]);
});

test("deletes a paragraph as tracked and restores it on reject", async () => {
  const doc = createFakeWordDocument({ paragraphs: [clause(), payment()] });
  const [r] = await doc.apply([remove({ comment: "Counsel: Schedule 2 sets payment." })]);
  expect(r).toEqual({
    suggestionId: "d1",
    status: "applied",
    verified: true,
    appliedOps: [],
    record: {
      kind: "deleteParagraph",
      suggestionId: "d1",
      pid: "p1",
      fingerprints: [{ type: "Deleted", text: PAYMENT }],
      commentIds: ["c1"],
      preText: PAYMENT,
      postText: "",
      keyCounts: { [`Deleted:${PAYMENT}`]: 1 },
    },
  });
  // The paragraph stays, its text tracked as deleted.
  expect(await textsOf(doc)).toEqual([
    ["a", CLAUSE],
    ["p1", ""],
  ]);
  expect(doc.trackedChanges("p1")).toEqual([{ type: "Deleted", text: PAYMENT }]);
  expect(doc.comments("p1")).toEqual([{ id: "c1", text: "Counsel: Schedule 2 sets payment." }]);

  expect(await doc.rejectRun([recordOf(r)])).toEqual({
    restored: ["d1"],
    leftAlone: [],
    unverified: [],
    commentsKept: [],
  });
  expect(doc.paragraphText("p1")).toBe(PAYMENT);
  expect(doc.trackedChanges("p1")).toEqual([]);
  expect(doc.comments("p1")).toEqual([]);
});

test("an insert whose text already follows the anchor is a conflict", async () => {
  // The earlier Apply landed but its status was lost: applying again never writes a second copy, even once another
  // paragraph went in between.
  const after = createFakeWordDocument({
    paragraphs: [clause(), payment({ pid: "p0" }), { pid: "x", text: NOTICE }, payment()],
  });
  const texts = await textsOf(after);
  expect(await after.apply([insert()])).toEqual([{ suggestionId: "i1", status: "conflict" }]);
  expect(await textsOf(after)).toEqual(texts);
  const before = createFakeWordDocument({
    paragraphs: [payment(), { pid: "x", text: NOTICE }, payment({ pid: "p2" }), clause()],
  });
  expect(await before.apply([insert({ position: "before" })])).toEqual([{ suggestionId: "i1", status: "conflict" }]);
});

test.each(["after", "before"] as const)(
  "an insert looks for its text in the 10 paragraphs %s the anchor, and no further",
  async (position) => {
    /** The anchor with its text `distance` paragraphs away on the insert's side. */
    const textAt = (distance: number) => {
      const filler = Array.from({ length: distance - 1 }, (_, i) => payment({ pid: `f${i}` }));
      const side = [...filler, { pid: "x", text: NOTICE }];
      const paragraphs = position === "after" ? [clause(), ...side] : [...[...side].reverse(), clause()];
      return createFakeWordDocument({ paragraphs });
    };
    expect(await textAt(10).apply([insert({ position })])).toEqual([{ suggestionId: "i1", status: "conflict" }]);
    expect(await textAt(11).apply([insert({ position })])).toMatchObject([
      { status: "applied", record: { pid: "a+1" } },
    ]);
  },
);

test.each(["after", "before"] as const)(
  "two inserts %s one anchor keep their order in one call; applying them again is two conflicts",
  async (position) => {
    const paragraphs = position === "after" ? [clause(), payment()] : [payment(), clause()];
    const doc = createFakeWordDocument({ paragraphs });
    const targets = [insert({ position }), insert({ suggestionId: "i2", position, text: AUDIT })];
    const results = await doc.apply(targets);
    expect(results.map((r) => [r.status, recordOf(r).pid])).toEqual([
      ["applied", "a+1"],
      ["applied", "a+2"],
    ]);
    const pids = (await doc.captureSnapshot()).paragraphs.map((p) => p.pid);
    expect(pids).toEqual(position === "after" ? ["a", "a+1", "a+2", "p1"] : ["p1", "a+1", "a+2", "a"]);
    expect(await doc.apply(targets)).toEqual([
      { suggestionId: "i1", status: "conflict" },
      { suggestionId: "i2", status: "conflict" },
    ]);
  },
);

test("inserts after one anchor in separate calls each go right after it", async () => {
  const doc = createFakeWordDocument({ paragraphs: [clause(), payment()] });
  await doc.apply([insert()]);
  await doc.apply([insert({ suggestionId: "i2", text: AUDIT })]);
  expect((await doc.captureSnapshot()).paragraphs.map((p) => p.pid)).toEqual(["a", "a+2", "a+1", "p1"]);
});

test("inserting after the last paragraph is not placed", async () => {
  const doc = createFakeWordDocument({ paragraphs: [payment(), clause()] });
  expect(await doc.apply([insert()])).toEqual([{ suggestionId: "i1", status: "failed", reason: "not_placed" }]);
  expect(await textsOf(doc)).toEqual([
    ["p1", PAYMENT],
    ["a", CLAUSE],
  ]);
});

test.each([
  ["the anchor is", [clause({ tableNesting: 1 }), payment()], "after"],
  ["the next paragraph is", [clause(), payment({ tableNesting: 1 })], "after"],
  ["the previous paragraph is", [payment({ tableNesting: 1 }), clause()], "before"],
] as const)("inserting next to a table is not placed: %s in one", async (_, paragraphs, position) => {
  const doc = createFakeWordDocument({ paragraphs: [...paragraphs] });
  expect(await doc.apply([insert({ position })])).toEqual([
    { suggestionId: "i1", status: "failed", reason: "not_placed" },
  ]);
  expect((await doc.captureSnapshot()).paragraphs).toHaveLength(2);
});

const LINE_BREAKS = ["\n", "\r", "\v", "\u2028", "\u2029"];

test.each(LINE_BREAKS)("an insert whose text holds a line break is not placed (%j)", async (br) => {
  const doc = createFakeWordDocument({ paragraphs: [clause(), payment()] });
  expect(await doc.apply([insert({ text: `First.${br}Second.` })])).toEqual([
    { suggestionId: "i1", status: "failed", reason: "not_placed" },
  ]);
  expect((await doc.captureSnapshot()).paragraphs).toHaveLength(2);
});

test.each([
  ["an insert whose anchor is locked", [clause({ lockedControl: true }), payment()], insert()],
  ["an insert before a locked next paragraph", [clause(), payment({ lockedControl: true })], insert()],
  ["a delete of a locked paragraph", [clause(), payment({ lockedControl: true })], remove()],
] as const)("%s is blocked", async (_, paragraphs, target) => {
  const doc = createFakeWordDocument({ paragraphs: [...paragraphs] });
  expect(await doc.apply([target])).toEqual([
    { suggestionId: target.suggestionId, status: "blocked", reason: "locked" },
  ]);
  expect(await textsOf(doc)).toEqual(paragraphs.map((p) => [p.pid, p.text]));
});

test("a delete whose paragraph changed is a conflict; one in a table is not placed", async () => {
  const doc = createFakeWordDocument({
    paragraphs: [clause(), payment({ text: PAYMENT_45 }), payment({ pid: "t", tableNesting: 1 })],
  });
  expect(await doc.apply([remove(), remove({ suggestionId: "d2", pid: "t" })])).toEqual([
    { suggestionId: "d1", status: "conflict" },
    { suggestionId: "d2", status: "failed", reason: "not_placed" },
  ]);
  expect(doc.paragraphText("p1")).toBe(PAYMENT_45);
  expect(doc.paragraphText("t")).toBe(PAYMENT);
});

test("an insert next to an anchor found by its id goes in even after the anchor changed", async () => {
  // An insert writes over nobody's text, so an edit or a delete of its anchor earlier in the call doesn't stop it.
  for (const first of [payTo45({ pid: "p1" }), remove()]) {
    const doc = createFakeWordDocument({ paragraphs: [payment(), clause()] });
    const [anchor, inserted] = await doc.apply([first, insert({ pid: "p1", baseText: PAYMENT })]);
    expect([anchor?.status, inserted?.status]).toEqual(["applied", "applied"]);
    expect((await doc.captureSnapshot()).paragraphs.map((p) => p.pid)).toEqual(["p1", "p1+1", "a"]);
  }
});

test("an insert whose anchor was found again by its text is a conflict once that text changed", async () => {
  const doc = createFakeWordDocument({ paragraphs: [payment({ pid: "p1~r1" }), clause()] });
  const results = await doc.apply([payTo45({ pid: "p1" }), insert({ pid: "p1", baseText: PAYMENT })]);
  expect(results.map((r) => [r.suggestionId, r.status])).toEqual([
    ["s1", "applied"],
    ["i1", "conflict"],
  ]);
  expect((await doc.captureSnapshot()).paragraphs.map((p) => p.pid)).toEqual(["p1~r1", "a"]);
});

test("paragraph targets whose ids are gone are found by their text", async () => {
  const doc = createFakeWordDocument({ paragraphs: [clause({ pid: "a~r1" }), payment({ pid: "p1~r1" })] });
  const [inserted, deleted] = await doc.apply([insert({ ordinal: 0 }), remove({ ordinal: 1 })]);
  expect(inserted).toMatchObject({ status: "applied", record: { pid: "a~r1+1" } });
  expect(deleted).toMatchObject({ status: "applied", record: { kind: "deleteParagraph", pid: "p1~r1" } });
  expect(await textsOf(doc)).toEqual([
    ["a~r1", CLAUSE],
    ["a~r1+1", NOTICE],
    ["p1~r1", ""],
  ]);
});

test("applies the call's text targets before its paragraph targets, as Word does, in input order", async () => {
  const doc = createFakeWordDocument({ paragraphs: [clause(), payment()] });
  expect((await doc.apply([remove(), payTo45({ pid: "p1" })])).map((r) => [r.suggestionId, r.status])).toEqual([
    ["d1", "conflict"],
    ["s1", "applied"],
  ]);
  expect(doc.paragraphText("p1")).toBe(PAYMENT_45);
});

test("reject this run leaves an inserted paragraph alone when the lawyer replied to its comment", async () => {
  const doc = createFakeWordDocument({ paragraphs: [clause(), payment()] });
  const record = recordOf((await doc.apply([insert({ comment: "Counsel: Notify." })]))[0]);
  doc.replyToComment("c1", "Lawyer: agreed.");
  // Rejecting the insertion would remove the paragraph, and the comment and its reply with it.
  expect(await doc.rejectRun([record])).toEqual({
    restored: [],
    leftAlone: ["i1"],
    unverified: [],
    commentsKept: ["i1"],
  });
  expect(doc.paragraphText("a+1")).toBe(NOTICE);
  expect(doc.trackedChanges("a+1")).toEqual([{ type: "Added", text: NOTICE }]);
  expect(doc.comments("a+1")).toEqual([{ id: "c1", text: "Counsel: Notify.", replies: ["Lawyer: agreed."] }]);
});

test("reject this run leaves an inserted paragraph alone when someone else commented on it", async () => {
  const doc = createFakeWordDocument({ paragraphs: [clause(), payment()] });
  const record = recordOf((await doc.apply([insert({ comment: "Counsel: Notify." })]))[0]);
  // The lawyer comments on the new paragraph (the fake has no call for it, so it goes into the saved state).
  const state = doc.state();
  state.comments = state.comments.map(([pid, list]) => [pid, [...list, { id: "lawyer-1", text: "Lawyer: why?" }]]);
  const reopened = createFakeWordDocument({ paragraphs: [] }, { state });
  expect(await reopened.rejectRun([record])).toEqual({
    restored: [],
    leftAlone: ["i1"],
    unverified: [],
    commentsKept: [],
  });
  expect(reopened.comments("a+1").map((c) => c.text)).toEqual(["Counsel: Notify.", "Lawyer: why?"]);
});

test("reject this run finds inserted and deleted paragraphs whose ids changed by their text", async () => {
  const doc = createFakeWordDocument({ paragraphs: [clause(), payment()] });
  const records = (await doc.apply([insert({ comment: "Counsel: Notify." }), remove()])).map(recordOf);
  doc.renumber();
  // As in Word's editor: the inserted paragraph by its text, the deleted one (reading "") by its deleted text.
  expect(await doc.rejectRun(records)).toEqual({
    restored: ["i1", "d1"],
    leftAlone: [],
    unverified: [],
    commentsKept: [],
  });
  expect(await textsOf(doc)).toEqual([
    ["a~r1", CLAUSE],
    ["p1~r1", PAYMENT],
  ]);
  expect(doc.trackedChanges("p1~r1")).toEqual([]);
});

test("after renumber, two paragraphs deleted with the same text are told apart only by the ordinal", async () => {
  const doc = createFakeWordDocument({
    paragraphs: [clause(), payment(), clause({ pid: "b" }), payment({ pid: "p2" })],
  });
  const [first, second] = (await doc.apply([remove(), remove({ suggestionId: "d2", pid: "p2" })])).map(recordOf);
  if (first === undefined || second === undefined) throw new Error("expected two records");
  doc.renumber();

  expect(await doc.rejectRun([first])).toEqual({ restored: [], leftAlone: ["d1"], unverified: [], commentsKept: [] });
  expect(await doc.rejectRun([{ ...second, ordinal: 3 }])).toEqual({
    restored: ["d2"],
    leftAlone: [],
    unverified: [],
    commentsKept: [],
  });
  expect(doc.paragraphText("p2~r1")).toBe(PAYMENT);
  expect(doc.paragraphText("p1~r1")).toBe("");
});

test("parseFakeState reads back a saved state with every field set, and rejects anything else", () => {
  const state: FakeState = {
    paragraphs: [
      {
        pid: "a",
        text: CLAUSE,
        styleBuiltIn: "ListParagraph",
        listLevel: 1,
        listString: "2.1",
        tableNesting: 1,
        trackedChanges: true,
        lockedControl: true,
      },
    ],
    changes: [["a", [{ type: "Added", text: NOTICE }]]],
    comments: [["a", [{ id: "c1", text: "Counsel: Notify.", replies: ["Lawyer: agreed."] }]]],
    commentCount: 1,
    renumbers: 2,
    inserts: 3,
    settings: { "counsel.matter": "northwind" },
  };
  expect(parseFakeState(JSON.parse(JSON.stringify(state)))).toEqual(state);
  expect(parseFakeState({ ...state, paragraphs: "not a list" })).toBeUndefined();
  // Saved before a field was added.
  expect(parseFakeState({ ...state, inserts: undefined })).toBeUndefined();
});

test("state() round-trips through createFakeWordDocument", async () => {
  const doc = createFakeWordDocument({ paragraphs: [clause(), payment(), payment({ pid: "p2" })] });
  const records = (
    await doc.apply([
      payTo45({ pid: "p2", comment: "Counsel: Net 45." }),
      insert({ comment: "Counsel: Notify." }),
      remove(),
    ])
  ).map(recordOf);
  doc.replyToComment("c1", "Lawyer: agreed.");
  await doc.settings.set("counsel.matter", "northwind");

  const state = doc.state();
  const reopened = createFakeWordDocument({ paragraphs: [] }, { state });
  expect(reopened.state()).toEqual(state);
  expect(await reopened.captureSnapshot()).toEqual(await doc.captureSnapshot());
  for (const pid of ["a", "a+1", "p1", "p2"]) {
    expect(reopened.trackedChanges(pid)).toEqual(doc.trackedChanges(pid));
    expect(reopened.comments(pid)).toEqual(doc.comments(pid));
  }
  expect(reopened.settings.get("counsel.matter")).toBe("northwind");
  // The state is a copy: changing it changes neither document.
  state.paragraphs[0]!.text = "Changed.";
  expect(doc.paragraphText("a")).toBe(CLAUSE);
  expect(reopened.paragraphText("a")).toBe(CLAUSE);

  // Reopened, the run still rejects, and new paragraphs and comments get new ids.
  expect(await reopened.rejectRun(records)).toEqual({
    restored: ["s1", "i1", "d1"],
    leftAlone: [],
    unverified: [],
    commentsKept: ["s1"],
  });
  expect(recordOf((await reopened.apply([insert({ comment: "Counsel: Again." })]))[0])).toMatchObject({
    pid: "a+2",
    commentIds: ["c3"],
  });
});

test("new paragraphs never take an id a renumbered one has", async () => {
  const doc = createFakeWordDocument({ paragraphs: [clause(), payment()] });
  await doc.apply([insert()]);
  doc.renumber();
  await doc.apply([insert({ suggestionId: "i2", text: AUDIT })]);
  const pids = (await doc.captureSnapshot()).paragraphs.map((p) => p.pid);
  expect(pids).toEqual(["a~r1", "a~r1+2", "a+1~r1", "p1~r1"]);
});

test("every mutation reports the new state", async () => {
  const onChange = vi.fn<(state: FakeState) => void>();
  const doc = createFakeWordDocument({ paragraphs: [clause(), payment(), payment({ pid: "p2" })] }, { onChange });
  const reported = () => onChange.mock.lastCall?.[0];

  await doc.captureSnapshot();
  doc.setSelection(["a"]);
  await doc.highlight([{ pid: "a", baseText: CLAUSE, ops: [], quote: "Supplier" }]);
  expect(onChange).not.toHaveBeenCalled();

  const [r] = await doc.apply([insert({ comment: "Counsel: Notify." })]);
  expect(reported()).toEqual(doc.state());
  expect(reported()?.paragraphs.map((p) => p.pid)).toEqual(["a", "a+1", "p1", "p2"]);
  doc.replyToComment("c1", "Lawyer: agreed.");
  expect(reported()?.comments).toEqual([
    ["a+1", [{ id: "c1", text: "Counsel: Notify.", replies: ["Lawyer: agreed."] }]],
  ]);
  await doc.rejectRun([recordOf(r)]);
  doc.replaceText("p1", PAYMENT_45);
  expect(reported()?.paragraphs.find((p) => p.pid === "p1")?.text).toBe(PAYMENT_45);
  doc.deleteParagraph("p2");
  doc.renumber();
  expect(reported()?.renumbers).toBe(1);
  await doc.settings.set("counsel.docKey", "doc-1");
  expect(reported()?.settings).toEqual({ "counsel.docKey": "doc-1" });
  await doc.settings.set("counsel.docKey", undefined);
  expect(reported()?.settings).toEqual({});
  expect(onChange).toHaveBeenCalledTimes(8);
  expect(reported()).toEqual(doc.state());
});
