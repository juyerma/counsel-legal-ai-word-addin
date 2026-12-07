import { WordSnapshot, type TextOp } from "@counsel/shared";
import { afterEach, expect, test, vi } from "vitest";
import { createFakeWordDocument } from "../src/fake/fakeWordDocument";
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
