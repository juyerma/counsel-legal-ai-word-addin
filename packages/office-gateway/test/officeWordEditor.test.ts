import type { TextOp } from "@counsel/shared";
import { expect, test, vi } from "vitest";
import type { Capabilities } from "../src/capabilities";
import { createFakeWordDocument } from "../src/fake/fakeWordDocument";
import { WriteQueue } from "../src/queue/writeQueue";
import type {
  AppliedRecord,
  ApplyResult,
  ApplyTarget,
  ChangeFingerprint,
  HighlightTarget,
} from "../src/word/editor/editorPort";
import { createOfficeWordEditor } from "../src/word/editor/officeWordEditor";
import type { WordRunMetrics } from "../src/word/runWord";
import { createFakeWord, type FakeParagraph, type FakeWord, type FakeWordInit } from "./helpers/fakeWord";
import { wordCaps } from "./helpers/wordFixtures";

const PAYMENT = "Customer shall pay each invoice within thirty (30) days of receipt.";
const PAYMENT_45 = "Customer shall pay each invoice within forty-five (45) days of receipt.";
const ops: TextOp[] = [
  { start: 39, end: 45, insert: "forty-five" },
  { start: 47, end: 49, insert: "45" },
];
const FINGERPRINTS: ChangeFingerprint[] = [
  { type: "Deleted", text: "thirty" },
  { type: "Added", text: "forty-five" },
  { type: "Deleted", text: "30" },
  { type: "Added", text: "45" },
];
type EditTarget = Extract<ApplyTarget, { kind: "edit" }>;
const edit = (over: Partial<EditTarget> = {}): ApplyTarget => ({
  kind: "edit",
  suggestionId: "s1",
  pid: "p1",
  baseText: PAYMENT,
  ops,
  mode: "rebase",
  ...over,
});
const payment = (pid = "p1"): FakeParagraph => ({ pid, text: PAYMENT });

function editorFor(fake: FakeWord, opts: { metrics?: WordRunMetrics[]; caps?: Capabilities } = {}) {
  return createOfficeWordEditor({
    caps: opts.caps ?? wordCaps(),
    queue: new WriteQueue(),
    run: fake.run,
    onRun: (m) => opts.metrics?.push(m),
  });
}

function applied(r: ApplyResult | undefined): Extract<ApplyResult, { status: "applied" }> {
  if (r?.status !== "applied") throw new Error(`expected applied, got ${r?.status}`);
  return r;
}

test("applies a replace as tracked changes and restores the user's mode in the same Word.run", async () => {
  const fake = createFakeWord({ paragraphs: [{ pid: "p1", text: PAYMENT }], trackingMode: "Off" });
  const [r] = await editorFor(fake).apply([edit()]);
  expect(r).toMatchObject({
    status: "applied",
    verified: true,
    appliedOps: ops,
    record: { suggestionId: "s1", pid: "p1", commentIds: [], preText: PAYMENT, postText: PAYMENT_45 },
  });
  expect(applied(r).record.fingerprints).toHaveLength(4);
  expect(applied(r).record.fingerprints).toEqual(expect.arrayContaining(FINGERPRINTS));
  expect(fake.log.trackingModes).toEqual(["TrackAll", "Off"]);
  expect(fake.log.wordRuns).toBe(1);
});

test.each(["TrackMineOnly", "TrackAll"] as const)("restores the user's %s mode after writing", async (mode) => {
  const fake = createFakeWord({ paragraphs: [payment()], trackingMode: mode });
  const [r] = await editorFor(fake).apply([edit()]);
  expect(r).toMatchObject({ status: "applied", verified: true, record: { postText: PAYMENT_45 } });
  expect(fake.log.trackingModes).toEqual(["TrackAll", mode]);
});

test("a paragraph edited elsewhere since the read is rebased", async () => {
  const fake = createFakeWord({ paragraphs: [{ pid: "p1", text: `Each ${PAYMENT}` }] });
  const [r] = await editorFor(fake).apply([edit()]);
  expect(r).toMatchObject({
    status: "applied",
    verified: true,
    appliedOps: ops.map((op) => ({ ...op, start: op.start + 5, end: op.end + 5 })),
    record: { preText: `Each ${PAYMENT}`, postText: `Each ${PAYMENT_45}` },
  });
});

test("an overlapping edit is a conflict and writes nothing", async () => {
  const fake = createFakeWord({ paragraphs: [{ pid: "p1", text: PAYMENT.replace("thirty (30)", "sixty (60)") }] });
  expect(await editorFor(fake).apply([edit()])).toEqual([{ suggestionId: "s1", status: "conflict" }]);
  expect(fake.log.writes).toBe(0);
  expect(fake.log.trackingModes).toEqual([]);
});

test("an unknown pid whose text is nowhere is a conflict", async () => {
  const fake = createFakeWord({ paragraphs: [{ pid: "p1", text: PAYMENT_45 }] });
  expect(await editorFor(fake).apply([edit({ pid: "gone" })])).toEqual([{ suggestionId: "s1", status: "conflict" }]);
  expect(fake.log.writes).toBe(0);
});

test("apply finds a paragraph whose id changed by its text", async () => {
  const fake = createFakeWord({ paragraphs: [{ pid: "p0", text: "Payment" }, payment("p1~r1")] });
  const [r] = await editorFor(fake).apply([edit({ ordinal: 1 })]);
  expect(r).toMatchObject({
    status: "applied",
    verified: true,
    record: { pid: "p1~r1", preText: PAYMENT, postText: PAYMENT_45 },
  });
  expect(applied(r).record.fingerprints).toEqual(expect.arrayContaining(FINGERPRINTS));
  expect(fake.paragraph("p1~r1").canonical).toBe(PAYMENT_45);
  // Five syncs, plus one page to load and one to read every paragraph's text.
  expect(fake.log.syncs).toBe(7);
});

test("apply with an ambiguous text match is a conflict and writes nothing", async () => {
  const fake = createFakeWord({ paragraphs: [payment("a"), { pid: "b", text: "Payment" }, payment("c")] });
  expect(await editorFor(fake).apply([edit({ ordinal: 1 })])).toEqual([{ suggestionId: "s1", status: "conflict" }]);
  expect(fake.log.writes).toBe(0);
  expect(fake.log.trackingModes).toEqual([]);
});

test("a later suggestion for a paragraph found by its text is rebased onto the earlier one", async () => {
  const fake = createFakeWord({ paragraphs: [payment("p1~r1")] });
  const at = PAYMENT.indexOf("receipt");
  const [first, second] = await editorFor(fake).apply([
    edit(),
    edit({ suggestionId: "s2", ops: [{ start: at, end: at + 7, insert: "the invoice date" }] }),
  ]);
  expect(first).toMatchObject({ status: "applied", record: { pid: "p1~r1", postText: PAYMENT_45 } });
  expect(second).toMatchObject({
    status: "applied",
    verified: true,
    record: { pid: "p1~r1", preText: PAYMENT_45, postText: PAYMENT_45.replace("receipt", "the invoice date") },
  });
});

/** What `apply` reports for `targets`, as `[suggestionId, status]`, from Word's editor and from the fake. */
async function applyInBoth(paragraphs: { pid: string; text: string }[], targets: ApplyTarget[]) {
  const word = createFakeWord({ paragraphs });
  const statuses = (results: ApplyResult[]) => results.map((r) => [r.suggestionId, r.status]);
  return {
    word,
    office: statuses(await editorFor(word).apply(targets)),
    fake: statuses(await createFakeWordDocument({ paragraphs }).apply(targets)),
  };
}

const receipt = (insert: string): TextOp[] => {
  const at = PAYMENT.indexOf("receipt");
  return [{ start: at, end: at + 7, insert }];
};

test("a gone id never re-finds the paragraph a later group's target names, as in the fake", async () => {
  // Groups [A] and [A2, B]. A and A2's paragraph is gone; the only one reading their text is B's.
  const { word, office, fake } = await applyInBoth(
    [{ pid: "q", text: PAYMENT }],
    [
      edit({ suggestionId: "A" }),
      edit({ suggestionId: "A2", ops: receipt("the invoice date") }),
      edit({ suggestionId: "B", pid: "q", ops: receipt("delivery") }),
    ],
  );
  expect(office).toEqual([
    ["A", "conflict"],
    ["A2", "conflict"],
    ["B", "applied"],
  ]);
  expect(fake).toEqual(office);
  expect(word.paragraph("q")).toMatchObject({
    canonical: PAYMENT.replace("receipt", "delivery"),
    trackedChanges: [
      { type: "Deleted", text: "receipt" },
      { type: "Added", text: "delivery" },
    ],
  });
});

// q and r read the same clause; a gone id's stored ordinal (0) points at q.
const DUPLICATE_CLAUSE = [
  { pid: "q", text: PAYMENT },
  { pid: "mid", text: "Other." },
  { pid: "r", text: PAYMENT },
];

test("a gone id whose ordinal points at a paragraph another target names is a conflict, as in the fake", async () => {
  const { word, office, fake } = await applyInBoth(DUPLICATE_CLAUSE, [
    edit({ suggestionId: "A", ordinal: 0 }),
    edit({ suggestionId: "B", pid: "q", ordinal: 0, ops: receipt("delivery") }),
  ]);
  expect(office).toEqual([
    ["A", "conflict"],
    ["B", "applied"],
  ]);
  expect(fake).toEqual(office);
  expect(word.paragraph("r")).toEqual({ pid: "r", text: PAYMENT });
});

test("the whole call is located before anything is written, as in the fake", async () => {
  // Groups [B] and [B2, A]. B rewrites q before A's group runs; A's ordinal still points at q, not at r.
  const { word, office, fake } = await applyInBoth(DUPLICATE_CLAUSE, [
    edit({ suggestionId: "B", pid: "q", ordinal: 0, ops: receipt("delivery") }),
    edit({ suggestionId: "B2", pid: "q", ordinal: 0 }),
    edit({ suggestionId: "A", ordinal: 0 }),
  ]);
  expect(office).toEqual([
    ["B", "applied"],
    ["B2", "applied"],
    ["A", "conflict"],
  ]);
  expect(fake).toEqual(office);
  expect(word.paragraph("q").canonical).toBe(PAYMENT_45.replace("receipt", "delivery"));
  expect(word.paragraph("r")).toEqual({ pid: "r", text: PAYMENT });
});

test("two gone ids that re-find one paragraph are conflicts even in different groups, as in the fake", async () => {
  // Groups [A] and [A2, C]. A's and C's paragraphs were different ones reading the same text; only x reads it now.
  const { word, office, fake } = await applyInBoth(
    [{ pid: "x", text: PAYMENT }],
    [
      edit({ suggestionId: "A" }),
      edit({ suggestionId: "A2", ops: receipt("the invoice date") }),
      edit({ suggestionId: "C", pid: "p3" }),
    ],
  );
  expect(office).toEqual([
    ["A", "conflict"],
    ["A2", "conflict"],
    ["C", "conflict"],
  ]);
  expect(fake).toEqual(office);
  expect(word.log.writes).toBe(0);
});

test("a failed write to a paragraph found by its text re-reads it by its new id", async () => {
  // Syncs: 1 locate by id, 2–3 page by text, 4 read, 5 search, 6 write (keeps "30" → "45", then fails).
  const fake = createFakeWord({ paragraphs: [payment("p1~r1")], failOnSync: 6, keepWrites: 1 });
  const [r] = await editorFor(fake).apply([edit()]);
  expect(r).toMatchObject({ status: "applied", verified: false, record: { pid: "p1~r1", preText: PAYMENT } });
  expect(applied(r).record.fingerprints).toEqual([
    { type: "Deleted", text: "30" },
    { type: "Added", text: "45" },
  ]);
});

test("edits the second occurrence", async () => {
  const twice = "Notice within thirty (30) days; cure within thirty (30) days.";
  const at = twice.lastIndexOf("thirty");
  const fake = createFakeWord({ paragraphs: [{ pid: "p1", text: twice }] });
  const [r] = await editorFor(fake).apply([
    edit({
      baseText: twice,
      ops: [
        { start: at, end: at + 6, insert: "sixty" },
        { start: at + 8, end: at + 10, insert: "60" },
      ],
    }),
  ]);
  expect(r).toMatchObject({ status: "applied", verified: true });
  expect(fake.paragraph("p1").canonical).toBe("Notice within thirty (30) days; cure within sixty (60) days.");
});

test("a long change fails with not_placed and writes nothing", async () => {
  const long = `Intro. ${"word ".repeat(60)}End.`;
  const fake = createFakeWord({ paragraphs: [{ pid: "p1", text: long }] });
  const [r] = await editorFor(fake).apply([edit({ baseText: long, ops: [{ start: 7, end: 307, insert: "" }] })]);
  expect(r).toEqual({ suggestionId: "s1", status: "failed", reason: "not_placed" });
  expect(fake.log.writes).toBe(0);
});

test("a locked content control is blocked", async () => {
  const fake = createFakeWord({
    paragraphs: [
      { pid: "p1", text: PAYMENT, lockedControl: true },
      { pid: "p2", text: PAYMENT, lockedControl: false },
    ],
  });
  const results = await editorFor(fake).apply([edit(), edit({ suggestionId: "s2", pid: "p2" })]);
  expect(results).toMatchObject([
    { suggestionId: "s1", status: "blocked", reason: "locked" },
    { suggestionId: "s2", status: "applied", verified: true },
  ]);
  expect(fake.paragraph("p1").text).toBe(PAYMENT);
  expect(fake.log.writes).toBe(2);
});

test("apply with comment inserts the comment and records its id", async () => {
  const fake = createFakeWord({ paragraphs: [payment(), payment("p2")] });
  const at = PAYMENT.indexOf(" of receipt");
  const comment = "Counsel: Term Sheet v3 sets payment at Net 45.";
  const [r, deletion] = await editorFor(fake).apply([
    edit({ comment }),
    edit({ suggestionId: "s2", pid: "p2", ops: [{ start: at, end: at + 11, insert: "" }], comment: "Counsel: Cut." }),
  ]);
  expect(applied(r).record.commentIds).toHaveLength(1);
  expect(applied(deletion).record.commentIds).toHaveLength(1);
  // On the first inserted text; a deletion inserts none, so its comment goes on the paragraph.
  expect(fake.comments()).toEqual([
    { id: applied(r).record.commentIds[0], pid: "p1", text: comment, anchor: "forty-five" },
    {
      id: applied(deletion).record.commentIds[0],
      pid: "p2",
      text: "Counsel: Cut.",
      anchor: "Customer shall pay each invoice within thirty (30) days.",
    },
  ]);
});

test("a flag adds a comment on the quote and changes no text", async () => {
  const fake = createFakeWord({ paragraphs: [payment()] });
  const comment = "Counsel: The term sheet sets Net 45.";
  const [r] = await editorFor(fake).apply([
    { kind: "flag", suggestionId: "f1", pid: "p1", baseText: PAYMENT, quote: "thirty (30) days", comment },
  ]);
  expect(r).toMatchObject({
    suggestionId: "f1",
    status: "applied",
    verified: true,
    appliedOps: [],
    record: { fingerprints: [], commentIds: ["c1"], preText: PAYMENT, postText: PAYMENT },
  });
  expect(fake.comments()).toEqual([{ id: "c1", pid: "p1", text: comment, anchor: "thirty (30) days" }]);
  expect(fake.paragraph("p1")).toMatchObject({ text: PAYMENT });
  expect(fake.paragraph("p1").trackedChanges ?? []).toEqual([]);
});

test("a failed sync re-reads the group and reports what landed", async () => {
  // Syncs: 1 locate, 2 read, 3 search, 4 write. The write sync keeps p1's two writes, then fails.
  const fake = createFakeWord({
    paragraphs: [payment("p1"), payment("p2")],
    trackingMode: "TrackMineOnly",
    failOnSync: 4,
    keepWrites: 2,
  });
  const metrics: WordRunMetrics[] = [];
  const results = await editorFor(fake, { metrics }).apply([edit(), edit({ suggestionId: "s2", pid: "p2" })]);
  expect(results.map((r) => r.status)).toEqual(["applied", "failed"]);
  expect(results[0]).toMatchObject({ verified: false, record: { preText: PAYMENT, postText: PAYMENT_45 } });
  expect(applied(results[0]).record.fingerprints).toEqual(expect.arrayContaining(FINGERPRINTS));
  expect(results[1]).toEqual({ suggestionId: "s2", status: "failed", reason: "office_error" });
  expect(fake.paragraph("p2").text).toBe(PAYMENT);
  // The failed batch never restored the user's mode; the re-read does.
  expect(fake.log.trackingModes).toEqual(["TrackAll", "TrackMineOnly"]);
  expect(metrics.map((m) => [m.label, m.ok])).toEqual([
    ["apply", false],
    ["apply_recover", true],
  ]);
});

test("a failed sync records a partly written edit so Reject this run can find it", async () => {
  // Ops are written last to first: the write sync keeps "30" → "45", then fails.
  const fake = createFakeWord({ paragraphs: [payment()], failOnSync: 4, keepWrites: 1 });
  const [r] = await editorFor(fake).apply([edit()]);
  expect(r).toEqual({
    suggestionId: "s1",
    status: "applied",
    verified: false,
    appliedOps: ops,
    record: {
      kind: "text",
      suggestionId: "s1",
      pid: "p1",
      fingerprints: [
        { type: "Deleted", text: "30" },
        { type: "Added", text: "45" },
      ],
      commentIds: [],
      preText: PAYMENT,
      postText: "Customer shall pay each invoice within thirty (45) days of receipt.",
      keyCounts: { "Deleted:30": 1, "Added:45": 1 },
    },
  });
});

test("a failed sync after the comments landed records their ids, and not the lawyer's", async () => {
  // The write sync applies everything, then fails, so no comment id comes back from it.
  const fake = createFakeWord({
    paragraphs: [payment("p1"), payment("p2")],
    comments: [{ pid: "p1", text: "Lawyer: check with finance." }],
    failOnSync: 4,
  });
  const comment = "Counsel: Term Sheet v3 sets payment at Net 45.";
  const [withComment, flag] = await editorFor(fake).apply([
    edit({ comment }),
    { kind: "flag", suggestionId: "f1", pid: "p2", baseText: PAYMENT, quote: "thirty (30) days", comment },
  ]);
  expect(withComment).toMatchObject({
    status: "applied",
    verified: false,
    record: { commentIds: ["c2"], postText: PAYMENT_45 },
  });
  expect(applied(withComment).record.fingerprints).toEqual(expect.arrayContaining(FINGERPRINTS));
  expect(flag).toMatchObject({
    status: "applied",
    verified: false,
    record: { fingerprints: [], commentIds: ["c3"], postText: PAYMENT },
  });
});

test("the user's mode is restored even when the re-read after a failed write fails", async () => {
  // Every write fails at the write sync (4), then the re-read's first sync (5) fails too.
  const fake = createFakeWord({
    paragraphs: [payment()],
    trackingMode: "TrackMineOnly",
    writeError: "GeneralException",
    failOnSync: 5,
  });
  const metrics: WordRunMetrics[] = [];
  expect(await editorFor(fake, { metrics }).apply([edit()])).toEqual([
    { suggestionId: "s1", status: "failed", reason: "office_error" },
  ]);
  expect(fake.log.trackingModes).toEqual(["TrackAll", "TrackMineOnly"]);
  expect(metrics.map((m) => [m.label, m.ok])).toEqual([
    ["apply", false],
    ["apply_recover", false],
  ]);
});

test("groups at most 5 targets per Word.run", async () => {
  const paragraphs = Array.from({ length: 7 }, (_, i) => payment(`p${i}`));
  const fake = createFakeWord({ paragraphs });
  const results = await editorFor(fake).apply(paragraphs.map((p, i) => edit({ suggestionId: `s${i}`, pid: p.pid })));
  expect(results.map((r) => [r.suggestionId, r.status])).toEqual(paragraphs.map((_, i) => [`s${i}`, "applied"]));
  expect(fake.log.wordRuns).toBe(2);
  // Five syncs per group (locate, read, search, write, read back), never one per target.
  expect(fake.log.syncs).toBe(10);
});

test("two suggestions for one paragraph apply one after the other", async () => {
  const fake = createFakeWord({ paragraphs: [payment()] });
  const at = PAYMENT.indexOf("receipt");
  const [first, second] = await editorFor(fake).apply([
    edit(),
    edit({ suggestionId: "s2", ops: [{ start: at, end: at + 7, insert: "the invoice date" }] }),
  ]);
  expect(first).toMatchObject({ status: "applied", verified: true });
  expect(second).toMatchObject({
    status: "applied",
    verified: true,
    record: { preText: PAYMENT_45, postText: PAYMENT_45.replace("receipt", "the invoice date") },
  });
  expect(applied(second).record.fingerprints).toEqual([
    { type: "Deleted", text: "receipt" },
    { type: "Added", text: "the invoice date" },
  ]);
  expect(fake.log.wordRuns).toBe(2);
});

test("an AccessDenied write is blocked read_only", async () => {
  const fake = createFakeWord({ paragraphs: [payment()], writeError: "AccessDenied" });
  expect(await editorFor(fake).apply([edit()])).toEqual([
    { suggestionId: "s1", status: "blocked", reason: "read_only" },
  ]);
  expect(fake.paragraph("p1").text).toBe(PAYMENT);
  expect(fake.log.trackingModes).toEqual(["TrackAll", "Off"]);
});

test("a read-back that doesn't match the expected text is applied but not verified", async () => {
  // Below WordApi 1.7 the read-back is Paragraph.text, which keeps the tracked deletions.
  const fake = createFakeWord({ paragraphs: [payment()] });
  const [r] = await editorFor(fake, { caps: wordCaps({ getTextOptions: false }) }).apply([edit()]);
  expect(r).toMatchObject({ status: "applied", verified: false, record: { preText: PAYMENT } });
  expect(applied(r).record.postText).toBe(
    "Customer shall pay each invoice within thirtyforty-five (3045) days of receipt.",
  );
});

const target = (pid: string): HighlightTarget => ({ pid, baseText: PAYMENT, ops, quote: "thirty (30) days" });

const PROMPTLY = "Customer shall promptly pay each invoice within thirty (30) days of receipt.";
const KEY_COUNTS = { "Deleted:thirty": 1, "Added:forty-five": 1, "Deleted:30": 1, "Added:45": 1 };
const record = (over: Partial<AppliedRecord> = {}): AppliedRecord => ({
  kind: "text",
  suggestionId: "s1",
  pid: "p1",
  fingerprints: FINGERPRINTS,
  commentIds: [],
  preText: PAYMENT,
  postText: PAYMENT_45,
  keyCounts: KEY_COUNTS,
  ...over,
});

test("rejects only the run's fingerprints and keeps the lawyer's tracked change", async () => {
  // p1 has a lawyer change {Added "promptly "} and a lawyer comment, plus Counsel's applied changes and comment.
  const fake = createFakeWord({
    paragraphs: [{ pid: "p1", text: PROMPTLY, trackedChanges: [{ type: "Added", text: "promptly " }] }],
    comments: [{ pid: "p1", text: "Lawyer: check with finance." }],
    trackingMode: "TrackMineOnly",
  });
  const metrics: WordRunMetrics[] = [];
  const editor = editorFor(fake, { metrics });
  const applyRecord = applied((await editor.apply([edit({ comment: "Counsel: Net 45." })]))[0]).record;
  expect(applyRecord.postText).toBe(PROMPTLY.replace("thirty (30)", "forty-five (45)"));
  expect(applyRecord.keyCounts).toEqual(KEY_COUNTS);

  const report = await editor.rejectRun([applyRecord]);
  expect(report).toEqual({ restored: ["s1"], leftAlone: [], unverified: [], commentsKept: [] });
  expect(fake.paragraph("p1").trackedChanges).toEqual([{ type: "Added", text: "promptly " }]);
  expect(fake.paragraph("p1")).toMatchObject({ text: PROMPTLY, canonical: PROMPTLY });
  expect(fake.comments().map((c) => c.text)).toEqual(["Lawyer: check with finance."]);
  // One Word.run, and rejecting never touches the user's tracking mode: only apply's set and restore are logged.
  expect(metrics.map((m) => [m.label, m.ok])).toEqual([
    ["apply", true],
    ["reject", true],
  ]);
  expect(fake.log.trackingModes).toEqual(["TrackAll", "TrackMineOnly"]);
});

test("a fingerprint that no longer matches is left alone", async () => {
  const fake = createFakeWord({ paragraphs: [payment()] });
  const editor = editorFor(fake);
  const applyRecord = applied((await editor.apply([edit({ comment: "Counsel: Net 45." })]))[0]).record;
  // The lawyer accepted Counsel's "forty-five": it is no longer a tracked change.
  const p1 = fake.paragraph("p1");
  p1.trackedChanges = p1.trackedChanges?.filter((c) => c.text !== "forty-five");
  const writes = fake.log.writes;

  expect(await editor.rejectRun([applyRecord])).toEqual({
    restored: [],
    leftAlone: ["s1"],
    unverified: [],
    commentsKept: [],
  });
  // Nothing of it is touched: its other changes and its comment stay.
  expect(fake.log.writes).toBe(writes);
  expect(fake.paragraph("p1").canonical).toBe(PAYMENT_45);
  expect(fake.paragraph("p1").trackedChanges).toHaveLength(3);
  expect(fake.comments()).toHaveLength(1);
});

test("text that isn't restored is reported unverified", async () => {
  // As on the web (probe): the rejects land but the text doesn't come back.
  const fake = createFakeWord({ paragraphs: [payment()], rejectRestoresText: false });
  const editor = editorFor(fake);
  const applyRecord = applied((await editor.apply([edit()]))[0]).record;
  expect(await editor.rejectRun([applyRecord])).toEqual({
    restored: [],
    leftAlone: [],
    unverified: ["s1"],
    commentsKept: [],
  });
  expect(fake.paragraph("p1").trackedChanges).toEqual([]);
});

test("the run's comments are deleted", async () => {
  const fake = createFakeWord({ paragraphs: [payment(), payment("p2")] });
  const editor = editorFor(fake);
  const [r] = await editor.apply([edit({ comment: "Counsel: Net 45." })]);
  expect(applied(r).record.commentIds).toEqual(["c1"]);

  expect(await editor.rejectRun([applied(r).record])).toEqual({
    restored: ["s1"],
    leftAlone: [],
    unverified: [],
    commentsKept: [],
  });
  expect(fake.comments()).toEqual([]);
  // A deleted comment's id isn't handed out again.
  const [again] = await editor.apply([edit({ suggestionId: "s2", pid: "p2", comment: "Counsel: Net 45." })]);
  expect(applied(again).record.commentIds).toEqual(["c2"]);
});

test("a paragraph the lawyer edited since applying counts as restored once its changes are rejected", async () => {
  // Counsel's changes are already in the document; the lawyer has since typed "Promptly, ".
  const fake = createFakeWord({
    paragraphs: [{ pid: "p1", text: `Promptly, ${PAYMENT_45}`, trackedChanges: FINGERPRINTS }],
  });
  expect(await editorFor(fake).rejectRun([record()])).toEqual({
    restored: ["s1"],
    leftAlone: [],
    unverified: [],
    commentsKept: [],
  });
  expect(fake.paragraph("p1").trackedChanges).toEqual([]);
});

test("rejectRun finds a record's paragraph by its post-apply text", async () => {
  const fake = createFakeWord({ paragraphs: [payment()] });
  const editor = editorFor(fake);
  const at = PAYMENT.indexOf("receipt");
  const records = (
    await editor.apply([
      edit({ comment: "Counsel: Net 45." }),
      edit({ suggestionId: "s2", ops: [{ start: at, end: at + 7, insert: "the invoice date" }] }),
    ])
  ).map((r) => applied(r).record);
  // The document is reopened and Word hands the paragraph a new id.
  fake.paragraph("p1").pid = "p1~r1";

  expect(await editor.rejectRun(records)).toEqual({
    restored: ["s1", "s2"],
    leftAlone: [],
    unverified: [],
    commentsKept: [],
  });
  expect(fake.paragraph("p1~r1")).toMatchObject({ canonical: PAYMENT, trackedChanges: [] });
  expect(fake.comments()).toEqual([]);
});

test("a failed reject in paragraphs found by their text re-reads them by their new ids", async () => {
  // Apply takes syncs 1–5. Reject: 6 locate by id, 7–8 page by text, 9 read, 10 write; sync 10 keeps p1's four
  // rejects, then fails.
  const fake = createFakeWord({
    paragraphs: [payment("p1"), { pid: "p2", text: `Each ${PAYMENT}` }],
    failOnSync: 10,
    keepWrites: 4,
  });
  const editor = editorFor(fake);
  const records = (await editor.apply([edit(), edit({ suggestionId: "s2", pid: "p2" })])).map((r) => applied(r).record);
  fake.paragraph("p1").pid = "p1~r1";
  fake.paragraph("p2").pid = "p2~r1";

  expect(await editor.rejectRun(records)).toEqual({
    restored: ["s1"],
    leftAlone: ["s2"],
    unverified: [],
    commentsKept: [],
  });
  expect(fake.paragraph("p1~r1")).toMatchObject({ canonical: PAYMENT, trackedChanges: [] });
  expect(fake.paragraph("p2~r1").canonical).toBe(`Each ${PAYMENT_45}`);
});

test("rejectRun leaves records alone when two paragraphs read their post-apply text", async () => {
  const fake = createFakeWord({
    paragraphs: [
      { pid: "x", text: PAYMENT_45, trackedChanges: FINGERPRINTS },
      { pid: "y", text: PAYMENT_45, trackedChanges: FINGERPRINTS },
    ],
  });
  expect(await editorFor(fake).rejectRun([record({ pid: "gone" })])).toEqual({
    restored: [],
    leftAlone: ["s1"],
    unverified: [],
    commentsKept: [],
  });
  expect(fake.log.writes).toBe(0);
  expect(fake.paragraph("x").trackedChanges).toEqual(FINGERPRINTS);
});

test("rejecting two suggestions in one paragraph restores the text before both", async () => {
  const fake = createFakeWord({ paragraphs: [payment()] });
  const editor = editorFor(fake);
  const at = PAYMENT.indexOf("receipt");
  const results = await editor.apply([
    edit(),
    edit({ suggestionId: "s2", ops: [{ start: at, end: at + 7, insert: "the invoice date" }] }),
  ]);
  // In any order; the report lists them in input order.
  const report = await editor.rejectRun(results.map((r) => applied(r).record).reverse());
  expect(report).toEqual({ restored: ["s2", "s1"], leftAlone: [], unverified: [], commentsKept: [] });
  expect(fake.paragraph("p1")).toMatchObject({ text: PAYMENT, canonical: PAYMENT, trackedChanges: [] });
});

test("a failed reject re-reads and reports what it rejected; the rest stays applied", async () => {
  // Apply takes syncs 1–5. Reject: 6 locate, 7 read, 8 write; sync 8 keeps p1's four rejects, then fails.
  const fake = createFakeWord({ paragraphs: [payment("p1"), payment("p2")], failOnSync: 8, keepWrites: 4 });
  const metrics: WordRunMetrics[] = [];
  const editor = editorFor(fake, { metrics });
  const records = (await editor.apply([edit(), edit({ suggestionId: "s2", pid: "p2" })])).map((r) => applied(r).record);

  expect(await editor.rejectRun(records)).toEqual({
    restored: ["s1"],
    leftAlone: ["s2"],
    unverified: [],
    commentsKept: [],
  });
  expect(fake.paragraph("p1")).toMatchObject({ canonical: PAYMENT, trackedChanges: [] });
  expect(fake.paragraph("p2").canonical).toBe(PAYMENT_45);
  expect(fake.paragraph("p2").trackedChanges).toHaveLength(4);
  expect(metrics.map((m) => [m.label, m.ok])).toEqual([
    ["apply", true],
    ["reject", false],
    ["reject_recover", true],
  ]);
});

test("a reject that fails partway through a suggestion reports it left alone", async () => {
  // Sync 8 keeps two of p1's four rejects, then fails: part of s1 is still in the document.
  const fake = createFakeWord({ paragraphs: [payment("p1"), payment("p2")], failOnSync: 8, keepWrites: 2 });
  const editor = editorFor(fake);
  const records = (await editor.apply([edit(), edit({ suggestionId: "s2", pid: "p2" })])).map((r) => applied(r).record);

  expect(await editor.rejectRun(records)).toEqual({
    restored: [],
    leftAlone: ["s1", "s2"],
    unverified: [],
    commentsKept: [],
  });
  expect(fake.paragraph("p1").trackedChanges).toHaveLength(2);
});

test("a reject Word refuses outright rejects with its error and changes nothing", async () => {
  const fake = createFakeWord({
    paragraphs: [{ pid: "p1", text: PAYMENT_45, trackedChanges: FINGERPRINTS }],
    writeError: "AccessDenied",
  });
  await expect(editorFor(fake).rejectRun([record()])).rejects.toMatchObject({ officeCode: "AccessDenied" });
  expect(fake.paragraph("p1").trackedChanges).toEqual(FINGERPRINTS);
});

test("a change identical to one the lawyer made earlier is left alone, and the lawyer's survives", async () => {
  // The lawyer's tracked "45" comes before Counsel's in the paragraph.
  const fake = createFakeWord({
    paragraphs: [{ pid: "p1", text: PAYMENT, trackedChanges: [{ type: "Added", text: "45" }] }],
  });
  const lawyers = fake.paragraph("p1").trackedChanges?.[0];
  const editor = editorFor(fake);
  const applyRecord = applied((await editor.apply([edit()]))[0]).record;
  expect(applyRecord.keyCounts).toEqual({ ...KEY_COUNTS, "Added:45": 2 });
  const writes = fake.log.writes;

  expect(await editor.rejectRun([applyRecord])).toEqual({
    restored: [],
    leftAlone: ["s1"],
    unverified: [],
    commentsKept: [],
  });
  expect(fake.log.writes).toBe(writes);
  expect(fake.paragraph("p1").trackedChanges).toHaveLength(5);
  expect(fake.paragraph("p1").trackedChanges).toContain(lawyers);
});

test("a record whose change was accepted while the lawyer holds an identical one is left alone", async () => {
  const fake = createFakeWord({
    paragraphs: [{ pid: "p1", text: PAYMENT, trackedChanges: [{ type: "Added", text: "45" }] }],
  });
  const p1 = fake.paragraph("p1");
  const lawyers = p1.trackedChanges?.[0];
  const editor = editorFor(fake);
  const applyRecord = applied((await editor.apply([edit()]))[0]).record;
  // The lawyer accepts Counsel's "45": the only tracked "45" left is the lawyer's.
  p1.trackedChanges = p1.trackedChanges?.filter((c) => c === lawyers || c.text !== "45");

  expect(await editor.rejectRun([applyRecord])).toEqual({
    restored: [],
    leftAlone: ["s1"],
    unverified: [],
    commentsKept: [],
  });
  expect(fake.paragraph("p1").trackedChanges).toHaveLength(4);
  expect(fake.paragraph("p1").trackedChanges).toContain(lawyers);
});

test("records in one paragraph that share an identical change are left alone together", async () => {
  // Both insert "45", so Reject can't tell whose is whose.
  const fake = createFakeWord({ paragraphs: [payment()] });
  const editor = editorFor(fake);
  const at = PAYMENT.indexOf("receipt");
  const records = (
    await editor.apply([edit(), edit({ suggestionId: "s2", ops: [{ start: at, end: at + 7, insert: "45" }] })])
  ).map((r) => applied(r).record);
  expect(records.map((r) => r.keyCounts["Added:45"])).toEqual([1, 2]);

  expect(await editor.rejectRun(records)).toEqual({
    restored: [],
    leftAlone: ["s1", "s2"],
    unverified: [],
    commentsKept: [],
  });
  expect(fake.paragraph("p1").trackedChanges).toHaveLength(6);
});

test("a comment the lawyer replied to is kept with its replies", async () => {
  const fake = createFakeWord({ paragraphs: [payment()] });
  const editor = editorFor(fake);
  const applyRecord = applied((await editor.apply([edit({ comment: "Counsel: Net 45." })]))[0]).record;
  fake.reply("c1", "Lawyer: agreed, but check with finance.");

  expect(await editor.rejectRun([applyRecord])).toEqual({
    restored: ["s1"],
    leftAlone: [],
    unverified: [],
    commentsKept: ["s1"],
  });
  expect(fake.paragraph("p1")).toMatchObject({ canonical: PAYMENT, trackedChanges: [] });
  expect(fake.comments()).toMatchObject([
    { id: "c1", text: "Counsel: Net 45.", replies: ["Lawyer: agreed, but check with finance."] },
  ]);
});

test("rejecting is a user write; highlights run on the read lane", async () => {
  const fake = createFakeWord({ paragraphs: [{ pid: "p1", text: PAYMENT_45, trackedChanges: FINGERPRINTS }] });
  const queue = new WriteQueue();
  const write = vi.spyOn(queue, "write");
  const read = vi.spyOn(queue, "read");
  const editor = createOfficeWordEditor({ caps: wordCaps(), queue, run: fake.run });
  await editor.rejectRun([record()]);
  await editor.highlight([target("p1")]);
  await editor.clearHighlights([target("p1")]);
  expect(write.mock.calls.map(([job]) => [job.label, job.priority])).toEqual([["reject", "user"]]);
  expect(read.mock.calls.map(([label]) => label)).toEqual(["highlight", "clear_highlights"]);
});

test("highlights pending targets and skips changed paragraphs", async () => {
  const fake = createFakeWord({ paragraphs: [payment("p1"), payment("p2")] });
  const editor = editorFor(fake);
  await editor.highlight([target("p1"), { ...target("p2"), baseText: "stale" }]);
  expect(fake.log.highlights).toEqual(["thirty", "30"]);
  expect(fake.log.wordRuns).toBe(1);
});

test("a target without ops highlights its quote; a missing paragraph is skipped", async () => {
  const fake = createFakeWord({ paragraphs: [payment("p1")] });
  await editorFor(fake).highlight([{ ...target("p1"), ops: [] }, target("gone")]);
  expect(fake.log.highlights).toEqual(["thirty (30) days"]);
});

test("highlights and clears a paragraph whose id changed by its text", async () => {
  const fake = createFakeWord({ paragraphs: [payment("p1~r1")] });
  const editor = editorFor(fake);
  await editor.highlight([target("p1")]);
  expect(fake.log.highlights).toEqual(["thirty", "30"]);
  await editor.clearHighlights([target("p1")]);
  expect(fake.log.removed).toEqual(["Whole", "thirty", "30"]);
});

test("clearHighlights removes the whole-body highlight and each target's", async () => {
  const fake = createFakeWord({ paragraphs: [payment("p1")] });
  await editorFor(fake).clearHighlights([target("p1"), target("gone")]);
  expect(fake.log.removed).toEqual(["Whole", "thirty", "30"]);
  expect(fake.log.wordRuns).toBe(1);

  const empty = createFakeWord({ paragraphs: [payment("p1")] });
  await editorFor(empty).clearHighlights([]);
  expect(empty.log.removed).toEqual(["Whole"]);
});

test("highlighting does nothing without the highlight capability", async () => {
  const fake = createFakeWord({ paragraphs: [payment("p1")] });
  const editor = editorFor(fake, { caps: wordCaps({ highlight: false }) });
  await editor.highlight([target("p1")]);
  await editor.clearHighlights([target("p1")]);
  expect(fake.log.highlights).toEqual([]);
  expect(fake.log.removed).toEqual([]);
  expect(fake.log.wordRuns).toBe(0);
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

test("inserts after the anchor as a tracked paragraph before the next one", async () => {
  const fake = createFakeWord({ paragraphs: [clause(), payment()], trackingMode: "TrackMineOnly" });
  const comment = "Counsel: The DPA requires notice of a breach.";
  const [r] = await editorFor(fake).apply([insert({ comment })]);
  const added = applied(r).record.pid;
  expect(r).toEqual({
    suggestionId: "i1",
    status: "applied",
    verified: true,
    appliedOps: [],
    record: {
      kind: "insertParagraph",
      suggestionId: "i1",
      pid: added,
      fingerprints: [{ type: "Added", text: NOTICE }],
      commentIds: ["c1"],
      preText: "",
      postText: NOTICE,
      keyCounts: { [`Added:${NOTICE}`]: 1 },
    },
  });
  expect(fake.pids()).toEqual(["a", added, "p1"]);
  // Inserting "After" the anchor would hand its id to the new paragraph on Mac.
  expect(fake.log.paragraphCalls[0]).toBe("p1.insertParagraph(Before)");
  expect(fake.paragraph("a")).toEqual(clause());
  expect(fake.paragraph(added).trackedChanges).toEqual([{ type: "Added", text: NOTICE }]);
  expect(fake.comments()).toEqual([{ id: "c1", pid: added, text: comment, anchor: NOTICE }]);
  expect(fake.log.trackingModes).toEqual(["TrackAll", "TrackMineOnly"]);
  // Locate, read, read the next paragraph's text, write, read back.
  expect(fake.log.syncs).toBe(5);
});

test("an inserted paragraph copies the anchor's style and list", async () => {
  // The next paragraph is in the list too, at level 0: the new paragraph takes that on, so it moves to level 1.
  const fake = createFakeWord({
    paragraphs: [
      clause({ styleBuiltIn: "ListParagraph", style: "List Paragraph", list: { id: 7, level: 1, listString: "2.1" } }),
      {
        pid: "h",
        text: "Payment",
        styleBuiltIn: "Heading2",
        style: "Heading 2",
        list: { id: 7, level: 0, listString: "3." },
      },
    ],
  });
  const [r] = await editorFor(fake).apply([insert()]);
  const added = applied(r).record.pid;
  expect(fake.paragraph(added)).toMatchObject({
    styleBuiltIn: "ListParagraph",
    style: "List Paragraph",
    list: { id: 7, level: 1 },
  });
  // The style first: on Mac, setting a style after a list call takes the paragraph out of the list.
  expect(fake.log.paragraphCalls).toEqual([
    "h.insertParagraph(Before)",
    `${added}.styleBuiltIn = ListParagraph`,
    `${added}.listItem.level = 1`,
  ]);
});

test("an inserted paragraph copies a custom style by its name", async () => {
  const fake = createFakeWord({ paragraphs: [clause({ styleBuiltIn: "Other", style: "Clause Body" }), payment()] });
  const added = applied((await editorFor(fake).apply([insert()]))[0]).record.pid;
  expect(fake.paragraph(added)).toMatchObject({ styleBuiltIn: "Other", style: "Clause Body" });
  expect(fake.log.paragraphCalls).toEqual(["p1.insertParagraph(Before)", `${added}.style = Clause Body`]);
});

test("an inserted paragraph leaves a list it inherited from the next paragraph", async () => {
  const fake = createFakeWord({
    paragraphs: [clause(), { pid: "l", text: "First.", list: { level: 0, listString: "1." } }],
  });
  const added = applied((await editorFor(fake).apply([insert()]))[0]).record.pid;
  expect(fake.paragraph(added).list).toBeUndefined();
  expect(fake.paragraph("l").list).toEqual({ level: 0, listString: "1." });
  // Its style is already the anchor's, and nothing is styled after a list call.
  expect(fake.log.paragraphCalls).toEqual(["l.insertParagraph(Before)", `${added}.detachFromList()`]);
});

test("an insert before a list item takes the anchor's list, and none from the paragraph before", async () => {
  // The new paragraph is made from the anchor, so it is in the anchor's list at its level, in its style, already.
  const listed = createFakeWord({ paragraphs: [payment(), clause({ list: { id: 7, level: 1, listString: "2.1" } })] });
  const added = applied((await editorFor(listed).apply([insert({ position: "before" })]))[0]).record.pid;
  expect(listed.paragraph(added).list).toMatchObject({ id: 7, level: 1 });
  expect(listed.log.paragraphCalls).toEqual(["a.insertParagraph(Before)"]);

  const plain = createFakeWord({
    paragraphs: [{ pid: "l", text: "First.", list: { level: 0, listString: "1." } }, clause()],
  });
  const plainId = applied((await editorFor(plain).apply([insert({ position: "before" })]))[0]).record.pid;
  expect(plain.paragraph(plainId).list).toBeUndefined();
  expect(plain.log.paragraphCalls).toEqual(["a.insertParagraph(Before)"]);
});

test("inserting after the last paragraph is not placed", async () => {
  const fake = createFakeWord({ paragraphs: [payment(), clause()] });
  expect(await editorFor(fake).apply([insert()])).toEqual([
    { suggestionId: "i1", status: "failed", reason: "not_placed" },
  ]);
  expect(fake.log.writes).toBe(0);
  expect(fake.log.trackingModes).toEqual([]);
});

test.each([
  ["the anchor is", [clause({ tableNestingLevel: 1 }), payment()], "after"],
  ["the next paragraph is", [clause(), { ...payment(), tableNestingLevel: 1 }], "after"],
  ["the previous paragraph is", [{ ...payment(), tableNestingLevel: 1 }, clause()], "before"],
] as const)("inserting next to a table is not placed: %s in one", async (_, paragraphs, position) => {
  const fake = createFakeWord({ paragraphs: [...paragraphs] });
  expect(await editorFor(fake).apply([insert({ position })])).toEqual([
    { suggestionId: "i1", status: "failed", reason: "not_placed" },
  ]);
  expect(fake.log.writes).toBe(0);
});

test("an insert whose text already follows the anchor is a conflict", async () => {
  // The earlier Apply landed but its status was lost: applying again never writes a second copy, even once another
  // paragraph went in between.
  const after = createFakeWord({ paragraphs: [clause(), payment("p0"), { pid: "x", text: NOTICE }, payment()] });
  expect(await editorFor(after).apply([insert()])).toEqual([{ suggestionId: "i1", status: "conflict" }]);
  expect(after.log.writes).toBe(0);
  const before = createFakeWord({ paragraphs: [payment(), { pid: "x", text: NOTICE }, payment("p2"), clause()] });
  expect(await editorFor(before).apply([insert({ position: "before" })])).toEqual([
    { suggestionId: "i1", status: "conflict" },
  ]);
  expect(before.log.writes).toBe(0);
});

test.each(["after", "before"] as const)(
  "two inserts %s one anchor keep their order in one call; applying them again is two conflicts",
  async (position) => {
    const fake = createFakeWord({ paragraphs: position === "after" ? [clause(), payment()] : [payment(), clause()] });
    const editor = editorFor(fake);
    const targets = [insert({ position }), insert({ suggestionId: "i2", position, text: AUDIT })];
    const results = await editor.apply(targets);
    expect(results.map((r) => [r.status, applied(r).verified])).toEqual([
      ["applied", true],
      ["applied", true],
    ]);
    const ids = results.map((r) => applied(r).record.pid);
    expect(fake.pids()).toEqual(position === "after" ? ["a", ...ids, "p1"] : ["p1", ...ids, "a"]);
    // Their statuses were lost: applying them again writes no second copy.
    const writes = fake.log.writes;
    expect(await editor.apply(targets)).toEqual([
      { suggestionId: "i1", status: "conflict" },
      { suggestionId: "i2", status: "conflict" },
    ]);
    expect(fake.log.writes).toBe(writes);
  },
);

test("an insert next to an anchor found by its id goes in even after the anchor changed", async () => {
  // An insert writes over nobody's text, so an edit or a delete of its anchor earlier in the call doesn't stop it.
  const next = { pid: "p1", baseText: PAYMENT };
  for (const first of [edit(), remove()]) {
    const fake = createFakeWord({ paragraphs: [payment(), clause()] });
    const [anchor, inserted] = await editorFor(fake).apply([first, insert(next)]);
    expect([anchor?.status, inserted?.status]).toEqual(["applied", "applied"]);
    expect(applied(inserted).verified).toBe(true);
    expect(fake.pids()).toEqual(["p1", applied(inserted).record.pid, "a"]);
  }
});

test("an insert whose anchor was found again by its text is a conflict once that text changed", async () => {
  // The anchor's id is gone; the edit earlier in the call changes the clause the insert found by its text.
  const fake = createFakeWord({ paragraphs: [payment("p1~r1"), clause()] });
  const results = await editorFor(fake).apply([edit(), insert({ pid: "p1", baseText: PAYMENT })]);
  expect(results.map((r) => [r.suggestionId, r.status])).toEqual([
    ["s1", "applied"],
    ["i1", "conflict"],
  ]);
  expect(fake.pids()).toEqual(["p1~r1", "a"]);
});

test("paragraph targets whose ids are gone are found by their text", async () => {
  const fake = createFakeWord({ paragraphs: [clause({ pid: "a~r1" }), payment("p1~r1")] });
  const [inserted, deleted] = await editorFor(fake).apply([insert({ ordinal: 0 }), remove({ ordinal: 1 })]);
  expect(inserted).toMatchObject({ status: "applied", verified: true });
  expect(fake.pids()).toEqual(["a~r1", applied(inserted).record.pid, "p1~r1"]);
  expect(deleted).toMatchObject({
    status: "applied",
    verified: true,
    record: { kind: "deleteParagraph", pid: "p1~r1" },
  });
});

const LINE_BREAKS = ["\n", "\r", "\v", "\u2028", "\u2029"];

test.each(LINE_BREAKS)("an insert whose text holds a line break is not placed (%j)", async (br) => {
  // Word could split it into two paragraphs while the record names one.
  const fake = createFakeWord({ paragraphs: [clause(), payment()] });
  expect(await editorFor(fake).apply([insert({ text: `First.${br}Second.` })])).toEqual([
    { suggestionId: "i1", status: "failed", reason: "not_placed" },
  ]);
  expect(fake.log.wordRuns).toBe(0);
});

test.each([
  ["an insert whose anchor is locked", [clause({ lockedControl: true }), payment()], insert()],
  ["an insert before a locked next paragraph", [clause(), { ...payment(), lockedControl: true }], insert()],
  ["a delete of a locked paragraph", [clause(), { ...payment(), lockedControl: true }], remove()],
] as const)("%s is blocked", async (_, paragraphs, target) => {
  const fake = createFakeWord({ paragraphs: [...paragraphs] });
  expect(await editorFor(fake).apply([target])).toEqual([
    { suggestionId: target.suggestionId, status: "blocked", reason: "locked" },
  ]);
  expect(fake.log.writes).toBe(0);
});

test("never calls insertParagraph After", async () => {
  // The fake refuses it, so a regression is loud.
  const probe = createFakeWord({ paragraphs: [clause()] });
  await expect(
    probe.run(async (ctx) => {
      ctx.document.body.paragraphs.getFirst().insertParagraph(NOTICE, "After");
      await ctx.sync();
    }),
  ).rejects.toThrow(/not modelled/);

  const fake = createFakeWord({ paragraphs: [clause(), payment()] });
  const [after, before] = await editorFor(fake).apply([
    insert(),
    insert({ suggestionId: "i2", position: "before", text: "Recitals." }),
  ]);
  const ids = [applied(after).record.pid, applied(before).record.pid];
  expect(fake.pids()).toEqual([ids[1], "a", ids[0], "p1"]);
  expect(fake.log.paragraphCalls.filter((call) => call.includes("insertParagraph"))).toEqual([
    "p1.insertParagraph(Before)",
    "a.insertParagraph(Before)",
  ]);
});

test("deletes a paragraph as a tracked deletion", async () => {
  const fake = createFakeWord({ paragraphs: [clause(), payment()], trackingMode: "TrackMineOnly" });
  const [r] = await editorFor(fake).apply([remove({ comment: "Counsel: Schedule 2 sets payment." })]);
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
  expect(fake.pids()).toEqual(["a", "p1"]);
  expect(fake.paragraph("p1")).toMatchObject({ text: PAYMENT, canonical: "" });
  expect(fake.comments()).toMatchObject([{ id: "c1", pid: "p1", text: "Counsel: Schedule 2 sets payment." }]);
  expect(fake.log.paragraphCalls).toEqual(["p1.delete()"]);
  expect(fake.log.trackingModes).toEqual(["TrackAll", "TrackMineOnly"]);
  // Locate, read, write, read back.
  expect(fake.log.syncs).toBe(4);
});

test("a delete whose paragraph changed is a conflict", async () => {
  const fake = createFakeWord({ paragraphs: [clause(), { pid: "p1", text: PAYMENT_45 }] });
  expect(await editorFor(fake).apply([remove()])).toEqual([{ suggestionId: "d1", status: "conflict" }]);
  expect(fake.log.writes).toBe(0);
});

test("a delete Word refuses as read-only is blocked read_only", async () => {
  const fake = createFakeWord({ paragraphs: [clause(), payment()], writeError: "AccessDenied" });
  expect(await editorFor(fake).apply([remove()])).toEqual([
    { suggestionId: "d1", status: "blocked", reason: "read_only" },
  ]);
  expect(fake.paragraph("p1")).toEqual(payment());
  expect(fake.log.trackingModes).toEqual(["TrackAll", "Off"]);
});

test("paragraph targets run alone, after the call's text targets; results keep input order", async () => {
  const fake = createFakeWord({ paragraphs: [clause(), payment(), payment("p2")] });
  const metrics: WordRunMetrics[] = [];
  const results = await editorFor(fake, { metrics }).apply([remove({ pid: "p2" }), insert(), edit()]);
  expect(results.map((r) => [r.suggestionId, r.status])).toEqual([
    ["d1", "applied"],
    ["i1", "applied"],
    ["s1", "applied"],
  ]);
  // The edit's run (5 syncs), then the delete's (4), then the insert's (5).
  expect(metrics.map((m) => m.syncs)).toEqual([5, 4, 5]);
  expect(fake.paragraph("p1").canonical).toBe(PAYMENT_45);
});

test("a failed sync after an insert landed finds the new paragraph next to its anchor", async () => {
  // Syncs: 1 locate, 2 read, 3 the next paragraph's text, 4 write: keeps the insert, then fails.
  const landed = createFakeWord({
    paragraphs: [clause(), payment()],
    trackingMode: "TrackMineOnly",
    failOnSync: 4,
    keepWrites: 1,
  });
  const [r] = await editorFor(landed).apply([insert()]);
  const added = applied(r).record.pid;
  expect(landed.pids()).toEqual(["a", added, "p1"]);
  expect(r).toMatchObject({
    status: "applied",
    verified: false,
    record: { kind: "insertParagraph", preText: "", postText: NOTICE, fingerprints: [{ type: "Added", text: NOTICE }] },
  });
  // Restored in the write's batch, then again by the re-read's first command.
  expect(landed.log.trackingModes).toEqual(["TrackAll", "TrackMineOnly", "TrackMineOnly"]);

  const lost = createFakeWord({ paragraphs: [clause(), payment()], failOnSync: 4, keepWrites: 0 });
  expect(await editorFor(lost).apply([insert()])).toEqual([
    { suggestionId: "i1", status: "failed", reason: "office_error" },
  ]);
  expect(lost.pids()).toEqual(["a", "p1"]);
});

test("a failed sync after a delete landed reports it applied, unverified", async () => {
  // Syncs: 1 locate, 2 read, 3 write: keeps the delete, then fails.
  const landed = createFakeWord({ paragraphs: [clause(), payment()], failOnSync: 3 });
  expect(await editorFor(landed).apply([remove()])).toMatchObject([
    {
      status: "applied",
      verified: false,
      record: { kind: "deleteParagraph", pid: "p1", preText: PAYMENT, postText: "" },
    },
  ]);

  const lost = createFakeWord({ paragraphs: [clause(), payment()], failOnSync: 3, keepWrites: 0 });
  expect(await editorFor(lost).apply([remove()])).toEqual([
    { suggestionId: "d1", status: "failed", reason: "office_error" },
  ]);
  expect(lost.paragraph("p1")).toEqual(payment());
});

test("reject this run removes an inserted paragraph and restores a deleted one", async () => {
  const fake = createFakeWord({ paragraphs: [clause(), payment()] });
  const metrics: WordRunMetrics[] = [];
  const editor = editorFor(fake, { metrics });
  const records = (await editor.apply([insert({ comment: "Counsel: Notify." }), remove()])).map(
    (r) => applied(r).record,
  );
  expect(await editor.rejectRun(records)).toEqual({
    restored: ["i1", "d1"],
    leftAlone: [],
    unverified: [],
    commentsKept: [],
  });
  expect(fake.pids()).toEqual(["a", "p1"]);
  expect(fake.paragraph("p1")).toMatchObject({ text: PAYMENT, canonical: PAYMENT, trackedChanges: [] });
  expect(fake.comments()).toEqual([]);
  // The removed paragraph isn't read in the sync that removes it: that read would fail the sync.
  expect(metrics.map((m) => [m.label, m.ok])).toEqual([
    ["apply", true],
    ["apply", true],
    ["reject", true],
  ]);
});

test("reject this run leaves an inserted paragraph alone when the lawyer replied to its comment", async () => {
  const fake = createFakeWord({ paragraphs: [clause(), payment()] });
  const editor = editorFor(fake);
  const record = applied((await editor.apply([insert({ comment: "Counsel: Notify." })]))[0]).record;
  fake.reply("c1", "Lawyer: agreed.");
  const writes = fake.log.writes;
  // Rejecting the insertion would remove the paragraph, and the comment and its reply with it.
  expect(await editor.rejectRun([record])).toEqual({
    restored: [],
    leftAlone: ["i1"],
    unverified: [],
    commentsKept: ["i1"],
  });
  expect(fake.log.writes).toBe(writes);
  expect(fake.pids()).toEqual(["a", record.pid, "p1"]);
  expect(fake.comments()).toMatchObject([{ id: "c1", replies: ["Lawyer: agreed."] }]);
});

test.each([
  ["with", { comment: "Counsel: Notify." }, ["Counsel: Notify.", "Lawyer: why?"]],
  ["without", {}, ["Lawyer: why?"]],
] as const)(
  "reject this run leaves an inserted paragraph %s Counsel's comment alone when the lawyer commented on it",
  async (_, over, texts) => {
    const fake = createFakeWord({ paragraphs: [clause(), payment()] });
    const editor = editorFor(fake);
    const record = applied((await editor.apply([insert(over)]))[0]).record;
    await fake.run(async (ctx) => {
      const paragraphs = ctx.document.body.paragraphs.load("uniqueLocalId");
      await ctx.sync();
      paragraphs.items.find((p) => p.uniqueLocalId === record.pid)?.getRange("Whole").insertComment("Lawyer: why?");
      await ctx.sync();
    });
    const writes = fake.log.writes;
    // Rejecting the insertion would remove the paragraph, and the lawyer's comment with it.
    expect(await editor.rejectRun([record])).toEqual({
      restored: [],
      leftAlone: ["i1"],
      unverified: [],
      commentsKept: [],
    });
    expect(fake.log.writes).toBe(writes);
    expect(fake.pids()).toEqual(["a", record.pid, "p1"]);
    expect(fake.comments().map((c) => c.text)).toEqual(texts);
  },
);

test("rejectRun finds a paragraph Counsel deleted by its deleted text once its id changed", async () => {
  const fake = createFakeWord({ paragraphs: [clause(), payment()] });
  const editor = editorFor(fake);
  const records = (await editor.apply([remove({ comment: "Counsel: Schedule 2 sets payment." })])).map(
    (r) => applied(r).record,
  );
  // The document is reopened and Word hands the paragraph a new id.
  fake.paragraph("p1").pid = "p1~r1";

  expect(await editor.rejectRun(records)).toEqual({
    restored: ["d1"],
    leftAlone: [],
    unverified: [],
    commentsKept: [],
  });
  expect(fake.paragraph("p1~r1")).toMatchObject({ text: PAYMENT, canonical: PAYMENT, trackedChanges: [] });
  expect(fake.comments()).toEqual([]);
});

test("two paragraphs Counsel deleted with the same text are told apart by the suggestion's ordinal", async () => {
  const fake = createFakeWord({ paragraphs: [clause(), payment("p1"), clause({ pid: "b" }), payment("p2")] });
  const editor = editorFor(fake);
  const [first, second] = (await editor.apply([remove(), remove({ suggestionId: "d2", pid: "p2" })])).map(
    (r) => applied(r).record,
  );
  if (first === undefined || second === undefined) throw new Error("expected two records");
  fake.paragraph("p1").pid = "p1~r1";
  fake.paragraph("p2").pid = "p2~r1";

  // Without an ordinal, both deleted paragraphs read its text: neither is touched.
  const writes = fake.log.writes;
  expect(await editor.rejectRun([first])).toEqual({
    restored: [],
    leftAlone: ["d1"],
    unverified: [],
    commentsKept: [],
  });
  expect(fake.log.writes).toBe(writes);

  expect(await editor.rejectRun([{ ...second, ordinal: 3 }])).toEqual({
    restored: ["d2"],
    leftAlone: [],
    unverified: [],
    commentsKept: [],
  });
  expect(fake.paragraph("p2~r1")).toMatchObject({ canonical: PAYMENT, trackedChanges: [] });
  expect(fake.paragraph("p1~r1").canonical).toBe("");
});

test("on the web a rejected delete that doesn't restore its text is unverified", async () => {
  const fake = createFakeWord({ paragraphs: [clause(), payment()], rejectRestoresText: false });
  const editor = editorFor(fake);
  const records = (await editor.apply([remove()])).map((r) => applied(r).record);
  expect(await editor.rejectRun(records)).toEqual({
    restored: [],
    leftAlone: [],
    unverified: ["d1"],
    commentsKept: [],
  });
  expect(fake.paragraph("p1")).toMatchObject({ canonical: "", trackedChanges: [] });
});

test("a failed reject after an inserted paragraph was removed reports it restored", async () => {
  // Apply takes syncs 1–5. Reject: 6 locate, 7 read, 8 write (removes the paragraph, then fails).
  const fake = createFakeWord({ paragraphs: [clause(), payment()], failOnSync: 8 });
  const metrics: WordRunMetrics[] = [];
  const editor = editorFor(fake, { metrics });
  const records = (await editor.apply([insert()])).map((r) => applied(r).record);
  expect(await editor.rejectRun(records)).toEqual({
    restored: ["i1"],
    leftAlone: [],
    unverified: [],
    commentsKept: [],
  });
  expect(fake.pids()).toEqual(["a", "p1"]);
  expect(metrics.map((m) => [m.label, m.ok])).toEqual([
    ["apply", true],
    ["reject", false],
    ["reject_recover", true],
  ]);
});

/**
 * Word for Mac (16.120), probes: `getText` ends every paragraph's text with its paragraph mark; `detachFromList` fails
 * on a paragraph inserted in the same sync; `attachToList` resets the style to "List Paragraph".
 */
const MAC = { paragraphMark: "\r", macLists: true } as const;

test("on Mac an inserted paragraph is verified, and applying it again is a conflict, not a second copy", async () => {
  const fake = createFakeWord({ paragraphs: [clause(), payment()], ...MAC });
  const editor = editorFor(fake);
  const [r] = await editor.apply([insert()]);
  // The tracked change's text is Word's, mark included, as is what Reject this run matches it against.
  expect(r).toMatchObject({
    status: "applied",
    verified: true,
    record: { postText: NOTICE, fingerprints: [{ type: "Added", text: `${NOTICE}\r` }] },
  });
  const writes = fake.log.writes;
  expect(await editor.apply([insert()])).toEqual([{ suggestionId: "i1", status: "conflict" }]);
  expect(fake.log.writes).toBe(writes);
  expect(fake.pids()).toEqual(["a", applied(r).record.pid, "p1"]);
});

test("on Mac an insert that landed before its sync failed is applied, with a record Reject removes", async () => {
  // Syncs: 1 locate, 2 read, 3 the next paragraph's text, 4 write: keeps the insert, then fails.
  const fake = createFakeWord({ paragraphs: [clause(), payment()], failOnSync: 4, keepWrites: 1, ...MAC });
  const editor = editorFor(fake);
  const [r] = await editor.apply([insert()]);
  expect(r).toMatchObject({
    status: "applied",
    verified: false,
    record: { kind: "insertParagraph", postText: NOTICE },
  });
  expect(await editor.rejectRun([applied(r).record])).toEqual({
    restored: ["i1"],
    leftAlone: [],
    unverified: [],
    commentsKept: [],
  });
  expect(fake.pids()).toEqual(["a", "p1"]);
});

test("on Mac a deleted paragraph is verified, and Reject this run restores it", async () => {
  const fake = createFakeWord({ paragraphs: [clause(), payment()], ...MAC });
  const editor = editorFor(fake);
  const [r] = await editor.apply([remove()]);
  expect(r).toMatchObject({ status: "applied", verified: true, record: { preText: PAYMENT, postText: "" } });
  expect(await editor.rejectRun([applied(r).record])).toEqual({
    restored: ["d1"],
    leftAlone: [],
    unverified: [],
    commentsKept: [],
  });
  expect(fake.paragraph("p1")).toMatchObject({ canonical: PAYMENT, trackedChanges: [] });
});

test("on Mac a text edit is verified, and Reject this run restores it", async () => {
  const fake = createFakeWord({ paragraphs: [payment()], ...MAC });
  const editor = editorFor(fake);
  const [r] = await editor.apply([edit()]);
  expect(r).toMatchObject({ status: "applied", verified: true, record: { preText: PAYMENT, postText: PAYMENT_45 } });
  expect(await editor.rejectRun([applied(r).record])).toEqual({
    restored: ["s1"],
    leftAlone: [],
    unverified: [],
    commentsKept: [],
  });
  expect(fake.paragraph("p1")).toMatchObject({ canonical: PAYMENT, trackedChanges: [] });
});

test("on Mac an insert after 4.2 is styled first, then numbered at 4.2's level", async () => {
  // Probes: the new paragraph doesn't take on the "5." heading's list; attachToList makes it "List Paragraph"; and
  // setting a style after that takes it out of the list again, so the style goes first.
  const heading: FakeParagraph = {
    pid: "h",
    text: "Fees and Payment",
    styleBuiltIn: "Heading1",
    style: "Heading 1",
    list: { id: 7, level: 0, listString: "5." },
  };
  const fake = createFakeWord({
    paragraphs: [clause({ list: { id: 7, level: 1, listString: "4.2" } }), heading],
    ...MAC,
  });
  const [r] = await editorFor(fake).apply([insert()]);
  // Its style is "List Paragraph" only because it joined the list: still verified. The object insertParagraph
  // returned reads isListItem true and a null list item, in a list or not, so it is laid out and read back through
  // one found by its id.
  expect(r).toMatchObject({ status: "applied", verified: true });
  const added = applied(r).record.pid;
  expect(fake.paragraph(added)).toMatchObject({
    list: { id: 7, level: 1 },
    styleBuiltIn: "ListParagraph",
    style: "List Paragraph",
  });
  expect(fake.log.paragraphCalls).toEqual([
    "h.insertParagraph(Before)",
    `${added}.styleBuiltIn = Normal`,
    `${added}.attachToList(7, 1)`,
  ]);
});

test("a new paragraph whose own object misreads its list is placed from a fresh read", async () => {
  // It took on the next item's list, a level up, but the object insertParagraph returned reads its list item as a
  // null object (as on Mac, probe A). Decided from that object, it would be attached though it is a list item.
  const fake = createFakeWord({
    paragraphs: [
      clause({ list: { id: 7, level: 1, listString: "2.1" } }),
      { pid: "n", text: "Next.", list: { id: 7, level: 0, listString: "3." } },
    ],
    staleInsertedParagraph: true,
  });
  const [r] = await editorFor(fake).apply([insert()]);
  expect(r).toMatchObject({ status: "applied", verified: true });
  const added = applied(r).record.pid;
  expect(fake.paragraph(added).list).toMatchObject({ id: 7, level: 1 });
  // The level is written through the fresh object: through the stale one Word doesn't find the list item.
  expect(fake.log.paragraphCalls).toEqual(["n.insertParagraph(Before)", `${added}.listItem.level = 1`]);
});

test.each([
  ["in another list", { id: 9, level: 0, listString: "a." }, ["detachFromList()", "attachToList(7, 1)"]],
  ["in no list", undefined, ["attachToList(7, 1)"]],
] as const)("an insert after a list item is styled, then put in its list: the next paragraph is %s", async (
  _,
  list,
  listCalls,
) => {
  const next: FakeParagraph = { pid: "n", text: "Next.", styleBuiltIn: "ListParagraph", style: "List Paragraph" };
  const fake = createFakeWord({
    paragraphs: [clause({ list: { id: 7, level: 1, listString: "2.1" } }), { ...next, ...(list ? { list } : {}) }],
  });
  const [r] = await editorFor(fake).apply([insert()]);
  expect(r).toMatchObject({ status: "applied", verified: true });
  const added = applied(r).record.pid;
  expect(fake.paragraph(added)).toMatchObject({ styleBuiltIn: "Normal", style: "Normal", list: { id: 7, level: 1 } });
  // Leaving a list is a sync of its own; nothing is styled after a list call.
  expect(fake.log.paragraphCalls).toEqual([
    "n.insertParagraph(Before)",
    ...["styleBuiltIn = Normal", ...listCalls].map((call) => `${added}.${call}`),
  ]);
});

test.each([
  ["level", { ignoreListLevels: true }, clause({ list: { id: 7, level: 1, listString: "2.1" } })],
  ["style", { ignoreStyles: true }, clause({ styleBuiltIn: "Other", style: "Clause Body" })],
] as const)("an insert Word didn't give the anchor's %s is applied, unverified", async (_, init, anchor) => {
  // Word took every write, but the read-back shows the new paragraph isn't laid out as the anchor.
  const fake = createFakeWord({ paragraphs: [anchor, payment()], ...init });
  const [r] = await editorFor(fake).apply([insert()]);
  expect(r).toMatchObject({ status: "applied", verified: false, record: { postText: NOTICE } });
});

test("an insert whose list Word won't change stays applied, unverified, with its comment; Reject removes it", async () => {
  // The new paragraph takes on the next paragraph's list, which the anchor isn't in, and Word refuses to detach it.
  const fake = createFakeWord({
    paragraphs: [clause(), { pid: "l", text: "First.", list: { level: 0, listString: "1." } }],
    failDetachFromList: true,
  });
  const metrics: WordRunMetrics[] = [];
  const editor = editorFor(fake, { metrics });
  const [r] = await editor.apply([insert({ comment: "Counsel: Notify." })]);
  const added = applied(r).record.pid;
  expect(r).toMatchObject({
    status: "applied",
    verified: false,
    record: { kind: "insertParagraph", postText: NOTICE, commentIds: ["c1"] },
  });
  expect(fake.pids()).toEqual(["a", added, "l"]);
  expect(fake.log.trackingModes).toEqual(["TrackAll", "Off"]);
  // Nothing is retried: the insert's own Word.run reads it back.
  expect(metrics.map((m) => [m.label, m.ok])).toEqual([["apply", true]]);

  expect(await editor.rejectRun([applied(r).record])).toEqual({
    restored: ["i1"],
    leftAlone: [],
    unverified: [],
    commentsKept: [],
  });
  expect(fake.pids()).toEqual(["a", "l"]);
  expect(fake.comments()).toEqual([]);
});

/**
 * Word for Mac (16.120): once a paragraph insertion is tracked earlier in the body, a wholly deleted paragraph's own
 * getTrackedChanges() leaves out its deletion, while Body.getTrackedChanges() lists it.
 */
const MAC_DELETION = { type: "Deleted", text: `${PAYMENT}\r` } as const;

test("on Mac a paragraph deleted after an insert records its deletion from the body's changes inside it", async () => {
  // Two paragraphs read the same text: each record counts only the deletion inside its own paragraph.
  const fake = createFakeWord({ paragraphs: [clause(), payment("p0"), payment()], ...MAC });
  const targets = [insert(), remove({ suggestionId: "d0", pid: "p0" }), remove()];
  const [, first, second] = await editorFor(fake).apply(targets);
  for (const [r, pid] of [[first, "p0"], [second, "p1"]] as const) {
    expect(r).toMatchObject({
      status: "applied",
      verified: true,
      record: { pid, fingerprints: [MAC_DELETION], keyCounts: { [`Deleted:${PAYMENT}\r`]: 1 } },
    });
  }
});

test("on Mac Reject this run claims a deleted paragraph's deletion from the body's changes inside it", async () => {
  const fake = createFakeWord({ paragraphs: [clause(), payment("p0"), payment()], ...MAC });
  const editor = editorFor(fake);
  const targets = [insert(), remove({ suggestionId: "d0", pid: "p0" }), remove()];
  const records = (await editor.apply(targets)).map((r) => applied(r).record);
  expect(await editor.rejectRun(records)).toEqual({
    restored: ["i1", "d0", "d1"],
    leftAlone: [],
    unverified: [],
    commentsKept: [],
  });
  expect(fake.pids()).toEqual(["a", "p0", "p1"]);
  for (const pid of ["p0", "p1"]) expect(fake.paragraph(pid)).toMatchObject({ canonical: PAYMENT, trackedChanges: [] });
});

test("on Mac Reject this run restores a paragraph whose delete was saved without fingerprints", async () => {
  // Saved before this fix: the record holds no fingerprints. The paragraph reads "" and, with its deletions, the
  // record's text, so the deletion inside it whose text that is (with the paragraph mark) is claimed.
  const fake = createFakeWord({ paragraphs: [clause(), payment()], ...MAC });
  const editor = editorFor(fake);
  const [inserted, deleted] = (await editor.apply([insert(), remove()])).map((r) => applied(r).record);
  if (inserted === undefined || deleted === undefined) throw new Error("expected two records");
  const saved = { ...deleted, fingerprints: [], keyCounts: {} };
  expect(await editor.rejectRun([inserted, saved])).toEqual({
    restored: ["i1", "d1"],
    leftAlone: [],
    unverified: [],
    commentsKept: [],
  });
  expect(fake.paragraph("p1")).toMatchObject({ canonical: PAYMENT, trackedChanges: [] });

  // One whose paragraph doesn't read its text, with deletions, is left alone.
  const other = createFakeWord({ paragraphs: [clause(), payment()], ...MAC });
  const otherEditor = editorFor(other);
  const [, gone] = (await otherEditor.apply([insert(), remove()])).map((r) => applied(r).record);
  if (gone === undefined) throw new Error("expected a record");
  const writes = other.log.writes;
  expect(
    await otherEditor.rejectRun([{ ...gone, preText: PAYMENT_45, fingerprints: [], keyCounts: {} }]),
  ).toEqual({ restored: [], leftAlone: ["d1"], unverified: [], commentsKept: [] });
  expect(other.log.writes).toBe(writes);
});

test("on Mac a delete that landed before its sync failed records its deletion from the body", async () => {
  // The insert takes syncs 1–5. The delete: 6 locate, 7 read, 8 write (keeps the delete, then fails).
  const fake = createFakeWord({ paragraphs: [clause(), payment()], failOnSync: 8, ...MAC });
  const [, r] = await editorFor(fake).apply([insert(), remove()]);
  expect(r).toMatchObject({ status: "applied", verified: false, record: { fingerprints: [MAC_DELETION] } });
});

test("on Mac a failed reject re-reads a deleted paragraph's deletion through the body", async () => {
  // Nothing is rejected before the sync fails, so Reject this run fails: the deletion is still in the body, though
  // the paragraph's own list leaves it out.
  const init: FakeWordInit = { paragraphs: [clause(), payment()], keepWrites: 0, ...MAC };
  const fake = createFakeWord(init);
  const editor = editorFor(fake);
  const records = (await editor.apply([insert(), remove()])).map((r) => applied(r).record);
  // Reject: 1 locate, 2 read, 3 the body's changes, 4 their places, 5 write.
  init.failOnSync = fake.log.syncs + 5;
  await expect(editor.rejectRun(records)).rejects.toMatchObject({ kind: "office" });
  expect(fake.pids()).toEqual(["a", records[0]?.pid, "p1"]);
  expect(fake.paragraph("p1")).toMatchObject({ canonical: "", trackedChanges: [MAC_DELETION] });
});

test("a deleted paragraph's earlier change is never Counsel's, even when its own list holds none", async () => {
  // Wider than seen on Mac: with an insertion above it, the paragraph's own list leaves out every change, so the
  // co-author's insertion in it is missing before the delete too. Only the deletion reading its text is Counsel's.
  const coAuthor = { type: "Added", text: "(30)" } as const;
  const fake = createFakeWord({
    paragraphs: [clause(), { ...payment(), trackedChanges: [coAuthor] }],
    ...MAC,
    omitAllParagraphChanges: true,
  });
  const editor = editorFor(fake);
  const records = (await editor.apply([insert(), remove()])).map((r) => applied(r).record);
  expect(records[1]).toMatchObject({ fingerprints: [MAC_DELETION], keyCounts: { [`Deleted:${PAYMENT}\r`]: 1 } });
  expect(await editor.rejectRun(records)).toEqual({
    restored: ["i1", "d1"],
    leftAlone: [],
    unverified: [],
    commentsKept: [],
  });
  expect(fake.paragraph("p1")).toMatchObject({ canonical: PAYMENT, trackedChanges: [coAuthor] });
});

test.each([
  // The insert takes syncs 1–5. The delete: 6 locate, 7 read, 8 write, 9 read back, 10 the body's changes, 11 their
  // places.
  ["its read-back", 10, ["apply", "apply"]],
  // The delete's write sync fails after it landed (8); the re-read: 9 locate, 10 read, 11 the body's changes.
  ["the re-read after its write failed", [8, 11], ["apply", "apply", "apply_recover"]],
] as const)("on Mac a delete that landed keeps its record when reading the body fails in %s", async (
  _,
  failOnSync,
  runs,
) => {
  const fake = createFakeWord({ paragraphs: [clause(), payment()], failOnSync: [failOnSync].flat(), ...MAC });
  const metrics: WordRunMetrics[] = [];
  const editor = editorFor(fake, { metrics });
  const results = await editor.apply([insert(), remove()]);
  expect(results[1]).toMatchObject({
    status: "applied",
    verified: false,
    record: { kind: "deleteParagraph", pid: "p1" },
  });
  expect(metrics.map((m) => m.label)).toEqual(runs);
  // Its record holds no fingerprints, and Reject this run still finds the deletion in the paragraph.
  expect(await editor.rejectRun(results.map((r) => applied(r).record))).toEqual({
    restored: ["i1", "d1"],
    leftAlone: [],
    unverified: [],
    commentsKept: [],
  });
});

/** A deletion already tracked in the paragraph before Counsel's delete, as in a redlined contract. */
const EARLIER_DELETION = { type: "Deleted", text: "old " } as const;

test("on Mac a paragraph that held a tracked deletion records only the delete's own one through the body", async () => {
  // The earlier deletion is inside the paragraph but not in its text: only the deletion the delete made must read
  // as the paragraph's text.
  const fake = createFakeWord({ paragraphs: [clause(), { ...payment(), trackedChanges: [EARLIER_DELETION] }], ...MAC });
  const editor = editorFor(fake);
  const results = await editor.apply([insert(), remove()]);
  expect(results[1]).toMatchObject({
    status: "applied",
    verified: true,
    record: { fingerprints: [MAC_DELETION], keyCounts: { [`Deleted:${PAYMENT}\r`]: 1 } },
  });
  expect(await editor.rejectRun(results.map((r) => applied(r).record))).toEqual({
    restored: ["i1", "d1"],
    leftAlone: [],
    unverified: [],
    commentsKept: [],
  });
  expect(fake.paragraph("p1")).toMatchObject({ canonical: PAYMENT, trackedChanges: [EARLIER_DELETION] });
});

test("a delete whose deletion can't be told apart through the body is applied, unverified", async () => {
  // With every change left out of the paragraph's own list (wider than seen on Mac), its earlier deletion looks new
  // too, so the new deletions don't read as its text: nothing is recorded as Counsel's, and the row says to check.
  const fake = createFakeWord({
    paragraphs: [clause(), { ...payment(), trackedChanges: [EARLIER_DELETION] }],
    ...MAC,
    omitAllParagraphChanges: true,
  });
  const [, r] = await editorFor(fake).apply([insert(), remove()]);
  expect(r).toMatchObject({
    status: "applied",
    verified: false,
    record: { kind: "deleteParagraph", fingerprints: [] },
  });
});
