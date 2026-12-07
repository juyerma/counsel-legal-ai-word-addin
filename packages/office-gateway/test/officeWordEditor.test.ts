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
import { createFakeWord, type FakeParagraph, type FakeWord } from "./helpers/fakeWord";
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
