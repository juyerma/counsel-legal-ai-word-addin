import type { TextOp } from "@counsel/shared";
import { expect, test } from "vitest";
import type { Capabilities } from "../src/capabilities";
import { WriteQueue } from "../src/queue/writeQueue";
import type { ApplyResult, ApplyTarget } from "../src/word/editor/editorPort";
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
const FINGERPRINTS = [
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

test("an unknown pid is a conflict", async () => {
  const fake = createFakeWord({ paragraphs: [payment()] });
  expect(await editorFor(fake).apply([edit({ pid: "gone" })])).toEqual([{ suggestionId: "s1", status: "conflict" }]);
  expect(fake.log.writes).toBe(0);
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
      suggestionId: "s1",
      pid: "p1",
      fingerprints: [
        { type: "Deleted", text: "30" },
        { type: "Added", text: "45" },
      ],
      commentIds: [],
      preText: PAYMENT,
      postText: "Customer shall pay each invoice within thirty (45) days of receipt.",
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
