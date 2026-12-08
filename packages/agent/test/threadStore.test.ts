import { randomUUID } from "node:crypto";
import fs from "node:fs";
import path from "node:path";
import { fileURLToPath } from "node:url";
import type { AppliedRecord, Suggestion, SuggestionStatusUpdate, ThreadRunRecord } from "@counsel/shared";
import { afterEach, beforeEach, expect, test, vi } from "vitest";
import { createThreadStore } from "../src/threads/threadStore";

const testDir = path.dirname(fileURLToPath(import.meta.url));
const UUID = /^[0-9a-f]{8}-[0-9a-f]{4}-4[0-9a-f]{3}-[89ab][0-9a-f]{3}-[0-9a-f]{12}$/;

let root = "";
let dir = "";

beforeEach(() => {
  root = fs.mkdtempSync(path.join(testDir, ".tmp-threads-"));
  dir = path.join(root, "threads");
});

afterEach(() => {
  fs.rmSync(root, { recursive: true, force: true });
});

/** A store over `dir` whose clock reads `clock.at` (an ISO time), with its `log.warn` spy. */
function makeStore() {
  const clock = { at: "2026-12-06T10:00:00.000Z" };
  const warn = vi.fn();
  const store = createThreadStore({ dir, log: { warn }, now: () => new Date(clock.at) });
  return { store, warn, clock };
}

const baseText = "Pay within thirty (30) days.";

function suggestion(runId: string, index: number): Suggestion {
  return {
    id: `${runId}-s${index}`,
    runId,
    kind: "edit",
    title: "Net 45",
    risk: "low",
    riskTags: [],
    pid: `p${index}`,
    ordinal: index,
    quote: "thirty (30)",
    baseText,
    ops: [{ start: 11, end: 17, insert: "forty-five" }],
  };
}

function runRecord(runId: string, extra: Partial<ThreadRunRecord> = {}): ThreadRunRecord {
  return {
    runId,
    startedAt: "2026-12-06T10:00:00.000Z",
    prompt: "Conform this to the term sheet",
    sources: [],
    status: "running",
    steps: [],
    answer: "",
    citations: [],
    questions: [],
    suggestions: [],
    ...extra,
  };
}

const record: AppliedRecord = {
  kind: "text",
  suggestionId: "r1-s1",
  pid: "p1",
  fingerprints: [
    { type: "Deleted", text: "thirty (30)" },
    { type: "Added", text: "forty-five" },
  ],
  commentIds: [],
  preText: baseText,
  postText: "Pay within forty-five days.",
  keyCounts: { "Deleted:thirty (30)": 1, "Added:forty-five": 1 },
};

const fileOf = (id: string): string => path.join(dir, `${id}.json`);

test("create then get round-trips a thread", async () => {
  const { store } = makeStore();
  const thread = await store.create({ docKey: "doc-1", matterId: "northwind", title: "Term Sheet Conformer" });

  expect(thread).toStrictEqual({
    version: 1,
    id: expect.stringMatching(UUID) as string,
    docKey: "doc-1",
    title: "Term Sheet Conformer",
    matterId: "northwind",
    createdAt: "2026-12-06T10:00:00.000Z",
    updatedAt: "2026-12-06T10:00:00.000Z",
    runs: [],
  });
  expect(await store.get(thread.id)).toStrictEqual(thread);
  expect(JSON.parse(fs.readFileSync(fileOf(thread.id), "utf8"))).toStrictEqual(thread);
  expect(fs.statSync(dir).mode & 0o777).toBe(0o700);
  expect(fs.statSync(fileOf(thread.id)).mode & 0o777).toBe(0o600);
  expect(fs.readdirSync(dir)).toEqual([`${thread.id}.json`]);

  const bare = await store.create({ title: "Untitled thread" });
  expect(bare).not.toHaveProperty("docKey");
  expect(bare).not.toHaveProperty("matterId");
  expect(bare.id).not.toBe(thread.id);

  const reopened = createThreadStore({ dir, log: { warn: vi.fn() } });
  expect(await reopened.get(thread.id)).toStrictEqual(thread);
  expect(await reopened.get(randomUUID())).toBeUndefined();
});

test("addRun, updateRun and updateSuggestion persist and bump updatedAt", async () => {
  const { store, clock } = makeStore();
  const thread = await store.create({ docKey: "doc-1", title: "Term Sheet Conformer" });
  const pending = { suggestion: suggestion("r1", 1), status: "pending" as const };
  const run = runRecord("r1", { agentId: "term-sheet-conformer", suggestions: [pending] });

  clock.at = "2026-12-06T10:01:00.000Z";
  expect(await store.addRun(thread.id, run)).toBe(true);
  expect(await store.get(thread.id)).toStrictEqual({ ...thread, updatedAt: clock.at, runs: [run] });

  clock.at = "2026-12-06T10:02:00.000Z";
  const complete = (saved: ThreadRunRecord): ThreadRunRecord => ({ ...saved, status: "completed", answer: "Done." });
  expect(await store.updateRun(thread.id, "r1", complete)).toBe(true);
  const completed = complete(run);
  expect(await store.get(thread.id)).toStrictEqual({ ...thread, updatedAt: clock.at, runs: [completed] });

  clock.at = "2026-12-06T10:03:00.000Z";
  const { ops } = pending.suggestion;
  const applied: SuggestionStatusUpdate = { status: "applied", verified: true, record, appliedOps: ops };
  expect(await store.updateSuggestion(thread.id, "r1-s1", applied)).toBe("ok");
  expect(await store.get(thread.id)).toStrictEqual({
    ...thread,
    updatedAt: clock.at,
    runs: [{ ...completed, suggestions: [{ suggestion: pending.suggestion, ...applied }] }],
  });

  // An update is the suggestion's whole saved view: what it leaves out is no longer saved.
  clock.at = "2026-12-06T10:04:00.000Z";
  expect(await store.updateSuggestion(thread.id, "r1-s1", { status: "rejected" })).toBe("ok");
  expect((await store.get(thread.id))?.runs[0]?.suggestions).toStrictEqual([
    { suggestion: pending.suggestion, status: "rejected" },
  ]);

  // Nothing found, nothing written: updatedAt stays.
  clock.at = "2026-12-06T10:05:00.000Z";
  expect(await store.updateRun(thread.id, "r-missing", (saved) => saved)).toBe(false);
  expect(await store.updateRun(randomUUID(), "r1", (saved) => saved)).toBe(false);
  expect(await store.addRun(randomUUID(), run)).toBe(false);
  expect((await store.get(thread.id))?.updatedAt).toBe("2026-12-06T10:04:00.000Z");
});

test("updateSuggestion reports a missing thread or suggestion", async () => {
  const { store } = makeStore();
  const thread = await store.create({ title: "t" });
  const pending = { suggestion: suggestion("r1", 1), status: "pending" as const };
  await store.addRun(thread.id, runRecord("r1", { suggestions: [pending] }));
  const before = fs.readFileSync(fileOf(thread.id), "utf8");

  expect(await store.updateSuggestion(randomUUID(), "r1-s1", { status: "applied" })).toBe("thread_not_found");
  expect(await store.updateSuggestion(thread.id, "r1-s9", { status: "applied" })).toBe("suggestion_not_found");
  expect(fs.readFileSync(fileOf(thread.id), "utf8")).toBe(before);
  expect(fs.readdirSync(dir)).toEqual([`${thread.id}.json`]);
});

test("list sorts by updatedAt and filters by docKey and agentId", async () => {
  const { store, clock } = makeStore();
  expect(await store.list()).toEqual([]);

  const a = await store.create({ docKey: "doc-1", title: "A" });
  clock.at = "2026-12-06T10:01:00.000Z";
  const b = await store.create({ docKey: "doc-2", title: "B" });
  clock.at = "2026-12-06T10:02:00.000Z";
  const c = await store.create({ docKey: "doc-1", title: "C" });
  clock.at = "2026-12-06T10:03:00.000Z";
  await store.addRun(a.id, runRecord("ra", { agentId: "term-sheet-conformer", answer: "Long answer." }));
  clock.at = "2026-12-06T10:04:00.000Z";
  await store.addRun(b.id, runRecord("rb", { agentId: "document-review" }));

  expect((await store.list()).map((thread) => thread.id)).toEqual([b.id, a.id, c.id]);
  expect((await store.list({ docKey: "doc-1" })).map((thread) => thread.id)).toEqual([a.id, c.id]);
  expect(await store.list({ agentId: "term-sheet-conformer" })).toStrictEqual([
    {
      id: a.id,
      docKey: "doc-1",
      title: "A",
      createdAt: "2026-12-06T10:00:00.000Z",
      updatedAt: "2026-12-06T10:03:00.000Z",
      runs: [
        { runId: "ra", agentId: "term-sheet-conformer", startedAt: "2026-12-06T10:00:00.000Z", status: "running" },
      ],
    },
  ]);
  expect(await store.list({ docKey: "doc-2", agentId: "term-sheet-conformer" })).toEqual([]);
  expect(await store.list({ docKey: "doc-3" })).toEqual([]);
});

test("list returns at most the 100 most recently updated threads", async () => {
  const { store, clock } = makeStore();
  const ids: string[] = [];
  for (let minute = 0; minute < 101; minute += 1) {
    clock.at = new Date(Date.UTC(2026, 11, 6, 10, minute)).toISOString();
    ids.push((await store.create({ title: `T${minute}` })).id);
  }

  const listed = await store.list();
  expect(listed).toHaveLength(100);
  expect(listed.map((thread) => thread.id)).toEqual(ids.slice(1).reverse());
});

test("delete removes the file", async () => {
  const { store } = makeStore();
  const thread = await store.create({ title: "t" });
  const kept = await store.create({ title: "kept" });

  expect(await store.delete(thread.id)).toBe(true);
  expect(fs.existsSync(fileOf(thread.id))).toBe(false);
  expect(await store.get(thread.id)).toBeUndefined();
  expect(await store.delete(thread.id)).toBe(false);
  // A write after the delete doesn't bring the thread back.
  expect(await store.addRun(thread.id, runRecord("r1"))).toBe(false);
  expect(fs.readdirSync(dir)).toEqual([`${kept.id}.json`]);
});

test("a corrupt file is skipped by list and logged by name only", async () => {
  const { store, warn } = makeStore();
  const good = await store.create({ title: "Good" });
  const broken = randomUUID();
  const brokenText = '{"title": "Confidential merger terms", "runs": [';
  fs.writeFileSync(fileOf(broken), brokenText);
  const invalid = randomUUID();
  fs.writeFileSync(fileOf(invalid), JSON.stringify({ id: invalid, title: "Confidential merger terms" }));
  // Neither a leftover temporary file nor a stray file is a thread.
  fs.writeFileSync(path.join(dir, `${randomUUID()}.json.tmp`), "{");
  fs.writeFileSync(path.join(dir, "notes.json"), "{}");

  expect((await store.list()).map((thread) => thread.id)).toEqual([good.id]);
  expect(warn).toHaveBeenCalledTimes(2);
  expect(warn).toHaveBeenCalledWith({ file: `${broken}.json` }, expect.any(String));
  expect(warn).toHaveBeenCalledWith({ file: `${invalid}.json` }, expect.any(String));
  expect(JSON.stringify(warn.mock.calls)).not.toMatch(/Confidential|merger/);

  warn.mockClear();
  expect(await store.get(broken)).toBeUndefined();
  expect(warn).toHaveBeenCalledExactlyOnceWith({ file: `${broken}.json` }, expect.any(String));
  // A corrupt thread is left as it is, not overwritten.
  expect(await store.addRun(broken, runRecord("r1"))).toBe(false);
  expect(fs.readFileSync(fileOf(broken), "utf8")).toBe(brokenText);
});

test("thread files are written with version 1 and old files still load", async () => {
  const { store, clock, warn } = makeStore();
  const thread = await store.create({ title: "t" });
  expect(JSON.parse(fs.readFileSync(fileOf(thread.id), "utf8"))).toMatchObject({ version: 1 });

  const { version, ...unversioned } = { ...thread, id: randomUUID() };
  expect(version).toBe(1);
  fs.writeFileSync(fileOf(unversioned.id), JSON.stringify(unversioned));
  expect(await store.get(unversioned.id)).toStrictEqual({ ...unversioned, version: 1 });
  expect((await store.list()).map((listed) => listed.id).sort()).toEqual([thread.id, unversioned.id].sort());

  clock.at = "2026-12-06T10:01:00.000Z";
  expect(await store.addRun(unversioned.id, runRecord("r1"))).toBe(true);
  expect(JSON.parse(fs.readFileSync(fileOf(unversioned.id), "utf8"))).toStrictEqual({
    ...unversioned,
    version: 1,
    updatedAt: clock.at,
    runs: [runRecord("r1")],
  });

  // A version this service doesn't know is never read as one it does.
  const future = { ...thread, id: randomUUID(), version: 2 };
  fs.writeFileSync(fileOf(future.id), JSON.stringify(future));
  expect(await store.get(future.id)).toBeUndefined();
  expect(warn).toHaveBeenCalledExactlyOnceWith({ file: `${future.id}.json` }, expect.any(String));
});

test("ids that aren't UUIDs are not found and never become paths", async () => {
  const { store } = makeStore();
  const thread = await store.create({ title: "t" });
  const outside = path.join(root, "x.json");
  fs.writeFileSync(outside, JSON.stringify(thread));

  for (const id of ["../x", "x", "", `${thread.id}/../../x`, `../threads/${thread.id}`, `${thread.id}.json`]) {
    expect(await store.get(id)).toBeUndefined();
    expect(await store.delete(id)).toBe(false);
    expect(await store.addRun(id, runRecord("r1"))).toBe(false);
    expect(await store.updateRun(id, "r1", (run) => run)).toBe(false);
    expect(await store.updateSuggestion(id, "r1-s1", { status: "applied" })).toBe("thread_not_found");
  }

  expect(fs.readFileSync(outside, "utf8")).toBe(JSON.stringify(thread));
  expect(fs.readdirSync(root).sort()).toEqual(["threads", "x.json"]);
  expect(fs.readdirSync(dir)).toEqual([`${thread.id}.json`]);
  expect(await store.get(thread.id)).toStrictEqual(thread);
});

test("concurrent updates to one thread all land", async () => {
  const { store } = makeStore();
  const thread = await store.create({ title: "t" });
  const saved = Array.from({ length: 10 }, (_, index) => ({
    suggestion: suggestion("r1", index),
    status: "pending" as const,
  }));
  await store.addRun(thread.id, runRecord("r1", { suggestions: saved }));

  const results = await Promise.all([
    ...saved.map((_, index) =>
      store.updateSuggestion(thread.id, `r1-s${index}`, { status: "discarded", messageKey: `key-${index}` }),
    ),
    ...saved.map(() => store.updateRun(thread.id, "r1", (run) => ({ ...run, answer: `${run.answer}.` }))),
  ]);

  expect(results).toEqual([...saved.map(() => "ok"), ...saved.map(() => true)]);
  const run = (await store.get(thread.id))?.runs[0];
  expect(run?.suggestions.map(({ status, messageKey }) => ({ status, messageKey }))).toEqual(
    saved.map((_, index) => ({ status: "discarded", messageKey: `key-${index}` })),
  );
  expect(run?.answer).toBe("..........");
  expect(fs.readdirSync(dir)).toEqual([`${thread.id}.json`]);
});
