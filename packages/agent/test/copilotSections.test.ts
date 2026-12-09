import fs from "node:fs/promises";
import path from "node:path";
import { fileURLToPath } from "node:url";
import type { ApiErrorCode, RunEvent, SnapshotParagraph, WordSnapshot } from "@counsel/shared";
import { afterEach, beforeEach, describe, expect, test, vi } from "vitest";
import { createMemoryStore } from "../src/auth/secretStore";
import { createCopilotRunner } from "../src/runner/copilot/copilotRunner";
import { createRunRoot } from "../src/runner/copilot/lockdown";
import { planSections, type Section } from "../src/runner/copilot/sections";
import { fakeCopilotSdk, type FakeCopilot, type FakeSession } from "./helpers/fakeCopilotSdk";
import { fakeOAuth, LOGIN, testAuth, tokens } from "./helpers/githubAuth";
import { answerOf, harness, ofType, shapeOf, type Harness } from "./helpers/runHarness";
import { paragraph, snapshotOf } from "./helpers/snapshots";
import { until } from "./helpers/until";

// Each run root is made as the runner makes it, unless a test says otherwise.
vi.mock(import("../src/runner/copilot/lockdown"), async (importOriginal) => {
  const lockdown = await importOriginal();
  return { ...lockdown, createRunRoot: vi.fn(lockdown.createRunRoot) };
});

const testDir = path.dirname(fileURLToPath(import.meta.url));

const TOKEN = "ghu_counsel-test-token";
const LEGAL_CORE = "You are Counsel, a careful legal assistant.";
const PROMPT = "Review this agreement.";
const OUT_OF_TIME = "Counsel read as much as it could. Select a section to go further.";
const BUSY = "Copilot is busy right now. Try again in a minute.";
const NO_QUESTIONS = {
  ok: false,
  reason: "questions_unavailable",
  hint: "Decide without asking, and say what you assumed.",
};

let parent: string;

beforeEach(async () => {
  parent = await fs.mkdtemp(path.join(testDir, ".tmp-sections-"));
});

afterEach(async () => {
  vi.useRealTimers();
  vi.mocked(createRunRoot).mockReset();
  await fs.rm(parent, { recursive: true, force: true });
});

/** Only timers are faked: files and I/O stay real. */
const FAKE_CLOCK: Parameters<typeof vi.useFakeTimers>[0] = { toFake: ["setTimeout", "clearTimeout"] };

/** Runs the fake clock a second at a time until `running` settles. */
async function withClock(running: Promise<void>): Promise<void> {
  let settled = false;
  void running.then(
    () => (settled = true),
    () => (settled = true),
  );
  for (let second = 0; second < 600 && !settled; second += 1) {
    await vi.advanceTimersByTimeAsync(1_000);
    await new Promise((resolve) => setImmediate(resolve));
  }
  await running;
}

function runnerOn(fake: FakeCopilot, deps: Partial<Parameters<typeof createCopilotRunner>[0]> = {}) {
  return createCopilotRunner({
    sdk: fake.sdk,
    auth: testAuth({ envToken: TOKEN }),
    legalCore: LEGAL_CORE,
    tmpParent: parent,
    timeoutMs: 60_000,
    ...deps,
  });
}

/** Paragraph `n` of article `article`: 15 words. */
const bodyText = (article: number, n: number): string =>
  `Clause ${article} paragraph ${n} sets out what the parties agreed about this matter in full detail.`;

/** `articles` articles, each a level-1 heading ("Article n", pid `a{n}`) and `size - 1` paragraphs (`a{n}-{i}`). */
function longDocument(articles: number, size = 100): WordSnapshot {
  const paragraphs = Array.from({ length: articles }, (_, a) => [
    { pid: `a${a + 1}`, text: `Article ${a + 1}`, headingLevel: 1 },
    ...Array.from({ length: size - 1 }, (_, i) => ({ pid: `a${a + 1}-${i + 1}`, text: bodyText(a + 1, i + 1) })),
  ]).flat();
  return snapshotOf(paragraphs.map(({ pid, text, ...extra }, ordinal) => paragraph(pid, ordinal, text, extra)));
}

const promptOf = (session: FakeSession): string => {
  const message = session.options.systemMessage;
  return message !== undefined && "content" in message ? String(message.content) : "";
};

/** The section a session reviews, from its prompt; undefined for the coverage pass. */
const sectionOf = (session: FakeSession): number | undefined => {
  const index = /You are reviewing section (\d+) of/.exec(promptOf(session))?.[1];
  return index === undefined ? undefined : Number(index);
};

const count = (calls: readonly string[], call: string): number => calls.filter((made) => made === call).length;

/** The most runtimes the run had up at once: each is up from its start to its stop. */
function mostRuntimesAtOnce(calls: readonly string[]): number {
  let up = 0;
  let most = 0;
  for (const call of calls) {
    if (call === "start") up += 1;
    if (call === "stop") up -= 1;
    most = Math.max(most, up);
  }
  return most;
}

function deferred(): { promise: Promise<void>; resolve: () => void } {
  let resolve: () => void = () => undefined;
  const promise = new Promise<void>((done) => (resolve = done));
  return { promise, resolve };
}

/** Resolves when the run emits each of `shapes` (see `shapeOf`), whatever the order; `onEvent` hears every event. */
function whenEmitted(shapes: readonly string[]): { all: Promise<void>; onEvent: (event: RunEvent) => void } {
  const waiting = new Map(shapes.map((shape) => [shape, deferred()]));
  const all = Promise.all([...waiting.values()].map(({ promise }) => promise)).then(() => undefined);
  return { all, onEvent: (event) => waiting.get(shapeOf([event]).join(""))?.resolve() };
}

const isTerminal = (event: RunEvent): boolean =>
  event.type === "run.completed" || event.type === "run.failed" || event.type === "run.cancelled";

const failed = (code: ApiErrorCode, message: string): RunEvent => ({
  type: "run.failed",
  error: { code, message, correlationId: "run-1" },
});

const roots = (): Promise<string[]> => fs.readdir(parent);

const withModel = (h: Harness, model: string): Harness["ctx"] => ({ ...h.ctx, request: { ...h.ctx.request, model } });

const pidsOf = (sections: Section[]) =>
  sections.map(({ index, total, title, paragraphs }) => ({ index, total, title, pids: paragraphs.map((p) => p.pid) }));

describe("long documents in sections", () => {
  test("plans sections at top-level headings and caps their size", () => {
    const long = "Liability ".repeat(20).trim();
    const headed: SnapshotParagraph[] = [
      paragraph("title", 0, "Master Supply Agreement", { style: "Title" }),
      paragraph("intro", 1, "This Agreement is made between Supplier and Customer."),
      paragraph("h1", 2, "Definitions", { headingLevel: 1 }),
      paragraph("h1-1", 3, "Terms", { headingLevel: 2 }),
      paragraph("h1-2", 4, "Defined terms have the meanings given here.", { listString: "1.", listLevel: 0 }),
      paragraph("h2", 5, "Payment", { headingLevel: 1 }),
      paragraph("h2-1", 6, "Customer pays within thirty days."),
      paragraph("h3", 7, "Liability", { headingLevel: 1 }),
      ...["1", "2", "3", "4"].map((n, i) => paragraph(`h3-${n}`, 8 + i, `Liability paragraph ${n}.`)),
      paragraph("h3-5", 12, long),
      paragraph("h3-6", 13, "Neither Party excludes liability for fraud."),
      paragraph("h4", 14, "Notices", { headingLevel: 1 }),
      paragraph("h4-1", 15, "Notices are in writing."),
    ];
    // Consecutive articles share a section while they fit; an article too long is cut, and its tail joins the next.
    expect(pidsOf(planSections(headed, 5))).toEqual([
      { index: 1, total: 4, title: "Master Supply Agreement", pids: ["title", "intro", "h1", "h1-1", "h1-2"] },
      { index: 2, total: 4, title: "Payment", pids: ["h2", "h2-1"] },
      { index: 3, total: 4, title: "Liability", pids: ["h3", "h3-1", "h3-2", "h3-3", "h3-4"] },
      { index: 4, total: 4, title: `${long.slice(0, 119)}…`, pids: ["h3-5", "h3-6", "h4", "h4-1"] },
    ]);
    expect(planSections(headed).map(({ paragraphs }) => paragraphs.length)).toEqual([headed.length]);

    // Without level-1 headings, top-level list paragraphs start the articles; a blank paragraph never titles one.
    const numbered: SnapshotParagraph[] = [
      paragraph("blank", 0, " "),
      paragraph("intro", 1, "Supplier and Customer agree as follows."),
      paragraph("n4", 2, "Term and\vRenewal", { listString: "4.", listLevel: 0 }),
      paragraph("n4-1", 3, "Three years.", { listString: "4.1", listLevel: 1 }),
      paragraph("n4-2", 4, "Renews yearly.", { listString: "4.2", listLevel: 1 }),
      paragraph("n5", 5, "Fees and Payment", { listString: "5.", listLevel: 0 }),
      paragraph("n5-1", 6, "Net 30.", { listString: "5.1", listLevel: 1 }),
    ];
    expect(pidsOf(planSections(numbered, 3))).toEqual([
      { index: 1, total: 3, title: "Supplier and Customer agree as follows.", pids: ["blank", "intro"] },
      { index: 2, total: 3, title: "4. Term and Renewal", pids: ["n4", "n4-1", "n4-2"] },
      { index: 3, total: 3, title: "5. Fees and Payment", pids: ["n5", "n5-1"] },
    ]);

    // With neither, every `maxParagraphs` paragraphs.
    const plain = ["a", "b", "c", "d", "e", "f", "g"].map((pid, i) => paragraph(pid, i, `Paragraph ${pid}.`));
    expect(pidsOf(planSections(plain, 3)).map(({ title, pids }) => [title, pids])).toEqual([
      ["Paragraph a.", ["a", "b", "c"]],
      ["Paragraph d.", ["d", "e", "f"]],
      ["Paragraph g.", ["g"]],
    ]);
  });

  test("a short document runs in one session", async () => {
    const fake = fakeCopilotSdk({
      turn: (session) => {
        session.delta("Nothing to change.");
        session.idle();
      },
    });
    // 500 paragraphs, yet well under the default limit of 64,000 tokens; the model's own limit is unknown.
    const h = harness({ snapshot: longDocument(5), prompt: PROMPT });
    const promptLimit = vi.fn<(model: string) => Promise<number | undefined>>(() => Promise.resolve(undefined));
    await runnerOn(fake, { models: { promptLimit } }).run(withModel(h, "gpt-test"));
    await fake.turns();

    expect(promptLimit).toHaveBeenCalledWith("gpt-test");
    expect(fake.calls).toEqual(["start", "createSession", "send", "disconnect", "stop"]);
    expect(promptOf(fake.sessions[0] as FakeSession)).not.toContain("You are reviewing section");
    expect(shapeOf(h.events)).toEqual([
      "step:read:started",
      "step:read:done",
      "step:thinking:started",
      "answer.delta",
      "step:thinking:done",
      "run.completed",
    ]);
    expect(answerOf(h.events)).toBe("Nothing to change.");
    expect(h.logs.map(({ details }) => details)).toEqual([
      {
        runId: "run-1",
        model: "gpt-test",
        toolCalls: 0,
        suggestions: 0,
        durationMs: expect.any(Number) as number,
      },
    ]);
  });

  test("a long document runs at most three sections at once, with progress steps", async () => {
    const gates = new Map([1, 2, 3, 4, 5].map((index) => [index, deferred()]));
    const asked: unknown[] = [];
    const fake = fakeCopilotSdk({
      turn: async (session) => {
        const index = sectionOf(session);
        if (index === undefined) {
          session.delta("Nothing is missing.");
          session.idle();
          return;
        }
        session.delta(`Section ${index} `);
        session.delta("reviewed.");
        if (index === 3) {
          asked.push(
            await session.callTool("ask_question", {
              prompt: "Which side?",
              options: [{ label: "Customer" }],
              allowFreeText: false,
            }),
          );
        }
        await gates.get(index)?.promise;
        session.delta("All clear.", "message-2");
        session.idle();
      },
    });
    const h = harness({ snapshot: longDocument(5), prompt: PROMPT });
    // 500 paragraphs, about 11,000 tokens: over 60% of this model's limit of 10,000.
    const models = { promptLimit: () => Promise.resolve(10_000) };
    const running = runnerOn(fake, { models }).run(withModel(h, "gpt-small"));

    await until(() => fake.sessions.length === 3);
    for (let turn = 0; turn < 20; turn += 1) await new Promise((resolve) => setImmediate(resolve));
    expect(fake.sessions.map(sectionOf).sort()).toEqual([1, 2, 3]);
    expect(answerOf(h.events)).toBe("");

    // Section 4 starts once section 2's session is gone; section 2's answer waits for section 1's.
    gates.get(2)?.resolve();
    await until(() => fake.sessions.length === 4);
    expect(sectionOf(fake.sessions[3] as FakeSession)).toBe(4);
    expect(answerOf(h.events)).toBe("");
    gates.get(1)?.resolve();
    await until(() => answerOf(h.events) !== "");
    expect(answerOf(h.events)).toBe(
      "Article 1\nSection 1 reviewed.\n\nAll clear.\n\nArticle 2\nSection 2 reviewed.\n\nAll clear.",
    );
    for (const index of [3, 4, 5]) gates.get(index)?.resolve();
    await running;
    await fake.turns();

    expect(mostRuntimesAtOnce(fake.calls)).toBe(3);
    expect(count(fake.calls, "start")).toBe(6);
    expect(asked).toEqual([NO_QUESTIONS]);
    const prompts = new Map(fake.sessions.map((session) => [sectionOf(session), promptOf(session)]));
    expect(prompts.get(2)).toContain("[a2] # Article 2");
    expect(prompts.get(2)).toContain(`[a2-99] ${bodyText(2, 99)}`);
    expect(prompts.get(2)).not.toContain("[a1]");
    expect(prompts.get(2)).not.toContain("[a3]");
    expect(prompts.get(2)).toContain("You are reviewing section 2 of 5, starting at paragraph [a2].");

    const steps = ofType(h.events, "agent.step");
    expect([...new Set(steps.map((step) => step.label))].sort()).toEqual(
      [
        "Read the whole document · 500 paragraphs",
        ...[1, 2, 3, 4, 5].map((index) => `Reviewing section ${index} of 5`),
        "Checking for missing clauses",
      ].sort(),
    );
    for (const index of [1, 2, 3, 4, 5]) {
      expect(steps.filter((step) => step.stepId === `section-${index}`).map((step) => step.status)).toEqual([
        "started",
        "done",
      ]);
    }
    const shape = shapeOf(h.events);
    expect(shape.indexOf("step:section-2:done")).toBeLessThan(shape.indexOf("step:section-1:done"));
    expect(shape.indexOf("step:section-1:done")).toBeLessThan(shape.indexOf("answer.delta"));
    expect(shape.slice(-4)).toEqual([
      "step:coverage:started",
      "answer.delta",
      "step:coverage:done",
      "run.completed",
    ]);
    expect(answerOf(h.events)).toBe(
      [1, 2, 3, 4, 5].map((index) => `Article ${index}\nSection ${index} reviewed.\n\nAll clear.`).join("\n\n") +
        "\n\nMissing clauses\nNothing is missing.",
    );
    expect(ofType(h.events, "run.completed")).toEqual([
      { type: "run.completed", stats: { toolCalls: 1, citations: 0, edits: 0, findings: 0 } },
    ]);
    const ended = h.logs.filter(({ message }) => message === "Copilot run ended");
    expect(ended.map(({ details }) => details)).toEqual([
      {
        runId: "run-1",
        model: "gpt-small",
        sections: 5,
        toolCalls: 1,
        suggestions: 0,
        durationMs: expect.any(Number) as number,
      },
    ]);
    expect(await roots()).toEqual([]);
  });

  test("with a selection, only the sections holding it are reviewed, each told of it, and nothing more", async () => {
    const fake = fakeCopilotSdk({
      turn: (session) => {
        session.delta(`Section ${sectionOf(session)} reviewed.`);
        session.idle();
      },
    });
    const snapshot = { ...longDocument(5), selectedPids: ["a4-1", "a2-5", "a2-6", "a9-9"] };
    const h = harness({ snapshot, prompt: PROMPT });
    await runnerOn(fake, { sectionTokens: 1_000 }).run(h.ctx);
    await fake.turns();

    expect(fake.sessions.map(sectionOf).sort()).toEqual([2, 4]);
    expect(count(fake.calls, "start")).toBe(2);
    const prompts = new Map(fake.sessions.map((session) => [sectionOf(session), promptOf(session)]));
    expect(prompts.get(2)).toContain(
      "The lawyer has selected [a2-5] to [a2-6]; focus on them unless the message says otherwise.",
    );
    expect(prompts.get(4)).toContain("The lawyer has selected [a4-1]; focus on it unless the message says otherwise.");
    const labels = [...new Set(ofType(h.events, "agent.step").map((step) => step.label))];
    expect(labels.sort()).toEqual(
      ["Read the whole document · 500 paragraphs", "Reviewing section 2 of 5", "Reviewing section 4 of 5"].sort(),
    );
    expect(answerOf(h.events)).toBe("Article 2\nSection 2 reviewed.\n\nArticle 4\nSection 4 reviewed.");
    expect(h.events.at(-1)).toEqual({
      type: "run.completed",
      stats: { toolCalls: 0, citations: 0, edits: 0, findings: 0 },
    });
    expect(h.logs.at(-1)?.details).toMatchObject({ sections: 2 });
    expect(await roots()).toEqual([]);
  });

  test("the same suggestion from two sections is kept once", async () => {
    const firstDone = deferred();
    const replies: unknown[] = [];
    const flag = { pid: "a1-1", quote: "sets out what the parties agreed", title: "Vague", rationale: "Too vague." };
    const insert = (text: string) => ({
      kind: "insert",
      pid: "a1-99",
      text,
      title: "Add a clause",
      rationale: "The agreement needs it.",
    });
    const fake = fakeCopilotSdk({
      turn: async (session) => {
        const index = sectionOf(session);
        if (index === 1) {
          replies.push(await session.callTool("flag", flag));
          replies.push(await session.callTool("propose_paragraph", insert("Notices must be in writing.")));
          firstDone.resolve();
        } else if (index === 2) {
          await firstDone.promise;
          replies.push(await session.callTool("flag", flag));
          replies.push(await session.callTool("propose_paragraph", insert("Notices must be in writing.")));
          replies.push(await session.callTool("propose_paragraph", insert("Each Party bears its own costs.")));
          replies.push(await session.callTool("flag", { ...flag, title: "Unclear", rationale: "Say who agreed." }));
        }
        session.idle();
      },
    });
    const h = harness({ snapshot: longDocument(2), prompt: PROMPT });
    await runnerOn(fake, { sectionTokens: 1_000 }).run(h.ctx);
    await fake.turns();

    expect(replies).toEqual([
      { ok: true, id: "run-1-s1" },
      { ok: true, id: "run-1-s2" },
      // The same flag and the same new paragraph, at the same place: the model is told they are already there.
      { ok: true, id: "run-1-s1" },
      { ok: true, id: "run-1-s2" },
      // Another new paragraph at the same place is a suggestion of its own.
      { ok: true, id: "run-1-s3" },
      { ok: true, id: "run-1-s1" },
    ]);
    expect(ofType(h.events, "suggestion").map(({ suggestion }) => [suggestion.id, suggestion.kind])).toEqual([
      ["run-1-s1", "flag"],
      ["run-1-s2", "insertParagraph"],
      ["run-1-s3", "insertParagraph"],
    ]);
    expect(h.events.at(-1)).toEqual({
      type: "run.completed",
      stats: { toolCalls: 6, citations: 0, edits: 2, findings: 1 },
    });
    expect(h.logs.at(-1)?.details).toMatchObject({ sections: 2, toolCalls: 6, suggestions: 3 });
  });

  test("ids run on across sections, and each section has a budget of its own", async () => {
    const firstDone = deferred();
    const replies = new Map<number, unknown[]>([
      [1, []],
      [2, []],
    ]);
    const cite = { pid: "a1-1", quote: "Clause 1 paragraph 1" };
    const fake = fakeCopilotSdk({
      turn: async (session) => {
        const index = sectionOf(session);
        const mine = replies.get(index ?? 0);
        if (mine !== undefined) {
          if (index === 2) await firstDone.promise;
          const calls = index === 1 ? 61 : 1;
          for (let call = 0; call < calls; call += 1) mine.push(await session.callTool("cite", cite));
          mine.push(await session.callTool("flag", { ...cite, quote: "paragraph 1", title: "Vague", rationale: "." }));
          if (index === 1) firstDone.resolve();
        }
        session.idle();
      },
    });
    const h = harness({ snapshot: longDocument(2), prompt: PROMPT });
    await runnerOn(fake, { sectionTokens: 1_000 }).run(h.ctx);
    await fake.turns();

    const budget = { ok: false, reason: "budget", hint: expect.stringContaining("all the tool calls") as string };
    const first = replies.get(1) ?? [];
    expect(first.slice(0, 60)).toEqual(Array.from({ length: 60 }, (_, i) => ({ ok: true, id: `run-1-c${i + 1}` })));
    expect(first.slice(60)).toEqual([budget, budget]);
    expect(replies.get(2)).toEqual([
      { ok: true, id: "run-1-c61" },
      { ok: true, id: "run-1-s1" },
    ]);
    expect(h.events.at(-1)).toEqual({
      type: "run.completed",
      stats: { toolCalls: 64, citations: 61, edits: 0, findings: 1 },
    });
  });

  test("the coverage pass can only draft paragraphs and cite", async () => {
    const replies: unknown[] = [];
    const fake = fakeCopilotSdk({
      turn: async (session) => {
        const index = sectionOf(session);
        if (index !== undefined) {
          session.delta(`Section ${index} is fine.`);
        } else {
          replies.push(
            await session.callTool("propose_paragraph", {
              kind: "insert",
              pid: "a2-99",
              text: "Notices must be given in writing.",
              title: "Add a notices clause",
              rationale: "The agreement has none.",
            }),
          );
          replies.push(
            await session.callTool("propose_paragraph", {
              kind: "delete",
              pid: "a2-98",
              title: "Delete",
              rationale: "Repeats the one before.",
            }),
          );
          replies.push(await session.callTool("cite", { pid: "a2-1", quote: "Clause 2 paragraph 1 sets out" }));
          session.delta("There is no notices clause.");
        }
        session.idle();
      },
    });
    const h = harness({ snapshot: longDocument(2), prompt: PROMPT });
    await runnerOn(fake, { sectionTokens: 1_000 }).run(h.ctx);
    await fake.turns();

    const coverage = fake.sessions.find((session) => sectionOf(session) === undefined);
    if (coverage === undefined) throw new Error("no coverage pass");
    expect(coverage.options.tools?.availableTools).toEqual(["propose_paragraph", "cite"]);
    expect(coverage.options.tools?.definitions?.map((tool) => tool.name)).toEqual(["propose_paragraph", "cite"]);
    const outline = promptOf(coverage);
    expect(outline).toContain(
      "[a1] # Article 1\n[a1-1] Clause 1 paragraph 1 sets out what the parties agreed about this…",
    );
    expect(outline).toContain("[a2-99] Clause 2 paragraph 99 sets out what the parties agreed about this…");
    expect(outline).not.toContain("full detail");
    expect(outline).toContain("outline");

    expect(replies).toEqual([
      { ok: true, id: "run-1-s1" },
      { ok: false, reason: "delete_unavailable", hint: expect.any(String) as string },
      { ok: true, id: "run-1-c1" },
    ]);
    expect(ofType(h.events, "suggestion").map(({ suggestion }) => suggestion.kind)).toEqual(["insertParagraph"]);
    expect(shapeOf(h.events).slice(-8)).toEqual([
      "step:coverage:started",
      "step:drafting:started",
      "suggestion",
      "citation",
      "answer.delta",
      "step:coverage:done",
      "step:drafting:done",
      "run.completed",
    ]);
    expect(ofType(h.events, "agent.step").find((step) => step.stepId === "coverage")?.label).toBe(
      "Checking for missing clauses",
    );
    expect(answerOf(h.events)).toBe(
      "Article 1\nSection 1 is fine.\n\nArticle 2\nSection 2 is fine.\n\nMissing clauses\nThere is no notices clause.",
    );
  });

  test("Stop aborts every section, as the time limit does", async () => {
    for (const ending of ["stop", "timeout"] as const) {
      // The time limit runs on the fake clock, so it is reached only once the three sections are live.
      if (ending === "timeout") vi.useFakeTimers(FAKE_CLOCK);
      const fake = fakeCopilotSdk({ turn: (session) => session.delta("Reading ") });
      const h = harness({ snapshot: longDocument(4), prompt: PROMPT });
      const running = runnerOn(fake, { sectionTokens: 1_000, timeoutMs: 60_000 }).run(h.ctx);
      await until(() => count(fake.calls, "send") === 3);
      if (ending === "stop") {
        h.ctx.emit({ type: "run.cancelled" });
        h.abort();
      } else {
        await vi.advanceTimersByTimeAsync(60_000);
      }
      await running;
      await fake.turns();
      vi.useRealTimers();

      for (const call of ["start", "createSession", "send", "abort", "disconnect", "stop"]) {
        expect(count(fake.calls, call)).toBe(3);
      }
      expect(fake.sessions.map(sectionOf).sort()).toEqual([1, 2, 3]);
      expect(await roots()).toEqual([]);
      expect(answerOf(h.events)).toBe("");
      const last = ending === "stop" ? { type: "run.cancelled" } : failed("budget_exceeded", OUT_OF_TIME);
      expect(h.events.at(-1)).toEqual(last);
      expect(h.events.filter((event) => event.type === "run.cancelled" || event.type === "run.failed")).toHaveLength(1);
    }
  });

  test("a section that fails fails the run and stops the others", async () => {
    const fake = fakeCopilotSdk({
      turn: async (session) => {
        if (sectionOf(session) === 2) {
          await until(() => fake.sessions.length === 3);
          session.error({ errorType: "rate_limit", statusCode: 429 });
          return;
        }
        session.delta("Reading ");
        // The other sections go on writing once the run has failed: nothing of theirs may follow its end.
        await until(() => h.events.some((event) => event.type === "run.failed"));
        await session.callTool("flag", { pid: "a1-1", quote: "paragraph 1", title: "Late", rationale: "Too late." });
        session.idle();
      },
    });
    const h = harness({ snapshot: longDocument(4), prompt: PROMPT });
    await runnerOn(fake, { sectionTokens: 1_000 }).run(h.ctx);
    await fake.turns();

    expect(h.events.at(-1)).toEqual(failed("rate_limited", BUSY));
    expect(ofType(h.events, "run.failed")).toHaveLength(1);
    expect(ofType(h.events, "suggestion")).toEqual([]);
    expect(answerOf(h.events)).toBe("");
    for (const call of ["start", "createSession", "send", "abort", "disconnect", "stop"]) {
      expect(count(fake.calls, call)).toBe(3);
    }
    expect(await roots()).toEqual([]);
    expect(h.logs.at(-1)).toMatchObject({ details: { errorType: "rate_limit", sections: 4 } });
  });
  test("a token every live section has refused is renewed once, and the run says to try again", async () => {
    const refresh = vi.fn(() => Promise.resolve(tokens(Date.now(), 2)));
    const auth = testAuth({
      store: createMemoryStore(JSON.stringify({ ...tokens(Date.now()), login: LOGIN })),
      oauth: fakeOAuth({ refresh }),
    });
    const fake = fakeCopilotSdk({
      turn: async (session) => {
        await until(() => fake.sessions.length === 3);
        session.error({ errorType: "authentication", statusCode: 401 });
      },
    });
    const h = harness({ snapshot: longDocument(4), prompt: PROMPT });
    await runnerOn(fake, { auth, sectionTokens: 1_000 }).run(h.ctx);
    await fake.turns();

    expect(ofType(h.events, "run.failed")).toEqual([
      failed("sign_in_renewed", "GitHub renewed Counsel's sign-in. Try again."),
    ]);
    expect(refresh).toHaveBeenCalledTimes(1);
    expect(await auth.token()).toMatchObject({ token: "ghu_access-2" });
    expect(count(fake.calls, "start")).toBe(3);
    expect(count(fake.calls, "stop")).toBe(3);
    expect(await roots()).toEqual([]);
  });

  test("a time limit reached while the sections tear down fails the run, and nothing more starts", async () => {
    vi.useFakeTimers(FAKE_CLOCK);
    const fake = fakeCopilotSdk({
      hang: "disconnect",
      turn: (session) => {
        session.delta(`Section ${sectionOf(session) ?? 0} read.`);
        session.idle();
      },
    });
    const h = harness({ snapshot: longDocument(4), prompt: PROMPT });
    const running = runnerOn(fake, { sectionTokens: 1_000, timeoutMs: 3_000 }).run(h.ctx);
    // Every live section is done, and its session is still disconnecting when the time runs out.
    await until(() => count(fake.calls, "disconnect") === 3);
    await vi.advanceTimersByTimeAsync(3_000);
    await withClock(running);

    expect(fake.sessions.map(sectionOf).sort()).toEqual([1, 2, 3]);
    expect(count(fake.calls, "start")).toBe(3);
    expect(count(fake.calls, "stop")).toBe(3);
    expect(answerOf(h.events)).toBe(
      [1, 2, 3].map((index) => `Article ${index}\nSection ${index} read.`).join("\n\n"),
    );
    expect(h.events.at(-1)).toEqual(failed("budget_exceeded", OUT_OF_TIME));
    expect(h.events.filter(isTerminal)).toHaveLength(1);
    expect(await roots()).toEqual([]);
    expect(h.logs.at(-1)?.details).toMatchObject({ sections: 4, errorType: "timeout" });
  });

  test("a run that fails or times out keeps the answers of the sections that finished", async () => {
    for (const ending of ["error", "timeout"] as const) {
      if (ending === "timeout") vi.useFakeTimers(FAKE_CLOCK);
      // Section 2 fails, or the time runs out, only once sections 1 and 2 are live and section 3 is done.
      const ready = whenEmitted(["step:section-1:started", "step:section-2:started", "step:section-3:done"]);
      const fake = fakeCopilotSdk({
        turn: async (session) => {
          const index = sectionOf(session);
          session.delta(`Section ${index ?? 0} read.`);
          if (index === 3) {
            session.idle();
          } else if (index === 2 && ending === "error") {
            await ready.all;
            session.error({ errorType: "rate_limit", statusCode: 429 });
          }
        },
      });
      const h = harness({ snapshot: longDocument(3), prompt: PROMPT, onEvent: ready.onEvent });
      const running = runnerOn(fake, { sectionTokens: 1_000, timeoutMs: 60_000 }).run(h.ctx);
      if (ending === "timeout") {
        await ready.all;
        await vi.advanceTimersByTimeAsync(60_000);
      }
      await running;
      await fake.turns();
      vi.useRealTimers();

      // Sections 1 and 2 never finished: only section 3's answer is written, before the run fails.
      expect(answerOf(h.events)).toBe("Article 3\nSection 3 read.");
      expect(shapeOf(h.events).slice(-1)).toEqual(["run.failed"]);
      expect(h.events.at(-1)).toEqual(
        ending === "error" ? failed("rate_limited", BUSY) : failed("budget_exceeded", OUT_OF_TIME),
      );
      expect(count(fake.calls, "start")).toBe(3);
      expect(count(fake.calls, "abort")).toBe(2);
      expect(await roots()).toEqual([]);
    }
  });

  test("a section that throws halts the others, and the run rejects once every session is torn down", async () => {
    const fake = fakeCopilotSdk({ turn: (session) => session.delta("Reading ") });
    const lockdown = await vi.importActual<typeof import("../src/runner/copilot/lockdown")>(
      "../src/runner/copilot/lockdown",
    );
    // Section 3's root can't be made, once sections 1 and 2 are under way.
    vi.mocked(createRunRoot)
      .mockImplementationOnce(lockdown.createRunRoot)
      .mockImplementationOnce(lockdown.createRunRoot)
      .mockImplementationOnce(async () => {
        await until(() => count(fake.calls, "send") === 2);
        throw new Error("The disk is full.");
      });
    const h = harness({ snapshot: longDocument(4), prompt: PROMPT });

    // The route fails a run whose runner rejects with `server_error`.
    await expect(runnerOn(fake, { sectionTokens: 1_000 }).run(h.ctx)).rejects.toThrow("The disk is full.");
    await fake.turns();

    expect(h.events.filter(isTerminal)).toEqual([]);
    expect(fake.sessions.map(sectionOf).sort()).toEqual([1, 2]);
    for (const call of ["start", "createSession", "send", "abort", "disconnect", "stop"]) {
      expect(count(fake.calls, call)).toBe(2);
    }
    expect(await roots()).toEqual([]);
  });
});
