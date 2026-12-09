import { existsSync } from "node:fs";
import fs from "node:fs/promises";
import path from "node:path";
import { fileURLToPath } from "node:url";
import type { ApiErrorCode, GitHubAuthStatus, RunEvent } from "@counsel/shared";
import { afterEach, beforeEach, describe, expect, test, vi } from "vitest";
import { GitHubOAuthError, type GitHubTokens } from "../src/auth/deviceFlow";
import type { GitHubAuth } from "../src/auth/githubAuth";
import { createMemoryStore } from "../src/auth/secretStore";
import { loadAgentCatalog, type AgentDefinition } from "../src/catalog/agentCatalog";
import { loadConfig, packageDir } from "../src/config";
import { createCopilotRunner } from "../src/runner/copilot/copilotRunner";
import { runtimeEnv, sessionOptions } from "../src/runner/copilot/lockdown";
import { clientOptions } from "../src/runner/copilot/sdk";
import { createRunnerRegistry } from "../src/runner/registry";
import { startAgent } from "../src/startAgent";
import {
  fakeCopilotSdk,
  type FakeCopilot,
  type FakeCopilotOptions,
  type FakeSessionError,
} from "./helpers/fakeCopilotSdk";
import { fakeOAuth, LOGIN, testAuth, tokens } from "./helpers/githubAuth";
import {
  answerOf,
  harness,
  library,
  ofType,
  PLANTED_INSTRUCTIONS,
  shapeOf,
  withPlantedTermSheet,
  type Harness,
} from "./helpers/runHarness";
import { fixtureSnapshot, paragraph, snapshotOf } from "./helpers/snapshots";
import { until } from "./helpers/until";

const testDir = path.dirname(fileURLToPath(import.meta.url));
const catalog = loadAgentCatalog(path.join(packageDir, "agents"));

const TOKEN = "ghu_counsel-test-token";
const LEGAL_CORE = "You are Counsel, a careful legal assistant.";
const PROMPT = "Tighten the payment terms.";
const PAYMENT = "Customer shall pay each invoice within thirty (30) days of receipt.";
const doc = snapshotOf([
  paragraph("p1", 0, PAYMENT),
  paragraph("p2", 1, "Either party may terminate this Agreement on notice."),
]);
const TOOL_NAMES = ["propose_edit", "propose_paragraph", "flag", "cite", "ask_question"];
const CREDENTIALS = ["GITHUB_TOKEN", "GH_TOKEN", "COPILOT_GITHUB_TOKEN", "ANTHROPIC_API_KEY", "OPENAI_API_KEY"];
/** What a shell running the Copilot CLI sets for that CLI, none of which a run's runtime may inherit. */
const SHELL_COPILOT_SETTINGS = {
  COPILOT_CLI_PATH: "/elsewhere/copilot",
  COPILOT_HOME: "/elsewhere/copilot-home",
  COPILOT_CACHE_HOME: "/elsewhere/copilot-cache",
  COPILOT_CLI_ENABLED_FEATURE_FLAGS: "SOME_FLAG",
  COPILOT_AGENT_SESSION_ID: "shell-session",
  COPILOT_TELEMETRY_DISABLED: "false",
};

const NOT_SIGNED_IN = "Copilot isn't signed in on this machine. Sign in from Settings.";
const BUSY = "Copilot is busy right now. Try again in a minute.";
const UNREACHABLE = "Counsel couldn't reach Copilot. Check your connection and try again.";
const OUT_OF_TIME = "Counsel read as much as it could. Select a section to go further.";
const COULDNT_FINISH = "Counsel couldn't finish. Your document wasn't changed.";
const SIGN_IN_RENEWED = "GitHub renewed Counsel's sign-in. Try again.";
const TOKEN_REJECTED = "GitHub refused GITHUB_TOKEN. Replace it in the service's settings.";
const FORBIDDEN =
  "This GitHub account can't use Copilot. Check its Copilot subscription or your organization's policy.";
const QUOTA_EXCEEDED = "You've reached your Copilot request limit. Try again later or check your Copilot plan.";
/** Copilot refusing the run's token, as a session error. */
const UNAUTHORIZED: FakeSessionError = { errorType: "authentication", statusCode: 401 };

let parent: string;

beforeEach(async () => {
  parent = await fs.mkdtemp(path.join(testDir, ".tmp-copilot-"));
});

afterEach(async () => {
  vi.useRealTimers();
  vi.unstubAllEnvs();
  await fs.rm(parent, { recursive: true, force: true });
});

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

/** The lawyer signed in from the pane, with a token issued now; GitHub answers a refresh with `refresh`. */
function paneSignIn(refresh: () => Promise<GitHubTokens>): GitHubAuth {
  return testAuth({
    store: createMemoryStore(JSON.stringify({ ...tokens(Date.now()), login: LOGIN })),
    oauth: fakeOAuth({ refresh }),
  });
}

/** Copilot refusing the run's token, as the runtime's calls reject with it: a session error's fields in `data`. */
const unauthorizedError = (): Error =>
  Object.assign(new Error("Unauthorized"), { data: { ...UNAUTHORIZED, message: "Unauthorized" } });

/** A sign-in in `state` whose `token()` returns `token`. */
function authIn(state: GitHubAuthStatus["state"], token?: string): GitHubAuth {
  return {
    ...testAuth(),
    status: () => Promise.resolve({ state }),
    token: () => Promise.resolve(token === undefined ? undefined : { token }),
  };
}

function one<T>(items: readonly T[]): T {
  expect(items).toHaveLength(1);
  return items[0] as T;
}

function deferred(): { promise: Promise<void>; resolve: () => void } {
  let resolve: () => void = () => undefined;
  const promise = new Promise<void>((done) => (resolve = done));
  return { promise, resolve };
}

const failed = (code: ApiErrorCode, message: string): RunEvent => ({
  type: "run.failed",
  error: { code, message, correlationId: "run-1" },
});

/** The run's root directories left under `parent`. */
const roots = (): Promise<string[]> => fs.readdir(parent);

/** Stops the run as the service does: the run is cancelled, which aborts its signal. */
function stop(h: Harness): void {
  h.ctx.emit({ type: "run.cancelled" });
  h.abort();
}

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

/** Only timers are faked: files and I/O stay real. */
const FAKE_CLOCK: Parameters<typeof vi.useFakeTimers>[0] = { toFake: ["setTimeout", "clearTimeout"] };

describe("the Copilot runner", () => {
  test("the session is locked down: empty mode, exact tools, never deferred, permissions, state, telemetry, env", async () => {
    for (const name of CREDENTIALS) vi.stubEnv(name, `${name.toLowerCase()}-from-the-shell`);
    for (const [name, value] of Object.entries(SHELL_COPILOT_SETTINGS)) vi.stubEnv(name, value);
    vi.stubEnv("COUNSEL_PROBE", "kept");
    let workingDirectoryExisted = false;
    const fake = fakeCopilotSdk({
      turn: (session) => {
        workingDirectoryExisted = existsSync(String(session.options.workingDirectory));
        session.idle();
      },
    });
    const h = harness({ snapshot: doc, prompt: PROMPT });
    await runnerOn(fake).run({ ...h.ctx, request: { ...h.ctx.request, model: "gpt-test" } });

    const started = one(fake.starts);
    const root = started.baseDirectory;
    expect(path.dirname(root)).toBe(await fs.realpath(parent));
    expect(path.basename(root)).toMatch(/^counsel-copilot-/);
    const inherited = Object.entries(process.env).filter(
      ([name]) => !name.startsWith("COPILOT_") && !CREDENTIALS.includes(name),
    );
    const env: NodeJS.ProcessEnv = { ...Object.fromEntries(inherited), COPILOT_TELEMETRY_DISABLED: "true" };
    expect(env.COUNSEL_PROBE).toBe("kept");
    expect(started).toEqual({ token: TOKEN, baseDirectory: root, env });
    // The root reaches the runtime as `baseDirectory`, which the SDK makes its COPILOT_HOME, and as the directory its
    // process starts in.
    expect(clientOptions(started)).toEqual({
      mode: "empty",
      runtime: { kind: "spawned-stdio", baseDirectory: root, env, workingDirectory: root },
      github: { token: TOKEN, useLoggedInUser: false },
    });

    const session = one(fake.sessions);
    expect(session.options).toEqual({
      model: "gpt-test",
      workingDirectory: path.join(root, "work"),
      systemMessage: { mode: "replace", content: expect.stringContaining(LEGAL_CORE) as string },
      tools: { definitions: expect.any(Array) as unknown, availableTools: TOOL_NAMES },
      permissions: { onRequest: expect.any(Function) as unknown },
      state: { infiniteSessions: { enabled: true }, enableCrossSessionStore: false },
      github: { telemetryEnabled: false, token: TOKEN },
      events: { streaming: true, onEvent: expect.any(Function) as unknown },
    });
    expect(session.options.systemMessage).toMatchObject({
      content: expect.stringContaining(`[p1] ${PAYMENT}`) as string,
    });
    const definitions = session.options.tools?.definitions ?? [];
    expect(definitions.map(({ name, defer }) => ({ name, defer }))).toEqual(
      TOOL_NAMES.map((name) => ({ name, defer: "never" })),
    );
    const input = { workingDirectory: root, systemPrompt: LEGAL_CORE, onEvent: () => undefined };
    const subset = sessionOptions({ ...input, tools: definitions.slice(2, 4) });
    expect(subset.tools?.availableTools).toEqual(["flag", "cite"]);
    expect(() =>
      sessionOptions({ ...input, tools: [...definitions, { name: "run_terminal", handler: () => "done" }] }),
    ).toThrow("not run_terminal");
    expect(workingDirectoryExisted).toBe(true);

    const approve = { kind: "approve-once" };
    const reject = { kind: "reject", feedback: "This operation is not permitted in Counsel." };
    for (const toolName of TOOL_NAMES) {
      expect(await session.permission({ kind: "custom-tool", toolName, toolDescription: "" })).toEqual(approve);
    }
    const others = [
      { kind: "custom-tool", toolName: "run_terminal", toolDescription: "" },
      { kind: "shell", fullCommandText: "cat ~/.ssh/id_rsa", intention: "", commands: [], possiblePaths: [] },
      { kind: "write", fileName: "/etc/hosts", diff: "", intention: "", canOfferSessionApproval: false },
      { kind: "read", path: "/etc/passwd", intention: "" },
      { kind: "url", url: "https://example.com", intention: "" },
      { kind: "mcp", serverName: "github", toolName: "cite", toolTitle: "Cite", readOnly: true },
      { kind: "memory", fact: "The lawyer prefers Delaware law." },
      { kind: "hook", toolName: "propose_edit" },
    ];
    for (const request of others) expect(await session.permission(request)).toEqual(reject);

    expect(fake.calls).toEqual(["start", "createSession", "send", "disconnect", "stop"]);
    expect(existsSync(root)).toBe(false);
  });

  test("the runtime inherits no credential and none of the shell's Copilot settings, and its telemetry stays off", () => {
    const shell: NodeJS.ProcessEnv = {
      PATH: "/usr/bin",
      COUNSEL_PROBE: "kept",
      ...Object.fromEntries(CREDENTIALS.map((name) => [name, "from-the-shell"])),
      ...SHELL_COPILOT_SETTINGS,
      Copilot_Log_Dir: "/elsewhere/logs",
    };
    expect(runtimeEnv(shell)).toEqual({ PATH: "/usr/bin", COUNSEL_PROBE: "kept", COPILOT_TELEMETRY_DISABLED: "true" });
  });

  test("streams the answer and emits the model's suggestions and citations", async () => {
    const replies: unknown[] = [];
    const fake = fakeCopilotSdk({
      turn: async (session) => {
        session.thinking("Weighing the payment clause.");
        session.delta("Payment is due ");
        replies.push(await session.callTool("cite", { pid: "p1", quote: "thirty (30) days" }));
        session.delta("in thirty days.");
        replies.push(
          await session.callTool("propose_edit", {
            pid: "p1",
            find: "thirty (30) days",
            replace: "fifteen (15) days",
            title: "Payment in 15 days",
            rationale: "Customer pays faster.",
          }),
        );
        replies.push(
          await session.callTool("flag", {
            pid: "p2",
            quote: "terminate this Agreement on notice",
            title: "No notice period",
            rationale: "Termination needs a notice period.",
          }),
        );
        session.delta("I also flagged ", "message-2");
        session.delta("the termination clause.", "message-2");
        session.idle();
      },
    });
    const h = harness({ snapshot: doc, prompt: PROMPT });
    await runnerOn(fake, { defaultModel: "gpt-default" }).run(h.ctx);
    await fake.turns();

    expect(shapeOf(h.events)).toEqual([
      "step:read:started",
      "step:read:done",
      "step:thinking:started",
      "answer.delta",
      "citation",
      "answer.delta",
      "step:drafting:started",
      "suggestion",
      "suggestion",
      "answer.delta",
      "answer.delta",
      "step:thinking:done",
      "step:drafting:done",
      "run.completed",
    ]);
    expect([...new Set(ofType(h.events, "agent.step").map((step) => step.label))]).toEqual([
      "Read the whole document · 2 paragraphs",
      "Thinking",
      "Drafting suggestions",
    ]);
    expect(answerOf(h.events)).toBe("Payment is due in thirty days.\n\nI also flagged the termination clause.");
    expect(ofType(h.events, "citation")).toEqual([
      { type: "citation", citationId: "run-1-c1", pid: "p1", quote: "thirty (30) days" },
    ]);
    expect(ofType(h.events, "suggestion").map(({ suggestion }) => [suggestion.kind, suggestion.pid])).toEqual([
      ["edit", "p1"],
      ["flag", "p2"],
    ]);
    expect(replies).toEqual([
      { ok: true, id: "run-1-c1" },
      { ok: true, id: "run-1-s1" },
      { ok: true, id: "run-1-s2" },
    ]);
    expect(ofType(h.events, "run.completed")).toEqual([
      { type: "run.completed", stats: { toolCalls: 3, citations: 1, edits: 1, findings: 1 } },
    ]);
    expect(one(fake.sessions).options.model).toBe("gpt-default");
    expect(h.logs).toEqual([
      {
        details: {
          runId: "run-1",
          model: "gpt-default",
          toolCalls: 3,
          suggestions: 2,
          durationMs: expect.any(Number) as number,
        },
        message: "Copilot run ended",
      },
    ]);
  });

  test("a required source is asked for before Copilot starts, and the model can cite the one chosen", async () => {
    const agent = catalog.get("nda-review");
    const rule = agent?.mock?.rules.find((candidate) => candidate.sourceQuote !== undefined);
    if (agent === undefined || rule?.replace === undefined) throw new Error("nda-review has no rule citing a source");
    const replies: unknown[] = [];
    const fake = fakeCopilotSdk({
      turn: async (session) => {
        replies.push(
          await session.callTool("propose_edit", {
            pid: "nda-16",
            find: "three (3)",
            replace: rule.replace,
            title: rule.title,
            rationale: rule.rationale,
            sourceId: "firm-mutual-nda-playbook",
            sourceQuote: rule.sourceQuote,
          }),
        );
        session.idle();
      },
    });
    const h = harness({
      agent,
      prompt: agent.starterPrompt,
      snapshot: fixtureSnapshot("mutual-nda"),
      answers: { "source-1": { optionId: "firm-mutual-nda-playbook" } },
    });
    await runnerOn(fake).run(h.ctx);
    await fake.turns();

    expect(shapeOf(h.events).slice(0, 6)).toEqual([
      "step:ask-1:started",
      "question",
      "step:ask-1:done",
      "step:source-1:started",
      "step:source-1:done",
      "step:read:started",
    ]);
    expect(one(fake.sessions).options.systemMessage).toMatchObject({
      content: expect.stringContaining("id=firm-mutual-nda-playbook") as string,
    });
    expect(replies).toEqual([{ ok: true, id: "run-1-s1" }]);
    expect(one(ofType(h.events, "suggestion")).suggestion.sourceQuote?.docId).toBe("firm-mutual-nda-playbook");
  });

  test("warns of instructions planted in the term sheet chosen through the source question", async () => {
    const conformer = catalog.get("term-sheet-conformer");
    if (conformer === undefined) throw new Error("the catalog has no term-sheet-conformer");
    const { library: planted, planted: sheet } = withPlantedTermSheet();
    const conformWith = async (optionId: string): Promise<{ h: Harness; fake: FakeCopilot }> => {
      const fake = fakeCopilotSdk({ turn: (session) => session.idle() });
      const h = harness({ agent: conformer, snapshot: doc, library: planted, answers: { "source-1": { optionId } } });
      await runnerOn(fake).run(h.ctx);
      await fake.turns();
      return { h, fake };
    };

    const { h, fake } = await conformWith(sheet.id);
    expect(ofType(h.events, "warning")).toEqual([{ type: "warning", code: "injection_suspected", detail: "1" }]);
    expect(shapeOf(h.events).slice(0, 7)).toEqual([
      "step:ask-1:started",
      "question",
      "step:ask-1:done",
      "step:source-1:started",
      "step:source-1:done",
      "warning",
      "step:read:started",
    ]);
    expect(one(fake.sessions).options.systemMessage).toMatchObject({
      content: expect.stringContaining(PLANTED_INSTRUCTIONS) as string,
    });
    expect(h.events.at(-1)?.type).toBe("run.completed");

    const clean = await conformWith("northwind-term-sheet-v3");
    expect(ofType(clean.h.events, "warning")).toEqual([]);
  });

  test("tells Copilot which paragraphs the lawyer selected", async () => {
    const fake = fakeCopilotSdk({ turn: (session) => session.idle() });
    const h = harness({ snapshot: { ...doc, selectedPids: ["p2"] }, prompt: "Tighten this." });
    await runnerOn(fake).run(h.ctx);
    await fake.turns();

    expect(one(fake.sessions).options.systemMessage).toMatchObject({
      content: expect.stringContaining(
        "The lawyer has selected [p2]; focus on it unless the message says otherwise.",
      ) as string,
    });
  });

  test("a required source still missing ends the run without starting Copilot", async () => {
    const base = catalog.get("nda-review");
    if (base === undefined) throw new Error("the catalog has no nda-review");
    const agent: AgentDefinition = {
      ...base,
      needs: [{ kind: "source", label: "A signed precedent", required: true }],
      mock: undefined,
    };
    const fake = fakeCopilotSdk();
    const h = harness({ agent, snapshot: doc });
    await runnerOn(fake).run(h.ctx);

    expect(h.events).toEqual([
      {
        type: "answer.delta",
        text: "I need a signed precedent to run this agent. Attach one from the Library and run again.",
      },
      { type: "run.completed", stats: { toolCalls: 0, citations: 0, edits: 0, findings: 0 } },
    ]);
    expect(fake.calls).toEqual([]);
    expect(await roots()).toEqual([]);
  });

  test("signed out fails with provider_unavailable and starts nothing", async () => {
    const cases: [GitHubAuth, RunEvent][] = [
      [testAuth(), failed("provider_unavailable", NOT_SIGNED_IN)],
      [authIn("pending"), failed("provider_unavailable", NOT_SIGNED_IN)],
      // Signed in, but the token couldn't be refreshed: GitHub couldn't be reached.
      [authIn("signed_in"), failed("unavailable", UNREACHABLE)],
    ];
    for (const [auth, event] of cases) {
      const fake = fakeCopilotSdk();
      const h = harness({ snapshot: doc });
      await runnerOn(fake, { auth }).run(h.ctx);
      expect(h.events).toEqual([event]);
      expect(fake.calls).toEqual([]);
      expect(await roots()).toEqual([]);
    }
  });

  test("Stop mid-turn aborts the session, stops the runtime and deletes the root", async () => {
    const streaming = deferred();
    const stopped = deferred();
    const fake = fakeCopilotSdk({
      turn: async (session) => {
        session.delta("Partial ");
        streaming.resolve();
        await stopped.promise;
        session.delta("after Stop");
        session.idle();
      },
    });
    const h = harness({ snapshot: doc });
    const running = runnerOn(fake).run(h.ctx);
    await streaming.promise;
    // As the service stops a run: the run is cancelled, which aborts its signal.
    h.ctx.emit({ type: "run.cancelled" });
    h.abort();
    await running;
    stopped.resolve();
    await fake.turns();

    expect(shapeOf(h.events)).toEqual([
      "step:read:started",
      "step:read:done",
      "step:thinking:started",
      "answer.delta",
      "run.cancelled",
    ]);
    expect(fake.calls).toEqual(["start", "createSession", "send", "abort", "disconnect", "stop"]);
    expect(await roots()).toEqual([]);
  });

  test("an error arriving as the run is stopped adds nothing after the run ends", async () => {
    const fake = fakeCopilotSdk({
      turn: (session) => {
        session.error({ errorType: "rate_limit", statusCode: 429 });
        h.ctx.emit({ type: "run.cancelled" });
        h.abort();
      },
    });
    const h = harness({ snapshot: doc });
    await runnerOn(fake).run(h.ctx);
    await fake.turns();

    expect(shapeOf(h.events)).toEqual([
      "step:read:started",
      "step:read:done",
      "step:thinking:started",
      "run.cancelled",
    ]);
    expect(fake.calls).toEqual(["start", "createSession", "send", "abort", "disconnect", "stop"]);
    expect(await roots()).toEqual([]);
  });

  test("a pane disconnect while a question is open tears down the same way", async () => {
    const asked = deferred();
    let reply: unknown;
    const fake = fakeCopilotSdk({
      turn: async (session) => {
        reply = await session.callTool("ask_question", {
          prompt: "Which side do we act for?",
          options: [{ label: "Customer" }],
          allowFreeText: false,
        });
      },
    });
    const h = harness({
      snapshot: doc,
      onEvent: (event) => {
        if (event.type === "question") asked.resolve();
      },
    });
    const running = runnerOn(fake).run(h.ctx);
    await asked.promise;
    h.ctx.fail("pane_disconnected", "The task pane disconnected.");
    h.abort();
    await running;
    await fake.turns();

    expect(shapeOf(h.events).slice(-3)).toEqual(["step:ask-1:started", "question", "run.failed"]);
    expect(h.events.at(-1)).toEqual(failed("pane_disconnected", "The task pane disconnected."));
    expect(reply).toEqual({ ok: false, reason: "cancelled", hint: expect.any(String) as string });
    expect(fake.calls).toEqual(["start", "createSession", "send", "abort", "disconnect", "stop"]);
    expect(await roots()).toEqual([]);
  });

  test("a 403, a 402, a 429 and a network error map to their codes", async () => {
    const cases: [FakeSessionError, RunEvent][] = [
      [{ errorType: "authorization", statusCode: 403 }, failed("forbidden", FORBIDDEN)],
      [{ errorType: "authorization" }, failed("forbidden", FORBIDDEN)],
      [{ errorType: "quota", statusCode: 402 }, failed("quota_exceeded", QUOTA_EXCEEDED)],
      [{ errorType: "quota" }, failed("quota_exceeded", QUOTA_EXCEEDED)],
      [
        { errorType: "rate_limit", statusCode: 429, errorCode: "user_global_rate_limited" },
        failed("rate_limited", BUSY),
      ],
      [{ errorType: "query" }, failed("unavailable", UNREACHABLE)],
      [{ errorType: "query", statusCode: 503 }, failed("unavailable", UNREACHABLE)],
      [{ errorType: "query", statusCode: 500 }, failed("provider_error", COULDNT_FINISH)],
    ];
    for (const [error, event] of cases) {
      const fake = fakeCopilotSdk({
        turn: (session) => {
          session.delta("Partial ");
          session.error(error);
        },
      });
      const h = harness({ snapshot: doc });
      await runnerOn(fake).run(h.ctx);
      await fake.turns();
      expect(shapeOf(h.events).slice(-3)).toEqual(["answer.delta", "step:thinking:failed", "run.failed"]);
      expect(h.events.at(-1)).toEqual(event);
      expect(fake.calls).toEqual(["start", "createSession", "send", "abort", "disconnect", "stop"]);
      expect(await roots()).toEqual([]);
    }
  });

  test("a run past its time limit is stopped with budget_exceeded", async () => {
    const fake = fakeCopilotSdk({ turn: (session) => session.delta("Reading ") });
    const h = harness({ snapshot: doc });
    await runnerOn(fake, { timeoutMs: 50 }).run(h.ctx);

    expect(shapeOf(h.events).slice(-3)).toEqual(["answer.delta", "step:thinking:failed", "run.failed"]);
    expect(h.events.at(-1)).toEqual(failed("budget_exceeded", OUT_OF_TIME));
    expect(fake.calls).toEqual(["start", "createSession", "send", "abort", "disconnect", "stop"]);
    expect(await roots()).toEqual([]);
  });

  test("Stop or the time limit ends a run whose runtime is starting or creating its session", async () => {
    const phases = [
      ["start", "start"],
      ["session", "createSession"],
    ] as const;
    for (const [hang, call] of phases) {
      for (const ending of ["stop", "timeout"] as const) {
        const fake = fakeCopilotSdk({ hang });
        const h = harness({ snapshot: doc });
        const running = runnerOn(fake, { timeoutMs: ending === "timeout" ? 50 : 60_000 }).run(h.ctx);
        await until(() => fake.calls.includes(call));
        if (ending === "stop") stop(h);
        await running;

        expect(h.events).toEqual(
          ending === "stop" ? [{ type: "run.cancelled" }] : [failed("budget_exceeded", OUT_OF_TIME)],
        );
        expect(await roots()).toEqual([]);
        if (hang === "session") {
          expect(fake.calls).toEqual(["start", "createSession", "stop"]);
        } else {
          // The runtime the run gave up on is stopped once it is up.
          expect(fake.calls).toEqual(["start"]);
          fake.release();
          await until(() => fake.calls.includes("stop"));
          expect(fake.calls).toEqual(["start", "stop"]);
          await until(async () => (await roots()).length === 0);
        }
      }
    }
  });

  test("a runtime or session that doesn't come up within a minute fails the run", async () => {
    vi.useFakeTimers(FAKE_CLOCK);
    const phases = [
      ["start", "runtime_start_timeout", ["start"]],
      ["session", "session_start_timeout", ["start", "createSession", "stop"]],
    ] as const;
    for (const [hang, errorType, calls] of phases) {
      const fake = fakeCopilotSdk({ hang });
      const h = harness({ snapshot: doc });
      await withClock(runnerOn(fake, { timeoutMs: 600_000 }).run(h.ctx));

      expect(h.events).toEqual([failed("provider_error", COULDNT_FINISH)]);
      expect(h.logs.at(-1)?.details).toMatchObject({ errorType, durationMs: expect.any(Number) as number });
      expect(fake.calls).toEqual(calls);
      expect(await roots()).toEqual([]);
    }
  });

  test("teardown stops the runtime and deletes the root when a step fails or hangs, and logs the step", async () => {
    vi.useFakeTimers(FAKE_CLOCK);
    const cases: [FakeCopilotOptions, string[]][] = [
      [{ hang: "abort" }, ["abort"]],
      [{ hang: "disconnect" }, ["disconnect"]],
      [{ failAt: "abort" }, ["abort"]],
      [{ failAt: "disconnect" }, ["disconnect"]],
      [{ stopOutcome: "forced" }, ["stop"]],
      [{ stopOutcome: "failed" }, ["stop", "forceStop"]],
    ];
    for (const [opts, steps] of cases) {
      const fake = fakeCopilotSdk({ ...opts, turn: (session) => session.delta("Partial ") });
      const h = harness({ snapshot: doc });
      const running = runnerOn(fake).run(h.ctx);
      await until(() => answerOf(h.events) !== "");
      stop(h);
      await withClock(running);

      expect(fake.calls).toEqual(["start", "createSession", "send", "abort", "disconnect", "stop"]);
      expect(await roots()).toEqual([]);
      expect(h.logs.filter((entry) => entry.message === "Copilot teardown step failed")).toEqual(
        steps.map((step) => ({ details: { runId: "run-1", step }, message: "Copilot teardown step failed" })),
      );
    }
  });

  test("the runtime failing to start fails the run and leaves no root", async () => {
    const cases: ["start" | "session", string[]][] = [
      ["start", ["start"]],
      ["session", ["start", "createSession", "stop"]],
    ];
    for (const [failAt, calls] of cases) {
      const fake = fakeCopilotSdk({ failAt });
      const h = harness({ snapshot: doc });
      await runnerOn(fake).run(h.ctx);
      expect(h.events).toEqual([failed("provider_error", COULDNT_FINISH)]);
      expect(fake.calls).toEqual(calls);
      expect(await roots()).toEqual([]);
    }
  });

  test("stale roots are removed at boot", async () => {
    const tmp = path.join(parent, "tmp");
    const files = path.join(parent, "agent");
    await fs.mkdir(files);
    await fs.mkdir(path.join(tmp, "counsel-copilot-crashed", "work"), { recursive: true });
    await fs.writeFile(path.join(tmp, "counsel-copilot-crashed", "work", "session.json"), "{}");
    await fs.writeFile(path.join(tmp, "counsel-copilot-notes"), "not a directory");
    await fs.mkdir(path.join(tmp, "other", "counsel-copilot-nested"), { recursive: true });
    const agent = await startAgent({
      config: loadConfig({}, { port: 0, devTokenFile: path.join(files, "dev-token"), threadsDir: files }),
      runners: createRunnerRegistry({}),
      auth: testAuth(),
      copilotModels: { list: () => Promise.resolve([]) },
      catalog,
      library,
      copilotTmpParent: tmp,
    });
    try {
      expect((await fs.readdir(tmp)).sort()).toEqual(["counsel-copilot-notes", "other"]);
      await fs.mkdir(path.join(tmp, "counsel-copilot-left-behind"));
    } finally {
      await agent.stop();
    }
    expect((await fs.readdir(tmp)).sort()).toEqual(["counsel-copilot-notes", "other"]);
    expect(existsSync(path.join(tmp, "other", "counsel-copilot-nested"))).toBe(true);
  });

  test("nothing is logged but ids, counts, codes and durations", async () => {
    const errorMessage = `Rate limited while reading "${PAYMENT}" for ${TOKEN}`;
    const fake = fakeCopilotSdk({
      turn: async (session) => {
        session.delta("The payment clause says thirty days.");
        await session.callTool("cite", { pid: "p1", quote: "sixty (60) days" });
        await session.callTool("propose_edit", {
          pid: "p1",
          find: "thirty (30) days",
          replace: "fifteen (15) days",
          title: "Payment in 15 days",
          rationale: "Customer pays faster.",
        });
        session.error({ errorType: "rate_limit", statusCode: 429, message: errorMessage });
      },
    });
    const h = harness({ snapshot: doc, prompt: PROMPT });
    await runnerOn(fake, { defaultModel: "gpt-default" }).run(h.ctx);
    await fake.turns();

    expect(h.logs).toEqual([
      { details: { runId: "run-1", tool: "cite", reason: "quote_not_found" }, message: "Counsel tool call refused" },
      {
        details: {
          runId: "run-1",
          model: "gpt-default",
          toolCalls: 2,
          suggestions: 1,
          durationMs: expect.any(Number) as number,
          errorType: "rate_limit",
        },
        message: "Copilot run failed",
      },
    ]);
    const logged = JSON.stringify(h.logs);
    for (const secret of [TOKEN, PROMPT, PAYMENT, "thirty", "sixty", "Payment in 15 days", errorMessage, LEGAL_CORE]) {
      expect(logged).not.toContain(secret);
    }
  });
});

describe("a token Copilot refuses", () => {
  const badRefresh = () => Promise.reject(new GitHubOAuthError("GitHub's token refresh", "bad_refresh_token"));
  const signedIn = { state: "signed_in", login: LOGIN, saved: true };

  async function runOn(fake: FakeCopilot, auth: GitHubAuth): Promise<Harness> {
    const h = harness({ snapshot: doc });
    await runnerOn(fake, { auth }).run(h.ctx);
    await fake.turns();
    return h;
  }

  test("mid-run, renewal refused: the sign-in is dropped and the run says to sign in", async () => {
    const refresh = vi.fn(badRefresh);
    const auth = paneSignIn(refresh);
    const h = await runOn(fakeCopilotSdk({ turn: (session) => session.error(UNAUTHORIZED) }), auth);

    expect(h.events.at(-1)).toEqual(failed("provider_unavailable", NOT_SIGNED_IN));
    expect(refresh).toHaveBeenCalledTimes(1);
    expect(await auth.status()).toEqual({ state: "signed_out" });
  });

  test("renewed: the sign-in stays and the run says to try again; the renewed token refused too signs out", async () => {
    const refresh = vi.fn(() => Promise.resolve(tokens(Date.now(), 2)));
    const auth = paneSignIn(refresh);
    const fake = fakeCopilotSdk({ turn: (session) => session.error(UNAUTHORIZED) });

    const first = await runOn(fake, auth);
    expect(first.events.at(-1)).toEqual(failed("sign_in_renewed", SIGN_IN_RENEWED));
    expect(await auth.status()).toEqual(signedIn);

    const second = await runOn(fake, auth);
    expect(fake.starts.map(({ token }) => token)).toEqual(["ghu_access-1", "ghu_access-2"]);
    expect(second.events.at(-1)).toEqual(failed("provider_unavailable", NOT_SIGNED_IN));
    expect(await auth.status()).toEqual({ state: "signed_out" });
    expect(refresh).toHaveBeenCalledTimes(1);
  });

  test("refused as the runtime starts, as the session is created or as the prompt is sent, ends the same", async () => {
    for (const failAt of ["start", "session", "send"] as const) {
      const refresh = vi.fn(() => Promise.resolve(tokens(Date.now(), 2)));
      const auth = paneSignIn(refresh);
      const h = await runOn(fakeCopilotSdk({ failAt, failWith: unauthorizedError() }), auth);

      expect(h.events.at(-1)).toEqual(failed("sign_in_renewed", SIGN_IN_RENEWED));
      expect(refresh).toHaveBeenCalledTimes(1);
      expect(h.logs.at(-1)).toMatchObject({ details: { errorType: "authentication" }, message: "Copilot run failed" });
      expect(await roots()).toEqual([]);
    }
  });

  test("GitHub out of reach to renew it: the sign-in stays and the run says to check the connection", async () => {
    const refresh = vi.fn(() => Promise.reject(new GitHubOAuthError("GitHub's token refresh", "network_error")));
    const auth = paneSignIn(refresh);
    const h = await runOn(fakeCopilotSdk({ turn: (session) => session.error(UNAUTHORIZED) }), auth);

    expect(h.events.at(-1)).toEqual(failed("unavailable", UNREACHABLE));
    expect(await auth.status()).toEqual(signedIn);
  });

  test("a 403 keeps the sign-in and says the account can't use Copilot", async () => {
    const refresh = vi.fn(badRefresh);
    const auth = paneSignIn(refresh);
    const fake = fakeCopilotSdk({ turn: (session) => session.error({ errorType: "authorization", statusCode: 403 }) });
    const h = await runOn(fake, auth);

    expect(h.events.at(-1)).toEqual(failed("forbidden", FORBIDDEN));
    expect(refresh).not.toHaveBeenCalled();
    expect(await auth.status()).toEqual(signedIn);
  });

  test("GITHUB_TOKEN refused is marked so, and the runs after it fail at once", async () => {
    const auth = testAuth({ envToken: TOKEN });
    const fake = fakeCopilotSdk({ turn: (session) => session.error(UNAUTHORIZED) });

    const first = await runOn(fake, auth);
    expect(first.events.at(-1)).toEqual(failed("token_rejected", TOKEN_REJECTED));
    expect(await auth.status()).toEqual({ state: "env", rejected: true });

    const second = await runOn(fake, auth);
    expect(second.events).toEqual([failed("token_rejected", TOKEN_REJECTED)]);
    expect(fake.calls.filter((call) => call === "start")).toHaveLength(1);
  });
});

test("a run that throws is logged as failed", async () => {
  const h = harness({ snapshot: doc });
  await expect(runnerOn(fakeCopilotSdk(), { tmpParent: path.join(parent, "missing") }).run(h.ctx)).rejects.toThrow();
  expect(h.logs.at(-1)).toMatchObject({ details: { errorType: "exception" }, message: "Copilot run failed" });
});
