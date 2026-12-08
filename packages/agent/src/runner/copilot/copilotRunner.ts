import { mkdir, rm } from "node:fs/promises";
import path from "node:path";
import type { AgentStepEvent, ApiErrorCode, RunEvent } from "@counsel/shared";
import type { SessionEvent } from "@microsoft/copilot-sdk";
import type { GitHubAuth } from "../../auth/githubAuth";
import type { LibraryDocument } from "../../library/library";
import { contextOf, gatherSources, missingSourceAnswer, type SourceStep } from "../sources";
import type { AgentRunner, RunContext } from "../types";
import { createRunRoot, runtimeEnv, sessionOptions } from "./lockdown";
import { buildSystemPrompt, newBoundary } from "./prompt";
import {
  toSdkTools,
  type CopilotClientPort,
  type CopilotSdk,
  type CopilotSessionPort,
  type StopOutcome,
} from "./sdk";
import { createCounselTools, type ToolState } from "./tools";

export interface CopilotRunnerDeps {
  sdk: CopilotSdk;
  auth: GitHubAuth;
  /** `legal-core.md`, as `loadLegalCore` read it. */
  legalCore: string;
  /** Where each run makes its root, the runtime's home for that run: `os.tmpdir()` in the service. */
  tmpParent: string;
  /** For runs that name no model; with neither, the runtime picks its own default. */
  defaultModel?: string;
  /** A run whose Copilot session is still going after this long is stopped and fails with `budget_exceeded`. */
  timeoutMs: number;
}

type Failure = { code: ApiErrorCode; message: string };
type Step = Pick<AgentStepEvent, "stepId" | "kind" | "label">;
type SessionError = Extract<SessionEvent, { type: "session.error" }>["data"];

/**
 * How a turn ended: the session went idle; it reported an error; the runtime couldn't be started, given a session or
 * sent the prompt (`errorType` names which); or the run stopped it (`halted`, see `HaltReason`).
 */
type TurnEnd =
  | { kind: "idle" }
  | { kind: "error"; error: SessionError }
  | { kind: "broken"; errorType: string }
  | { kind: "halted" };

/** Why a session was halted: the run ended (Stop, a pane disconnect, shutdown) or ran out of time. */
type HaltReason = "run_ended" | "timeout";

/** What a run holds while Copilot works, for teardown to release. */
interface Live {
  root: string;
  /** The runtime's start, which may still be going when the run gives up on it. */
  starting?: Promise<CopilotClientPort>;
  client?: CopilotClientPort;
  session?: CopilotSessionPort;
  /** The turn ended with the session idle, so there is nothing to abort. */
  idle?: boolean;
}

const NOT_SIGNED_IN: Failure = {
  code: "provider_unavailable",
  message: "Copilot isn't signed in on this machine. Sign in from Settings.",
};
const BUSY: Failure = { code: "rate_limited", message: "Copilot is busy right now. Try again in a minute." };
const OUT_OF_TIME: Failure = {
  code: "budget_exceeded",
  message: "Counsel read as much as it could. Select a section to go further.",
};
const UNREACHABLE: Failure = {
  code: "unavailable",
  message: "Counsel couldn't reach Copilot. Check your connection and try again.",
};
const COULDNT_FINISH: Failure = {
  code: "provider_error",
  message: "Counsel couldn't finish. Your document wasn't changed.",
};

/** Error types a model call reports when it got no HTTP answer at all. */
const NO_ANSWER_TYPES = new Set(["query", "network", "connection", "timeout"]);
const NETWORK_CODES = new Set(["ECONNREFUSED", "ECONNRESET", "ENOTFOUND", "EAI_AGAIN", "ETIMEDOUT", "ENETUNREACH"]);
/** Gateways answering for a Copilot they couldn't reach. */
const GATEWAY_STATUSES = new Set([502, 503, 504]);

/** How long the runtime may take to start, and then to create the session. */
const STARTUP_LIMIT_MS = 60_000;
/** How long the session may take to abort, and then to disconnect, before teardown goes on without it. */
const TEARDOWN_STEP_LIMIT_MS = 5_000;
/** How long stopping the runtime may take, the kill that follows a stop that doesn't finish included. */
const STOP_LIMIT_MS = 15_000;

const MAX_LABEL_LENGTH = 120;
const THINKING: Step = { stepId: "thinking", kind: "thinking", label: "Thinking" };
const DRAFTING: Step = { stepId: "drafting", kind: "writing", label: "Drafting suggestions" };

const readStep = (count: number): Step => ({
  stepId: "read",
  kind: "thinking",
  label: `Read the whole document · ${count} ${count === 1 ? "paragraph" : "paragraphs"}`,
});

const clip = (label: string): string =>
  label.length <= MAX_LABEL_LENGTH ? label : `${label.slice(0, MAX_LABEL_LENGTH - 1)}…`;

function failureOf({ errorType, errorCode, statusCode }: SessionError): Failure {
  if (statusCode === 401 || statusCode === 403 || errorType === "authentication") return NOT_SIGNED_IN;
  if (statusCode === 429 || errorType === "rate_limit") return BUSY;
  const unreachable =
    statusCode === undefined
      ? NO_ANSWER_TYPES.has(errorType) || NETWORK_CODES.has(errorCode ?? "")
      : GATEWAY_STATUSES.has(statusCode);
  return unreachable ? UNREACHABLE : COULDNT_FINISH;
}

/** How a call settled, or why the run stopped waiting for it: out of time, or halted. */
type Raced<T> = { kind: "done"; value: T } | { kind: "failed" } | { kind: "timeout" } | { kind: "halted" };

/** Waits for `promise`, but no longer than `limitMs`, and not once `halt` aborts. Never rejects. */
function race<T>(promise: Promise<T>, limitMs: number, halt?: AbortSignal): Promise<Raced<T>> {
  return new Promise((resolve) => {
    const done = (raced: Raced<T>): void => {
      clearTimeout(timer);
      halt?.removeEventListener("abort", halted);
      resolve(raced);
    };
    const halted = (): void => done({ kind: "halted" });
    const timer = setTimeout(() => done({ kind: "timeout" }), limitMs);
    if (halt?.aborted) halted();
    else halt?.addEventListener("abort", halted, { once: true });
    promise.then(
      (value) => done({ kind: "done", value }),
      () => done({ kind: "failed" }),
    );
  });
}

/** A runtime or session that didn't come up: the run was halted, or it failed or took too long (`errorType`). */
function notStarted(raced: Raced<unknown>, errorType: string): TurnEnd {
  if (raced.kind === "halted") return { kind: "halted" };
  return { kind: "broken", errorType: raced.kind === "timeout" ? `${errorType}_timeout` : errorType };
}

/** The runtime's error category, which is a short code; anything else is logged as "other". */
const errorTypeOf = ({ errorType }: SessionError): string =>
  /^[a-z][a-z0-9_]{0,39}$/i.test(errorType) ? errorType : "other";

/** One run on Copilot: its own runtime, root and session, torn down when the run ends however it ends. */
class CopilotRun {
  private readonly state: ToolState = { suggestions: 0, citations: 0, toolCalls: 0, drafting: false };
  private readonly kinds = { edits: 0, findings: 0 };
  /** Steps started and not yet done, in the order they started. */
  private readonly open = new Map<string, Step>();
  private readonly startedAt = performance.now();
  private readonly model: string | undefined;
  private errorType: string | undefined;

  constructor(
    private readonly ctx: RunContext,
    private readonly deps: CopilotRunnerDeps,
  ) {
    this.model = ctx.request.model ?? deps.defaultModel;
  }

  async run(): Promise<void> {
    try {
      await this.prepare();
    } finally {
      const details = {
        runId: this.ctx.runId,
        model: this.model ?? "default",
        toolCalls: this.state.toolCalls,
        suggestions: this.state.suggestions,
        durationMs: Math.round(performance.now() - this.startedAt),
        ...(this.errorType === undefined ? {} : { errorType: this.errorType }),
      };
      if (this.errorType === undefined) this.ctx.log.info(details, "Copilot run ended");
      else this.ctx.log.warn(details, "Copilot run failed");
    }
  }

  /** Checks the sign-in and settles the required sources, then hands over to Copilot. */
  private async prepare(): Promise<void> {
    const { ctx, deps } = this;
    const { state } = await deps.auth.status();
    if (ctx.signal.aborted) return;
    if (state === "signed_out" || state === "pending") {
      this.fail(NOT_SIGNED_IN, "not_signed_in");
      return;
    }

    const gathered = await gatherSources(ctx, { step: (step) => this.instantStep(step) });
    if (gathered === undefined || ctx.signal.aborted) return;
    if ("missing" in gathered) {
      ctx.emit({ type: "answer.delta", text: missingSourceAnswer(ctx, gathered.missing) });
      ctx.emit({ type: "run.completed", stats: this.stats() });
      return;
    }

    // Asked for once the lawyer has answered any source question, so the session starts with a fresh token: it has
    // at least 90 minutes left, longer than a session may run.
    const signedIn = await deps.auth.token();
    if (ctx.signal.aborted) return;
    if (signedIn === undefined) {
      // Still signed in, yet no token: refreshing it failed for want of GitHub.
      const after = await deps.auth.status();
      if (ctx.signal.aborted) return;
      if (after.state === "signed_in") this.fail(UNREACHABLE, "token_unavailable");
      else this.fail(NOT_SIGNED_IN, "not_signed_in");
      return;
    }
    await this.converse(signedIn.token, gathered.sources);
  }

  /** Runs one turn in a fresh runtime and session under the run's root, then ends the run and tears it all down. */
  private async converse(token: string, sources: LibraryDocument[]): Promise<void> {
    const { ctx, deps } = this;
    const live: Live = { root: await createRunRoot(deps.tmpParent) };
    const halt = new AbortController();
    const timer = setTimeout(() => halt.abort("timeout" satisfies HaltReason), deps.timeoutMs);
    const runEnded = (): void => halt.abort("run_ended" satisfies HaltReason);
    ctx.signal.addEventListener("abort", runEnded, { once: true });
    if (ctx.signal.aborted) runEnded();
    try {
      const end = await this.turn(live, halt.signal, token, sources);
      live.idle = end.kind === "idle";
      this.end(end, halt.signal.reason as HaltReason | undefined);
    } finally {
      clearTimeout(timer);
      ctx.signal.removeEventListener("abort", runEnded);
      await this.teardown(live);
    }
  }

  /** Starts the runtime and the session, sends the lawyer's prompt and streams the answer until the turn ends. */
  private async turn(live: Live, halt: AbortSignal, token: string, sources: LibraryDocument[]): Promise<TurnEnd> {
    const { ctx, deps } = this;
    let resolveEnded: (end: TurnEnd) => void = () => undefined;
    const ended = new Promise<TurnEnd>((resolve) => (resolveEnded = resolve));
    let over = false;
    const finish = (end: TurnEnd): void => {
      if (over) return;
      over = true;
      resolveEnded(end);
    };
    if (halt.aborted) return { kind: "halted" };
    halt.addEventListener("abort", () => finish({ kind: "halted" }), { once: true });

    let sent = false;
    /** The assistant message the answer's last text came from. */
    let lastMessageId: string | undefined;
    const onEvent = (event: SessionEvent): void => {
      if (over) return;
      if (event.type === "assistant.message_delta" && event.data.deltaContent !== "") {
        const { messageId, deltaContent } = event.data;
        // The model wrote again after a tool call: its new message starts a new paragraph.
        const text = lastMessageId === undefined || messageId === lastMessageId ? deltaContent : `\n\n${deltaContent}`;
        lastMessageId = messageId;
        ctx.emit({ type: "answer.delta", text });
      } else if (event.type === "session.idle" && sent) {
        finish({ kind: "idle" });
      } else if (event.type === "session.error") {
        finish({ kind: "error", error: event.data });
      }
    };

    const workingDirectory = path.join(live.root, "work");
    await mkdir(workingDirectory);
    if (halt.aborted) return { kind: "halted" };
    live.starting = deps.sdk.start({ token, baseDirectory: live.root, env: runtimeEnv(process.env) });
    const started = await race(live.starting, STARTUP_LIMIT_MS, halt);
    if (started.kind !== "done") return notStarted(started, "runtime_start");
    live.client = started.value;

    const tools = createCounselTools({ ...ctx, sources, emit: (event) => this.emit(event) }, this.state, {
      context: contextOf(ctx, sources),
      allowQuestions: true,
      onFirstSuggestion: () => this.step(DRAFTING, "started"),
    });
    const systemPrompt = buildSystemPrompt({
      legalCore: deps.legalCore,
      agent: ctx.agent,
      paragraphs: ctx.snapshot.paragraphs,
      sources,
      history: ctx.history,
      boundary: newBoundary(),
    });
    const options = sessionOptions({
      model: this.model,
      workingDirectory,
      systemPrompt,
      tools: toSdkTools(tools),
      token,
      onEvent,
    });
    const created = await race(live.client.createSession(options), STARTUP_LIMIT_MS, halt);
    if (created.kind !== "done") return notStarted(created, "session_start");
    live.session = created.value;

    const read = readStep(ctx.snapshot.paragraphs.length);
    this.step(read, "started");
    this.step(read, "done");
    this.step(THINKING, "started");
    sent = true;
    // Not awaited: a halt ends the turn even while the runtime is still taking the prompt.
    live.session.send(ctx.request.prompt).catch(() => finish({ kind: "broken", errorType: "send" }));
    return ended;
  }

  /** Ends the run as the turn ended; a run already ended (Stop, a pane disconnect) gets nothing more. */
  private end(end: TurnEnd, reason: HaltReason | undefined): void {
    switch (end.kind) {
      case "idle":
        this.closeSteps("done");
        this.ctx.emit({ type: "run.completed", stats: this.stats() });
        return;
      case "error":
        this.fail(failureOf(end.error), errorTypeOf(end.error));
        return;
      case "broken":
        this.fail(COULDNT_FINISH, end.errorType);
        return;
      case "halted":
        if (reason === "timeout") this.fail(OUT_OF_TIME, "timeout");
    }
  }

  /**
   * Aborts the session unless its turn ended idle, disconnects it, stops the runtime and deletes the root. Each step
   * is bounded in time and runs even if the one before it failed or hung; each failure is logged by step.
   */
  private async teardown(live: Live): Promise<void> {
    const { root, starting, client, session } = live;
    if (session !== undefined) {
      if (!live.idle) await this.teardownStep("abort", session.abort());
      await this.teardownStep("disconnect", session.disconnect());
    }
    if (client !== undefined) {
      await this.stopRuntime(client);
    } else if (starting !== undefined) {
      // A runtime that comes up after the run gave up on it is stopped, then the root it may have written to removed.
      void starting.then(
        async (late) => {
          await this.stopRuntime(late);
          await this.removeRoot(root);
        },
        () => undefined,
      );
    }
    await this.removeRoot(root);
  }

  private async teardownStep(step: "abort" | "disconnect", call: Promise<void>): Promise<void> {
    if ((await race(call, TEARDOWN_STEP_LIMIT_MS)).kind !== "done") this.teardownFailed(step);
  }

  private async stopRuntime(client: CopilotClientPort): Promise<void> {
    const stopped = await race(client.stop(), STOP_LIMIT_MS);
    const outcome: StopOutcome | undefined = stopped.kind === "done" ? stopped.value : undefined;
    if (outcome === "stopped") return;
    this.teardownFailed("stop");
    if (outcome === "failed") this.teardownFailed("forceStop");
  }

  private async removeRoot(root: string): Promise<void> {
    try {
      await rm(root, { recursive: true, force: true });
    } catch {
      this.teardownFailed("remove_root");
    }
  }

  /** Logs which step failed, never why: an error's message can quote the conversation. */
  private teardownFailed(step: string): void {
    this.ctx.log.warn({ runId: this.ctx.runId, step }, "Copilot teardown step failed");
  }

  private fail(failure: Failure, errorType: string): void {
    this.errorType = errorType;
    if (this.ctx.signal.aborted) return;
    this.closeSteps("failed");
    this.ctx.fail(failure.code, failure.message);
  }

  private emit(event: RunEvent): void {
    if (event.type === "suggestion") {
      if (event.suggestion.kind === "flag") this.kinds.findings += 1;
      else this.kinds.edits += 1;
    }
    this.ctx.emit(event);
  }

  private step(step: Step, status: AgentStepEvent["status"]): void {
    if (status === "started") this.open.set(step.stepId, step);
    else this.open.delete(step.stepId);
    this.ctx.emit({ type: "agent.step", ...step, label: clip(step.label), status });
  }

  private closeSteps(status: "done" | "failed"): void {
    for (const step of [...this.open.values()]) this.step(step, status);
  }

  /** A step that is done as soon as it starts; false if the run was stopped. */
  private instantStep(step: SourceStep): Promise<boolean> {
    if (this.ctx.signal.aborted) return Promise.resolve(false);
    this.step(step, "started");
    this.step(step, "done");
    return Promise.resolve(true);
  }

  private stats(): Extract<RunEvent, { type: "run.completed" }>["stats"] {
    const { toolCalls, citations } = this.state;
    return { toolCalls, citations, ...this.kinds };
  }
}

/**
 * Runs agents on GitHub Copilot, locked down (see `sessionOptions`): one runtime and one session per run, under a
 * root of the run's own that is deleted when the run ends. The run checks the sign-in, settles the agent's required
 * sources, then streams the model's answer while its tool calls emit suggestions and citations. Logs carry the run's
 * id, model, counts, duration and error type only.
 */
export function createCopilotRunner(deps: CopilotRunnerDeps): AgentRunner {
  return { run: (ctx) => new CopilotRun(ctx, deps).run() };
}
