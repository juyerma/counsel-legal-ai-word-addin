import { mkdir } from "node:fs/promises";
import path from "node:path";
import type { AgentStepEvent, ApiErrorCode, RunEvent } from "@counsel/shared";
import type { SessionEvent } from "@microsoft/copilot-sdk";
import type { GitHubAuth, Rejection } from "../../auth/githubAuth";
import type { LibraryDocument } from "../../library/library";
import {
  contextOf,
  gatherSources,
  missingSourceAnswer,
  settledSources,
  warnOfInjection,
  type SourceStep,
} from "../sources";
import type { AgentRunner, RunContext } from "../types";
import { createRunRoot, sessionOptions } from "./lockdown";
import type { PromptLimits } from "./models";
import { errorTypeOf, kindOf, problemOf, type CopilotProblem, type ProblemKind } from "./problems";
import { buildSystemPrompt, newBoundary, selectionIn, type SystemPromptInput } from "./prompt";
import { CopilotRuntime, race, type Raced } from "./runtime";
import { toSdkTools, type CopilotSdk, type CopilotSessionPort } from "./sdk";
import { estimateTokens, needsSections, outlineOf, planSections, sectionLimit, type Section } from "./sections";
import {
  createCounselTools,
  type CounselTool,
  type CounselToolName,
  type CounselToolOptions,
  type ToolState,
} from "./tools";

export interface CopilotRunnerDeps {
  sdk: CopilotSdk;
  auth: GitHubAuth;
  /** `legal-core.md`, as `loadLegalCore` read it. */
  legalCore: string;
  /** Where each session of a run makes its root, its runtime's home: `os.tmpdir()` in the service. */
  tmpParent: string;
  /** For runs that name no model; with neither, the runtime picks its own default. */
  defaultModel?: string;
  /** A run still going after this long, in one session or several, is stopped and fails with `budget_exceeded`. */
  timeoutMs: number;
  /** `COUNSEL_SECTION_TOKENS`: a run whose system prompt would be longer reviews the document in sections. */
  sectionTokens?: number;
  /** The models' prompt limits; without one for the run's model, sections start past 64,000 tokens. */
  models?: PromptLimits;
}

type Failure = { code: ApiErrorCode; message: string };
type Step = Pick<AgentStepEvent, "stepId" | "kind" | "label">;

/**
 * How a turn ended: the session went idle; Copilot reported a problem, in the session or as the runtime started, made
 * the session or took the prompt; one of those failed without saying why (`errorType` names which); or the run stopped
 * it (`halted`, see `HaltReason`).
 */
type TurnEnd =
  | { kind: "idle" }
  | { kind: "error"; problem: CopilotProblem }
  | { kind: "broken"; errorType: string }
  | { kind: "halted" };

/**
 * Why a session was halted: the run ended (Stop, a pane disconnect, shutdown), ran out of time, or failed when
 * another of its sessions did.
 */
type HaltReason = "run_ended" | "timeout" | "failed";

/** What one session of a run is given, and where its answer goes. */
interface SessionSpec {
  systemPrompt: string;
  tools: CounselTool[];
  /** Called once the session is up, just before the lawyer's prompt is sent: the session's steps start here. */
  onSent(): void;
  /** Each piece of the session's answer; a new assistant message starts with a paragraph break. */
  onText(text: string): void;
}

/** The suggestions and citations of a run of several sessions: numbered across them, each suggestion kept once. */
type Shared = Required<Pick<CounselToolOptions, "ids" | "kept">>;

type SystemPromptFor = (input: Pick<SystemPromptInput, "paragraphs" | "section" | "coverage">) => string;

/** What a session holds while Copilot works, for teardown to release. */
interface Live {
  runtime: CopilotRuntime;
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
const SIGN_IN_RENEWED: Failure = { code: "sign_in_renewed", message: "GitHub renewed Counsel's sign-in. Try again." };
const TOKEN_REJECTED: Failure = {
  code: "token_rejected",
  message: "GitHub refused GITHUB_TOKEN. Replace it in the service's settings.",
};
const FORBIDDEN: Failure = {
  code: "forbidden",
  message: "This GitHub account can't use Copilot. Check its Copilot subscription or your organization's policy.",
};
const QUOTA_EXCEEDED: Failure = {
  code: "quota_exceeded",
  message: "You've reached your Copilot request limit. Try again later or check your Copilot plan.",
};

/** How a run fails once the sign-in has dealt with the token Copilot refused, so that what it says is true. */
const AFTER_REJECTION: Record<Rejection, Failure> = {
  signed_out: NOT_SIGNED_IN,
  renewed: SIGN_IN_RENEWED,
  env: TOKEN_REJECTED,
  unreachable: UNREACHABLE,
};
const FAILURES: Record<Exclude<ProblemKind, "token_refused">, Failure> = {
  forbidden: FORBIDDEN,
  quota: QUOTA_EXCEEDED,
  busy: BUSY,
  unreachable: UNREACHABLE,
  other: COULDNT_FINISH,
};

/** How long the runtime may take to start, and then to create the session. */
const STARTUP_LIMIT_MS = 60_000;
/** How long the session may take to abort, and then to disconnect, before teardown goes on without it. */
const TEARDOWN_STEP_LIMIT_MS = 5_000;

/** How many sections are reviewed at once, each in a runtime and session of its own. */
const MAX_LIVE_SECTIONS = 3;
/** The tools of the pass that looks for missing clauses. */
const COVERAGE_TOOLS: readonly CounselToolName[] = ["propose_paragraph", "cite"];
/** The line the answer of the pass that looks for missing clauses comes under. */
const COVERAGE_TITLE = "Missing clauses";

const MAX_LABEL_LENGTH = 120;
const THINKING: Step = { stepId: "thinking", kind: "thinking", label: "Thinking" };
const DRAFTING: Step = { stepId: "drafting", kind: "writing", label: "Drafting suggestions" };
const COVERAGE: Step = { stepId: "coverage", kind: "thinking", label: "Checking for missing clauses" };

const sectionStep = ({ index, total }: Section): Step => ({
  stepId: `section-${index}`,
  kind: "thinking",
  label: `Reviewing section ${index} of ${total}`,
});

const readStep = (count: number): Step => ({
  stepId: "read",
  kind: "thinking",
  label: `Read the whole document · ${count} ${count === 1 ? "paragraph" : "paragraphs"}`,
});

const clip = (label: string): string =>
  label.length <= MAX_LABEL_LENGTH ? label : `${label.slice(0, MAX_LABEL_LENGTH - 1)}…`;

/** How a call that rejected with `error` ends the turn: as the problem it reports, else as broken (`errorType`). */
function rejectedWith(error: unknown, errorType: string): TurnEnd {
  const problem = problemOf(error);
  return problem === undefined ? { kind: "broken", errorType } : { kind: "error", problem };
}

/** A runtime or session that didn't come up: the run was halted, or it failed or took too long (`errorType`). */
function notStarted(raced: Raced<unknown>, errorType: string): TurnEnd {
  if (raced.kind === "halted") return { kind: "halted" };
  if (raced.kind === "failed") return rejectedWith(raced.error, errorType);
  return { kind: "broken", errorType: raced.kind === "timeout" ? `${errorType}_timeout` : errorType };
}

/**
 * One run on Copilot. Each of its sessions has its own runtime and root, torn down when the session ends however it
 * ends: one session for the whole document, or, for a document too long for one, one for each section and one more
 * that looks for missing clauses.
 */
class CopilotRun {
  /** Each session's tally, in the order the sessions' tools were made. */
  private readonly tallies: ToolState[] = [];
  private readonly kinds = { edits: 0, findings: 0 };
  /** Steps started and not yet done, in the order they started. */
  private readonly open = new Map<string, Step>();
  private readonly startedAt = performance.now();
  private readonly model: string | undefined;
  private errorType: string | undefined;
  /** How many sections the document was reviewed in; undefined when it was reviewed whole. */
  private sections: number | undefined;
  /** "Read the whole document" has been emitted, and "Drafting suggestions" started: each happens once in a run. */
  private read = false;
  private drafting = false;
  /** Part of the answer has been written, so a section's title starts a new paragraph. */
  private answered = false;
  /** The run has emitted its terminal event: nothing may follow it. */
  private ended = false;

  constructor(
    private readonly ctx: RunContext,
    private readonly deps: CopilotRunnerDeps,
  ) {
    this.model = ctx.request.model ?? deps.defaultModel;
  }

  async run(): Promise<void> {
    try {
      await this.prepare();
    } catch (error) {
      this.errorType ??= "exception";
      throw error;
    } finally {
      const details = {
        runId: this.ctx.runId,
        model: this.model ?? "default",
        ...(this.sections === undefined ? {} : { sections: this.sections }),
        toolCalls: this.total("toolCalls"),
        suggestions: this.total("suggestions"),
        durationMs: Math.round(performance.now() - this.startedAt),
        ...(this.errorType === undefined ? {} : { errorType: this.errorType }),
      };
      if (this.errorType === undefined) this.ctx.log.info(details, "Copilot run ended");
      else this.ctx.log.warn(details, "Copilot run failed");
    }
  }

  /**
   * Checks the sign-in and settles the required sources, warning of instructions planted in them or the document, then
   * hands over to Copilot.
   */
  private async prepare(): Promise<void> {
    const { ctx, deps } = this;
    const status = await deps.auth.status();
    if (ctx.signal.aborted) return;
    if (status.state === "signed_out" || status.state === "pending") {
      this.fail(NOT_SIGNED_IN, "not_signed_in");
      return;
    }
    // Refused once, `GITHUB_TOKEN` stays refused until the service restarts with another.
    if (status.state === "env" && status.rejected === true) {
      this.fail(TOKEN_REJECTED, "token_rejected");
      return;
    }

    const gathered = await gatherSources(ctx, { step: (step) => this.instantStep(step) });
    if (gathered === undefined || ctx.signal.aborted) return;
    warnOfInjection(ctx, settledSources(ctx, gathered), (event) => this.emit(event));
    if ("missing" in gathered) {
      this.emit({ type: "answer.delta", text: missingSourceAnswer(ctx, gathered.missing) });
      this.complete();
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
    await this.review(signedIn.token, gathered.sources);
  }

  /**
   * Reviews the document in one session or, when its system prompt would be too long for one, in sections. Every
   * prompt names the paragraphs the lawyer selected.
   */
  private async review(token: string, sources: LibraryDocument[]): Promise<void> {
    const { ctx, deps } = this;
    const boundary = newBoundary();
    const { legalCore } = deps;
    const { selectedPids } = ctx.request.snapshot;
    const systemPrompt: SystemPromptFor = (input) =>
      buildSystemPrompt({
        legalCore,
        agent: ctx.agent,
        sources,
        history: ctx.history,
        boundary,
        selectedPids,
        ...input,
      });
    const whole = systemPrompt({ paragraphs: ctx.snapshot.paragraphs });
    const selection = selectionIn(ctx.snapshot.paragraphs, selectedPids, boundary);
    const sections = await this.sectionsFor(whole, selection);
    if (ctx.signal.aborted) return;
    await this.withinTime((halt) =>
      sections === undefined
        ? this.reviewWhole(halt.signal, token, sources, whole)
        : this.reviewSections(halt, token, sources, sections, systemPrompt, selection.size > 0),
    );
  }

  /**
   * The sections to review when `prompt`, the document's whole system prompt, is too long for one session; else
   * undefined. With a `selection`, only the sections that hold part of it.
   */
  private async sectionsFor(prompt: string, selection: ReadonlySet<string>): Promise<Section[] | undefined> {
    const { deps, model } = this;
    const maxPromptTokens =
      deps.sectionTokens === undefined && model !== undefined ? await deps.models?.promptLimit(model) : undefined;
    if (!needsSections(estimateTokens(prompt), sectionLimit(deps.sectionTokens, maxPromptTokens))) return undefined;
    const sections = planSections(this.ctx.snapshot.paragraphs);
    if (sections.length <= 1) return undefined;
    if (selection.size === 0) return sections;
    return sections.filter(({ paragraphs }) => paragraphs.some(({ pid }) => selection.has(pid)));
  }

  /** Runs `work` with a signal that aborts when the run ends or runs out of time, with that as its reason. */
  private async withinTime(work: (halt: AbortController) => Promise<void>): Promise<void> {
    const { ctx, deps } = this;
    const halt = new AbortController();
    const timer = setTimeout(() => halt.abort("timeout" satisfies HaltReason), deps.timeoutMs);
    const runEnded = (): void => halt.abort("run_ended" satisfies HaltReason);
    ctx.signal.addEventListener("abort", runEnded, { once: true });
    if (ctx.signal.aborted) runEnded();
    try {
      await work(halt);
    } finally {
      clearTimeout(timer);
      ctx.signal.removeEventListener("abort", runEnded);
    }
  }

  /** The whole document in one session, which may ask the lawyer questions; its answer streams as it comes. */
  private async reviewWhole(
    halt: AbortSignal,
    token: string,
    sources: LibraryDocument[],
    systemPrompt: string,
  ): Promise<void> {
    const spec: SessionSpec = {
      systemPrompt,
      tools: this.tools(sources, { allowQuestions: true }),
      onSent: () => {
        this.markRead();
        this.step(THINKING, "started");
      },
      onText: (text) => this.emit({ type: "answer.delta", text }),
    };
    await this.converse(halt, token, spec, (end) => this.end(end, halt.reason as HaltReason | undefined, token));
  }

  /**
   * Reviews each section in a session of its own, at most three at once, then, unless the lawyer `selected` part of
   * the document, looks for missing clauses. Suggestions and citations are numbered across the sessions, and a
   * suggestion two of them make is emitted once. A section's answer is written whole once the section is done, under
   * its title, in section order. A section that fails fails the run and halts the others; a run that fails or runs
   * out of time first writes the answers of the sections that finished.
   */
  private async reviewSections(
    halt: AbortController,
    token: string,
    sources: LibraryDocument[],
    sections: Section[],
    systemPrompt: SystemPromptFor,
    selected: boolean,
  ): Promise<void> {
    this.sections = sections.length;
    const shared: Shared = { ids: { suggestions: 0, citations: 0 }, kept: new Map() };
    const parts = sections.map((section) => ({ section, text: "", done: false, written: false }));
    /**
     * Writes, in section order, the answers of the sections done and not yet written: up to the first section not
     * done or, as the run stops (`past`), past it.
     */
    const writeAnswers = (past = false): void => {
      for (const part of parts) {
        if (!part.done && !past) return;
        if (part.done && !part.written) {
          part.written = true;
          this.answer(part.text, part.section.title);
        }
      }
    };
    /** Ends the run as a section that didn't finish says, keeping what the finished sections wrote. */
    const endKeepingAnswers = async (end: TurnEnd): Promise<void> => {
      writeAnswers(true);
      await this.end(end, halt.signal.reason as HaltReason | undefined, token);
    };

    const reviewSection = (part: (typeof parts)[number]): Promise<void> => {
      const { section } = part;
      const step = sectionStep(section);
      const { index, total, title } = section;
      const spec: SessionSpec = {
        systemPrompt: systemPrompt({ paragraphs: section.paragraphs, section: { index, total, title } }),
        tools: this.tools(sources, { allowQuestions: false, ...shared }),
        onSent: () => {
          this.markRead();
          this.step(step, "started");
        },
        onText: (text) => {
          part.text += text;
        },
      };
      return this.converse(halt.signal, token, spec, async (end) => {
        if (end.kind === "idle") {
          this.step(step, "done");
          part.done = true;
          writeAnswers();
          return;
        }
        // The other sections stop now, not once the sign-in has dealt with a refused token. A section halted by the
        // run keeps the halt's first reason.
        halt.abort("failed" satisfies HaltReason);
        await endKeepingAnswers(end);
      });
    };

    const queue = [...parts];
    let thrown: { error: unknown } | undefined;
    const worker = async (): Promise<void> => {
      for (let part = queue.shift(); part !== undefined && !halt.signal.aborted; part = queue.shift()) {
        try {
          await reviewSection(part);
        } catch (error) {
          thrown ??= { error };
          halt.abort("failed" satisfies HaltReason);
        }
      }
    };
    await Promise.all(Array.from({ length: Math.min(MAX_LIVE_SECTIONS, parts.length) }, worker));
    if (thrown !== undefined) {
      writeAnswers(true);
      throw thrown.error;
    }
    // Halted while no section was live (each was tearing down, say): the run ends as the halt's reason says.
    if (halt.signal.aborted) {
      await endKeepingAnswers({ kind: "halted" });
      return;
    }
    // The lawyer asked about what they selected, not about what the whole document lacks.
    if (selected) {
      this.complete();
      return;
    }
    await this.lookForMissingClauses(halt.signal, token, sources, shared, systemPrompt);
  }

  /**
   * One more session, given the document's outline, that may only propose new paragraphs and cite: it looks for
   * clauses the document is missing. Its answer streams as it comes, under a title of its own.
   */
  private async lookForMissingClauses(
    halt: AbortSignal,
    token: string,
    sources: LibraryDocument[],
    shared: Shared,
    systemPrompt: SystemPromptFor,
  ): Promise<void> {
    let titled = false;
    const spec: SessionSpec = {
      systemPrompt: systemPrompt({ paragraphs: outlineOf(this.ctx.snapshot.paragraphs), coverage: true }),
      tools: this.tools(sources, { allowQuestions: false, only: COVERAGE_TOOLS, insertOnly: true, ...shared }),
      onSent: () => this.step(COVERAGE, "started"),
      onText: (text) => {
        this.answer(text, titled ? undefined : COVERAGE_TITLE);
        titled = true;
      },
    };
    await this.converse(halt, token, spec, (end) => this.end(end, halt.reason as HaltReason | undefined, token));
  }

  /** A session's tools, with a tally of their own for the session's budget. */
  private tools(
    sources: LibraryDocument[],
    opts: Omit<CounselToolOptions, "context" | "onFirstSuggestion">,
  ): CounselTool[] {
    const { ctx } = this;
    const tally: ToolState = { suggestions: 0, citations: 0, toolCalls: 0, drafting: false };
    this.tallies.push(tally);
    return createCounselTools({ ...ctx, sources, emit: (event) => this.emit(event) }, tally, {
      ...opts,
      context: contextOf(ctx, sources),
      onFirstSuggestion: () => {
        if (this.drafting) return;
        this.drafting = true;
        this.step(DRAFTING, "started");
      },
    });
  }

  /**
   * Runs one session in a runtime and root of its own. `ended` hears how its turn ended; then the session is aborted
   * unless it went idle and disconnected, the runtime stopped and the root deleted.
   */
  private async converse(
    halt: AbortSignal,
    token: string,
    spec: SessionSpec,
    ended: (end: TurnEnd) => Promise<void>,
  ): Promise<void> {
    const { ctx, deps } = this;
    const root = await createRunRoot(deps.tmpParent);
    const live: Live = { runtime: new CopilotRuntime({ root, log: ctx.log, runId: ctx.runId }) };
    try {
      const end = await this.turn(live, halt, token, spec);
      live.idle = end.kind === "idle";
      await ended(end);
    } finally {
      await this.teardown(live);
    }
  }

  /** Starts the runtime and the session, sends the lawyer's prompt and passes on the answer until the turn ends. */
  private async turn(live: Live, halt: AbortSignal, token: string, spec: SessionSpec): Promise<TurnEnd> {
    const { ctx, deps } = this;
    let resolveEnded: (end: TurnEnd) => void = () => undefined;
    const ended = new Promise<TurnEnd>((resolve) => (resolveEnded = resolve));
    let over = false;
    // The run's halt outlives the turn, with a run of several sessions: a turn that ends stops listening to it.
    const halted = (): void => finish({ kind: "halted" });
    const finish = (end: TurnEnd): void => {
      if (over) return;
      over = true;
      halt.removeEventListener("abort", halted);
      resolveEnded(end);
    };
    if (halt.aborted) return { kind: "halted" };
    halt.addEventListener("abort", halted, { once: true });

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
        spec.onText(text);
      } else if (event.type === "session.idle" && sent) {
        finish({ kind: "idle" });
      } else if (event.type === "session.error") {
        finish({ kind: "error", problem: event.data });
      }
    };

    try {
      const workingDirectory = path.join(live.runtime.root, "work");
      await mkdir(workingDirectory);
      if (halt.aborted) return { kind: "halted" };
      const started = await live.runtime.start(deps.sdk, token, STARTUP_LIMIT_MS, halt);
      if (started.kind !== "done") return notStarted(started, "runtime_start");
      const client = started.value;

      const options = sessionOptions({
        model: this.model,
        workingDirectory,
        systemPrompt: spec.systemPrompt,
        tools: toSdkTools(spec.tools),
        token,
        onEvent,
      });
      const created = await race(client.createSession(options), STARTUP_LIMIT_MS, halt);
      if (created.kind !== "done") return notStarted(created, "session_start");
      live.session = created.value;

      spec.onSent();
      sent = true;
      // Not awaited: a halt ends the turn even while the runtime is still taking the prompt.
      live.session.send(ctx.request.prompt).catch((error: unknown) => finish(rejectedWith(error, "send")));
      return ended;
    } finally {
      // A turn that never sent the prompt is over once it returns.
      if (!sent) halt.removeEventListener("abort", halted);
    }
  }

  /**
   * Ends the run as the turn ended; a run already ended (Stop, a pane disconnect) gets nothing more. A token Copilot
   * refused (`token`) is reported to the sign-in first, even then.
   */
  private async end(end: TurnEnd, reason: HaltReason | undefined, token: string): Promise<void> {
    switch (end.kind) {
      case "idle":
        this.complete();
        return;
      case "error":
        this.fail(await this.failureOf(end.problem, token), errorTypeOf(end.problem));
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
    const { runtime, session } = live;
    if (session !== undefined) {
      if (!live.idle) await this.teardownStep(runtime, "abort", session.abort());
      await this.teardownStep(runtime, "disconnect", session.disconnect());
    }
    await runtime.teardown();
  }

  private async teardownStep(
    runtime: CopilotRuntime,
    step: "abort" | "disconnect",
    call: Promise<void>,
  ): Promise<void> {
    if ((await race(call, TEARDOWN_STEP_LIMIT_MS)).kind !== "done") runtime.failed(step);
  }

  /** What the run says about `problem`; for a refused token, what the sign-in became once told about it. */
  private async failureOf(problem: CopilotProblem, token: string): Promise<Failure> {
    const kind = kindOf(problem);
    if (kind !== "token_refused") return FAILURES[kind];
    return AFTER_REJECTION[await this.deps.auth.rejected(token)];
  }

  private complete(): void {
    this.closeSteps("done");
    this.emit({ type: "run.completed", stats: this.stats() });
    this.ended = true;
  }

  /** Fails the run, unless it has already ended: the first failure of a run of several sessions is the run's. */
  private fail(failure: Failure, errorType: string): void {
    if (this.ended) return;
    this.errorType = errorType;
    if (this.ctx.signal.aborted) return;
    this.closeSteps("failed");
    this.ended = true;
    this.ctx.fail(failure.code, failure.message);
  }

  /** Writes part of the answer; `title`, on a line of its own, starts a new paragraph before `text`. */
  private answer(text: string, title?: string): void {
    if (text === "") return;
    const heading = title === undefined ? "" : `${this.answered ? "\n\n" : ""}${title}\n`;
    this.answered = true;
    this.emit({ type: "answer.delta", text: `${heading}${text}` });
  }

  /** Emits `event`, unless the run has ended. */
  private emit(event: RunEvent): void {
    if (this.ended || this.ctx.signal.aborted) return;
    if (event.type === "suggestion") {
      if (event.suggestion.kind === "flag") this.kinds.findings += 1;
      else this.kinds.edits += 1;
    }
    this.ctx.emit(event);
  }

  private step(step: Step, status: AgentStepEvent["status"]): void {
    if (status === "started") this.open.set(step.stepId, step);
    else this.open.delete(step.stepId);
    this.emit({ type: "agent.step", ...step, label: clip(step.label), status });
  }

  /** "Read the whole document", done as soon as it starts, once in a run. */
  private markRead(): void {
    if (this.read) return;
    this.read = true;
    const read = readStep(this.ctx.snapshot.paragraphs.length);
    this.step(read, "started");
    this.step(read, "done");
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

  private total(count: "toolCalls" | "suggestions" | "citations"): number {
    return this.tallies.reduce((sum, tally) => sum + tally[count], 0);
  }

  private stats(): Extract<RunEvent, { type: "run.completed" }>["stats"] {
    return { toolCalls: this.total("toolCalls"), citations: this.total("citations"), ...this.kinds };
  }
}

/**
 * Runs agents on GitHub Copilot, locked down (see `sessionOptions`): each session in a runtime of its own, under a
 * root of its own that is deleted when the session ends. The run checks the sign-in, settles the agent's required
 * sources, then streams the model's answer while its tool calls emit suggestions and citations. A document whose
 * system prompt would be too long for one session is reviewed in sections, then checked for missing clauses; with a
 * selection, only the sections that hold it are reviewed (see `reviewSections`). Logs carry the run's id, model,
 * counts, duration and error type only.
 */
export function createCopilotRunner(deps: CopilotRunnerDeps): AgentRunner {
  return { run: (ctx) => new CopilotRun(ctx, deps).run() };
}
