import { randomUUID } from "node:crypto";
import {
  AnswerRequest,
  encodeSseEvent,
  SSE_HEARTBEAT,
  StartRunRequest,
  threadTitle,
  type CreateRunResponse,
  type RunEvent,
  type ThreadRunRecord,
} from "@counsel/shared";
import type { FastifyBaseLogger, FastifyInstance, FastifyReply } from "fastify";
import type { AgentCatalog, AgentDefinition } from "../catalog/agentCatalog";
import type { AgentConfig } from "../config";
import { sendApiError } from "../http/apiError";
import type { Library, LibraryDocument } from "../library/library";
import type { ModelCatalog } from "../runner/copilot/models";
import type { AgentRunner, RunContext, RunnerRegistry } from "../runner/types";
import { recordRun, type RunRecording } from "../threads/recorder";
import type { ThreadStore } from "../threads/threadStore";
import { findInjection } from "./injection";
import { toAnswer } from "./questions";
import { isTerminalEvent, type Run } from "./run";
import { createRunStore } from "./runStore";
import { createSnapshotIndex } from "./snapshotIndex";

/** A run carries the whole document (and, later, attachments), so it may be far larger than other requests. */
const RUN_BODY_LIMIT = 25 * 1024 * 1024;

interface RunParams {
  Params: { id: string };
}

/** A flag is a finding; every other suggestion (an edit, an inserted or a deleted paragraph) is an edit. */
function countStats(run: Run): Extract<RunEvent, { type: "run.completed" }>["stats"] {
  const events = run.events.map((entry) => entry.event);
  const kinds = events.flatMap((event) => (event.type === "suggestion" ? [event.suggestion.kind] : []));
  const findings = kinds.filter((kind) => kind === "flag").length;
  const citations = events.filter((event) => event.type === "citation").length;
  return { toolCalls: 0, citations, edits: kinds.length - findings, findings };
}

/**
 * Starts the runner once the create handler has returned. A runner that ends without a terminal event completes
 * the run; one that throws fails it.
 */
async function drive(run: Run, runner: AgentRunner, ctx: RunContext, log: FastifyBaseLogger): Promise<void> {
  await Promise.resolve();
  try {
    await runner.run(ctx);
    if (!run.terminal) run.emit({ type: "run.completed", stats: countStats(run) });
  } catch (error) {
    // A runner waiting on the run (`ctx.ask`) rejects with the signal's reason once the run ends: not a failure.
    if (run.signal.aborted && error === run.signal.reason) return;
    log.error({ runId: run.id, errName: error instanceof Error ? error.name : typeof error }, "runner failed");
    run.fail("server_error", "Unexpected error");
  }
}

/** The run as its thread first saves it: what was asked, and nothing yet from the run itself. */
function newRunRecord(
  runId: string,
  request: StartRunRequest,
  agent: AgentDefinition | undefined,
  sources: LibraryDocument[],
): ThreadRunRecord {
  return {
    runId,
    startedAt: new Date().toISOString(),
    prompt: request.prompt,
    ...(agent === undefined ? {} : { agentId: agent.id }),
    ...(request.matterId === undefined ? {} : { matterId: request.matterId }),
    sources: sources.map(({ id, title, fileName, type }) => ({ id, title, fileName, type })),
    status: "running",
    steps: [],
    answer: "",
    citations: [],
    questions: [],
    suggestions: [],
  };
}

/** `Last-Event-ID` as a non-negative integer; absent means 0, anything else is invalid. */
function parseLastEventId(header: string | string[] | undefined): number | undefined {
  if (header === undefined) return 0;
  return typeof header === "string" && /^\d{1,15}$/.test(header) ? Number(header) : undefined;
}

/** Replays events after `lastEventId`, then streams live ones until the terminal event or the client leaves. */
function streamEvents(run: Run, lastEventId: number, reply: FastifyReply, heartbeatMs: number): void {
  const res = reply.raw;
  // Hijacked responses skip Fastify's header handling, so headers set by hooks (x-correlation-id) are copied.
  for (const [name, value] of Object.entries(reply.getHeaders())) {
    if (value !== undefined) res.setHeader(name, value);
  }
  res.statusCode = 200;
  res.setHeader("content-type", "text/event-stream; charset=utf-8");
  res.setHeader("cache-control", "no-cache");
  res.setHeader("x-accel-buffering", "no");
  res.flushHeaders();

  for (const { id, event } of run.events) if (id > lastEventId) res.write(encodeSseEvent(id, event));
  if (run.terminal) {
    res.end();
    return;
  }

  run.attach();
  const heartbeat = setInterval(() => res.write(SSE_HEARTBEAT), heartbeatMs);
  const unsubscribe = run.subscribe(({ id, event }) => {
    res.write(encodeSseEvent(id, event));
    if (isTerminalEvent(event)) {
      cleanup();
      res.end();
    }
  });
  let closed = false;
  function cleanup(): void {
    if (closed) return;
    closed = true;
    clearInterval(heartbeat);
    unsubscribe();
    run.detach();
  }
  res.on("close", cleanup);
  // The client may have gone before the handler ran, in which case "close" has already fired.
  if (res.destroyed) cleanup();
}

/** A Copilot run may name only a model Copilot lists; when it lists none, any model is left to the runtime to judge. */
async function isKnownModel(copilotModels: ModelCatalog, model: string): Promise<boolean> {
  const models = await copilotModels.list();
  return models.length === 0 || models.some((listed) => listed.id === model);
}

export function registerRunRoutes(
  app: FastifyInstance,
  deps: {
    config: AgentConfig;
    runners: RunnerRegistry;
    copilotModels: ModelCatalog;
    catalog: AgentCatalog;
    library: Library;
    threads: ThreadStore;
  },
): void {
  const { config, runners, copilotModels, catalog, library, threads } = deps;
  const store = createRunStore(config, app.log);
  /** Each run's thread recording, by run id, until it has written the run's final state. */
  const recordings = new Map<string, RunRecording>();

  // Ends every open stream before Fastify closes connections, so `close()` never waits on SSE clients.
  app.addHook("preClose", (done) => {
    store.shutdown();
    done();
  });
  // Every run has ended by now (preClose); `close()` resolves once their final states are saved.
  app.addHook("onClose", async () => {
    await Promise.all([...recordings.values()].map((recording) => recording.done));
  });

  app.post("/v1/runs", { bodyLimit: RUN_BODY_LIMIT }, async (request, reply) => {
    const parsed = StartRunRequest.safeParse(request.body);
    if (!parsed.success) return sendApiError(reply, 400, "protocol_error", "Invalid run request");
    const runRequest = parsed.data;
    const agent = runRequest.agentId === undefined ? undefined : catalog.get(runRequest.agentId);
    if (runRequest.agentId !== undefined && agent === undefined) {
      return sendApiError(reply, 400, "protocol_error", "Unknown agent");
    }
    const sources = runRequest.sourceIds.map((id) => library.get(id));
    if (!sources.every((source): source is LibraryDocument => source !== undefined)) {
      return sendApiError(reply, 400, "protocol_error", "Unknown source");
    }
    const provider = runRequest.provider ?? config.defaultProvider;
    const runner = runners.get(provider);
    if (runner === undefined) return sendApiError(reply, 400, "provider_unavailable", "Provider is not available");
    // Checked before the thread is created or the run recorded, so a refused model leaves nothing behind.
    const { model } = runRequest;
    if (provider === "copilot" && model !== undefined && !(await isKnownModel(copilotModels, model))) {
      return sendApiError(reply, 400, "protocol_error", "Unknown model");
    }

    const thread =
      runRequest.threadId === undefined
        ? await threads.create({
            docKey: runRequest.docKey,
            matterId: runRequest.matterId,
            title: threadTitle({ prompt: runRequest.prompt, agentName: agent?.name }),
          })
        : await threads.get(runRequest.threadId);
    if (thread === undefined) return sendApiError(reply, 404, "thread_not_found", "Thread not found");
    // Copied before this run is added, so it holds only the earlier runs.
    const history = [...thread.runs];
    // The run exists only once its record is saved, so its pane-disconnect clock doesn't count the thread writes.
    const runId = randomUUID();
    if (!(await threads.addRun(thread.id, newRunRecord(runId, runRequest, agent, sources)))) {
      return sendApiError(reply, 404, "thread_not_found", "Thread not found");
    }

    const scenarioHeader = request.headers["x-mock-scenario"];
    const scenario = typeof scenarioHeader === "string" ? scenarioHeader : undefined;
    const run = store.create({ id: runId, provider, scenario });
    const snapshot = createSnapshotIndex(runRequest.snapshot);
    const recording = recordRun(threads, thread.id, run.id, run, snapshot, app.log);
    recordings.set(run.id, recording);
    void recording.done.then(() => recordings.delete(run.id));

    run.emit({
      type: "run.started",
      runId: run.id,
      ...(agent === undefined ? {} : { agentId: agent.id }),
      provider,
      ...(runRequest.model === undefined ? {} : { model: runRequest.model }),
    });
    const { places } = findInjection([
      ...runRequest.snapshot.paragraphs.map((paragraph) => paragraph.text),
      ...sources.map((source) => source.text),
    ]);
    if (places > 0) run.emit({ type: "warning", code: "injection_suspected", detail: String(places) });
    request.log.info(
      {
        runId: run.id,
        threadId: thread.id,
        provider,
        agentId: agent?.id,
        paragraphs: runRequest.snapshot.paragraphs.length,
        sources: sources.length,
      },
      "run created",
    );

    const ctx: RunContext = {
      runId: run.id,
      request: runRequest,
      agent,
      sources,
      history,
      library,
      snapshot,
      scenario,
      emit: (event) => run.emit(event),
      fail: (code, message) => run.fail(code, message),
      ask: (questions) => run.questions.open(questions),
      signal: run.signal,
      log: app.log,
    };
    void drive(run, runner, ctx, app.log);

    const body: CreateRunResponse = { runId: run.id, threadId: thread.id };
    return reply.code(201).send(body);
  });

  app.get<RunParams>("/v1/runs/:id/events", (request, reply) => {
    const run = store.get(request.params.id);
    if (run === undefined) return sendApiError(reply, 404, "run_not_found", "Run not found");
    const lastEventId = parseLastEventId(request.headers["last-event-id"]);
    if (lastEventId === undefined) return sendApiError(reply, 400, "protocol_error", "Invalid Last-Event-ID");
    reply.hijack();
    streamEvents(run, lastEventId, reply, config.heartbeatMs);
    return reply;
  });

  app.post<RunParams>("/v1/runs/:id/cancel", (request, reply) => {
    const run = store.get(request.params.id);
    if (run === undefined) return sendApiError(reply, 404, "run_not_found", "Run not found");
    if (!run.terminal) {
      request.log.info({ runId: run.id }, "run cancelled");
      run.cancel();
    }
    return reply.code(202).send();
  });

  app.post<RunParams>("/v1/runs/:id/answers", (request, reply) => {
    const run = store.get(request.params.id);
    if (run === undefined) return sendApiError(reply, 404, "run_not_found", "Run not found");
    const parsed = AnswerRequest.safeParse(request.body);
    if (!parsed.success) return sendApiError(reply, 400, "protocol_error", "Invalid answer");
    if (run.terminal) return sendApiError(reply, 409, "run_finished", "The run has finished");
    const outcome = run.questions.answer(parsed.data);
    if (outcome === "unknown_question") return sendApiError(reply, 409, "protocol_error", "This question isn't open");
    if (outcome === "bad_answer") return sendApiError(reply, 400, "protocol_error", "Invalid answer");
    recordings.get(run.id)?.recordAnswer(parsed.data.questionId, toAnswer(parsed.data));
    request.log.info({ runId: run.id, questionId: parsed.data.questionId }, "question answered");
    return reply.code(202).send({});
  });
}
