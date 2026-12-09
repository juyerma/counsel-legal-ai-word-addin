import type { CreateSessionOptions, PermissionRequest, SessionEvent } from "@microsoft/copilot-sdk";
import type {
  CopilotClientPort,
  CopilotSdk,
  CopilotSessionPort,
  CopilotStartOptions,
  ModelSummary,
  StopOutcome,
} from "../../src/runner/copilot/sdk";

type SessionErrorData = Extract<SessionEvent, { type: "session.error" }>["data"];
/** A `session.error`'s data; the message defaults to a generic one. */
export type FakeSessionError = Omit<SessionErrorData, "message"> & { message?: string };

/** What the fake runtime does with a prompt. It runs once `send` has resolved, as the real runtime answers later. */
export type Turn = (session: FakeSession, prompt: string) => Promise<void> | void;

/** One session as the runtime drives it: each method sends the session's `onEvent` what the runtime would. */
export interface FakeSession {
  readonly options: CreateSessionOptions;
  /** Streams part of the answer (`assistant.message_delta`) as part of the assistant message `messageId`. */
  delta(text: string, messageId?: string): void;
  /** Streams reasoning and raw model output, which are not the answer. */
  thinking(text: string): void;
  idle(): void;
  error(data: FakeSessionError): void;
  /**
   * Calls a tool as the runtime does: asks the session's permission handler, then runs the tool's own handler.
   * Resolves with what the model reads back, or the refusal.
   */
  callTool(name: string, args: unknown): Promise<unknown>;
  /** The session's permission handler's decision for `request`. */
  permission(request: { kind: string } & Record<string, unknown>): Promise<unknown>;
}

export interface FakeCopilot {
  readonly sdk: CopilotSdk;
  /** What each `start` was given. */
  readonly starts: CopilotStartOptions[];
  readonly sessions: FakeSession[];
  /** The calls made on the SDK (start, createSession, send, abort, disconnect, listModels, stop), in order. */
  readonly calls: string[];
  /** Resolves once every turn started so far has finished its script; rejects if one threw. */
  turns(): Promise<void>;
  /** Lets the call held by `hang` succeed at last. */
  release(): void;
}

/** A call the fake can fail (reject) or hang (never settle, unless released). */
export type FakeCall = "start" | "session" | "send" | "list" | "abort" | "disconnect";

export interface FakeCopilotOptions {
  turn?: Turn;
  failAt?: FakeCall;
  /** What the call `failAt` rejects with; a plain error unless set. */
  failWith?: Error;
  hang?: FakeCall;
  /** What `listModels` returns; none unless set. */
  models?: ModelSummary[];
  /** What `stop` reports; "stopped" unless set. */
  stopOutcome?: StopOutcome;
}

/**
 * A Copilot SDK that never spawns the runtime: it records what it was given and plays each turn from a script. A
 * session's turn does nothing unless `turn` is given, so it never goes idle on its own.
 */
export function fakeCopilotSdk(opts: FakeCopilotOptions = {}): FakeCopilot {
  const starts: CopilotStartOptions[] = [];
  const sessions: FakeSession[] = [];
  const calls: string[] = [];
  const turns: Promise<void>[] = [];
  let events = 0;
  let release = (): void => undefined;

  /** `call`'s result as `opts` scripts it: `value`, a rejection, or a wait for `release`. */
  function settle<T>(call: FakeCall, value: T): Promise<T> {
    if (opts.failAt === call) return Promise.reject(opts.failWith ?? new Error(`The fake runtime failed at ${call}.`));
    if (opts.hang !== call) return Promise.resolve(value);
    return new Promise((resolve) => (release = () => resolve(value)));
  }

  function createSession(options: CreateSessionOptions): CopilotSessionPort {
    const sessionId = `session-${sessions.length + 1}`;
    const send = (type: string, data: Record<string, unknown>): void => {
      events += 1;
      const event = { id: `event-${events}`, parentId: null, timestamp: new Date().toISOString(), type, data };
      options.events?.onEvent?.(event as unknown as SessionEvent);
    };
    const permission = async (request: { kind: string } & Record<string, unknown>): Promise<unknown> => {
      const onRequest = options.permissions?.onRequest;
      if (onRequest === undefined) throw new Error("the session has no permission handler");
      return onRequest(request as unknown as PermissionRequest, { sessionId });
    };
    const session: FakeSession = {
      options,
      delta: (text, messageId = "message-1") => send("assistant.message_delta", { messageId, deltaContent: text }),
      thinking: (text) => {
        send("assistant.reasoning_delta", { reasoningId: "reasoning-1", deltaContent: text });
        send("assistant.streaming_delta", { totalResponseSizeBytes: text.length });
      },
      idle: () => send("session.idle", {}),
      error: (data) => send("session.error", { message: "The model call failed.", ...data }),
      permission,
      async callTool(name, args) {
        const decision = await permission({ kind: "custom-tool", toolName: name, toolDescription: "", args });
        if ((decision as { kind?: string }).kind !== "approve-once") return decision;
        const tool = options.tools?.definitions?.find((definition) => definition.name === name);
        if (tool?.handler === undefined) throw new Error(`the session has no ${name} tool`);
        return tool.handler(args, { sessionId, toolCallId: `call-${events}`, toolName: name, arguments: args });
      },
    };
    sessions.push(session);
    return {
      send(prompt) {
        calls.push("send");
        if (opts.failAt === "send") return settle("send", undefined);
        turns.push(new Promise<void>((resolve) => setImmediate(resolve)).then(() => opts.turn?.(session, prompt)));
        return Promise.resolve();
      },
      abort() {
        calls.push("abort");
        return settle("abort", undefined);
      },
      disconnect() {
        calls.push("disconnect");
        return settle("disconnect", undefined);
      },
      advertisedTools: () =>
        Promise.resolve((options.tools?.definitions ?? []).map((definition) => definition.name).sort()),
    };
  }

  const client: CopilotClientPort = {
    createSession(options) {
      calls.push("createSession");
      return settle("session", createSession(options));
    },
    listModels() {
      calls.push("listModels");
      return settle("list", opts.models ?? []);
    },
    stop() {
      calls.push("stop");
      return Promise.resolve(opts.stopOutcome ?? "stopped");
    },
  };

  const fake: FakeCopilot = {
    sdk: {
      start(options) {
        calls.push("start");
        starts.push(options);
        return settle("start", client);
      },
    },
    starts,
    sessions,
    calls,
    turns: async () => {
      await Promise.all(turns);
    },
    release: () => release(),
  };
  return fake;
}
