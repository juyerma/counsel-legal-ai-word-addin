import { CounselError } from "@counsel/office-gateway";
import {
  AgentsResponse,
  type AnswerRequest,
  ApiError,
  CreateRunResponse,
  GitHubAuthStatus,
  LibraryDoc,
  type LibraryDocumentType,
  LibrarySearchResponse,
  MattersResponse,
  ProvidersResponse,
  RunEvent,
  SseParser,
  type StartRunRequest,
  type SuggestionStatusUpdate,
  Thread,
  ThreadsResponse,
} from "@counsel/shared";
import type { z } from "zod";

export type StreamedEvent = { id: number; event: RunEvent };

/** A Library search: `q` may be empty; each filter is left out when unset. */
export type LibrarySearchQuery = { q: string; matter?: string; type?: LibraryDocumentType; limit?: number };

/** Which saved threads to list: those of one document, or that ran one agent; each filter is left out when unset. */
export type ThreadFilter = { docKey?: string; agentId?: string };

export interface ApiClient {
  createRun(req: StartRunRequest, opts?: { scenario?: string }): Promise<CreateRunResponse>;
  /**
   * Yields each event once, in id order, until a terminal event. Reconnects with `Last-Event-ID` when the stream
   * ends early or the network fails; throws a `CounselError` (or the abort reason once `signal` aborts).
   */
  streamEvents(runId: string, opts: { lastEventId?: number; signal: AbortSignal }): AsyncIterable<StreamedEvent>;
  cancelRun(runId: string): Promise<void>;
  /** Answers one of the run's open clarifying questions. */
  answerQuestion(runId: string, body: AnswerRequest): Promise<void>;
  getProviders(): Promise<ProvidersResponse>;
  /** The agent catalog. */
  getAgents(): Promise<AgentsResponse>;
  /** The matters the Library files documents under. */
  getMatters(): Promise<MattersResponse>;
  searchLibrary(query: LibrarySearchQuery): Promise<LibrarySearchResponse>;
  /** A Library document with its text. */
  getLibraryDoc(id: string): Promise<LibraryDoc>;
  /** The saved threads, the most recently updated first. */
  listThreads(filter?: ThreadFilter): Promise<ThreadsResponse>;
  getThread(id: string): Promise<Thread>;
  /** Deletes the saved thread; the changes its runs applied stay in the document. */
  deleteThread(id: string): Promise<void>;
  /** Saves a suggestion's view in its thread, replacing the one saved: send it whole. */
  updateSuggestion(threadId: string, suggestionId: string, body: SuggestionStatusUpdate): Promise<void>;
  /** Where the service's GitHub sign-in stands. */
  getGitHubAuth(): Promise<GitHubAuthStatus>;
  /**
   * Starts signing the service in to GitHub: pending, with the code to enter on GitHub. The service refuses (409) when
   * it is signed in already or uses its own `GITHUB_TOKEN`.
   */
  startGitHubSignIn(): Promise<GitHubAuthStatus>;
  /** Stops a pending sign-in. */
  cancelGitHubSignIn(): Promise<GitHubAuthStatus>;
  signOutGitHub(): Promise<GitHubAuthStatus>;
}

export type ApiClientOptions = {
  /** e.g. `/api/v1`. */
  baseUrl: string;
  token: string;
  fetchImpl?: typeof fetch;
  /** Waits before a reconnect; injectable for tests. */
  sleep?: (ms: number, signal: AbortSignal) => Promise<void>;
};

/** Delays before each stream reconnect; the stream gives up after the last one fails. */
export const RECONNECT_DELAYS_MS: readonly number[] = [500, 1000, 2000];

/** What `CounselError.debug` holds for errors from the agent API. */
export type ApiErrorDebug = { status?: number; code?: string; correlationId?: string; cause?: unknown };

/** The agent's correlation id for a failed request, to show the user as a reference. */
export function correlationIdOf(error: unknown): string | undefined {
  if (!(error instanceof CounselError) || typeof error.debug !== "object" || error.debug === null) return undefined;
  const { correlationId } = error.debug as ApiErrorDebug;
  return typeof correlationId === "string" ? correlationId : undefined;
}

/**
 * The Counsel service is gone: unreachable, or it no longer accepts this pane's token (the agent restarted with a
 * new one). Only a fresh service config can help.
 */
export function isServiceLost(error: unknown): boolean {
  if (!(error instanceof CounselError)) return false;
  if (error.kind === "network") return true;
  if (error.kind !== "api" || typeof error.debug !== "object" || error.debug === null) return false;
  return (error.debug as ApiErrorDebug).code === "unauthenticated";
}

/** The service answered 404: what the request named isn't there. */
export function isNotFound(error: unknown): boolean {
  return statusOf(error) === 404;
}

/** The service answered 409: it refuses the request as things stand. */
export function isConflict(error: unknown): boolean {
  return statusOf(error) === 409;
}

function statusOf(error: unknown): number | undefined {
  if (!(error instanceof CounselError) || error.kind !== "api") return undefined;
  const debug = error.debug as ApiErrorDebug | null | undefined;
  return typeof debug === "object" ? debug?.status : undefined;
}

const TERMINAL_EVENTS: ReadonlySet<RunEvent["type"]> = new Set(["run.completed", "run.failed", "run.cancelled"]);

/** The Counsel service can't be reached. Its message is the generic one: `run.failed.unavailable` is Copilot's. */
function networkError(debug: ApiErrorDebug): CounselError {
  return new CounselError({
    kind: "network",
    userMessageKey: "run.failed.generic",
    retryable: true,
    message: "Counsel service unreachable",
    debug,
  });
}

function protocolError(what: string, debug?: unknown): CounselError {
  return new CounselError({
    kind: "protocol",
    userMessageKey: "run.failed.protocol_error",
    message: `Invalid ${what} from the Counsel service`,
    debug,
  });
}

function isAbort(error: unknown, signal?: AbortSignal): boolean {
  return signal?.aborted === true || (error instanceof Error && error.name === "AbortError");
}

/**
 * A non-2xx response. Every agent error carries an `ApiError` body, so a response without one (such as the dev
 * proxy's 500 while the agent is down) didn't come from the agent and counts as a network failure.
 */
async function errorFromResponse(res: Response): Promise<CounselError> {
  const headerId = res.headers.get("x-correlation-id") ?? undefined;
  let body: unknown;
  try {
    body = await res.json();
  } catch {
    body = undefined;
  }
  const parsed = ApiError.safeParse(body);
  if (!parsed.success) return networkError({ status: res.status, correlationId: headerId });
  const { code, correlationId } = parsed.data;
  return new CounselError({
    kind: "api",
    userMessageKey: `run.failed.${code}`,
    message: `Counsel service error ${code} (${res.status})`,
    debug: { status: res.status, code, correlationId } satisfies ApiErrorDebug,
  });
}

function defaultSleep(ms: number, signal: AbortSignal): Promise<void> {
  return new Promise((resolve, reject) => {
    if (signal.aborted) {
      reject(signal.reason as Error);
      return;
    }
    const onAbort = () => {
      clearTimeout(timer);
      reject(signal.reason as Error);
    };
    const timer = setTimeout(() => {
      signal.removeEventListener("abort", onAbort);
      resolve();
    }, ms);
    signal.addEventListener("abort", onAbort, { once: true });
  });
}

function parseEvent(raw: { id: number | null; data: string }): StreamedEvent {
  if (raw.id === null) throw protocolError("event id");
  let json: unknown;
  try {
    json = JSON.parse(raw.data);
  } catch {
    throw protocolError("event", { id: raw.id });
  }
  const parsed = RunEvent.safeParse(json);
  if (!parsed.success) throw protocolError("event", { id: raw.id, issues: parsed.error.issues });
  return { id: raw.id, event: parsed.data };
}

/** An `ApiClient` that forwards every call to the client `use` last gave it, so its holders keep it across a reconnect. */
export type SwitchableApiClient = ApiClient & { use(next: ApiClient): void };

export function createSwitchableApiClient(initial: ApiClient): SwitchableApiClient {
  let current = initial;
  return {
    use(next) {
      current = next;
    },
    createRun: (req, runOpts) => current.createRun(req, runOpts),
    streamEvents: (runId, streamOpts) => current.streamEvents(runId, streamOpts),
    cancelRun: (runId) => current.cancelRun(runId),
    answerQuestion: (runId, body) => current.answerQuestion(runId, body),
    getProviders: () => current.getProviders(),
    getAgents: () => current.getAgents(),
    getMatters: () => current.getMatters(),
    searchLibrary: (query) => current.searchLibrary(query),
    getLibraryDoc: (id) => current.getLibraryDoc(id),
    listThreads: (filter) => current.listThreads(filter),
    getThread: (id) => current.getThread(id),
    deleteThread: (id) => current.deleteThread(id),
    updateSuggestion: (threadId, suggestionId, body) => current.updateSuggestion(threadId, suggestionId, body),
    getGitHubAuth: () => current.getGitHubAuth(),
    startGitHubSignIn: () => current.startGitHubSignIn(),
    cancelGitHubSignIn: () => current.cancelGitHubSignIn(),
    signOutGitHub: () => current.signOutGitHub(),
  };
}

export function createApiClient(opts: ApiClientOptions): ApiClient {
  const baseUrl = opts.baseUrl.replace(/\/+$/, "");
  // Called as a plain function: browsers throw "Illegal invocation" when fetch is called on another object.
  const fetchImpl: typeof fetch = opts.fetchImpl ?? ((input, init) => fetch(input, init));
  const sleep = opts.sleep ?? defaultSleep;
  const auth = { authorization: `Bearer ${opts.token}` };
  const runUrl = (runId: string, rest: string) => `${baseUrl}/runs/${encodeURIComponent(runId)}${rest}`;
  const threadPath = (threadId: string, rest = "") => `/threads/${encodeURIComponent(threadId)}${rest}`;
  const getJson = <S extends z.ZodType>(schema: S, path: string) =>
    sendJson(schema, `${baseUrl}${path}`, { headers: auth });
  // No body and no JSON content-type: the agent rejects an empty JSON body.
  const authCall = (method: "POST" | "DELETE", path: string) =>
    sendJson(GitHubAuthStatus, `${baseUrl}${path}`, { method, headers: auth });

  async function send(url: string, init: RequestInit): Promise<Response> {
    let res: Response;
    try {
      res = await fetchImpl(url, init);
    } catch (error) {
      if (isAbort(error, init.signal ?? undefined)) throw error;
      throw networkError({ cause: error });
    }
    if (!res.ok) throw await errorFromResponse(res);
    return res;
  }

  async function sendJson<S extends z.ZodType>(schema: S, url: string, init: RequestInit): Promise<z.output<S>> {
    const res = await send(url, init);
    let body: unknown;
    try {
      body = await res.json();
    } catch {
      throw protocolError("response");
    }
    const parsed = schema.safeParse(body);
    if (!parsed.success) throw protocolError("response", { issues: parsed.error.issues });
    return parsed.data;
  }

  const postJson = (body: unknown, headers: Record<string, string> = {}): RequestInit => ({
    method: "POST",
    headers: { ...auth, "content-type": "application/json", ...headers },
    body: JSON.stringify(body),
  });

  async function* streamEvents(
    runId: string,
    { lastEventId = 0, signal }: { lastEventId?: number; signal: AbortSignal },
  ): AsyncGenerator<StreamedEvent> {
    let lastId = lastEventId;
    let reconnects = 0;
    for (;;) {
      let failure: CounselError;
      try {
        const res = await send(runUrl(runId, "/events"), {
          headers: { ...auth, accept: "text/event-stream", ...(lastId > 0 ? { "last-event-id": String(lastId) } : {}) },
          signal,
        });
        if (!res.body) throw networkError({ status: res.status });
        // A fresh decoder and parser per connection: a partial event or character from a dropped stream must
        // never leak into the next one.
        const decoder = new TextDecoder();
        const parser = new SseParser();
        const reader = res.body.getReader();
        try {
          for (;;) {
            const { done, value } = await reader.read();
            if (done) break;
            for (const raw of parser.push(decoder.decode(value, { stream: true }))) {
              const item = parseEvent(raw);
              if (item.id <= lastId) continue;
              lastId = item.id;
              reconnects = 0;
              yield item;
              if (TERMINAL_EVENTS.has(item.event.type)) return;
            }
          }
        } finally {
          await reader.cancel().catch(() => undefined);
        }
        failure = networkError({ status: res.status });
      } catch (error) {
        signal.throwIfAborted();
        if (error instanceof CounselError && error.kind !== "network") throw error;
        // Anything else (a dropped connection mid-read, a proxy error) is a network failure: reconnect.
        failure = error instanceof CounselError ? error : networkError({ cause: error });
      }
      signal.throwIfAborted();
      const delay = RECONNECT_DELAYS_MS[reconnects];
      if (delay === undefined) throw failure;
      reconnects++;
      await sleep(delay, signal);
    }
  }

  return {
    createRun: (req, runOpts) =>
      sendJson(
        CreateRunResponse,
        `${baseUrl}/runs`,
        postJson(req, runOpts?.scenario ? { "x-mock-scenario": runOpts.scenario } : {}),
      ),
    streamEvents,
    async cancelRun(runId) {
      // No body and no JSON content-type: the agent rejects an empty JSON body.
      await send(runUrl(runId, "/cancel"), { method: "POST", headers: auth });
    },
    async answerQuestion(runId, body) {
      await send(runUrl(runId, "/answers"), postJson(body));
    },
    getProviders: () => getJson(ProvidersResponse, "/providers"),
    getAgents: () => getJson(AgentsResponse, "/agents"),
    getMatters: () => getJson(MattersResponse, "/library/matters"),
    searchLibrary({ q, matter, type, limit }) {
      // The service refuses an empty filter, so an unset one is left out rather than sent empty.
      const params = new URLSearchParams({ q });
      if (matter) params.set("matter", matter);
      if (type) params.set("type", type);
      if (limit !== undefined) params.set("limit", String(limit));
      return getJson(LibrarySearchResponse, `/library/search?${params.toString()}`);
    },
    getLibraryDoc: (id) => getJson(LibraryDoc, `/library/docs/${encodeURIComponent(id)}`),
    listThreads({ docKey, agentId } = {}) {
      // The service refuses an empty filter, so an unset one is left out rather than sent empty.
      const params = new URLSearchParams();
      if (docKey) params.set("docKey", docKey);
      if (agentId) params.set("agentId", agentId);
      const query = params.toString();
      return getJson(ThreadsResponse, query === "" ? "/threads" : `/threads?${query}`);
    },
    getThread: (id) => getJson(Thread, threadPath(id)),
    async deleteThread(id) {
      await send(`${baseUrl}${threadPath(id)}`, { method: "DELETE", headers: auth });
    },
    async updateSuggestion(threadId, suggestionId, body) {
      const path = threadPath(threadId, `/suggestions/${encodeURIComponent(suggestionId)}`);
      await send(`${baseUrl}${path}`, postJson(body));
    },
    getGitHubAuth: () => getJson(GitHubAuthStatus, "/auth/github"),
    startGitHubSignIn: () => authCall("POST", "/auth/github/device"),
    cancelGitHubSignIn: () => authCall("DELETE", "/auth/github/device"),
    signOutGitHub: () => authCall("DELETE", "/auth/github"),
  };
}
