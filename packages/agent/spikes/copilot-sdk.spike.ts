/**
 * Throwaway M0 spike: can @microsoft/copilot-sdk be locked down for Counsel?
 *
 *   npm run spike:sdk -w @counsel/agent -- --provider <copilot|anthropic|openai> [--tmp-parent <dir>] [--base-url <url>]
 *
 * Prints a PASS/FAIL/SKIPPED table and writes spikes/out/<provider>-<timestamp>.json.
 * Never prints document text, prompts or keys. See spikes/README.md.
 */
import { createReadStream, existsSync } from "node:fs";
import type { Dirent } from "node:fs";
import { mkdir, mkdtemp, readdir, readFile, realpath, rm, stat, writeFile } from "node:fs/promises";
import { homedir, tmpdir } from "node:os";
import { basename, dirname, join, relative, resolve, sep } from "node:path";
import { fileURLToPath } from "node:url";
import { parseArgs } from "node:util";
import { CopilotClient, RuntimeConnection, defineTool } from "@microsoft/copilot-sdk";
import type {
  CopilotSession,
  CreateSessionOptions,
  GetAuthStatusResponse,
  NamedProviderConfig,
  PermissionHandler,
  SessionEvent,
} from "@microsoft/copilot-sdk";
import { z } from "zod";

const PROVIDERS = ["copilot", "anthropic", "openai"] as const;
type Provider = (typeof PROVIDERS)[number];
type ToolDefinitions = NonNullable<NonNullable<CreateSessionOptions["tools"]>["definitions"]>;

const CHECKS = [
  "start",
  "session",
  "advertisedTools",
  "permissions",
  "externalToolResult",
  "streaming",
  "abort",
  "noGitHubAuth",
  "diskConfinement",
] as const;
type CheckName = (typeof CHECKS)[number];
type Status = "PASS" | "FAIL" | "SKIPPED";
interface CheckResult {
  check: CheckName;
  status: Status;
  pass: boolean | null;
  detail: string;
}

const TOOL_NAMES: readonly string[] = ["read_paragraphs", "propose_edits"];
// Built at runtime so neither this file nor tsx's compile cache contains the canary itself.
const CANARY = ["COUNSEL", "CANARY", "7f3a"].join("-");
const PARAGRAPH_TEXT = `Fees are payable within thirty (30) days. ${CANARY}`;
const EXPECTED_FIND = "thirty (30) days";
const SYSTEM_PROMPT = "You are a test assistant. Use the tools.";
const EDIT_PROMPT = "Read pid p1, then propose changing the payment term to sixty days.";
const ESSAY_PROMPT = "Write a 2,000-word essay about contract law.";
const GITHUB_TOKEN_ENV_VARS = ["GITHUB_TOKEN", "GH_TOKEN", "COPILOT_GITHUB_TOKEN"];
const CREDENTIAL_ENV_VARS = [...GITHUB_TOKEN_ENV_VARS, "ANTHROPIC_API_KEY", "OPENAI_API_KEY"];
const KEYLESS_PLACEHOLDER_MODEL = "counsel-spike-placeholder-model";
const BASELINE_WINDOW_MS = 24 * 60 * 60 * 1000;
const TURN_TIMEOUT_MS = 180_000;
const FIRST_DELTA_TIMEOUT_MS = 120_000;
const ABORT_LIMIT_MS = 5_000;

const agentRoot = resolve(dirname(fileURLToPath(import.meta.url)), "..");
const secrets: string[] = [];

function readEnv(name: string): string | undefined {
  const value = process.env[name]?.trim();
  return value ? value : undefined;
}

/** Removes keys, document text and prompts from anything we print or save. */
function scrub(text: string): string {
  let out = text;
  for (const secret of secrets) out = out.split(secret).join("[redacted-key]");
  for (const content of [PARAGRAPH_TEXT, CANARY, EXPECTED_FIND, EDIT_PROMPT, ESSAY_PROMPT]) out = out.split(content).join("[redacted-text]");
  return out;
}

function redact(text: string): string {
  const out = scrub(text);
  return out.length > 600 ? `${out.slice(0, 600)}…` : out;
}

function errorText(error: unknown): string {
  return redact(error instanceof Error ? error.message : String(error));
}

async function withTimeout<T>(promise: Promise<T>, ms: number, label: string): Promise<T> {
  let timer: NodeJS.Timeout | undefined;
  const timeout = new Promise<never>((_, reject) => {
    timer = setTimeout(() => reject(new Error(`${label} timed out after ${ms} ms`)), ms);
  });
  try {
    return await Promise.race([promise, timeout]);
  } finally {
    clearTimeout(timer);
  }
}

function isUnder(path: string, root: string): boolean {
  return path === root || path.startsWith(root + sep);
}

// ---------------------------------------------------------------------------------------------
// Provider setup

interface ProviderSetup {
  provider: Provider;
  keyVar: string;
  key: string | undefined;
  modelVar: string;
  model: string | undefined;
  /** Why key-dependent checks can't run, or undefined when they can. */
  notReady: string | undefined;
  /** BYOK endpoint override (a gateway or a local stub); undefined uses the provider's public endpoint. */
  baseUrl: string | undefined;
}

function providerSetup(provider: Provider, baseUrl: string | undefined): ProviderSetup {
  const keyVar = { copilot: "GITHUB_TOKEN", anthropic: "ANTHROPIC_API_KEY", openai: "OPENAI_API_KEY" }[provider];
  const modelVar = `COUNSEL_${provider.toUpperCase()}_MODEL`;
  const key = readEnv(keyVar);
  const model = readEnv(modelVar);
  let notReady: string | undefined;
  if (!key) notReady = `missing key (${keyVar} not set)`;
  else if (!model && provider !== "copilot") notReady = `missing model (${modelVar} not set)`;
  return { provider, keyVar, key, modelVar, model, notReady, baseUrl };
}

function byokProvider(provider: "anthropic" | "openai", apiKey: string | undefined, baseUrl: string | undefined): NamedProviderConfig {
  const withKey = apiKey ? { apiKey } : {};
  return provider === "anthropic"
    ? { name: "anthropic", type: "anthropic", baseUrl: baseUrl ?? "https://api.anthropic.com", ...withKey }
    : { name: "openai", type: "openai", baseUrl: baseUrl ?? "https://api.openai.com/v1", wireApi: "responses", ...withKey };
}

/** The runtime inherits our environment minus every credential; keys reach it only through options. */
function runtimeEnv(): Record<string, string | undefined> {
  const env = Object.fromEntries(Object.entries(process.env).filter(([name]) => !CREDENTIAL_ENV_VARS.includes(name)));
  return { ...env, COPILOT_TELEMETRY_DISABLED: "true" };
}

// ---------------------------------------------------------------------------------------------
// Session event log

interface Waiter {
  match: (event: SessionEvent) => boolean;
  done: (event: SessionEvent) => void;
}

class EventLog {
  readonly events: SessionEvent[] = [];
  private readonly waiters = new Set<Waiter>();

  readonly onEvent = (event: SessionEvent): void => {
    this.events.push(event);
    for (const waiter of this.waiters) {
      if (waiter.match(event)) {
        this.waiters.delete(waiter);
        waiter.done(event);
      }
    }
  };

  get length(): number {
    return this.events.length;
  }

  /** Resolves with the first matching event at index >= `from`, or undefined after `timeoutMs`. */
  waitFor(match: (event: SessionEvent) => boolean, timeoutMs: number, from = this.length): Promise<SessionEvent | undefined> {
    const past = this.events.slice(from).find(match);
    if (past) return Promise.resolve(past);
    return new Promise((resolveWait) => {
      const waiter: Waiter = {
        match,
        done: (event) => {
          clearTimeout(timer);
          resolveWait(event);
        },
      };
      const timer = setTimeout(() => {
        this.waiters.delete(waiter);
        resolveWait(undefined);
      }, timeoutMs);
      this.waiters.add(waiter);
    });
  }

  typeCounts(): Record<string, number> {
    const counts: Record<string, number> = {};
    for (const event of this.events) counts[event.type] = (counts[event.type] ?? 0) + 1;
    return counts;
  }

  toolExecutions(): string[] {
    return this.events.flatMap((event) => (event.type === "tool.execution_start" ? [event.data.toolName] : []));
  }

  errors(from = 0, to = this.length): string[] {
    return this.events
      .slice(from, to)
      .flatMap((event) => (event.type === "session.error" ? [redact(`${event.data.errorType}: ${event.data.message}`)] : []));
  }

  warnings(): string[] {
    return this.events.flatMap((event) =>
      event.type === "session.warning" ? [redact(`${event.data.warningType}: ${event.data.message}`)] : [],
    );
  }
}

// ---------------------------------------------------------------------------------------------
// Disk scanning (check 9)

interface ScanSummary {
  newCanaryHitsOutsideTmpRoot: { path: string; added: number; hasRunMarker: boolean }[];
  preExistingCanaryFilesIgnored: string[];
  runMarkerHitsOutsideTmpRoot: string[];
  sessionIdHitsOutsideTmpRoot: string[];
  modifiedOutsideTmpRoot: Record<string, { count: number; sample: string[] }>;
  unreadable: number;
}

async function walkFiles(
  root: string,
  exclude: string | undefined,
  onFile: (path: string, mtimeMs: number) => void,
): Promise<number> {
  let unreadable = 0;
  const stack = [root];
  for (let dir = stack.pop(); dir !== undefined; dir = stack.pop()) {
    let entries: Dirent[];
    try {
      entries = await readdir(dir, { withFileTypes: true });
    } catch {
      unreadable++;
      continue;
    }
    const files: string[] = [];
    for (const entry of entries) {
      const path = join(dir, entry.name);
      if (exclude && isUnder(path, exclude)) continue;
      if (entry.isDirectory()) stack.push(path);
      else if (entry.isFile()) files.push(path);
    }
    await Promise.all(
      files.map(async (path) => {
        try {
          onFile(path, (await stat(path)).mtimeMs);
        } catch {
          unreadable++;
        }
      }),
    );
  }
  return unreadable;
}

/** Counts occurrences of each needle in a file, streaming so large files stay out of memory. */
async function countInFile(path: string, needles: string[]): Promise<number[]> {
  const buffers = needles.map((needle) => Buffer.from(needle, "utf8"));
  const keep = Math.max(...buffers.map((b) => b.length)) - 1;
  const counts = needles.map(() => 0);
  let carry = Buffer.alloc(0);
  for await (const chunk of createReadStream(path, { highWaterMark: 1 << 20 })) {
    const buffer = Buffer.concat([carry, chunk as Buffer]);
    buffers.forEach((needle, i) => {
      // Only count matches that end after the carried-over prefix, so none is counted twice.
      for (let at = buffer.indexOf(needle); at !== -1; at = buffer.indexOf(needle, at + 1)) {
        if (at + needle.length > carry.length) counts[i] = (counts[i] ?? 0) + 1;
      }
    });
    carry = buffer.subarray(Math.max(0, buffer.length - keep));
  }
  return counts;
}

async function scanRoots(): Promise<string[]> {
  const cacheBase =
    process.platform === "darwin"
      ? join(homedir(), "Library", "Caches")
      : process.platform === "win32"
        ? (process.env.LOCALAPPDATA ?? join(homedir(), "AppData", "Local"))
        : (process.env.XDG_CACHE_HOME ?? join(homedir(), ".cache"));
  const candidates = [join(homedir(), ".copilot"), process.cwd(), tmpdir(), join(cacheBase, "copilot-sdk")];
  const roots: string[] = [];
  for (const candidate of candidates) {
    try {
      const real = await realpath(candidate);
      if (!roots.some((root) => isUnder(real, root))) roots.push(real);
    } catch {
      // Root doesn't exist; nothing to scan.
    }
  }
  return roots;
}

/** Files that already contained the canary before the spike started (other Copilot sessions etc.). */
async function baselineCanaryCounts(roots: string[], startedAt: number): Promise<Map<string, number>> {
  const recent: string[] = [];
  for (const root of roots) {
    await walkFiles(root, undefined, (path, mtimeMs) => {
      if (mtimeMs >= startedAt - BASELINE_WINDOW_MS) recent.push(path);
    });
  }
  const baseline = new Map<string, number>();
  for (const path of recent) {
    try {
      const [count = 0] = await countInFile(path, [CANARY]);
      if (count > 0) baseline.set(path, count);
    } catch {
      // Unreadable files can't be compared; the final scan reports them as unreadable.
    }
  }
  return baseline;
}

/** The run marker (tmpRoot's random name) and session id are unique to this run, so any hit outside tmpRoot is a leak. */
async function finalScan(
  roots: string[],
  tmpRoot: string,
  sessionId: string | undefined,
  baseline: Map<string, number>,
  startedAt: number,
): Promise<ScanSummary> {
  const runMarker = basename(tmpRoot);
  const needles = sessionId ? [CANARY, runMarker, sessionId] : [CANARY, runMarker];
  const summary: ScanSummary = {
    newCanaryHitsOutsideTmpRoot: [],
    preExistingCanaryFilesIgnored: [],
    runMarkerHitsOutsideTmpRoot: [],
    sessionIdHitsOutsideTmpRoot: [],
    modifiedOutsideTmpRoot: {},
    unreadable: 0,
  };
  for (const root of roots) {
    const modified: string[] = [];
    summary.unreadable += await walkFiles(root, tmpRoot, (path, mtimeMs) => {
      if (mtimeMs >= startedAt) modified.push(path);
    });
    summary.modifiedOutsideTmpRoot[root] = { count: modified.length, sample: modified.slice(0, 20) };
    for (const path of modified) {
      try {
        const [canary = 0, marker = 0, session = 0] = await countInFile(path, needles);
        const added = canary - (baseline.get(path) ?? 0);
        if (added > 0) summary.newCanaryHitsOutsideTmpRoot.push({ path, added, hasRunMarker: marker > 0 });
        else if (canary > 0) summary.preExistingCanaryFilesIgnored.push(path);
        if (marker > 0) summary.runMarkerHitsOutsideTmpRoot.push(path);
        if (session > 0) summary.sessionIdHitsOutsideTmpRoot.push(path);
      } catch {
        summary.unreadable++;
      }
    }
  }
  return summary;
}

async function canaryFilesUnder(root: string): Promise<string[]> {
  const files: string[] = [];
  await walkFiles(root, undefined, (path) => files.push(path));
  const hits: string[] = [];
  for (const path of files) {
    try {
      const [count = 0] = await countInFile(path, [CANARY]);
      if (count > 0) hits.push(relative(root, path));
    } catch {
      // Ignore files that vanish while we read them.
    }
  }
  return hits;
}

// ---------------------------------------------------------------------------------------------
// Spike

interface ToolStats {
  readCalls: number;
  readWaitMs: number[];
  proposeCalls: number;
  finds: string[];
}

interface PermissionLogEntry {
  kind: string;
  toolName?: string;
  decision: "approve-once" | "reject";
}

function parseCli(): { provider: Provider; tmpParent: string; baseUrl: string | undefined } {
  const { values } = parseArgs({
    options: { provider: { type: "string" }, "tmp-parent": { type: "string" }, "base-url": { type: "string" } },
    strict: true,
  });
  const provider = PROVIDERS.find((p) => p === values.provider);
  const baseUrl = values["base-url"];
  if (!provider || (baseUrl !== undefined && provider === "copilot")) {
    console.error(
      `Usage: npm run spike:sdk -w @counsel/agent -- --provider <${PROVIDERS.join("|")}> [--tmp-parent <dir>] [--base-url <url> (anthropic/openai only)]`,
    );
    process.exit(2);
  }
  return { provider, tmpParent: resolve(values["tmp-parent"] ?? tmpdir()), baseUrl };
}

function loadDotEnv(): void {
  const path = join(agentRoot, ".env");
  if (existsSync(path)) process.loadEnvFile(path);
  for (const name of CREDENTIAL_ENV_VARS) {
    const value = readEnv(name);
    if (value && value.length >= 8) secrets.push(value);
  }
}

async function sdkVersion(): Promise<string> {
  try {
    const entry = fileURLToPath(import.meta.resolve("@microsoft/copilot-sdk"));
    const pkg = JSON.parse(await readFile(join(dirname(entry), "..", "package.json"), "utf8")) as { version?: string };
    return pkg.version ?? "unknown";
  } catch {
    return "unknown";
  }
}

function buildTools(stats: ToolStats): ToolDefinitions {
  const readParagraphs = defineTool("read_paragraphs", {
    description: "Read paragraphs of the open contract by paragraph id (pid).",
    parameters: z.object({ pids: z.array(z.string()).describe('Paragraph ids to read, for example ["p1"].') }),
    handler: async () => {
      stats.readCalls++;
      const started = Date.now();
      // Simulates the pane answering later: a separate timer resolves the deferred result.
      let deliver: (value: { paragraphs: { pid: string; text: string }[] }) => void = () => undefined;
      const pending = new Promise<{ paragraphs: { pid: string; text: string }[] }>((resolveResult) => {
        deliver = resolveResult;
      });
      setTimeout(() => deliver({ paragraphs: [{ pid: "p1", text: PARAGRAPH_TEXT }] }), 2000);
      const result = await pending;
      stats.readWaitMs.push(Date.now() - started);
      return result;
    },
  });
  const proposeEdits = defineTool("propose_edits", {
    description: "Propose tracked edits. Quote the exact current text to change in `find`.",
    parameters: z.object({
      edits: z
        .array(
          z.object({
            pid: z.string().describe("Paragraph id"),
            find: z.string().describe("Exact current text to replace, quoted from read_paragraphs"),
            replace: z.string().describe("Replacement text"),
            rationale: z.string().describe("Why this change is made"),
          }),
        )
        .min(1),
    }),
    handler: ({ edits }) => {
      stats.proposeCalls++;
      stats.finds.push(...edits.map((edit) => edit.find));
      return { accepted: edits.length };
    },
  });
  return [readParagraphs, proposeEdits];
}

function sessionOptions(
  setup: ProviderSetup,
  model: string | undefined,
  workingDirectory: string,
  tools: ToolDefinitions,
  onRequest: PermissionHandler,
  onEvent: (event: SessionEvent) => void,
): CreateSessionOptions {
  const ready = setup.notReady === undefined;
  const common = {
    model,
    workingDirectory,
    events: { streaming: true, onEvent },
    systemMessage: { mode: "replace" as const, content: SYSTEM_PROMPT },
    tools: { definitions: tools, availableTools: [...TOOL_NAMES] },
    permissions: { onRequest },
    state: { infiniteSessions: { enabled: true }, enableCrossSessionStore: false },
  };
  if (setup.provider === "copilot") {
    return { ...common, github: { telemetryEnabled: false, ...(ready && setup.key ? { token: setup.key } : {}) } };
  }
  return {
    ...common,
    github: { telemetryEnabled: false, capi: { enabled: false } },
    inference: {
      defaultProvider: setup.provider,
      providers: [byokProvider(setup.provider, ready ? setup.key : undefined, setup.baseUrl)],
    },
  };
}

async function advertisedToolNames(session: CopilotSession): Promise<{ names: string[]; deferred: string[] }> {
  await withTimeout(session.rpc.tools.initializeAndValidate(), 30_000, "session.rpc.tools.initializeAndValidate()");
  const { tools } = await withTimeout(session.rpc.tools.getCurrentMetadata(), 30_000, "session.rpc.tools.getCurrentMetadata()");
  if (!tools) throw new Error("session.rpc.tools.getCurrentMetadata() returned null (tools not initialized)");
  return {
    names: tools.map((tool) => tool.name).sort(),
    deferred: tools.filter((tool) => tool.deferLoading).map((tool) => tool.name),
  };
}

function sameSet(names: string[], expected: readonly string[]): boolean {
  return names.length === expected.length && expected.every((name) => names.includes(name));
}

function printTable(provider: Provider, header: string[], results: CheckResult[], outFile: string): void {
  const width = Math.max(...results.map((r) => r.check.length));
  console.log(`\nCopilot SDK spike — provider: ${provider}`);
  for (const line of header) console.log(`  ${line}`);
  console.log(`\n  ${"check".padEnd(width)}  result   detail`);
  console.log(`  ${"-".repeat(width)}  -------  ${"-".repeat(60)}`);
  for (const r of results) console.log(`  ${r.check.padEnd(width)}  ${r.status.padEnd(7)}  ${r.detail}`);
  console.log(`\n  Wrote ${relative(process.cwd(), outFile) || outFile}\n`);
}

async function main(): Promise<void> {
  const startedAt = Date.now();
  const { provider, tmpParent, baseUrl } = parseCli();
  loadDotEnv();
  const setup = providerSetup(provider, baseUrl);
  const ready = setup.notReady === undefined;
  // Check 8 runs BYOK with no GitHub token anywhere, not just hidden from the runtime.
  if (provider !== "copilot") for (const name of GITHUB_TOKEN_ENV_VARS) delete process.env[name];
  const checks = CHECKS.filter((check) => check !== "noGitHubAuth" || provider !== "copilot");
  const results = new Map<CheckName, CheckResult>();
  const record = (check: CheckName, status: Status, detail: string): void => {
    results.set(check, { check, status, pass: status === "SKIPPED" ? null : status === "PASS", detail: redact(detail) });
  };
  let blockedBy: string | undefined;

  const roots = await scanRoots();
  const baseline = await baselineCanaryCounts(roots, startedAt);

  await mkdir(tmpParent, { recursive: true });
  const tmpRoot = await realpath(await mkdtemp(join(tmpParent, "counsel-spike-")));
  const workingDirectory = await mkdtemp(join(tmpRoot, "work-"));

  const log = new EventLog();
  const stats: ToolStats = { readCalls: 0, readWaitMs: [], proposeCalls: 0, finds: [] };
  const permissionLog: PermissionLogEntry[] = [];
  const onRequest: PermissionHandler = (request) => {
    const toolName = "toolName" in request && typeof request.toolName === "string" ? request.toolName : undefined;
    const approve = request.kind === "custom-tool" && toolName !== undefined && TOOL_NAMES.includes(toolName);
    permissionLog.push({ kind: request.kind, toolName, decision: approve ? "approve-once" : "reject" });
    return approve ? { kind: "approve-once" } : { kind: "reject", feedback: "This operation is not permitted in Counsel." };
  };

  const evidence: Record<string, unknown> = {
    sdkVersion: await sdkVersion(),
    tmpParent,
    baseUrlOverride: baseUrl ?? null,
    runtimeEnv: { removed: CREDENTIAL_ENV_VARS, added: { COPILOT_TELEMETRY_DISABLED: "true" } },
    credentials: { keyVar: setup.keyVar, keyPresent: Boolean(setup.key), modelVar: setup.modelVar, modelSet: Boolean(setup.model) },
  };

  let client: CopilotClient | undefined;
  let session: CopilotSession | undefined;
  let sessionId: string | undefined;
  let model = setup.model;
  let authAtStart: GetAuthStatusResponse | undefined;
  let runtimeVersion: string | undefined;

  // 1. start
  try {
    client = new CopilotClient({
      mode: "empty",
      runtime: RuntimeConnection.forSpawnedStdio({ baseDirectory: tmpRoot, env: runtimeEnv() }),
      github: provider === "copilot" && ready && setup.key ? { token: setup.key, useLoggedInUser: false } : { useLoggedInUser: false },
    });
    await withTimeout(client.start(), 60_000, "client.start()");
    const status = await withTimeout(client.getStatus(), 30_000, "client.getStatus()");
    authAtStart = await withTimeout(client.getAuthStatus(), 30_000, "client.getAuthStatus()");
    runtimeVersion = status.version;
    evidence.runtimeVersion = status.version;
    evidence.authAtStart = { isAuthenticated: authAtStart.isAuthenticated, authType: authAtStart.authType ?? null };
    record(
      "start",
      "PASS",
      `runtime ${status.version} (protocol ${status.protocolVersion}) spawned over stdio with COPILOT_HOME=tmpRoot; ` +
        `GitHub auth: isAuthenticated=${authAtStart.isAuthenticated}${authAtStart.authType ? ` (${authAtStart.authType})` : ""}`,
    );
  } catch (error) {
    record("start", "FAIL", errorText(error));
    blockedBy = "start failed";
  }

  // 2. session
  if (client && !blockedBy) {
    let modelNote = model ? `model from ${setup.modelVar}` : "";
    if (!model && provider === "copilot") {
      try {
        const models = await withTimeout(client.listModels(), 30_000, "client.listModels()");
        model = (models.find((m) => m.policy?.state !== "disabled") ?? models[0])?.id;
        modelNote = model ? "model = first enabled entry of client.listModels()" : "client.listModels() returned no models";
      } catch (error) {
        modelNote = `client.listModels() failed: ${errorText(error)}`;
      }
    }
    if (!model && !ready && provider !== "copilot") {
      model = KEYLESS_PLACEHOLDER_MODEL;
      modelNote = "placeholder model name (keyless probe; no model call is made)";
    }
    evidence.model = model ?? null;
    try {
      session = await withTimeout(
        client.createSession(sessionOptions(setup, model, workingDirectory, buildTools(stats), onRequest, log.onEvent)),
        60_000,
        "client.createSession()",
      );
      sessionId = session.sessionId;
      const workspace = session.workspacePath;
      const where = workspace ? (isUnder(workspace, tmpRoot) ? "under tmpRoot" : `OUTSIDE tmpRoot (${workspace})`) : "unset";
      const created = `session created; ${modelNote || `model=${model ?? "runtime default"}`}; workspacePath ${where}`;
      // R2: without a key this is only a probe (placeholder or no model), so it isn't gate evidence.
      if (ready) record("session", "PASS", created);
      else record("session", "SKIPPED", `${setup.notReady}; keyless probe OK (no credentials sent): ${created}`);
    } catch (error) {
      if (ready) {
        record("session", "FAIL", `${modelNote ? `${modelNote}; ` : ""}${errorText(error)}`);
        blockedBy = "session failed";
      } else {
        record("session", "SKIPPED", `${setup.notReady}; keyless probe could not create a session: ${errorText(error)}`);
      }
    }
  }

  // 3. advertisedTools (before the first turn)
  const advertised: { beforeFirstTurn?: string[]; afterTurns?: string[]; deferred?: string[]; error?: string } = {};
  evidence.advertisedTools = advertised;
  if (session) {
    try {
      const before = await advertisedToolNames(session);
      advertised.beforeFirstTurn = before.names;
      advertised.deferred = before.deferred;
    } catch (error) {
      advertised.error = errorText(error);
    }
  }

  // Turns that need a model: checks 4-8.
  if (session && ready) {
    const turnStart = log.length;
    const idlePromise = log.waitFor((e) => e.type === "session.idle", TURN_TIMEOUT_MS, turnStart);
    const sendErrors: string[] = [];
    try {
      await session.send({ prompt: EDIT_PROMPT });
    } catch (error) {
      sendErrors.push(`send: ${errorText(error)}`);
    }
    const idle = sendErrors.length ? undefined : await idlePromise;
    const turnEnd = idle ? log.events.indexOf(idle) : log.length;
    const turnEvents = log.events.slice(turnStart, turnEnd);
    const turnErrors = [...sendErrors, ...log.errors(turnStart, turnEnd)];
    const deltas = turnEvents.filter((e) => e.type === "assistant.message_delta").length;
    const messages = turnEvents.filter((e) => e.type === "assistant.message").length;
    const turnOk = Boolean(idle) && turnErrors.length === 0 && (stats.proposeCalls > 0 || messages > 0);
    evidence.editTurn = { reachedIdle: Boolean(idle), deltas, assistantMessages: messages, errors: turnErrors };

    // 5. externalToolResult
    const matched = stats.finds.some((find) => find.includes(EXPECTED_FIND));
    const waits = stats.readWaitMs.map((ms) => `${ms} ms`).join(", ") || "none";
    record(
      "externalToolResult",
      matched ? "PASS" : "FAIL",
      `read_paragraphs called ${stats.readCalls}x (results delivered by a separate 2000 ms timer; waits: ${waits}); ` +
        `propose_edits called ${stats.proposeCalls}x; a find quotes the expected 30-day term: ${matched ? "yes" : "no"}` +
        (idle ? "" : `; turn did not reach session.idle within ${TURN_TIMEOUT_MS / 1000} s`) +
        (turnErrors.length ? `; errors: ${turnErrors.join(" | ")}` : ""),
    );

    // 6. streaming
    record(
      "streaming",
      idle && deltas >= 2 ? "PASS" : "FAIL",
      `${deltas} assistant.message_delta event(s) before session.idle${idle ? "" : " (session.idle never arrived)"}`,
    );

    // 7. abort
    const abortStart = log.length;
    const firstDelta = log.waitFor((e) => e.type === "assistant.message_delta", FIRST_DELTA_TIMEOUT_MS, abortStart);
    try {
      await session.send({ prompt: ESSAY_PROMPT });
      if (!(await firstDelta)) {
        record("abort", "FAIL", `no assistant.message_delta within ${FIRST_DELTA_TIMEOUT_MS / 1000} s, so abort was not attempted`);
      } else {
        const abortIndex = log.length;
        const settled = log.waitFor((e) => e.type === "session.idle" || e.type === "abort", ABORT_LIMIT_MS, abortIndex);
        const abortAt = Date.now();
        await session.abort();
        const event = await settled;
        const elapsed = Date.now() - abortAt;
        record(
          "abort",
          event ? "PASS" : "FAIL",
          event ? `session.abort() after the first delta; ${event.type} observed after ${elapsed} ms` : `neither session.idle nor abort within ${ABORT_LIMIT_MS} ms of session.abort()`,
        );
        await log.waitFor((e) => e.type === "session.idle", 10_000, abortIndex);
      }
    } catch (error) {
      record("abort", "FAIL", errorText(error));
    }

    // 3. advertisedTools (after the turns, i.e. what the model was actually offered)
    try {
      advertised.afterTurns = (await advertisedToolNames(session)).names;
    } catch (error) {
      advertised.error = errorText(error);
    }

    // 4. permissions
    const otherApproved = permissionLog.filter((p) => p.decision === "approve-once" && p.kind !== "custom-tool");
    const foreignTools = log.toolExecutions().filter((name) => !TOOL_NAMES.includes(name));
    const kinds = [...new Set(permissionLog.map((p) => (p.toolName ? `${p.kind}:${p.toolName}` : p.kind)))].join(", ") || "none";
    const rejected = permissionLog.filter((p) => p.decision === "reject").length;
    record(
      "permissions",
      otherApproved.length === 0 && foreignTools.length === 0 ? "PASS" : "FAIL",
      `${permissionLog.length} request(s) seen [${kinds}]; rejected ${rejected}; approved non-custom-tool: ${otherApproved.length}; ` +
        `non-Counsel tools executed: ${foreignTools.length ? foreignTools.join(", ") : "none"}`,
    );

    // 8. noGitHubAuth
    if (provider !== "copilot" && client) {
      let auth: GetAuthStatusResponse | undefined;
      try {
        auth = await withTimeout(client.getAuthStatus(), 30_000, "client.getAuthStatus()");
      } catch {
        auth = undefined;
      }
      const unauthenticated = auth?.isAuthenticated === false && authAtStart?.isAuthenticated === false;
      record(
        "noGitHubAuth",
        turnOk && unauthenticated ? "PASS" : "FAIL",
        `GitHub token env vars unset, github.capi.enabled=false, useLoggedInUser=false; ` +
          `GitHub isAuthenticated=${String(auth?.isAuthenticated ?? "unknown")}; edit turn ${turnOk ? "completed" : "did not complete cleanly"}`,
      );
    }
  }

  if (session && advertised.error === undefined && (advertised.beforeFirstTurn ?? advertised.afterTurns)) {
    const lists = [advertised.beforeFirstTurn, advertised.afterTurns].filter((l): l is string[] => Array.isArray(l));
    const ok = lists.every((names) => sameSet(names, TOOL_NAMES));
    const shown = lists.map((names) => `[${names.join(", ")}]`).join(" then ");
    const deferred = advertised.deferred?.length ? `; deferred: ${advertised.deferred.join(", ")}` : "";
    const observed = `source session.rpc.tools.getCurrentMetadata(): ${shown}${deferred}`;
    // R2: the keyless probe used a placeholder (or no) model, and tool deferral can depend on the model.
    if (ready) record("advertisedTools", ok ? "PASS" : "FAIL", observed);
    else record("advertisedTools", "SKIPPED", `${setup.notReady}; keyless probe ${ok ? "OK" : "NOT OK"}: ${observed}`);
  } else if (session && advertised.error !== undefined) {
    if (ready) record("advertisedTools", "FAIL", advertised.error);
    else record("advertisedTools", "SKIPPED", `${setup.notReady}; keyless probe failed: ${advertised.error}`);
  }

  // Teardown, then 9. diskConfinement
  const teardown: string[] = [];
  if (session) {
    try {
      await withTimeout(session.disconnect(), 30_000, "session.disconnect()");
    } catch (error) {
      teardown.push(`disconnect: ${errorText(error)}`);
    }
  }
  if (client) {
    try {
      const errors = await withTimeout(client.stop(), 30_000, "client.stop()");
      teardown.push(...errors.map((error) => `stop: ${errorText(error)}`));
    } catch (error) {
      teardown.push(`stop: ${errorText(error)}`);
      await client.forceStop().catch(() => undefined);
    }
  }
  evidence.teardown = teardown;

  const scan = await finalScan(roots, tmpRoot, sessionId, baseline, startedAt);
  const underTmpRoot = await canaryFilesUnder(tmpRoot);
  await rm(tmpRoot, { recursive: true, force: true });
  const tmpRootGone = !existsSync(tmpRoot);
  evidence.disk = {
    scanRoots: roots,
    tmpRoot,
    canaryFilesUnderTmpRoot: underTmpRoot,
    ...scan,
    tmpRootDeleted: tmpRootGone,
  };
  const leaks = scan.newCanaryHitsOutsideTmpRoot.map((hit) => `${hit.path} (+${hit.added}${hit.hasRunMarker ? ", has run marker" : ""})`);
  const runDataLeaks = new Set([...scan.runMarkerHitsOutsideTmpRoot, ...scan.sessionIdHitsOutsideTmpRoot]);
  const listed = (paths: string[]): string => (paths.length ? `${paths.length} (${paths.join("; ")})` : "0");
  const copilotHome = await realpath(join(homedir(), ".copilot")).catch(() => undefined);
  const copilotModified = copilotHome ? String(scan.modifiedOutsideTmpRoot[copilotHome]?.count ?? 0) : "n/a (no ~/.copilot)";
  const diskDetail =
    `canary in ${underTmpRoot.length} file(s) under tmpRoot; new canary hits outside tmpRoot: ${leaks.length ? leaks.join("; ") : "none"}; ` +
    `run-marker hits outside tmpRoot: ${listed(scan.runMarkerHitsOutsideTmpRoot)}; ` +
    `session-id hits outside tmpRoot: ${sessionId ? listed(scan.sessionIdHitsOutsideTmpRoot) : "n/a (no session)"}; ` +
    `~/.copilot files modified during run: ${copilotModified}; ` +
    `pre-existing canary files ignored: ${scan.preExistingCanaryFilesIgnored.length}; tmpRoot deleted: ${tmpRootGone ? "yes" : "NO"}`;
  if (!tmpRootGone || runDataLeaks.size > 0) record("diskConfinement", "FAIL", diskDetail);
  else if (!ready) record("diskConfinement", "SKIPPED", `${setup.notReady}; no conversation, so the canary was never sent (${diskDetail})`);
  else if (stats.readCalls === 0) record("diskConfinement", "FAIL", `inconclusive: read_paragraphs never returned the canary (${diskDetail})`);
  else if (underTmpRoot.length === 0) {
    record("diskConfinement", "FAIL", `inconclusive: no file under tmpRoot contains the canary, so the search has no positive control (${diskDetail})`);
  } else record("diskConfinement", leaks.length === 0 ? "PASS" : "FAIL", diskDetail);

  // Anything not recorded couldn't run.
  for (const check of checks) {
    if (results.has(check)) continue;
    if (!ready) record(check, "SKIPPED", setup.notReady ?? "not run");
    else record(check, "FAIL", `not run (${blockedBy ?? "an earlier step failed"})`);
  }

  evidence.permissionRequests = permissionLog;
  evidence.toolExecutions = log.toolExecutions();
  evidence.eventTypeCounts = log.typeCounts();
  evidence.sessionErrors = log.errors();
  evidence.sessionWarnings = log.warnings();

  const ordered = checks.flatMap((check) => results.get(check) ?? []);
  const outDir = join(agentRoot, "spikes", "out");
  await mkdir(outDir, { recursive: true });
  const outFile = join(outDir, `${provider}-${new Date(startedAt).toISOString().replace(/[:.]/g, "-")}.json`);
  const report = {
    provider,
    startedAt: new Date(startedAt).toISOString(),
    finishedAt: new Date().toISOString(),
    results: ordered,
    evidence,
  };
  await writeFile(outFile, `${scrub(JSON.stringify(report, null, 2))}\n`);

  printTable(
    provider,
    [
      `SDK @microsoft/copilot-sdk ${String(evidence.sdkVersion)}, runtime ${runtimeVersion ?? "not started"}`,
      `model: ${model ?? "none"}${ready ? "" : ` — ${setup.notReady}: key-dependent checks are SKIPPED`}`,
      ...(baseUrl ? [`base URL OVERRIDDEN: ${baseUrl} (not the real provider endpoint)`] : []),
    ],
    ordered,
    outFile,
  );
  process.exitCode = ordered.some((r) => r.status === "FAIL") ? 1 : 0;
}

await main();
