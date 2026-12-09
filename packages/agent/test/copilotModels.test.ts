import fs from "node:fs/promises";
import path from "node:path";
import { fileURLToPath } from "node:url";
import { afterEach, beforeEach, describe, expect, test, vi } from "vitest";
import { createModelCatalog, type ModelCatalogDeps } from "../src/runner/copilot/models";
import type { ModelSummary } from "../src/runner/copilot/sdk";
import { fakeCopilotSdk, type FakeCopilot, type FakeCopilotOptions } from "./helpers/fakeCopilotSdk";
import { until } from "./helpers/until";

const testDir = path.dirname(fileURLToPath(import.meta.url));

const TOKEN = "ghu_counsel-test-token";
const CREDENTIALS = ["GITHUB_TOKEN", "GH_TOKEN", "COPILOT_GITHUB_TOKEN", "ANTHROPIC_API_KEY", "OPENAI_API_KEY"];
const MODELS: ModelSummary[] = [
  { id: "gpt-5", name: "GPT-5", maxPromptTokens: 128_000 },
  { id: "claude-sonnet-4.5", name: "Claude Sonnet 4.5" },
];
const LISTED = [
  { id: "gpt-5", name: "GPT-5" },
  { id: "claude-sonnet-4.5", name: "Claude Sonnet 4.5" },
];
const TEN_MINUTES = 10 * 60_000;

/** Only timers are faked: files and I/O stay real. */
const FAKE_CLOCK: Parameters<typeof vi.useFakeTimers>[0] = { toFake: ["setTimeout", "clearTimeout"] };

let parent: string;

beforeEach(async () => {
  parent = await fs.mkdtemp(path.join(testDir, ".tmp-models-"));
});

afterEach(async () => {
  vi.useRealTimers();
  vi.unstubAllEnvs();
  await fs.rm(parent, { recursive: true, force: true });
});

type LogLine = { level: "info" | "warn"; details: Record<string, unknown>; message: string };

/** A sign-in whose token is `current`, or none while that is undefined; it records the tokens Copilot refused. */
function signIn(current: string | undefined) {
  const auth = {
    current,
    token: () => Promise.resolve(auth.current === undefined ? undefined : { token: auth.current }),
    rejected: vi.fn<ModelCatalogDeps["auth"]["rejected"]>(() => Promise.resolve("signed_out")),
  };
  return auth;
}

function catalogOn(fake: FakeCopilot, deps: Partial<ModelCatalogDeps> = {}) {
  const logs: LogLine[] = [];
  const catalog = createModelCatalog({
    sdk: fake.sdk,
    auth: signIn(TOKEN),
    tmpParent: parent,
    log: {
      info: (details, message) => logs.push({ level: "info", details, message }),
      warn: (details, message) => logs.push({ level: "warn", details, message }),
    },
    ...deps,
  });
  return { catalog, logs };
}

/** The listing roots left under `parent`. */
const roots = (): Promise<string[]> => fs.readdir(parent);

describe("the Copilot model catalog", () => {
  test("lists the account's models with a locked-down runtime, then stops it and deletes its root", async () => {
    for (const name of CREDENTIALS) vi.stubEnv(name, `${name.toLowerCase()}-from-the-shell`);
    vi.stubEnv("COPILOT_HOME", path.join(parent, "shell-copilot-home"));
    const fake = fakeCopilotSdk({ models: MODELS });
    const { catalog, logs } = catalogOn(fake);

    expect(await catalog.list()).toEqual(LISTED);

    const [start] = fake.starts;
    expect(fake.starts).toHaveLength(1);
    expect(start?.token).toBe(TOKEN);
    expect(path.dirname(start?.baseDirectory ?? "")).toBe(await fs.realpath(parent));
    expect(path.basename(start?.baseDirectory ?? "")).toMatch(/^counsel-copilot-/);
    for (const name of [...CREDENTIALS, "COPILOT_HOME"]) expect(start?.env).not.toHaveProperty(name);
    expect(start?.env?.COPILOT_TELEMETRY_DISABLED).toBe("true");
    await until(async () => fake.calls.includes("stop") && (await roots()).length === 0);
    expect(fake.calls).toEqual(["start", "listModels", "stop"]);
    const details = { models: 2, durationMs: expect.any(Number) as number };
    expect(logs).toEqual([{ level: "info", details, message: "Copilot models listed" }]);
  });

  test("the list is kept ten minutes for each token, with the configured default added once", async () => {
    let now = 1_000_000;
    const auth = signIn(TOKEN);
    const fake = fakeCopilotSdk({ models: MODELS });
    const { catalog } = catalogOn(fake, { auth, defaultModel: "o3-firm", now: () => now });
    const withDefault = [...LISTED, { id: "o3-firm", name: "o3-firm" }];

    expect(await catalog.list()).toEqual(withDefault);
    now += TEN_MINUTES - 1;
    expect(await catalog.list()).toEqual(withDefault);
    expect(fake.starts).toHaveLength(1);

    now += 1;
    expect(await catalog.list()).toEqual(withDefault);
    expect(fake.starts).toHaveLength(2);

    auth.current = "ghu_another-account";
    expect(await catalog.list()).toEqual(withDefault);
    expect(fake.starts.map((start) => start.token)).toEqual([TOKEN, TOKEN, "ghu_another-account"]);

    const listed = catalogOn(fakeCopilotSdk({ models: MODELS }), { defaultModel: "gpt-5" }).catalog;
    expect(await listed.list()).toEqual(LISTED);
  });

  test("calls made while a listing is under way share it", async () => {
    const fake = fakeCopilotSdk({ models: MODELS, hang: "list" });
    const { catalog } = catalogOn(fake);

    const first = catalog.list();
    await until(() => fake.calls.includes("listModels"));
    const second = catalog.list();
    fake.release();

    expect(await Promise.all([first, second])).toEqual([LISTED, LISTED]);
    expect(fake.starts).toHaveLength(1);
  });

  test("a model's prompt limit comes from the list kept or under way; asking never starts a listing", async () => {
    const fake = fakeCopilotSdk({ models: MODELS, hang: "list" });
    const { catalog } = catalogOn(fake);

    expect(await catalog.promptLimit("gpt-5")).toBeUndefined();
    expect(fake.calls).toEqual([]);

    const listing = catalog.list();
    await until(() => fake.calls.includes("listModels"));
    const limit = catalog.promptLimit("gpt-5");
    fake.release();
    expect(await limit).toBe(128_000);
    expect(await listing).toEqual(LISTED);

    expect(await catalog.promptLimit("gpt-5")).toBe(128_000);
    expect(await catalog.promptLimit("claude-sonnet-4.5")).toBeUndefined();
    expect(await catalog.promptLimit("o3-unknown")).toBeUndefined();
    expect(fake.starts).toHaveLength(1);

    const signedOut = catalogOn(fakeCopilotSdk({ models: MODELS }), { auth: signIn(undefined) }).catalog;
    expect(await signedOut.promptLimit("gpt-5")).toBeUndefined();
  });

  test("signed out, the list is empty and no runtime starts", async () => {
    const fake = fakeCopilotSdk({ models: MODELS });
    const { catalog, logs } = catalogOn(fake, { auth: signIn(undefined), defaultModel: "o3-firm" });

    expect(await catalog.list()).toEqual([]);
    expect(fake.calls).toEqual([]);
    expect(await roots()).toEqual([]);
    expect(logs).toEqual([]);
  });

  test("a listing that fails is empty, logged by type, and tried again next time", async () => {
    const cases: [FakeCopilotOptions, string, string[]][] = [
      [{ failAt: "start" }, "runtime_start", ["start"]],
      [{ failAt: "list" }, "list_models", ["start", "listModels", "stop"]],
    ];
    for (const [opts, errorType, calls] of cases) {
      const fake = fakeCopilotSdk({ models: MODELS, ...opts });
      const { catalog, logs } = catalogOn(fake, { defaultModel: "o3-firm" });

      expect(await catalog.list()).toEqual([]);
      await until(async () => fake.calls.length === calls.length && (await roots()).length === 0);
      expect(fake.calls).toEqual(calls);
      expect(logs).toEqual([{ level: "warn", details: { errorType }, message: "Copilot models unavailable" }]);

      expect(await catalog.list()).toEqual([]);
      expect(fake.starts).toHaveLength(2);
    }
  });

  test("a token Copilot refuses, as the runtime starts or as it lists, is reported to the sign-in", async () => {
    const withData = (data: Record<string, unknown>): Error => Object.assign(new Error("Refused"), { data });
    const unauthorized = withData({ errorType: "authentication", statusCode: 401, message: "Unauthorized" });
    for (const failAt of ["start", "list"] as const) {
      const auth = signIn(TOKEN);
      const { catalog } = catalogOn(fakeCopilotSdk({ models: MODELS, failAt, failWith: unauthorized }), { auth });

      expect(await catalog.list()).toEqual([]);
      expect(auth.rejected.mock.calls).toEqual([[TOKEN]]);
    }

    for (const failWith of [withData({ errorType: "authorization", statusCode: 403 }), new Error("Exited")]) {
      const auth = signIn(TOKEN);
      expect(await catalogOn(fakeCopilotSdk({ failAt: "start", failWith }), { auth }).catalog.list()).toEqual([]);
      expect(auth.rejected).not.toHaveBeenCalled();
    }
  });

  test("a root that can't be made gives an empty list, logged, and starts no runtime", async () => {
    const fake = fakeCopilotSdk({ models: MODELS });
    const { catalog, logs } = catalogOn(fake, { tmpParent: path.join(parent, "missing") });

    expect(await catalog.list()).toEqual([]);
    expect(fake.calls).toEqual([]);
    expect(logs).toEqual([{ level: "warn", details: { errorType: "root" }, message: "Copilot models unavailable" }]);
  });

  test("a listing still going after 20 seconds is given up as empty; its runtime is stopped once up", async () => {
    vi.useFakeTimers(FAKE_CLOCK);
    for (const hang of ["list", "start"] as const) {
      const fake = fakeCopilotSdk({ models: MODELS, hang });
      const { catalog, logs } = catalogOn(fake);
      let listed: unknown;
      const listing = catalog.list().then((models) => (listed = models));
      await until(() => fake.calls.includes(hang === "list" ? "listModels" : "start"));

      await vi.advanceTimersByTimeAsync(19_999);
      expect(listed).toBeUndefined();
      await vi.advanceTimersByTimeAsync(1);
      await listing;

      expect(listed).toEqual([]);
      const details = { errorType: "timeout" };
      expect(logs).toEqual([{ level: "warn", details, message: "Copilot models unavailable" }]);
      await until(async () => (await roots()).length === 0);
      if (hang === "list") {
        expect(fake.calls).toEqual(["start", "listModels", "stop"]);
      } else {
        expect(fake.calls).toEqual(["start"]);
        // The late runtime writes to its home, which was deleted when the listing gave up on it.
        const home = fake.starts[0]?.baseDirectory ?? "";
        await fs.mkdir(home);
        await fs.writeFile(path.join(home, "session.json"), "{}");
        fake.release();
        await until(async () => fake.calls.includes("stop") && (await roots()).length === 0);
        expect(fake.calls).toEqual(["start", "stop"]);
      }
    }
  });

  test("a runtime that won't stop is logged by step, and its root is still deleted", async () => {
    const fake = fakeCopilotSdk({ models: MODELS, stopOutcome: "failed" });
    const { catalog, logs } = catalogOn(fake);

    expect(await catalog.list()).toEqual(LISTED);
    await until(async () => logs.length === 3 && (await roots()).length === 0);
    expect(logs.slice(1)).toEqual(
      ["stop", "forceStop"].map((step) => ({
        level: "warn",
        details: { step },
        message: "Copilot teardown step failed",
      })),
    );
  });
});
