import { createHash } from "node:crypto";
import { rm } from "node:fs/promises";
import type { ModelInfo } from "@counsel/shared";
import type { GitHubAuth } from "../../auth/githubAuth";
import { createRunRoot, runtimeEnv } from "./lockdown";
import type { CopilotClientPort, CopilotSdk, ModelSummary, StopOutcome } from "./sdk";

/** The Copilot models a run may name. */
export interface ModelCatalog {
  /**
   * The models the signed-in account may use, then the configured default if they leave it out. Empty when signed
   * out or when the models couldn't be listed: runs then get the runtime's default. Never rejects.
   */
  list(): Promise<ModelInfo[]>;
}

export interface ModelCatalogDeps {
  sdk: CopilotSdk;
  auth: Pick<GitHubAuth, "token">;
  /** Where each listing makes its root, the runtime's home while it lists: `os.tmpdir()` in the service. */
  tmpParent: string;
  /** `COUNSEL_COPILOT_MODEL`, the model runs that name none get. */
  defaultModel?: string;
  /** Logs carry counts, durations and error types only. */
  log: {
    info(details: Record<string, unknown>, message: string): void;
    warn(details: Record<string, unknown>, message: string): void;
  };
  now?: () => number;
}

/** How long a list stays fresh. */
const FRESH_MS = 10 * 60_000;
/** How long starting a runtime and listing its models may take. */
const LIST_LIMIT_MS = 20_000;
/** How long stopping the runtime may take, the kill that follows a stop that doesn't finish included. */
const STOP_LIMIT_MS = 15_000;

/** How a call settled, or that it took too long. */
type Settled<T> = { kind: "done"; value: T } | { kind: "failed" } | { kind: "timeout" };

/** Waits for `promise`, but no longer than `limitMs`. Never rejects. */
function settle<T>(promise: Promise<T>, limitMs: number): Promise<Settled<T>> {
  return new Promise((resolve) => {
    const timer = setTimeout(() => resolve({ kind: "timeout" }), limitMs);
    promise.then(
      (value) => {
        clearTimeout(timer);
        resolve({ kind: "done", value });
      },
      () => {
        clearTimeout(timer);
        resolve({ kind: "failed" });
      },
    );
  });
}

/** A token's SHA-256, so the cache never holds the token itself. */
const keyOf = (token: string): string => createHash("sha256").update(token).digest("hex");

/**
 * Lists the Copilot models with a short-lived runtime of its own, locked down as a run's is (its own root, the
 * stripped environment), stopped and its root deleted once it has answered. A list is kept ten minutes for the token
 * it was listed with; calls made while a listing is under way share it. A listing that fails or takes longer than
 * 20 seconds gives an empty list, isn't kept, and is logged by error type.
 */
export function createModelCatalog(deps: ModelCatalogDeps): ModelCatalog {
  const { sdk, auth, tmpParent, defaultModel, log } = deps;
  const now = deps.now ?? Date.now;
  let fresh: { key: string; models: ModelInfo[]; until: number } | undefined;
  const listings = new Map<string, Promise<ModelInfo[] | undefined>>();

  function withDefault(models: ModelInfo[]): ModelInfo[] {
    if (defaultModel === undefined || models.some((model) => model.id === defaultModel)) return models;
    return [...models, { id: defaultModel, name: defaultModel }];
  }

  function teardownFailed(step: string): void {
    log.warn({ step }, "Copilot model listing teardown step failed");
  }

  async function stopRuntime(client: CopilotClientPort): Promise<void> {
    const stopped = await settle(client.stop(), STOP_LIMIT_MS);
    const outcome: StopOutcome | undefined = stopped.kind === "done" ? stopped.value : undefined;
    if (outcome === "stopped") return;
    teardownFailed("stop");
    if (outcome === "failed") teardownFailed("forceStop");
  }

  async function removeRoot(root: string): Promise<void> {
    try {
      await rm(root, { recursive: true, force: true });
    } catch {
      teardownFailed("remove_root");
    }
  }

  /** Stops the runtime and deletes the root; a runtime that comes up after the listing gave up is stopped then. */
  async function teardown(
    root: string,
    starting: Promise<CopilotClientPort>,
    client?: CopilotClientPort,
  ): Promise<void> {
    if (client !== undefined) {
      await stopRuntime(client);
    } else {
      void starting.then(
        async (late) => {
          await stopRuntime(late);
          await removeRoot(root);
        },
        () => undefined,
      );
    }
    await removeRoot(root);
  }

  /** The models, or undefined if they couldn't be listed in time. The teardown goes on after it resolves. */
  async function listWith(token: string): Promise<ModelInfo[] | undefined> {
    const startedAt = performance.now();
    let root: string;
    try {
      root = await createRunRoot(tmpParent);
    } catch {
      log.warn({ errorType: "root" }, "Copilot models unavailable");
      return undefined;
    }
    const starting = sdk.start({ token, baseDirectory: root, env: runtimeEnv(process.env) });
    const live: { client?: CopilotClientPort; over?: boolean } = {};
    const listing = async (): Promise<ModelSummary[]> => {
      const client = await starting;
      // Given up already: the teardown stops this runtime.
      if (live.over) return [];
      live.client = client;
      return client.listModels();
    };
    const listed = await settle(listing(), LIST_LIMIT_MS);
    live.over = true;
    void teardown(root, starting, live.client);

    if (listed.kind === "done") {
      const durationMs = Math.round(performance.now() - startedAt);
      log.info({ models: listed.value.length, durationMs }, "Copilot models listed");
      return listed.value.map(({ id, name }) => ({ id, name }));
    }
    const failedAt = live.client === undefined ? "runtime_start" : "list_models";
    log.warn({ errorType: listed.kind === "timeout" ? "timeout" : failedAt }, "Copilot models unavailable");
    return undefined;
  }

  return {
    async list() {
      const signedIn = await auth.token();
      if (signedIn === undefined) return [];
      const key = keyOf(signedIn.token);
      if (fresh?.key === key && now() < fresh.until) return withDefault(fresh.models);

      let listing = listings.get(key);
      if (listing === undefined) {
        const started = listWith(signedIn.token).then((models) => {
          if (models !== undefined) fresh = { key, models, until: now() + FRESH_MS };
          return models;
        });
        listing = started.finally(() => listings.delete(key));
        listings.set(key, listing);
      }
      const models = await listing;
      return models === undefined ? [] : withDefault(models);
    },
  };
}
