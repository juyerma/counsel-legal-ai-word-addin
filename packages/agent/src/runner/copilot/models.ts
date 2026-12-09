import { createHash } from "node:crypto";
import type { ModelInfo } from "@counsel/shared";
import type { GitHubAuth } from "../../auth/githubAuth";
import { createRunRoot } from "./lockdown";
import { kindOf, problemOf } from "./problems";
import { CopilotRuntime, race, type Raced } from "./runtime";
import type { CopilotSdk, ModelSummary } from "./sdk";

/** The Copilot models a run may name. */
export interface ModelCatalog {
  /**
   * The models the signed-in account may use, then the configured default if they leave it out. Empty when signed
   * out or when the models couldn't be listed: runs then get the runtime's default. Never rejects.
   */
  list(): Promise<ModelInfo[]>;
}

/** What the models listed so far may take in a prompt. */
export interface PromptLimits {
  /**
   * The most tokens `model` takes in a prompt, from the list kept for the signed-in account or the listing under
   * way; undefined when there is neither, or the list gives no limit for `model`. Never starts a listing.
   */
  promptLimit(model: string): Promise<number | undefined>;
}

export interface ModelCatalogDeps {
  sdk: CopilotSdk;
  /** Told when Copilot refuses a token, so a sign-in that can't work doesn't stay signed in. */
  auth: Pick<GitHubAuth, "token" | "rejected">;
  /** Where each listing makes its root, the runtime's home while it lists: `os.tmpdir()` in the service. */
  tmpParent: string;
  /** `COUNSEL_COPILOT_MODEL`, the model runs that name none get. */
  defaultModel?: string;
  /** Logs carry counts, durations, error types and teardown steps only. */
  log: {
    info(details: Record<string, unknown>, message: string): void;
    warn(details: Record<string, unknown>, message: string): void;
  };
  now?: () => number;
}

/** How long a list stays fresh. */
const FRESH_MS = 10 * 60_000;
/** How long starting a runtime and listing its models may take, together. */
const LIST_LIMIT_MS = 20_000;

/** A token's SHA-256, so the cache never holds the token itself. */
const keyOf = (token: string): string => createHash("sha256").update(token).digest("hex");

/**
 * Lists the Copilot models with a short-lived runtime of its own, locked down as a run's is (its own root, the
 * stripped environment), stopped and its root deleted once it has answered. A list is kept ten minutes for the token
 * it was listed with; calls made while a listing is under way share it. A listing that fails or takes longer than
 * 20 seconds gives an empty list, isn't kept, and is logged by error type; one that fails because Copilot refused the
 * token tells the sign-in. The 20 seconds start once the sign-in has handed over a token, which it may first have to
 * refresh. The list kept holds each model's prompt limit for the runs, which the pane's list leaves out.
 */
export function createModelCatalog(deps: ModelCatalogDeps): ModelCatalog & PromptLimits {
  const { sdk, auth, tmpParent, defaultModel, log } = deps;
  const now = deps.now ?? Date.now;
  let fresh: { key: string; models: ModelSummary[]; until: number } | undefined;
  const listings = new Map<string, Promise<ModelSummary[] | undefined>>();

  /** The models as the pane sees them, without their limits, then the configured default if they leave it out. */
  function withDefault(models: ModelSummary[]): ModelInfo[] {
    const infos = models.map(({ id, name }) => ({ id, name }));
    if (defaultModel === undefined || infos.some((model) => model.id === defaultModel)) return infos;
    return [...infos, { id: defaultModel, name: defaultModel }];
  }

  /** The list kept for `key` while it is fresh. */
  const kept = (key: string): ModelSummary[] | undefined =>
    fresh?.key === key && now() < fresh.until ? fresh.models : undefined;

  function unavailable(errorType: string): undefined {
    log.warn({ errorType }, "Copilot models unavailable");
    return undefined;
  }

  /** Tells the sign-in when the call `raced` settled failed because Copilot refused `token`. */
  async function reportRefusal(raced: Raced<unknown>, token: string): Promise<void> {
    if (raced.kind !== "failed") return;
    const problem = problemOf(raced.error);
    if (problem !== undefined && kindOf(problem) === "token_refused") await auth.rejected(token);
  }

  /** The models, or undefined if they couldn't be listed in time. The runtime's teardown goes on after it resolves. */
  async function listWith(token: string): Promise<ModelSummary[] | undefined> {
    const startedAt = performance.now();
    let root: string;
    try {
      root = await createRunRoot(tmpParent);
    } catch {
      return unavailable("root");
    }
    const runtime = new CopilotRuntime({ root, log });
    // One deadline for the start and the listing together.
    const deadline = new AbortController();
    const timer = setTimeout(() => deadline.abort(), LIST_LIMIT_MS);
    try {
      const started = await runtime.start(sdk, token, LIST_LIMIT_MS, deadline.signal);
      if (started.kind !== "done") {
        await reportRefusal(started, token);
        return unavailable(started.kind === "failed" ? "runtime_start" : "timeout");
      }
      const listed = await race(started.value.listModels(), LIST_LIMIT_MS, deadline.signal);
      if (listed.kind !== "done") {
        await reportRefusal(listed, token);
        return unavailable(listed.kind === "failed" ? "list_models" : "timeout");
      }
      const durationMs = Math.round(performance.now() - startedAt);
      log.info({ models: listed.value.length, durationMs }, "Copilot models listed");
      return listed.value;
    } finally {
      clearTimeout(timer);
      void runtime.teardown();
    }
  }

  return {
    async list() {
      const signedIn = await auth.token();
      if (signedIn === undefined) return [];
      const key = keyOf(signedIn.token);
      const known = kept(key);
      if (known !== undefined) return withDefault(known);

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

    async promptLimit(model) {
      const signedIn = await auth.token();
      if (signedIn === undefined) return undefined;
      const key = keyOf(signedIn.token);
      const models = kept(key) ?? (await listings.get(key));
      return models?.find(({ id }) => id === model)?.maxPromptTokens;
    },
  };
}
