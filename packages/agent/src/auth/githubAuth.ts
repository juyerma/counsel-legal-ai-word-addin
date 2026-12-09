import type { GitHubAuthStatus } from "@counsel/shared";
import { z } from "zod";
import { GitHubOAuthError, type createGitHubOAuth, type DeviceCode, type GitHubTokens } from "./deviceFlow";
import type { SecretStore } from "./secretStore";

export interface GitHubAuth {
  status(): Promise<GitHubAuthStatus>;
  /** Pending; polls in the background until done. */
  startDeviceFlow(): Promise<GitHubAuthStatus>;
  cancelDeviceFlow(): Promise<GitHubAuthStatus>;
  /** A no-op in "env". */
  signOut(): Promise<GitHubAuthStatus>;
  /** Refreshed when less than 90 minutes remain; `expiresIn` is in seconds. */
  token(): Promise<{ token: string; expiresIn?: number } | undefined>;
  /**
   * Copilot refused `token`, one `token()` returned. A token from the sign-in in use is renewed once; a sign-in that
   * GitHub won't renew, or whose renewed token Copilot refuses too, is dropped. `GITHUB_TOKEN` is marked refused.
   */
  rejected(token: string): Promise<Rejection>;
  /** Stops any polling, then waits up to two seconds for a refresh under way and the store's writes to finish. */
  close(): Promise<void>;
}

/**
 * Where the sign-in stands once Copilot refused one of its tokens: signed out (dropped, or there was none); renewed
 * or replaced, so the next run gets another token; `GITHUB_TOKEN`, which can't be renewed; or kept as it was, as
 * GitHub couldn't be reached to renew it.
 */
export type Rejection = "signed_out" | "renewed" | "env" | "unreachable";

/** A token Copilot can run with; `expiresIn` is absent for a token that never expires. */
type GitHubToken = { token: string; expiresIn?: number };

/** A token is refreshed this long before it expires, so a run never starts on one about to die. */
const REFRESH_BEFORE_MS = 90 * 60_000;
/** How long closing waits for a refresh under way and the store's writes. */
const CLOSE_LIMIT_MS = 2_000;

/** The sign-in as the secret store keeps it; times are ms since the epoch. */
const SavedSignIn = z.object({
  accessToken: z.string().min(1),
  expiresAt: z.number().optional(),
  refreshToken: z.string().min(1).optional(),
  refreshExpiresAt: z.number().optional(),
  login: z.string().min(1).max(100).optional(),
});
type SavedSignIn = z.infer<typeof SavedSignIn>;

/**
 * `saved` is false when the store couldn't keep it, so it lasts only as long as the process. `refused`: Copilot
 * refused its access token. `renewedAfterRefusal`: its access token replaced one Copilot refused, so if Copilot
 * refuses this one too, renewing again won't help.
 */
type SignIn = { tokens: SavedSignIn; saved: boolean; refused?: boolean; renewedAfterRefusal?: boolean };

type Attempt = { code: DeviceCode; expiresAt: number; stop(): void; stopped: Promise<void> };

function codeOf(error: unknown): string {
  return error instanceof GitHubOAuthError ? error.code : "unexpected";
}

/** GitHub couldn't be reached or failed on its side: worth asking again while the code is still valid. */
function isTransient(code: string): boolean {
  return code === "network_error" || /^http_5\d\d$/.test(code);
}

function parseSaved(raw: string): SavedSignIn | undefined {
  try {
    return SavedSignIn.parse(JSON.parse(raw));
  } catch {
    return undefined;
  }
}

/**
 * The service's GitHub sign-in. `GITHUB_TOKEN` (`envToken`) wins over everything and is never stored. Otherwise the
 * lawyer signs in with the device flow; the sign-in is kept in `store` and its token refreshed before it expires.
 * Logs carry codes only, never a token, a device or user code, or the account's login.
 */
export function createGitHubAuth(deps: {
  oauth: ReturnType<typeof createGitHubOAuth>;
  store: SecretStore;
  envToken?: string;
  now?: () => number;
  sleep?: (ms: number) => Promise<void>;
  log: { warn(d: Record<string, unknown>, m: string): void };
}): GitHubAuth {
  const { oauth, store, envToken, log } = deps;
  const now = deps.now ?? Date.now;
  // An unref'd timer, so a sign-in waiting to poll never keeps the process alive.
  const sleep = deps.sleep ?? ((ms: number) => new Promise<void>((resolve) => setTimeout(resolve, ms).unref()));

  let signIn: SignIn | undefined;
  let attempt: Attempt | undefined;
  let lastError: GitHubAuthStatus["error"];
  let loaded: Promise<void> | undefined;
  let starting: Promise<GitHubAuthStatus> | undefined;
  let refreshing: { of: SignIn; result: Promise<GitHubToken | undefined> } | undefined;
  /** Bumped by cancel, sign-out and close, so a device code requested before them is dropped. */
  let epoch = 0;
  let closed = false;
  /** Copilot refused `GITHUB_TOKEN`; it can't be renewed, so this lasts until the service restarts. */
  let envRefused = false;
  /** Store writes run one after another, so a sign-out's delete always lands after an earlier save. */
  let writes: Promise<unknown> = Promise.resolve();

  /** Saves `tokens`, or deletes the saved sign-in; false when the store couldn't be used. */
  function persist(tokens: SavedSignIn | undefined): Promise<boolean> {
    const write = writes.then(() => (tokens === undefined ? store.delete() : store.set(JSON.stringify(tokens))));
    const done = write.then(
      () => true,
      () => {
        const what = tokens === undefined ? "remove" : "save";
        log.warn({ store: store.kind }, `couldn't ${what} the GitHub sign-in`);
        return false;
      },
    );
    writes = done;
    return done;
  }

  async function load(): Promise<void> {
    let raw: string | undefined;
    try {
      raw = await store.get();
    } catch {
      log.warn({ store: store.kind }, "couldn't read the saved GitHub sign-in");
      return;
    }
    if (raw === undefined) return;
    const tokens = parseSaved(raw);
    if (tokens !== undefined) {
      signIn = { tokens, saved: true };
      return;
    }
    log.warn({ store: store.kind }, "the saved GitHub sign-in is unreadable; removing it");
    await persist(undefined);
  }

  /** Reads the saved sign-in once; the keychain may ask the user, so a failed read isn't retried. */
  function ready(): Promise<void> {
    loaded ??= load();
    return loaded;
  }

  function renewable(tokens: SavedSignIn): boolean {
    return tokens.refreshToken !== undefined && (tokens.refreshExpiresAt ?? Infinity) > now();
  }

  /** The access token, unless it has expired. */
  function usable(tokens: SavedSignIn): GitHubToken | undefined {
    if (tokens.expiresAt === undefined) return { token: tokens.accessToken };
    const remaining = tokens.expiresAt - now();
    return remaining > 0 ? { token: tokens.accessToken, expiresIn: Math.floor(remaining / 1000) } : undefined;
  }

  async function drop(current: SignIn): Promise<void> {
    if (signIn !== current) return;
    signIn = undefined;
    await persist(undefined);
  }

  /** The sign-in, once loaded; one whose token has expired with no way to renew it is dropped. */
  async function live(): Promise<SignIn | undefined> {
    await ready();
    const current = signIn;
    if (current === undefined || usable(current.tokens) !== undefined || renewable(current.tokens)) return current;
    await drop(current);
    return undefined;
  }

  function currentStatus(): GitHubAuthStatus {
    if (attempt !== undefined) {
      return {
        state: "pending",
        userCode: attempt.code.userCode,
        verificationUri: attempt.code.verificationUri,
        expiresAt: new Date(attempt.expiresAt).toISOString(),
      };
    }
    if (signIn !== undefined) {
      const { login } = signIn.tokens;
      return { state: "signed_in", ...(login !== undefined && { login }), saved: signIn.saved };
    }
    return { state: "signed_out", ...(lastError !== undefined && { error: lastError }) };
  }

  /** Ends `current` if it is still the attempt in progress. */
  function end(current: Attempt, error?: GitHubAuthStatus["error"]): void {
    if (attempt !== current) return;
    attempt = undefined;
    current.stop();
    lastError = error;
  }

  /** Stops whatever sign-in is starting or pending. */
  function abandon(): void {
    epoch += 1;
    starting = undefined;
    if (attempt !== undefined) end(attempt);
    lastError = undefined;
  }

  async function complete(current: Attempt, tokens: GitHubTokens): Promise<void> {
    let login: string | undefined;
    try {
      login = SavedSignIn.shape.login.safeParse(await oauth.login(tokens.accessToken)).data;
    } catch (error) {
      log.warn({ code: codeOf(error) }, "couldn't look up the GitHub account");
    }
    if (attempt !== current) return;
    const next: SavedSignIn = { ...tokens, ...(login !== undefined && { login }) };
    const saved = await persist(next);
    if (attempt !== current) {
      // Cancelled while saving, so the save is undone; a shutdown leaves it for the next start.
      if (!closed) await persist(undefined);
      return;
    }
    end(current);
    signIn = { tokens: next, saved };
  }

  async function poll(current: Attempt): Promise<void> {
    let interval = current.code.interval;
    try {
      while (attempt === current) {
        await Promise.race([sleep(interval * 1000), current.stopped]);
        if (attempt !== current) return;
        if (now() >= current.expiresAt) return end(current, "expired");
        const result = await oauth.pollOnce(current.code.deviceCode);
        // Cancelled or closed while GitHub answered: the answer, even a token, is dropped without another request.
        if (attempt !== current) return;
        switch (result.kind) {
          case "pending":
            break;
          case "slow_down":
            interval = result.interval;
            break;
          case "token":
            return await complete(current, result.tokens);
          case "denied":
          case "expired":
            return end(current, result.kind);
          case "failed":
            log.warn({ code: result.code }, "couldn't check the GitHub sign-in");
            if (!isTransient(result.code)) return end(current, "failed");
        }
      }
    } catch (error) {
      log.warn({ code: codeOf(error) }, "couldn't finish the GitHub sign-in");
      end(current, "failed");
    }
  }

  async function begin(at: number): Promise<GitHubAuthStatus> {
    lastError = undefined;
    let code: DeviceCode;
    try {
      code = await oauth.requestDeviceCode();
    } catch (error) {
      log.warn({ code: codeOf(error) }, "couldn't start the GitHub sign-in");
      if (at === epoch) lastError = "failed";
      return currentStatus();
    }
    if (at !== epoch) return currentStatus();
    let stop = (): void => undefined;
    const stopped = new Promise<void>((resolve) => (stop = resolve));
    const current: Attempt = { code, expiresAt: now() + code.expiresIn * 1000, stop, stopped };
    attempt = current;
    void poll(current);
    return currentStatus();
  }

  /**
   * Swaps the refresh token for new tokens, saving them before the new access token is handed out. A sign-in whose
   * access token Copilot refused is dropped when GitHub turns the refresh down for any reason but its own trouble.
   */
  async function renew(current: SignIn): Promise<GitHubToken | undefined> {
    const { refreshToken, login } = current.tokens;
    if (refreshToken === undefined) return usable(current.tokens);
    if (!renewable(current.tokens)) {
      await drop(current);
      return undefined;
    }
    let fresh: GitHubTokens;
    try {
      fresh = await oauth.refresh(refreshToken);
    } catch (error) {
      const code = codeOf(error);
      log.warn({ code }, "couldn't refresh the GitHub token");
      const turnedDown = code === "bad_refresh_token" || (current.refused === true && !isTransient(code));
      if (!turnedDown) return usable(current.tokens);
      await drop(current);
      return undefined;
    }
    if (signIn !== current) return undefined;
    const tokens: SavedSignIn = { ...fresh, ...(login !== undefined && { login }) };
    const saved = await persist(tokens);
    // Signed out meanwhile: its delete was queued after this save.
    if (signIn !== current) return undefined;
    signIn = { tokens, saved, ...(current.refused === true && { renewedAfterRefusal: true }) };
    return usable(tokens);
  }

  /** Renews `current`, or joins the renewal of it already under way. */
  function refresh(current: SignIn): Promise<GitHubToken | undefined> {
    if (refreshing?.of !== current) {
      const result: Promise<GitHubToken | undefined> = renew(current).finally(() => {
        if (refreshing?.result === result) refreshing = undefined;
      });
      refreshing = { of: current, result };
    }
    return refreshing.result;
  }

  const envStatus = (): GitHubAuthStatus => ({ state: "env", ...(envRefused && { rejected: true }) });

  return {
    async status() {
      if (envToken !== undefined) return envStatus();
      await live();
      return currentStatus();
    },

    async startDeviceFlow() {
      if (envToken !== undefined) return envStatus();
      await live();
      if (closed || signIn !== undefined || attempt !== undefined) return currentStatus();
      if (starting === undefined) {
        const started: Promise<GitHubAuthStatus> = begin(epoch).finally(() => {
          if (starting === started) starting = undefined;
        });
        starting = started;
      }
      return starting;
    },

    async cancelDeviceFlow() {
      if (envToken !== undefined) return envStatus();
      await ready();
      abandon();
      return currentStatus();
    },

    async signOut() {
      if (envToken !== undefined) return envStatus();
      await ready();
      abandon();
      signIn = undefined;
      await persist(undefined);
      return currentStatus();
    },

    async token() {
      if (envToken !== undefined) return { token: envToken };
      const current = await live();
      if (current === undefined) return undefined;
      const { expiresAt } = current.tokens;
      if (expiresAt === undefined || expiresAt - now() >= REFRESH_BEFORE_MS) return usable(current.tokens);
      return refresh(current);
    },

    async rejected(token) {
      if (envToken !== undefined) {
        envRefused = true;
        return "env";
      }
      await ready();
      const current = signIn;
      if (current === undefined) return "signed_out";
      // A token the sign-in has since replaced: the next run gets the new one.
      if (current.tokens.accessToken !== token) return "renewed";
      if (current.renewedAfterRefusal === true || current.tokens.refreshToken === undefined) {
        await drop(current);
        return "signed_out";
      }
      current.refused = true;
      await refresh(current);
      if (signIn === undefined) return "signed_out";
      return signIn === current ? "unreachable" : "renewed";
    },

    async close() {
      closed = true;
      abandon();
      // A refresh GitHub has answered has made the saved refresh token useless: its replacement must reach the store.
      const settled = (refreshing?.result ?? Promise.resolve()).then(
        () => writes,
        () => writes,
      );
      let timer: NodeJS.Timeout | undefined;
      const limit = new Promise<void>((resolve) => (timer = setTimeout(resolve, CLOSE_LIMIT_MS)));
      await Promise.race([settled, limit]);
      clearTimeout(timer);
    },
  };
}
