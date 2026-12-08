import { z } from "zod";

/** `expiresIn` and `interval` are in seconds, as GitHub gives them. */
export type DeviceCode = {
  deviceCode: string;
  userCode: string;
  verificationUri: string;
  expiresIn: number;
  interval: number;
};
/** `expiresAt` and `refreshExpiresAt` are ms since the epoch; both are absent for a token that never expires. */
export type GitHubTokens = {
  accessToken: string;
  expiresAt?: number;
  refreshToken?: string;
  refreshExpiresAt?: number;
};
export type PollResult =
  | { kind: "pending" }
  | { kind: "slow_down"; interval: number }
  | { kind: "token"; tokens: GitHubTokens }
  | { kind: "denied" }
  | { kind: "expired" }
  | { kind: "failed"; code: string };

/**
 * A GitHub sign-in request that didn't succeed. `code` is GitHub's OAuth error code (such as `bad_refresh_token`),
 * `http_<status>`, `network_error` or `invalid_response`; neither it nor the message ever carries a token or a code.
 */
export class GitHubOAuthError extends Error {
  readonly code: string;
  constructor(what: string, code: string) {
    super(`${what} failed: ${code}`);
    this.name = "GitHubOAuthError";
    this.code = code;
  }
}

const DEVICE_GRANT = "urn:ietf:params:oauth:grant-type:device_code";
/** GitHub's default minimum polling interval, in seconds. */
const DEFAULT_INTERVAL_S = 5;
const SLOW_DOWN_STEP_S = 5;
const REQUEST_TIMEOUT_MS = 30_000;
/** OAuth error codes are lowercase words; anything else (which could be an echoed secret) is not passed on. */
const OAUTH_ERROR_CODE = /^[a-z][a-z_]{0,63}$/;

const DeviceCodeBody = z.object({
  device_code: z.string().min(1),
  user_code: z.string().min(1),
  verification_uri: z.url({ protocol: /^https?$/ }),
  expires_in: z.number().positive(),
  interval: z.number().positive().optional(),
});
const TokenBody = z.object({
  access_token: z.string().min(1),
  expires_in: z.number().positive().optional(),
  refresh_token: z.string().min(1).optional(),
  refresh_token_expires_in: z.number().positive().optional(),
});
const UserBody = z.object({ login: z.string().min(1) });
const Interval = z.number().positive();

/** What an endpoint answered: a JSON object below 500, or the code of why there is nothing to read. */
type Answer = { ok: boolean; status: number; body: Record<string, unknown> } | { code: string };

/** Why a JSON answer can't be used: GitHub's error code, else its HTTP status, else an unexpected shape. */
function problem(answer: { ok: boolean; status: number; body: Record<string, unknown> }): string {
  const { error } = answer.body;
  if (typeof error === "string") return OAUTH_ERROR_CODE.test(error) ? error : "invalid_response";
  return answer.ok ? "invalid_response" : `http_${answer.status}`;
}

/** GitHub's token answer, with lifetimes counted from `issuedAt`: taken before the request, so never late. */
function toTokens(body: Record<string, unknown>, issuedAt: number): GitHubTokens | undefined {
  const parsed = TokenBody.safeParse(body);
  if (!parsed.success) return undefined;
  const { access_token, expires_in, refresh_token, refresh_token_expires_in } = parsed.data;
  return {
    accessToken: access_token,
    ...(expires_in !== undefined && { expiresAt: issuedAt + expires_in * 1000 }),
    ...(refresh_token !== undefined && { refreshToken: refresh_token }),
    ...(refresh_token_expires_in !== undefined && { refreshExpiresAt: issuedAt + refresh_token_expires_in * 1000 }),
  };
}

/**
 * The OAuth device flow for a GitHub App, which needs only the app's public client ID: request a code for the user
 * to enter on GitHub, poll until they approve, refresh the expiring user token, and look up who signed in.
 */
export function createGitHubOAuth(deps: {
  clientId: string;
  baseUrl?: string;
  apiBaseUrl?: string;
  fetch?: typeof fetch;
  now?: () => number;
}): {
  requestDeviceCode(): Promise<DeviceCode>;
  pollOnce(deviceCode: string): Promise<PollResult>;
  refresh(refreshToken: string): Promise<GitHubTokens>;
  login(accessToken: string): Promise<string>;
} {
  const baseUrl = (deps.baseUrl ?? "https://github.com").replace(/\/+$/, "");
  const apiBaseUrl = (deps.apiBaseUrl ?? "https://api.github.com").replace(/\/+$/, "");
  const fetchImpl = deps.fetch ?? fetch;
  const now = deps.now ?? Date.now;
  // The interval for the code being polled, so a slow_down can lengthen it.
  let polling: { deviceCode: string; interval: number } | undefined;

  async function call(url: string, init: RequestInit): Promise<Answer> {
    let response: Response;
    let text: string;
    try {
      response = await fetchImpl(url, { ...init, signal: AbortSignal.timeout(REQUEST_TIMEOUT_MS) });
      text = await response.text();
    } catch {
      return { code: "network_error" };
    }
    if (response.status >= 500) return { code: `http_${response.status}` };
    let body: unknown;
    try {
      body = JSON.parse(text);
    } catch {
      return { code: `http_${response.status}` };
    }
    if (typeof body !== "object" || body === null || Array.isArray(body)) return { code: `http_${response.status}` };
    return { ok: response.ok, status: response.status, body: body as Record<string, unknown> };
  }

  function post(path: string, form: Record<string, string>): Promise<Answer> {
    return call(`${baseUrl}${path}`, {
      method: "POST",
      headers: { Accept: "application/json", "Content-Type": "application/x-www-form-urlencoded" },
      body: new URLSearchParams(form),
    });
  }

  function slowDown(deviceCode: string, body: Record<string, unknown>): PollResult {
    const current = polling?.deviceCode === deviceCode ? polling.interval : DEFAULT_INTERVAL_S;
    const stated = Interval.safeParse(body.interval);
    const interval = Math.max(current + SLOW_DOWN_STEP_S, stated.success ? stated.data : 0);
    polling = { deviceCode, interval };
    return { kind: "slow_down", interval };
  }

  async function poll(deviceCode: string): Promise<PollResult> {
    const issuedAt = now();
    const answer = await post("/login/oauth/access_token", {
      client_id: deps.clientId,
      device_code: deviceCode,
      grant_type: DEVICE_GRANT,
    });
    if ("code" in answer) return { kind: "failed", code: answer.code };
    switch (answer.body.error) {
      case "authorization_pending":
        return { kind: "pending" };
      case "slow_down":
        return slowDown(deviceCode, answer.body);
      case "access_denied":
        return { kind: "denied" };
      case "expired_token":
      case "token_expired":
        return { kind: "expired" };
    }
    const tokens = answer.ok ? toTokens(answer.body, issuedAt) : undefined;
    return tokens === undefined ? { kind: "failed", code: problem(answer) } : { kind: "token", tokens };
  }

  return {
    async requestDeviceCode(): Promise<DeviceCode> {
      const what = "GitHub's device code request";
      const answer = await post("/login/device/code", { client_id: deps.clientId });
      if ("code" in answer) throw new GitHubOAuthError(what, answer.code);
      const parsed = DeviceCodeBody.safeParse(answer.body);
      if (!answer.ok || !parsed.success) throw new GitHubOAuthError(what, problem(answer));
      const { device_code, user_code, verification_uri, expires_in, interval } = parsed.data;
      polling = { deviceCode: device_code, interval: interval ?? DEFAULT_INTERVAL_S };
      return {
        deviceCode: device_code,
        userCode: user_code,
        verificationUri: verification_uri,
        expiresIn: expires_in,
        interval: polling.interval,
      };
    },

    async pollOnce(deviceCode: string): Promise<PollResult> {
      const result = await poll(deviceCode);
      const finished = result.kind === "token" || result.kind === "denied" || result.kind === "expired";
      if (finished && polling?.deviceCode === deviceCode) polling = undefined;
      return result;
    },

    async refresh(refreshToken: string): Promise<GitHubTokens> {
      const what = "GitHub's token refresh";
      const issuedAt = now();
      const answer = await post("/login/oauth/access_token", {
        client_id: deps.clientId,
        grant_type: "refresh_token",
        refresh_token: refreshToken,
      });
      if ("code" in answer) throw new GitHubOAuthError(what, answer.code);
      const tokens = answer.ok ? toTokens(answer.body, issuedAt) : undefined;
      if (tokens === undefined) throw new GitHubOAuthError(what, problem(answer));
      return tokens;
    },

    async login(accessToken: string): Promise<string> {
      const what = "GitHub's user lookup";
      const answer = await call(`${apiBaseUrl}/user`, {
        method: "GET",
        headers: { Accept: "application/json", Authorization: `Bearer ${accessToken}` },
      });
      if ("code" in answer) throw new GitHubOAuthError(what, answer.code);
      const parsed = UserBody.safeParse(answer.body);
      if (!answer.ok || !parsed.success) throw new GitHubOAuthError(what, problem(answer));
      return parsed.data.login;
    },
  };
}
