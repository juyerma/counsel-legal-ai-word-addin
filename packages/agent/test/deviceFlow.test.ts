import { expect, test, vi } from "vitest";
import { createGitHubOAuth, GitHubOAuthError } from "../src/auth/deviceFlow";

const CLIENT_ID = "Iv23liTestClient";
const NOW = 1_800_000_000_000;
const DEVICE_CODE = "3584d83530557fdd1f46af8289938c8ef79f9dc5";
const USER_CODE = "WDJB-MJHT";
const ACCESS_TOKEN = "ghu_16C7e42F292c6912E7710c838347Ae178B4a";
const REFRESH_TOKEN = "ghr_1B4a2e77838347a7E420ce178F2E7c6912E169246c34E1ccbF66C46812d16D5B1A9Dc86A1498";
const SECRETS = [DEVICE_CODE, USER_CODE, ACCESS_TOKEN, REFRESH_TOKEN];

type Reply = { status?: number; json?: unknown; text?: string } | Error;

/** A fake `fetch` that answers each call with the next reply and records what was sent. */
function fakeFetch(...replies: Reply[]) {
  const queue = [...replies];
  const fetch = vi.fn<typeof globalThis.fetch>(() => {
    const reply = queue.shift();
    if (reply === undefined) return Promise.reject(new Error("unexpected request"));
    if (reply instanceof Error) return Promise.reject(reply);
    const body = reply.text ?? JSON.stringify(reply.json);
    const headers = { "Content-Type": "application/json" };
    return Promise.resolve(new Response(body, { status: reply.status ?? 200, headers }));
  });
  const sent = (index: number) => {
    const call = fetch.mock.calls[index];
    if (call === undefined) throw new Error(`no request ${index}`);
    const [url, init] = call;
    const body = init?.body instanceof URLSearchParams ? init.body : new URLSearchParams();
    return {
      url: url instanceof Request ? url.url : url.toString(),
      method: init?.method ?? "GET",
      headers: new Headers(init?.headers),
      form: Object.fromEntries(body),
    };
  };
  return { fetch, sent };
}

function oauth(fetch: typeof globalThis.fetch) {
  return createGitHubOAuth({ clientId: CLIENT_ID, fetch, now: () => NOW });
}

const deviceCodeReply = {
  json: {
    device_code: DEVICE_CODE,
    user_code: USER_CODE,
    verification_uri: "https://github.com/login/device",
    expires_in: 900,
    interval: 5,
  },
};

const tokenReply = {
  json: {
    access_token: ACCESS_TOKEN,
    expires_in: 28800,
    refresh_token: REFRESH_TOKEN,
    refresh_token_expires_in: 15897600,
    token_type: "bearer",
    scope: "",
  },
};

/** Every string an outcome could surface: for an error, its text, stack, own properties and cause chain. */
function surfaces(outcome: unknown): string {
  const parts: string[] = [];
  let current: unknown = outcome;
  for (let depth = 0; current !== undefined && depth < 5; depth++) {
    if (!(current instanceof Error)) {
      parts.push(JSON.stringify(current));
      break;
    }
    parts.push(current.toString(), current.message, current.stack ?? "", JSON.stringify(current));
    current = current.cause;
  }
  return parts.join("\n");
}

async function caught(promise: Promise<unknown>): Promise<unknown> {
  try {
    await promise;
  } catch (error) {
    return error;
  }
  throw new Error("expected a rejection");
}

test("requests a device code with only the client id", async () => {
  const { fetch, sent } = fakeFetch(deviceCodeReply);

  const code = await oauth(fetch).requestDeviceCode();

  expect(code).toEqual({
    deviceCode: DEVICE_CODE,
    userCode: USER_CODE,
    verificationUri: "https://github.com/login/device",
    expiresIn: 900,
    interval: 5,
  });
  const request = sent(0);
  expect(request.url).toBe("https://github.com/login/device/code");
  expect(request.method).toBe("POST");
  expect(request.headers.get("accept")).toBe("application/json");
  expect(request.headers.get("content-type")).toBe("application/x-www-form-urlencoded");
  expect(request.form).toEqual({ client_id: CLIENT_ID });
});

test("the base URLs can point at another GitHub", async () => {
  const { fetch, sent } = fakeFetch(deviceCodeReply, tokenReply, { json: { login: "octocat" } });
  const client = createGitHubOAuth({
    clientId: CLIENT_ID,
    baseUrl: "http://127.0.0.1:4010/",
    apiBaseUrl: "http://127.0.0.1:4010/api",
    fetch,
    now: () => NOW,
  });

  await client.requestDeviceCode();
  await client.pollOnce(DEVICE_CODE);
  await client.login(ACCESS_TOKEN);

  expect([sent(0).url, sent(1).url, sent(2).url]).toEqual([
    "http://127.0.0.1:4010/login/device/code",
    "http://127.0.0.1:4010/login/oauth/access_token",
    "http://127.0.0.1:4010/api/user",
  ]);
});

test("polling maps pending, slow_down (+5 s), denied, expired and a token", async () => {
  const { fetch, sent } = fakeFetch(
    deviceCodeReply,
    { json: { error: "authorization_pending" } },
    { json: { error: "slow_down", interval: 10 } },
    { json: { error: "slow_down" } },
    { json: { error: "access_denied" } },
    { json: { error: "expired_token" } },
    { json: { error: "incorrect_device_code" } },
    tokenReply,
  );
  const client = oauth(fetch);
  const { deviceCode } = await client.requestDeviceCode();

  const results = [];
  for (let i = 0; i < 7; i++) results.push(await client.pollOnce(deviceCode));

  expect(results).toEqual([
    { kind: "pending" },
    { kind: "slow_down", interval: 10 },
    { kind: "slow_down", interval: 15 },
    { kind: "denied" },
    { kind: "expired" },
    { kind: "failed", code: "incorrect_device_code" },
    { kind: "token", tokens: expect.objectContaining({ accessToken: ACCESS_TOKEN }) as unknown },
  ]);
  const poll = sent(1);
  expect(poll.url).toBe("https://github.com/login/oauth/access_token");
  expect(poll.method).toBe("POST");
  expect(poll.headers.get("accept")).toBe("application/json");
  expect(poll.form).toEqual({
    client_id: CLIENT_ID,
    device_code: DEVICE_CODE,
    grant_type: "urn:ietf:params:oauth:grant-type:device_code",
  });
});

test("slow_down adds 5 s to GitHub's default interval for a code this client didn't request", async () => {
  const { fetch } = fakeFetch({ json: { error: "slow_down" } });

  expect(await oauth(fetch).pollOnce(DEVICE_CODE)).toEqual({ kind: "slow_down", interval: 10 });
});

test("a non-JSON, 5xx, empty or unreachable poll fails with a code", async () => {
  const { fetch } = fakeFetch(
    { status: 502, text: "<html>Bad gateway</html>" },
    { status: 503, json: { error: "authorization_pending" } },
    { status: 200, text: "not json" },
    { json: {} },
    { status: 429, json: { message: "rate limited" } },
    new TypeError("fetch failed"),
  );
  const client = oauth(fetch);

  const results = [];
  for (let i = 0; i < 6; i++) results.push(await client.pollOnce(DEVICE_CODE));

  expect(results).toEqual([
    { kind: "failed", code: "http_502" },
    { kind: "failed", code: "http_503" },
    { kind: "failed", code: "http_200" },
    { kind: "failed", code: "invalid_response" },
    { kind: "failed", code: "http_429" },
    { kind: "failed", code: "network_error" },
  ]);
});

test("a token response carries 8-hour expiry and a rotated refresh token", async () => {
  const { fetch } = fakeFetch(tokenReply);

  const result = await oauth(fetch).pollOnce(DEVICE_CODE);

  expect(result).toEqual({
    kind: "token",
    tokens: {
      accessToken: ACCESS_TOKEN,
      expiresAt: NOW + 8 * 60 * 60 * 1000,
      refreshToken: REFRESH_TOKEN,
      refreshExpiresAt: NOW + 15897600 * 1000,
    },
  });
});

test("a token that never expires has no expiry and no refresh token", async () => {
  const { fetch } = fakeFetch({ json: { access_token: ACCESS_TOKEN, token_type: "bearer", scope: "" } });

  expect(await oauth(fetch).pollOnce(DEVICE_CODE)).toEqual({ kind: "token", tokens: { accessToken: ACCESS_TOKEN } });
});

test("refresh sends grant_type=refresh_token without a client secret", async () => {
  const rotated = { ...tokenReply.json, access_token: "ghu_rotated", refresh_token: "ghr_rotated" };
  const { fetch, sent } = fakeFetch({ json: rotated });

  const tokens = await oauth(fetch).refresh(REFRESH_TOKEN);

  expect(tokens).toEqual({
    accessToken: "ghu_rotated",
    expiresAt: NOW + 28800 * 1000,
    refreshToken: "ghr_rotated",
    refreshExpiresAt: NOW + 15897600 * 1000,
  });
  const request = sent(0);
  expect(request.url).toBe("https://github.com/login/oauth/access_token");
  expect(request.method).toBe("POST");
  expect(request.headers.get("accept")).toBe("application/json");
  expect(request.form).toEqual({ client_id: CLIENT_ID, grant_type: "refresh_token", refresh_token: REFRESH_TOKEN });
});

test("a rejected refresh throws GitHub's error code", async () => {
  const { fetch } = fakeFetch(
    { json: { error: "bad_refresh_token", error_description: "The refresh token passed is incorrect or expired." } },
    { status: 500, text: "oops" },
  );
  const client = oauth(fetch);

  const rejected = await caught(client.refresh(REFRESH_TOKEN));
  expect(rejected).toBeInstanceOf(GitHubOAuthError);
  expect(rejected).toMatchObject({ code: "bad_refresh_token" });
  expect(await caught(client.refresh(REFRESH_TOKEN))).toMatchObject({ code: "http_500" });
});

test("login reads the user's login with the access token as a bearer", async () => {
  const { fetch, sent } = fakeFetch(
    { json: { login: "octocat", id: 1 } },
    { status: 401, json: { message: "Bad credentials" } },
  );
  const client = oauth(fetch);

  expect(await client.login(ACCESS_TOKEN)).toBe("octocat");
  const request = sent(0);
  expect(request.url).toBe("https://api.github.com/user");
  expect(request.method).toBe("GET");
  expect(request.headers.get("accept")).toBe("application/json");
  expect(request.headers.get("authorization")).toBe(`Bearer ${ACCESS_TOKEN}`);
  expect(await caught(client.login(ACCESS_TOKEN))).toMatchObject({ code: "http_401" });
});

test("a device code request GitHub refuses throws its error code", async () => {
  const { fetch } = fakeFetch(
    { json: { error: "device_flow_disabled" } },
    { json: { ...deviceCodeReply.json, verification_uri: "javascript:alert(1)" } },
  );
  const client = oauth(fetch);

  expect(await caught(client.requestDeviceCode())).toMatchObject({ code: "device_flow_disabled" });
  expect(await caught(client.requestDeviceCode())).toMatchObject({ code: "invalid_response" });
});

test("errors never contain the token or the device code", async () => {
  const echo = SECRETS.join(" ");
  const { fetch } = fakeFetch(
    // GitHub's own error fields, echoing every secret back.
    { json: { error: "device_flow_disabled", error_description: echo, error_uri: echo } },
    { json: { error: `slow ${echo}`, error_description: echo } },
    { status: 400, text: echo },
    new Error(`socket hang up ${echo}`),
    { json: { error: "bad_refresh_token", error_description: echo } },
    { status: 401, json: { message: echo } },
    new Error(`connect ECONNRESET ${echo}`),
    { json: { login: { name: echo } } },
  );
  const client = oauth(fetch);

  const outcomes: unknown[] = [
    await caught(client.requestDeviceCode()),
    await client.pollOnce(DEVICE_CODE),
    await client.pollOnce(DEVICE_CODE),
    await client.pollOnce(DEVICE_CODE),
    await caught(client.refresh(REFRESH_TOKEN)),
    await caught(client.login(ACCESS_TOKEN)),
    await caught(client.login(ACCESS_TOKEN)),
    await caught(client.login(ACCESS_TOKEN)),
  ];

  expect(outcomes.slice(1, 4)).toEqual([
    { kind: "failed", code: "invalid_response" },
    { kind: "failed", code: "http_400" },
    { kind: "failed", code: "network_error" },
  ]);
  for (const outcome of outcomes) {
    for (const secret of SECRETS) expect(surfaces(outcome)).not.toContain(secret);
  }
  for (const error of [outcomes[0], ...outcomes.slice(4)]) expect(error).toBeInstanceOf(GitHubOAuthError);
});
