import { GitHubAuthStatus } from "@counsel/shared";
import { afterEach, describe, expect, it, vi } from "vitest";
import { GitHubOAuthError, type DeviceCode, type GitHubTokens, type PollResult } from "../src/auth/deviceFlow";
import { createGitHubAuth, type GitHubAuth } from "../src/auth/githubAuth";
import { createMemoryStore, SecretStoreUnavailable, type SecretStore } from "../src/auth/secretStore";
import { DEVICE, DEVICE_CODE, fakeOAuth, LOGIN, tokens, USER_CODE, VERIFICATION_URI } from "./helpers/githubAuth";

const NOW = Date.parse("2026-12-08T12:00:00.000Z");
const MINUTE = 60_000;
const HOUR = 60 * MINUTE;

let clock = NOW;
const auths: GitHubAuth[] = [];

afterEach(async () => {
  await Promise.all(auths.splice(0).map((auth) => auth.close()));
  clock = NOW;
});

type Deps = Parameters<typeof createGitHubAuth>[0];
type Warning = { details: Record<string, unknown>; message: string };

/** A sign-in on the test clock that polls every millisecond unless given a sleep, recording its warnings. */
function make(deps: Partial<Deps> = {}): { auth: GitHubAuth; warnings: Warning[] } {
  const warnings: Warning[] = [];
  const auth = createGitHubAuth({
    oauth: fakeOAuth(),
    store: createMemoryStore(),
    now: () => clock,
    sleep: () => new Promise((resolve) => setTimeout(resolve, 1)),
    log: { warn: (details, message) => warnings.push({ details, message }) },
    ...deps,
  });
  auths.push(auth);
  return { auth, warnings };
}

/** Poll answers in order, then `pending`. */
function polls(...results: PollResult[]): (deviceCode: string) => Promise<PollResult> {
  return () => Promise.resolve(results.shift() ?? { kind: "pending" });
}

/** A sleep that waits until the test lets it go, recording how long each wait was meant to be. */
function steppedSleep(): { sleep: (ms: number) => Promise<void>; waits: number[]; step: () => Promise<void> } {
  const waiting: (() => void)[] = [];
  const waits: number[] = [];
  return {
    sleep: (ms) => {
      waits.push(ms);
      return new Promise((resolve) => waiting.push(resolve));
    },
    waits,
    step: async () => {
      await vi.waitFor(() => expect(waiting.length).toBeGreaterThan(0));
      waiting.shift()?.();
    },
  };
}

/** A memory store whose saves each wait until the test lets them go; `ops` lists the writes that finished. */
function gatedStore(initial?: string): {
  store: SecretStore;
  ops: string[];
  saving: () => Promise<void>;
  release: () => void;
} {
  const inner = createMemoryStore(initial);
  const gates: (() => void)[] = [];
  const ops: string[] = [];
  return {
    store: {
      ...inner,
      async set(value) {
        await new Promise<void>((resolve) => gates.push(resolve));
        await inner.set(value);
        ops.push("set");
      },
      async delete() {
        await inner.delete();
        ops.push("delete");
      },
    },
    ops,
    saving: () => vi.waitFor(() => expect(gates.length).toBeGreaterThan(0)),
    release: () => gates.shift()?.(),
  };
}

/** Lets anything a test just stopped run on, if it wrongly would. */
const settle = () => new Promise((resolve) => setTimeout(resolve, 20));

function saved(value: GitHubTokens & { login?: string }): string {
  return JSON.stringify(value);
}

async function stored(store: SecretStore): Promise<unknown> {
  const value = await store.get();
  return value === undefined ? undefined : JSON.parse(value);
}

const pending = {
  state: "pending",
  userCode: USER_CODE,
  verificationUri: VERIFICATION_URI,
  expiresAt: "2026-12-08T12:15:00.000Z",
};

describe("GitHub sign-in", () => {
  it("GITHUB_TOKEN wins and the state is env; sign out does nothing", async () => {
    const store = createMemoryStore(saved({ ...tokens(NOW), login: LOGIN }));
    const requestDeviceCode = vi.fn();
    const { auth } = make({ envToken: "ghp_from-env", store, oauth: fakeOAuth({ requestDeviceCode }) });

    expect(await auth.status()).toEqual({ state: "env" });
    expect(await auth.token()).toEqual({ token: "ghp_from-env" });
    expect(await auth.signOut()).toEqual({ state: "env" });
    expect(await auth.startDeviceFlow()).toEqual({ state: "env" });
    expect(await auth.status()).toEqual({ state: "env" });
    expect(requestDeviceCode).not.toHaveBeenCalled();
    expect(await stored(store)).toEqual({ ...tokens(NOW), login: LOGIN });
  });

  it("device flow: pending with code and URL, then signed in with the login", async () => {
    const store = createMemoryStore();
    const { sleep, waits, step } = steppedSleep();
    const pollOnce = vi.fn(
      polls({ kind: "pending" }, { kind: "slow_down", interval: 10 }, { kind: "token", tokens: tokens(NOW) }),
    );
    const { auth } = make({ store, sleep, oauth: fakeOAuth({ pollOnce }) });

    const started = await auth.startDeviceFlow();
    expect(started).toEqual(pending);
    expect(GitHubAuthStatus.parse(started)).toEqual(started);
    await step();
    await step();
    expect(await auth.status()).toEqual(pending);
    await step();

    const signedIn = { state: "signed_in", login: LOGIN, saved: true };
    await vi.waitFor(async () => expect(await auth.status()).toEqual(signedIn));
    expect(waits).toEqual([5000, 5000, 10000]);
    expect(pollOnce.mock.calls).toEqual([[DEVICE_CODE], [DEVICE_CODE], [DEVICE_CODE]]);
    expect(await stored(store)).toEqual({ ...tokens(NOW), login: LOGIN });
    expect(await auth.token()).toEqual({ token: "ghu_access-1", expiresIn: 8 * 3600 });
  });

  it.each([
    ["denied", { kind: "denied" }],
    ["expired", { kind: "expired" }],
  ] as const)("a %s attempt ends signed out with its error, and a new attempt clears it", async (error, result) => {
    const { auth } = make({ oauth: fakeOAuth({ pollOnce: polls(result) }) });

    await auth.startDeviceFlow();

    await vi.waitFor(async () => expect(await auth.status()).toEqual({ state: "signed_out", error }));
    expect(await auth.startDeviceFlow()).toEqual(pending);
  });

  it("network blips and GitHub outages while polling are retried", async () => {
    const pollOnce = vi.fn(
      polls(
        { kind: "failed", code: "network_error" },
        { kind: "failed", code: "http_502" },
        { kind: "token", tokens: tokens(NOW) },
      ),
    );
    const { auth, warnings } = make({ oauth: fakeOAuth({ pollOnce }) });

    await auth.startDeviceFlow();

    await vi.waitFor(async () => expect((await auth.status()).state).toBe("signed_in"));
    expect(pollOnce).toHaveBeenCalledTimes(3);
    expect(warnings.map((warning) => warning.details)).toEqual([{ code: "network_error" }, { code: "http_502" }]);
  });

  it("a network failure that outlasts the code ends the attempt as expired", async () => {
    const pollOnce = vi.fn(() => {
      clock += 5 * MINUTE;
      return Promise.resolve<PollResult>({ kind: "failed", code: "network_error" });
    });
    const { auth } = make({ oauth: fakeOAuth({ pollOnce }) });

    await auth.startDeviceFlow();

    await vi.waitFor(async () => expect(await auth.status()).toEqual({ state: "signed_out", error: "expired" }));
    expect(pollOnce).toHaveBeenCalledTimes(3);
  });

  it("any other polling failure ends the attempt as failed", async () => {
    const { auth, warnings } = make({
      oauth: fakeOAuth({ pollOnce: polls({ kind: "failed", code: "incorrect_client_credentials" }) }),
    });

    await auth.startDeviceFlow();

    await vi.waitFor(async () => expect(await auth.status()).toEqual({ state: "signed_out", error: "failed" }));
    expect(warnings.map((warning) => warning.details)).toEqual([{ code: "incorrect_client_credentials" }]);
  });

  it("a device code GitHub won't give ends signed out with failed", async () => {
    const refused = new GitHubOAuthError("GitHub's device code request", "http_404");
    const requestDeviceCode = vi.fn(() => Promise.reject(refused));
    const { auth, warnings } = make({ oauth: fakeOAuth({ requestDeviceCode }) });

    expect(await auth.startDeviceFlow()).toEqual({ state: "signed_out", error: "failed" });
    expect(warnings.map((warning) => warning.details)).toEqual([{ code: "http_404" }]);
  });

  it("a failed account lookup still signs in, without a login", async () => {
    const store = createMemoryStore();
    const login = vi.fn(() => Promise.reject(new GitHubOAuthError("GitHub's user lookup", "http_403")));
    const { auth, warnings } = make({
      store,
      oauth: fakeOAuth({ pollOnce: polls({ kind: "token", tokens: tokens(NOW) }), login }),
    });

    await auth.startDeviceFlow();

    await vi.waitFor(async () => expect(await auth.status()).toEqual({ state: "signed_in", saved: true }));
    expect(login).toHaveBeenCalledWith("ghu_access-1");
    expect(await stored(store)).toEqual(tokens(NOW));
    expect(warnings.map((warning) => warning.details)).toEqual([{ code: "http_403" }]);
  });

  it("cancelling stops polling, and a code approved meanwhile isn't used", async () => {
    let answer: ((result: PollResult) => void) | undefined;
    const pollOnce = vi.fn(() => new Promise<PollResult>((resolve) => (answer = resolve)));
    const login = vi.fn(() => Promise.resolve(LOGIN));
    const store = createMemoryStore();
    const { auth } = make({ store, oauth: fakeOAuth({ pollOnce, login }) });

    await auth.startDeviceFlow();
    await vi.waitFor(() => expect(pollOnce).toHaveBeenCalledTimes(1));
    expect(await auth.cancelDeviceFlow()).toEqual({ state: "signed_out" });
    answer?.({ kind: "token", tokens: tokens(NOW) });
    await settle();

    expect(pollOnce).toHaveBeenCalledTimes(1);
    expect(login).not.toHaveBeenCalled();
    expect(await auth.status()).toEqual({ state: "signed_out" });
    expect(await store.get()).toBeUndefined();
  });

  it("cancelling while the device code is being requested leaves no attempt to poll", async () => {
    let give: ((code: DeviceCode) => void) | undefined;
    const requestDeviceCode = vi.fn(() => new Promise<DeviceCode>((resolve) => (give = resolve)));
    const pollOnce = vi.fn(polls());
    const { auth } = make({ oauth: fakeOAuth({ requestDeviceCode, pollOnce }) });

    const starting = auth.startDeviceFlow();
    await vi.waitFor(() => expect(requestDeviceCode).toHaveBeenCalled());
    expect(await auth.cancelDeviceFlow()).toEqual({ state: "signed_out" });
    give?.(DEVICE);

    expect(await starting).toEqual({ state: "signed_out" });
    await settle();
    expect(await auth.status()).toEqual({ state: "signed_out" });
    expect(pollOnce).not.toHaveBeenCalled();
  });

  it("two sign-ins started together share one device code", async () => {
    let give: (code: DeviceCode) => void = () => undefined;
    const code = new Promise<DeviceCode>((resolve) => (give = resolve));
    const requestDeviceCode = vi.fn(() => code);
    const { auth } = make({ oauth: fakeOAuth({ requestDeviceCode }), sleep: steppedSleep().sleep });

    const both = Promise.all([auth.startDeviceFlow(), auth.startDeviceFlow()]);
    await vi.waitFor(() => expect(requestDeviceCode).toHaveBeenCalled());
    give(DEVICE);

    expect(await both).toEqual([pending, pending]);
    expect(requestDeviceCode).toHaveBeenCalledTimes(1);
  });

  it("cancelling while the sign-in is being saved removes it again", async () => {
    const { store, ops, saving, release } = gatedStore();
    const { auth } = make({ store, oauth: fakeOAuth({ pollOnce: polls({ kind: "token", tokens: tokens(NOW) }) }) });

    await auth.startDeviceFlow();
    await saving();
    expect(await auth.cancelDeviceFlow()).toEqual({ state: "signed_out" });
    release();

    await vi.waitFor(() => expect(ops).toEqual(["set", "delete"]));
    expect(await store.get()).toBeUndefined();
    expect(await auth.status()).toEqual({ state: "signed_out" });
  });

  it("closing while the sign-in is being saved keeps it for the next start", async () => {
    const { store, ops, saving, release } = gatedStore();
    const { auth } = make({ store, oauth: fakeOAuth({ pollOnce: polls({ kind: "token", tokens: tokens(NOW) }) }) });

    await auth.startDeviceFlow();
    await saving();
    void auth.close();
    release();
    await vi.waitFor(() => expect(ops).toEqual(["set"]));
    await settle();

    expect(ops).toEqual(["set"]);
    expect(await make({ store }).auth.status()).toEqual({ state: "signed_in", login: LOGIN, saved: true });
  });

  it("close stops polling", async () => {
    const pollOnce = vi.fn(polls());
    const { auth } = make({ oauth: fakeOAuth({ pollOnce }) });

    await auth.startDeviceFlow();
    await vi.waitFor(() => expect(pollOnce).toHaveBeenCalled());
    await auth.close();
    const polled = pollOnce.mock.calls.length;
    await new Promise((resolve) => setTimeout(resolve, 20));

    expect(pollOnce).toHaveBeenCalledTimes(polled);
    expect(await auth.status()).toEqual({ state: "signed_out" });
  });

  it("signing out forgets the saved sign-in", async () => {
    const store = createMemoryStore(saved({ ...tokens(NOW), login: LOGIN }));
    const { auth } = make({ store });

    expect(await auth.status()).toEqual({ state: "signed_in", login: LOGIN, saved: true });
    expect(await auth.signOut()).toEqual({ state: "signed_out" });
    expect(await store.get()).toBeUndefined();
    expect(await auth.token()).toBeUndefined();
  });

  it.each([
    ["no refresh token", { accessToken: "ghu_access-1", expiresAt: NOW - 1, login: LOGIN }],
    ["an expired refresh token", { ...tokens(NOW - 9 * HOUR), refreshExpiresAt: NOW - 1 }],
  ])("an expired sign-in with %s is dropped: signed out, and the store emptied", async (_name, saving) => {
    const store = createMemoryStore(saved(saving));
    const { auth } = make({ store });

    expect(await auth.status()).toEqual({ state: "signed_out" });
    expect(await store.get()).toBeUndefined();
  });

  it("an unreadable saved sign-in counts as signed out and is deleted", async () => {
    const store = createMemoryStore('{"accessToken":');
    const { auth, warnings } = make({ store });

    expect(await auth.status()).toEqual({ state: "signed_out" });
    expect(await store.get()).toBeUndefined();
    expect(warnings).toHaveLength(1);
  });

  it("two concurrent token() calls refresh once and save before returning", async () => {
    const inner = createMemoryStore(saved({ ...tokens(NOW - 7 * HOUR), login: LOGIN }));
    const order: string[] = [];
    const store: SecretStore = {
      ...inner,
      async set(value) {
        await new Promise((resolve) => setTimeout(resolve, 5));
        await inner.set(value);
        order.push("saved");
      },
    };
    const refresh = vi.fn(() => Promise.resolve(tokens(NOW, 2)));
    const { auth } = make({ store, oauth: fakeOAuth({ refresh }) });
    const returned = (result: unknown) => {
      order.push("returned");
      return result;
    };

    const [first, second] = await Promise.all([auth.token().then(returned), auth.token().then(returned)]);

    expect(refresh.mock.calls).toEqual([["ghr_refresh-1"]]);
    expect(first).toEqual({ token: "ghu_access-2", expiresIn: 8 * 3600 });
    expect(second).toEqual(first);
    expect(order).toEqual(["saved", "returned", "returned"]);
    expect(await stored(inner)).toEqual({ ...tokens(NOW, 2), login: LOGIN });
    expect(await auth.token()).toEqual(first);
    expect(refresh).toHaveBeenCalledTimes(1);
  });

  it("signing out while refreshed tokens are being saved ends signed out, with no token", async () => {
    const { store, saving, release } = gatedStore(saved({ ...tokens(NOW - 7 * HOUR), login: LOGIN }));
    const refresh = vi.fn(() => Promise.resolve(tokens(NOW, 2)));
    const { auth } = make({ store, oauth: fakeOAuth({ refresh }) });

    const token = auth.token();
    await saving();
    const signingOut = auth.signOut();
    await vi.waitFor(async () => expect(await auth.status()).toEqual({ state: "signed_out" }));
    release();

    expect(await signingOut).toEqual({ state: "signed_out" });
    expect(await token).toBeUndefined();
    expect(await store.get()).toBeUndefined();
    expect(await auth.status()).toEqual({ state: "signed_out" });
  });

  it.each([
    ["GitHub refuses the refresh token", NOW + HOUR, 1],
    ["the refresh token has expired", NOW - 1, 0],
  ])("a dead refresh token signs out: %s", async (_name, refreshExpiresAt, refreshes) => {
    const store = createMemoryStore(saved({ ...tokens(NOW - 7 * HOUR), refreshExpiresAt }));
    const refresh = vi.fn(() => Promise.reject(new GitHubOAuthError("GitHub's token refresh", "bad_refresh_token")));
    const { auth } = make({ store, oauth: fakeOAuth({ refresh }) });

    expect(await auth.token()).toBeUndefined();
    expect(await auth.status()).toEqual({ state: "signed_out" });
    expect(await store.get()).toBeUndefined();
    expect(refresh).toHaveBeenCalledTimes(refreshes);
  });

  it("a refresh that fails for another reason keeps the sign-in, using the token until it expires", async () => {
    const store = createMemoryStore(saved(tokens(NOW - 7 * HOUR)));
    const refresh = vi.fn(() => Promise.reject(new GitHubOAuthError("GitHub's token refresh", "network_error")));
    const { auth, warnings } = make({ store, oauth: fakeOAuth({ refresh }) });

    expect(await auth.token()).toEqual({ token: "ghu_access-1", expiresIn: 3600 });
    clock += HOUR;
    expect(await auth.token()).toBeUndefined();

    expect(refresh).toHaveBeenCalledTimes(2);
    expect(await auth.status()).toEqual({ state: "signed_in", saved: true });
    expect(await stored(store)).toEqual(tokens(NOW - 7 * HOUR));
    expect(warnings.map((warning) => warning.details)).toEqual([{ code: "network_error" }, { code: "network_error" }]);
  });

  it("an unusable keychain keeps the sign-in in memory with saved: false", async () => {
    const unavailable = () => Promise.reject(new SecretStoreUnavailable());
    const keychain: SecretStore = { kind: "keychain", get: unavailable, set: unavailable, delete: unavailable };
    const { auth, warnings } = make({
      store: keychain,
      oauth: fakeOAuth({ pollOnce: polls({ kind: "token", tokens: tokens(NOW) }) }),
    });

    expect(await auth.status()).toEqual({ state: "signed_out" });
    await auth.startDeviceFlow();

    const signedIn = { state: "signed_in", login: LOGIN, saved: false };
    await vi.waitFor(async () => expect(await auth.status()).toEqual(signedIn));
    expect(await auth.token()).toEqual({ token: "ghu_access-1", expiresIn: 8 * 3600 });
    expect(warnings.map((warning) => warning.details)).toEqual([{ store: "keychain" }, { store: "keychain" }]);
    expect(await auth.signOut()).toEqual({ state: "signed_out" });
  });

  it("closing waits for a save under way, but no more than two seconds", async () => {
    const { store, ops, saving, release } = gatedStore();
    const { auth } = make({ store, oauth: fakeOAuth({ pollOnce: polls({ kind: "token", tokens: tokens(NOW) }) }) });
    await auth.startDeviceFlow();
    await saving();

    let closed = false;
    const closing = auth.close().then(() => (closed = true));
    await settle();
    expect(closed).toBe(false);
    release();
    await closing;
    expect(ops).toEqual(["set"]);

    const stuck = gatedStore(saved(tokens(NOW - 7 * HOUR)));
    const refresh = vi.fn(() => Promise.resolve(tokens(NOW, 2)));
    const second = make({ store: stuck.store, oauth: fakeOAuth({ refresh }) }).auth;
    void second.token();
    await stuck.saving();
    vi.useFakeTimers({ toFake: ["setTimeout", "clearTimeout"] });
    try {
      let given = false;
      const giving = second.close().then(() => (given = true));
      await vi.advanceTimersByTimeAsync(1_999);
      expect(given).toBe(false);
      await vi.advanceTimersByTimeAsync(1);
      await giving;
      expect(stuck.ops).toEqual([]);
    } finally {
      vi.useRealTimers();
      stuck.release();
    }
  });
});

describe("a token Copilot rejects", () => {
  const badRefresh = () => Promise.reject(new GitHubOAuthError("GitHub's token refresh", "bad_refresh_token"));

  it.each([
    ["GitHub refuses the refresh token", "bad_refresh_token"],
    ["GitHub refuses the refresh for another reason", "unauthorized_client"],
  ])("is renewed once; when %s, the sign-in is dropped", async (_name, code) => {
    const store = createMemoryStore(saved({ ...tokens(NOW), login: LOGIN }));
    const refresh = vi.fn(() => Promise.reject(new GitHubOAuthError("GitHub's token refresh", code)));
    const { auth } = make({ store, oauth: fakeOAuth({ refresh }) });

    expect(await auth.rejected("ghu_access-1")).toBe("signed_out");
    expect(refresh.mock.calls).toEqual([["ghr_refresh-1"]]);
    expect(await auth.status()).toEqual({ state: "signed_out" });
    expect(await auth.token()).toBeUndefined();
    expect(await store.get()).toBeUndefined();
  });

  it("is renewed, keeping the sign-in; the renewed token rejected in turn drops it", async () => {
    const store = createMemoryStore(saved({ ...tokens(NOW), login: LOGIN }));
    const refresh = vi.fn(() => Promise.resolve(tokens(NOW, 2)));
    const { auth } = make({ store, oauth: fakeOAuth({ refresh }) });

    expect(await auth.rejected("ghu_access-1")).toBe("renewed");
    expect(await auth.status()).toEqual({ state: "signed_in", login: LOGIN, saved: true });
    expect(await auth.token()).toEqual({ token: "ghu_access-2", expiresIn: 8 * 3600 });
    expect(await stored(store)).toEqual({ ...tokens(NOW, 2), login: LOGIN });
    // A run that started on the old token learns nothing new: the sign-in has moved on.
    expect(await auth.rejected("ghu_access-1")).toBe("renewed");
    expect(refresh).toHaveBeenCalledTimes(1);

    expect(await auth.rejected("ghu_access-2")).toBe("signed_out");
    expect(refresh).toHaveBeenCalledTimes(1);
    expect(await auth.status()).toEqual({ state: "signed_out" });
    expect(await store.get()).toBeUndefined();
  });

  it("rejected by several sessions at once, is renewed once, joining a refresh already under way", async () => {
    const store = createMemoryStore(saved(tokens(NOW - 7 * HOUR)));
    let answer: (tokens: GitHubTokens) => void = () => undefined;
    const refresh = vi.fn(() => new Promise<GitHubTokens>((resolve) => (answer = resolve)));
    const { auth } = make({ store, oauth: fakeOAuth({ refresh }) });

    const token = auth.token();
    await vi.waitFor(() => expect(refresh).toHaveBeenCalled());
    const rejections = Promise.all([auth.rejected("ghu_access-1"), auth.rejected("ghu_access-1")]);
    answer(tokens(NOW, 2));

    expect(await rejections).toEqual(["renewed", "renewed"]);
    expect(await token).toEqual({ token: "ghu_access-2", expiresIn: 8 * 3600 });
    expect(refresh).toHaveBeenCalledTimes(1);
    // Issued after the rejection, so its own rejection drops the sign-in.
    expect(await auth.rejected("ghu_access-2")).toBe("signed_out");
    expect(await auth.status()).toEqual({ state: "signed_out" });
  });

  it("is kept with the sign-in when GitHub can't be reached to renew it, and renewed at the next rejection", async () => {
    const store = createMemoryStore(saved(tokens(NOW)));
    const refresh = vi
      .fn<() => Promise<GitHubTokens>>()
      .mockRejectedValueOnce(new GitHubOAuthError("GitHub's token refresh", "network_error"))
      .mockResolvedValueOnce(tokens(NOW, 2));
    const { auth } = make({ store, oauth: fakeOAuth({ refresh }) });

    expect(await auth.rejected("ghu_access-1")).toBe("unreachable");
    expect(await auth.status()).toEqual({ state: "signed_in", saved: true });
    expect(await auth.token()).toEqual({ token: "ghu_access-1", expiresIn: 8 * 3600 });

    expect(await auth.rejected("ghu_access-1")).toBe("renewed");
    expect(await auth.token()).toEqual({ token: "ghu_access-2", expiresIn: 8 * 3600 });
  });

  it("drops a sign-in that can't be renewed", async () => {
    const store = createMemoryStore(saved({ accessToken: "ghu_access-1", login: LOGIN }));
    const refresh = vi.fn(badRefresh);
    const { auth } = make({ store, oauth: fakeOAuth({ refresh }) });

    expect(await auth.rejected("ghu_access-1")).toBe("signed_out");
    expect(refresh).not.toHaveBeenCalled();
    expect(await auth.status()).toEqual({ state: "signed_out" });
  });

  it("signed out, says so", async () => {
    const { auth } = make();
    expect(await auth.rejected("ghu_access-1")).toBe("signed_out");
  });

  it("from GITHUB_TOKEN, marks the env sign-in rejected until the service restarts", async () => {
    const { auth } = make({ envToken: "ghp_from-env" });

    expect(await auth.rejected("ghp_from-env")).toBe("env");
    const rejected = { state: "env", rejected: true };
    expect(GitHubAuthStatus.parse(rejected)).toEqual(rejected);
    expect(await auth.status()).toEqual(rejected);
    expect(await auth.signOut()).toEqual(rejected);
    expect(await auth.token()).toEqual({ token: "ghp_from-env" });
    expect(await make({ envToken: "ghp_from-env" }).auth.status()).toEqual({ state: "env" });
  });
});
