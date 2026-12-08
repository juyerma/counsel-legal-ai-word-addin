import type { createGitHubOAuth, DeviceCode, GitHubTokens } from "../../src/auth/deviceFlow";
import { createGitHubAuth, type GitHubAuth } from "../../src/auth/githubAuth";
import { createMemoryStore } from "../../src/auth/secretStore";

type GitHubOAuth = ReturnType<typeof createGitHubOAuth>;

export const DEVICE_CODE = "device-3584d83530557fdd1f46af8289938c8ef79f9dc5";
export const USER_CODE = "WDJB-MJHT";
export const LOGIN = "octo-lawyer";
export const VERIFICATION_URI = "https://github.com/login/device";
/** A fifteen-minute code, polled every five seconds. */
export const DEVICE: DeviceCode = {
  deviceCode: DEVICE_CODE,
  userCode: USER_CODE,
  verificationUri: VERIFICATION_URI,
  expiresIn: 900,
  interval: 5,
};

/** A user token as GitHub issues it at `issuedAt`: eight hours, with a six-month refresh token. */
export function tokens(issuedAt: number, n = 1): GitHubTokens {
  return {
    accessToken: `ghu_access-${n}`,
    expiresAt: issuedAt + 8 * 3_600_000,
    refreshToken: `ghr_refresh-${n}`,
    refreshExpiresAt: issuedAt + 180 * 86_400_000,
  };
}

/** A GitHub OAuth client that never touches the network; polls stay pending unless a test scripts them. */
export function fakeOAuth(overrides: Partial<GitHubOAuth> = {}): GitHubOAuth {
  return {
    requestDeviceCode: () => Promise.resolve(DEVICE),
    pollOnce: () => Promise.resolve({ kind: "pending" }),
    refresh: () => Promise.reject(new Error("no refresh scripted")),
    login: () => Promise.resolve(LOGIN),
    ...overrides,
  };
}

/** A sign-in over a fake OAuth client and a memory store, polling every millisecond. */
export function testAuth(deps: Partial<Parameters<typeof createGitHubAuth>[0]> = {}): GitHubAuth {
  return createGitHubAuth({
    oauth: fakeOAuth(),
    store: createMemoryStore(),
    sleep: () => new Promise((resolve) => setTimeout(resolve, 1)),
    log: { warn: () => undefined },
    ...deps,
  });
}
