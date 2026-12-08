/**
 * Throwaway spike: signs in to GitHub with the device flow for Counsel's GitHub App, then reruns the Copilot SDK
 * lockdown spike with the resulting user token, to show Copilot accepts it.
 *
 *   npm run spike:github -w @counsel/agent
 *
 * The token lives only in this process and the child spike's environment. Nothing is written to disk, and only
 * the token's prefix is printed.
 */
import { spawn } from "node:child_process";
import { setTimeout as sleep } from "node:timers/promises";
import { DEFAULT_GITHUB_CLIENT_ID } from "../src/auth/githubApp";

const GITHUB = "https://github.com";
const clientId = process.env.COUNSEL_GITHUB_CLIENT_ID?.trim() || DEFAULT_GITHUB_CLIENT_ID;

type DeviceCodeResponse = {
  device_code: string;
  user_code: string;
  verification_uri: string;
  expires_in: number;
  interval: number;
};
type TokenResponse = {
  access_token?: string;
  expires_in?: number;
  refresh_token?: string;
  refresh_token_expires_in?: number;
  error?: string;
};

async function post<T>(path: string, params: Record<string, string>): Promise<T> {
  const response = await fetch(`${GITHUB}${path}`, {
    method: "POST",
    headers: { Accept: "application/json", "Content-Type": "application/x-www-form-urlencoded" },
    body: new URLSearchParams(params),
  });
  if (!response.ok) throw new Error(`GitHub answered ${response.status} for ${path}`);
  return (await response.json()) as T;
}

async function signIn(): Promise<TokenResponse & { access_token: string }> {
  const code = await post<DeviceCodeResponse>("/login/device/code", { client_id: clientId });
  console.log(`\nOpen ${code.verification_uri} and enter the code: ${code.user_code}\n`);
  let interval = code.interval;
  const deadline = Date.now() + code.expires_in * 1000;
  while (Date.now() < deadline) {
    await sleep(interval * 1000);
    const token = await post<TokenResponse>("/login/oauth/access_token", {
      client_id: clientId,
      device_code: code.device_code,
      grant_type: "urn:ietf:params:oauth:grant-type:device_code",
    });
    if (token.access_token) return { ...token, access_token: token.access_token };
    if (token.error === "authorization_pending") continue;
    if (token.error === "slow_down") {
      interval += 5;
      continue;
    }
    throw new Error(`Sign-in ended: ${token.error ?? "no token"}`);
  }
  throw new Error("Sign-in ended: the code expired");
}

const token = await signIn();
console.log(
  `Signed in. Token type ${token.access_token.slice(0, 4)}…; expires: ${token.expires_in === undefined ? "no" : `${token.expires_in} s`}; refresh token: ${token.refresh_token === undefined ? "no" : "yes"}.\n`,
);

const child = spawn("npm", ["run", "spike:sdk", "--", "--provider", "copilot"], {
  cwd: new URL("..", import.meta.url),
  env: { ...process.env, GITHUB_TOKEN: token.access_token },
  stdio: "inherit",
});
child.on("exit", (status) => process.exit(status ?? 1));
