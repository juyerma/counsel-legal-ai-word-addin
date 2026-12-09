import path from "node:path";
import { fileURLToPath } from "node:url";
import { defineConfig, devices } from "@playwright/test";
import { E2E_THREADS_DIR } from "./globalSetup";
import { STUB_GITHUB_URL } from "./stubGitHub";

const repoRoot = path.resolve(path.dirname(fileURLToPath(import.meta.url)), "../..");
const paneUrl = "https://localhost:3000";

export default defineConfig({
  testDir: "tests",
  globalSetup: "./globalSetup.ts",
  forbidOnly: !!process.env.CI,
  // On CI, also an HTML report (with the traces of failed tests) for the workflow to upload.
  reporter: process.env.CI ? [["list"], ["html", { open: "never" }]] : "list",
  use: {
    baseURL: paneUrl,
    // `dev:fake` serves the pane with a throwaway self-signed certificate.
    ignoreHTTPSErrors: true,
    trace: "retain-on-failure",
  },
  projects: [{ name: "chromium", use: { ...devices["Desktop Chrome"] } }],
  webServer: {
    command: "npm run dev:fake",
    cwd: repoRoot,
    // Playwright adds these to `process.env`, where they win over `packages/agent/.env`. The tests' threads are kept
    // apart from the developer's, and start empty each run (see globalSetup.ts). Runs that name no runner get the mock.
    // The agent signs in to the stub GitHub (see stubGitHub.ts), never with a GITHUB_TOKEN, and keeps the sign-in in
    // memory, never in the keychain. The stub is also its proxy, which forwards nothing: what the agent starts once
    // signed in (the Copilot runtime that lists the models) can't reach GitHub or Copilot either.
    env: {
      COUNSEL_THREADS_DIR: E2E_THREADS_DIR,
      COUNSEL_PROVIDER: "mock",
      COUNSEL_SECRET_STORE: "memory",
      COUNSEL_GITHUB_URL: STUB_GITHUB_URL,
      COUNSEL_GITHUB_API_URL: STUB_GITHUB_URL,
      GITHUB_TOKEN: "",
      HTTPS_PROXY: STUB_GITHUB_URL,
      https_proxy: STUB_GITHUB_URL,
      HTTP_PROXY: STUB_GITHUB_URL,
      http_proxy: STUB_GITHUB_URL,
      NO_PROXY: "localhost,127.0.0.1",
      no_proxy: "localhost,127.0.0.1",
    },
    // 404 until the agent has written its dev token and accepts it on /v1/health (a stale token left by a killed
    // agent stays 404), then 200: exactly when the pane can boot.
    url: `${paneUrl}/config.json`,
    ignoreHTTPSErrors: true,
    // Never a running dev server: it has neither the settings above nor the stub GitHub, and keeps its sign-in in the
    // keychain, which the sign-in test would sign out of.
    reuseExistingServer: false,
    timeout: 60_000,
    // SIGTERM rather than the default SIGKILL, so the agent can usually delete its token file on the way out.
    gracefulShutdown: { signal: "SIGTERM", timeout: 10_000 },
  },
});
