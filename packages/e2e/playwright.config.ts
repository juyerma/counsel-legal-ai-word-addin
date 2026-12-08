import path from "node:path";
import { fileURLToPath } from "node:url";
import { defineConfig, devices } from "@playwright/test";
import { E2E_THREADS_DIR } from "./globalSetup";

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
    // Playwright adds these to `process.env`. The tests' threads are kept apart from the developer's, and start empty
    // each run (see globalSetup.ts).
    env: { COUNSEL_THREADS_DIR: E2E_THREADS_DIR },
    // 404 until the agent has written its dev token and accepts it on /v1/health (a stale token left by a killed
    // agent stays 404), then 200: exactly when the pane can boot.
    url: `${paneUrl}/config.json`,
    ignoreHTTPSErrors: true,
    reuseExistingServer: !process.env.CI,
    timeout: 60_000,
    // SIGTERM rather than the default SIGKILL, so the agent can usually delete its token file on the way out.
    gracefulShutdown: { signal: "SIGTERM", timeout: 10_000 },
  },
});
