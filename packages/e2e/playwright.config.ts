import path from "node:path";
import { fileURLToPath } from "node:url";
import { defineConfig, devices } from "@playwright/test";

const repoRoot = path.resolve(path.dirname(fileURLToPath(import.meta.url)), "../..");
const paneUrl = "https://localhost:3000";

export default defineConfig({
  testDir: "tests",
  forbidOnly: !!process.env.CI,
  reporter: "list",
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
