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
    // Through the pane's proxy: 502 until the agent listens, then the agent's 401 (no token), which Playwright counts
    // as ready. The agent writes its dev token right after it starts listening. Not /config.json: that is 200 as soon
    // as a token file exists, and a killed agent can leave a stale one behind.
    url: `${paneUrl}/api/v1/health`,
    ignoreHTTPSErrors: true,
    reuseExistingServer: !process.env.CI,
    timeout: 60_000,
    // SIGTERM rather than the default SIGKILL, so the agent can usually delete its token file on the way out.
    gracefulShutdown: { signal: "SIGTERM", timeout: 10_000 },
  },
});
