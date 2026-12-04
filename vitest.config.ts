import { defineConfig } from "vitest/config";

export default defineConfig({
  test: {
    // packages/e2e holds Playwright specs; they run with `npm run e2e`, not Vitest.
    projects: ["packages/*", "!packages/e2e"],
  },
});
