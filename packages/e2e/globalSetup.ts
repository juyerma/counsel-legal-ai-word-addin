import { rm } from "node:fs/promises";
import path from "node:path";
import { fileURLToPath } from "node:url";
import { startStubGitHub } from "./stubGitHub";

/**
 * Where the agent the e2e tests start saves its threads, relative to the repo root: under the git-ignored `.counsel/`,
 * apart from the developer's own `.counsel/threads`.
 */
export const E2E_THREADS_DIR = ".counsel/e2e-threads";

const repoRoot = path.resolve(path.dirname(fileURLToPath(import.meta.url)), "../..");

/**
 * Each run starts with no saved threads: removes the ones the last run left. Once per run, never between tests; the
 * agent makes the directory again when it next saves a thread. Then starts the stub GitHub the agent signs in to, and
 * returns what stops it once the run ends.
 */
export default async function globalSetup(): Promise<() => Promise<void>> {
  await rm(path.join(repoRoot, E2E_THREADS_DIR), { recursive: true, force: true });
  return startStubGitHub();
}
