import path from "node:path";
import { config as loadDotenv } from "dotenv";
import { createGitHubOAuth } from "./auth/deviceFlow";
import { createGitHubAuth } from "./auth/githubAuth";
import { createKeychainStore, createMemoryStore } from "./auth/secretStore";
import { loadAgentCatalog } from "./catalog/agentCatalog";
import { loadConfig, packageDir } from "./config";
import { loadLibrary } from "./library/library";
import { createMockRunner } from "./runner/mock/mockRunner";
import { createRunnerRegistry } from "./runner/registry";
import { handleShutdownSignals } from "./shutdown";
import { startAgent } from "./startAgent";

loadDotenv({ path: path.join(packageDir, ".env"), quiet: true });

const config = loadConfig(process.env);
const { clientId, baseUrl, apiBaseUrl, envToken, secretStore } = config.github;
// The sign-in logs through the agent's logger, which exists once the agent has started. Nothing calls the sign-in
// before then: its routes need the dev token, which is written last.
const auth = createGitHubAuth({
  oauth: createGitHubOAuth({ clientId, baseUrl, apiBaseUrl }),
  store: secretStore === "memory" ? createMemoryStore() : createKeychainStore(),
  envToken,
  log: { warn: (details, message) => agent.app.log.warn(details, message) },
});
const runners = createRunnerRegistry({ mock: createMockRunner() });
// A malformed agent or library file throws here, naming the file, before anything listens.
const catalog = loadAgentCatalog(path.join(packageDir, "agents"));
const library = loadLibrary(path.join(packageDir, "library"));
// startAgent has already logged the failure's code and closed the app.
const agent = await startAgent({ config, runners, auth, catalog, library, logger: true }).catch(() => process.exit(1));

handleShutdownSignals(process, agent);
