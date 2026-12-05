import path from "node:path";
import { config as loadDotenv } from "dotenv";
import { loadConfig, packageDir } from "./config";
import { createMockRunner } from "./runner/mock/mockRunner";
import { createRunnerRegistry } from "./runner/registry";
import { handleShutdownSignals } from "./shutdown";
import { startAgent } from "./startAgent";

loadDotenv({ path: path.join(packageDir, ".env"), quiet: true });

const config = loadConfig(process.env);
const runners = createRunnerRegistry({ mock: createMockRunner() });
// startAgent has already logged the failure's code and closed the app.
const agent = await startAgent({ config, runners, logger: true }).catch(() => process.exit(1));

handleShutdownSignals(process, agent);
