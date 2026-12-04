import path from "node:path";
import { config as loadDotenv } from "dotenv";
import { loadConfig, packageDir } from "./config";
import { createMockRunner } from "./runner/mock/mockRunner";
import { createRunnerRegistry } from "./runner/registry";
import { startAgent } from "./startAgent";

loadDotenv({ path: path.join(packageDir, ".env"), quiet: true });

const config = loadConfig(process.env);
const runners = createRunnerRegistry({ mock: createMockRunner() });
// startAgent has already logged the failure's code and closed the app.
const agent = await startAgent({ config, runners, logger: true }).catch(() => process.exit(1));

let stopping = false;
async function shutdown(signal: NodeJS.Signals): Promise<void> {
  if (stopping) return;
  stopping = true;
  agent.app.log.info({ signal }, "shutting down");
  await agent.stop();
  process.exit(0);
}

for (const signal of ["SIGINT", "SIGTERM"] as const) {
  process.once(signal, () => {
    shutdown(signal).catch((error: unknown) => {
      agent.app.log.error({ errName: error instanceof Error ? error.name : typeof error }, "shutdown failed");
      process.exit(1);
    });
  });
}
