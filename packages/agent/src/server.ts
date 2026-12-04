import fs from "node:fs/promises";
import path from "node:path";
import { config as loadDotenv } from "dotenv";
import { buildApp } from "./app";
import { createDevToken } from "./auth/devToken";
import { loadConfig, packageDir } from "./config";
import { createRunnerRegistry } from "./runner/registry";

loadDotenv({ path: path.join(packageDir, ".env"), quiet: true });

const config = loadConfig(process.env);
const token = await createDevToken(config.devTokenFile);
const app = buildApp({ config, token, runners: createRunnerRegistry({}), logger: true });
app.log.info(`token written to ${config.devTokenFile}`);

const removeToken = (): Promise<void> => fs.rm(config.devTokenFile, { force: true });

let stopping = false;
async function shutdown(signal: NodeJS.Signals): Promise<void> {
  if (stopping) return;
  stopping = true;
  app.log.info({ signal }, "shutting down");
  try {
    await app.close();
  } finally {
    await removeToken();
  }
  process.exit(0);
}

for (const signal of ["SIGINT", "SIGTERM"] as const) {
  process.once(signal, () => {
    shutdown(signal).catch((error: unknown) => {
      app.log.error({ errName: error instanceof Error ? error.name : typeof error }, "shutdown failed");
      process.exit(1);
    });
  });
}

try {
  await app.listen({ host: config.host, port: config.port });
} catch (error) {
  app.log.error({ errCode: (error as NodeJS.ErrnoException).code }, "listen failed");
  await removeToken();
  process.exit(1);
}
