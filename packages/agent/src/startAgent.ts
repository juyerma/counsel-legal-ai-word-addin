import type { FastifyInstance } from "fastify";
import { buildApp, type AppDeps } from "./app";
import { generateDevToken, removeDevToken, writeDevToken } from "./auth/devToken";
import { createThreadStore } from "./threads/threadStore";

export interface RunningAgent {
  app: FastifyInstance;
  /**
   * Ends any GitHub sign-in in progress and closes the app, then removes the token file if it still holds this
   * instance's token.
   */
  stop(): Promise<void>;
}

/** Saves threads under `config.threadsDir`. The agent owns `auth` from here on and closes it when it stops. */
export async function startAgent(deps: Omit<AppDeps, "token" | "threads">): Promise<RunningAgent> {
  const { config, auth } = deps;
  const token = generateDevToken();
  // The store logs through the app's logger, which exists only once the app is built.
  const threads = createThreadStore({
    dir: config.threadsDir,
    log: { warn: (details, message) => app.log.warn(details, message) },
  });
  const app = buildApp({ ...deps, token, threads });

  // The token file is written only once listening succeeds, so an instance that can't bind (e.g. a second
  // `npm run dev`) never overwrites or deletes the running instance's token.
  try {
    await app.listen({ host: config.host, port: config.port });
    await writeDevToken(config.devTokenFile, token);
  } catch (error) {
    app.log.error({ errCode: (error as NodeJS.ErrnoException).code }, "startup failed");
    auth.close();
    await app.close();
    throw error;
  }
  app.log.info(`token written to ${config.devTokenFile}`);

  let stopped = false;
  return {
    app,
    async stop() {
      if (stopped) return;
      stopped = true;
      auth.close();
      try {
        await app.close();
      } finally {
        await removeDevToken(config.devTokenFile, token);
      }
    },
  };
}
