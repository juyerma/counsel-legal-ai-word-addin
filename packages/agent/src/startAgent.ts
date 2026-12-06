import type { FastifyInstance } from "fastify";
import { buildApp, type AppDeps } from "./app";
import { generateDevToken, removeDevToken, writeDevToken } from "./auth/devToken";

export interface RunningAgent {
  app: FastifyInstance;
  /** Closes the app, then removes the token file if it still holds this instance's token. */
  stop(): Promise<void>;
}

export async function startAgent(deps: Omit<AppDeps, "token">): Promise<RunningAgent> {
  const { config } = deps;
  const token = generateDevToken();
  const app = buildApp({ ...deps, token });

  // The token file is written only once listening succeeds, so an instance that can't bind (e.g. a second
  // `npm run dev`) never overwrites or deletes the running instance's token.
  try {
    await app.listen({ host: config.host, port: config.port });
    await writeDevToken(config.devTokenFile, token);
  } catch (error) {
    app.log.error({ errCode: (error as NodeJS.ErrnoException).code }, "startup failed");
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
      try {
        await app.close();
      } finally {
        await removeDevToken(config.devTokenFile, token);
      }
    },
  };
}
