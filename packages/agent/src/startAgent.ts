import type { FastifyInstance } from "fastify";
import { buildApp, type AppDeps } from "./app";
import { generateDevToken, removeDevToken, writeDevToken } from "./auth/devToken";
import { removeStaleRoots } from "./runner/copilot/lockdown";
import { createThreadStore } from "./threads/threadStore";

export interface RunningAgent {
  app: FastifyInstance;
  /**
   * Ends any GitHub sign-in in progress and closes the app, waits (briefly) for the sign-in's last save, then removes
   * the Copilot run roots left behind, and the token file if it still holds this instance's token.
   */
  stop(): Promise<void>;
}

export type StartAgentDeps = Omit<AppDeps, "token" | "threads"> & {
  /** Where Copilot runs make their roots; the roots left there are removed once listening, and again when stopping. */
  copilotTmpParent?: string;
};

/** Saves threads under `config.threadsDir`. The agent owns `auth` from here on and closes it when it stops. */
export async function startAgent(startDeps: StartAgentDeps): Promise<RunningAgent> {
  const { copilotTmpParent, ...deps } = startDeps;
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
    await Promise.all([auth.close(), app.close()]);
    throw error;
  }
  app.log.info(`token written to ${config.devTokenFile}`);

  /** Roots of runs that never got to delete theirs: the service stopped or crashed mid-run. */
  async function removeLeftRoots(): Promise<void> {
    if (copilotTmpParent === undefined) return;
    const removed = await removeStaleRoots(copilotTmpParent);
    if (removed > 0) app.log.info({ removed }, "removed Copilot run directories left behind");
  }
  // Only once listening: an instance that can't bind must not delete the running instance's roots.
  await removeLeftRoots();

  let stopped = false;
  return {
    app,
    async stop() {
      if (stopped) return;
      stopped = true;
      // The sign-in may still be saving a refreshed token, which the next start needs.
      const authClosed = auth.close();
      try {
        await app.close();
      } finally {
        await authClosed;
        await removeLeftRoots();
        await removeDevToken(config.devTokenFile, token);
      }
    },
  };
}
