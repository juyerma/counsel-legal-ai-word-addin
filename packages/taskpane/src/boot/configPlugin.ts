import { readFile } from "node:fs/promises";
import type { IncomingMessage, ServerResponse } from "node:http";
import path from "node:path";
import { fileURLToPath } from "node:url";
import type { Plugin } from "vite";

/** The agent service, which the dev server's `/api` proxy also targets. */
export const AGENT_ORIGIN = "http://127.0.0.1:4000";

/** How long `/config.json` waits for the agent's health check. */
const HEALTH_TIMEOUT_MS = 1_000;

/** `packages/taskpane`, derived from this module's location rather than the working directory. */
const packageDir = path.resolve(path.dirname(fileURLToPath(import.meta.url)), "../..");
const repoRoot = path.resolve(packageDir, "../..");

/** Where the agent writes its dev token; `COUNSEL_DEV_TOKEN_FILE` overrides it, relative to the repo root. */
export function devTokenFile(env: NodeJS.ProcessEnv): string {
  const override = env.COUNSEL_DEV_TOKEN_FILE?.trim();
  return override ? path.resolve(repoRoot, override) : path.join(repoRoot, ".counsel", "dev-token");
}

async function readToken(file: string): Promise<string | undefined> {
  try {
    const token = (await readFile(file, "utf8")).trim();
    return token === "" ? undefined : token;
  } catch {
    return undefined;
  }
}

/** Whether the agent at `agentOrigin` is up and accepts `token`: a stale token or a dead agent are both a no. */
async function agentAccepts(agentOrigin: string, token: string, timeoutMs: number): Promise<boolean> {
  try {
    const res = await fetch(`${agentOrigin}/v1/health`, {
      headers: { authorization: `Bearer ${token}` },
      signal: AbortSignal.timeout(timeoutMs),
    });
    await res.body?.cancel();
    return res.status === 200;
  } catch {
    return false;
  }
}

function send(res: ServerResponse, status: number, body: unknown): void {
  res.statusCode = status;
  res.setHeader("content-type", "application/json");
  res.setHeader("cache-control", "no-store");
  res.end(JSON.stringify(body));
}

export type ConfigMiddlewareOptions = {
  /** Default `AGENT_ORIGIN`. */
  agentOrigin?: string;
  /** Default 1 s. */
  timeoutMs?: number;
};

/**
 * Serves `GET /config.json` as `{ apiBase, devToken }`. The token file is read on every request, because the agent
 * writes a new token at every boot, and the token is served only once the agent's health check accepts it: a
 * missing file (agent not running), a stale one (the agent restarted, or was killed before it could delete it) or
 * an agent that doesn't answer all get 404. Never logs the token.
 */
export function configMiddleware(
  tokenFile: string,
  { agentOrigin = AGENT_ORIGIN, timeoutMs = HEALTH_TIMEOUT_MS }: ConfigMiddlewareOptions = {},
): (req: IncomingMessage, res: ServerResponse, next: () => void) => void {
  return (req, res, next) => {
    const pathname = (req.url ?? "").split("?")[0];
    if (pathname !== "/config.json" || (req.method !== "GET" && req.method !== "HEAD")) {
      next();
      return;
    }
    void (async () => {
      const devToken = await readToken(tokenFile);
      if (devToken !== undefined && (await agentAccepts(agentOrigin, devToken, timeoutMs))) {
        send(res, 200, { apiBase: "/api/v1", devToken });
      } else {
        send(res, 404, { error: "Counsel service isn't running" });
      }
    })();
  };
}

export function configPlugin(tokenFile: string = devTokenFile(process.env)): Plugin {
  return {
    name: "counsel-config",
    configureServer(server) {
      server.middlewares.use(configMiddleware(tokenFile));
    },
  };
}
