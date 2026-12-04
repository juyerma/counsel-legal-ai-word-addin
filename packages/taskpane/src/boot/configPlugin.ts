import { readFile } from "node:fs/promises";
import type { IncomingMessage, ServerResponse } from "node:http";
import path from "node:path";
import { fileURLToPath } from "node:url";
import type { Plugin } from "vite";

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

function send(res: ServerResponse, status: number, body: unknown): void {
  res.statusCode = status;
  res.setHeader("content-type", "application/json");
  res.setHeader("cache-control", "no-store");
  res.end(JSON.stringify(body));
}

/**
 * Serves `GET /config.json` as `{ apiBase, devToken }`. The token file is read on every request, because the agent
 * writes a new token at every boot; while it's missing (agent not running) the answer is 404. Never logs the token.
 */
export function configMiddleware(
  tokenFile: string,
): (req: IncomingMessage, res: ServerResponse, next: () => void) => void {
  return (req, res, next) => {
    const pathname = (req.url ?? "").split("?")[0];
    if (pathname !== "/config.json" || (req.method !== "GET" && req.method !== "HEAD")) {
      next();
      return;
    }
    void readToken(tokenFile).then((devToken) => {
      if (devToken === undefined) send(res, 404, { error: "Counsel service isn't running" });
      else send(res, 200, { apiBase: "/api/v1", devToken });
    });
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
