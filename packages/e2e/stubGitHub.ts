import { randomBytes } from "node:crypto";
import { createServer, type IncomingMessage, type ServerResponse } from "node:http";

const HOST = "127.0.0.1";
const PORT = 4010;

/** The stub GitHub, which the agent the e2e tests start signs in to instead of GitHub (see playwright.config.ts). */
export const STUB_GITHUB_URL = `http://${HOST}:${PORT}`;
/** The account every sign-in with the stub signs in to. */
export const STUB_GITHUB_LOGIN = "counsel-e2e";
/** Where the stub asks the lawyer to enter the code: the stub itself, so a page that opens it never reaches GitHub. */
export const STUB_VERIFICATION_URI = `${STUB_GITHUB_URL}/login/device`;
const REFUSED_TUNNELS_PATH = "/__stub/refused-tunnels";
/**
 * The stub's own page, which no GitHub URL could be: `GET` answers how many tunnels (`CONNECT`) the stub has refused,
 * and to which hosts, as `{ count, hosts }`.
 */
export const STUB_REFUSED_TUNNELS_URL = `${STUB_GITHUB_URL}${REFUSED_TUNNELS_PATH}`;

/** What the stub has refused to tunnel to so far. */
export type RefusedTunnels = { count: number; hosts: string[] };

const DEVICE_GRANT = "urn:ietf:params:oauth:grant-type:device_code";
/** How many polls of a device code answer `authorization_pending` before it is approved. */
const PENDING_POLLS = 1;

const randomCode = (prefix: string): string => `${prefix}${randomBytes(16).toString("hex")}`;

/** A code shaped like GitHub's: two groups of four letters or digits. */
function userCode(): string {
  const hex = randomBytes(4).toString("hex").toUpperCase();
  return `${hex.slice(0, 4)}-${hex.slice(4)}`;
}

function send(res: ServerResponse, status: number, body: Record<string, unknown>): void {
  res.writeHead(status, { "content-type": "application/json" }).end(JSON.stringify(body));
}

const notFound = (res: ServerResponse): void => send(res, 404, { message: "Not Found" });

async function readForm(req: IncomingMessage): Promise<URLSearchParams> {
  let text = "";
  req.setEncoding("utf8");
  for await (const chunk of req) text += chunk as string;
  return new URLSearchParams(text);
}

/** A form-encoded POST asking for JSON, as the agent sends to GitHub's OAuth endpoints. */
function isOAuthPost(req: IncomingMessage): boolean {
  return (
    req.method === "POST" &&
    (req.headers["content-type"] ?? "").startsWith("application/x-www-form-urlencoded") &&
    (req.headers.accept ?? "").includes("application/json")
  );
}

/**
 * Starts a stand-in for the part of GitHub the agent's sign-in uses, on 127.0.0.1:4010: the device flow's
 * `POST /login/device/code` and `POST /login/oauth/access_token`, which approves each device code on its second poll
 * with a fake user token, and `GET /user`, which names `STUB_GITHUB_LOGIN` for a token it issued. Each device code is
 * polled on its own, so sign-ins in parallel don't meet. It answers 404 to anything else and refuses every tunnel
 * (`CONNECT`): it is the agent's proxy, and forwards nothing, so nothing the agent starts reaches GitHub or Copilot.
 * It counts the tunnels it refused, and their hosts, which `STUB_REFUSED_TUNNELS_URL` tells the tests (they run in
 * processes of their own). Resolves with a function that stops it.
 */
export async function startStubGitHub(): Promise<() => Promise<void>> {
  /** Each device code not yet approved, with the polls it has had. */
  const pending = new Map<string, number>();
  const issued = new Set<string>();
  let refused = 0;
  const refusedHosts = new Set<string>();

  async function handle(req: IncomingMessage, res: ServerResponse): Promise<void> {
    const { pathname } = new URL(req.url ?? "/", STUB_GITHUB_URL);
    if (pathname === REFUSED_TUNNELS_PATH && req.method === "GET") {
      return send(res, 200, { count: refused, hosts: [...refusedHosts].sort() } satisfies RefusedTunnels);
    }
    if (pathname === "/login/device/code" && isOAuthPost(req)) {
      const form = await readForm(req);
      if (!form.get("client_id")) return notFound(res);
      const deviceCode = randomCode("e2e_device_");
      pending.set(deviceCode, 0);
      return send(res, 200, {
        device_code: deviceCode,
        user_code: userCode(),
        verification_uri: STUB_VERIFICATION_URI,
        expires_in: 900,
        interval: 1,
      });
    }
    if (pathname === "/login/oauth/access_token" && isOAuthPost(req)) {
      const form = await readForm(req);
      const deviceCode = form.get("device_code") ?? "";
      const polls = pending.get(deviceCode);
      if (!form.get("client_id") || form.get("grant_type") !== DEVICE_GRANT || polls === undefined) {
        return notFound(res);
      }
      if (polls < PENDING_POLLS) {
        pending.set(deviceCode, polls + 1);
        return send(res, 200, { error: "authorization_pending" });
      }
      pending.delete(deviceCode);
      const accessToken = randomCode("ghu_e2e");
      issued.add(accessToken);
      return send(res, 200, {
        access_token: accessToken,
        expires_in: 28_800,
        refresh_token: randomCode("ghr_e2e"),
        refresh_token_expires_in: 15_811_200,
        token_type: "bearer",
        scope: "",
      });
    }
    if (pathname === "/user" && req.method === "GET") {
      const token = /^Bearer (.+)$/.exec(req.headers.authorization ?? "")?.[1];
      if (token !== undefined && issued.has(token)) return send(res, 200, { login: STUB_GITHUB_LOGIN });
    }
    return notFound(res);
  }

  const server = createServer((req, res) => {
    handle(req, res).catch(() => {
      if (!res.headersSent) notFound(res);
      else res.destroy();
    });
  });
  server.on("connect", (request, socket) => {
    refused += 1;
    refusedHosts.add(request.url ?? "");
    // The server stops listening for the socket's errors once it hands a tunnel over: a client that resets it would
    // otherwise throw in Playwright's own process.
    socket.on("error", () => undefined);
    socket.end("HTTP/1.1 403 Forbidden\r\nconnection: close\r\n\r\n");
  });
  await new Promise<void>((resolve, reject) => {
    server.once("error", reject);
    server.listen(PORT, HOST, () => {
      server.off("error", reject);
      resolve();
    });
  });
  return () =>
    new Promise<void>((resolve, reject) => {
      server.close((error) => (error ? reject(error) : resolve()));
      server.closeAllConnections();
    });
}
