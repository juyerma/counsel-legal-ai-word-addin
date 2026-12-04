import { promises as fs } from "node:fs";
import path from "node:path";
import type { IncomingMessage, ServerResponse } from "node:http";
import type { Connect, Plugin } from "vite";

const MAX_BODY_BYTES = 5 * 1024 * 1024;

interface ProbeApiOptions {
  resultsDir: string;
}

class HttpError extends Error {
  constructor(
    readonly status: number,
    message: string,
  ) {
    super(message);
  }
}

function sendJson(res: ServerResponse, status: number, body: unknown): void {
  res.statusCode = status;
  res.setHeader("Content-Type", "application/json; charset=utf-8");
  res.setHeader("Cache-Control", "no-store");
  res.end(JSON.stringify(body));
}

function readBody(req: IncomingMessage, limit: number): Promise<string> {
  return new Promise((resolve, reject) => {
    const chunks: Buffer[] = [];
    let size = 0;
    let failed = false;
    req.on("data", (chunk: Buffer) => {
      if (failed) return;
      size += chunk.length;
      if (size > limit) {
        failed = true;
        reject(new HttpError(413, `Body exceeds ${limit} bytes`));
        req.resume();
        return;
      }
      chunks.push(chunk);
    });
    req.on("end", () => {
      if (!failed) resolve(Buffer.concat(chunks).toString("utf8"));
    });
    req.on("error", (err) => {
      if (!failed) reject(err);
    });
  });
}

function sanitize(value: unknown, fallback: string): string {
  const s = typeof value === "string" || typeof value === "number" ? String(value) : "";
  const cleaned = s.replace(/[^A-Za-z0-9._]+/g, "_").replace(/^[._]+|[._]+$/g, "").slice(0, 40);
  return cleaned || fallback;
}

function timestamp(d: Date): string {
  const p = (n: number) => String(n).padStart(2, "0");
  return `${d.getFullYear()}${p(d.getMonth() + 1)}${p(d.getDate())}-${p(d.getHours())}${p(d.getMinutes())}${p(d.getSeconds())}`;
}

async function uniquePath(dir: string, base: string): Promise<string> {
  for (let i = 1; i < 1000; i++) {
    const name = i === 1 ? `${base}.json` : `${base}-${i}.json`;
    const full = path.join(dir, name);
    try {
      await fs.access(full);
    } catch {
      return full;
    }
  }
  throw new HttpError(500, "Could not allocate a unique file name");
}

async function postResults(req: IncomingMessage, res: ServerResponse, opts: ProbeApiOptions): Promise<void> {
  const raw = await readBody(req, MAX_BODY_BYTES);
  let doc: unknown;
  try {
    doc = JSON.parse(raw);
  } catch {
    throw new HttpError(400, "Body is not valid JSON");
  }
  if (typeof doc !== "object" || doc === null || Array.isArray(doc)) {
    throw new HttpError(400, "Body must be a JSON object");
  }
  const record = doc as Record<string, unknown>;
  const base = [
    sanitize(record.host, "unknownhost"),
    sanitize(record.platform, "unknownplatform"),
    sanitize(record.officeVersion, "unknownversion"),
    timestamp(new Date()),
  ].join("-");
  await fs.mkdir(opts.resultsDir, { recursive: true });
  const full = await uniquePath(opts.resultsDir, base);
  await fs.writeFile(full, JSON.stringify(doc, null, 2) + "\n", "utf8");
  sendJson(res, 200, { ok: true, file: path.basename(full) });
}

async function listResults(res: ServerResponse, opts: ProbeApiOptions): Promise<void> {
  let files: string[] = [];
  try {
    const entries = await fs.readdir(opts.resultsDir, { withFileTypes: true });
    files = entries.filter((e) => e.isFile() && e.name.endsWith(".json")).map((e) => e.name).sort();
  } catch {
    files = [];
  }
  sendJson(res, 200, { ok: true, files });
}

function clampInt(value: string | null, def: number, min: number, max: number): number {
  const n = value === null ? def : Number.parseInt(value, 10);
  if (!Number.isFinite(n)) return def;
  return Math.min(max, Math.max(min, n));
}

async function stream(url: URL, req: IncomingMessage, res: ServerResponse): Promise<void> {
  const n = clampInt(url.searchParams.get("n"), 10, 1, 1000);
  const delayMs = clampInt(url.searchParams.get("delayMs"), 150, 0, 10_000);
  res.statusCode = 200;
  res.setHeader("Content-Type", "text/event-stream; charset=utf-8");
  res.setHeader("Cache-Control", "no-cache");
  res.setHeader("Connection", "keep-alive");
  res.setHeader("X-Accel-Buffering", "no");
  res.flushHeaders();
  let closed = false;
  req.on("close", () => {
    closed = true;
  });
  for (let i = 0; i < n && !closed; i++) {
    if (i > 0 && delayMs > 0) await new Promise((r) => setTimeout(r, delayMs));
    res.write(`data: ${JSON.stringify({ i, t: Date.now() })}\n\n`);
    // compression middleware (if any) exposes flush(); plain node responses flush on write.
    (res as ServerResponse & { flush?: () => void }).flush?.();
  }
  res.end();
}

function createHandler(opts: ProbeApiOptions): Connect.NextHandleFunction {
  return (req, res, next) => {
    const url = new URL(req.url ?? "/", "https://localhost");
    if (!url.pathname.startsWith("/api/")) {
      next();
      return;
    }
    const route = `${req.method ?? "GET"} ${url.pathname}`;
    let work: Promise<void>;
    switch (route) {
      case "POST /api/results":
        work = postResults(req, res, opts);
        break;
      case "GET /api/results":
        work = listResults(res, opts);
        break;
      case "GET /api/stream":
        work = stream(url, req, res);
        break;
      default:
        sendJson(res, 404, { ok: false, error: `No route for ${route}` });
        return;
    }
    work.catch((err: unknown) => {
      const status = err instanceof HttpError ? err.status : 500;
      const message = err instanceof Error ? err.message : String(err);
      if (!res.headersSent) sendJson(res, status, { ok: false, error: message });
      else res.end();
    });
  };
}

export function probeApi(opts: ProbeApiOptions): Plugin {
  const handler = createHandler(opts);
  return {
    name: "counsel-probe-api",
    configureServer(server) {
      server.middlewares.use(handler);
    },
    configurePreviewServer(server) {
      server.middlewares.use(handler);
    },
  };
}
