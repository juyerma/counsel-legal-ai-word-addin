import { serializeError, withTimeout, round } from "../core/errors";
import type { Probe } from "../core/types";

interface Check {
  supported: boolean;
  ok: boolean;
  ms?: number;
  error?: unknown;
  detail?: unknown;
}

async function check(supported: boolean, fn: () => Promise<unknown>): Promise<Check> {
  if (!supported) return { supported: false, ok: false };
  const t0 = performance.now();
  try {
    const detail = await withTimeout(Promise.resolve().then(fn), 5000, "check");
    return { supported: true, ok: true, ms: round(performance.now() - t0), detail };
  } catch (e) {
    return { supported: true, ok: false, ms: round(performance.now() - t0), error: serializeError(e) };
  }
}

async function workerRoundTrip(source: string, options?: WorkerOptions): Promise<unknown> {
  const url = URL.createObjectURL(new Blob([source], { type: "text/javascript" }));
  const worker = new Worker(url, options);
  try {
    const t0 = performance.now();
    const reply = await new Promise<unknown>((resolve, reject) => {
      worker.onmessage = (e: MessageEvent) => resolve(e.data);
      worker.onerror = (e: ErrorEvent) => reject(new Error(`worker error: ${e.message || "(no message)"}`));
      worker.postMessage({ ping: 42 });
    });
    return { reply, roundTripMs: round(performance.now() - t0) };
  } finally {
    worker.terminate();
    URL.revokeObjectURL(url);
  }
}

function idbRequest<T>(req: IDBRequest<T>): Promise<T> {
  return new Promise((resolve, reject) => {
    req.onsuccess = () => resolve(req.result);
    req.onerror = () => reject(req.error ?? new Error("IDB request failed"));
  });
}

async function indexedDbCheck(): Promise<unknown> {
  const name = "counsel-probe-test";
  const open = indexedDB.open(name, 1);
  open.onupgradeneeded = () => open.result.createObjectStore("kv");
  const db = await idbRequest(open);
  try {
    const tx = db.transaction("kv", "readwrite");
    await idbRequest(tx.objectStore("kv").put({ v: 1, at: Date.now() }, "probe"));
    const got = (await idbRequest(db.transaction("kv", "readonly").objectStore("kv").get("probe"))) as { v?: number } | undefined;
    return { roundTrip: got?.v === 1 };
  } finally {
    db.close();
    indexedDB.deleteDatabase(name);
  }
}

function storageCheck(storage: Storage): unknown {
  const key = "counsel-probe-test";
  storage.setItem(key, "v1");
  const ok = storage.getItem(key) === "v1";
  storage.removeItem(key);
  if (!ok) throw new Error("read-back mismatch");
  return { roundTrip: true };
}

/** scheduler.yield is not in lib.dom yet. */
interface SchedulerLike {
  scheduler?: { yield?: () => Promise<void> };
}

const SEGMENTER_SAMPLE =
  "The Supplier shall pay within 30 days. See Sec. 12.3 for details! Is that clear? Yes — “Fees” exclude VAT. Société signs 契約。次の文。";

export const webPlatformProbe: Probe = {
  id: "env.webplatform",
  title: "Web platform features in this webview",
  host: "both",
  group: "Environment",
  async run(ctx) {
    ctx.status("workers…");
    const workerSource = "onmessage = (e) => postMessage({ echo: e.data, kind: 'classic' });";
    const moduleSource = "self.onmessage = (e) => self.postMessage({ echo: e.data, kind: 'module', meta: typeof import.meta }); export {};";
    const g = globalThis as unknown as SchedulerLike;
    const data: Record<string, Check> = {
      classicWorker: await check(typeof Worker === "function", () => workerRoundTrip(workerSource)),
      moduleWorker: await check(typeof Worker === "function", () => workerRoundTrip(moduleSource, { type: "module" })),
      cryptoSubtle: await check(typeof crypto !== "undefined" && !!crypto.subtle, async () => {
        const digest = await crypto.subtle.digest("SHA-256", new TextEncoder().encode("counsel-probe"));
        const hex = Array.from(new Uint8Array(digest), (b) => b.toString(16).padStart(2, "0")).join("");
        const key = await crypto.subtle.generateKey({ name: "AES-GCM", length: 256 }, false, ["encrypt", "decrypt"]);
        const iv = crypto.getRandomValues(new Uint8Array(12));
        const ct = await crypto.subtle.encrypt({ name: "AES-GCM", iv }, key, new TextEncoder().encode("probe"));
        const pt = new TextDecoder().decode(await crypto.subtle.decrypt({ name: "AES-GCM", iv }, key, ct));
        return { sha256: hex, aesKeyExtractable: key.extractable, aesRoundTrip: pt === "probe" };
      }),
      randomUUID: await check(typeof crypto !== "undefined" && typeof crypto.randomUUID === "function", async () => ({
        sampleLength: crypto.randomUUID().length,
      })),
      indexedDB: await check(typeof indexedDB !== "undefined", indexedDbCheck),
      localStorage: await check(safeHas(() => window.localStorage), async () => storageCheck(window.localStorage)),
      sessionStorage: await check(safeHas(() => window.sessionStorage), async () => storageCheck(window.sessionStorage)),
      schedulerYield: await check(typeof g.scheduler?.yield === "function", async () => {
        await g.scheduler?.yield?.();
        return { yielded: true };
      }),
      requestIdleCallback: await check(typeof window.requestIdleCallback === "function", () =>
        new Promise((resolve) => {
          const t0 = performance.now();
          window.requestIdleCallback((d) => resolve({ firedAfterMs: round(performance.now() - t0), didTimeout: d.didTimeout }), {
            timeout: 1000,
          });
        }),
      ),
      intlSegmenter: await check(typeof Intl !== "undefined" && typeof Intl.Segmenter === "function", async () => {
        const seg = new Intl.Segmenter("en", { granularity: "sentence" });
        const segments = Array.from(seg.segment(SEGMENTER_SAMPLE), (s) => s.segment);
        return { input: SEGMENTER_SAMPLE, count: segments.length, segments };
      }),
      structuredClone: await check(typeof structuredClone === "function", async () => {
        const src = { d: new Date(0), m: new Map([[1, "a"]]), s: new Set([1]) };
        const c = structuredClone(src);
        return { date: c.d instanceof Date, map: c.m.get(1) === "a", set: c.s.has(1) };
      }),
      compressionStream: await check(typeof CompressionStream === "function", async () => {
        const input = new TextEncoder().encode("counsel ".repeat(200));
        const stream = new Blob([input]).stream().pipeThrough(new CompressionStream("gzip"));
        const out = await new Response(stream).arrayBuffer();
        return { inputBytes: input.byteLength, gzipBytes: out.byteLength };
      }),
      resizeObserver: await check(typeof ResizeObserver === "function", () =>
        new Promise((resolve) => {
          const el = document.createElement("div");
          el.style.width = "10px";
          document.body.appendChild(el);
          const t0 = performance.now();
          const ro = new ResizeObserver(() => {
            ro.disconnect();
            el.remove();
            resolve({ firedAfterMs: round(performance.now() - t0) });
          });
          ro.observe(el);
          requestAnimationFrame(() => (el.style.width = "20px"));
        }),
      ),
      clipboard: {
        supported: typeof navigator.clipboard !== "undefined",
        ok: typeof navigator.clipboard !== "undefined",
        detail: {
          writeText: typeof navigator.clipboard?.writeText === "function",
          readText: typeof navigator.clipboard?.readText === "function",
          write: typeof navigator.clipboard?.write === "function",
        },
      },
      eventSource: { supported: typeof EventSource === "function", ok: typeof EventSource === "function" },
    };
    const okNames = Object.entries(data).filter(([, c]) => c.ok).map(([k]) => k);
    const failed = Object.entries(data).filter(([, c]) => !c.ok).map(([k]) => k);
    return {
      status: "info",
      summary: `${okNames.length}/${Object.keys(data).length} ok; not ok: ${failed.join(", ") || "none"}`,
      data,
    };
  },
};

function safeHas(get: () => unknown): boolean {
  try {
    return !!get();
  } catch {
    return false;
  }
}
