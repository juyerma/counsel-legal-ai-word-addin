import { round } from "../core/errors";
import type { Probe } from "../core/types";

const N = 10;
const DELAY_MS = 150;

interface Arrival {
  i: number;
  serverT: number;
  clientMs: number;
  chunk: number;
}

export const streamingProbe: Probe = {
  id: "net.streaming",
  title: "Streaming fetch (SSE over fetch + ReadableStream)",
  host: "both",
  group: "Environment",
  async run(ctx) {
    const t0 = performance.now();
    const res = await fetch(`/api/stream?n=${N}&delayMs=${DELAY_MS}`, { cache: "no-store" });
    const headersMs = round(performance.now() - t0);
    const base = {
      eventSourceExists: typeof EventSource === "function",
      readableStream: typeof ReadableStream === "function",
      status: res.status,
      contentType: res.headers.get("content-type"),
      headersMs,
    };
    if (!res.body || typeof res.body.getReader !== "function") {
      const text = await res.text();
      return {
        status: "fail",
        summary: "response.body.getReader() unavailable — response was fully buffered",
        data: { ...base, bodyReader: false, bufferedLength: text.length, totalMs: round(performance.now() - t0) },
      };
    }
    const reader = res.body.getReader();
    const decoder = new TextDecoder();
    const arrivals: Arrival[] = [];
    const chunkTimes: number[] = [];
    let buffer = "";
    for (;;) {
      const { value, done } = await reader.read();
      if (done) break;
      const clientMs = round(performance.now() - t0);
      chunkTimes.push(clientMs);
      buffer += decoder.decode(value, { stream: true });
      let sep: number;
      while ((sep = buffer.indexOf("\n\n")) >= 0) {
        const frame = buffer.slice(0, sep);
        buffer = buffer.slice(sep + 2);
        const line = frame.split("\n").find((l) => l.startsWith("data:"));
        if (!line) continue;
        const parsed = JSON.parse(line.slice(5).trim()) as { i: number; t: number };
        arrivals.push({ i: parsed.i, serverT: parsed.t, clientMs, chunk: chunkTimes.length });
        ctx.status(`event ${parsed.i + 1}/${N}`);
      }
    }
    const first = arrivals[0]?.clientMs ?? 0;
    const last = arrivals[arrivals.length - 1]?.clientMs ?? 0;
    const spreadMs = round(last - first);
    const expectedSpreadMs = (N - 1) * DELAY_MS;
    const serverSpreadMs = (arrivals[arrivals.length - 1]?.serverT ?? 0) - (arrivals[0]?.serverT ?? 0);
    const incremental = arrivals.length === N && spreadMs >= expectedSpreadMs * 0.6 && chunkTimes.length > 1;
    return {
      status: incremental ? "pass" : "fail",
      summary: incremental
        ? `incremental: ${arrivals.length} events spread over ${spreadMs} ms in ${chunkTimes.length} chunks`
        : `buffered: ${arrivals.length} events, spread ${spreadMs} ms (expected ≈${expectedSpreadMs}) in ${chunkTimes.length} chunk(s)`,
      data: {
        ...base,
        bodyReader: true,
        incremental,
        eventCount: arrivals.length,
        chunkCount: chunkTimes.length,
        spreadMs,
        expectedSpreadMs,
        serverSpreadMs,
        firstEventMs: first,
        totalMs: round(performance.now() - t0),
        arrivals,
      },
    };
  },
};
