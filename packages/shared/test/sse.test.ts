import { expect, test } from "vitest";
import { encodeSseEvent, SSE_HEARTBEAT } from "../src/sse/encode";
import { SseParser } from "../src/sse/parse";

test("round-trips an encoded event", () => {
  const payload = { type: "answer.delta", text: "line 1\nline 2 — 契約 🖋" };
  const events = new SseParser().push(encodeSseEvent(7, payload));
  expect(events).toHaveLength(1);
  expect(events[0]?.id).toBe(7);
  expect(JSON.parse(events[0]?.data ?? "")).toEqual(payload);
});

test("splits across arbitrary chunk boundaries", () => {
  const wire = encodeSseEvent(1, { a: 1 }) + encodeSseEvent(2, "two") + encodeSseEvent(3, [3, "x"]);
  const expected = new SseParser().push(wire);
  expect(expected).toEqual([
    { id: 1, data: '{"a":1}' },
    { id: 2, data: '"two"' },
    { id: 3, data: '[3,"x"]' },
  ]);
  for (let i = 1; i < wire.length; i++) {
    const parser = new SseParser();
    const events = [...parser.push(wire.slice(0, i)), ...parser.push(wire.slice(i))];
    expect(events, `split at ${i}`).toEqual(expected);
  }
});

test("ignores heartbeats", () => {
  expect(new SseParser().push(SSE_HEARTBEAT)).toEqual([]);
});

test("joins multi-line data", () => {
  expect(new SseParser().push("data: a\ndata: b\n\n")).toEqual([{ id: null, data: "a\nb" }]);
});

test("accepts CRLF line endings, including a chunk split between \\r and \\n", () => {
  const wire = "id: 4\r\ndata: x\r\n\r\n";
  const parser = new SseParser();
  const crlfSplit = wire.indexOf("\r\n\r\n") + 1;
  expect([...parser.push(wire.slice(0, crlfSplit)), ...parser.push(wire.slice(crlfSplit))]).toEqual([
    { id: 4, data: "x" },
  ]);
});
