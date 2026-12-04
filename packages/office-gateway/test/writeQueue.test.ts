import { expect, test } from "vitest";
import { WriteQueue } from "../src/queue/writeQueue";

function deferred() {
  let resolve!: () => void;
  const promise = new Promise<void>((r) => {
    resolve = r;
  });
  return { promise, resolve };
}

const settle = () => new Promise<void>((r) => setTimeout(r, 0));

function recorder() {
  const order: string[] = [];
  const job = (name: string) => () => {
    order.push(name);
    return Promise.resolve(name);
  };
  return { order, job };
}

test("user write jumps ahead of queued stream writes", async () => {
  const q = new WriteQueue();
  const { order, job } = recorder();
  const gate = deferred();
  const blocker = q.write({
    label: "blocker",
    priority: "stream",
    run: async () => {
      order.push("blocker");
      await gate.promise;
    },
  });
  const s1 = q.write({ label: "s1", priority: "stream", run: job("s1") });
  const s2 = q.write({ label: "s2", priority: "stream", run: job("s2") });
  const u1 = q.write({ label: "u1", priority: "user", run: job("u1") });
  expect(q.pending).toBe(3);

  gate.resolve();
  await Promise.all([blocker, s1, s2, u1]);
  expect(order).toEqual(["blocker", "u1", "s1", "s2"]);
  expect(q.pending).toBe(0);
});

test("pending reads run after user writes and before stream and maintenance writes", async () => {
  const q = new WriteQueue();
  const { order, job } = recorder();
  const gate = deferred();
  const blocker = q.read("blocker", async () => {
    order.push("blocker");
    await gate.promise;
  });
  const jobs = [
    q.write({ label: "m1", priority: "maintenance", run: job("m1") }),
    q.write({ label: "s1", priority: "stream", run: job("s1") }),
    q.read("r1", job("r1")),
    q.write({ label: "u1", priority: "user", run: job("u1") }),
    q.write({ label: "s2", priority: "stream", run: job("s2") }),
    q.write({ label: "u2", priority: "user", run: job("u2") }),
    q.read("r2", job("r2")),
  ];

  gate.resolve();
  expect(await Promise.all(jobs)).toEqual(["m1", "s1", "r1", "u1", "s2", "u2", "r2"]);
  await blocker;
  expect(order).toEqual(["blocker", "u1", "u2", "r1", "r2", "s1", "s2", "m1"]);
});

test("read never overlaps a running write", async () => {
  const q = new WriteQueue();
  let clock = 0;
  const intervals: { name: string; start: number; end: number }[] = [];
  const timed = (name: string, ms: number) => async () => {
    const start = ++clock;
    await new Promise((r) => setTimeout(r, ms));
    intervals.push({ name, start, end: ++clock });
  };

  await Promise.all([
    q.write({ label: "w1", priority: "stream", run: timed("w1", 15) }),
    q.read("r1", timed("r1", 5)),
    q.write({ label: "w2", priority: "user", run: timed("w2", 10) }),
    q.read("r2", timed("r2", 1)),
    q.write({ label: "w3", priority: "maintenance", run: timed("w3", 5) }),
  ]);

  expect(intervals).toHaveLength(5);
  const byStart = [...intervals].sort((a, b) => a.start - b.start);
  for (let i = 1; i < byStart.length; i++) {
    const prev = byStart[i - 1];
    const next = byStart[i];
    expect(next?.start, `${next?.name} started before ${prev?.name} ended`).toBeGreaterThan(prev?.end ?? Infinity);
  }
});

test("pause holds stream writes but not user writes or reads; resume releases them", async () => {
  const q = new WriteQueue();
  const { order, job } = recorder();
  expect(q.pausedReason).toBeNull();

  q.pause("typing");
  expect(q.pausedReason).toBe("typing");
  const s1 = q.write({ label: "s1", priority: "stream", run: job("s1") });
  const m1 = q.write({ label: "m1", priority: "maintenance", run: job("m1") });
  const u1 = q.write({ label: "u1", priority: "user", run: job("u1") });
  const r1 = q.read("r1", job("r1"));

  await Promise.all([u1, r1]);
  await settle();
  expect(order).toEqual(["u1", "r1"]);
  expect(q.pending).toBe(2);

  q.resume();
  expect(q.pausedReason).toBeNull();
  await Promise.all([s1, m1]);
  expect(order).toEqual(["u1", "r1", "s1", "m1"]);
  expect(q.pending).toBe(0);
});

test("aborted job is skipped", async () => {
  const q = new WriteQueue();
  const { order, job } = recorder();
  const gate = deferred();
  const blocker = q.write({
    label: "blocker",
    priority: "user",
    run: async () => {
      order.push("blocker");
      await gate.promise;
    },
  });
  const controller = new AbortController();
  const aborted = q.write({ label: "aborted", priority: "stream", run: job("aborted"), signal: controller.signal });
  const next = q.write({ label: "next", priority: "stream", run: job("next") });

  controller.abort();
  gate.resolve();

  await expect(aborted).rejects.toBeInstanceOf(DOMException);
  await expect(aborted).rejects.toMatchObject({ name: "AbortError", message: "Aborted" });
  await Promise.all([blocker, next]);
  expect(order).toEqual(["blocker", "next"]);

  const alreadyAborted = q.write({
    label: "late",
    priority: "user",
    run: job("late"),
    signal: AbortSignal.abort(),
  });
  await expect(alreadyAborted).rejects.toMatchObject({ name: "AbortError" });
  expect(order).toEqual(["blocker", "next"]);
});

test("aborting a job held by pause rejects it without waiting for resume", async () => {
  const q = new WriteQueue();
  const { order, job } = recorder();
  q.pause("typing");
  const controller = new AbortController();
  const held = q.write({ label: "held", priority: "stream", run: job("held"), signal: controller.signal });
  expect(q.pending).toBe(1);

  controller.abort();
  await expect(held).rejects.toMatchObject({ name: "AbortError" });
  expect(q.pending).toBe(0);

  q.resume();
  await settle();
  expect(order).toEqual([]);
});

test("a job that throws rejects only its own promise and the queue keeps going", async () => {
  const q = new WriteQueue();
  const { order, job } = recorder();
  const failure = new Error("write failed");
  const failing = q.write({
    label: "failing",
    priority: "user",
    run: () => {
      order.push("failing");
      return Promise.reject(failure);
    },
  });
  const throwsSync = q.read("throwsSync", () => {
    order.push("throwsSync");
    throw failure;
  });
  const after = q.write({ label: "after", priority: "stream", run: job("after") });
  const afterRead = q.read("afterRead", job("afterRead"));

  await expect(failing).rejects.toBe(failure);
  await expect(throwsSync).rejects.toBe(failure);
  await expect(after).resolves.toBe("after");
  await expect(afterRead).resolves.toBe("afterRead");
  expect(order).toEqual(["failing", "throwsSync", "afterRead", "after"]);
  expect(q.pending).toBe(0);
});
