/**
 * Waits, a turn of the event loop at a time, until `condition` holds, for up to 4 seconds of real time; then
 * rejects. The limit is in time, not turns: what a test waits for is often file I/O on the thread pool, which takes
 * as long as it takes however few turns the loop makes meanwhile. 4 seconds stays under Vitest's 5-second test
 * timeout, so a condition that never holds reports itself. It needs `setImmediate` and `performance.now` real: fake
 * clocks in these tests fake only `setTimeout` and `clearTimeout`.
 */
export async function until(condition: () => boolean | Promise<boolean>): Promise<void> {
  const deadline = performance.now() + 4_000;
  while (performance.now() < deadline) {
    if (await condition()) return;
    await new Promise((resolve) => setImmediate(resolve));
  }
  throw new Error("the condition never held");
}
