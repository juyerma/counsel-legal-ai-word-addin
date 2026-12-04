import { toCounselError } from "../errors";

export type WordRunMetrics = { label: string; syncs: number; ms: number; ok: boolean; code?: string };

export type RunWordDeps = {
  /** Defaults to the global `Word.run`, looked up when `runWord` is called. */
  run?: typeof Word.run;
  onRun?: (m: WordRunMetrics) => void;
};

/**
 * Runs one Word batch. `fn` must sync only through the `sync` it is given, so round trips are counted.
 * Failures are rethrown as `CounselError`.
 */
export async function runWord<T>(
  label: string,
  fn: (ctx: Word.RequestContext, sync: () => Promise<void>) => Promise<T>,
  deps: RunWordDeps = {},
): Promise<T> {
  const t0 = performance.now();
  let syncs = 0;
  let ok = false;
  let code: string | undefined;
  const batch = (ctx: Word.RequestContext) =>
    fn(ctx, () => {
      syncs++;
      return ctx.sync();
    });
  try {
    const result = await (deps.run ? deps.run(batch) : Word.run(batch));
    ok = true;
    return result;
  } catch (e) {
    const err = toCounselError(e, label);
    code = err.officeCode;
    throw err;
  } finally {
    deps.onRun?.({ label, syncs, ms: performance.now() - t0, ok, ...(code === undefined ? {} : { code }) });
  }
}
