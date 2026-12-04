import { expect, test, vi } from "vitest";
import { CounselError, toCounselError } from "../src/errors";
import { runWord, type WordRunMetrics } from "../src/word/runWord";

const RAW_MESSAGE = "Der Vorgang ist fehlgeschlagen (localized, not for users)";

function officeError(code: string, name = "OfficeExtension.Error") {
  return {
    name,
    code,
    message: RAW_MESSAGE,
    debugInfo: { code, message: RAW_MESSAGE, errorLocation: "Paragraph.insertText" },
  };
}

test("maps an OfficeExtension.Error-like { name: \"OfficeExtension.Error\", code: \"GeneralException\", debugInfo } to retryable office error with key office.generic", () => {
  const raw = officeError("GeneralException");
  const err = toCounselError(raw, "edits.apply");
  expect(err).toBeInstanceOf(CounselError);
  expect(err).toBeInstanceOf(Error);
  expect(err).toMatchObject({
    kind: "office",
    officeCode: "GeneralException",
    retryable: true,
    userMessageKey: "office.generic",
  });
  expect(err.message).not.toContain(RAW_MESSAGE);
  expect(err.debug).toMatchObject({ label: "edits.apply", message: RAW_MESSAGE, debugInfo: raw.debugInfo });
});

test("maps the runtime RichApi.Error name the same way", () => {
  expect(toCounselError(officeError("ItemNotFound", "RichApi.Error"))).toMatchObject({
    kind: "office",
    officeCode: "ItemNotFound",
  });
});

test.each([
  ["ActivityLimitReached", true],
  ["GeneralException", true],
  ["RequestAborted", true],
  ["ServiceNotAvailable", true],
  ["Conflict", true],
  ["InsertDeleteConflict", true],
  ["RequestPayloadSizeLimitExceeded", true],
  ["ResponsePayloadSizeLimitExceeded", true],
  ["AccessDenied", false],
  ["InvalidArgument", false],
  ["ItemNotFound", false],
  ["ApiNotFound", false],
])("Office code %s is retryable: %s", (code, retryable) => {
  expect(toCounselError(officeError(code))).toMatchObject({ kind: "office", officeCode: code, retryable });
});

test("maps unknown errors to kind unknown", () => {
  for (const raw of [new TypeError("x is not a function"), "boom", undefined, { code: 42 }]) {
    const err = toCounselError(raw, "outline");
    expect(err).toBeInstanceOf(CounselError);
    expect(err.kind).toBe("unknown");
    expect(err.retryable).toBe(false);
    expect(err.officeCode).toBeUndefined();
    expect(err.userMessageKey).toBe("office.generic");
  }
});

test("passes a CounselError through unchanged", () => {
  const original = new CounselError({ kind: "network", userMessageKey: "boot.serviceUnavailable", retryable: true });
  expect(toCounselError(original, "any")).toBe(original);
});

function fakeRun(ctx: { sync: () => Promise<void> }): typeof Word.run {
  const run = (batch: (context: Word.RequestContext) => Promise<unknown>) => batch(ctx as Word.RequestContext);
  return run as unknown as typeof Word.run;
}

test("runWord counts syncs and reports ok:false with code on failure", async () => {
  const metrics: WordRunMetrics[] = [];
  const onRun = (m: WordRunMetrics) => metrics.push(m);

  const okCtx = { sync: vi.fn(() => Promise.resolve()) };
  const value = await runWord(
    "outline",
    async (_ctx, sync) => {
      await sync();
      await sync();
      return 42;
    },
    { run: fakeRun(okCtx), onRun },
  );
  expect(value).toBe(42);
  expect(okCtx.sync).toHaveBeenCalledTimes(2);
  expect(metrics[0]).toMatchObject({ label: "outline", syncs: 2, ok: true });
  expect(metrics[0]?.code).toBeUndefined();
  expect(metrics[0]?.ms).toBeGreaterThanOrEqual(0);

  const failingCtx = {
    sync: vi
      .fn<() => Promise<void>>()
      .mockResolvedValueOnce(undefined)
      .mockRejectedValueOnce(officeError("ItemNotFound")),
  };
  const failed = runWord(
    "read",
    async (_ctx, sync) => {
      await sync();
      await sync();
      return "unreachable";
    },
    { run: fakeRun(failingCtx), onRun },
  );
  await expect(failed).rejects.toBeInstanceOf(CounselError);
  await expect(failed).rejects.toMatchObject({ kind: "office", officeCode: "ItemNotFound", retryable: false });
  expect(metrics[1]).toMatchObject({ label: "read", syncs: 2, ok: false, code: "ItemNotFound" });
  expect(metrics).toHaveLength(2);
});
