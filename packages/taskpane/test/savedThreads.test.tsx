import { CounselError } from "@counsel/office-gateway";
import type { Thread, ThreadsResponse, ThreadSummary } from "@counsel/shared";
import { act, renderHook } from "@testing-library/react";
import { describe, expect, test, vi } from "vitest";
import { useOpenSavedThread, useSavedThreads, type OpenSavedThreadOptions } from "../src/features/shared/savedThreads";
import { deferred, fakeService, savedRun, savedThread, settle, THREAD_ID } from "./threadHarness";

const OTHER_ID = "00000000-0000-4000-8000-000000000001";

const summary = (id: string, title: string): ThreadSummary => ({
  id,
  docKey: "doc-key-1",
  title,
  createdAt: "2026-12-01T10:00:00.000Z",
  updatedAt: "2026-12-01T10:05:00.000Z",
  runs: [],
});

/** The open hook over a fake service whose `getThread` the test settles, choosing `THREAD_ID` as the open thread. */
function renderOpen(init: Partial<OpenSavedThreadOptions> = {}) {
  const { api } = fakeService();
  const loading = deferred<Thread>();
  api.getThread.mockReturnValue(loading.promise);
  const handlers = { onOpen: vi.fn(), onCurrent: vi.fn(), onStart: vi.fn(), onFailed: vi.fn() };
  const view = renderHook((props: Partial<OpenSavedThreadOptions>) =>
    useOpenSavedThread({ api, currentThreadId: THREAD_ID, canOpen: true, ...handlers, ...init, ...props }),
  );
  return { api, loading, ...handlers, ...view };
}

describe("saved threads", () => {
  test("only the latest load counts", async () => {
    const first = deferred<ThreadsResponse>();
    const second = deferred<ThreadsResponse>();
    const load = vi.fn<() => Promise<ThreadsResponse>>();
    load.mockReturnValueOnce(first.promise).mockReturnValueOnce(second.promise);
    const { result } = renderHook(() => useSavedThreads(load, vi.fn()));
    expect(result.current.loading).toBe(true);

    act(() => result.current.reload());
    await act(async () => {
      second.resolve({ threads: [summary(OTHER_ID, "The latest")] });
      await settle();
    });
    await act(async () => {
      first.reject(new Error("late"));
      await settle();
    });
    expect(load).toHaveBeenCalledTimes(2);
    expect(result.current).toMatchObject({ loading: false, failed: false });
    expect(result.current.threads?.map((thread) => thread.title)).toEqual(["The latest"]);
  });

  test("Retry after a load found the service gone reconnects first; after any other failure it just loads", async () => {
    const load = vi.fn<() => Promise<ThreadsResponse>>();
    load
      .mockRejectedValueOnce(new CounselError({ kind: "network", userMessageKey: "run.failed.unavailable" }))
      .mockResolvedValueOnce({ threads: [summary(OTHER_ID, "Found")] })
      .mockRejectedValueOnce(new Error("Server error"))
      .mockResolvedValueOnce({ threads: [] });
    const reconnect = vi.fn<() => Promise<void>>();
    reconnect.mockRejectedValueOnce(new Error("still down")).mockResolvedValueOnce(undefined);
    const { result } = renderHook(() => useSavedThreads(load, vi.fn(), reconnect));
    await act(settle);
    expect(result.current).toMatchObject({ loading: false, failed: true });

    // The service is still gone: the failure stays, for another Retry.
    await act(async () => {
      result.current.retry();
      await settle();
    });
    expect(reconnect).toHaveBeenCalledTimes(1);
    expect(load).toHaveBeenCalledTimes(1);
    expect(result.current).toMatchObject({ loading: false, failed: true });

    await act(async () => {
      result.current.retry();
      await settle();
    });
    expect(reconnect).toHaveBeenCalledTimes(2);
    expect(load).toHaveBeenCalledTimes(2);
    expect(result.current.threads?.map((thread) => thread.title)).toEqual(["Found"]);

    act(() => result.current.reload());
    await act(settle);
    expect(result.current).toMatchObject({ loading: false, failed: true });
    await act(async () => {
      result.current.retry();
      await settle();
    });
    expect(reconnect).toHaveBeenCalledTimes(2);
    expect(load).toHaveBeenCalledTimes(4);
    expect(result.current).toMatchObject({ loading: false, failed: false, threads: [] });
  });

  test("a thread opens one at a time; the open one isn't loaded again; busy opens nothing", async () => {
    const { api, loading, result, onOpen, onCurrent, onStart, rerender } = renderOpen();
    act(() => result.current(THREAD_ID));
    expect(onCurrent).toHaveBeenCalledTimes(1);
    expect(api.getThread).not.toHaveBeenCalled();

    act(() => result.current(OTHER_ID));
    act(() => result.current(OTHER_ID));
    expect(api.getThread).toHaveBeenCalledTimes(1);
    expect(onStart).toHaveBeenCalledTimes(1);
    const saved = savedThread([savedRun()], { id: OTHER_ID });
    await act(async () => {
      loading.resolve(saved);
      await settle();
    });
    expect(onOpen).toHaveBeenCalledWith(saved);

    rerender({ canOpen: false });
    act(() => result.current(OTHER_ID));
    expect(api.getThread).toHaveBeenCalledTimes(1);
  });

  test("a thread that loads once its list is hidden or gone isn't opened", async () => {
    const hidden = renderOpen();
    act(() => hidden.result.current(OTHER_ID));
    hidden.rerender({ shown: false });
    await act(async () => {
      hidden.loading.resolve(savedThread([savedRun()], { id: OTHER_ID }));
      await settle();
    });
    expect(hidden.onOpen).not.toHaveBeenCalled();

    const gone = renderOpen();
    act(() => gone.result.current(OTHER_ID));
    gone.unmount();
    await act(async () => {
      gone.loading.reject(new Error("unreachable"));
      await settle();
    });
    expect(gone.onFailed).not.toHaveBeenCalled();
  });
});
