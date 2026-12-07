import type { Thread, ThreadsResponse, ThreadSummary } from "@counsel/shared";
import { useCallback, useEffect, useLayoutEffect, useRef, useState, type RefObject } from "react";
import type { ApiClient } from "../../api/apiClient";

/** The last load of saved threads; a failure leaves none. */
type LoadState = { threads?: ThreadSummary[]; loading: boolean; failed: boolean };

export type SavedThreads = LoadState & {
  /** Loads again: Retry, say. */
  reload: () => void;
  /** Takes a thread off the list: it was deleted. */
  remove: (id: string) => void;
  /** Retry's button, which goes away with the failure once a load lands. */
  retryButton: RefObject<HTMLButtonElement>;
};

/**
 * Saved threads from `load`: loaded at mount, again whenever `load` changes and on `reload`. Only the latest load
 * counts: an earlier one's late answer, or failure, is dropped. When Retry has focus as its load lands, it goes away
 * with the failure: once what loaded shows, `onRetried` moves focus on rather than letting it fall to the page.
 */
export function useSavedThreads(load: () => Promise<ThreadsResponse>, onRetried: () => void): SavedThreads {
  const [attempt, setAttempt] = useState(0);
  const [state, setState] = useState<LoadState>({ loading: true, failed: false });
  const retryButton = useRef<HTMLButtonElement>(null);
  const loads = useRef(0);
  /** Retry had focus when its load landed. */
  const refocus = useRef(false);

  useEffect(() => {
    const request = ++loads.current;
    setState((current) => (current.loading ? current : { ...current, loading: true }));
    void load().then(
      ({ threads }) => {
        if (request !== loads.current) return;
        refocus.current = retryButton.current !== null && document.activeElement === retryButton.current;
        setState({ threads, loading: false, failed: false });
      },
      () => {
        if (request === loads.current) setState({ loading: false, failed: true });
      },
    );
  }, [load, attempt]);

  useLayoutEffect(() => {
    if (!refocus.current) return;
    refocus.current = false;
    onRetried();
  }, [state, onRetried]);

  const reload = useCallback(() => setAttempt((n) => n + 1), []);
  const remove = useCallback((id: string) => {
    setState((current) => ({ ...current, threads: current.threads?.filter((thread) => thread.id !== id) }));
  }, []);
  return { ...state, reload, remove, retryButton };
}

export type OpenSavedThreadOptions = {
  api: Pick<ApiClient, "getThread">;
  /** The thread shown in Threads: choosing it calls `onCurrent` rather than loading it again. */
  currentThreadId: string | undefined;
  /** False while a run is active or an apply or reject is in flight: other threads aren't opened. */
  canOpen: boolean;
  /** False while the list doesn't show: a thread that loads meanwhile isn't opened. True unless given. */
  shown?: boolean;
  /** A thread was loaded to be opened. */
  onOpen: (thread: Thread) => void;
  /** The open thread was chosen. */
  onCurrent: () => void;
  /** A thread starts loading: what the last open couldn't do can go. */
  onStart: () => void;
  /** The thread couldn't be loaded. */
  onFailed: () => void;
};

/**
 * Opening saved threads from a list, by id: one at a time, loaded with `getThread`. A thread that loads once the list
 * has unmounted, or while it doesn't show, isn't opened; a failure once it has unmounted is dropped.
 */
export function useOpenSavedThread({
  api,
  currentThreadId,
  canOpen,
  shown = true,
  onOpen,
  onCurrent,
  onStart,
  onFailed,
}: OpenSavedThreadOptions): (id: string) => void {
  const opening = useRef(false);
  const mounted = useRef(false);
  const isShown = useRef(shown);
  useEffect(() => {
    mounted.current = true;
    return () => {
      mounted.current = false;
    };
  }, []);
  // Updated once the render that hides the list commits, before a pending load can land.
  useLayoutEffect(() => {
    isShown.current = shown;
  }, [shown]);

  return (id: string) => {
    if (id === currentThreadId) {
      onCurrent();
      return;
    }
    if (!canOpen || opening.current) return;
    opening.current = true;
    onStart();
    void api
      .getThread(id)
      .then(
        (saved) => {
          if (mounted.current && isShown.current) onOpen(saved);
        },
        () => {
          if (mounted.current) onFailed();
        },
      )
      .finally(() => {
        opening.current = false;
      });
  };
}
