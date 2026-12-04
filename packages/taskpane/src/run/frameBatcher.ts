export type Raf = (cb: () => void) => number;

export interface FrameBatcher {
  /** Buffers `text`; it reaches `onFlush` at the next animation frame. */
  push(text: string): void;
  /** Hands any buffered text to `onFlush` now. */
  flush(): void;
}

const defaultRaf: Raf = (cb) => requestAnimationFrame(() => cb());

/** Coalesces streamed text so the UI re-renders at most once per animation frame. */
export function createFrameBatcher(onFlush: (text: string) => void, raf: Raf = defaultRaf): FrameBatcher {
  let buffer = "";
  let scheduled = false;

  const flush = () => {
    if (buffer.length === 0) return;
    const text = buffer;
    buffer = "";
    onFlush(text);
  };

  return {
    push(text) {
      if (text.length === 0) return;
      buffer += text;
      if (scheduled) return;
      scheduled = true;
      raf(() => {
        scheduled = false;
        flush();
      });
    },
    flush,
  };
}
