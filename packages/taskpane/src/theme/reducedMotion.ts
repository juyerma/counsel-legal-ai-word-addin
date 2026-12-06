import { useCallback, useState, useSyncExternalStore } from "react";

const REDUCED_MOTION = "(prefers-reduced-motion: reduce)";

/** The reduced-motion media query; undefined where there is no `matchMedia` (jsdom). */
const reducedMotionQuery = (): MediaQueryList | undefined =>
  typeof window.matchMedia === "function" ? window.matchMedia(REDUCED_MOTION) : undefined;

/**
 * Whether the system asks for reduced motion; follows changes to the setting. `ThemeRoot` marks the pane with it, and
 * components pass it to `enterVariants`.
 */
export function usePrefersReducedMotion(): boolean {
  const [query] = useState(reducedMotionQuery);
  const subscribe = useCallback(
    (onChange: () => void) => {
      query?.addEventListener("change", onChange);
      return () => query?.removeEventListener("change", onChange);
    },
    [query],
  );
  return useSyncExternalStore(subscribe, () => query?.matches ?? false);
}
