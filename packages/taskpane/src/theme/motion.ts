import type { Variants } from "motion/react";

/** `cubic-bezier(.2,.7,.2,1)`. Motion animates transform and opacity only. */
export const EASE = [0.2, 0.7, 0.2, 1] as const;
export const ENTER_S = 0.45;
export const RISE_PX = 9;
export const STAGGER_S = 0.13;
export const COLLAPSE_S = 0.25;

const INSTANT = { duration: 0 };

/**
 * Enter with a fade and a rise (`initial="hidden" animate="visible"`). With reduced motion the item appears at once
 * and never moves.
 */
export function enterVariants(reduced: boolean): Variants {
  if (reduced) {
    return { hidden: { opacity: 0, transition: INSTANT }, visible: { opacity: 1, transition: INSTANT } };
  }
  return {
    hidden: { opacity: 0, y: RISE_PX },
    visible: { opacity: 1, y: 0, transition: { duration: ENTER_S, ease: EASE } },
  };
}
