import type { Variants } from "motion/react";

/** `cubic-bezier(.2,.7,.2,1)`. Motion animates transform and opacity only. */
export const EASE = [0.2, 0.7, 0.2, 1] as const;
export const ENTER_S = 0.45;
export const RISE_PX = 9;
export const STAGGER_S = 0.13;
export const COLLAPSE_S = 0.25;
/** The question card rises this far from the composer as it fades in. */
export const QUESTION_RISE_PX = 12;
export const QUESTION_RISE_S = 0.3;
/** Tab content cross-fades with a slide this far toward the tab chosen. */
export const TAB_S = 0.2;
export const TAB_SLIDE_PX = 6;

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

/**
 * `initial` for an element that enters with `enterVariants` (or a list with `staggerVariants`): `hidden`, or with
 * reduced motion its final state, so it is never drawn transparent first. Children with only `variants` inherit it;
 * one mounted later animates itself in.
 */
export const enterFrom = (reduced: boolean): "hidden" | false => (reduced ? false : "hidden");

/** A list whose children (with `enterVariants`) enter `STAGGER_S` apart; all at once with reduced motion. */
export function staggerVariants(reduced: boolean): Variants {
  return { hidden: {}, visible: { transition: { staggerChildren: reduced ? 0 : STAGGER_S } } };
}
