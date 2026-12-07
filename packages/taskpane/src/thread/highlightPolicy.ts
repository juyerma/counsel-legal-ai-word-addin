import type { HighlightTarget } from "@counsel/office-gateway";
import type { ThreadRun } from "./threadStore";

/** `all`: every pending suggestion's target is highlighted. `focused`: only the focused pending suggestion's. */
export type HighlightMode = "all" | "focused";

/** Platforms whose Word keeps only one temporary highlight at a time; none is known until the check in Word. */
const SINGLE_HIGHLIGHT_PLATFORMS: ReadonlySet<string> = new Set<string>();

export function highlightModeFor(platform: string): HighlightMode {
  return SINGLE_HIGHLIGHT_PLATFORMS.has(platform) ? "focused" : "all";
}

/** The suggestion the lawyer focused in the pane. */
export type HighlightFocus = { runLocalId: string; id: string };

/**
 * What to highlight: the pending suggestions of runs that have stopped streaming, in thread order (in `focused`
 * mode, only the focused one). An edit's changes are highlighted; a flag or a paragraph suggestion has no ops, so its
 * quote is (in the anchor, or in the paragraph to delete). Each target carries the suggestion's ordinal, so a
 * paragraph whose id is gone is found again by its text. `key` identifies the set, so a change to it is what calls
 * for a refresh.
 */
export function highlightTargets(
  runs: readonly ThreadRun[],
  mode: HighlightMode,
  focus: HighlightFocus | undefined,
): { key: string; targets: HighlightTarget[] } {
  const ids: string[] = [];
  const targets: HighlightTarget[] = [];
  for (const run of runs) {
    if (run.status === "starting" || run.status === "streaming") continue;
    for (const { suggestion, status } of run.suggestions) {
      if (status !== "pending") continue;
      if (mode === "focused" && (focus?.runLocalId !== run.localId || focus.id !== suggestion.id)) continue;
      ids.push(`${run.localId}/${suggestion.id}`);
      const { pid, baseText, ordinal, ops, quote } = suggestion;
      targets.push({ pid, baseText, ordinal, ops, quote });
    }
  }
  return { key: ids.join("\n"), targets };
}
