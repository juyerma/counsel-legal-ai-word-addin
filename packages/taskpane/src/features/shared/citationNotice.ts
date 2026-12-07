import type { CitationOutcome } from "@counsel/office-gateway";

/**
 * What a citation chip, or a suggestion's Show, says when Word didn't select the text: it changed (Word shows the
 * whole paragraph), or Counsel can't find it.
 */
export function citationNoticeKey(outcome: Exclude<CitationOutcome, "selected">): string {
  return outcome === "missing" ? "citation.missing" : "citation.changed";
}
