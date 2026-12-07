import type { WordSnapshot } from "@counsel/shared";
import type { RefindBy } from "./refind";

/** `textChanged`: the paragraph is there but no longer reads the quote. `missing`: the paragraph can't be found. */
export type CitationOutcome = "selected" | "textChanged" | "missing";

/** What a run reads from the document (the whole body, once, at send) and citation selection. */
export interface WordDocumentPort {
  /** The whole body, with the selected paragraphs (`[]` for a caret), for a run to read. */
  captureSnapshot(): Promise<WordSnapshot>;
  /**
   * Selects `quote` in the paragraph `pid` (the whole paragraph for an empty quote), or the whole paragraph when it
   * no longer reads the quote (`textChanged`). Once `pid` is gone, the paragraph is found as Apply finds one: by
   * `want`'s text (or deleted text), unique or nearest `want.ordinal`. Without `want` (a citation, whose paragraph's
   * text isn't kept), the quote is selected where it is the body's only match, if Word can search for it (at most 255
   * characters). `missing` when nothing is found.
   */
  selectCitation(pid: string, quote: string, want?: RefindBy): Promise<CitationOutcome>;
}
