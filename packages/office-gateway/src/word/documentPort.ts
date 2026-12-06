import type { WordSnapshot } from "@counsel/shared";

export type CitationOutcome = "selected" | "textChanged" | "missing";

/** What a run reads from the document (the whole body, once, at send) and citation selection. */
export interface WordDocumentPort {
  /** The whole body, with the selected paragraphs (`[]` for a caret), for a run to read. */
  captureSnapshot(): Promise<WordSnapshot>;
  selectCitation(pid: string, quote: string): Promise<CitationOutcome>;
}
