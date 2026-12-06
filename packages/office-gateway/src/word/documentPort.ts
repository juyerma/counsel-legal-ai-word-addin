import type {
  GetOutlineArgs,
  OutlineResult,
  ReadParagraphsArgs,
  ReadParagraphsResult,
  SearchDocumentArgs,
  SearchResult,
  SelectionResult,
  WordSnapshot,
} from "@counsel/shared";

export type CitationOutcome = "selected" | "textChanged" | "missing";

/** The read-only document tools the model calls, the run snapshot and citation selection. Args are already zod-parsed. */
export interface WordDocumentPort {
  /** The whole body, with the selected paragraphs (`[]` for a caret), for a run to read. */
  captureSnapshot(): Promise<WordSnapshot>;
  getOutline(args: GetOutlineArgs): Promise<OutlineResult>;
  readParagraphs(args: ReadParagraphsArgs): Promise<ReadParagraphsResult>;
  searchDocument(args: SearchDocumentArgs): Promise<SearchResult>;
  getSelection(): Promise<SelectionResult>;
  selectCitation(pid: string, quote: string): Promise<CitationOutcome>;
}
