import type {
  GetOutlineArgs,
  OutlineResult,
  ReadParagraphsArgs,
  ReadParagraphsResult,
  SearchDocumentArgs,
  SearchResult,
  SelectionResult,
} from "@counsel/shared";

export type CitationOutcome = "selected" | "textChanged" | "missing";

/** The read-only document tools the model calls, plus citation selection. Args are already zod-parsed. */
export interface WordDocumentPort {
  getOutline(args: GetOutlineArgs): Promise<OutlineResult>;
  readParagraphs(args: ReadParagraphsArgs): Promise<ReadParagraphsResult>;
  searchDocument(args: SearchDocumentArgs): Promise<SearchResult>;
  getSelection(): Promise<SelectionResult>;
  selectCitation(pid: string, quote: string): Promise<CitationOutcome>;
}
