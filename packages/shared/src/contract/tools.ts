import { z } from "zod";

/** Output of `hashText`: 16 lowercase hex characters. */
export const TextHash = z.string().regex(/^[0-9a-f]{16}$/, "expected 16 lowercase hex characters");
export type TextHash = z.infer<typeof TextHash>;

const Ordinal = z.number().int().min(0);

export const PaneToolName = z.enum(["get_outline", "read_paragraphs", "search_document", "get_selection"]);
export type PaneToolName = z.infer<typeof PaneToolName>;

export const GetOutlineArgs = z.object({
  maxItems: z.number().int().min(1).max(500).default(200),
});
export type GetOutlineArgs = z.infer<typeof GetOutlineArgs>;

export const ReadParagraphsArgs = z.union([
  z.object({ fromOrdinal: Ordinal, count: z.number().int().min(1).max(80) }),
  z.object({ pids: z.array(z.string()).min(1).max(80) }),
]);
export type ReadParagraphsArgs = z.infer<typeof ReadParagraphsArgs>;

export const SearchDocumentArgs = z.object({
  query: z.string().min(1).max(255),
  matchCase: z.boolean().optional(),
  max: z.number().int().min(1).max(50).default(20),
});
export type SearchDocumentArgs = z.infer<typeof SearchDocumentArgs>;

export const GetSelectionArgs = z.object({});
export type GetSelectionArgs = z.infer<typeof GetSelectionArgs>;

export const OutlineItem = z.object({
  pid: z.string(),
  ordinal: Ordinal,
  label: z.string(),
  firstLine: z.string().max(120),
  level: z.number().int().min(0).max(9),
});
export type OutlineItem = z.infer<typeof OutlineItem>;

export const OutlineResult = z.object({
  paragraphCount: z.number().int().min(0),
  items: z.array(OutlineItem),
  truncated: z.boolean(),
});
export type OutlineResult = z.infer<typeof OutlineResult>;

export const ParagraphKind = z.enum(["body", "heading", "listItem", "tableCell"]);
export type ParagraphKind = z.infer<typeof ParagraphKind>;

export const ParagraphRead = z.object({
  pid: z.string(),
  ordinal: Ordinal,
  text: z.string(),
  textHash: TextHash,
  kind: ParagraphKind,
  list: z.object({ level: z.number().int().min(0).max(8), marker: z.string() }).optional(),
  table: z.object({ nesting: z.number().int().min(0) }).optional(),
});
export type ParagraphRead = z.infer<typeof ParagraphRead>;

export const MissingParagraph = z.object({ pid: z.string(), missing: z.literal(true) });
export type MissingParagraph = z.infer<typeof MissingParagraph>;

export const ReadParagraphsResult = z.object({
  paragraphs: z.array(z.union([ParagraphRead, MissingParagraph])),
});
export type ReadParagraphsResult = z.infer<typeof ReadParagraphsResult>;

export const SearchHit = z.object({
  pid: z.string(),
  ordinal: Ordinal,
  snippet: z.string().max(200),
});
export type SearchHit = z.infer<typeof SearchHit>;

export const SearchResult = z.object({
  hits: z.array(SearchHit),
  truncated: z.boolean(),
});
export type SearchResult = z.infer<typeof SearchResult>;

export const SelectionResult = z.object({
  pids: z.array(z.string()),
  text: z.string().max(20000),
  truncated: z.boolean(),
});
export type SelectionResult = z.infer<typeof SelectionResult>;

export const paneToolSchemas = {
  get_outline: { args: GetOutlineArgs, result: OutlineResult },
  read_paragraphs: { args: ReadParagraphsArgs, result: ReadParagraphsResult },
  search_document: { args: SearchDocumentArgs, result: SearchResult },
  get_selection: { args: GetSelectionArgs, result: SelectionResult },
} as const satisfies Record<PaneToolName, { args: z.ZodType; result: z.ZodType }>;

export const ToolErrorCode = z.enum(["invalid_args", "office_error", "unsupported", "cancelled"]);
export type ToolErrorCode = z.infer<typeof ToolErrorCode>;

export const ToolResultPayload = z.discriminatedUnion("ok", [
  z.object({ callId: z.string(), ok: z.literal(true), result: z.unknown() }),
  z.object({
    callId: z.string(),
    ok: z.literal(false),
    error: z.object({ code: ToolErrorCode, message: z.string() }),
  }),
]);
export type ToolResultPayload = z.infer<typeof ToolResultPayload>;
