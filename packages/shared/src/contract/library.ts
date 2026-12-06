import { z } from "zod";

export const LibraryDocumentType = z.enum(["precedent", "playbook", "clauseBank", "termSheet", "other"]);
export type LibraryDocumentType = z.infer<typeof LibraryDocumentType>;

export const Matter = z.object({
  id: z.string().min(1).max(100),
  name: z.string().min(1).max(200),
});
export type Matter = z.infer<typeof Matter>;

export const MattersResponse = z.object({ matters: z.array(Matter) });
export type MattersResponse = z.infer<typeof MattersResponse>;

/**
 * A firm-wide document (playbook, clause bank, template) has no `matter`. Its id is at most 100 characters, so it can
 * be a question option's id.
 */
export const LibraryDocSummary = z.object({
  id: z.string().min(1).max(100),
  title: z.string().min(1).max(200),
  fileName: z.string().min(1).max(200),
  matter: z.string().min(1).max(100).optional(),
  type: LibraryDocumentType,
  /** YYYY-MM-DD. */
  date: z.iso.date().optional(),
});
export type LibraryDocSummary = z.infer<typeof LibraryDocSummary>;

/** Each mark is a `[start, end)` UTF-16 offset pair into `text`. */
export const LibrarySnippet = z
  .object({
    text: z.string().max(400),
    marks: z.array(z.tuple([z.number().int().min(0), z.number().int().min(0)])),
  })
  .superRefine(({ text, marks }, ctx) => {
    let previousEnd = 0;
    for (const [index, [start, end]] of marks.entries()) {
      if (start < previousEnd) {
        ctx.addIssue({ code: "custom", message: "marks must be sorted and must not overlap", path: ["marks", index] });
      }
      if (end <= start) {
        ctx.addIssue({ code: "custom", message: "a mark must not be empty", path: ["marks", index] });
      }
      if (end > text.length) {
        ctx.addIssue({ code: "custom", message: "a mark must lie within text", path: ["marks", index] });
      }
      previousEnd = end;
    }
  });
export type LibrarySnippet = z.infer<typeof LibrarySnippet>;

export const LibrarySearchResult = LibraryDocSummary.extend({ snippet: LibrarySnippet });
export type LibrarySearchResult = z.infer<typeof LibrarySearchResult>;

export const LibrarySearchResponse = z.object({ results: z.array(LibrarySearchResult) });
export type LibrarySearchResponse = z.infer<typeof LibrarySearchResponse>;

export const LibraryDoc = LibraryDocSummary.extend({ text: z.string() });
export type LibraryDoc = z.infer<typeof LibraryDoc>;
