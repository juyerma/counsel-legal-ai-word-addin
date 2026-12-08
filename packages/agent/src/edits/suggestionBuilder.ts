import {
  applyOps,
  compileQuotedEdit,
  Suggestion,
  type EditRisk,
  type RiskTag,
  type SnapshotParagraph,
} from "@counsel/shared";
import type { LibraryDocument } from "../library/library";
import { guardSuggestion, type GuardInput } from "./outputGuard";
import { classifyRisk } from "./risk";

/** A suggestion the service refuses to send; `rejected` is a code, safe to log. */
export interface Rejected {
  rejected: string;
}

/** The code of a suggestion whose source quote isn't in the source it cites. */
export const SOURCE_QUOTE_NOT_FOUND = "source_quote_not_found";

interface Common {
  runId: string;
  /** 1-based, in emission order. */
  index: number;
  paragraph: SnapshotParagraph;
  title: string;
  /** Must occur verbatim in `source.text`. */
  sourceQuote?: string;
  source?: LibraryDocument;
}

function citation(input: Common): Suggestion["sourceQuote"] | Rejected | undefined {
  const { source, sourceQuote } = input;
  if (sourceQuote === undefined) return undefined;
  if (source === undefined || sourceQuote.trim() === "" || !source.text.includes(sourceQuote)) {
    return { rejected: SOURCE_QUOTE_NOT_FOUND };
  }
  return { docId: source.id, title: source.title, quote: sourceQuote };
}

/** Which occurrence of `find` starts at `offset`, counted as buildEditSuggestion counts them (non-overlapping). */
export function occurrenceAt(text: string, find: string, offset: number): number | undefined {
  let occurrence = 0;
  for (let at = text.indexOf(find); at !== -1 && at <= offset; at = text.indexOf(find, at + find.length)) {
    occurrence += 1;
    if (at === offset) return occurrence;
  }
  return undefined;
}

type Assessed = { risk: EditRisk; tags: RiskTag[] };

/** The note the pane writes in a suggestion's Word comment: its rationale, or its title when it has none. */
const noteOf = ({ title, rationale }: { title: string; rationale?: string }): string =>
  rationale !== undefined && rationale.trim() !== "" ? rationale : title;

/**
 * `classified` once the output guard has checked what the suggestion writes, its note included: refused, or raised
 * to high risk with the guard's tags after its own.
 */
function guarded(guard: GuardInput, classified: Assessed): Assessed | Rejected {
  const result = guardSuggestion(guard);
  if (!result.ok) return { rejected: result.rejected };
  return { risk: result.risk ?? classified.risk, tags: [...classified.tags, ...(result.tags ?? [])] };
}

/** The candidate, if the Suggestion contract accepts it. */
function checked(candidate: Suggestion): Suggestion | Rejected {
  const result = Suggestion.safeParse(candidate);
  return result.success ? result.data : { rejected: "invalid_suggestion" };
}

/**
 * An edit that replaces `find` (its `occurrence`-th occurrence) with `replace` in the paragraph's text. Its risk is
 * judged against the source quote it cites, or against `context` when it cites none. The output guard checks the
 * words it inserts, the paragraph it leaves, and its note and source quote against the paragraph and `context`.
 */
export function buildEditSuggestion(
  input: Common & { find: string; replace: string; occurrence?: number; rationale?: string; context: string },
): Suggestion | Rejected {
  const { paragraph, find, replace, occurrence } = input;
  const compiled = compileQuotedEdit(paragraph.text, { find, replace, occurrence });
  if (!compiled.ok) return { rejected: compiled.reason };
  const sourceQuote = citation(input);
  if (sourceQuote !== undefined && "rejected" in sourceQuote) return sourceQuote;
  // A number in a quote-backed edit must come from that quote: small numbers occur all over a term sheet.
  const backing = sourceQuote === undefined ? input.context : sourceQuote.quote;
  const assessed = guarded(
    {
      kind: "edit",
      base: paragraph.text,
      // Only the words the edit changes: text `find` and `replace` share stays the paragraph's own.
      inserted: compiled.ops.map((op) => op.insert).join(" "),
      edited: applyOps(paragraph.text, compiled.ops),
      context: input.context,
      note: noteOf(input),
      sourceQuote: sourceQuote?.quote,
    },
    classifyRisk({ base: paragraph.text, ops: compiled.ops, context: backing }),
  );
  if ("rejected" in assessed) return assessed;
  const { risk, tags } = assessed;
  return checked({
    id: `${input.runId}-s${input.index}`,
    runId: input.runId,
    kind: "edit",
    title: input.title,
    ...(input.rationale === undefined ? {} : { rationale: input.rationale }),
    risk,
    riskTags: tags,
    pid: paragraph.pid,
    ordinal: paragraph.ordinal,
    quote: find,
    baseText: paragraph.text,
    ops: compiled.ops,
    ...(sourceQuote === undefined ? {} : { sourceQuote }),
  });
}

/**
 * A finding about `quote` in the paragraph, with no change to its text: low risk unless the output guard raises it
 * for its note or source quote, which the flag's Word comment carries.
 */
export function buildFlagSuggestion(
  input: Common & { quote: string; rationale: string; context: string },
): Suggestion | Rejected {
  const { paragraph, quote } = input;
  if (quote === "" || !paragraph.text.includes(quote)) return { rejected: "quote_not_found" };
  const sourceQuote = citation(input);
  if (sourceQuote !== undefined && "rejected" in sourceQuote) return sourceQuote;
  const assessed = guarded(
    {
      kind: "flag",
      base: paragraph.text,
      inserted: "",
      context: input.context,
      note: noteOf(input),
      sourceQuote: sourceQuote?.quote,
    },
    { risk: "low", tags: [] },
  );
  if ("rejected" in assessed) return assessed;
  return checked({
    id: `${input.runId}-s${input.index}`,
    runId: input.runId,
    kind: "flag",
    title: input.title,
    rationale: input.rationale,
    risk: assessed.risk,
    riskTags: assessed.tags,
    pid: paragraph.pid,
    ordinal: paragraph.ordinal,
    quote,
    baseText: paragraph.text,
    ops: [],
    ...(sourceQuote === undefined ? {} : { sourceQuote }),
  });
}

/** The longest a paragraph suggestion's quote of its paragraph gets. */
const MAX_PARAGRAPH_QUOTE_LENGTH = 120;

/** The text's first words, at most MAX_PARAGRAPH_QUOTE_LENGTH characters; a first word longer than that is cut. */
function leadingWords(text: string): string {
  if (text.length <= MAX_PARAGRAPH_QUOTE_LENGTH) return text;
  // Searches one character past the limit, so a word that ends right at it is kept.
  const cut = text.slice(0, MAX_PARAGRAPH_QUOTE_LENGTH + 1).search(/\s\S*$/u);
  const words = cut === -1 ? "" : text.slice(0, cut).trimEnd();
  return words === "" ? text.slice(0, MAX_PARAGRAPH_QUOTE_LENGTH) : words;
}

type ParagraphFields = Omit<Suggestion, "kind" | "risk" | "riskTags" | "paragraph" | "sourceQuote">;

/** What every paragraph suggestion has: no ops, and its target paragraph quoted by its first words. */
function paragraphFields(input: Common & { rationale?: string }): ParagraphFields {
  const { paragraph } = input;
  return {
    id: `${input.runId}-s${input.index}`,
    runId: input.runId,
    title: input.title,
    ...(input.rationale === undefined ? {} : { rationale: input.rationale }),
    pid: paragraph.pid,
    ordinal: paragraph.ordinal,
    quote: leadingWords(paragraph.text),
    baseText: paragraph.text,
    ops: [],
  };
}

/**
 * A new paragraph of `text`, `position` the paragraph (its anchor). Its risk is that of inserting `text` into an
 * empty paragraph, judged as an edit's is: against the source quote it cites, or against `context` when it cites none.
 * The output guard checks `text`, the note and the source quote against the anchor and `context`, with no limit on
 * their length.
 */
export function buildInsertParagraphSuggestion(
  input: Common & { text: string; position: "after" | "before"; rationale?: string; context: string },
): Suggestion | Rejected {
  const sourceQuote = citation(input);
  if (sourceQuote !== undefined && "rejected" in sourceQuote) return sourceQuote;
  const backing = sourceQuote === undefined ? input.context : sourceQuote.quote;
  const ops = [{ start: 0, end: 0, insert: input.text }];
  const assessed = guarded(
    {
      kind: "insertParagraph",
      base: input.paragraph.text,
      inserted: input.text,
      context: input.context,
      note: noteOf(input),
      sourceQuote: sourceQuote?.quote,
    },
    classifyRisk({ base: "", ops, context: backing }),
  );
  if ("rejected" in assessed) return assessed;
  const { risk, tags } = assessed;
  return checked({
    ...paragraphFields(input),
    kind: "insertParagraph",
    risk,
    riskTags: tags,
    paragraph: { position: input.position, text: input.text },
    ...(sourceQuote === undefined ? {} : { sourceQuote }),
  });
}

/**
 * Deletes the whole paragraph: always high risk, however short it is. The output guard checks its note and source
 * quote.
 */
export function buildDeleteParagraphSuggestion(
  input: Common & { rationale?: string; context: string },
): Suggestion | Rejected {
  const sourceQuote = citation(input);
  if (sourceQuote !== undefined && "rejected" in sourceQuote) return sourceQuote;
  const assessed = guarded(
    {
      kind: "deleteParagraph",
      base: input.paragraph.text,
      inserted: "",
      context: input.context,
      note: noteOf(input),
      sourceQuote: sourceQuote?.quote,
    },
    { risk: "high", tags: ["deletion"] },
  );
  if ("rejected" in assessed) return assessed;
  return checked({
    ...paragraphFields(input),
    kind: "deleteParagraph",
    risk: assessed.risk,
    riskTags: assessed.tags,
    ...(sourceQuote === undefined ? {} : { sourceQuote }),
  });
}
