import { compileQuotedEdit, Suggestion, type SnapshotParagraph } from "@counsel/shared";
import type { LibraryDocument } from "../library/library";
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

/** The candidate, if the Suggestion contract accepts it. */
function checked(candidate: Suggestion): Suggestion | Rejected {
  const result = Suggestion.safeParse(candidate);
  return result.success ? result.data : { rejected: "invalid_suggestion" };
}

/**
 * An edit that replaces `find` (its `occurrence`-th occurrence) with `replace` in the paragraph's text. Its risk is
 * judged against the source quote it cites, or against `context` when it cites none.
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
  const { risk, tags } = classifyRisk({ base: paragraph.text, ops: compiled.ops, context: backing });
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

/** A finding about `quote` in the paragraph, with no change to its text. */
export function buildFlagSuggestion(
  input: Common & { quote: string; rationale: string; context: string },
): Suggestion | Rejected {
  const { paragraph, quote } = input;
  if (quote === "" || !paragraph.text.includes(quote)) return { rejected: "quote_not_found" };
  const sourceQuote = citation(input);
  if (sourceQuote !== undefined && "rejected" in sourceQuote) return sourceQuote;
  return checked({
    id: `${input.runId}-s${input.index}`,
    runId: input.runId,
    kind: "flag",
    title: input.title,
    rationale: input.rationale,
    risk: "low",
    riskTags: [],
    pid: paragraph.pid,
    ordinal: paragraph.ordinal,
    quote,
    baseText: paragraph.text,
    ops: [],
    ...(sourceQuote === undefined ? {} : { sourceQuote }),
  });
}
