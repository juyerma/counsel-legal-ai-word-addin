import {
  hashText,
  type ParagraphKind,
  type ParagraphRead,
  type SearchHit,
  type SelectionResult,
  type SnapshotParagraph,
  type WordSnapshot,
} from "@counsel/shared";
import type { CitationOutcome, WordDocumentPort } from "../word/documentPort";
import { buildOutline, headingLevel } from "../word/outline";
import { findMatches, searchSnippet } from "../word/snippet";

export type FakeParagraph = {
  pid: string;
  text: string;
  styleBuiltIn?: string;
  /** Present only for list items. */
  listLevel?: number;
  listString?: string;
  tableNesting?: number;
  /** The paragraph holds tracked changes (the snapshot's `flags.trackedChanges`). */
  trackedChanges?: boolean;
  /** The paragraph sits in a content control that can't be edited (the snapshot's `flags.lockedControl`). */
  lockedControl?: boolean;
};
export type FakeDocument = { paragraphs: FakeParagraph[] };

/** An in-memory `WordDocumentPort` over a plain paragraph list; it never touches Office.js. */
export interface FakeWordDocument extends WordDocumentPort {
  /** The last citation `selectCitation` showed: `quote` is null when it selected the whole paragraph. */
  readonly lastSelected: { pid: string; quote: string | null } | null;
  /**
   * Selects these paragraphs: `getSelection` reports them in document order, with their text. Like Word, the fake
   * always has a selection: `[]` (and the initial state) is a collapsed caret, which `getSelection` reports as the
   * caret's paragraph with empty text. The caret starts in the first paragraph and moves to the last paragraph
   * selected. Throws on an unknown pid.
   */
  setSelection(pids: string[]): void;
  /** Simulates the lawyer editing a paragraph. Throws on an unknown pid. */
  replaceText(pid: string, text: string): void;
  /** Simulates the lawyer deleting a paragraph; later ordinals shift down. Throws on an unknown pid. */
  deleteParagraph(pid: string): void;
}

const SELECTION_TEXT_MAX = 20_000;

/** Same precedence as the Office implementation: heading > list item > table cell > body. */
function paragraphKind(p: FakeParagraph): ParagraphKind {
  if (headingLevel(p.styleBuiltIn, undefined) !== undefined) return "heading";
  if (p.listLevel !== undefined) return "listItem";
  if ((p.tableNesting ?? 0) > 0) return "tableCell";
  return "body";
}

function toParagraphRead(p: FakeParagraph, ordinal: number): ParagraphRead {
  const nesting = p.tableNesting ?? 0;
  return {
    pid: p.pid,
    ordinal,
    text: p.text,
    textHash: hashText(p.text),
    kind: paragraphKind(p),
    ...(p.listLevel !== undefined ? { list: { level: p.listLevel, marker: p.listString ?? "" } } : {}),
    ...(nesting > 0 ? { table: { nesting } } : {}),
  };
}

/** Like the Office implementation, the Normal style is left out. */
function toSnapshotParagraph(p: FakeParagraph, ordinal: number): SnapshotParagraph {
  const heading = headingLevel(p.styleBuiltIn, undefined);
  return {
    pid: p.pid,
    ordinal,
    text: p.text,
    ...(p.styleBuiltIn !== undefined && p.styleBuiltIn !== "Normal" ? { style: p.styleBuiltIn } : {}),
    ...(heading === undefined ? {} : { headingLevel: heading + 1 }),
    ...(p.listLevel !== undefined ? { listString: p.listString ?? "", listLevel: p.listLevel } : {}),
    inTable: (p.tableNesting ?? 0) > 0,
    flags: { trackedChanges: p.trackedChanges === true, lockedControl: p.lockedControl === true },
  };
}

const delay = (ms: number) => new Promise<void>((resolve) => setTimeout(resolve, ms));

/** `doc` is copied, so edits never reach the caller's object (or a shared fixture). */
export function createFakeWordDocument(doc: FakeDocument, opts: { latencyMs?: number } = {}): FakeWordDocument {
  const latencyMs = opts.latencyMs ?? 0;
  const paragraphs: FakeParagraph[] = doc.paragraphs.map((p) => ({ ...p }));
  let selection = new Set<string>();
  let caretPid = paragraphs[0]?.pid;
  let lastSelected: FakeWordDocument["lastSelected"] = null;

  const find = (pid: string) => paragraphs.find((p) => p.pid === pid);
  const existing = (pid: string): FakeParagraph => {
    const p = find(pid);
    if (!p) throw new Error(`No paragraph with pid ${pid}`);
    return p;
  };
  const selectedParagraphs = () => paragraphs.filter((p) => selection.has(p.pid));
  /** Runs `fn` against the document as it is after the simulated latency. */
  const call = async <T>(fn: () => T): Promise<T> => {
    if (latencyMs > 0) await delay(latencyMs);
    return fn();
  };

  return {
    get lastSelected() {
      return lastSelected;
    },

    setSelection(pids) {
      for (const pid of pids) existing(pid);
      selection = new Set(pids);
      const selected = paragraphs.filter((p) => selection.has(p.pid));
      caretPid = selected[selected.length - 1]?.pid ?? caretPid;
    },

    replaceText(pid, text) {
      existing(pid).text = text;
    },

    deleteParagraph(pid) {
      paragraphs.splice(paragraphs.indexOf(existing(pid)), 1);
    },

    captureSnapshot: () =>
      call((): WordSnapshot => {
        const selected = selectedParagraphs();
        // Like Word, a selection with blank text counts as a caret.
        const blank = selected.every((p) => p.text.trim() === "");
        return {
          kind: "word",
          paragraphs: paragraphs.map(toSnapshotParagraph),
          selectedPids: blank ? [] : selected.map((p) => p.pid),
        };
      }),

    getOutline: ({ maxItems }) =>
      call(() => buildOutline(paragraphs.map((p, ordinal) => ({ ...p, ordinal })), maxItems, paragraphs.length)),

    readParagraphs: (args) =>
      call(() => {
        if ("pids" in args) {
          return {
            paragraphs: args.pids.map((pid) => {
              const p = find(pid);
              return p ? toParagraphRead(p, paragraphs.indexOf(p)) : { pid, missing: true as const };
            }),
          };
        }
        const { fromOrdinal, count } = args;
        return {
          paragraphs: paragraphs.slice(fromOrdinal, fromOrdinal + count).map((p, i) => toParagraphRead(p, fromOrdinal + i)),
        };
      }),

    searchDocument: ({ query, matchCase, max }) =>
      call(() => {
        // Like the Office implementation: collect up to max + 1 hits to tell whether there are more.
        const hits: SearchHit[] = [];
        for (const [ordinal, p] of paragraphs.entries()) {
          for (const { index, length } of findMatches(p.text, query, matchCase === true)) {
            if (hits.length > max) break;
            hits.push({ pid: p.pid, ordinal, snippet: searchSnippet(p.text, index, length) });
          }
          if (hits.length > max) break;
        }
        return { hits: hits.slice(0, max), truncated: hits.length > max };
      }),

    getSelection: () =>
      call((): SelectionResult => {
        const selected = selectedParagraphs();
        if (selected.length === 0) {
          const caret = (caretPid === undefined ? undefined : find(caretPid)) ?? paragraphs[0];
          return { pids: caret === undefined ? [] : [caret.pid], text: "", truncated: false };
        }
        const text = selected.map((p) => p.text).join("\n");
        return {
          pids: selected.map((p) => p.pid),
          text: text.slice(0, SELECTION_TEXT_MAX),
          truncated: text.length > SELECTION_TEXT_MAX,
        };
      }),

    selectCitation: (pid, quote) =>
      call((): CitationOutcome => {
        const p = find(pid);
        if (!p) return "missing";
        if (quote.length > 0 && p.text.includes(quote)) {
          lastSelected = { pid, quote };
          return "selected";
        }
        // The quote is gone: show the whole paragraph instead.
        lastSelected = { pid, quote: null };
        return quote.length === 0 ? "selected" : "textChanged";
      }),
  };
}
