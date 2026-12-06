import type { SnapshotParagraph, WordSnapshot } from "@counsel/shared";
import type { CitationOutcome, WordDocumentPort } from "../word/documentPort";
import { headingLevel } from "../word/outline";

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
   * Selects these paragraphs: the snapshot's `selectedPids` lists them in document order. `[]` (and the initial
   * state) is a collapsed caret, as is a selection with blank text. Throws on an unknown pid.
   */
  setSelection(pids: string[]): void;
  /** Simulates the lawyer editing a paragraph. Throws on an unknown pid. */
  replaceText(pid: string, text: string): void;
  /** Simulates the lawyer deleting a paragraph; later ordinals shift down. Throws on an unknown pid. */
  deleteParagraph(pid: string): void;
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
