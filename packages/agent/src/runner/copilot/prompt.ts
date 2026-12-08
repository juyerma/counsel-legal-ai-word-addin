import { randomBytes } from "node:crypto";
import { readFile } from "node:fs/promises";
import path from "node:path";
import type { SnapshotParagraph, ThreadRunRecord } from "@counsel/shared";
import type { AgentDefinition } from "../../catalog/agentCatalog";
import { packageDir } from "../../config";
import type { LibraryDocument } from "../../library/library";

/** The most recent earlier runs a prompt lists; older ones are left out. */
const HISTORY_RUNS = 10;
/** An earlier run's answer is cut to this many characters. */
const ANSWER_CHARS = 2000;
const BOUNDARY = /^[0-9a-f]{16}$/;
const BOUNDARY_REMOVED = "[boundary removed]";
/** Line breaks a paragraph's text may hold, Word's soft break (`\v`) among them; the prompt shows each as a space. */
export const LINE_BREAKS = /\r\n|[\n\v\f\r\u0085\u2028\u2029]/g;

export interface SystemPromptInput {
  /** `legal-core.md`, as `loadLegalCore` read it. */
  legalCore: string;
  /** Undefined for the general assistant. */
  agent?: AgentDefinition;
  /** The paragraphs to review: the whole document, or one section of it. */
  paragraphs: readonly SnapshotParagraph[];
  sources: readonly LibraryDocument[];
  /** The thread's earlier runs, oldest first. */
  history: readonly ThreadRunRecord[];
  /** This run's code for its data markers, from `newBoundary`. */
  boundary: string;
  /**
   * Set when `paragraphs` is one section of the document. The prompt names the section by its first paragraph's id:
   * `title` is document text, so the prompt never includes it outside the markers.
   */
  section?: { index: number; total: number; title: string };
  /** Set when `paragraphs` is the document's outline (`outlineOf`), for the pass that looks for missing clauses. */
  coverage?: boolean;
}

/** Reads `legal-core.md` from `dir` (by default `packages/agent/prompts`); the service reads it once at boot. */
export async function loadLegalCore(dir = path.join(packageDir, "prompts")): Promise<string> {
  const text = (await readFile(path.join(dir, "legal-core.md"), "utf8")).trim();
  if (text === "") throw new Error("legal-core.md is empty.");
  return text;
}

/** A fresh code for one run's data markers: 16 random hex characters. */
export function newBoundary(): string {
  return randomBytes(8).toString("hex");
}

/** `text` cut to `max` characters, marked with an ellipsis when cut, without splitting a surrogate pair. */
function cut(text: string, max: number): string {
  if (text.length <= max) return text;
  const end = /[\uD800-\uDBFF]/.test(text.charAt(max - 1)) ? max - 1 : max;
  return `${text.slice(0, end)}…`;
}

/**
 * The system prompt for one run (or one section of it): the legal core; the agent's instructions; the document, the
 * sources and the thread's earlier runs, each between markers that carry the run's boundary; and, for a section,
 * which section it is, by its first paragraph's id, or, for the outline, what to look for in it. The document lists
 * one paragraph per line as `[pid] text`, after a heading's `#` marks or a list paragraph's number.
 */
export function buildSystemPrompt(input: SystemPromptInput): string {
  const { legalCore, agent, paragraphs, sources, history, boundary, section, coverage } = input;
  if (!BOUNDARY.test(boundary)) throw new Error("The boundary must be 16 hex characters.");
  // Text holding this run's boundary could close a marker early, so the boundary is struck from everything embedded.
  const forged = new RegExp(boundary, "gi");
  const strike = (text: string): string => text.replace(forged, BOUNDARY_REMOVED);
  const oneLine = (text: string): string => strike(text).replace(LINE_BREAKS, " ");

  const parts = [legalCore];

  const instructions = agent?.instructions ?? [];
  if (instructions.length > 0) {
    parts.push(["Agent instructions", ...instructions.map((instruction) => `- ${oneLine(instruction)}`)].join("\n"));
  }

  const lines = paragraphs.map(({ pid, text, headingLevel, listString }) =>
    [`[${oneLine(pid)}]`, "#".repeat(headingLevel ?? 0), oneLine(listString ?? ""), oneLine(text)]
      .filter((piece) => piece !== "")
      .join(" "),
  );
  parts.push([`<<<DOCUMENT ${boundary}`, ...lines, `DOCUMENT ${boundary}>>>`].join("\n"));

  for (const { id, title, text } of sources) {
    parts.push(
      [`<<<SOURCE ${boundary} id=${oneLine(id)} title=${oneLine(title)}`, strike(text), `SOURCE ${boundary}>>>`].join(
        "\n",
      ),
    );
  }

  const shown = history.slice(-HISTORY_RUNS);
  if (shown.length > 0) {
    const firstNumber = history.length - shown.length + 1;
    const runs = shown.map(({ status, prompt, answer, suggestions }, i) =>
      [
        `Run ${firstNumber + i} (${status})`,
        `Lawyer: ${strike(prompt)}`,
        `Counsel: ${answer.trim() === "" ? "(no answer)" : strike(cut(answer, ANSWER_CHARS))}`,
        ...(suggestions.length === 0
          ? []
          : [
              "Suggestions:",
              ...suggestions.map(({ suggestion, status }) => `- ${oneLine(suggestion.title)} (${status})`),
            ]),
      ].join("\n"),
    );
    parts.push(
      ["Earlier in this thread", `<<<HISTORY ${boundary}`, runs.join("\n\n"), `HISTORY ${boundary}>>>`].join("\n"),
    );
  }

  if (section !== undefined) {
    const first = paragraphs[0];
    if (first === undefined) throw new Error("A section needs at least one paragraph.");
    const { index, total } = section;
    parts.push(
      `You are reviewing section ${index} of ${total}, starting at paragraph [${oneLine(first.pid)}]. ` +
        "Other sections are reviewed separately.",
    );
  }

  if (coverage === true) {
    parts.push(
      "The document is shown as an outline: each heading whole, and the first words of every other paragraph. " +
        "Its sections were reviewed separately. Look only for clauses the document is missing: propose each as a new " +
        "paragraph with `propose_paragraph`, next to where it belongs, and support what you say with `cite`.",
    );
  }

  return parts.join("\n\n");
}
