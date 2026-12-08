import type { SnapshotParagraph } from "@counsel/shared";
import { LINE_BREAKS } from "./prompt";

/** A part of a long document, reviewed in a session of its own: the `index`th of `total`, from 1. */
export type Section = { index: number; total: number; title: string; paragraphs: SnapshotParagraph[] };

/** The longest system prompt one session gets when neither the configuration nor the model sets one. */
const DEFAULT_LIMIT = 64_000;
/** The share of a model's prompt limit the system prompt may take; the conversation needs the rest. */
const PROMPT_SHARE = 0.6;
const MAX_TITLE_LENGTH = 120;
/** How many words of each paragraph that isn't a heading the outline shows. */
const OUTLINE_WORDS = 12;

/** About how many tokens `text` takes: one for every four characters. */
export function estimateTokens(text: string): number {
  return Math.ceil(text.length / 4);
}

/** Whether a system prompt of `promptTokens` is too long for one session. */
export function needsSections(promptTokens: number, limit: number): boolean {
  return promptTokens > limit;
}

/**
 * The longest system prompt one session gets: `configured` (`COUNSEL_SECTION_TOKENS`) when set, else 60% of the
 * model's prompt limit when known, else 64,000 tokens.
 */
export function sectionLimit(configured: number | undefined, maxPromptTokens: number | undefined): number {
  if (configured !== undefined) return configured;
  return maxPromptTokens !== undefined && maxPromptTokens > 0
    ? Math.floor(maxPromptTokens * PROMPT_SHARE)
    : DEFAULT_LIMIT;
}

/** Where the document's top-level clauses start: at its level-1 headings, else at its top-level list paragraphs. */
function clauseStart(paragraphs: readonly SnapshotParagraph[]): (paragraph: SnapshotParagraph) => boolean {
  if (paragraphs.some(({ headingLevel }) => headingLevel === 1)) return ({ headingLevel }) => headingLevel === 1;
  if (paragraphs.some(({ listLevel }) => listLevel === 0)) return ({ listLevel }) => listLevel === 0;
  return () => false;
}

/** `text` cut to `max` characters, an ellipsis included, without splitting a surrogate pair. */
function clip(text: string, max: number): string {
  if (text.length <= max) return text;
  const end = /[\uD800-\uDBFF]/.test(text.charAt(max - 2)) ? max - 2 : max - 1;
  return `${text.slice(0, end)}…`;
}

/** The section's first paragraph with text, after its list number, on one line and cut to 120 characters. */
function titleOf(paragraphs: readonly SnapshotParagraph[], index: number): string {
  const titled = paragraphs.find(({ text }) => text.trim() !== "");
  if (titled === undefined) return `Section ${index}`;
  const line = [titled.listString ?? "", titled.text].join(" ").replace(LINE_BREAKS, " ").replace(/\s+/gu, " ");
  return clip(line.trim(), MAX_TITLE_LENGTH);
}

/**
 * Cuts the document into sections of at most `maxParagraphs` paragraphs, each starting at a top-level clause: a
 * level-1 heading or, in a document without any, a top-level list paragraph. Clauses that follow one another share a
 * section while they fit in it. A clause longer than `maxParagraphs` is cut every `maxParagraphs` paragraphs, and its
 * last part may share a section with the clauses after it; so is a document with no clauses at all. Each section is
 * titled by its first paragraph with text.
 */
export function planSections(paragraphs: readonly SnapshotParagraph[], maxParagraphs = 120): Section[] {
  if (!Number.isInteger(maxParagraphs) || maxParagraphs < 1) throw new Error("A section holds at least 1 paragraph.");
  const starts = clauseStart(paragraphs);
  const clauses: SnapshotParagraph[][] = [];
  for (const paragraph of paragraphs) {
    const clause = clauses.at(-1);
    if (clause === undefined || starts(paragraph)) clauses.push([paragraph]);
    else clause.push(paragraph);
  }

  const groups: SnapshotParagraph[][] = [];
  let group: SnapshotParagraph[] = [];
  for (const clause of clauses) {
    if (group.length > 0 && group.length + clause.length > maxParagraphs) {
      groups.push(group);
      group = [];
    }
    for (const paragraph of clause) {
      if (group.length === maxParagraphs) {
        groups.push(group);
        group = [];
      }
      group.push(paragraph);
    }
  }
  if (group.length > 0) groups.push(group);

  return groups.map((members, i) => ({
    index: i + 1,
    total: groups.length,
    title: titleOf(members, i + 1),
    paragraphs: members,
  }));
}

/**
 * The document as the coverage pass reads it: each heading whole, and every other paragraph cut to its first 12
 * words, an ellipsis marking the cut.
 */
export function outlineOf(paragraphs: readonly SnapshotParagraph[]): SnapshotParagraph[] {
  return paragraphs.map((paragraph) => {
    if (paragraph.headingLevel !== undefined) return paragraph;
    const words = paragraph.text.split(/\s+/u).filter((word) => word !== "");
    if (words.length <= OUTLINE_WORDS) return paragraph;
    return { ...paragraph, text: `${words.slice(0, OUTLINE_WORDS).join(" ")}…` };
  });
}
