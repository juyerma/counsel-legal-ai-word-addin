import type { Capabilities } from "../capabilities";

/**
 * Queues the read of a paragraph's canonical text and returns a reader to call after the next sync.
 * WordApi 1.7+: `getText` without hidden text or text marked as deleted. Below 1.7: `Paragraph.text`.
 */
export function queueCanonicalText(paragraph: Word.Paragraph, caps: Capabilities): () => string {
  if (caps.word?.getTextOptions) {
    const result = paragraph.getText({ includeHiddenText: false, includeTextMarkedAsDeleted: false });
    return () => result.value;
  }
  paragraph.load("text");
  return () => paragraph.text;
}

/**
 * Queues the read of a paragraph's text with the text marked as deleted (and without hidden text), and returns a
 * reader to call after the next sync: what a paragraph deleted as a tracked change, whose canonical text is `""`,
 * still reads. Needs WordApi 1.7 (`getTextOptions`); below it, `undefined`.
 */
export function queueTextWithDeletions(paragraph: Word.Paragraph, caps: Capabilities): (() => string) | undefined {
  if (!caps.word?.getTextOptions) return undefined;
  const result = paragraph.getText({ includeHiddenText: false, includeTextMarkedAsDeleted: true });
  return () => result.value;
}
