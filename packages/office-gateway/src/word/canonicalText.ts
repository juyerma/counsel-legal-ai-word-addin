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
