import type { Capabilities } from "../capabilities";

/**
 * A paragraph's text without the one paragraph mark Word may end it with: Word for Mac (16.120) ends what
 * `getText` returns with `\r` (probe), which `Paragraph.text` and the web never have. A host reporting the mark as
 * `\n` loses that instead. Every read Counsel compares goes through here, so both sides of a comparison agree.
 */
export function withoutParagraphMark(text: string): string {
  return text.endsWith("\r") || text.endsWith("\n") ? text.slice(0, -1) : text;
}

/**
 * Queues the read of a paragraph's canonical text and returns a reader to call after the next sync.
 * WordApi 1.7+: `getText` without hidden text or text marked as deleted. Below 1.7: `Paragraph.text`. Without the
 * paragraph mark either way.
 */
export function queueCanonicalText(paragraph: Word.Paragraph, caps: Capabilities): () => string {
  if (caps.word?.getTextOptions) {
    const result = paragraph.getText({ includeHiddenText: false, includeTextMarkedAsDeleted: false });
    return () => withoutParagraphMark(result.value);
  }
  paragraph.load("text");
  return () => withoutParagraphMark(paragraph.text);
}

/**
 * Queues the read of a paragraph's text with the text marked as deleted (and without hidden text), and returns a
 * reader to call after the next sync: what a paragraph deleted as a tracked change, whose canonical text is `""`,
 * still reads. Needs WordApi 1.7 (`getTextOptions`); below it, `undefined`. Without the paragraph mark.
 */
export function queueTextWithDeletions(paragraph: Word.Paragraph, caps: Capabilities): (() => string) | undefined {
  if (!caps.word?.getTextOptions) return undefined;
  const result = paragraph.getText({ includeHiddenText: false, includeTextMarkedAsDeleted: true });
  return () => withoutParagraphMark(result.value);
}
