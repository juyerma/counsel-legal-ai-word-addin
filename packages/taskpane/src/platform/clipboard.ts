/**
 * Copies `text` to the clipboard with the async Clipboard API, falling back to a hidden textarea and
 * `execCommand("copy")` where that API is missing or refused (as in some Office webviews). Focus returns to where
 * it was. Rejects when neither way copies.
 */
export async function copyText(text: string): Promise<void> {
  const clipboard = navigator.clipboard as Clipboard | undefined;
  if (clipboard !== undefined) {
    try {
      await clipboard.writeText(text);
      return;
    } catch {
      // Refused (no permission, or the document isn't focused): try the textarea.
    }
  }
  if (!copyThroughTextarea(text)) throw new Error("Copy to the clipboard failed");
}

function copyThroughTextarea(text: string): boolean {
  const previous = document.activeElement;
  const textarea = document.createElement("textarea");
  textarea.value = text;
  textarea.readOnly = true;
  textarea.setAttribute("aria-hidden", "true");
  Object.assign(textarea.style, { position: "fixed", top: "0", left: "0", opacity: "0", pointerEvents: "none" });
  document.body.append(textarea);
  try {
    textarea.focus({ preventScroll: true });
    textarea.setSelectionRange(0, text.length);
    // The only way to copy without the Clipboard API.
    return document.execCommand("copy");
  } catch {
    return false;
  } finally {
    textarea.remove();
    if (previous instanceof HTMLElement) previous.focus({ preventScroll: true });
  }
}
