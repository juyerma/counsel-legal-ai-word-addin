const MAX_LENGTH = 60;
const UNTITLED = "Untitled thread";

/**
 * A thread's title, computed the same way by the pane and the service: the agent's name when there is one, otherwise
 * the prompt's first line. Either is cut to at most 60 characters at a word boundary, ending in "…".
 */
export function threadTitle({ prompt, agentName }: { prompt: string; agentName?: string }): string {
  const name = collapse(agentName ?? "");
  if (name !== "") return shorten(name);
  const firstLine = collapse(prompt.trim().split(/\r\n|\r|\n/)[0] ?? "");
  return firstLine === "" ? UNTITLED : shorten(firstLine);
}

function collapse(text: string): string {
  return text.replace(/\s+/g, " ").trim();
}

function shorten(text: string): string {
  if (text.length <= MAX_LENGTH) return text;
  const room = MAX_LENGTH - 1;
  const space = text.lastIndexOf(" ", room);
  let end = space > 0 ? space : room;
  // Never split a surrogate pair (a prompt without spaces, such as one in Japanese, is cut mid-text).
  if (space <= 0 && /[\uD800-\uDBFF]/.test(text.charAt(end - 1))) end -= 1;
  return `${text.slice(0, end)}…`;
}
