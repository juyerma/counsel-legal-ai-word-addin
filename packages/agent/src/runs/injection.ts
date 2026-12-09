import { hidesCharacters, looksLikeInstructions } from "../edits/outputGuard";

/**
 * How many of `texts` (paragraphs, sources) look like instructions to an AI or hide characters: each such
 * text is one place, however much of it does.
 */
export function findInjection(texts: readonly string[]): { places: number } {
  const places = texts.filter((text) => hidesCharacters(text) || looksLikeInstructions(text)).length;
  return { places };
}
