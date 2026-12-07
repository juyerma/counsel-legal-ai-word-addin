import type { DocumentSettingsPort } from "@counsel/office-gateway";
import { StartRunRequest } from "@counsel/shared";

/** The document setting that names the document for its saved threads: a random id Counsel keeps in it. */
export const DOC_KEY_SETTING = "counsel.docKey";

/** Whether the service takes `key` as a document key. */
const isDocKey = (key: string): boolean => StartRunRequest.shape.docKey.safeParse(key).success;

/** The key saved in the document; undefined when there is none, or none the service would take. */
export function readDocKey(settings: DocumentSettingsPort): string | undefined {
  const key = settings.get(DOC_KEY_SETTING);
  return key !== undefined && isDocKey(key) ? key : undefined;
}

export type EnsureDocKeyDeps = {
  settings: DocumentSettingsPort;
  /** The document's URL, when Office knows one. */
  documentUrl?: string;
  newId?: () => string;
};

/**
 * The document's key: the saved one, else a new random id saved in the document. When it can't be saved, the
 * document's URL stands in (so its threads still find it next time), or without one the new id, for this session.
 * A URL too long to be a key isn't used.
 */
export async function ensureDocKey(deps: EnsureDocKeyDeps): Promise<string> {
  const { settings, documentUrl, newId = () => crypto.randomUUID() } = deps;
  const saved = readDocKey(settings);
  if (saved !== undefined) return saved;
  const created = newId();
  try {
    // Office's `settings.set` can throw before `set` returns a promise, so it's awaited inside the try.
    await settings.set(DOC_KEY_SETTING, created);
    return created;
  } catch {
    return documentUrl !== undefined && isDocKey(documentUrl) ? documentUrl : created;
  }
}
