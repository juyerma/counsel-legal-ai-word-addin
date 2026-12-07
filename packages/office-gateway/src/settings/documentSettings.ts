import { CounselError } from "../errors";

/**
 * Settings saved in the open document. Counsel keeps only the matter id (`counsel.matter`) and the document key
 * (`counsel.docKey`) there.
 */
export interface DocumentSettingsPort {
  /** The setting's value; undefined when it isn't set or isn't a string. */
  get(key: string): string | undefined;
  /** Sets the setting, or removes it for `undefined`, and saves it in the document. */
  set(key: string, value: string | undefined): Promise<void>;
}

/**
 * The document's settings in Office. `set` changes Office's in-memory copy, then saves it in the document; if the
 * save fails it rejects with `matter.saveFailed`, but the in-memory copy keeps the value until the document closes.
 */
export function createOfficeDocumentSettings(settings: Office.Settings): DocumentSettingsPort {
  return {
    get(key) {
      const value: unknown = settings.get(key);
      return typeof value === "string" ? value : undefined;
    },
    set(key, value) {
      if (value === undefined) settings.remove(key);
      else settings.set(key, value);
      return new Promise((resolve, reject) => {
        settings.saveAsync((result) => {
          // The typings declare a numeric enum; at runtime the status is "succeeded" or "failed".
          if (String(result.status) === "succeeded") {
            resolve();
            return;
          }
          reject(
            new CounselError({
              kind: "office",
              userMessageKey: "matter.saveFailed",
              officeCode: result.error === undefined ? undefined : String(result.error.code),
              message: "Document settings weren't saved",
              debug: { name: result.error?.name, message: result.error?.message },
            }),
          );
        });
      });
    },
  };
}

/** Document settings that last as long as the page, for fake mode and tests. */
export function createMemoryDocumentSettings(initial: Record<string, string> = {}): DocumentSettingsPort {
  const values = new Map(Object.entries(initial));
  return {
    get: (key) => values.get(key),
    set(key, value) {
      if (value === undefined) values.delete(key);
      else values.set(key, value);
      return Promise.resolve();
    },
  };
}
