import { createMemoryDocumentSettings, type DocumentSettingsPort } from "@counsel/office-gateway";
import { describe, expect, it, vi } from "vitest";
import { DOC_KEY_SETTING, ensureDocKey, readDocKey } from "../src/thread/docKey";

const UUID = /^[0-9a-f]{8}-[0-9a-f]{4}-4[0-9a-f]{3}-[89ab][0-9a-f]{3}-[0-9a-f]{12}$/;
const DOCUMENT_URL = "https://contoso.sharepoint.com/sites/legal/Shared Documents/Northwind MSA.docx";

/** Document settings that keep `stored` but can't save: `set` fails as `failure` says. */
function unsavedSettings(failure: "throws" | "rejects", stored: Record<string, string> = {}): DocumentSettingsPort {
  const settings = createMemoryDocumentSettings(stored);
  return {
    get: (key) => settings.get(key),
    set: () => {
      const error = new Error("Document settings weren't saved");
      if (failure === "throws") throw error;
      return Promise.reject(error);
    },
  };
}

describe("document key", () => {
  it("ensureDocKey keeps the saved key", async () => {
    const settings = createMemoryDocumentSettings({ [DOC_KEY_SETTING]: "saved-key" });
    const set = vi.spyOn(settings, "set");

    expect(readDocKey(settings)).toBe("saved-key");
    expect(await ensureDocKey({ settings, documentUrl: DOCUMENT_URL, newId: () => "new-key" })).toBe("saved-key");
    expect(set).not.toHaveBeenCalled();
  });

  it("ensureDocKey saves a new key", async () => {
    const settings = createMemoryDocumentSettings();
    expect(readDocKey(settings)).toBeUndefined();

    const key = await ensureDocKey({ settings, documentUrl: DOCUMENT_URL });

    expect(key).toMatch(UUID);
    expect(settings.get(DOC_KEY_SETTING)).toBe(key);
    expect(readDocKey(settings)).toBe(key);
  });

  it.each(["throws", "rejects"] as const)(
    "a failed save falls back to the document URL, else the new key (set %s)",
    async (how) => {
      const newId = () => "new-key";

      expect(await ensureDocKey({ settings: unsavedSettings(how), documentUrl: DOCUMENT_URL, newId })).toBe(
        DOCUMENT_URL,
      );
      expect(await ensureDocKey({ settings: unsavedSettings(how), newId })).toBe("new-key");
    },
  );

  it("an empty or overlong saved key is replaced, and a URL too long to be a key isn't used", async () => {
    const overlong = "k".repeat(201);
    for (const saved of ["", overlong]) {
      const settings = createMemoryDocumentSettings({ [DOC_KEY_SETTING]: saved });
      expect(readDocKey(settings)).toBeUndefined();
      expect(await ensureDocKey({ settings, newId: () => "new-key" })).toBe("new-key");
      expect(settings.get(DOC_KEY_SETTING)).toBe("new-key");
    }

    const longUrl = `https://contoso.sharepoint.com/sites/legal/${"folder/".repeat(30)}Northwind MSA.docx`;
    const settings = unsavedSettings("rejects");
    expect(await ensureDocKey({ settings, documentUrl: longUrl, newId: () => "new-key" })).toBe("new-key");
  });
});
