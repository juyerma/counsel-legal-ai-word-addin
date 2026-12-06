import { expect, test } from "vitest";
import { CounselError } from "../src/errors";
import { createMemoryDocumentSettings, createOfficeDocumentSettings } from "../src/settings/documentSettings";

const OFFICE_MESSAGE = "An internal error has occurred.";

/**
 * Office's settings property bag: `set` and `remove` change the in-memory copy, `saveAsync` persists it. `get`
 * returns null for a missing setting, as Office does. The typings declare `AsyncResultStatus` a numeric enum; at
 * runtime it is the string "succeeded" or "failed".
 */
function officeSettings(initial: Record<string, unknown> = {}, saveStatus: "succeeded" | "failed" = "succeeded") {
  const values = new Map(Object.entries(initial));
  const calls: string[] = [];
  const saved: Record<string, unknown>[] = [];
  const stub = {
    get: (name: string): unknown => (values.has(name) ? values.get(name) : null),
    set: (name: string, value: unknown) => {
      calls.push(`set ${name}`);
      values.set(name, value);
    },
    remove: (name: string) => {
      calls.push(`remove ${name}`);
      values.delete(name);
    },
    saveAsync: (callback?: (result: Office.AsyncResult<void>) => void) => {
      calls.push("saveAsync");
      if (saveStatus === "succeeded") saved.push(Object.fromEntries(values));
      const error = saveStatus === "failed" ? { code: 5001, message: OFFICE_MESSAGE } : undefined;
      const result = { status: saveStatus, error, value: undefined } as unknown as Office.AsyncResult<void>;
      queueMicrotask(() => callback?.(result));
    },
  };
  return { settings: stub as unknown as Office.Settings, calls, saved };
}

test("set writes the setting and saves the document", async () => {
  const office = officeSettings();
  const settings = createOfficeDocumentSettings(office.settings);

  await settings.set("counsel.matter", "harbor-lane");

  expect(office.calls).toEqual(["set counsel.matter", "saveAsync"]);
  expect(office.saved).toEqual([{ "counsel.matter": "harbor-lane" }]);
  expect(settings.get("counsel.matter")).toBe("harbor-lane");
});

test("set undefined removes the setting", async () => {
  const office = officeSettings({ "counsel.matter": "northwind" });
  const settings = createOfficeDocumentSettings(office.settings);

  await settings.set("counsel.matter", undefined);

  expect(office.calls).toEqual(["remove counsel.matter", "saveAsync"]);
  expect(office.saved).toEqual([{}]);
  expect(settings.get("counsel.matter")).toBeUndefined();
});

test("get reads only string settings", () => {
  const settings = createOfficeDocumentSettings(officeSettings({ "counsel.matter": 42 }).settings);

  expect(settings.get("counsel.matter")).toBeUndefined();
  expect(settings.get("missing")).toBeUndefined();
});

test("a failed save rejects with matter.saveFailed", async () => {
  const office = officeSettings({}, "failed");
  const settings = createOfficeDocumentSettings(office.settings);

  const error: unknown = await settings.set("counsel.matter", "harbor-lane").catch((e: unknown) => e);

  expect(error).toBeInstanceOf(CounselError);
  expect(error).toMatchObject({ kind: "office", userMessageKey: "matter.saveFailed", officeCode: "5001" });
  expect((error as CounselError).message).not.toContain(OFFICE_MESSAGE);
  // The in-memory copy keeps the value, so the matter applies until the document closes.
  expect(settings.get("counsel.matter")).toBe("harbor-lane");
});

test("memory settings keep values", async () => {
  const initial = { "counsel.matter": "northwind" };
  const settings = createMemoryDocumentSettings(initial);
  expect(settings.get("counsel.matter")).toBe("northwind");

  await settings.set("counsel.matter", "harbor-lane");
  expect(settings.get("counsel.matter")).toBe("harbor-lane");

  await settings.set("counsel.matter", undefined);
  expect(settings.get("counsel.matter")).toBeUndefined();
  expect(initial).toEqual({ "counsel.matter": "northwind" });
  expect(createMemoryDocumentSettings().get("counsel.matter")).toBeUndefined();
});
