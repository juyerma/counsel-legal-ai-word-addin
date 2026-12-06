import { describe, expect, test } from "vitest";
import { t } from "../src/strings/t";

describe("t", () => {
  test("t interpolates placeholders", () => expect(t("suggestions.count", { n: 3 })).toBe("3 suggestions"));

  test("picks the singular for n = 1", () => expect(t("suggestions.count", { n: 1 })).toBe("1 suggestion"));

  test("leaves a placeholder without a value as written", () => {
    expect(t("suggestions.count.other")).toBe("{n} suggestions");
    expect(t("suggestions.count.other", { m: 1 })).toBe("{n} suggestions");
  });

  test("an unknown key is returned as is", () => expect(t("no.such.key", { n: 1 })).toBe("no.such.key"));
});
