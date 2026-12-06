import { describe, expect, test } from "vitest";
import { t } from "../src/strings/t";

describe("t", () => {
  test("t interpolates placeholders", () => expect(t("suggestions.count", { n: 3 })).toBe("3 suggestions"));

  test("leaves a placeholder without a value as written", () => {
    expect(t("suggestions.count")).toBe("{n} suggestions");
    expect(t("suggestions.count", { other: 1 })).toBe("{n} suggestions");
  });

  test("an unknown key is returned as is", () => expect(t("no.such.key", { n: 1 })).toBe("no.such.key"));
});
