import { expect, test } from "vitest";
import { detectCapabilities, type Capabilities } from "../src/capabilities";

function versionAtLeast(have: string, want: string): boolean {
  const [haveMajor = 0, haveMinor = 0] = have.split(".").map(Number);
  const [wantMajor = 0, wantMinor = 0] = want.split(".").map(Number);
  return haveMajor !== wantMajor ? haveMajor > wantMajor : haveMinor >= wantMinor;
}

// Mirrors Office.context.requirements.isSetSupported: true when the highest supported version of the set is
// at least the requested version.
function env(host: string, sets: Record<string, string>) {
  return {
    host,
    platform: "Mac",
    version: "16.89.1",
    isSetSupported(name: string, version: string): boolean {
      const have = sets[name];
      return have !== undefined && versionAtLeast(have, version);
    },
  };
}

const none = { getTextOptions: false, highlight: false, annotations: false, positions: false };

test.each<[string, string, Record<string, string>, Pick<Capabilities, "host" | "minimumMet" | "word">]>([
  ["Word below the minimum", "Word", { WordApi: "1.5" }, { host: "word", minimumMet: false, word: none }],
  ["Word at the minimum", "Word", { WordApi: "1.6" }, { host: "word", minimumMet: true, word: none }],
  [
    "Word with WordApi 1.7",
    "Word",
    { WordApi: "1.7" },
    { host: "word", minimumMet: true, word: { ...none, getTextOptions: true, annotations: true } },
  ],
  [
    "Word with WordApi 1.8 and WordApiDesktop 1.3",
    "Word",
    { WordApi: "1.8", WordApiDesktop: "1.3" },
    {
      host: "word",
      minimumMet: true,
      word: { getTextOptions: true, highlight: true, annotations: true, positions: false },
    },
  ],
  [
    "Word with WordApi 1.10 and WordApiDesktop 1.4",
    "Word",
    { WordApi: "1.10", WordApiDesktop: "1.4" },
    {
      host: "word",
      minimumMet: true,
      word: { getTextOptions: true, highlight: true, annotations: true, positions: true },
    },
  ],
  ["Outlook with Mailbox 1.8", "Outlook", { Mailbox: "1.8" }, { host: "outlook", minimumMet: true, word: undefined }],
  ["Outlook with Mailbox 1.7", "Outlook", { Mailbox: "1.7" }, { host: "outlook", minimumMet: false, word: undefined }],
  ["Excel", "Excel", { WordApi: "1.8", Mailbox: "1.8" }, { host: "unknown", minimumMet: false, word: undefined }],
])("detects WordApi 1.6 minimum and optional sets: %s", (_name, host, sets, expected) => {
  const caps = detectCapabilities(env(host, sets));
  expect(caps).toEqual({ ...expected, platform: "Mac", build: "16.89.1" });
});
