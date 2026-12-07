import { expect, test } from "vitest";
import { threadTitle } from "../src/text/title";

test("threadTitle prefers the agent's name", () => expect(threadTitle({ prompt: "x", agentName: "NDA Review" })).toBe("NDA Review"));
test("threadTitle cuts a long prompt at a word", () =>
  expect(threadTitle({ prompt: "Summarize the key commercial terms of this supply agreement for the general counsel please" }))
    .toBe("Summarize the key commercial terms of this supply agreement…"));
test("threadTitle never returns an empty title", () => expect(threadTitle({ prompt: "   " })).toBe("Untitled thread"));
test("threadTitle uses the prompt's first line", () =>
  expect(threadTitle({ prompt: "\n  Review the NDA\nFocus on the term" })).toBe("Review the NDA"));
test("threadTitle keeps a prompt of exactly 60 characters", () => {
  const prompt = `${"a".repeat(29)} ${"b".repeat(30)}`;
  expect(threadTitle({ prompt })).toBe(prompt);
});
test("threadTitle cuts a long word that has no boundary", () =>
  expect(threadTitle({ prompt: "x".repeat(80) })).toBe(`${"x".repeat(59)}…`));
test("threadTitle never splits a surrogate pair", () =>
  expect(threadTitle({ prompt: "😀".repeat(40) })).toBe(`${"😀".repeat(29)}…`));
test("threadTitle falls back to the prompt when the agent's name is blank", () =>
  expect(threadTitle({ prompt: "Review the NDA", agentName: " " })).toBe("Review the NDA"));
