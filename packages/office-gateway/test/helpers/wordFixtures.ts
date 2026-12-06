import type { Capabilities } from "../../src/capabilities";
import type { FakeParagraph } from "./fakeWord";

/** `Paragraph.text` includes the tracked deletion "sixty (60) "; the canonical text doesn't. */
export const P7_TEXT = "The Receiving Party shall return all materials within thirty (30) sixty (60) days.";
export const P7_CANONICAL = "The Receiving Party shall return all materials within thirty (30) days.";
export const P4_TEXT = "\u201cConfidential Information\u201d means all non-public information disclosed by a party.";

/** 12 paragraphs: 2 headings, 6 list items, 1 table-cell paragraph and 3 body paragraphs. */
export const NDA: FakeParagraph[] = [
  { pid: "p1", text: "Mutual Non-Disclosure Agreement", styleBuiltIn: "Heading1", style: "Heading 1" },
  { pid: "p2", text: "This Agreement is made between Acme Corp and Beta LLC." },
  { pid: "p3", text: "Definitions", list: { level: 0, listString: "1." } },
  { pid: "p4", text: P4_TEXT, list: { level: 1, listString: "1.1" } },
  { pid: "p5", text: "\u201cReceiving Party\u201d means the party that receives information.", list: { level: 2, listString: "(a)" } },
  { pid: "p6", text: "Obligations", list: { level: 0, listString: "2." } },
  { pid: "p7", text: P7_TEXT, canonical: P7_CANONICAL, list: { level: 1, listString: "2.1" } },
  { pid: "p8", text: "Schedule A", styleBuiltIn: "Heading2", style: "Heading 2" },
  { pid: "p9", text: "Approved purpose", tableNestingLevel: 1 },
  { pid: "p10", text: "Evaluating a potential business relationship.", list: { level: 4, listString: "(i)" } },
  { pid: "p11", text: "Signed by the parties on the date below." },
  { pid: "p12", text: "Acme Corp ^ Beta LLC" },
];

export function wordCaps(word: Partial<NonNullable<Capabilities["word"]>> = {}): Capabilities {
  return {
    host: "word",
    platform: "PC",
    build: "16.0.19000.10000",
    minimumMet: true,
    word: { getTextOptions: true, highlight: true, annotations: true, positions: false, ...word },
  };
}
