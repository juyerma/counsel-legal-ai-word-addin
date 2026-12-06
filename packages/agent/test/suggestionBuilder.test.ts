import { Suggestion } from "@counsel/shared";
import { describe, expect, it } from "vitest";
import { buildEditSuggestion, buildFlagSuggestion } from "../src/edits/suggestionBuilder";
import type { LibraryDocument } from "../src/library/library";
import { paragraph } from "./helpers/snapshots";

const payment = paragraph("nw-payment", 7, "Customer shall pay each invoice within thirty (30) days of receipt.");
const termSheet: LibraryDocument = {
  id: "ts",
  title: "Term Sheet",
  fileName: "Term Sheet.pdf",
  matter: "northwind",
  type: "termSheet",
  text: "Payment terms: Net 45 from receipt of invoice.",
};
const edit = {
  runId: "run-1",
  index: 2,
  paragraph: payment,
  find: "thirty (30)",
  replace: "forty-five (45)",
  title: "Payment terms to Net 45",
  rationale: "The term sheet sets Net 45.",
  source: termSheet,
  sourceQuote: "Payment terms: Net 45",
  context: termSheet.text,
};

describe("buildEditSuggestion", () => {
  it("compiles the quoted edit against the paragraph and cites the source", () => {
    const suggestion = buildEditSuggestion(edit);
    expect(suggestion).toEqual({
      id: "run-1-s2",
      runId: "run-1",
      kind: "edit",
      title: "Payment terms to Net 45",
      rationale: "The term sheet sets Net 45.",
      risk: "low",
      riskTags: [],
      pid: "nw-payment",
      ordinal: 7,
      quote: "thirty (30)",
      baseText: payment.text,
      ops: [
        { start: 39, end: 45, insert: "forty-five" },
        { start: 47, end: 49, insert: "45" },
      ],
      sourceQuote: { docId: "ts", title: "Term Sheet", quote: "Payment terms: Net 45" },
    });
    expect(Suggestion.safeParse(suggestion).success).toBe(true);
  });

  it("tags the risk against the context, and needs no source", () => {
    const { runId, index, find, replace, title } = edit;
    const suggestion = buildEditSuggestion({ runId, index, paragraph: payment, find, replace, title, context: "" });
    expect(suggestion).toMatchObject({ risk: "medium", riskTags: ["amount"] });
    expect(suggestion).not.toHaveProperty("sourceQuote");
    expect(suggestion).not.toHaveProperty("rationale");
  });

  it("with a source quote, only the quote backs the values the edit leaves", () => {
    const withSection: LibraryDocument = {
      ...termSheet,
      text: "Payment terms: Net 45 from receipt of invoice. Section 18 governs disputes.",
    };
    const toEighteen = {
      ...edit,
      replace: "eighteen (18)",
      source: withSection,
      sourceQuote: "Payment terms: Net 45 from receipt of invoice.",
      context: withSection.text,
    };
    // "18" is in the source, but not in the quote the edit cites.
    expect(buildEditSuggestion(toEighteen)).toMatchObject({ risk: "medium", riskTags: ["amount"] });
    // Without a source quote, the whole context backs it.
    expect(buildEditSuggestion({ ...toEighteen, sourceQuote: undefined })).toMatchObject({
      risk: "low",
      riskTags: [],
    });
    // The quote backs Net 45 even when the rest of the context doesn't mention it.
    expect(buildEditSuggestion({ ...edit, sourceQuote: "Net 45", context: "" })).toMatchObject({
      risk: "low",
      riskTags: [],
    });
  });

  it("uses the given occurrence", () => {
    const twice = paragraph("p", 0, "thirty (30) days, or thirty (30) days after notice");
    expect(buildEditSuggestion({ ...edit, paragraph: twice, occurrence: 2 })).toMatchObject({
      ops: [
        { start: 21, end: 27, insert: "forty-five" },
        { start: 29, end: 31, insert: "45" },
      ],
    });
  });

  it("rejects an edit that doesn't compile", () => {
    expect(buildEditSuggestion({ ...edit, find: "sixty (60)" })).toEqual({ rejected: "not_found" });
    expect(buildEditSuggestion({ ...edit, replace: "thirty (30)" })).toEqual({ rejected: "no_change" });
    const twice = paragraph("p", 0, "thirty (30) days, or thirty (30) days after notice");
    expect(buildEditSuggestion({ ...edit, paragraph: twice })).toEqual({ rejected: "ambiguous" });
  });

  it("rejects a source quote that isn't in the source's text, or has no source", () => {
    expect(buildEditSuggestion({ ...edit, sourceQuote: "Payment terms: Net 30" })).toEqual({
      rejected: "source_quote_not_found",
    });
    expect(buildEditSuggestion({ ...edit, source: undefined })).toEqual({ rejected: "source_quote_not_found" });
    expect(buildEditSuggestion({ ...edit, sourceQuote: " " })).toEqual({ rejected: "source_quote_not_found" });
  });

  it("rejects what the Suggestion contract doesn't allow", () => {
    expect(buildEditSuggestion({ ...edit, title: "x".repeat(201) })).toEqual({ rejected: "invalid_suggestion" });
  });
});

describe("buildFlagSuggestion", () => {
  const renewal = paragraph("nw-renewal", 4, "This Agreement renews automatically for successive one-year periods.");
  const flag = {
    runId: "run-1",
    index: 1,
    paragraph: renewal,
    quote: "renews automatically",
    title: "Renewal isn't in the term sheet",
    rationale: "Confirm the auto-renewal.",
    context: "",
  };

  it("is a low-risk suggestion without ops", () => {
    expect(buildFlagSuggestion(flag)).toEqual({
      id: "run-1-s1",
      runId: "run-1",
      kind: "flag",
      title: "Renewal isn't in the term sheet",
      rationale: "Confirm the auto-renewal.",
      risk: "low",
      riskTags: [],
      pid: "nw-renewal",
      ordinal: 4,
      quote: "renews automatically",
      baseText: renewal.text,
      ops: [],
    });
    expect(buildFlagSuggestion({ ...flag, source: termSheet, sourceQuote: "Net 45" })).toMatchObject({
      sourceQuote: { docId: "ts", title: "Term Sheet", quote: "Net 45" },
    });
  });

  it("rejects a quote that isn't in the paragraph, or a source quote that isn't in the source", () => {
    expect(buildFlagSuggestion({ ...flag, quote: "renews manually" })).toEqual({ rejected: "quote_not_found" });
    expect(buildFlagSuggestion({ ...flag, quote: "" })).toEqual({ rejected: "quote_not_found" });
    expect(buildFlagSuggestion({ ...flag, source: termSheet, sourceQuote: "Net 30" })).toEqual({
      rejected: "source_quote_not_found",
    });
  });
});
