import type { TextOp } from "@counsel/shared";
import { describe, expect, it } from "vitest";
import { classifyRisk } from "../src/edits/risk";

describe("classifyRisk", () => {
  const base = "within thirty (30) days";
  const ops: TextOp[] = [
    { start: 7, end: 13, insert: "forty-five" },
    { start: 15, end: 17, insert: "45" },
  ];

  it("a number backed by the context is low risk", () => {
    expect(classifyRisk({ base, ops, context: "Payment terms: Net 45" })).toEqual({ risk: "low", tags: [] });
  });

  it("a new number the context doesn't mention is an amount", () => {
    expect(classifyRisk({ base, ops, context: "" })).toEqual({ risk: "medium", tags: ["amount"] });
    expect(classifyRisk({ base, ops, context: "Net 30, or forty-six days" }).tags).toEqual(["amount"]);
  });

  it("compares values, reading number words and thousands separators", () => {
    const fee = "a fee of one hundred dollars";
    const toTwoThousand: TextOp[] = [{ start: 9, end: 20, insert: "two thousand" }];
    expect(classifyRisk({ base: fee, ops: toTwoThousand, context: "Fee: $2,000." }).tags).toEqual([]);
    expect(classifyRisk({ base: fee, ops: toTwoThousand, context: "Fee: $20,000." }).tags).toEqual(["amount"]);
    // Only "40" changes, but the amount it makes is $45,000.
    const monthly = "a monthly fee of $40,000";
    const to45k: TextOp[] = [{ start: 18, end: 20, insert: "45" }];
    expect(classifyRisk({ base: monthly, ops: to45k, context: "Monthly fee: $45,000." }).tags).toEqual([]);
    expect(classifyRisk({ base: monthly, ops: to45k, context: "Net 45" }).tags).toEqual(["amount"]);
  });

  it("deleting a number without inserting one, or changing the currency, is an amount", () => {
    expect(classifyRisk({ base, ops: [{ start: 13, end: 18, insert: "" }], context: "30" }).tags).toEqual(["amount"]);
    const fee = "a fee of $40,000";
    expect(classifyRisk({ base: fee, ops: [{ start: 9, end: 10, insert: "€" }], context: "40,000" }).tags).toEqual([
      "amount",
    ]);
  });

  it("an edit without numbers or dates is low risk", () => {
    expect(classifyRisk({ base: "Customer may terminate", ops: [{ start: 9, end: 12, insert: "shall" }], context: "" }))
      .toEqual({ risk: "low", tags: [] });
  });

  it("a changed month is a date", () => {
    expect(
      classifyRisk({ base: "on 3 March 2026", ops: [{ start: 5, end: 10, insert: "April" }], context: "" }).tags,
    ).toEqual(["date"]);
  });

  it("a date backed by the context is low risk, and a date's numbers aren't amounts", () => {
    const march = "on 3 March 2026";
    const april: TextOp[] = [{ start: 5, end: 10, insert: "April" }];
    const tagsOf = (base: string, op: TextOp, context = ""): string[] =>
      classifyRisk({ base, ops: [op], context }).tags;
    expect(classifyRisk({ base: march, ops: april, context: "Closing: 3 APRIL 2026." })).toEqual({
      risk: "low",
      tags: [],
    });
    expect(classifyRisk({ base: march, ops: [{ start: 11, end: 15, insert: "2027" }], context: "" })).toEqual({
      risk: "medium",
      tags: ["date"],
    });
    expect(tagsOf("by 01/02/2026", { start: 6, end: 8, insert: "03" })).toEqual(["date"]);
    expect(tagsOf("by 2026-02-01", { start: 8, end: 10, insert: "03" }, "Due 2026-03-01")).toEqual([]);
  });

  it("deleting ten words is high risk", () => {
    const long = "alpha bravo charlie delta echo foxtrot golf hotel india juliet.";
    expect(classifyRisk({ base: long, ops: [{ start: 0, end: 63, insert: "" }], context: "" })).toEqual({
      risk: "high",
      tags: ["deletion"],
    });
    expect(classifyRisk({ base: long, ops: [{ start: 6, end: 63, insert: "" }], context: "" }).tags).toEqual([]);
  });
});
