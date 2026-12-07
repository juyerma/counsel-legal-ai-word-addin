import path from "node:path";
import { applyOps, type QuestionAnswer, type Suggestion, type WordSnapshot } from "@counsel/shared";
import { describe, expect, it } from "vitest";
import { loadAgentCatalog, type AgentDefinition } from "../src/catalog/agentCatalog";
import { packageDir } from "../src/config";
import type { LibraryDocument } from "../src/library/library";
import { answerOf, doneStepLabels, harness, library, ofType, runMock, type Harness } from "./helpers/runHarness";
import { fixtureSnapshot } from "./helpers/snapshots";

const catalog = loadAgentCatalog(path.join(packageDir, "agents"));

function shipped(id: string): AgentDefinition {
  const agent = catalog.get(id);
  if (agent?.mock === undefined) throw new Error(`the shipped catalog has no ${id} with a mock script`);
  return agent;
}

function libraryDocument(id: string): LibraryDocument {
  const document = library.get(id);
  if (document === undefined) throw new Error(`the library has no ${id}`);
  return document;
}

/** Runs the shipped agent with its starter prompt on `snapshot`, with these Library documents attached. */
async function run(
  agentId: string,
  opts: { snapshot: WordSnapshot; sourceIds?: string[]; answers?: Record<string, QuestionAnswer> },
): Promise<Harness> {
  const agent = shipped(agentId);
  const h = harness({
    agent,
    prompt: agent.starterPrompt,
    snapshot: opts.snapshot,
    sources: (opts.sourceIds ?? []).map(libraryDocument),
    answers: opts.answers,
  });
  await runMock(h);
  return h;
}

const suggestionsOf = (h: Harness): Suggestion[] => ofType(h.events, "suggestion").map((event) => event.suggestion);

const summariesOf = (h: Harness): [string, string, string][] =>
  suggestionsOf(h).map((s) => [s.title, s.kind, s.pid]);

/** The paragraph's text once the suggestion is applied. */
const appliedText = (suggestion: Suggestion | undefined): string | undefined =>
  suggestion === undefined ? undefined : applyOps(suggestion.baseText, suggestion.ops);

const msa = fixtureSnapshot("northwind-msa");
const msaText = (pid: string): string => msa.paragraphs.find((p) => p.pid === pid)?.text ?? "";
const nda = fixtureSnapshot("mutual-nda");

const benchmark = (bank: string, side: QuestionAnswer): Promise<Harness> =>
  run("clause-benchmarking", { snapshot: msa, answers: { "source-1": { optionId: bank }, side } });

describe("the shipped catalog", () => {
  it("has five agents", () => {
    expect(
      catalog
        .list()
        .map((agent) => agent.id)
        .sort(),
    ).toEqual(["clause-benchmarking", "document-review", "key-terms-summary", "nda-review", "term-sheet-conformer"]);
  });

  it("every rule's source quote is in a Library document of its agent's need type", () => {
    const checked: string[] = [];
    const unbacked: string[] = [];
    for (const { id, needs } of catalog.list()) {
      const documents = needs.flatMap((need) => (need.docType === undefined ? [] : library.ofType(need.docType)));
      for (const rule of catalog.get(id)?.mock?.rules ?? []) {
        const { sourceQuote } = rule;
        if (sourceQuote === undefined) continue;
        checked.push(id);
        if (!documents.some((document) => document.text.includes(sourceQuote))) unbacked.push(`${id}/${rule.id}`);
      }
    }
    expect(unbacked).toEqual([]);
    expect(new Set(checked)).toEqual(new Set(["nda-review", "clause-benchmarking", "term-sheet-conformer"]));
  });
});

describe("NDA Review", () => {
  it("on the Mutual NDA with the playbook attached, drafts the playbook's three points", async () => {
    const h = await run("nda-review", { snapshot: nda, sourceIds: ["firm-mutual-nda-playbook"] });
    expect(ofType(h.events, "question")).toEqual([]);
    expect(doneStepLabels(h.events)).toEqual([
      "Read the whole document · 32 paragraphs",
      "Compared with Mutual NDA playbook.docx",
    ]);
    expect(summariesOf(h)).toEqual([
      ["Survival to five years", "edit", "nda-16"],
      ["Termination notice to 30 days", "edit", "nda-15"],
      ["New York law is the fallback position", "flag", "nda-26"],
    ]);
    const suggestions = suggestionsOf(h);
    const [survival, termination, governingLaw] = suggestions;
    // The numbers each edit leaves are backed by its playbook quote.
    expect(suggestions.map((s) => s.risk)).toEqual(["low", "low", "low"]);
    expect(appliedText(survival)).toMatch(/ survive for five \(5\) years after /u);
    expect(appliedText(termination)).toMatch(/ earlier on thirty \(30\) days’ written notice /u);
    expect(governingLaw).toMatchObject({
      quote: "governed by the laws of the State of New York",
      sourceQuote: {
        docId: "firm-mutual-nda-playbook",
        quote: "Governing law: Washington or Delaware preferred; New York is an acceptable fallback.",
      },
    });
    expect(suggestions.map((s) => s.sourceQuote?.docId)).toEqual([
      "firm-mutual-nda-playbook",
      "firm-mutual-nda-playbook",
      "firm-mutual-nda-playbook",
    ]);
    expect(answerOf(h.events)).toBe(
      "I compared this NDA with Mutual NDA playbook.docx. " +
        "Each point is drafted below; nothing in the document has changed yet.",
    );
    expect(h.logs).toEqual([]);
  });

  it("without a playbook, asks which one to use, listing the Mutual NDA playbook first", async () => {
    const h = await run("nda-review", {
      snapshot: nda,
      answers: { "source-1": { optionId: "firm-mutual-nda-playbook" } },
    });
    const [question] = ofType(h.events, "question");
    expect(question).toMatchObject({ questionId: "source-1", prompt: "Which playbook should I use?", total: 1 });
    // The playbook that has the rules' quotes comes first; the newer MSA playbooks follow, newest first.
    expect(question?.options).toEqual([
      { id: "firm-mutual-nda-playbook", label: "Mutual NDA playbook" },
      { id: "northwind-msa-playbook-buy", label: "Supply MSA playbook (buy-side)" },
      { id: "firm-msa-playbook-sell", label: "Supply MSA playbook (sell-side)" },
    ]);
    expect(suggestionsOf(h)).toHaveLength(3);
  });

  it("with the sell-side MSA playbook, says it doesn't cover the NDA rather than that the NDA matches", async () => {
    const h = await run("nda-review", { snapshot: nda, sourceIds: ["firm-msa-playbook-sell"] });
    expect(suggestionsOf(h)).toEqual([]);
    expect(answerOf(h.events)).toBe(
      "Supply MSA playbook (sell-side).docx doesn't cover what this agent checks. " +
        "Attach the right NDA playbook from the Library and run again.",
    );
    expect(h.events.at(-1)).toEqual({
      type: "run.completed",
      stats: { toolCalls: 0, citations: 0, edits: 0, findings: 0 },
    });
  });
});

describe("Document Review", () => {
  it("on the Northwind MSA, defines “Parties”, flags a gap and drafts a notices clause without asking", async () => {
    const h = await run("document-review", { snapshot: msa });
    expect(ofType(h.events, "question")).toEqual([]);
    expect(doneStepLabels(h.events)).toEqual([
      "Read the whole document · 33 paragraphs",
      "Checked defined terms and cross-references",
      "Checked for missing clauses",
    ]);
    expect(summariesOf(h)).toEqual([
      ["Define “Parties”", "edit", "nw-02"],
      ["“Confidential information” isn't defined", "flag", "nw-22"],
      ["Add a notices clause", "insertParagraph", "nw-30"],
    ]);
    const suggestions = suggestionsOf(h);
    const [parties, confidential, notices] = suggestions;
    expect(parties).toMatchObject({ risk: "low", riskTags: [] });
    expect(appliedText(parties)).toMatch(/Supplier and Customer are each a “Party” and together the “Parties”\.$/u);
    expect(confidential?.quote).toBe("non-public business information");
    expect(notices).toMatchObject({
      risk: "low",
      riskTags: [],
      baseText: msaText("nw-30"),
      ops: [],
      paragraph: {
        position: "after",
        text:
          "Notices under this Agreement must be in writing and are effective when delivered to the address a Party " +
          "designates for notices.",
      },
    });
    expect(msaText("nw-30").startsWith(notices?.quote ?? "-")).toBe(true);
    expect(suggestions.some((s) => s.sourceQuote !== undefined)).toBe(false);
    expect(answerOf(h.events)).toBe(
      "I checked the defined terms, the cross-references and the usual clauses. " +
        "Each point is drafted below; nothing in the document has changed yet.",
    );
    expect(h.logs).toEqual([]);
  });

  it("on the NDA finds nothing", async () => {
    const h = await run("document-review", { snapshot: nda });
    expect(ofType(h.events, "question")).toEqual([]);
    expect(suggestionsOf(h)).toEqual([]);
    expect(answerOf(h.events)).toBe("I didn't find inconsistencies, missing terms or defined-term problems.");
    expect(h.events.at(-1)).toEqual({
      type: "run.completed",
      stats: { toolCalls: 0, citations: 0, edits: 0, findings: 0 },
    });
  });
});

describe("Clause Benchmarking", () => {
  it("asks for the clause bank and the side in one round", async () => {
    const h = await benchmark("firm-clause-bank-2026", { optionId: "customer" });
    expect(ofType(h.events, "question")).toEqual([
      {
        type: "question",
        questionId: "source-1",
        index: 1,
        total: 2,
        prompt: "Which clause bank should I use?",
        options: [
          { id: "firm-clause-bank-2026", label: "Clause bank (2026)" },
          { id: "firm-clause-bank-2022", label: "Clause bank (2022, superseded)" },
        ],
        allowFreeText: false,
      },
      {
        type: "question",
        questionId: "side",
        index: 2,
        total: 2,
        prompt: "Which side does the firm act for?",
        options: [
          { id: "customer", label: "The customer (buyer)" },
          { id: "supplier", label: "The supplier (seller)" },
        ],
        allowFreeText: false,
      },
    ]);
    expect(doneStepLabels(h.events)).toEqual([
      "Asking 2 clarifying questions",
      "Using Clause bank 2026.docx",
      "Read the whole document · 33 paragraphs",
      "Compared with Clause bank 2026.docx",
    ]);
  });

  it("for the customer, raises the cap, carves out the exclusion, adds termination and removes interest", async () => {
    const h = await benchmark("firm-clause-bank-2026", { optionId: "customer" });
    expect(summariesOf(h)).toEqual([
      ["Cap liability at 12 months' fees (variant A)", "edit", "nw-liability"],
      ["Carve confidentiality and indemnity out of the exclusion", "edit", "nw-27"],
      ["Add termination for convenience", "insertParagraph", "nw-renewal"],
      ["Remove late-payment interest", "deleteParagraph", "nw-18"],
    ]);
    const suggestions = suggestionsOf(h);
    const [cap, carveOut, termination, interest] = suggestions;
    // "ninety (90)" in the new clause is backed by the clause bank's quote.
    expect(suggestions.map((s) => s.risk)).toEqual(["low", "low", "low", "high"]);
    expect(appliedText(cap)).toMatch(/ the fees paid in the twelve \(12\) months preceding the claim\.$/u);
    expect(appliedText(carveOut)).toBe(
      "Neither Party is liable for indirect, incidental or consequential damages or for lost profits, even if " +
        "advised of their possibility, except for breaches of confidentiality or of either Party’s " +
        "indemnification obligations.",
    );
    expect(termination).toMatchObject({
      baseText: msaText("nw-renewal"),
      paragraph: {
        position: "after",
        text:
          "Either Party may terminate this Agreement for convenience on ninety (90) days’ written notice to the " +
          "other Party.",
      },
      sourceQuote: { quote: "Termination for convenience: either Party on ninety (90) days’ written notice." },
    });
    expect(interest).toMatchObject({
      riskTags: ["deletion"],
      quote: msaText("nw-18"),
      baseText: msaText("nw-18"),
      ops: [],
      sourceQuote: { quote: "Late payment interest: none on the customer side." },
    });
    expect(suggestions.map((s) => s.sourceQuote?.docId)).toEqual([
      "firm-clause-bank-2026",
      "firm-clause-bank-2026",
      "firm-clause-bank-2026",
      "firm-clause-bank-2026",
    ]);
    expect(answerOf(h.events)).toBe(
      "I benchmarked the key clauses against Clause bank 2026.docx. " +
        "Each point is drafted below; nothing in the document has changed yet.",
    );
    expect(h.logs).toEqual([]);
  });

  it("for the supplier, flags the cap as variant B instead", async () => {
    const h = await benchmark("firm-clause-bank-2026", { optionId: "supplier" });
    expect(summariesOf(h)).toEqual([
      ["Liability cap matches variant B", "flag", "nw-liability"],
      ["Carve confidentiality and indemnity out of the exclusion", "edit", "nw-27"],
      ["Add termination for convenience", "insertParagraph", "nw-renewal"],
    ]);
    expect(suggestionsOf(h)[0]).toMatchObject({
      quote: "fees paid in the six (6) months",
      sourceQuote: { quote: "Variant B (supplier side): fees paid in the six (6) months preceding the claim." },
    });
  });

  it("skipping the side question leaves out the side's liability cap and late-payment interest", async () => {
    // Counsel never answers for the lawyer: no side, so no side's rule runs.
    const h = await benchmark("firm-clause-bank-2026", { skipped: true });
    expect(summariesOf(h)).toEqual([
      ["Carve confidentiality and indemnity out of the exclusion", "edit", "nw-27"],
      ["Add termination for convenience", "insertParagraph", "nw-renewal"],
    ]);
  });

  it("with the 2022 clause bank, keeps only what it backs", async () => {
    const h = await benchmark("firm-clause-bank-2022", { optionId: "supplier" });
    expect(summariesOf(h)).toEqual([["Liability cap matches variant B", "flag", "nw-liability"]]);
    expect(suggestionsOf(h)[0]?.sourceQuote?.docId).toBe("firm-clause-bank-2022");
    // The 2022 clause bank has no carve-out from the exclusion and no termination for convenience.
    expect(h.logs.map((entry) => entry.details)).toEqual([
      { runId: "run-1", ruleId: "consequential-carve-out", reason: "source_quote_not_found" },
      { runId: "run-1", ruleId: "termination-for-convenience", reason: "source_quote_not_found" },
    ]);
    // One finding: the answer counts nothing, so it never reads "1 clauses".
    expect(answerOf(h.events)).toBe(
      "I benchmarked the key clauses against Clause bank 2022.docx. " +
        "Each point is drafted below; nothing in the document has changed yet.",
    );
  });

  it("with the 2022 clause bank for the customer, says the bank doesn't cover the clauses", async () => {
    const h = await benchmark("firm-clause-bank-2022", { optionId: "customer" });
    expect(suggestionsOf(h)).toEqual([]);
    // The paragraph rules' dropped quotes count toward the answer as the others' do.
    expect(h.logs.map((entry) => entry.details.ruleId)).toEqual([
      "liability-cap-customer",
      "consequential-carve-out",
      "termination-for-convenience",
      "late-payment-interest",
    ]);
    expect(answerOf(h.events)).toBe(
      "Clause bank 2022.docx doesn't cover what this agent checks. " +
        "Attach the right clause bank from the Library and run again.",
    );
  });
});

describe("Key Terms Summary", () => {
  it("cites seven terms in the MSA", async () => {
    const h = await run("key-terms-summary", { snapshot: msa });
    expect(ofType(h.events, "question")).toEqual([]);
    expect(ofType(h.events, "citation").map(({ pid, quote }) => [pid, quote])).toEqual([
      ["nw-02", "January 4, 2027"],
      ["nw-13", "three (3) years"],
      ["nw-renewal", "renews automatically for successive one-year periods"],
      ["nw-16", "a monthly fee of $40,000"],
      ["nw-payment", "within thirty (30) days of receipt"],
      ["nw-liability", "the fees paid in the six (6) months preceding the claim"],
      ["nw-29", "the State of New York"],
    ]);
    expect(answerOf(h.events)).toBe(
      [
        "Here are the key terms, each cited to its paragraph:",
        "- Effective date: January 4, 2027",
        "- Term: three (3) years",
        "- Renewal: renews automatically for successive one-year periods",
        "- Fees: a monthly fee of $40,000",
        "- Payment: within thirty (30) days of receipt",
        "- Liability cap: the fees paid in the six (6) months preceding the claim",
        "- Governing law: the State of New York",
      ].join("\n"),
    );
    expect(suggestionsOf(h)).toEqual([]);
    expect(h.events.at(-1)).toEqual({
      type: "run.completed",
      stats: { toolCalls: 0, citations: 7, edits: 0, findings: 0 },
    });
  });

  it("cites four terms in the NDA", async () => {
    const h = await run("key-terms-summary", { snapshot: nda });
    expect(ofType(h.events, "citation").map(({ pid, quote }) => [pid, quote])).toEqual([
      ["nda-02", "March 3, 2026"],
      ["nda-15", "two (2) years"],
      ["nda-16", "survive for three (3) years"],
      ["nda-26", "the State of New York"],
    ]);
    expect(answerOf(h.events)).toBe(
      [
        "Here are the key terms, each cited to its paragraph:",
        "- Effective date: March 3, 2026",
        "- Term: two (2) years",
        "- Survival: survive for three (3) years",
        "- Governing law: the State of New York",
      ].join("\n"),
    );
  });
});
