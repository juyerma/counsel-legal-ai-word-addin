import fs from "node:fs";
import path from "node:path";
import { fileURLToPath } from "node:url";
import { LibrarySnippet } from "@counsel/shared";
import { afterEach, beforeEach, describe, expect, it } from "vitest";
import { packageDir } from "../src/config";
import { loadLibrary, type LibraryDocument } from "../src/library/library";
import { searchDocuments } from "../src/library/search";

const testDir = path.dirname(fileURLToPath(import.meta.url));

let tmp: string;

beforeEach(() => {
  tmp = fs.mkdtempSync(path.join(testDir, ".tmp-library-"));
  fs.writeFileSync(path.join(tmp, "matters.yaml"), '- { id: acme, name: "Acme · Lease" }\n');
  fs.mkdirSync(path.join(tmp, "acme"));
});

afterEach(() => {
  fs.rmSync(tmp, { recursive: true, force: true });
});

function writeDoc(file: string, frontMatter: Record<string, string>, body = "Body text."): void {
  const lines = Object.entries(frontMatter).map(([key, value]) => `${key}: ${value}`);
  fs.writeFileSync(path.join(tmp, file), ["---", ...lines, "---", "", body, ""].join("\n"));
}

const doc = (id: string, type = "termSheet") => ({ id, title: id, fileName: `${id}.pdf`, matter: "acme", type });
const firmDoc = (id: string, type = "clauseBank") => ({ id, title: id, fileName: `${id}.docx`, type });

describe("loadLibrary", () => {
  it("library finds the Northwind term sheet by id and by type", () => {
    const library = loadLibrary(path.join(packageDir, "library"));
    expect(library.get("northwind-term-sheet-v3")?.fileName).toBe("Term Sheet v3.pdf");
    expect(library.ofType("termSheet", "northwind")[0]?.id).toBe("northwind-term-sheet-v3");
    expect(library.matter("northwind")?.name).toBe("Northwind · Supply MSA");
    expect(library.get("northwind-term-sheet-v3")?.text).toContain("Payment terms: Net 45 from receipt of invoice.");
    expect(library.get("northwind-term-sheet-v3")).toMatchObject({
      title: "Term Sheet v3",
      matter: "northwind",
      type: "termSheet",
    });
    expect(library.get("northwind-term-sheet-v3")?.text).not.toContain("fileName:");
    expect(library.get("northwind-term-sheet-v3")?.text).not.toMatch(/renew/i);
    expect(library.ofType("termSheet", "harbor-lane")).toEqual([]);
    expect(library.get("unknown")).toBeUndefined();
    expect(library.matter("unknown")).toBeUndefined();
  });

  it("strips Markdown markers and separates paragraphs with a blank line", () => {
    const body = "# Heading\n\n## The *key* `terms`\n\nA paragraph that\nwraps, with __bold__ words.\n\n\n\n- *Item*";
    writeDoc("acme/marked.md", doc("marked"), body);
    expect(loadLibrary(tmp).get("marked")?.text).toBe(
      "Heading\n\nThe key terms\n\nA paragraph that wraps, with bold words.\n\n- Item",
    );
  });

  it("loads firm-wide documents without a matter", () => {
    fs.mkdirSync(path.join(tmp, "firm"));
    writeDoc("firm/clause-bank.md", { ...firmDoc("clause-bank"), date: '"2026-04-01"' });
    expect(loadLibrary(tmp).get("clause-bank")).toEqual({
      id: "clause-bank",
      title: "clause-bank",
      fileName: "clause-bank.docx",
      type: "clauseBank",
      date: "2026-04-01",
      text: "Body text.",
    });
  });

  it("a firm document that names a matter fails startup naming the file", () => {
    fs.mkdirSync(path.join(tmp, "firm"));
    writeDoc("firm/clause-bank.md", { ...firmDoc("clause-bank"), matter: "acme" });
    expect(() => loadLibrary(tmp)).toThrow(/clause-bank\.md/);
  });

  it("a matter's document that names no matter fails with its file name", () => {
    writeDoc("acme/loose.md", firmDoc("loose"));
    expect(() => loadLibrary(tmp)).toThrow(/loose\.md/);
  });

  it("a document with a malformed date fails with its file name", () => {
    writeDoc("acme/dated.md", { ...doc("dated"), date: '"20 Nov 2026"' });
    expect(() => loadLibrary(tmp)).toThrow(/dated\.md/);
  });

  it("ofType puts the matter's documents first, newest first, then firm-wide ones", () => {
    fs.appendFileSync(path.join(tmp, "matters.yaml"), "- { id: beta, name: Beta }\n");
    fs.mkdirSync(path.join(tmp, "beta"));
    fs.mkdirSync(path.join(tmp, "firm"));
    writeDoc("acme/v2.md", { ...doc("v2"), date: '"2026-10-30"' });
    writeDoc("acme/v3.md", { ...doc("v3"), date: '"2026-11-20"' });
    writeDoc("acme/undated.md", doc("undated"));
    writeDoc("acme/playbook.md", { ...doc("playbook", "playbook"), date: '"2026-12-05"' });
    writeDoc("beta/beta-sheet.md", { ...doc("beta-sheet"), matter: "beta", date: '"2026-11-01"' });
    writeDoc("firm/firm-sheet.md", { ...firmDoc("firm-sheet", "termSheet"), date: '"2026-12-01"' });
    const library = loadLibrary(tmp);
    const ids = (documents: LibraryDocument[]) => documents.map((document) => document.id);
    expect(ids(library.ofType("termSheet", "acme"))).toEqual(["v3", "v2", "undated", "firm-sheet"]);
    expect(ids(library.ofType("termSheet"))).toEqual(["firm-sheet", "v3", "beta-sheet", "v2", "undated"]);
    expect(ids(library.ofType("termSheet", "unknown"))).toEqual(["firm-sheet"]);
  });

  it("a document without front matter fails with its file name", () => {
    fs.writeFileSync(path.join(tmp, "acme", "plain.md"), "Just text.\n");
    expect(() => loadLibrary(tmp)).toThrow(/plain\.md/);
  });

  it("a document id longer than 100 characters, the most a question option takes, fails with its file name", () => {
    writeDoc("acme/longest.md", doc("x".repeat(100)));
    expect(loadLibrary(tmp).get("x".repeat(100))?.fileName).toBe(`${"x".repeat(100)}.pdf`);
    writeDoc("acme/too-long.md", doc("y".repeat(101)));
    expect(() => loadLibrary(tmp)).toThrow(/too-long\.md[\s\S]*at id/);
  });

  it("a document with an unknown type fails with its file name", () => {
    writeDoc("acme/odd.md", doc("odd", "memo"));
    expect(() => loadLibrary(tmp)).toThrow(/odd\.md/);
  });

  it("a document outside its matter's folder fails with its file name", () => {
    fs.appendFileSync(path.join(tmp, "matters.yaml"), "- { id: other, name: Other }\n");
    writeDoc("acme/stray.md", { ...doc("stray"), matter: "other" });
    expect(() => loadLibrary(tmp)).toThrow(/stray\.md/);
  });

  it("a folder for a matter missing from matters.yaml fails with the file name", () => {
    fs.mkdirSync(path.join(tmp, "ghost"));
    writeDoc("ghost/orphan.md", { ...doc("orphan"), matter: "ghost" });
    expect(() => loadLibrary(tmp)).toThrow(/orphan\.md/);
  });

  it("a duplicate document id fails with the file name", () => {
    writeDoc("acme/one.md", doc("same"));
    writeDoc("acme/two.md", doc("same"));
    expect(() => loadLibrary(tmp)).toThrow(/two\.md/);
  });
});

describe("the shipped Library", () => {
  const library = loadLibrary(path.join(packageDir, "library"));
  const ids = (documents: { id: string }[]) => documents.map((document) => document.id);
  const paragraphsOf = (id: string): string[] => library.get(id)?.text.split("\n\n") ?? [];

  const CLAUSE_BANK_2026 = [
    "Variant A (customer side): fees paid in the twelve (12) months preceding the claim.",
    "Variant B (supplier side): fees paid in the six (6) months preceding the claim.",
    "Consequential damages: excluded, except for breaches of confidentiality or indemnification obligations.",
    "Termination for convenience: either Party on ninety (90) days’ written notice.",
    "Late payment interest: none on the customer side.",
  ];
  const QUOTED: Record<string, string[]> = {
    "northwind-term-sheet-v3": [
      "Payment terms: Net 45 from receipt of invoice.",
      "Liability cap: fees paid in the twelve (12) months preceding the claim.",
    ],
    "northwind-term-sheet-v2": [
      "Payment terms: Net 60 from receipt of invoice.",
      "Liability cap: fees paid in the six (6) months preceding the claim.",
      "Monthly fee: $42,500.",
      "Initial term: two (2) years.",
    ],
    "firm-mutual-nda-playbook": [
      "Survival: obligations survive for five (5) years after the agreement ends.",
      "Termination: either Party may end the agreement on thirty (30) days’ written notice.",
      "Governing law: Washington or Delaware preferred; New York is an acceptable fallback.",
    ],
    "firm-clause-bank-2026": CLAUSE_BANK_2026,
    "firm-clause-bank-2022": ["Variant B (supplier side): fees paid in the six (6) months preceding the claim."],
  };

  it("the Library has three matters and fifteen documents", () => {
    expect(library.matters().map((m) => m.id)).toEqual(["northwind", "harbor-lane", "contoso"]);
    expect(library.list()).toHaveLength(15);
    expect(library.list({ matter: "northwind" })).toHaveLength(5);
    expect(library.list({ matter: "harbor-lane" })).toHaveLength(3);
    expect(library.list({ matter: "contoso" })).toHaveLength(2);
    expect(library.list().filter((d) => d.matter === undefined)).toHaveLength(5);
  });

  it("term sheets for Northwind come newest first", () => {
    expect(ids(library.ofType("termSheet", "northwind"))).toEqual(["northwind-term-sheet-v3", "northwind-term-sheet-v2"]);
  });

  it("clause banks are firm-wide, newest first", () => {
    expect(ids(library.ofType("clauseBank"))).toEqual(["firm-clause-bank-2026", "firm-clause-bank-2022"]);
  });

  it("the lines agents quote are in their documents, each as its own paragraph", () => {
    for (const [id, lines] of Object.entries(QUOTED)) {
      for (const line of lines) expect(paragraphsOf(id), `${id}: ${line}`).toContain(line);
    }
    const bank2022 = library.get("firm-clause-bank-2022")?.text ?? "";
    for (const line of CLAUSE_BANK_2026.filter((line) => !line.startsWith("Variant B"))) {
      expect(bank2022).not.toContain(line);
    }
  });

  it("searching 'nda playbook' finds the Mutual NDA playbook first", () => {
    expect(library.search({ q: "nda playbook" })[0]?.id).toBe("firm-mutual-nda-playbook");
  });

  it("no document matches the word the no-match tests use", () => {
    expect(library.search({ q: "zebra" })).toEqual([]);
  });

  it("a straight apostrophe in the query finds the documents' curly ones", () => {
    const found = (q: string) => ids(library.search({ q })).sort();
    expect(found("customer's")).toEqual(["contoso-sow-3", "firm-msa-template-buy", "northwind-term-sheet-v2"]);
    expect(found("firm's playbook")).toEqual([
      "firm-msa-playbook-sell",
      "firm-mutual-nda-playbook",
      "harbor-lane-call-notes",
      "harbor-lane-issues-list",
    ]);
    for (const { snippet } of library.search({ q: "customer's" })) {
      expect(LibrarySnippet.safeParse(snippet).success).toBe(true);
      const marked = snippet.marks.map(([s, e]) => snippet.text.slice(s, e));
      expect(marked.length).toBeGreaterThan(0);
      expect(new Set(marked)).toEqual(new Set(["Customer’s"]));
    }
  });
});

describe("Library list and search", () => {
  beforeEach(() => {
    const matters = '- { id: zulu, name: Zulu }\n- { id: acme, name: "Acme · Lease" }\n';
    fs.writeFileSync(path.join(tmp, "matters.yaml"), matters);
    fs.mkdirSync(path.join(tmp, "zulu"));
    fs.mkdirSync(path.join(tmp, "firm"));
    writeDoc("acme/b.md", { ...doc("acme-beta", "precedent"), title: "Beta lease" }, "The *signed* lease.");
    writeDoc("acme/a.md", { ...doc("acme-alpha", "playbook"), title: "alpha lease" }, "Lease playbook.");
    writeDoc("zulu/z.md", { ...doc("zulu-memo", "other"), matter: "zulu", title: "Zulu memo" }, "A memo.");
    writeDoc("firm/f.md", { ...firmDoc("firm-playbook", "playbook"), title: "Firm lease playbook" }, "Lease terms.");
  });

  const ids = (documents: { id: string }[]) => documents.map((document) => document.id);

  it("matters come in matters.yaml order", () => {
    expect(loadLibrary(tmp).matters()).toEqual([
      { id: "zulu", name: "Zulu" },
      { id: "acme", name: "Acme · Lease" },
    ]);
  });

  it("an empty query lists every document by matter then title, without marks", () => {
    const library = loadLibrary(tmp);
    const order = ["zulu-memo", "acme-alpha", "acme-beta", "firm-playbook"];
    expect(ids(library.list())).toEqual(order);
    const results = library.search({ q: "" });
    expect(ids(results)).toEqual(order);
    expect(results.map((result) => result.snippet)).toEqual([
      { text: "A memo.", marks: [] },
      { text: "Lease playbook.", marks: [] },
      { text: "The signed lease.", marks: [] },
      { text: "Lease terms.", marks: [] },
    ]);
    expect(results[0]).not.toHaveProperty("text");
    expect(ids(library.search({ q: " – !" }))).toEqual(order);
  });

  it("filters by matter and by type", () => {
    const library = loadLibrary(tmp);
    expect(ids(library.list({ matter: "acme" }))).toEqual(["acme-alpha", "acme-beta"]);
    expect(ids(library.list({ type: "playbook" }))).toEqual(["acme-alpha", "firm-playbook"]);
    expect(ids(library.list({ matter: "acme", type: "playbook" }))).toEqual(["acme-alpha"]);
    expect(ids(library.search({ q: "lease", matter: "acme" }))).toEqual(["acme-alpha", "acme-beta"]);
    expect(ids(library.search({ q: "lease", type: "playbook" }))).toEqual(["acme-alpha", "firm-playbook"]);
    expect(ids(library.search({ q: "", matter: "zulu", type: "playbook" }))).toEqual([]);
  });
});

describe("searchDocuments", () => {
  const docs: LibraryDocument[] = [
    {
      id: "pricing-email",
      title: "Pricing email",
      fileName: "RE pricing.msg",
      matter: "acme",
      type: "other",
      text: "We can live with net 45 on the first order.\n\nFrom the second order on, net 45 applies as well.",
    },
    {
      id: "term-sheet",
      title: "Term Sheet (Net terms)",
      fileName: "Term Sheet.pdf",
      matter: "acme",
      type: "termSheet",
      text: "Payment terms: Net 45 from receipt of invoice.\n\nLiability cap: fees paid in the twelve (12) months.",
    },
    {
      id: "playbook",
      title: "Supply playbook",
      fileName: "Supply playbook.docx",
      type: "playbook",
      text: "Limitation of liability: the customer wants a cap of twelve months of fees.",
    },
  ];
  const ids = (q: string) => searchDocuments(docs, { q }).map((result) => result.id);
  const validSnippets = (q: string) =>
    searchDocuments(docs, { q }).every((result) => LibrarySnippet.safeParse(result.snippet).success);

  it("search ranks title matches first and marks every matched word", () => {
    const results = searchDocuments(docs, { q: "net 45" });
    // The email has more matches in its text; "Net" in the title outweighs them.
    expect(results.map((result) => result.id)).toEqual(["term-sheet", "pricing-email"]);
    const { text, marks } = results[0]!.snippet;
    expect(marks.map(([s, e]) => text.slice(s, e).toLowerCase())).toEqual(["net", "45"]);
    const email = results[1]!.snippet;
    expect(email.marks.map(([s, e]) => email.text.slice(s, e))).toEqual(["net", "45", "net", "45"]);
  });

  it("the last query word matches as a prefix", () => {
    expect(ids("liab")).toEqual(["playbook", "term-sheet"]);
    expect(validSnippets("liab")).toBe(true);
    const { text, marks } = searchDocuments(docs, { q: "liab" })[0]!.snippet;
    expect(marks.map(([s, e]) => text.slice(s, e))).toEqual(["liability"]);
    // Only the last word may be a prefix.
    expect(ids("liab cap")).toEqual([]);
    expect(ids("liability ca")).toEqual(["playbook", "term-sheet"]);
  });

  it("punctuation and case in the query are ignored", () => {
    expect(ids("NET-45!")).toEqual(ids("net 45"));
    expect(ids("NET-45!")).toEqual(["term-sheet", "pricing-email"]);
    expect(validSnippets("NET-45!")).toBe(true);
  });

  it("a curly apostrophe in the query finds a straight one in the text", () => {
    const quoted = [{ ...docs[2]!, text: "The customer's cap." }];
    expect(searchDocuments(quoted, { q: "customer’s cap" }).map((result) => result.snippet)).toEqual([
      { text: "The customer's cap.", marks: [[4, 14], [15, 18]] },
    ]);
  });

  it("a query with no match returns no results", () => {
    expect(searchDocuments(docs, { q: "zebra" })).toEqual([]);
    expect(searchDocuments(docs, { q: "net zebra" })).toEqual([]);
  });

  it("a long document's snippet is a window of whole words around the first match", () => {
    const filler = "The parties record the commercial background here. ".repeat(6);
    const text = `${filler}Payment terms: Net 45 from receipt of invoice. ${filler}Net 45 again.`;
    const [result] = searchDocuments([{ ...docs[1]!, text }], { q: "net 45" });
    const snippet = LibrarySnippet.parse(result?.snippet);
    expect(snippet.text.startsWith("…")).toBe(true);
    expect(snippet.text.endsWith("…")).toBe(true);
    const window = snippet.text.slice(1, -1);
    expect(window.length).toBeLessThanOrEqual(160);
    const at = text.indexOf(window);
    expect(at).toBeGreaterThan(0);
    expect(text[at - 1]).toMatch(/[^\p{L}\p{N}]/u);
    expect(text[at + window.length]).toMatch(/[^\p{L}\p{N}]/u);
    expect(window).toContain("Payment terms: Net 45 from receipt of invoice.");
    // The second "Net 45" lies outside the window, so only the first is marked.
    expect(snippet.marks.map(([s, e]) => snippet.text.slice(s, e))).toEqual(["Net", "45"]);
  });

  it("an empty query's snippet is the start of a long text, cut at a word", () => {
    const text = "Word ".repeat(100);
    const [result] = searchDocuments([{ ...docs[0]!, text }], { q: "" });
    expect(result?.snippet).toEqual({ text: `${"Word ".repeat(32).trimEnd()}…`, marks: [] });
  });

  it("limit defaults to 20 and is at most 50", () => {
    const many = Array.from({ length: 60 }, (_, i): LibraryDocument => ({ ...docs[2]!, id: `doc-${i}` }));
    expect(searchDocuments(many, { q: "liability" })).toHaveLength(20);
    expect(searchDocuments(many, { q: "liability", limit: 3 })).toHaveLength(3);
    expect(searchDocuments(many, { q: "", limit: 100 })).toHaveLength(50);
  });
});
