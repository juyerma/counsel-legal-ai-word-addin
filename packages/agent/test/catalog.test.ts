import fs from "node:fs";
import path from "node:path";
import { fileURLToPath } from "node:url";
import { afterEach, beforeEach, describe, expect, it } from "vitest";
import { loadAgentCatalog } from "../src/catalog/agentCatalog";
import { packageDir } from "../src/config";

const testDir = path.dirname(fileURLToPath(import.meta.url));

let tmp: string;

beforeEach(() => {
  tmp = fs.mkdtempSync(path.join(testDir, ".tmp-catalog-"));
});

afterEach(() => {
  fs.rmSync(tmp, { recursive: true, force: true });
});

function agentYaml(id: string, extra: string[] = []): string {
  return [
    `id: ${id}`,
    "name: Test Agent",
    "category: Testing",
    "description: A test agent",
    "about: Used by the catalog tests.",
    "hosts: [word]",
    "produces: [answer]",
    "needs: []",
    "starterPrompt: Test this.",
    "instructions: [Do the thing.]",
    ...extra,
    "",
  ].join("\n");
}

const mockBlock = (rule: string[]): string[] => [
  "mock:",
  "  steps: [Read the document]",
  "  answer: Found some.",
  "  noFindings: Nothing found.",
  "  rules:",
  ...rule.map((line) => `    ${line}`),
];

function write(name: string, text: string): void {
  fs.writeFileSync(path.join(tmp, name), text);
}

describe("loadAgentCatalog", () => {
  it("loads the shipped catalog", () => {
    const catalog = loadAgentCatalog(path.join(packageDir, "agents"));
    expect(catalog.list().map((a) => a.id)).toEqual([
      "clause-benchmarking",
      "document-review",
      "key-terms-summary",
      "nda-review",
      "term-sheet-conformer",
    ]);
    for (const agent of catalog.list()) expect(agent).not.toHaveProperty("mock");
    expect(catalog.get("term-sheet-conformer")?.starterPrompt).toBe(
      "Conform this document to the attached term sheet.",
    );
    expect(catalog.get("term-sheet-conformer")?.needs).toEqual([
      {
        kind: "source",
        label: "A term sheet",
        required: true,
        docType: "termSheet",
        question: "Which term sheet should I use?",
      },
    ]);
    expect(catalog.get("unknown")).toBeUndefined();
  });

  it("lists agents in file-name order without their mock scripts", () => {
    write("b.yaml", agentYaml("alpha"));
    const rule = ["- id: r1", "  title: A rule", "  match: 'within (thirty) days'", "  replace: forty-five"];
    write("a.yaml", agentYaml("zeta", mockBlock([...rule, "  rationale: Because."])));
    write("notes.txt", "not an agent");
    const catalog = loadAgentCatalog(tmp);
    expect(catalog.list().map((a) => a.id)).toEqual(["zeta", "alpha"]);
    expect(catalog.list()[0]).not.toHaveProperty("mock");
    expect(catalog.get("zeta")?.mock?.rules).toEqual([
      {
        id: "r1",
        kind: "edit",
        title: "A rule",
        match: "within (thirty) days",
        replace: "forty-five",
        rationale: "Because.",
      },
    ]);
  });

  it("loads questions and terms, with rules, questions and terms optional", () => {
    write(
      "asks.yaml",
      agentYaml("asks", [
        "mock:",
        "  steps: [Read the document]",
        '  answer: "Terms:\\n{terms}"',
        "  noFindings: Nothing found.",
        "  needsSource: Attach a playbook first.",
        "  questions:",
        "    - id: side",
        "      prompt: Which side?",
        "      options: [{ id: buyer, label: The buyer }, { id: seller, label: The seller }]",
        "  terms:",
        "    - { id: fees, label: Fees, match: '(a monthly fee of \\$[\\d,]+)' }",
      ]),
    );
    write("bare.yaml", agentYaml("bare", ["mock:", "  steps: [Read]", "  answer: Found.", "  noFindings: Nothing."]));
    const catalog = loadAgentCatalog(tmp);
    expect(catalog.get("asks")?.mock).toEqual({
      steps: ["Read the document"],
      answer: "Terms:\n{terms}",
      noFindings: "Nothing found.",
      needsSource: "Attach a playbook first.",
      questions: [
        {
          id: "side",
          prompt: "Which side?",
          allowFreeText: false,
          options: [
            { id: "buyer", label: "The buyer" },
            { id: "seller", label: "The seller" },
          ],
        },
      ],
      rules: [],
      terms: [{ id: "fees", label: "Fees", match: "(a monthly fee of \\$[\\d,]+)" }],
    });
    expect(catalog.get("bare")?.mock).toMatchObject({ rules: [], questions: [], terms: [] });
  });

  const sideQuestion = [
    "  questions:",
    "    - id: side",
    "      prompt: Which side?",
    "      options: [{ id: buyer, label: The buyer }, { id: seller, label: The seller }]",
  ];
  const gatedFlag = (when: string): string[] => [
    "  rules:",
    "    - id: r1",
    "      kind: flag",
    "      title: A rule",
    "      match: x",
    "      rationale: Because.",
    `      when: ${when}`,
  ];
  const term = (id: string, match: string): string => `    - { id: ${id}, label: A term, match: '${match}' }`;

  it.each([
    [
      "a when naming an unknown question",
      [...sideQuestion, ...gatedFlag("{ question: sides, options: [buyer] }")],
      /unknown question "sides"/,
    ],
    [
      "a when naming an unknown option",
      [...sideQuestion, ...gatedFlag("{ question: side, options: [buyer, broker] }")],
      /no option "broker"/,
    ],
    // Counsel never answers for the lawyer, so a skipped question has no default.
    ["a question with a default", [...sideQuestion, "      default: buyer"], /Unrecognized key: "default"/],
    ["a duplicate question id", [...sideQuestion, ...sideQuestion.slice(1)], /Duplicate question id "side"/],
    [
      "a question id starting with source-",
      sideQuestion.map((line) => line.replace("id: side", "id: source-1")),
      /reserved for source questions/,
    ],
    ["a duplicate term id", ["  terms:", term("t", "a"), term("t", "b")], /Duplicate term id "t"/],
    ["an invalid term regex", ["  terms:", term("t", "(")], /Unterminated group\s+→ at mock\.terms\[0\]\.match/],
  ])("%s fails loading with the file name", (_name, lines, message) => {
    write(
      "bad.yaml",
      agentYaml("bad", ["mock:", "  steps: [Read]", "  answer: Found.", "  noFindings: Nothing.", ...lines]),
    );
    expect(() => loadAgentCatalog(tmp)).toThrow(/bad\.yaml/);
    expect(() => loadAgentCatalog(tmp)).toThrow(message);
  });

  it("a malformed agent file fails with its name", () => {
    write("broken.yaml", "name: [\n");
    expect(() => loadAgentCatalog(tmp)).toThrow(/broken\.yaml/);
  });

  it("an agent file without `needs` fails with its name", () => {
    write("no-needs.yaml", agentYaml("no-needs").replace("needs: []\n", ""));
    expect(() => loadAgentCatalog(tmp)).toThrow(/no-needs\.yaml/);
  });

  it("an invalid rule regex fails with the file name", () => {
    const rule = ["- id: r1", "  kind: flag", "  title: A rule", "  match: '('", "  rationale: Because."];
    write("bad-regex.yaml", agentYaml("bad-regex", mockBlock(rule)));
    expect(() => loadAgentCatalog(tmp)).toThrow(/bad-regex\.yaml/);
  });

  it("an edit rule without `replace` fails with the file name", () => {
    const rule = ["- id: r1", "  title: A rule", "  match: x", "  rationale: Because."];
    write("no-replace.yaml", agentYaml("no-replace", mockBlock(rule)));
    expect(() => loadAgentCatalog(tmp)).toThrow(/no-replace\.yaml/);
  });

  it("loads paragraph rules", () => {
    const insert = ["- id: add", "  kind: insertParagraph", "  title: Add a clause", "  match: '^(General)$'"];
    const remove = ["- id: cut", "  kind: deleteParagraph", "  title: Cut a clause", "  match: '^(Late payments)'"];
    const rules = [...insert, "  text: A new clause.", "  rationale: Because.", ...remove, "  rationale: Because."];
    write("paragraphs.yaml", agentYaml("paragraphs", mockBlock(rules)));
    expect(loadAgentCatalog(tmp).get("paragraphs")?.mock?.rules).toEqual([
      {
        id: "add",
        kind: "insertParagraph",
        title: "Add a clause",
        match: "^(General)$",
        text: "A new clause.",
        rationale: "Because.",
      },
      { id: "cut", kind: "deleteParagraph", title: "Cut a clause", match: "^(Late payments)", rationale: "Because." },
    ]);
    const before = [...insert, "  text: A new clause.", "  position: before", "  rationale: Because."];
    write("paragraphs.yaml", agentYaml("paragraphs", mockBlock(before)));
    expect(loadAgentCatalog(tmp).get("paragraphs")?.mock?.rules[0]).toMatchObject({ position: "before" });
  });

  it.each([
    ["an insert rule without `text`", ["  kind: insertParagraph"], /An insertParagraph rule needs `text`/],
    ["`text` on an edit rule", ["  replace: y", "  text: A."], /Only an insertParagraph rule takes `text`/],
    ["`text` on a delete rule", ["  kind: deleteParagraph", "  text: A."], /Only an insertParagraph rule takes `text`/],
    [
      "`position` on a flag rule",
      ["  kind: flag", "  position: after"],
      /Only an insertParagraph rule takes `position`/,
    ],
    [
      "`replace` on an insert rule",
      ["  kind: insertParagraph", "  text: A.", "  replace: y"],
      /Only an edit rule takes `replace`/,
    ],
    ["`replace` on a flag rule", ["  kind: flag", "  replace: y"], /Only an edit rule takes `replace`/],
  ])("%s fails loading with the file name", (_name, lines, message) => {
    const rule = ["- id: r1", "  title: A rule", "  match: x", "  rationale: Because.", ...lines];
    write("bad-rule.yaml", agentYaml("bad-rule", mockBlock(rule)));
    expect(() => loadAgentCatalog(tmp)).toThrow(/bad-rule\.yaml/);
    expect(() => loadAgentCatalog(tmp)).toThrow(message);
  });

  it("a duplicate agent id fails with both file names", () => {
    write("one.yaml", agentYaml("same"));
    write("two.yaml", agentYaml("same"));
    expect(() => loadAgentCatalog(tmp)).toThrow(/one\.yaml.*two\.yaml|two\.yaml.*one\.yaml/);
  });
});
