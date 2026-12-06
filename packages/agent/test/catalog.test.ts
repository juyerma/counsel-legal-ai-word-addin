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
  "  answer: Found {count}.",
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
    expect(catalog.list().map((a) => a.id)).toEqual(["term-sheet-conformer"]);
    expect(catalog.list()[0]).not.toHaveProperty("mock");
    expect(catalog.get("term-sheet-conformer")?.starterPrompt).toBe(
      "Conform this document to the attached term sheet.",
    );
    expect(catalog.get("term-sheet-conformer")?.needs).toEqual([
      { kind: "source", label: "A term sheet or deal email", required: true },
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

  it("a duplicate agent id fails with both file names", () => {
    write("one.yaml", agentYaml("same"));
    write("two.yaml", agentYaml("same"));
    expect(() => loadAgentCatalog(tmp)).toThrow(/one\.yaml.*two\.yaml|two\.yaml.*one\.yaml/);
  });
});
