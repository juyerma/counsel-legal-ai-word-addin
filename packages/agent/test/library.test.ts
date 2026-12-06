import fs from "node:fs";
import path from "node:path";
import { fileURLToPath } from "node:url";
import { afterEach, beforeEach, describe, expect, it } from "vitest";
import { packageDir } from "../src/config";
import { loadLibrary } from "../src/library/library";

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

describe("loadLibrary", () => {
  it("library finds the Northwind term sheet by id and by type", () => {
    const library = loadLibrary(path.join(packageDir, "library"));
    expect(library.get("northwind-term-sheet-v3")?.fileName).toBe("Term Sheet v3.pdf");
    expect(library.firstOfType("northwind", "termSheet")?.id).toBe("northwind-term-sheet-v3");
    expect(library.matter("northwind")?.name).toBe("Northwind · Supply MSA");
    expect(library.get("northwind-term-sheet-v3")?.text).toContain("Payment terms: Net 45 from receipt of invoice.");
    expect(library.get("northwind-term-sheet-v3")).toMatchObject({
      title: "Term Sheet v3",
      matter: "northwind",
      type: "termSheet",
    });
    expect(library.get("northwind-term-sheet-v3")?.text).not.toContain("fileName:");
    expect(library.get("northwind-term-sheet-v3")?.text).not.toMatch(/renew/i);
    expect(library.firstOfType("northwind", "playbook")).toBeUndefined();
    expect(library.get("unknown")).toBeUndefined();
    expect(library.matter("unknown")).toBeUndefined();
  });

  it("firstOfType picks the matter's first document of that type by file name", () => {
    writeDoc("acme/b-sheet.md", doc("sheet-b"));
    writeDoc("acme/a-sheet.md", doc("sheet-a"));
    writeDoc("acme/0-playbook.md", doc("playbook", "playbook"));
    expect(loadLibrary(tmp).firstOfType("acme", "termSheet")?.id).toBe("sheet-a");
  });

  it("a document without front matter fails with its file name", () => {
    fs.writeFileSync(path.join(tmp, "acme", "plain.md"), "Just text.\n");
    expect(() => loadLibrary(tmp)).toThrow(/plain\.md/);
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
