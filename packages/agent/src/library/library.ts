import fs from "node:fs";
import path from "node:path";
import { parse } from "yaml";
import { z } from "zod";

export const LibraryDocumentType = z.enum(["precedent", "playbook", "clauseBank", "termSheet", "other"]);
export type LibraryDocumentType = z.infer<typeof LibraryDocumentType>;

export interface LibraryDocument {
  id: string;
  title: string;
  fileName: string;
  matter: string;
  type: LibraryDocumentType;
  /** The Markdown body after the front matter. */
  text: string;
}

export interface Matter {
  id: string;
  name: string;
}

export interface Library {
  get(id: string): LibraryDocument | undefined;
  /** The matter's first document of `type`, in file-name order. */
  firstOfType(matter: string, type: LibraryDocumentType): LibraryDocument | undefined;
  matter(id: string): Matter | undefined;
}

const Matters = z.array(z.strictObject({ id: z.string().min(1), name: z.string().min(1) }));

// Extra keys (e.g. `date`) are allowed and ignored.
const FrontMatter = z.object({
  id: z.string().min(1),
  title: z.string().min(1),
  fileName: z.string().min(1),
  matter: z.string().min(1),
  type: LibraryDocumentType,
});

const FRONT_MATTER = /^---\r?\n([\s\S]*?)\r?\n---[ \t]*(?:\r?\n|$)/;

function parseYaml(text: string, label: string): unknown {
  try {
    return parse(text) as unknown;
  } catch (error) {
    throw new Error(`${label} is not valid YAML: ${(error as Error).message}`, { cause: error });
  }
}

function readMatters(file: string): Map<string, Matter> {
  const result = Matters.safeParse(parseYaml(fs.readFileSync(file, "utf8"), "Library file matters.yaml"));
  if (!result.success) throw new Error(`Library file matters.yaml is invalid:\n${z.prettifyError(result.error)}`);
  const matters = new Map<string, Matter>();
  for (const matter of result.data) {
    if (matters.has(matter.id)) throw new Error(`Library file matters.yaml lists the matter "${matter.id}" twice.`);
    matters.set(matter.id, matter);
  }
  return matters;
}

/** Errors name the file but never quote its body. */
function readDocument(file: string, name: string): LibraryDocument {
  const source = fs.readFileSync(file, "utf8").replace(/^\uFEFF/, "");
  const fence = FRONT_MATTER.exec(source);
  if (fence === null) throw new Error(`Library file ${name} has no front matter.`);
  const result = FrontMatter.safeParse(parseYaml(fence[1] ?? "", `The front matter of library file ${name}`));
  if (!result.success) {
    throw new Error(`The front matter of library file ${name} is invalid:\n${z.prettifyError(result.error)}`);
  }
  const { id, title, fileName, matter, type } = result.data;
  return { id, title, fileName, matter, type, text: source.slice(fence[0].length).trim() };
}

const visible = (entry: fs.Dirent): boolean => !entry.name.startsWith(".");

/** Loads `<dir>/matters.yaml` and the Markdown documents in `<dir>/<matter>/*.md`. */
export function loadLibrary(dir: string): Library {
  const matters = readMatters(path.join(dir, "matters.yaml"));

  const documents = new Map<string, LibraryDocument>();
  const fileOf = new Map<string, string>();
  const folders = fs
    .readdirSync(dir, { withFileTypes: true })
    .filter((entry) => entry.isDirectory() && visible(entry))
    .map((entry) => entry.name)
    .sort();
  for (const folder of folders) {
    const files = fs
      .readdirSync(path.join(dir, folder), { withFileTypes: true })
      .filter((entry) => entry.isFile() && visible(entry) && entry.name.endsWith(".md"))
      .map((entry) => entry.name)
      .sort();
    for (const file of files) {
      const name = `${folder}/${file}`;
      if (!matters.has(folder)) {
        throw new Error(`Library file ${name} is in "${folder}", which matters.yaml doesn't list.`);
      }
      const document = readDocument(path.join(dir, folder, file), name);
      if (document.matter !== folder) {
        throw new Error(`Library file ${name} says its matter is "${document.matter}" but it is in "${folder}".`);
      }
      const previous = fileOf.get(document.id);
      if (previous !== undefined) {
        throw new Error(`Library file ${name} reuses the id "${document.id}" of ${previous}.`);
      }
      documents.set(document.id, document);
      fileOf.set(document.id, name);
    }
  }

  return {
    get: (id) => documents.get(id),
    firstOfType: (matter, type) =>
      [...documents.values()].find((document) => document.matter === matter && document.type === type),
    matter: (id) => matters.get(id),
  };
}
