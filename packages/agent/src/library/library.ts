import fs from "node:fs";
import path from "node:path";
import { LibraryDocSummary, Matter, type LibraryDocumentType, type LibrarySearchResult } from "@counsel/shared";
import { parse } from "yaml";
import { z } from "zod";
import { searchDocuments } from "./search";

/** `text` is the body after the front matter as plain paragraphs, separated by a blank line. */
export type LibraryDocument = LibraryDocSummary & { text: string };

export interface LibraryQuery {
  q: string;
  matter?: string;
  type?: LibraryDocumentType;
  limit?: number;
}

export interface Library {
  get(id: string): LibraryDocument | undefined;
  matter(id: string): Matter | undefined;
  /** In matters.yaml order. */
  matters(): Matter[];
  /** By matter (in matters.yaml order, firm-wide documents last), then title. */
  list(filter?: { matter?: string; type?: LibraryDocumentType }): LibraryDocument[];
  /** The documents of `type`, newest first; with a matter, only its own, followed by the firm-wide ones. */
  ofType(type: LibraryDocumentType, matter?: string): LibraryDocument[];
  search(query: LibraryQuery): LibrarySearchResult[];
}

/** The folder of firm-wide documents, which name no matter. */
const FIRM_FOLDER = "firm";

const Matters = z.array(z.strictObject(Matter.shape));

// Strict, so a misspelt key (say, `Date`) fails startup instead of being dropped.
const FrontMatter = z.strictObject({
  ...LibraryDocSummary.shape,
  id: z.string().min(1),
  matter: z.string().min(1).optional(),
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
  return { ...result.data, text: plainText(source.slice(fence[0].length)) };
}

/**
 * Drops Markdown markers (heading `#`s, `*`, `_`, backticks) and joins wrapped lines, leaving one blank line between
 * paragraphs.
 */
function plainText(body: string): string {
  return body
    .split(/\r?\n(?:[ \t]*\r?\n)+/)
    .map((paragraph) =>
      paragraph
        .split(/\r?\n/)
        .map((line) => line.trim().replace(/^#+(?:\s+|$)/, ""))
        .join(" ")
        .replace(/[*_`]/g, "")
        .trim(),
    )
    .filter((paragraph) => paragraph !== "")
    .join("\n\n");
}

/** Same date: by title. Undated documents come last. */
function newestFirst(a: LibraryDocument, b: LibraryDocument): number {
  const [x, y] = [a.date ?? "", b.date ?? ""];
  if (x === y) return a.title.localeCompare(b.title);
  return x < y ? 1 : -1;
}

const visible = (entry: fs.Dirent): boolean => !entry.name.startsWith(".");

/**
 * Loads `<dir>/matters.yaml`, each matter's Markdown documents in `<dir>/<matter>/*.md` and the firm-wide ones in
 * `<dir>/firm/*.md`.
 */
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
    const firm = folder === FIRM_FOLDER;
    const files = fs
      .readdirSync(path.join(dir, folder), { withFileTypes: true })
      .filter((entry) => entry.isFile() && visible(entry) && entry.name.endsWith(".md"))
      .map((entry) => entry.name)
      .sort();
    for (const file of files) {
      const name = `${folder}/${file}`;
      if (!firm && !matters.has(folder)) {
        throw new Error(`Library file ${name} is in "${folder}", which matters.yaml doesn't list.`);
      }
      const document = readDocument(path.join(dir, folder, file), name);
      if (firm && document.matter !== undefined) {
        throw new Error(`Library file ${name} is firm-wide but says its matter is "${document.matter}".`);
      }
      if (!firm && document.matter === undefined) {
        throw new Error(`Library file ${name} names no matter but it is in "${folder}".`);
      }
      if (!firm && document.matter !== folder) {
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

  const position = new Map([...matters.keys()].map((id, index) => [id, index]));
  const rank = (document: LibraryDocument): number =>
    document.matter === undefined ? position.size : (position.get(document.matter) ?? position.size);
  const sorted = [...documents.values()].sort((a, b) => rank(a) - rank(b) || a.title.localeCompare(b.title));

  return {
    get: (id) => documents.get(id),
    matter: (id) => matters.get(id),
    matters: () => [...matters.values()],
    list: ({ matter, type } = {}) =>
      sorted.filter(
        (document) =>
          (matter === undefined || document.matter === matter) && (type === undefined || document.type === type),
      ),
    ofType: (type, matter) => {
      const ofThatType = sorted.filter((document) => document.type === type);
      if (matter === undefined) return ofThatType.sort(newestFirst);
      return [
        ...ofThatType.filter((document) => document.matter === matter).sort(newestFirst),
        ...ofThatType.filter((document) => document.matter === undefined).sort(newestFirst),
      ];
    },
    search: (query) => searchDocuments(sorted, query),
  };
}
