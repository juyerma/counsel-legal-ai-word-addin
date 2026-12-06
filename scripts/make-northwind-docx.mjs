// Writes test-docs/northwind-supply-msa.docx from the Northwind fake fixture, so Word and FakeWordHost open the
// same paragraphs: a Title-styled title, sections numbered by a real multilevel list ("%1." and "%1.%2", so Word's
// listString matches the fixture's) and the signature block as a one-row table.
import { mkdir, readFile, writeFile } from "node:fs/promises";
import { dirname, join, relative } from "node:path";
import process from "node:process";
import { fileURLToPath } from "node:url";
import {
  AlignmentType,
  Document,
  HeadingLevel,
  LevelFormat,
  Packer,
  Paragraph,
  Table,
  TableCell,
  TableRow,
  TextRun,
  WidthType,
} from "docx";

const root = join(dirname(fileURLToPath(import.meta.url)), "..");
const fixturePath = join(root, "packages/office-gateway/src/fake/fixtures/northwind-msa.json");
const outPath = join(root, "test-docs/northwind-supply-msa.docx");
const SECTIONS = "msa-sections";

/** Fails unless Word's numbering ("%1." then "%1.%2", restarting under each section) gives the fixture's listStrings. */
function checkNumbering(paragraphs) {
  const counters = [0, 0];
  for (const p of paragraphs) {
    if (p.listLevel === undefined) continue;
    if (p.listLevel > 1) throw new Error(`${p.pid}: only list levels 0 and 1 are numbered`);
    counters[p.listLevel] += 1;
    if (p.listLevel === 0) counters[1] = 0;
    const expected = p.listLevel === 0 ? `${counters[0]}.` : `${counters[0]}.${counters[1]}`;
    if (p.listString !== expected) throw new Error(`${p.pid}: listString is ${p.listString}, Word numbers it ${expected}`);
  }
  // Word ends a body with a paragraph; after a final table it would add one the fixture doesn't have.
  if ((paragraphs.at(-1)?.tableNesting ?? 0) > 0) throw new Error("the last paragraph can't be in a table");
}

function toParagraph(p) {
  if (p.styleBuiltIn === "Title") return new Paragraph({ text: p.text, heading: HeadingLevel.TITLE });
  if (p.styleBuiltIn !== undefined) throw new Error(`${p.pid}: style ${p.styleBuiltIn} isn't supported`);
  if (p.listLevel === undefined) return new Paragraph({ text: p.text });
  // Normal rather than docx's implicit List Paragraph, so Word reports the fixture's (absent) style.
  return new Paragraph({
    style: "Normal",
    numbering: { reference: SECTIONS, level: p.listLevel },
    children: [new TextRun({ text: p.text, bold: p.listLevel === 0 })],
  });
}

function toBody(paragraphs) {
  const body = [];
  let cells = [];
  const endTable = () => {
    if (cells.length === 0) return;
    body.push(new Table({ width: { size: 100, type: WidthType.PERCENTAGE }, rows: [new TableRow({ children: cells })] }));
    cells = [];
  };
  for (const p of paragraphs) {
    if ((p.tableNesting ?? 0) > 0) {
      cells.push(new TableCell({ children: [new Paragraph({ text: p.text })] }));
    } else {
      endTable();
      body.push(toParagraph(p));
    }
  }
  endTable();
  return body;
}

const { paragraphs } = JSON.parse(await readFile(fixturePath, "utf8"));
checkNumbering(paragraphs);

const doc = new Document({
  creator: "Counsel",
  title: paragraphs[0].text,
  styles: { default: { document: { paragraph: { spacing: { after: 160 } } } } },
  numbering: {
    config: [
      {
        reference: SECTIONS,
        levels: [
          {
            level: 0,
            format: LevelFormat.DECIMAL,
            text: "%1.",
            alignment: AlignmentType.START,
            style: { paragraph: { indent: { left: 432, hanging: 432 } } },
          },
          {
            level: 1,
            format: LevelFormat.DECIMAL,
            text: "%1.%2",
            alignment: AlignmentType.START,
            style: { paragraph: { indent: { left: 1008, hanging: 576 } } },
          },
        ],
      },
    ],
  },
  sections: [{ children: toBody(paragraphs) }],
});

await mkdir(dirname(outPath), { recursive: true });
await writeFile(outPath, await Packer.toBuffer(doc));
process.stdout.write(`Wrote ${relative(root, outPath)} (${paragraphs.length} paragraphs)\n`);
