// Writes the sample .docx files from the gateway's fake fixtures, so Word and FakeWordHost open the same paragraphs:
// a Title-styled title, sections numbered by a real multilevel list ("%1." and "%1.%2", so Word's listString matches
// the fixture's) and the signature block as a table.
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
  Tab,
  Table,
  TableCell,
  TableRow,
  TextRun,
  WidthType,
} from "docx";

const root = join(dirname(fileURLToPath(import.meta.url)), "..");
const fixtures = join(root, "packages/office-gateway/src/fake/fixtures");
const SECTIONS = "sections";

/**
 * `tableColumns`: the signature table's cells per row; its paragraphs fill it row by row, as Word lists them.
 * `endsInTable`: the fixture ends inside its table. Word always ends a body with a paragraph, so the .docx gets an
 * empty one after the table that the fixture doesn't have; agents ignore empty paragraphs. Only the NDA allows it;
 * Northwind keeps the check, so its .docx has exactly the fixture's paragraphs.
 */
const SAMPLES = [
  {
    fixture: "northwind-msa.json",
    out: "test-docs/northwind-supply-msa.docx",
    tableColumns: 1,
    endsInTable: false,
  },
  {
    fixture: "mutual-nda.json",
    out: "test-docs/harbor-lane-nda.docx",
    tableColumns: 2,
    endsInTable: true,
  },
];

/** Fails unless Word's numbering ("%1." then "%1.%2", restarting under each section) gives the fixture's listStrings. */
function checkNumbering(paragraphs, { endsInTable }) {
  const counters = [0, 0];
  for (const p of paragraphs) {
    if (p.listLevel === undefined) continue;
    if (p.listLevel > 1) throw new Error(`${p.pid}: only list levels 0 and 1 are numbered`);
    counters[p.listLevel] += 1;
    if (p.listLevel === 0) counters[1] = 0;
    const expected = p.listLevel === 0 ? `${counters[0]}.` : `${counters[0]}.${counters[1]}`;
    if (p.listString !== expected) throw new Error(`${p.pid}: listString is ${p.listString}, Word numbers it ${expected}`);
  }
  if (!endsInTable && (paragraphs.at(-1)?.tableNesting ?? 0) > 0) {
    throw new Error("the last paragraph can't be in a table");
  }
}

/** A run of `text` whose tab characters are Word tabs, not literal "\t" text. */
function textRun(text, options = {}) {
  const children = text.split("\t").flatMap((part, i) => [...(i > 0 ? [new Tab()] : []), ...(part ? [part] : [])]);
  return new TextRun({ ...options, children });
}

function toParagraph(p) {
  if (p.styleBuiltIn === "Title") return new Paragraph({ heading: HeadingLevel.TITLE, children: [textRun(p.text)] });
  if (p.styleBuiltIn !== undefined) throw new Error(`${p.pid}: style ${p.styleBuiltIn} isn't supported`);
  if (p.listLevel === undefined) return new Paragraph({ children: [textRun(p.text)] });
  // Normal rather than docx's implicit List Paragraph, so Word reports the fixture's (absent) style.
  return new Paragraph({
    style: "Normal",
    numbering: { reference: SECTIONS, level: p.listLevel },
    children: [textRun(p.text, { bold: p.listLevel === 0 })],
  });
}

function toBody(paragraphs, { tableColumns, endsInTable }) {
  const body = [];
  let cells = [];
  const endTable = () => {
    if (cells.length === 0) return;
    if (cells.length % tableColumns !== 0) {
      throw new Error(`${cells.length} table cells don't fill rows of ${tableColumns}`);
    }
    const rows = [];
    for (let i = 0; i < cells.length; i += tableColumns) {
      rows.push(new TableRow({ children: cells.slice(i, i + tableColumns) }));
    }
    body.push(new Table({ width: { size: 100, type: WidthType.PERCENTAGE }, rows }));
    cells = [];
  };
  for (const p of paragraphs) {
    if ((p.tableNesting ?? 0) > 0) {
      cells.push(new TableCell({ children: [new Paragraph({ children: [textRun(p.text)] })] }));
    } else {
      endTable();
      body.push(toParagraph(p));
    }
  }
  endTable();
  // The body's last paragraph, which Word would otherwise add itself.
  if (endsInTable) body.push(new Paragraph({}));
  return body;
}

function toDocument(paragraphs, sample) {
  return new Document({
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
    sections: [{ children: toBody(paragraphs, sample) }],
  });
}

for (const sample of SAMPLES) {
  const { paragraphs } = JSON.parse(await readFile(join(fixtures, sample.fixture), "utf8"));
  checkNumbering(paragraphs, sample);
  const outPath = join(root, sample.out);
  await mkdir(dirname(outPath), { recursive: true });
  await writeFile(outPath, await Packer.toBuffer(toDocument(paragraphs, sample)));
  process.stdout.write(`Wrote ${relative(root, outPath)} (${paragraphs.length} paragraphs)\n`);
}
