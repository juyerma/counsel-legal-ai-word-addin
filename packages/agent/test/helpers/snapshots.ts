import fs from "node:fs";
import path from "node:path";
import type { HostInfo, SnapshotParagraph, StartRunRequest, WordSnapshot } from "@counsel/shared";
import { packageDir } from "../../src/config";

export const host: HostInfo = { app: "word", platform: "Mac", build: "16.0", capabilities: { minimumMet: true } };

export function paragraph(
  pid: string,
  ordinal: number,
  text: string,
  extra: Partial<SnapshotParagraph> = {},
): SnapshotParagraph {
  return { pid, ordinal, text, inTable: false, flags: { trackedChanges: false, lockedControl: false }, ...extra };
}

export const snapshotOf = (paragraphs: SnapshotParagraph[], selectedPids: string[] = []): WordSnapshot => ({
  kind: "word",
  paragraphs,
  selectedPids,
});

/** 12 paragraphs of the Northwind Supply MSA fixture, with its pids and exact text; ordinals are renumbered. */
export const northwindLike: WordSnapshot = snapshotOf(
  [
    { pid: "nw-01", text: "Master Supply Agreement", style: "Title" },
    {
      pid: "nw-02",
      text:
        "This Master Supply Agreement (the \u201cAgreement\u201d) is entered into as of January 4, 2027 (the " +
        "\u201cEffective Date\u201d) by and between Northwind Traders, Inc., a Washington corporation " +
        "(\u201cSupplier\u201d), and Fairway Foods LLC, a Delaware limited liability company (\u201cCustomer\u201d). " +
        "Supplier and Customer are each a \u201cParty\u201d.",
    },
    { pid: "nw-12", text: "Term and Renewal", listString: "4.", listLevel: 0 },
    {
      pid: "nw-13",
      text: "This Agreement begins on the Effective Date and continues for an initial term of three (3) years.",
      listString: "4.1",
      listLevel: 1,
    },
    {
      pid: "nw-renewal",
      text:
        "This Agreement renews automatically for successive one-year periods unless either Party gives written " +
        "notice of non-renewal at least sixty (60) days before the end of the then-current term.",
      listString: "4.2",
      listLevel: 1,
    },
    { pid: "nw-15", text: "Fees and Payment", listString: "5.", listLevel: 0 },
    {
      pid: "nw-16",
      text:
        "Customer shall pay Supplier a monthly fee of $40,000 plus the prices for the Products set out in " +
        "Schedule A. Supplier shall invoice Customer monthly in arrears.",
      listString: "5.1",
      listLevel: 1,
    },
    {
      pid: "nw-payment",
      text: "Customer shall pay each invoice within thirty (30) days of receipt.",
      listString: "5.2",
      listLevel: 1,
    },
    {
      pid: "nw-18",
      text: "Late payments bear interest at one percent (1%) per month or, if less, the highest rate permitted by law.",
      listString: "5.3",
      listLevel: 1,
    },
    { pid: "nw-25", text: "Limitation of Liability", listString: "9.", listLevel: 0 },
    {
      pid: "nw-liability",
      text:
        "Except for breaches of confidentiality, each Party\u2019s total liability under this Agreement shall not " +
        "exceed the fees paid in the six (6) months preceding the claim.",
      listString: "9.1",
      listLevel: 1,
    },
    { pid: "nw-31", text: "IN WITNESS WHEREOF, the Parties have signed this Agreement as of the Effective Date." },
  ].map(({ pid, text, ...extra }, ordinal) => paragraph(pid, ordinal, text, extra)),
);

/** A paragraph of a gateway fixture document, as `packages/office-gateway/src/fake/fixtures/*.json` stores it. */
interface FixtureParagraph {
  pid: string;
  text: string;
  styleBuiltIn?: string;
  listLevel?: number;
  listString?: string;
  tableNesting?: number;
  trackedChanges?: boolean;
  lockedControl?: boolean;
}

const FIXTURES_DIR = path.join(packageDir, "../office-gateway/src/fake/fixtures");
const BUILT_IN_HEADING = /^Heading([1-9])$/u;

/**
 * The gateway fixture document `name` (`northwind-msa`, `mutual-nda`), read from disk and snapshotted as the fake
 * Word document does, with nothing selected.
 */
export function fixtureSnapshot(name: string): WordSnapshot {
  const file = path.join(FIXTURES_DIR, `${name}.json`);
  const { paragraphs } = JSON.parse(fs.readFileSync(file, "utf8")) as { paragraphs: FixtureParagraph[] };
  return snapshotOf(
    paragraphs.map((p, ordinal) => {
      const heading = p.styleBuiltIn === undefined ? undefined : BUILT_IN_HEADING.exec(p.styleBuiltIn)?.[1];
      return paragraph(p.pid, ordinal, p.text, {
        ...(p.styleBuiltIn !== undefined && p.styleBuiltIn !== "Normal" ? { style: p.styleBuiltIn } : {}),
        ...(heading === undefined ? {} : { headingLevel: Number(heading) }),
        ...(p.listLevel === undefined ? {} : { listString: p.listString ?? "", listLevel: p.listLevel }),
        inTable: (p.tableNesting ?? 0) > 0,
        flags: { trackedChanges: p.trackedChanges === true, lockedControl: p.lockedControl === true },
      });
    }),
  );
}

export function startRequest(overrides: Partial<StartRunRequest> = {}): StartRunRequest {
  return { prompt: "What are the payment terms?", sourceIds: [], snapshot: northwindLike, host, ...overrides };
}
