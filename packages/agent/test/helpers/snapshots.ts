import type { HostInfo, SnapshotParagraph, StartRunRequest, WordSnapshot } from "@counsel/shared";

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

export function startRequest(overrides: Partial<StartRunRequest> = {}): StartRunRequest {
  return { prompt: "What are the payment terms?", sourceIds: [], snapshot: northwindLike, host, ...overrides };
}
