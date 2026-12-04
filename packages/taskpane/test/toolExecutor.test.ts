import { CounselError, createFakeWordDocument, mutualNda } from "@counsel/office-gateway";
import { hashText, type PaneToolName, type ParagraphRead, type ToolCallEvent } from "@counsel/shared";
import { describe, expect, it, vi } from "vitest";
import { createServedTextRegister } from "../src/run/servedTexts";
import { executeTool } from "../src/run/toolExecutor";

const RUN_ID = "run-1";

const toolCall = (name: PaneToolName, args: unknown): ToolCallEvent => ({
  type: "tool.call",
  callId: "call-1",
  name,
  args,
  timeoutMs: 20_000,
});

function setup() {
  const document = createFakeWordDocument(mutualNda);
  const served = createServedTextRegister();
  return { document, served, deps: { document, served, runId: RUN_ID } };
}

function paragraph(pid: string, ordinal: number, text: string): ParagraphRead {
  return { pid, ordinal, text, textHash: hashText(text), kind: "body" };
}

describe("executeTool", () => {
  it("executeTool dispatches read_paragraphs and records served texts", async () => {
    const { document, served, deps } = setup();
    const expected = await document.readParagraphs({ pids: ["nda-02", "nda-gone"] });

    const result = await executeTool(toolCall("read_paragraphs", { pids: ["nda-02", "nda-gone"] }), deps);

    expect(result).toEqual({ callId: "call-1", ok: true, result: expected });
    const read = expected.paragraphs[0] as ParagraphRead;
    expect(served.get(RUN_ID, "nda-02")).toEqual({
      text: read.text,
      hash: read.textHash,
      ordinal: 1,
      servedAt: expect.any(Number) as number,
    });
    expect(served.get(RUN_ID, "nda-gone")).toBeUndefined();
    expect(served.get("run-other", "nda-02")).toBeUndefined();
  });

  it.each([
    ["get_outline", {}, (d: ReturnType<typeof setup>["document"]) => d.getOutline({ maxItems: 200 })],
    [
      "search_document",
      { query: "Confidential", max: 3 },
      (d: ReturnType<typeof setup>["document"]) => d.searchDocument({ query: "Confidential", max: 3 }),
    ],
    ["get_selection", {}, (d: ReturnType<typeof setup>["document"]) => d.getSelection()],
  ] as const)("dispatches %s to the port with parsed args", async (name, args, expectedFrom) => {
    const { document, deps } = setup();
    document.setSelection(["nda-05"]);

    const result = await executeTool(toolCall(name, args), deps);

    expect(result).toEqual({ callId: "call-1", ok: true, result: await expectedFrom(document) });
  });

  it("invalid args → invalid_args without calling the port", async () => {
    const { document, deps } = setup();
    const read = vi.spyOn(document, "readParagraphs");

    const result = await executeTool(toolCall("read_paragraphs", { fromOrdinal: 0, count: 500 }), deps);

    expect(result).toEqual({
      callId: "call-1",
      ok: false,
      error: { code: "invalid_args", message: expect.stringMatching(/\S/) as string },
    });
    expect(read).not.toHaveBeenCalled();
  });

  it("office failure → office_error with message key, not raw text", async () => {
    const { document, deps } = setup();
    vi.spyOn(document, "searchDocument").mockRejectedValue(
      new CounselError({
        kind: "office",
        officeCode: "GeneralException",
        userMessageKey: "office.generic",
        debug: { message: "SECRET clause text from Word" },
      }),
    );

    const result = await executeTool(toolCall("search_document", { query: "term" }), deps);

    expect(result).toEqual({ callId: "call-1", ok: false, error: { code: "office_error", message: "office.generic" } });
    expect(JSON.stringify(result)).not.toContain("SECRET");
  });

  it("a non-Counsel failure → office_error with the generic key, not its message", async () => {
    const { document, deps } = setup();
    vi.spyOn(document, "getOutline").mockRejectedValue(new Error("SECRET raw host message"));

    const result = await executeTool(toolCall("get_outline", {}), deps);

    expect(result).toEqual({ callId: "call-1", ok: false, error: { code: "office_error", message: "office.generic" } });
  });
});

describe("ServedTextRegister", () => {
  it("keeps the latest read per pid, and clear drops only that run", () => {
    const served = createServedTextRegister(() => 42);
    served.record("run-1", paragraph("p1", 0, "old"));
    served.record("run-1", paragraph("p1", 3, "new"));
    served.record("run-2", paragraph("p1", 0, "other run"));

    expect(served.get("run-1", "p1")).toEqual({ text: "new", hash: hashText("new"), ordinal: 3, servedAt: 42 });

    served.clear("run-1");

    expect(served.get("run-1", "p1")).toBeUndefined();
    expect(served.get("run-2", "p1")?.text).toBe("other run");
  });
});
