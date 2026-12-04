import { toCounselError, type WordDocumentPort } from "@counsel/office-gateway";
import { paneToolSchemas, type ToolCallEvent, type ToolResultPayload } from "@counsel/shared";
import type { z } from "zod";
import type { ServedTextRegister } from "./servedTexts";

export type ToolExecutorDeps = { document: WordDocumentPort; served: ServedTextRegister; runId: string };

type ArgsCheck<T> = { ok: true; args: T } | { ok: false; message: string };

function parseArgs<S extends z.ZodType>(schema: S, args: unknown): ArgsCheck<z.output<S>> {
  const parsed = schema.safeParse(args);
  if (parsed.success) return { ok: true, args: parsed.data };
  // Zod's messages name the expected shape, never the received values.
  const message = parsed.error.issues
    .map((issue) => `${issue.path.length > 0 ? issue.path.join(".") : "args"}: ${issue.message}`)
    .join("; ");
  return { ok: false, message };
}

/**
 * Runs one model tool call against the document. Never throws: bad args become `invalid_args`, and a document
 * failure becomes `office_error` carrying only its message key, never raw Office or document text.
 */
export async function executeTool(call: ToolCallEvent, deps: ToolExecutorDeps): Promise<ToolResultPayload> {
  const { callId } = call;
  const { document, served, runId } = deps;
  let result: unknown;
  try {
    switch (call.name) {
      case "get_outline": {
        const check = parseArgs(paneToolSchemas.get_outline.args, call.args);
        if (!check.ok) return invalidArgs(callId, check.message);
        result = await document.getOutline(check.args);
        break;
      }
      case "read_paragraphs": {
        const check = parseArgs(paneToolSchemas.read_paragraphs.args, call.args);
        if (!check.ok) return invalidArgs(callId, check.message);
        const read = await document.readParagraphs(check.args);
        for (const p of read.paragraphs) if (!("missing" in p)) served.record(runId, p);
        result = read;
        break;
      }
      case "search_document": {
        const check = parseArgs(paneToolSchemas.search_document.args, call.args);
        if (!check.ok) return invalidArgs(callId, check.message);
        result = await document.searchDocument(check.args);
        break;
      }
      case "get_selection": {
        const check = parseArgs(paneToolSchemas.get_selection.args, call.args);
        if (!check.ok) return invalidArgs(callId, check.message);
        result = await document.getSelection();
        break;
      }
    }
  } catch (error) {
    return { callId, ok: false, error: { code: "office_error", message: toCounselError(error).userMessageKey } };
  }
  return { callId, ok: true, result };
}

function invalidArgs(callId: string, message: string): ToolResultPayload {
  return { callId, ok: false, error: { code: "invalid_args", message } };
}
