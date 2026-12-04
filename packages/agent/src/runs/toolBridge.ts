import { randomUUID } from "node:crypto";
import {
  paneToolSchemas,
  type PaneToolName,
  type ReadParagraphsResult,
  type ToolResultPayload,
} from "@counsel/shared";
import type { FastifyBaseLogger } from "fastify";
import type { ToolOutcome } from "../runner/types";
import type { Run } from "./run";

export type DeliveryResult = "accepted" | "run_finished" | "unknown_call" | "already_resolved";

/** Sends document tool calls to the pane as `tool.call` events and resolves them from posted results. */
export class ToolBridge {
  constructor(
    private readonly timeoutMs: number,
    private readonly log: FastifyBaseLogger,
  ) {}

  call(run: Run, name: PaneToolName, args: unknown): Promise<ToolOutcome> {
    if (run.terminal) return Promise.resolve({ ok: false, code: "cancelled", message: "The run has ended." });
    const callId = randomUUID();
    return new Promise((resolve) => {
      const timer = setTimeout(() => {
        this.log.info({ runId: run.id, callId, tool: name }, "tool call timed out");
        run.settleCall(callId, { ok: false, code: "tool_timeout", message: "The task pane did not answer in time." });
      }, this.timeoutMs);
      run.addPendingCall(callId, { name, resolve, timer });
      run.emit({ type: "tool.call", callId, name, args, timeoutMs: this.timeoutMs });
    });
  }

  deliver(run: Run, payload: ToolResultPayload): DeliveryResult {
    if (run.terminal) return "run_finished";
    const name = run.pendingCallName(payload.callId);
    if (name === undefined) return run.wasSettled(payload.callId) ? "already_resolved" : "unknown_call";
    const outcome = this.toOutcome(run, name, payload);
    this.log.info(
      { runId: run.id, callId: payload.callId, tool: name, outcome: outcome.ok ? "ok" : outcome.code },
      "tool result",
    );
    run.settleCall(payload.callId, outcome);
    return "accepted";
  }

  private toOutcome(run: Run, name: PaneToolName, payload: ToolResultPayload): ToolOutcome {
    if (!payload.ok) return { ok: false, code: payload.error.code, message: payload.error.message };
    const parsed = paneToolSchemas[name].result.safeParse(payload.result);
    if (!parsed.success) {
      return { ok: false, code: "protocol_error", message: "The task pane returned an invalid tool result." };
    }
    if (name === "read_paragraphs") {
      for (const paragraph of (parsed.data as ReadParagraphsResult).paragraphs) {
        if (!("missing" in paragraph)) run.served.record(paragraph);
      }
    }
    return { ok: true, result: parsed.data };
  }
}
