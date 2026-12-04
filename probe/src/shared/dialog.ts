import { round, serializeError } from "../core/errors";
import { isSetSupported } from "../core/office";
import type { Probe } from "../core/types";

const TIMEOUT_MS = 30_000;

type DialogArg = { message: string; origin: string | undefined } | { error: number };

export const dialogProbe: Probe = {
  id: "dialog.roundtrip",
  title: "Dialog API round trip (messageParent / origin)",
  host: "both",
  group: "Dialog",
  requires: [["DialogApi", "1.1"]],
  interactive: {
    instructions:
      "Click Start. A small dialog opens and should close by itself within a few seconds. Office on the web may first ask you to Allow the dialog — click Allow.",
  },
  async run(ctx) {
    const url = `${ctx.origin}/dialog.html?probe=1`;
    const events: Array<{ error: number; ms: number }> = [];
    const t0 = performance.now();
    let dialog: Office.Dialog | null = null;

    const outcome = await new Promise<{
      openError?: unknown;
      openMs?: number;
      message?: { raw: string; parsed: unknown; origin: string | undefined; hasOriginProperty: boolean; ms: number };
      timedOut?: boolean;
    }>((resolve) => {
      const timer = setTimeout(() => resolve({ timedOut: true }), TIMEOUT_MS);
      let openMs: number | undefined;
      Office.context.ui.displayDialogAsync(url, { height: 30, width: 20 }, (result) => {
        openMs = round(performance.now() - t0);
        if (result.status !== Office.AsyncResultStatus.Succeeded) {
          clearTimeout(timer);
          resolve({ openError: serializeError(result.error), openMs });
          return;
        }
        dialog = result.value;
        ctx.status("dialog open, waiting for message…");
        dialog.addEventHandler(Office.EventType.DialogMessageReceived, (arg: DialogArg) => {
          if (!("message" in arg)) return;
          clearTimeout(timer);
          let parsed: unknown = null;
          try {
            parsed = JSON.parse(arg.message);
          } catch {
            parsed = null;
          }
          resolve({
            openMs,
            message: {
              raw: arg.message,
              parsed,
              origin: arg.origin,
              hasOriginProperty: "origin" in arg,
              ms: round(performance.now() - t0),
            },
          });
        });
        dialog.addEventHandler(Office.EventType.DialogEventReceived, (arg: DialogArg) => {
          if ("error" in arg) events.push({ error: arg.error, ms: round(performance.now() - t0) });
        });
      });
    });

    let closeError: unknown = null;
    try {
      (dialog as Office.Dialog | null)?.close();
    } catch (e) {
      closeError = serializeError(e);
    }

    const data = {
      url,
      dialogOriginSupported: isSetSupported("DialogOrigin", "1.1"),
      dialogApi12: isSetSupported("DialogApi", "1.2"),
      ...outcome,
      dialogEvents: events,
      closeError,
    };
    if (outcome.message) {
      return {
        status: "pass",
        summary: `message after ${outcome.message.ms} ms; origin ${outcome.message.origin ?? "(undefined)"}`,
        data,
      };
    }
    return {
      status: "fail",
      summary: outcome.openError ? "displayDialogAsync failed" : `no message within ${TIMEOUT_MS / 1000} s`,
      data,
    };
  },
};
