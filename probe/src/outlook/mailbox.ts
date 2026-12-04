import { attempt, round } from "../core/errors";
import { asyncCall, isSetSupported } from "../core/office";
import type { Probe, ProbeContext, ProbeOutcome } from "../core/types";

export type MailItem = NonNullable<typeof Office.context.mailbox.item>;
export type MailMode = "none" | "read" | "compose" | "unknown";

export function mailItem(): MailItem | null {
  return Office.context?.mailbox?.item ?? null;
}

/** Read items expose displayReplyForm; compose bodies expose setSelectedDataAsync. */
export function mailMode(item: MailItem | null = mailItem()): MailMode {
  if (!item) return "none";
  if (typeof item.displayReplyForm === "function") return "read";
  if (typeof item.body?.setSelectedDataAsync === "function") return "compose";
  return "unknown";
}

/** Only the extension of a file name is ever recorded (never the name). */
export function extensionOf(name: string | undefined): string {
  const m = /\.([A-Za-z0-9]{1,10})$/.exec(name ?? "");
  return m?.[1]?.toLowerCase() ?? "";
}

export function mailboxSets(): Record<string, boolean> {
  const out: Record<string, boolean> = {};
  for (let v = 1; v <= 16; v++) out[`1.${v}`] = isSetSupported("Mailbox", `1.${v}`);
  return out;
}

/** Outlook probe that needs an item in a particular mode; skips cleanly otherwise. */
export function outlookProbe(
  probe: Omit<Probe, "host" | "run"> & {
    mode?: "read" | "compose";
    run(ctx: ProbeContext, item: MailItem): Promise<ProbeOutcome>;
  },
): Probe {
  return {
    ...probe,
    host: "outlook",
    async run(ctx) {
      const item = mailItem();
      const mode = mailMode(item);
      if (!item) return { status: "skip", summary: "No mail item (Office.context.mailbox.item is null)", data: { mode } };
      if (probe.mode && mode !== probe.mode) {
        return { status: "skip", summary: `Needs ${probe.mode} mode (current: ${mode})`, data: { mode } };
      }
      return probe.run(ctx, item);
    },
  };
}

export async function timed<T>(fn: () => Promise<T>): Promise<{ ok: boolean; ms: number; value?: T; error?: unknown }> {
  const r = await attempt(fn);
  return r.ok ? { ok: true, ms: r.ms, value: r.value } : { ok: false, ms: r.ms, error: r.error };
}

export { asyncCall, round };
