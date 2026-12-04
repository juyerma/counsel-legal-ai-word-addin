import { attempt, round, serializeError, withPartialData } from "../core/errors";
import { isSetSupported } from "../core/office";
import type { Probe, ProbeContext, ProbeOutcome } from "../core/types";

export type TrackingMode = "Off" | "TrackAll" | "TrackMineOnly";

export const has = {
  tracking: () => isSetSupported("WordApi", "1.4"),
  ids: () => isSetSupported("WordApi", "1.6"),
  trackedChanges: () => isSetSupported("WordApi", "1.6"),
  getTextOptions: () => isSetSupported("WordApi", "1.7"),
  fields: () => isSetSupported("WordApi", "1.4"),
  insertField: () => isSetSupported("WordApi", "1.5"),
  footnotes: () => isSetSupported("WordApi", "1.5"),
  lists: () => isSetSupported("WordApi", "1.3"),
  desktop14: () => isSetSupported("WordApiDesktop", "1.4"),
};

/** Counts context.sync() calls made through it. */
export class SyncMeter {
  count = 0;
  constructor(private readonly context: Word.RequestContext) {}
  async sync(): Promise<void> {
    this.count++;
    await this.context.sync();
  }
}

export async function readTrackingMode(): Promise<TrackingMode | null> {
  if (!has.tracking()) return null;
  return Word.run(async (context) => {
    context.document.load("changeTrackingMode");
    await context.sync();
    return context.document.changeTrackingMode as TrackingMode;
  });
}

export async function writeTrackingMode(mode: TrackingMode): Promise<void> {
  if (!has.tracking()) return;
  await Word.run(async (context) => {
    context.document.changeTrackingMode = mode;
    await context.sync();
  });
}

export function setTracking(context: Word.RequestContext, mode: TrackingMode): void {
  if (has.tracking()) context.document.changeTrackingMode = mode;
}

/**
 * Wraps a Word probe so the user's change-tracking mode is restored afterwards, even on error,
 * and records original/final modes in the probe data.
 */
export function wordProbe(probe: Omit<Probe, "host">): Probe {
  return {
    ...probe,
    host: "word",
    async run(ctx: ProbeContext): Promise<ProbeOutcome> {
      const original = await readTrackingMode().catch(() => null);
      let outcome: ProbeOutcome | undefined;
      try {
        outcome = await probe.run(ctx);
        return outcome;
      } finally {
        let restoreError: unknown = null;
        if (original) {
          try {
            await writeTrackingMode(original);
          } catch (e) {
            restoreError = serializeError(e);
          }
        }
        if (outcome && typeof outcome.data === "object" && outcome.data !== null && !Array.isArray(outcome.data)) {
          (outcome.data as Record<string, unknown>)._trackingMode = { original, restored: original !== null && !restoreError, restoreError };
        }
      }
    },
  };
}

const SYNTHETIC_AUTHORS = new Set(["Opposing Counsel", "Counsel AI"]);

/** Never records real user names: synthetic fixture authors verbatim, otherwise only shape. */
export function safeAuthor(author: string | null | undefined): unknown {
  if (author === null || author === undefined) return null;
  if (SYNTHETIC_AUTHORS.has(author)) return author;
  return { redacted: true, length: author.length, empty: author === "", isUnknown: author === "Unknown" };
}

export function dateInfo(d: unknown): { iso: string | null; type: string; skewMs: number | null } {
  const date = d instanceof Date ? d : typeof d === "string" || typeof d === "number" ? new Date(d) : null;
  const valid = date !== null && !Number.isNaN(date.getTime());
  return { iso: valid ? date.toISOString() : null, type: d instanceof Date ? "Date" : typeof d, skewMs: valid ? date.getTime() - Date.now() : null };
}

export interface ProtectedCounts {
  fields: number | null;
  footnotes: number | null;
  inlinePictures: number | null;
}

/** Queues loads for objects an edit must not destroy; call read() after the next sync. */
export function queueProtectedCounts(p: Word.Paragraph): { read(): ProtectedCounts } {
  const fields = has.fields() ? p.fields.load("items/code") : null;
  const notes = has.footnotes() ? p.footnotes.load("items/type") : null;
  const pics = p.inlinePictures.load("items/width");
  return {
    read: () => ({
      fields: fields ? fields.items.length : null,
      footnotes: notes ? notes.items.length : null,
      inlinePictures: pics.items.length,
    }),
  };
}

export interface TrackedChangeInfo {
  type: string;
  text: string;
  author: unknown;
  authorIsOpposing: boolean;
  date: ReturnType<typeof dateInfo>;
}

export function trackedChangeInfo(tc: Word.TrackedChange): TrackedChangeInfo {
  return {
    type: tc.type,
    text: tc.text,
    author: safeAuthor(tc.author),
    authorIsOpposing: tc.author === "Opposing Counsel",
    date: dateInfo(tc.date),
  };
}

export { attempt, round, withPartialData };
