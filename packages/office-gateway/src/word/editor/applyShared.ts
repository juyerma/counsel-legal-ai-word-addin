/** What the Office editor's text and paragraph apply paths share within one apply call. */
import type { Capabilities } from "../../capabilities";
import { locateParagraphs, locateParagraphsOrText, type LocatedParagraph } from "../locate";
import type { ApplyResult, ApplyTarget, ChangeFingerprint } from "./editorPort";

export type Sync = () => Promise<void>;
export type TrackingMode = Word.Document["changeTrackingMode"];

/** What the groups of one `apply` call share. */
export type ApplyCall = {
  targets: ApplyTarget[];
  /**
   * Each target pid's paragraph id (its own, or the one it was found again under by its text), set by the first
   * group to locate the call. A pid it lacks is a conflict: not found, or not told apart from another paragraph.
   */
  resolved?: Map<string, string>;
  /**
   * For each target pid, the id of the paragraph this call last inserted after it, so the next insert after it goes
   * after that one and the suggestions keep their order.
   */
  insertedAfter: Map<string, string>;
};

/** Codes Word reports for a write to a document the user can't edit. */
const READ_ONLY_CODES = new Set(["AccessDenied", "InvalidOperation"]);

/**
 * The group's paragraphs, by target pid. The first group to run locates every target of the call, by id or else by
 * its text (`locateParagraphsOrText`), once and before any of the call's writes, and records each pid's paragraph
 * id; later groups find those ids only. A target absent from the result is a conflict.
 */
export async function locateGroup(
  ctx: Word.RequestContext,
  sync: Sync,
  group: ApplyTarget[],
  call: ApplyCall,
  caps: Capabilities,
): Promise<Map<string, LocatedParagraph>> {
  if (call.resolved === undefined) {
    const wants = call.targets.map(({ pid, baseText, ordinal }) => ({ pid, text: baseText, ordinal }));
    const found = await locateParagraphsOrText(ctx, sync, caps, wants, "uniqueLocalId");
    const located = new Map([...found].flatMap(([pid, l]) => (l === "ambiguous" ? [] : [[pid, l] as const])));
    call.resolved = new Map([...located].map(([pid, l]) => [pid, l.paragraph.uniqueLocalId]));
    return located;
  }
  const { resolved } = call;
  const ids = new Set(group.flatMap((t) => resolved.get(t.pid) ?? []));
  const byId = await locateParagraphs(ctx, sync, ids, "uniqueLocalId");
  return new Map(
    group.flatMap((t) => {
      const id = resolved.get(t.pid);
      const located = id === undefined ? undefined : byId.get(id);
      return located ? [[t.pid, located] as const] : [];
    }),
  );
}

export function failed(target: ApplyTarget, reason: "not_placed" | "office_error"): ApplyResult {
  return { suggestionId: target.suggestionId, status: "failed", reason };
}

/** A target whose write sync failed and didn't land: blocked when Word refused it as read-only, else failed. */
export function writeFailure(target: ApplyTarget, code: string | undefined): ApplyResult {
  return code !== undefined && READ_ONLY_CODES.has(code)
    ? { suggestionId: target.suggestionId, status: "blocked", reason: "read_only" }
    : failed(target, "office_error");
}

export function fingerprintsOf(changes: Word.TrackedChangeCollection): ChangeFingerprint[] {
  return changes.items.flatMap((change): ChangeFingerprint[] => {
    const type = String(change.type);
    return type === "Added" || type === "Deleted" ? [{ type, text: change.text }] : [];
  });
}

/** The changes in `after` beyond those in `before`, counted as a multiset. */
export function newChanges(before: ChangeFingerprint[], after: ChangeFingerprint[]): ChangeFingerprint[] {
  const unmatched = [...before];
  return after.filter((change) => {
    const i = unmatched.findIndex((b) => b.type === change.type && b.text === change.text);
    if (i === -1) return true;
    unmatched.splice(i, 1);
    return false;
  });
}
