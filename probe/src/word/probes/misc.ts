import { attempt } from "../../core/errors";
import { isSetSupported } from "../../core/office";
import { textRecord } from "../../core/text";
import { createCopy, deleteParagraphs, TEXT } from "../fixtures";
import { has, setTracking, withPartialData, wordProbe } from "../util";

export const annotationsProbe = wordProbe({
  id: "word.annotations",
  title: "Critique annotations: insert, read, delete",
  group: "Word · annotations & markup",
  requires: [["WordApi", "1.7"]],
  async run() {
    const data: Record<string, unknown> = {};
    return withPartialData(data, () =>
      Word.run(async (context) => {
        setTracking(context, "Off");
        const { paragraph: copy } = await createCopy(context, "F_PLAIN");
        try {
          const insert = await attempt(async () => {
            const ids = copy.insertAnnotations({ critiques: [{ colorScheme: "Red", start: 4, length: 8 }] });
            await context.sync();
            return ids.value;
          });
          data.insert = insert.ok ? { ok: true, idCount: insert.value.length, idLengths: insert.value.map((i) => i.length) } : { ok: false, error: insert.error };
          const read = await attempt(async () => {
            const anns = copy.getAnnotations().load("items/id,items/state");
            await context.sync();
            const states = anns.items.map((a) => a.state);
            for (const a of anns.items) a.delete();
            await context.sync();
            const after = copy.getAnnotations().load("items/id");
            await context.sync();
            return { count: states.length, states, remainingAfterDelete: after.items.length };
          });
          data.readAndDelete = read.ok ? read.value : { error: read.error };
          const doc = context.document as unknown as Record<string, unknown>;
          data.onAnnotationPopupActionExists = isSetSupported("WordApi", "1.8") ? "onAnnotationPopupAction" in doc : null;
          copy.load("text");
          await context.sync();
          data.textUnchanged = copy.text === TEXT.F_PLAIN;
          const r = data.readAndDelete as { count?: number; remainingAfterDelete?: number };
          return {
            status: insert.ok && r.count !== undefined && r.count > 0 && r.remainingAfterDelete === 0 ? "pass" : "fail",
            summary: `insert ${insert.ok ? `ok (${insert.value.length} id)` : "failed"}; read ${String(r.count)}; remaining after delete ${String(r.remainingAfterDelete)}`,
            data,
          };
        } finally {
          data.cleanupError = await deleteParagraphs(context, [copy]);
        }
      }),
    );
  },
});

export const highlightProbe = wordProbe({
  id: "word.highlight",
  title: "Range.highlight() / removeHighlight() leave text unchanged",
  group: "Word · annotations & markup",
  requires: [["WordApi", "1.8"]],
  async run() {
    const data: Record<string, unknown> = {};
    return withPartialData(data, () =>
      Word.run(async (context) => {
        setTracking(context, "Off");
        const { paragraph: copy } = await createCopy(context, "F_PLAIN");
        try {
          const r = copy.search("invoices", { matchCase: true }).getFirst();
          const hl = await attempt(async () => {
            r.highlight();
            copy.load("text");
            await context.sync();
            return copy.text === TEXT.F_PLAIN;
          });
          data.highlight = hl.ok ? { ok: true, textUnchanged: hl.value } : { ok: false, error: hl.error };
          const rm = await attempt(async () => {
            r.removeHighlight();
            copy.load("text");
            await context.sync();
            return copy.text === TEXT.F_PLAIN;
          });
          data.removeHighlight = rm.ok ? { ok: true, textUnchanged: rm.value } : { ok: false, error: rm.error };
          return {
            status: hl.ok && hl.value && rm.ok && rm.value ? "pass" : "fail",
            summary: `highlight ${hl.ok ? "ok" : "failed"}, removeHighlight ${rm.ok ? "ok" : "failed"}`,
            data,
          };
        } finally {
          data.cleanupError = await deleteParagraphs(context, [copy]);
        }
      }),
    );
  },
});

export const commentsBookmarksProbe = wordProbe({
  id: "word.comments.bookmarks",
  title: "insertComment / hidden bookmark round trip",
  group: "Word · annotations & markup",
  requires: [["WordApi", "1.4"]],
  async run() {
    const data: Record<string, unknown> = {};
    const name = "_cs_probe_1";
    return withPartialData(data, () =>
      Word.run(async (context) => {
        setTracking(context, "Off");
        const { paragraph: copy } = await createCopy(context, "F_PLAIN");
        try {
          const r = copy.search("Supplier", { matchCase: true }).getFirst();
          const comment = await attempt(async () => {
            const c = r.insertComment("Counsel: probe");
            c.load("id");
            await context.sync();
            return c;
          });
          data.comment = comment.ok ? { ok: true, hasId: !!comment.value.id } : { ok: false, error: comment.error };
          const bookmark = await attempt(async () => {
            r.insertBookmark(name);
            await context.sync();
            const onRange = r.getBookmarks(true, true);
            const onParagraph = copy.getRange().getBookmarks(true, true);
            await context.sync();
            return { onRange: onRange.value.includes(name), onParagraph: onParagraph.value.includes(name) };
          });
          data.bookmark = bookmark.ok ? { ok: true, ...bookmark.value } : { ok: false, error: bookmark.error };
          const removal = await attempt(async () => {
            if (comment.ok) comment.value.delete();
            context.document.deleteBookmark(name);
            await context.sync();
            const left = copy.getRange().getBookmarks(true, true);
            const comments = copy.getComments().load("items/id");
            copy.load("text");
            await context.sync();
            return { bookmarkGone: !left.value.includes(name), commentsLeft: comments.items.length, textUnchanged: copy.text === TEXT.F_PLAIN, text: textRecord(copy.text) };
          });
          data.removal = removal.ok ? removal.value : { error: removal.error };
          const b = data.bookmark as { onRange?: boolean };
          return {
            status: comment.ok && bookmark.ok && b.onRange === true && removal.ok && removal.value.bookmarkGone ? "pass" : "fail",
            summary: `comment ${comment.ok ? "ok" : "failed"}; bookmark found=${String(b.onRange)}; removed=${removal.ok ? String(removal.value.bookmarkGone) : "error"}`,
            data,
          };
        } finally {
          data.cleanupError = await deleteParagraphs(context, [copy]);
        }
      }),
    );
  },
});

export const documentModeProbe = wordProbe({
  id: "word.document.mode",
  title: "Document read-only detection",
  group: "Word · document",
  description: "Also run once on a read-only document (see README).",
  async run() {
    const mode = Office.context.document?.mode ?? null;
    const data: Record<string, unknown> = { officeDocumentMode: mode, desktop14: has.desktop14() };
    if (has.desktop14()) {
      const r = await attempt(() =>
        Word.run(async (context) => {
          context.document.load("isReadOnly");
          await context.sync();
          return context.document.isReadOnly;
        }),
      );
      data.isReadOnly = r.ok ? r.value : { error: r.error };
    }
    return {
      status: "info",
      summary: `Office.context.document.mode=${String(mode)}; document.isReadOnly=${has.desktop14() ? JSON.stringify(data.isReadOnly) : "n/a (WordApiDesktop 1.4)"}`,
      data,
    };
  },
});
