/**
 * A hand-rolled fake of exactly the Word proxy surface `createOfficeWordDocument` and `createOfficeWordEditor` use.
 * It keeps Office.js's batching rules: loads, `getText`, `select`/`highlight` and writes are queued and only take
 * effect on `sync()`, in order; reading a property that wasn't loaded and synced throws `PropertyNotLoaded`, and a
 * `ClientResult` has no value until the next sync. Ranges are live: a write moves the ranges after it. Under a
 * tracking mode other than `Off` a write records `Deleted` and `Added` tracked changes and `Paragraph.text` keeps
 * the deleted text; rejecting such a change undoes it. Paragraphs can be inserted (only `"Before"` another) and
 * deleted: a tracked insertion is an `Added` change whose rejection removes the paragraph, and a tracked deletion
 * leaves the paragraph in place with its text marked deleted. Options model what Word for Mac does differently
 * (`paragraphMark`, `macLists`). `office-addin-mock` can't model collection paging
 * (`load({ select, top, skip })`), collection items, `ClientResult`s or search results, so it isn't used here.
 */

export type FakeParagraph = {
  pid: string;
  /** `Paragraph.text`, which in Word includes hidden text and text marked as deleted. */
  text: string;
  /** What `getText({ includeHiddenText: false, includeTextMarkedAsDeleted: false })` returns; defaults to `text`. */
  canonical?: string;
  styleBuiltIn?: string;
  style?: string;
  /** `id`: the list's id (default 1). */
  list?: { level: number; listString: string; id?: number };
  tableNestingLevel?: number;
  /**
   * Tracked changes that start in this paragraph, in order; `body.getTrackedChanges()` lists them all. A change
   * covers this paragraph and the next `spans - 1` (`spans` defaults to 1).
   */
  trackedChanges?: { type: "Added" | "Deleted"; text: string; spans?: number }[];
  /** The paragraph is wrapped in a content control: `true` if it `cannotEdit`, `false` if editable. */
  lockedControl?: boolean;
  /**
   * The type of that control (default `RichText`). Like Word, `body.contentControls` lists only rich text controls;
   * `body.getContentControls()` lists every type.
   */
  controlType?: "RichText" | "PlainText" | "CheckBox" | "DropDownList";
};

export type FakeWordInit = {
  paragraphs: FakeParagraph[];
  selection?: { pids: string[]; text: string };
  /**
   * Simulates a host that doesn't return an absolute `_Index` for `$skip` pages. Paragraphs have no id, so
   * Office.js addresses a collection item as `GetItemAt(index)`; without `_Index` that index is the item's
   * position within its page. Items of a `body.paragraphs` page loaded with skip > 0 keep the values loaded
   * with the page, but later loads and methods on them reach the paragraph at their index within the page.
   */
  relativeSkipIndexes?: boolean;
  /** The document's `changeTrackingMode` (default `Off`). */
  trackingMode?: TrackingMode;
  /** Comments already in the document (the lawyer's), each on its whole paragraph. */
  comments?: { pid: string; text: string; replies?: string[] }[];
  /**
   * Makes this sync, or each of these (counted from 1 over the fake's life, like `log.syncs`), throw a
   * `GeneralException`. As in Word, the commands queued before the failure are kept: the sync runs its commands up
   * to its first `keepWrites` writes (default: all of them), drops the rest, then throws.
   */
  failOnSync?: number | number[];
  keepWrites?: number;
  /**
   * Every write (each of `FakeWordLog.writes`) fails at sync with this Office error code, as in a read-only
   * document. The commands queued before it are kept; the rest of the batch is dropped.
   */
  writeError?: string;
  /**
   * `false`: rejecting a tracked change removes it but leaves the text as it is, as on the web (probe). Default
   * `true`: rejecting a change a write made here undoes its text. A change from `paragraphs` has no position, so
   * rejecting it never changes text. Rejecting an inserted paragraph's insertion removes the paragraph either way.
   */
  rejectRestoresText?: boolean;
  /**
   * Like Word for Mac (16.120, probe), `getText` returns every paragraph's text followed by this paragraph mark
   * (`"\r"` there; `"\n"` models a host that reports that), and a paragraph inserted or deleted whole is a tracked
   * change whose text ends with it. `Paragraph.text` never has it. Default: no mark, as on the web.
   */
  paragraphMark?: "\r" | "\n";
  /**
   * Lists as on Word for Mac (16.120, probes): a paragraph inserted before a list item doesn't take on its list;
   * `attachToList` sets the paragraph's style to "List Paragraph"; setting a list item's style takes it out of its
   * list; `detachFromList()` on a paragraph inserted earlier in the same sync fails it with a `GeneralException`
   * (the commands before it ran); the object `insertParagraph` returned misreads its list
   * (`staleInsertedParagraph`); and a wholly deleted paragraph's own `getTrackedChanges()` leaves out its
   * deletion while a tracked paragraph insertion is earlier in the body (`body.getTrackedChanges()` still lists it).
   */
  macLists?: boolean;
  /**
   * The object `insertParagraph` returned misreads its list, as on Mac (probes A, B and D; `macLists` turns this
   * on): it always reads `isListItem` as true and its `listItemOrNullObject` as a null object, whether or not the
   * paragraph is a list item, and a level written through that list item fails with `ItemNotFound`. An object found
   * again in `body.paragraphs` reads the paragraph as it is.
   */
  staleInsertedParagraph?: boolean;
  /** Every `detachFromList()` fails its sync with a `GeneralException`; the commands before it ran. */
  failDetachFromList?: boolean;
  /**
   * Wider than `macLists`'s omission, and not seen in real Word: while a paragraph insertion is tracked earlier in
   * the body, a paragraph's own `getTrackedChanges()` leaves out every change in it, deleted or not.
   */
  omitAllParagraphChanges?: boolean;
  /** Word takes list writes but ignores their level: `attachToList` attaches at level 0, `ListItem.level` stays. */
  ignoreListLevels?: boolean;
  /** Word takes style writes but leaves the paragraph's style as it was. */
  ignoreStyles?: boolean;
};

export type TrackingMode = "Off" | "TrackAll" | "TrackMineOnly";

export type FakeLoad = { select: string[]; top?: number; skip?: number };

export type FakeWordLog = {
  /** `Word.run` batches. */
  runs: number;
  /** The same count as `runs`. */
  readonly wordRuns: number;
  syncs: number;
  /** Every `body.paragraphs.load(…)`, in order. */
  bodyPageLoads: FakeLoad[];
  /** How often each `Type.field` was requested by a load. */
  fieldLoads: Record<string, number>;
  /** Reads of a loaded `Paragraph.text`. */
  textReads: number;
  getTextCalls: unknown[];
  searches: { scope: string; text: string; options: unknown }[];
  selected: { pid: string; text: string } | null;
  highlighted: { pid: string; text: string } | null;
  /** The text of every range `highlight()` marked, in order. */
  highlights: string[];
  /** The text of every range `removeHighlight()` cleared, in order; `"Whole"` for the body's whole range. */
  removed: string[];
  /** Every `document.changeTrackingMode` set, in order. */
  trackingModes: string[];
  /**
   * The paragraph writes that reached the document, in order, as `pid.insertParagraph(Before)`, `pid.delete()`,
   * `pid.style = …`, `pid.styleBuiltIn = …`, `pid.attachToList(listId, level)`, `pid.detachFromList()` and
   * `pid.listItem.level = …`.
   */
  paragraphCalls: string[];
  /**
   * Writes that reached the document: `insertText`, `Range.delete`, `insertComment`, `TrackedChange.reject`,
   * `Comment.delete` and the paragraph writes in `paragraphCalls`.
   */
  writes: number;
};

/**
 * A comment in the document; `anchor` is the text of the range it was inserted on (as that range is now).
 * `replies` (their texts) only when it has any.
 */
export type FakeComment = { id: string; pid: string; text: string; anchor: string; replies?: string[] };

export type FakeWord = {
  run: typeof Word.run;
  log: FakeWordLog;
  /** The fake's own copy of a paragraph, with every write applied. Throws on an unknown pid. */
  paragraph(pid: string): FakeParagraph;
  /** The paragraphs' pids, in document order. */
  pids(): string[];
  comments(): FakeComment[];
  /** Simulates the lawyer replying to a comment. Throws on an unknown comment id. */
  reply(commentId: string, text: string): void;
};

type LoadArg = string | string[] | { select?: string | string[]; top?: number; skip?: number } | undefined;

const PARAGRAPH_FIELDS = new Set(["uniqueLocalId", "text", "styleBuiltIn", "style", "isListItem", "tableNestingLevel"]);
const LIST_ITEM_FIELDS = new Set(["level", "listString"]);
const LIST_FIELDS = new Set(["id"]);
const RANGE_FIELDS = new Set(["text"]);
const TRACKED_CHANGE_FIELDS = new Set(["type", "text"]);
const CONTENT_CONTROL_FIELDS = new Set(["cannotEdit"]);
const DOCUMENT_FIELDS = new Set(["changeTrackingMode"]);
const COMMENT_FIELDS = new Set(["id"]);
const TRACKING_MODES = new Set<string>(["Off", "TrackAll", "TrackMineOnly"]);
const WORD_SEARCH_MAX = 255;
const NBSP = "\u00a0";

function officeError(code: string, message: string): Error {
  return Object.assign(new Error(message), { name: "RichApi.Error", code });
}

function canonicalOf(p: FakeParagraph): string {
  return p.canonical ?? p.text;
}

function splitFields(fields: string | string[]): string[] {
  return (Array.isArray(fields) ? fields : fields.split(",")).map((f) => f.trim()).filter((f) => f.length > 0);
}

/** A live range inside one paragraph, as offsets into its canonical text. */
type Anchor = { paragraph: FakeParagraph; start: number; end: number };

/** Deleted text a tracked write left in `Paragraph.text`, before canonical offset `at`. */
type Deletion = { at: number; text: string };

type CommentModel = { id: string; text: string; anchor: Anchor; replies: { id: string; text: string }[] };

type TrackedChangeModel = NonNullable<FakeParagraph["trackedChanges"]>[number];

/**
 * Where a change a write made sits: an insertion's live range, a deletion's deleted text, or a paragraph inserted
 * whole.
 */
type ChangePosition = { anchor: Anchor } | { deletion: Deletion } | { paragraph: FakeParagraph };

function anchorText({ paragraph, start, end }: Anchor): string {
  return canonicalOf(paragraph).slice(start, end);
}

function withDeletions(canonical: string, deletions: Deletion[]): string {
  let out = "";
  let cursor = 0;
  for (const { at, text } of [...deletions].sort((x, y) => x.at - y.at)) {
    out += canonical.slice(cursor, at) + text;
    cursor = at;
  }
  return out + canonical.slice(cursor);
}

class World {
  readonly log: FakeWordLog = {
    runs: 0,
    get wordRuns() {
      return this.runs;
    },
    syncs: 0,
    bodyPageLoads: [],
    fieldLoads: {},
    textReads: 0,
    getTextCalls: [],
    searches: [],
    selected: null,
    highlighted: null,
    highlights: [],
    removed: [],
    trackingModes: [],
    paragraphCalls: [],
    writes: 0,
  };
  /** A copy of `init.paragraphs`, so writes never reach the caller's fixtures. */
  readonly paragraphs: FakeParagraph[];
  readonly comments: CommentModel[] = [];
  readonly #anchors = new Set<Anchor>();
  readonly #deletions = new Map<FakeParagraph, Deletion[]>();
  readonly #positions = new WeakMap<TrackedChangeModel, ChangePosition>();
  /** The `Deleted` changes `Paragraph.delete()` made, each covering its whole paragraph. */
  readonly #paragraphDeletions = new WeakSet<TrackedChangeModel>();
  #commentCount = 0;
  #paragraphCount = 0;
  trackingMode: TrackingMode;

  constructor(readonly init: FakeWordInit) {
    this.paragraphs = init.paragraphs.map((p) => ({
      ...p,
      ...(p.trackedChanges ? { trackedChanges: p.trackedChanges.map((c) => ({ ...c })) } : {}),
    }));
    this.trackingMode = init.trackingMode ?? "Off";
    for (const { pid, text, replies } of init.comments ?? []) {
      const p = this.paragraph(pid);
      const comment = {
        id: this.#nextCommentId(),
        text,
        anchor: this.anchor(p, 0, canonicalOf(p).length),
        replies: [],
      };
      this.comments.push(comment);
      for (const reply of replies ?? []) this.reply(comment.id, reply);
    }
  }

  /** Ids are never reused, even once a comment is deleted. */
  #nextCommentId(): string {
    return `c${++this.#commentCount}`;
  }

  reply(commentId: string, text: string): void {
    const comment = this.comments.find((c) => c.id === commentId);
    if (!comment) throw new Error(`fake Word: no comment ${commentId}`);
    comment.replies.push({ id: `${commentId}-r${comment.replies.length + 1}`, text });
  }

  paragraph(pid: string): FakeParagraph {
    const p = this.paragraphs.find((x) => x.pid === pid);
    if (!p) throw new Error(`fake Word: no paragraph ${pid}`);
    return p;
  }

  anchor(paragraph: FakeParagraph, start: number, end: number): Anchor {
    const anchor = { paragraph, start, end };
    this.#anchors.add(anchor);
    return anchor;
  }

  /** Replaces canonical `[start, end)` of `p` with `insert` and returns the inserted range. */
  write(p: FakeParagraph, start: number, end: number, insert: string): Anchor {
    const removed = canonicalOf(p).slice(start, end);
    const tracked = this.trackingMode !== "Off";
    const { inserted, deletion } = this.#replace(p, start, end, insert, tracked);
    if (tracked) {
      const changes: TrackedChangeModel[] = [];
      if (deletion) {
        const change = { type: "Deleted" as const, text: removed };
        this.#positions.set(change, { deletion });
        changes.push(change);
      }
      if (insert !== "") {
        const change = { type: "Added" as const, text: insert };
        this.#positions.set(change, { anchor: inserted });
        changes.push(change);
      }
      p.trackedChanges = [...(p.trackedChanges ?? []), ...changes];
    }
    this.log.writes++;
    return inserted;
  }

  /**
   * Inserts a paragraph reading `text` before `next`. Like Word, which splits `next` to make room, it takes on
   * `next`'s style, list (not with `macLists`) and table. Under tracking, its text is an `Added` change.
   */
  insertParagraph(next: FakeParagraph, text: string): FakeParagraph {
    const p: FakeParagraph = { pid: `new${++this.#paragraphCount}`, text };
    if (next.styleBuiltIn !== undefined) p.styleBuiltIn = next.styleBuiltIn;
    if (next.style !== undefined) p.style = next.style;
    if (next.list && this.init.macLists !== true) p.list = { ...next.list };
    if (next.tableNestingLevel !== undefined) p.tableNestingLevel = next.tableNestingLevel;
    this.paragraphs.splice(this.paragraphs.indexOf(next), 0, p);
    if (this.trackingMode !== "Off") {
      const change = { type: "Added" as const, text: text + (this.init.paragraphMark ?? "") };
      this.#positions.set(change, { paragraph: p });
      p.trackedChanges = [change];
    }
    this.#paragraphWrite(`${next.pid}.insertParagraph(Before)`);
    return p;
  }

  /** Under tracking, the paragraph stays: its whole text becomes a `Deleted` change and its canonical text `""`. */
  deleteParagraph(p: FakeParagraph): void {
    if (this.trackingMode === "Off") throw new Error("fake Word: Paragraph.delete() without tracking is not modelled");
    this.log.paragraphCalls.push(`${p.pid}.delete()`);
    this.write(p, 0, canonicalOf(p).length, "");
    const deleted = p.trackedChanges?.at(-1);
    if (deleted !== undefined) {
      deleted.text += this.init.paragraphMark ?? "";
      this.#paragraphDeletions.add(deleted);
    }
  }

  /** Whether `change` inserted or deleted its whole paragraph. */
  coversParagraph(change: TrackedChangeModel): boolean {
    const position = this.#positions.get(change);
    return this.#paragraphDeletions.has(change) || (position !== undefined && "paragraph" in position);
  }

  /**
   * Whether `p`'s own `getTrackedChanges()` leaves `change` out: with `macLists`, its whole-paragraph deletion (with
   * `omitAllParagraphChanges`, any change), while a paragraph inserted as a tracked change is earlier in the body
   * (Mac, 16.120).
   */
  omitsFromParagraph(p: FakeParagraph, change: TrackedChangeModel): boolean {
    const omits = this.init.omitAllParagraphChanges === true || this.init.macLists === true;
    if (!omits || (this.init.omitAllParagraphChanges !== true && !this.#paragraphDeletions.has(change))) return false;
    return this.paragraphs.slice(0, this.paragraphs.indexOf(p)).some((q) =>
      (q.trackedChanges ?? []).some((c) => {
        const position = this.#positions.get(c);
        return position !== undefined && "paragraph" in position;
      }),
    );
  }

  /**
   * Sets one of `p`'s style fields; the other follows a paragraph that already has the style, as in Word. With
   * `macLists`, a list item leaves its list.
   */
  setStyle(p: FakeParagraph, field: "style" | "styleBuiltIn", value: string): void {
    this.#paragraphWrite(`${p.pid}.${field} = ${value}`);
    if (this.init.ignoreStyles === true) return;
    const other = field === "style" ? "styleBuiltIn" : "style";
    const like = this.paragraphs.find((q) => q !== p && paragraphField(q, field) === value);
    p[field] = value;
    p[other] = like === undefined ? (field === "style" ? "Other" : value) : String(paragraphField(like, other));
    if (this.init.macLists === true) delete p.list;
  }

  /** Word numbers the item; the fake leaves `listString` empty. */
  attachToList(p: FakeParagraph, listId: number, level: number): void {
    // As Word documents: it fails on a paragraph that is already a list item.
    if (p.list) throw officeError("InvalidArgument", "fake Word: attachToList on a list item");
    p.list = { id: listId, level: this.init.ignoreListLevels === true ? 0 : level, listString: "" };
    if (this.init.macLists === true) {
      p.style = "List Paragraph";
      p.styleBuiltIn = "ListParagraph";
    }
    this.#paragraphWrite(`${p.pid}.attachToList(${listId}, ${level})`);
  }

  /** `insertedThisSync`: whether `p` was inserted earlier in the sync running this. */
  detachFromList(p: FakeParagraph, insertedThisSync: boolean): void {
    if (this.init.failDetachFromList === true || (this.init.macLists === true && insertedThisSync)) {
      throw officeError("GeneralException", "fake Word: detachFromList failed");
    }
    delete p.list;
    this.#paragraphWrite(`${p.pid}.detachFromList()`);
  }

  setListLevel(p: FakeParagraph, level: number): void {
    // As on Mac (probe), where the paragraph's listItem isn't found.
    if (!p.list) throw officeError("ItemNotFound", "fake Word: setting the level of a paragraph not in a list");
    if (this.init.ignoreListLevels !== true) p.list = { ...p.list, level };
    this.#paragraphWrite(`${p.pid}.listItem.level = ${level}`);
  }

  #paragraphWrite(call: string): void {
    this.log.paragraphCalls.push(call);
    this.log.writes++;
  }

  /** Removes a paragraph whose insertion was rejected, with the comments on it. */
  #removeParagraph(p: FakeParagraph): void {
    if ((p.trackedChanges ?? []).length > 0) {
      throw new Error("fake Word: rejecting a paragraph's insertion while it holds other changes is not modelled");
    }
    this.paragraphs.splice(this.paragraphs.indexOf(p), 1);
    for (const comment of this.comments.filter((c) => c.anchor.paragraph === p)) {
      this.comments.splice(this.comments.indexOf(comment), 1);
    }
  }

  /**
   * Rejects `change`, one of `p`'s tracked changes, undoing its text unless `rejectRestoresText` is `false`. A
   * paragraph's insertion is undone either way: the paragraph is removed.
   */
  reject(p: FakeParagraph, change: TrackedChangeModel): void {
    const changes = p.trackedChanges ?? [];
    if (!changes.includes(change)) throw officeError("ItemNotFound", "fake Word: the tracked change is gone");
    p.trackedChanges = changes.filter((c) => c !== change);
    this.log.writes++;
    const position = this.#positions.get(change);
    if (position !== undefined && "paragraph" in position) {
      this.#removeParagraph(position.paragraph);
      return;
    }
    if (position === undefined || this.init.rejectRestoresText === false) return;
    if ("anchor" in position) {
      this.#replace(p, position.anchor.start, position.anchor.end, "", false);
      return;
    }
    const deletions = this.#deletions.get(p) ?? [];
    const i = deletions.indexOf(position.deletion);
    if (i !== -1) deletions.splice(i, 1);
    this.#replace(p, position.deletion.at, position.deletion.at, position.deletion.text, false);
  }

  /**
   * Replaces canonical `[start, end)` of `p` with `insert`, moving the ranges and deleted text after it. When
   * `track`, the removed text stays in `Paragraph.text` as `deletion`.
   */
  #replace(
    p: FakeParagraph,
    start: number,
    end: number,
    insert: string,
    track: boolean,
  ): { inserted: Anchor; deletion?: Deletion } {
    let deletions = this.#deletions.get(p);
    if (deletions === undefined) {
      if (canonicalOf(p) !== p.text) {
        throw new Error("fake Word: writing to a paragraph whose Paragraph.text holds deleted text is not modelled");
      }
      deletions = [];
      this.#deletions.set(p, deletions);
    }
    const canonical = canonicalOf(p);
    const removed = canonical.slice(start, end);
    const delta = insert.length - removed.length;

    for (const d of deletions) {
      if (d.at >= end) d.at += delta;
      else if (d.at > start) d.at = start;
    }
    const deletion = track && removed !== "" ? { at: start, text: removed } : undefined;
    if (deletion) deletions.push(deletion);
    p.canonical = canonical.slice(0, start) + insert + canonical.slice(end);
    p.text = withDeletions(p.canonical, deletions);

    for (const a of this.#anchors) {
      if (a.paragraph !== p || a.end <= start) continue;
      if (a.start >= end) {
        a.start += delta;
        a.end += delta;
      } else {
        a.start = Math.min(a.start, start);
        a.end = Math.max(a.end, end) + delta;
      }
    }
    return { inserted: this.anchor(p, start, start + insert.length), ...(deletion ? { deletion } : {}) };
  }

  addComment(anchor: Anchor, text: string): CommentModel {
    const comment = { id: this.#nextCommentId(), text, anchor, replies: [] };
    this.comments.push(comment);
    this.log.writes++;
    return comment;
  }

  deleteComment(comment: CommentModel): void {
    const i = this.comments.indexOf(comment);
    if (i === -1) throw officeError("ItemNotFound", "fake Word: the comment is gone");
    this.comments.splice(i, 1);
    this.log.writes++;
  }
}

type Command = { run: () => void; write: boolean };

class Ctx {
  readonly pending: Command[] = [];
  readonly document: FakeDocument;
  /** The paragraphs inserted so far in the sync running now. */
  insertedThisSync = new Set<FakeParagraph>();

  constructor(readonly world: World) {
    this.document = new FakeDocument(this);
  }

  queue(f: () => void, write = false): void {
    this.pending.push({ run: f, write });
  }

  sync(): Promise<void> {
    const { log, init } = this.world;
    log.syncs++;
    const failing = [init.failOnSync ?? []].flat().includes(log.syncs);
    const injected = () => officeError("GeneralException", "fake Word: injected failure");
    this.insertedThisSync = new Set();
    // The executor turns a throw into a rejected sync; the commands that ran before it are kept.
    return new Promise<void>((resolve) => {
      let writes = 0;
      for (const command of this.pending.splice(0)) {
        if (command.write) {
          if (init.writeError !== undefined) throw officeError(init.writeError, "fake Word: the write was refused");
          if (failing && writes === init.keepWrites) throw injected();
          writes++;
        }
        command.run();
      }
      if (failing) throw injected();
      resolve();
    });
  }

  parseLoad(type: string, arg: LoadArg, allowed: Set<string>, collection: boolean): FakeLoad {
    if (arg === undefined) throw new Error(`fake Word: ${type}.load() must name its fields`);
    let load: FakeLoad;
    if (typeof arg === "string" || Array.isArray(arg)) {
      load = { select: splitFields(arg) };
    } else {
      const unknown = Object.keys(arg).filter((k) => k !== "select" && k !== "top" && k !== "skip");
      if (unknown.length > 0) throw new Error(`fake Word: unsupported load options ${unknown.join(",")}`);
      if (!collection && (arg.top !== undefined || arg.skip !== undefined)) {
        throw new Error(`fake Word: top/skip on non-collection ${type}`);
      }
      load = { select: splitFields(arg.select ?? []), top: arg.top, skip: arg.skip };
    }
    for (const field of load.select) {
      if (!allowed.has(field)) throw new Error(`fake Word: ${type}.${field} is not modelled`);
      const key = `${type}.${field}`;
      this.world.log.fieldLoads[key] = (this.world.log.fieldLoads[key] ?? 0) + 1;
    }
    return load;
  }
}

class Loaded {
  readonly #values = new Map<string, unknown>();

  constructor(readonly type: string) {}

  set(field: string, value: unknown): void {
    this.#values.set(field, value);
  }

  get<T>(field: string): T {
    if (!this.#values.has(field)) throw officeError("PropertyNotLoaded", `${this.type}.${field} is not loaded`);
    return this.#values.get(field) as T;
  }
}

class FakeClientResult<T> {
  #has = false;
  #value: T | undefined;

  resolve(value: T): void {
    this.#has = true;
    this.#value = value;
  }

  get value(): T {
    if (!this.#has) throw officeError("ValueNotLoaded", "ClientResult.value read before sync");
    return this.#value as T;
  }
}

function paragraphField(p: FakeParagraph, field: string): unknown {
  switch (field) {
    case "uniqueLocalId":
      return p.pid;
    case "text":
      return p.text;
    case "styleBuiltIn":
      return p.styleBuiltIn ?? "Normal";
    case "style":
      return p.style ?? "Normal";
    case "isListItem":
      return p.list !== undefined;
    case "tableNestingLevel":
      return p.tableNestingLevel ?? 0;
    default:
      throw new Error(`fake Word: Paragraph.${field} is not modelled`);
  }
}

/** A paragraph's list, a null object when it isn't a list item. */
class FakeList {
  readonly #loaded = new Loaded("List");
  #isNull: boolean | undefined;

  constructor(
    private readonly ctx: Ctx,
    private readonly paragraph: () => FakeParagraph,
  ) {}

  load(arg: LoadArg): this {
    const { select } = this.ctx.parseLoad("List", arg, LIST_FIELDS, false);
    this.ctx.queue(() => {
      const list = this.paragraph().list;
      this.#isNull = list === undefined;
      if (!list) return;
      for (const field of select) this.#loaded.set(field, list.id ?? 1);
    });
    return this;
  }

  get isNullObject(): boolean {
    if (this.#isNull === undefined) throw officeError("PropertyNotLoaded", "List.isNullObject is not loaded");
    return this.#isNull;
  }

  get id(): number {
    return this.#loaded.get("id");
  }
}

class FakeListItem {
  readonly #loaded = new Loaded("ListItem");
  #isNull: boolean | undefined;

  /** `stale`: it always reads as a null object and refuses a level, as the Mac's object for a new paragraph does. */
  constructor(
    private readonly ctx: Ctx,
    private readonly paragraph: () => FakeParagraph,
    private readonly stale = false,
  ) {}

  load(arg: LoadArg): this {
    const { select } = this.ctx.parseLoad("ListItem", arg, LIST_ITEM_FIELDS, false);
    this.ctx.queue(() => {
      const list = this.stale ? undefined : this.paragraph().list;
      this.#isNull = list === undefined;
      if (!list) return;
      for (const field of select) this.#loaded.set(field, field === "level" ? list.level : list.listString);
    });
    return this;
  }

  get isNullObject(): boolean {
    if (this.#isNull === undefined) throw officeError("PropertyNotLoaded", "ListItem.isNullObject is not loaded");
    return this.#isNull;
  }

  get level(): number {
    return this.#loaded.get("level");
  }

  set level(value: number) {
    this.ctx.queue(() => {
      if (this.stale) throw officeError("ItemNotFound", "fake Word: the new paragraph's list item isn't found");
      this.ctx.world.setListLevel(this.paragraph(), value);
    }, true);
  }

  get listString(): string {
    return this.#loaded.get("listString");
  }
}

class FakeParagraphProxy {
  readonly #loaded = new Loaded("Paragraph");
  #list: FakeList | undefined;
  #listItem: FakeListItem | undefined;
  #parentControl: FakeContentControl | undefined;
  /** `undefined` until the command that finds or creates the paragraph runs; `null` for a null object. */
  #model: FakeParagraph | null | undefined;

  /**
   * Without `model`, the paragraph is resolved by the queued command that finds or creates it. `inserted`: the
   * object `insertParagraph` returned.
   */
  constructor(
    private readonly ctx: Ctx,
    model?: FakeParagraph,
    private readonly inserted = false,
  ) {
    this.#model = model;
  }

  /** Called while a sync runs, by the command that finds or creates the paragraph; `null` makes a null object. */
  resolve(model: FakeParagraph | null): void {
    this.#model = model;
  }

  /** The paragraph; using one that is gone from the document throws, as Word fails the sync. */
  get model(): FakeParagraph {
    const model = this.#model;
    if (model === undefined) throw new Error("fake Word: paragraph used before the command that finds it ran");
    if (model === null) throw new Error("fake Word: using a null paragraph object is not modelled");
    if (!this.ctx.world.paragraphs.includes(model)) {
      throw officeError("ItemNotFound", "fake Word: the paragraph is gone");
    }
    return model;
  }

  get isNullObject(): boolean {
    if (this.#model === undefined) throw officeError("PropertyNotLoaded", "Paragraph.isNullObject is not loaded");
    return this.#model === null;
  }

  /** Whether this object misreads its list (`staleInsertedParagraph`). */
  get #stale(): boolean {
    const { init } = this.ctx.world;
    return this.inserted && (init.macLists === true || init.staleInsertedParagraph === true);
  }

  /** Called while a sync runs, for fields a collection load selected (from `source`, which defaults to `model`). */
  setLoaded(fields: string[], source: FakeParagraph = this.model): void {
    for (const field of fields) {
      this.#loaded.set(field, field === "isListItem" && this.#stale ? true : paragraphField(source, field));
    }
  }

  /** On a null object, loads nothing: its fields stay unread. */
  load(arg: LoadArg): this {
    const { select } = this.ctx.parseLoad("Paragraph", arg, PARAGRAPH_FIELDS, false);
    this.ctx.queue(() => {
      if (this.#model !== null) this.setLoaded(select);
    });
    return this;
  }

  get uniqueLocalId(): string {
    return this.#loaded.get("uniqueLocalId");
  }

  get text(): string {
    const text = this.#loaded.get<string>("text");
    this.ctx.world.log.textReads++;
    return text;
  }

  get styleBuiltIn(): string {
    return this.#loaded.get("styleBuiltIn");
  }

  set styleBuiltIn(value: string) {
    this.ctx.queue(() => this.ctx.world.setStyle(this.model, "styleBuiltIn", value), true);
  }

  get style(): string {
    return this.#loaded.get("style");
  }

  set style(value: string) {
    this.ctx.queue(() => this.ctx.world.setStyle(this.model, "style", value), true);
  }

  get isListItem(): boolean {
    return this.#loaded.get("isListItem");
  }

  get tableNestingLevel(): number {
    return this.#loaded.get("tableNestingLevel");
  }

  get listItemOrNullObject(): FakeListItem {
    return (this.#listItem ??= new FakeListItem(this.ctx, () => this.model, this.#stale));
  }

  get listOrNullObject(): FakeList {
    return (this.#list ??= new FakeList(this.ctx, () => this.model));
  }

  attachToList(listId: number, level: number): void {
    this.ctx.queue(() => this.ctx.world.attachToList(this.model, listId, level), true);
  }

  detachFromList(): void {
    this.ctx.queue(() => this.ctx.world.detachFromList(this.model, this.ctx.insertedThisSync.has(this.model)), true);
  }

  getNextOrNullObject(): FakeParagraphProxy {
    return this.#sibling(1);
  }

  getPreviousOrNullObject(): FakeParagraphProxy {
    return this.#sibling(-1);
  }

  #sibling(step: 1 | -1): FakeParagraphProxy {
    const sibling = new FakeParagraphProxy(this.ctx);
    this.ctx.queue(() => {
      const { paragraphs } = this.ctx.world;
      sibling.resolve(paragraphs[paragraphs.indexOf(this.model) + step] ?? null);
    });
    return sibling;
  }

  /** Only `"Before"` is modelled: on Mac, `"After"` hands this paragraph's id to the new one (probe). */
  insertParagraph(text: string, location: string): FakeParagraphProxy {
    if (location !== "Before") throw new Error(`fake Word: insertParagraph "${location}" is not modelled`);
    const created = new FakeParagraphProxy(this.ctx, undefined, true);
    this.ctx.queue(() => {
      const p = this.ctx.world.insertParagraph(this.model, text);
      this.ctx.insertedThisSync.add(p);
      created.resolve(p);
    }, true);
    return created;
  }

  delete(): void {
    this.ctx.queue(() => this.ctx.world.deleteParagraph(this.model), true);
  }

  /**
   * The canonical text; with `includeTextMarkedAsDeleted`, `Paragraph.text` (hidden text isn't modelled). Either
   * ends with the `paragraphMark`, if any.
   */
  getText(options?: { includeHiddenText?: boolean; includeTextMarkedAsDeleted?: boolean }): FakeClientResult<string> {
    this.ctx.world.log.getTextCalls.push(options);
    const result = new FakeClientResult<string>();
    const withDeletions = options?.includeTextMarkedAsDeleted === true;
    const mark = this.ctx.world.init.paragraphMark ?? "";
    this.ctx.queue(() => result.resolve((withDeletions ? this.model.text : canonicalOf(this.model)) + mark));
    return result;
  }

  search(text: string, options?: { matchCase?: boolean }): FakeRangeCollection {
    this.ctx.world.log.searches.push({ scope: this.model.pid, text, options });
    return new FakeRangeCollection(this.ctx, () => findHits(this.ctx.world, [this.model], text, options));
  }

  select(): void {
    this.ctx.queue(() => {
      this.ctx.world.log.selected = { pid: this.model.pid, text: canonicalOf(this.model) };
    });
  }

  get parentContentControlOrNullObject(): FakeContentControl {
    return (this.#parentControl ??= new FakeContentControl(this.ctx, this.model));
  }

  getTrackedChanges(): FakeTrackedChangeCollection {
    return new FakeTrackedChangeCollection(this.ctx, this.model);
  }

  /** The comments inserted on ranges in this paragraph. */
  getComments(): FakeCommentCollection {
    return new FakeCommentCollection(this.ctx, this.model);
  }

  getRange(location: "Start" | "Whole"): FakeRange {
    const range = new FakeRange(this.ctx);
    this.ctx.queue(() => {
      const end = location === "Start" ? 0 : canonicalOf(this.model).length;
      const anchor = this.ctx.world.anchor(this.model, 0, end);
      const whole = location === "Whole" ? { paragraph: true as const } : {};
      range.resolve({ paragraphs: [this.model], text: "", anchor, ...whole });
    });
    return range;
  }
}

class FakeParagraphCollection {
  #items: FakeParagraphProxy[] | undefined;

  constructor(
    private readonly ctx: Ctx,
    private readonly source: () => FakeParagraph[],
    private readonly isBody: boolean,
  ) {}

  load(arg: LoadArg): this {
    const load = this.ctx.parseLoad("Paragraph", arg, PARAGRAPH_FIELDS, true);
    if (this.isBody) this.ctx.world.log.bodyPageLoads.push(load);
    this.ctx.queue(() => {
      const skip = load.skip ?? 0;
      const all = this.source();
      const page = all.slice(skip, load.top === undefined ? undefined : skip + load.top);
      const relative = this.isBody && skip > 0 && this.ctx.world.init.relativeSkipIndexes === true;
      this.#items = page.map((model, i) => {
        const p = new FakeParagraphProxy(this.ctx, relative ? (all[i] ?? model) : model);
        p.setLoaded(load.select, model);
        return p;
      });
    });
    return this;
  }

  get items(): FakeParagraphProxy[] {
    if (!this.#items) throw officeError("PropertyNotLoaded", "ParagraphCollection.items is not loaded");
    return this.#items;
  }

  getFirst(): FakeParagraphProxy {
    const first = this.source()[0];
    if (!first) throw officeError("ItemNotFound", "ParagraphCollection.getFirst on an empty collection");
    return new FakeParagraphProxy(this.ctx, first);
  }
}

/**
 * A range's paragraphs and text; a range inside one paragraph also has a live `anchor`, which is its text. `whole`:
 * the body's whole range, logged as `"Whole"`.
 */
type RangeSpec = {
  paragraphs: FakeParagraph[];
  text: string;
  anchor?: Anchor;
  whole?: true;
  /** A paragraph's whole range (`Paragraph.getRange("Whole")`). */
  paragraph?: true;
  /** A tracked change's range: `true` when the change inserted or deleted its whole paragraph. */
  change?: { wholeParagraph: boolean };
};

function rangeText(spec: RangeSpec): string {
  return spec.anchor ? anchorText(spec.anchor) : spec.text;
}

type InsertLocation = "Replace" | "After" | "Before";

class FakeRange {
  readonly #loaded = new Loaded("Range");
  #paragraphs: FakeParagraphCollection | undefined;
  #spec: RangeSpec | undefined;

  /** Without `spec`, the range is resolved by the queued command that creates it. */
  constructor(
    private readonly ctx: Ctx,
    spec?: RangeSpec,
  ) {
    this.#spec = spec;
  }

  resolve(spec: RangeSpec): void {
    this.#spec = spec;
  }

  get #resolved(): RangeSpec {
    if (!this.#spec) throw new Error("fake Word: range used before the command that creates it ran");
    return this.#spec;
  }

  get #anchor(): Anchor {
    const { anchor } = this.#resolved;
    if (!anchor) throw new Error("fake Word: writing to a range that isn't inside one paragraph is not modelled");
    return anchor;
  }

  setLoaded(fields: string[]): void {
    for (const field of fields) this.#loaded.set(field, rangeText(this.#resolved));
  }

  load(arg: LoadArg): this {
    const { select } = this.ctx.parseLoad("Range", arg, RANGE_FIELDS, false);
    this.ctx.queue(() => this.setLoaded(select));
    return this;
  }

  get text(): string {
    return this.#loaded.get("text");
  }

  get paragraphs(): FakeParagraphCollection {
    return (this.#paragraphs ??= new FakeParagraphCollection(this.ctx, () => this.#resolved.paragraphs, false));
  }

  #mark(): { pid: string; text: string } {
    const first = this.#resolved.paragraphs[0];
    if (!first) throw new Error("fake Word: range without paragraphs");
    return { pid: first.pid, text: rangeText(this.#resolved) };
  }

  select(): void {
    this.ctx.queue(() => {
      this.ctx.world.log.selected = this.#mark();
    });
  }

  highlight(): void {
    this.ctx.queue(() => {
      const mark = this.#mark();
      this.ctx.world.log.highlighted = mark;
      this.ctx.world.log.highlights.push(this.#resolved.whole ? "Whole" : mark.text);
    });
  }

  removeHighlight(): void {
    this.ctx.queue(() => {
      this.ctx.world.log.removed.push(this.#resolved.whole ? "Whole" : rangeText(this.#resolved));
    });
  }

  insertText(text: string, location: InsertLocation): FakeRange {
    if (location !== "Replace" && location !== "After" && location !== "Before") {
      throw new Error(`fake Word: insertText "${String(location)}" is not modelled`);
    }
    const inserted = new FakeRange(this.ctx);
    this.ctx.queue(() => {
      const { paragraph, start, end } = this.#anchor;
      const [from, to]: [number, number] =
        location === "Replace" ? [start, end] : location === "After" ? [end, end] : [start, start];
      const anchor = this.ctx.world.write(paragraph, from, to, text);
      inserted.resolve({ paragraphs: [paragraph], text: "", anchor });
    }, true);
    return inserted;
  }

  delete(): void {
    this.ctx.queue(() => {
      const { paragraph, start, end } = this.#anchor;
      this.ctx.world.write(paragraph, start, end, "");
    }, true);
  }

  /**
   * Only a tracked change's range against a paragraph's whole range is modelled, by paragraph: "Equal" for a change
   * that inserted or deleted that whole paragraph, "Inside" for another change within it, "ContainsStart",
   * "ContainsEnd" or "Contains" for one spanning it and others, else "Before" or "After".
   */
  compareLocationWith(range: FakeRange): FakeClientResult<string> {
    const result = new FakeClientResult<string>();
    this.ctx.queue(() => {
      const change = this.#resolved;
      const other = range.#resolved;
      const target = other.paragraphs[0];
      if (change.change === undefined || other.paragraph !== true || target === undefined) {
        throw new Error("fake Word: compareLocationWith is modelled only for a tracked change and a paragraph");
      }
      const { paragraphs } = this.ctx.world;
      const at = paragraphs.indexOf(target);
      const first = paragraphs.indexOf(change.paragraphs[0] ?? target);
      const last = first + change.paragraphs.length - 1;
      if (at === -1 || first === -1) throw officeError("ItemNotFound", "fake Word: the range is gone");
      if (last < at) return result.resolve("Before");
      if (first > at) return result.resolve("After");
      if (first === at && last === at) return result.resolve(change.change.wholeParagraph ? "Equal" : "Inside");
      result.resolve(first === at ? "ContainsStart" : last === at ? "ContainsEnd" : "Contains");
    });
    return result;
  }

  insertComment(text: string): FakeCommentProxy {
    const comment = new FakeCommentProxy(this.ctx);
    this.ctx.queue(() => comment.resolve(this.ctx.world.addComment(this.#anchor, text)), true);
    return comment;
  }
}

class FakeCommentProxy {
  readonly #loaded = new Loaded("Comment");
  #model: CommentModel | undefined;
  #replies: FakeCommentReplyCollection | undefined;

  constructor(private readonly ctx: Ctx) {}

  resolve(model: CommentModel): void {
    this.#model = model;
  }

  setLoaded(fields: string[]): void {
    if (!this.#model) throw new Error("fake Word: comment loaded before it was inserted");
    for (const field of fields) this.#loaded.set(field, this.#model.id);
  }

  load(arg: LoadArg): this {
    const { select } = this.ctx.parseLoad("Comment", arg, COMMENT_FIELDS, false);
    this.ctx.queue(() => this.setLoaded(select));
    return this;
  }

  get id(): string {
    return this.#loaded.get("id");
  }

  get replies(): FakeCommentReplyCollection {
    return (this.#replies ??= new FakeCommentReplyCollection(this.ctx, () => {
      if (!this.#model) throw new Error("fake Word: comment replies loaded before it was inserted");
      return this.#model.replies;
    }));
  }

  /** As in Word, deletes the comment and its replies. */
  delete(): void {
    this.ctx.queue(() => {
      if (!this.#model) throw new Error("fake Word: comment deleted before it was inserted");
      this.ctx.world.deleteComment(this.#model);
    }, true);
  }
}

class FakeCommentReplyCollection {
  #items: { id: string }[] | undefined;

  constructor(
    private readonly ctx: Ctx,
    private readonly source: () => { id: string }[],
  ) {}

  load(arg: LoadArg): this {
    const load = this.ctx.parseLoad("CommentReply", arg, COMMENT_FIELDS, true);
    this.ctx.queue(() => {
      this.#items = pageOf(this.source(), load).map(({ id }) => ({ id }));
    });
    return this;
  }

  get items(): { id: string }[] {
    if (!this.#items) throw officeError("PropertyNotLoaded", "CommentReplyCollection.items is not loaded");
    return this.#items;
  }
}

class FakeCommentCollection {
  #items: FakeCommentProxy[] | undefined;

  constructor(
    private readonly ctx: Ctx,
    private readonly scope: FakeParagraph,
  ) {}

  load(arg: LoadArg): this {
    const load = this.ctx.parseLoad("Comment", arg, COMMENT_FIELDS, true);
    this.ctx.queue(() => {
      const all = this.ctx.world.comments.filter((c) => c.anchor.paragraph === this.scope);
      this.#items = pageOf(all, load).map((model) => {
        const comment = new FakeCommentProxy(this.ctx);
        comment.resolve(model);
        comment.setLoaded(load.select);
        return comment;
      });
    });
    return this;
  }

  get items(): FakeCommentProxy[] {
    if (!this.#items) throw officeError("PropertyNotLoaded", "CommentCollection.items is not loaded");
    return this.#items;
  }
}

class FakeRangeCollection {
  #items: FakeRange[] | undefined;

  constructor(
    private readonly ctx: Ctx,
    private readonly hits: () => RangeSpec[],
  ) {}

  load(arg: LoadArg): this {
    const load = this.ctx.parseLoad("Range", arg, RANGE_FIELDS, true);
    this.ctx.queue(() => {
      const skip = load.skip ?? 0;
      const page = this.hits().slice(skip, load.top === undefined ? undefined : skip + load.top);
      this.#items = page.map((spec) => {
        const r = new FakeRange(this.ctx, spec);
        r.setLoaded(load.select);
        return r;
      });
    });
    return this;
  }

  get items(): FakeRange[] {
    if (!this.#items) throw officeError("PropertyNotLoaded", "RangeCollection.items is not loaded");
    return this.#items;
  }
}

/** Word's non-wildcard search text: only the `^^` code (a literal caret) is modelled. */
function unescapeWordSearch(text: string): string {
  if (text.length > WORD_SEARCH_MAX) throw officeError("SearchStringInvalidOrTooLong", "search text too long");
  let out = "";
  for (let i = 0; i < text.length; i++) {
    const c = text.charAt(i);
    if (c !== "^") {
      out += c;
    } else if (text.charAt(i + 1) === "^") {
      out += "^";
      i++;
    } else {
      throw officeError("InvalidArgument", "fake Word: unescaped ^ search code");
    }
  }
  return out;
}

/** Like Word: left-to-right, non-overlapping matches, where NBSP and a space match each other. */
function findHits(
  world: World,
  paragraphs: FakeParagraph[],
  searchText: string,
  options?: { matchCase?: boolean },
): RangeSpec[] {
  const unescaped = unescapeWordSearch(searchText);
  if (unescaped.length === 0) throw officeError("InvalidArgument", "empty search text");
  const fold = (s: string) => (options?.matchCase ? s : s.toLowerCase()).replaceAll(NBSP, " ");
  const needle = fold(unescaped);
  const hits: RangeSpec[] = [];
  for (const p of paragraphs) {
    const text = canonicalOf(p);
    const haystack = fold(text);
    for (let at = haystack.indexOf(needle); at >= 0; at = haystack.indexOf(needle, at + needle.length)) {
      const anchor = world.anchor(p, at, at + needle.length);
      hits.push({ paragraphs: [p], text: anchorText(anchor), anchor });
    }
  }
  return hits;
}

/** A tracked change as listed: the paragraphs it spans, and its model in the first of them. */
type TrackedChangeSpec = {
  paragraphs: FakeParagraph[];
  type: "Added" | "Deleted";
  text: string;
  model: TrackedChangeModel;
};

function pageOf<T>(all: T[], load: FakeLoad): T[] {
  const skip = load.skip ?? 0;
  return all.slice(skip, load.top === undefined ? undefined : skip + load.top);
}

class FakeTrackedChange {
  readonly #loaded = new Loaded("TrackedChange");

  constructor(
    private readonly ctx: Ctx,
    private readonly spec: TrackedChangeSpec,
  ) {}

  setLoaded(fields: string[]): void {
    for (const field of fields) this.#loaded.set(field, field === "type" ? this.spec.type : this.spec.text);
  }

  get type(): string {
    return this.#loaded.get("type");
  }

  get text(): string {
    return this.#loaded.get("text");
  }

  getRange(): FakeRange {
    const wholeParagraph = this.ctx.world.coversParagraph(this.spec.model);
    const { paragraphs, text } = this.spec;
    return new FakeRange(this.ctx, { paragraphs, text, change: { wholeParagraph } });
  }

  reject(): void {
    const owner = this.spec.paragraphs[0];
    if (!owner) throw new Error("fake Word: tracked change without paragraphs");
    this.ctx.queue(() => this.ctx.world.reject(owner, this.spec.model), true);
  }
}

class FakeTrackedChangeCollection {
  #items: FakeTrackedChange[] | undefined;

  /** The body's tracked changes, or only those spanning `scope`. */
  constructor(
    private readonly ctx: Ctx,
    private readonly scope?: FakeParagraph,
  ) {}

  load(arg: LoadArg): this {
    const load = this.ctx.parseLoad("TrackedChange", arg, TRACKED_CHANGE_FIELDS, true);
    this.ctx.queue(() => {
      const all = this.ctx.world.paragraphs
        .flatMap((paragraph, i, paragraphs) =>
          (paragraph.trackedChanges ?? []).map(
            (model): TrackedChangeSpec => ({
              paragraphs: paragraphs.slice(i, i + (model.spans ?? 1)),
              type: model.type,
              text: model.text,
              model,
            }),
          ),
        )
        .filter((spec) => this.scope === undefined || spec.paragraphs.includes(this.scope))
        .filter((spec) => this.scope === undefined || !this.ctx.world.omitsFromParagraph(this.scope, spec.model));
      this.#items = pageOf(all, load).map((spec) => {
        const change = new FakeTrackedChange(this.ctx, spec);
        change.setLoaded(load.select);
        return change;
      });
    });
    return this;
  }

  get items(): FakeTrackedChange[] {
    if (!this.#items) throw officeError("PropertyNotLoaded", "TrackedChangeCollection.items is not loaded");
    return this.#items;
  }
}

/**
 * A content control wrapping exactly one paragraph (one per paragraph with `lockedControl` set). As a paragraph's
 * `parentContentControlOrNullObject`, it is a null object when the paragraph has no `lockedControl`.
 */
class FakeContentControl {
  readonly #loaded = new Loaded("ContentControl");
  readonly paragraphs: FakeParagraphCollection;
  #isNull: boolean | undefined;

  constructor(
    private readonly ctx: Ctx,
    private readonly model: FakeParagraph,
  ) {
    this.paragraphs = new FakeParagraphCollection(ctx, () => [model], false);
  }

  setLoaded(fields: string[]): void {
    this.#isNull = this.model.lockedControl === undefined;
    if (this.#isNull) return;
    for (const field of fields) this.#loaded.set(field, this.model.lockedControl === true);
  }

  load(arg: LoadArg): this {
    const { select } = this.ctx.parseLoad("ContentControl", arg, CONTENT_CONTROL_FIELDS, false);
    this.ctx.queue(() => this.setLoaded(select));
    return this;
  }

  get isNullObject(): boolean {
    if (this.#isNull === undefined) throw officeError("PropertyNotLoaded", "ContentControl.isNullObject is not loaded");
    return this.#isNull;
  }

  get cannotEdit(): boolean {
    return this.#loaded.get("cannotEdit");
  }
}

class FakeContentControlCollection {
  #items: FakeContentControl[] | undefined;

  constructor(
    private readonly ctx: Ctx,
    private readonly richTextOnly: boolean,
  ) {}

  load(arg: LoadArg): this {
    const load = this.ctx.parseLoad("ContentControl", arg, CONTENT_CONTROL_FIELDS, true);
    this.ctx.queue(() => {
      const all = this.ctx.world.paragraphs.filter(
        (p) => p.lockedControl !== undefined && (!this.richTextOnly || (p.controlType ?? "RichText") === "RichText"),
      );
      this.#items = pageOf(all, load).map((model) => {
        const control = new FakeContentControl(this.ctx, model);
        control.setLoaded(load.select);
        return control;
      });
    });
    return this;
  }

  get items(): FakeContentControl[] {
    if (!this.#items) throw officeError("PropertyNotLoaded", "ContentControlCollection.items is not loaded");
    return this.#items;
  }
}

class FakeBody {
  readonly paragraphs: FakeParagraphCollection;
  #contentControls: FakeContentControlCollection | undefined;

  constructor(private readonly ctx: Ctx) {
    this.paragraphs = new FakeParagraphCollection(ctx, () => ctx.world.paragraphs, true);
  }

  /** Rich text content controls only, as in Word. */
  get contentControls(): FakeContentControlCollection {
    return (this.#contentControls ??= new FakeContentControlCollection(this.ctx, true));
  }

  /** Content controls of every type (WordApi 1.5); filtering by `options.types` isn't modelled. */
  getContentControls(options?: unknown): FakeContentControlCollection {
    if (options !== undefined) throw new Error("fake Word: getContentControls options are not modelled");
    return new FakeContentControlCollection(this.ctx, false);
  }

  getTrackedChanges(): FakeTrackedChangeCollection {
    return new FakeTrackedChangeCollection(this.ctx);
  }

  getRange(location: "Whole"): FakeRange {
    if (location !== "Whole") throw new Error(`fake Word: body.getRange "${String(location)}" is not modelled`);
    const { paragraphs } = this.ctx.world;
    return new FakeRange(this.ctx, { paragraphs, text: paragraphs.map(canonicalOf).join("\r"), whole: true });
  }

  search(text: string, options?: { matchCase?: boolean }): FakeRangeCollection {
    this.ctx.world.log.searches.push({ scope: "body", text, options });
    return new FakeRangeCollection(this.ctx, () => findHits(this.ctx.world, this.ctx.world.paragraphs, text, options));
  }
}

class FakeDocument {
  readonly body: FakeBody;
  readonly #loaded = new Loaded("Document");

  constructor(private readonly ctx: Ctx) {
    this.body = new FakeBody(ctx);
  }

  load(arg: LoadArg): this {
    const { select } = this.ctx.parseLoad("Document", arg, DOCUMENT_FIELDS, false);
    this.ctx.queue(() => {
      for (const field of select) this.#loaded.set(field, this.ctx.world.trackingMode);
    });
    return this;
  }

  get changeTrackingMode(): string {
    return this.#loaded.get("changeTrackingMode");
  }

  set changeTrackingMode(mode: string) {
    if (!TRACKING_MODES.has(mode)) throw new Error(`fake Word: change tracking mode ${mode} is not modelled`);
    this.ctx.queue(() => {
      this.ctx.world.trackingMode = mode as TrackingMode;
      this.ctx.world.log.trackingModes.push(mode);
    });
  }

  getSelection(): FakeRange {
    const world = this.ctx.world;
    const selection = world.init.selection ?? { pids: [], text: "" };
    return new FakeRange(this.ctx, { paragraphs: selection.pids.map((pid) => world.paragraph(pid)), text: selection.text });
  }
}

export function createFakeWord(init: FakeWordInit): FakeWord {
  const world = new World(init);
  const run = async (batch: (context: Word.RequestContext) => Promise<unknown>) => {
    world.log.runs++;
    const ctx = new Ctx(world);
    const result = await batch(ctx as unknown as Word.RequestContext);
    if (ctx.pending.length > 0) throw new Error("fake Word: the batch ended with unsynced commands");
    return result;
  };
  const comments = (): FakeComment[] =>
    world.comments.map(({ id, text, anchor, replies }) => ({
      id,
      pid: anchor.paragraph.pid,
      text,
      anchor: anchorText(anchor),
      ...(replies.length > 0 ? { replies: replies.map((r) => r.text) } : {}),
    }));
  return {
    run: run as unknown as typeof Word.run,
    log: world.log,
    paragraph: (pid) => world.paragraph(pid),
    pids: () => world.paragraphs.map((p) => p.pid),
    comments,
    reply: (commentId, text) => world.reply(commentId, text),
  };
}
