/**
 * A hand-rolled fake of exactly the Word proxy surface `createOfficeWordDocument` uses. It keeps Office.js's
 * batching rules: loads, `getText` and `select`/`highlight` are queued and only take effect on `sync()`,
 * reading a property that wasn't loaded and synced throws `PropertyNotLoaded`, and a `ClientResult` has no
 * value until the next sync. `office-addin-mock` can't model collection paging (`load({ select, top, skip })`),
 * collection items, `ClientResult`s or search results, so it isn't used here.
 */

export type FakeParagraph = {
  pid: string;
  /** `Paragraph.text`, which in Word includes hidden text and text marked as deleted. */
  text: string;
  /** What `getText({ includeHiddenText: false, includeTextMarkedAsDeleted: false })` returns; defaults to `text`. */
  canonical?: string;
  styleBuiltIn?: string;
  style?: string;
  list?: { level: number; listString: string };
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
};

export type FakeLoad = { select: string[]; top?: number; skip?: number };

export type FakeWordLog = {
  runs: number;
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
};

export type FakeWord = { run: typeof Word.run; log: FakeWordLog };

type LoadArg = string | string[] | { select?: string | string[]; top?: number; skip?: number } | undefined;

const PARAGRAPH_FIELDS = new Set(["uniqueLocalId", "text", "styleBuiltIn", "style", "isListItem", "tableNestingLevel"]);
const LIST_ITEM_FIELDS = new Set(["level", "listString"]);
const RANGE_FIELDS = new Set(["text"]);
const TRACKED_CHANGE_FIELDS = new Set(["type", "text"]);
const CONTENT_CONTROL_FIELDS = new Set(["cannotEdit"]);
const WORD_SEARCH_MAX = 255;

function officeError(code: string, message: string): Error {
  return Object.assign(new Error(message), { name: "RichApi.Error", code });
}

function canonicalOf(p: FakeParagraph): string {
  return p.canonical ?? p.text;
}

function splitFields(fields: string | string[]): string[] {
  return (Array.isArray(fields) ? fields : fields.split(",")).map((f) => f.trim()).filter((f) => f.length > 0);
}

class World {
  readonly log: FakeWordLog = {
    runs: 0,
    syncs: 0,
    bodyPageLoads: [],
    fieldLoads: {},
    textReads: 0,
    getTextCalls: [],
    searches: [],
    selected: null,
    highlighted: null,
  };

  constructor(readonly init: FakeWordInit) {}

  paragraph(pid: string): FakeParagraph {
    const p = this.init.paragraphs.find((x) => x.pid === pid);
    if (!p) throw new Error(`fake Word: no paragraph ${pid}`);
    return p;
  }
}

class Ctx {
  readonly pending: (() => void)[] = [];
  readonly document: FakeDocument;

  constructor(readonly world: World) {
    this.document = new FakeDocument(this);
  }

  queue(f: () => void): void {
    this.pending.push(f);
  }

  sync(): Promise<void> {
    this.world.log.syncs++;
    for (const f of this.pending.splice(0)) f();
    return Promise.resolve();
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

class FakeListItem {
  readonly #loaded = new Loaded("ListItem");
  #isNull: boolean | undefined;

  constructor(
    private readonly ctx: Ctx,
    private readonly model: FakeParagraph,
  ) {}

  load(arg: LoadArg): this {
    const { select } = this.ctx.parseLoad("ListItem", arg, LIST_ITEM_FIELDS, false);
    this.ctx.queue(() => {
      const list = this.model.list;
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

  get listString(): string {
    return this.#loaded.get("listString");
  }
}

class FakeParagraphProxy {
  readonly #loaded = new Loaded("Paragraph");
  #listItem: FakeListItem | undefined;

  constructor(
    private readonly ctx: Ctx,
    readonly model: FakeParagraph,
  ) {}

  /** Called while a sync runs, for fields a collection load selected (from `source`, which defaults to `model`). */
  setLoaded(fields: string[], source: FakeParagraph = this.model): void {
    for (const field of fields) this.#loaded.set(field, paragraphField(source, field));
  }

  load(arg: LoadArg): this {
    const { select } = this.ctx.parseLoad("Paragraph", arg, PARAGRAPH_FIELDS, false);
    this.ctx.queue(() => this.setLoaded(select));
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

  get style(): string {
    return this.#loaded.get("style");
  }

  get isListItem(): boolean {
    return this.#loaded.get("isListItem");
  }

  get tableNestingLevel(): number {
    return this.#loaded.get("tableNestingLevel");
  }

  get listItemOrNullObject(): FakeListItem {
    return (this.#listItem ??= new FakeListItem(this.ctx, this.model));
  }

  getText(options?: unknown): FakeClientResult<string> {
    this.ctx.world.log.getTextCalls.push(options);
    const result = new FakeClientResult<string>();
    this.ctx.queue(() => result.resolve(canonicalOf(this.model)));
    return result;
  }

  search(text: string, options?: { matchCase?: boolean }): FakeRangeCollection {
    this.ctx.world.log.searches.push({ scope: this.model.pid, text, options });
    return new FakeRangeCollection(this.ctx, () => findHits([this.model], text, options));
  }

  select(): void {
    this.ctx.queue(() => {
      this.ctx.world.log.selected = { pid: this.model.pid, text: canonicalOf(this.model) };
    });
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

type RangeSpec = { paragraphs: FakeParagraph[]; text: string };

class FakeRange {
  readonly #loaded = new Loaded("Range");
  #paragraphs: FakeParagraphCollection | undefined;

  constructor(
    private readonly ctx: Ctx,
    private readonly spec: RangeSpec,
  ) {}

  setLoaded(fields: string[]): void {
    for (const field of fields) this.#loaded.set(field, this.spec.text);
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
    return (this.#paragraphs ??= new FakeParagraphCollection(this.ctx, () => this.spec.paragraphs, false));
  }

  #mark(): { pid: string; text: string } {
    const first = this.spec.paragraphs[0];
    if (!first) throw new Error("fake Word: range without paragraphs");
    return { pid: first.pid, text: this.spec.text };
  }

  select(): void {
    this.ctx.queue(() => {
      this.ctx.world.log.selected = this.#mark();
    });
  }

  highlight(): void {
    this.ctx.queue(() => {
      this.ctx.world.log.highlighted = this.#mark();
    });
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

function findHits(paragraphs: FakeParagraph[], searchText: string, options?: { matchCase?: boolean }): RangeSpec[] {
  const needle = unescapeWordSearch(searchText);
  if (needle.length === 0) throw officeError("InvalidArgument", "empty search text");
  const fold = (s: string) => (options?.matchCase ? s : s.toLowerCase());
  const hits: RangeSpec[] = [];
  for (const p of paragraphs) {
    const text = canonicalOf(p);
    const haystack = fold(text);
    for (let at = haystack.indexOf(fold(needle)); at >= 0; at = haystack.indexOf(fold(needle), at + needle.length)) {
      hits.push({ paragraphs: [p], text: text.slice(at, at + needle.length) });
    }
  }
  return hits;
}

type TrackedChangeSpec = { paragraphs: FakeParagraph[]; type: "Added" | "Deleted"; text: string };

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
    return new FakeRange(this.ctx, { paragraphs: this.spec.paragraphs, text: this.spec.text });
  }
}

class FakeTrackedChangeCollection {
  #items: FakeTrackedChange[] | undefined;

  constructor(private readonly ctx: Ctx) {}

  load(arg: LoadArg): this {
    const load = this.ctx.parseLoad("TrackedChange", arg, TRACKED_CHANGE_FIELDS, true);
    this.ctx.queue(() => {
      const all = this.ctx.world.init.paragraphs.flatMap((paragraph, i, paragraphs) =>
        (paragraph.trackedChanges ?? []).map(
          ({ type, text, spans }): TrackedChangeSpec => ({ paragraphs: paragraphs.slice(i, i + (spans ?? 1)), type, text }),
        ),
      );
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

/** A content control wrapping exactly one paragraph (one per paragraph with `lockedControl` set). */
class FakeContentControl {
  readonly #loaded = new Loaded("ContentControl");
  readonly paragraphs: FakeParagraphCollection;

  constructor(
    ctx: Ctx,
    private readonly model: FakeParagraph,
  ) {
    this.paragraphs = new FakeParagraphCollection(ctx, () => [model], false);
  }

  setLoaded(fields: string[]): void {
    for (const field of fields) this.#loaded.set(field, this.model.lockedControl === true);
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
      const all = this.ctx.world.init.paragraphs.filter(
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
    this.paragraphs = new FakeParagraphCollection(ctx, () => ctx.world.init.paragraphs, true);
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

  search(text: string, options?: { matchCase?: boolean }): FakeRangeCollection {
    this.ctx.world.log.searches.push({ scope: "body", text, options });
    return new FakeRangeCollection(this.ctx, () => findHits(this.ctx.world.init.paragraphs, text, options));
  }
}

class FakeDocument {
  readonly body: FakeBody;

  constructor(private readonly ctx: Ctx) {
    this.body = new FakeBody(ctx);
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
  return { run: run as unknown as typeof Word.run, log: world.log };
}
