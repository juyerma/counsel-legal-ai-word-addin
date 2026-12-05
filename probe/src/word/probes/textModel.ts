import { attempt, serializeError } from "../../core/errors";
import { diffTokens, stripParagraphMark, textRecord, tokenize } from "../../core/text";
import { ALL_FIXTURE_PARAGRAPHS, resolveFixtures, type FixtureKey } from "../fixtures";
import { has, wordProbe } from "../util";

type VariantName =
  | "paragraphText"
  | "getText"
  | "getTextHidden"
  | "getTextDeleted"
  | "getTextBoth"
  | "getTextBothPascalCase"
  | "reviewedCurrent"
  | "reviewedOriginal";

interface Queued {
  key: FixtureKey;
  p: Word.Paragraph;
  results: Partial<Record<Exclude<VariantName, "paragraphText">, OfficeExtension.ClientResult<string>>>;
  tokens: Word.RangeCollection | null;
}

function queue(key: FixtureKey, p: Word.Paragraph): Queued {
  p.load("text");
  const results: Queued["results"] = {};
  if (has.getTextOptions()) {
    results.getText = p.getText();
    results.getTextHidden = p.getText({ includeHiddenText: true });
    results.getTextDeleted = p.getText({ includeTextMarkedAsDeleted: true });
    results.getTextBoth = p.getText({ includeHiddenText: true, includeTextMarkedAsDeleted: true });
    // The typings also accept PascalCase keys; record whether the host honours them.
    results.getTextBothPascalCase = p.getText({ IncludeHiddenText: true, IncludeTextMarkedAsDeleted: true });
  }
  if (has.tracking()) {
    const r = p.getRange();
    results.reviewedCurrent = r.getReviewedText("Current");
    results.reviewedOriginal = r.getReviewedText("Original");
  }
  const tokens = has.lists() ? p.getTextRanges([" "], false).load("items/text") : null;
  return { key, p, results, tokens };
}

function analyse(q: Queued) {
  const variants: Partial<Record<VariantName, string>> = { paragraphText: q.p.text };
  for (const [name, cr] of Object.entries(q.results) as Array<[VariantName, OfficeExtension.ClientResult<string>]>) {
    variants[name] = cr.value;
  }
  const rawTokens = q.tokens ? q.tokens.items.map((t) => t.text) : null;
  const mark = rawTokens ? stripParagraphMark(rawTokens) : null;
  const wordTokens = mark?.tokens ?? null;
  const perVariant: Record<string, unknown> = {};
  const matchingVariants: VariantName[] = [];
  for (const [name, text] of Object.entries(variants) as Array<[VariantName, string]>) {
    const ours = tokenize(text);
    const diff = wordTokens ? diffTokens(wordTokens, ours) : null;
    if (diff?.allEqual) matchingVariants.push(name);
    perVariant[name] = {
      ...textRecord(text),
      ourTokenCount: ours.length,
      ourJoinEqualsText: ours.join("") === text,
      wordJoinEqualsText: wordTokens ? wordTokens.join("") === text : null,
      tokenDiff: diff,
    };
  }
  const primary = wordTokens ? diffTokens(wordTokens, tokenize(q.p.text)) : null;
  return {
    key: q.key,
    tokensMatch: primary?.allEqual ?? null,
    wordJoinEqualsText: wordTokens ? wordTokens.join("") === q.p.text : null,
    paragraphMarkOnLastToken: mark?.stripped ?? null,
    matchingVariants,
    differsFromParagraphText: (Object.entries(variants) as Array<[VariantName, string]>)
      .filter(([, t]) => t !== q.p.text)
      .map(([n]) => n),
    wordTokens: rawTokens ? rawTokens.map((t) => textRecord(t)?.esc ?? "") : null,
    variants: perVariant,
  };
}

export const textModelProbe = wordProbe({
  id: "word.text.model",
  title: "Text model: Paragraph.text vs getText/getReviewedText vs tokens",
  group: "Word · text model",
  requires: [["WordApi", "1.3"]],
  async run() {
    const data: Record<string, unknown> = {};
    const analysed = await Word.run(async (context) => {
      const paragraphs = await resolveFixtures(context, ALL_FIXTURE_PARAGRAPHS);
      const queued = ALL_FIXTURE_PARAGRAPHS.map((k) => queue(k, paragraphs[k]));
      const batch = await attempt(() => context.sync());
      data.singleSync = batch.ok;
      if (batch.ok) return queued.map(analyse);
      data.batchError = batch.error;
      // Read-only, so re-reading per fixture is safe; isolates which fixture/API fails.
      const out: unknown[] = [];
      for (const key of ALL_FIXTURE_PARAGRAPHS) {
        const q = queue(key, paragraphs[key]);
        try {
          await context.sync();
          out.push(analyse(q));
        } catch (e) {
          out.push({ key, error: serializeError(e) });
        }
      }
      return out;
    });
    data.fixtures = analysed;
    const rows = analysed as Array<{ key: string; tokensMatch?: boolean | null }>;
    const mismatched = rows.filter((r) => r.tokensMatch === false).map((r) => r.key);
    const matched = rows.filter((r) => r.tokensMatch === true).length;
    return {
      status: "info",
      summary: `Word tokens (paragraph mark dropped) == our tokens(Paragraph.text) in ${matched}/${rows.length}; mismatch: ${mismatched.join(", ") || "none"}`,
      data,
    };
  },
});
