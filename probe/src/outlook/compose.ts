import { attempt } from "../core/errors";
import { isSetSupported } from "../core/office";
import { asyncCall, outlookProbe, type MailItem } from "./mailbox";

/** getSelectedDataAsync resolves { data, sourceProperty } at runtime; the typings say any. */
interface SelectedData {
  data?: unknown;
  sourceProperty?: unknown;
}

async function selection(item: MailItem): Promise<Record<string, unknown>> {
  const one = async (coercion: Office.CoercionType) => {
    const r = await attempt(() => asyncCall<SelectedData>((cb) => item.getSelectedDataAsync(coercion, {}, cb)));
    if (!r.ok) return { ok: false, ms: r.ms, error: r.error };
    const v = r.value;
    return {
      ok: true,
      ms: r.ms,
      valueType: typeof v,
      keys: v && typeof v === "object" ? Object.keys(v) : null,
      sourceProperty: typeof v?.sourceProperty === "string" ? v.sourceProperty : null,
      dataLength: typeof v?.data === "string" ? v.data.length : null,
    };
  };
  return { text: await one(Office.CoercionType.Text), html: await one(Office.CoercionType.Html) };
}

export const composeSelectionProbe = outlookProbe({
  id: "outlook.compose.selection",
  title: "getSelectedDataAsync in body and subject",
  group: "Outlook · compose",
  mode: "compose",
  interactive: { instructions: "Select some text in the message BODY, then click Start." },
  async run(ctx, item) {
    const data: Record<string, unknown> = { body: await selection(item) };
    const go = await ctx.prompt("Now select some text in the SUBJECT line, then click Continue.");
    data.subject = go ? await selection(item) : "skipped";
    const b = data.body as { text: { sourceProperty?: string | null } };
    const s = data.subject as { text?: { sourceProperty?: string | null } } | string;
    return {
      status: "info",
      summary: `body sourceProperty=${String(b.text.sourceProperty)}; subject sourceProperty=${typeof s === "string" ? s : String(s.text?.sourceProperty)}`,
      data,
    };
  },
});

export const composeInsertProbe = outlookProbe({
  id: "outlook.compose.insert",
  title: "Insert text at the cursor (body.setSelectedDataAsync)",
  group: "Outlook · compose",
  mode: "compose",
  interactive: { instructions: "This inserts the text “[Counsel probe]” at the cursor in the message body. Click into the body, then click Start." },
  async run(_ctx, item) {
    const type = await attempt(() => asyncCall<Office.CoercionType>((cb) => item.body.getTypeAsync(cb)));
    const set = await attempt(() =>
      asyncCall<void>((cb) => item.body.setSelectedDataAsync("[Counsel probe]", { coercionType: Office.CoercionType.Text }, cb)),
    );
    return {
      status: set.ok ? "pass" : "fail",
      summary: `body type=${type.ok ? String(type.value) : "error"}; setSelectedDataAsync ${set.ok ? "ok" : "failed"}`,
      data: { bodyType: type.ok ? String(type.value) : { error: type.error }, insert: set.ok ? { ok: true, ms: set.ms } : { ok: false, error: set.error } },
    };
  },
});

export const composeSessionDataProbe = outlookProbe({
  id: "outlook.compose.sessionData",
  title: "sessionData set/get/remove round trip",
  group: "Outlook · compose",
  mode: "compose",
  requires: [["Mailbox", "1.11"]],
  async run(_ctx, item) {
    const sd = item.sessionData;
    const key = "counselProbe";
    const value = JSON.stringify({ v: 1, at: Date.now() });
    const set = await attempt(() => asyncCall<void>((cb) => sd.setAsync(key, value, cb)));
    const get = await attempt(() => asyncCall<string>((cb) => sd.getAsync(key, cb)));
    const remove = await attempt(() => asyncCall<void>((cb) => sd.removeAsync(key, cb)));
    const getAfter = await attempt(() => asyncCall<string>((cb) => sd.getAsync(key, cb)));
    const roundTrip = get.ok && get.value === value;
    return {
      status: set.ok && roundTrip && remove.ok ? "pass" : "fail",
      summary: `set ${set.ok ? "ok" : "failed"}, round trip ${roundTrip}, remove ${remove.ok ? "ok" : "failed"}`,
      data: {
        set: set.ok ? { ok: true, ms: set.ms } : { ok: false, error: set.error },
        get: get.ok ? { ok: true, ms: get.ms, equal: roundTrip, length: get.value.length } : { ok: false, error: get.error },
        remove: remove.ok ? { ok: true, ms: remove.ms } : { ok: false, error: remove.error },
        getAfterRemove: getAfter.ok ? { ok: true, valueLength: getAfter.value?.length ?? null } : { ok: false, error: getAfter.error },
        mailbox111: isSetSupported("Mailbox", "1.11"),
      },
    };
  },
});
