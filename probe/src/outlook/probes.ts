import { attempt } from "../core/errors";
import { isSetSupported } from "../core/office";
import type { Probe } from "../core/types";
import { asyncCall, extensionOf, mailboxSets, mailItem, mailMode, outlookProbe, round, timed } from "./mailbox";

export const outlookEnvProbe: Probe = {
  id: "outlook.env",
  title: "Mailbox item, mode and host diagnostics",
  host: "outlook",
  group: "Outlook · environment",
  async run() {
    const item = mailItem();
    const d = Office.context?.mailbox?.diagnostics;
    const sets = mailboxSets();
    const highest = Object.entries(sets).filter(([, v]) => v).map(([k]) => k).pop() ?? null;
    const data = {
      itemNull: !item,
      itemType: item ? String(item.itemType) : null,
      mode: mailMode(item),
      diagnostics: d ? { hostName: d.hostName, hostVersion: d.hostVersion, OWAView: d.OWAView ?? null } : null,
      mailboxSets: sets,
      highestMailbox: highest,
    };
    return {
      status: "info",
      summary: `${d?.hostName ?? "?"} ${d?.hostVersion ?? "?"}; item ${data.itemNull ? "null" : `${data.itemType} (${data.mode})`}; Mailbox ${highest ?? "-"}`,
      data,
    };
  },
};

export const readBodyProbe = outlookProbe({
  id: "outlook.read.body",
  title: "Read body as text and HTML (lengths + timing only)",
  group: "Outlook · read",
  mode: "read",
  async run(_ctx, item) {
    const text = await timed(() => asyncCall<string>((cb) => item.body.getAsync(Office.CoercionType.Text, cb)));
    const html = await timed(() => asyncCall<string>((cb) => item.body.getAsync(Office.CoercionType.Html, cb)));
    const shape = (r: typeof text) => ({ ok: r.ok, ms: r.ms, length: r.ok ? (r.value ?? "").length : null, error: r.error });
    const data = { text: shape(text), html: shape(html) };
    return {
      status: text.ok && html.ok ? "pass" : "fail",
      summary: `text ${data.text.length ?? "err"} chars in ${text.ms} ms; html ${data.html.length ?? "err"} chars in ${html.ms} ms`,
      data,
    };
  },
});

export const readAttachmentsProbe = outlookProbe({
  id: "outlook.read.attachments",
  title: "Attachment metadata and getAttachmentContentAsync",
  group: "Outlook · read",
  mode: "read",
  async run(_ctx, item) {
    const atts = item.attachments ?? [];
    const list = atts.map((a) => ({ extension: extensionOf(a.name), size: a.size, attachmentType: String(a.attachmentType), isInline: a.isInline }));
    const data: Record<string, unknown> = { count: atts.length, attachments: list };
    const first = atts.find((a) => !a.isInline);
    if (!first) {
      data.content = "no non-inline attachment on this message";
    } else if (!isSetSupported("Mailbox", "1.8")) {
      data.content = "Mailbox 1.8 not supported";
    } else {
      const r = await timed(() => asyncCall<Office.AttachmentContent>((cb) => item.getAttachmentContentAsync(first.id, cb)));
      data.content = r.ok && r.value ? { ok: true, format: String(r.value.format), contentLength: r.value.content.length, ms: r.ms } : { ok: false, ms: r.ms, error: r.error };
    }
    return { status: "info", summary: `${atts.length} attachment(s); content: ${JSON.stringify(data.content).slice(0, 80)}`, data };
  },
});

export const concurrencyProbe = outlookProbe({
  id: "outlook.concurrency",
  title: "Six concurrent Mailbox async calls",
  group: "Outlook · environment",
  async run(_ctx, item) {
    const mode = mailMode(item);
    const call =
      mode === "read"
        ? () => asyncCall<Office.CustomProperties>((cb) => item.loadCustomPropertiesAsync(cb)).then(() => undefined)
        : () => asyncCall<string>((cb) => item.subject.getAsync(cb)).then(() => undefined);
    const t0 = performance.now();
    const results = await Promise.all(Array.from({ length: 6 }, (_, i) => attempt(call).then((r) => ({ i, ok: r.ok, ms: r.ms, error: r.ok ? undefined : r.error }))));
    const failures = results.filter((r) => !r.ok).length;
    return {
      status: failures ? "fail" : "pass",
      summary: `${mode === "read" ? "loadCustomPropertiesAsync" : "subject.getAsync"} ×6: ${6 - failures} ok, ${failures} failed`,
      data: { api: mode === "read" ? "loadCustomPropertiesAsync" : "subject.getAsync", totalMs: round(performance.now() - t0), results },
    };
  },
});

export const notificationsProbe = outlookProbe({
  id: "outlook.notifications",
  title: "Notification messages: limit, replace, remove",
  group: "Outlook · environment",
  async run(_ctx, item) {
    const nm = item.notificationMessages;
    const details = (n: number, message: string): Office.NotificationMessageDetails => ({
      type: Office.MailboxEnums.ItemNotificationMessageType.InformationalMessage,
      message,
      icon: "Icon.16x16",
      persistent: false,
    });
    const adds: unknown[] = [];
    for (let i = 1; i <= 6; i++) {
      const r = await attempt(() => asyncCall<void>((cb) => nm.addAsync(`probe${i}`, details(i, `Counsel probe notification ${i}`), cb)));
      adds.push({ key: `probe${i}`, ok: r.ok, error: r.ok ? undefined : r.error });
    }
    const replace = await attempt(() => asyncCall<void>((cb) => nm.replaceAsync("probe1", details(1, "Counsel probe notification 1 (replaced)"), cb)));
    const all = isSetSupported("Mailbox", "1.3")
      ? await attempt(() => asyncCall<Office.NotificationMessageDetails[]>((cb) => nm.getAllAsync({}, cb)))
      : null;
    const removes: unknown[] = [];
    for (let i = 1; i <= 6; i++) {
      const r = await attempt(() => asyncCall<void>((cb) => nm.removeAsync(`probe${i}`, cb)));
      removes.push({ key: `probe${i}`, ok: r.ok, error: r.ok ? undefined : r.error });
    }
    const failedAdds = (adds as Array<{ ok: boolean; key: string; error?: { name?: string } }>).filter((a) => !a.ok);
    return {
      status: "info",
      summary: `added ${6 - failedAdds.length}/6 (failed: ${failedAdds.map((f) => `${f.key}:${f.error?.name ?? "?"}`).join(", ") || "none"}); replace ${replace.ok ? "ok" : "failed"}`,
      data: {
        adds,
        replace: replace.ok ? { ok: true } : { ok: false, error: replace.error },
        countAfterReplace: all ? (all.ok ? all.value.length : { error: all.error }) : "Mailbox 1.3 not supported",
        removes,
      },
    };
  },
});

export const naaProbe: Probe = {
  id: "outlook.naa",
  title: "Nested app authentication availability",
  host: "outlook",
  group: "Outlook · environment",
  async run() {
    const supported = isSetSupported("NestedAppAuth", "1.1");
    return { status: "info", summary: `NestedAppAuth 1.1 supported: ${supported}`, data: { nestedAppAuth11: supported } };
  },
};

export const itemChangedProbe: Probe = {
  id: "outlook.itemChanged",
  title: "ItemChanged event with a pinned task pane",
  host: "outlook",
  group: "Outlook · read",
  requires: [["Mailbox", "1.5"]],
  interactive: { instructions: "Pin the task pane (pin icon), click Start, then select a different message within 30 s." },
  async run(ctx) {
    const t0 = performance.now();
    let resolveFired: (v: { ms: number }) => void = () => undefined;
    const fired = new Promise<{ ms: number }>((r) => (resolveFired = r));
    const handler = () => resolveFired({ ms: round(performance.now() - t0) });
    const add = await attempt(() => asyncCall<void>((cb) => Office.context.mailbox.addHandlerAsync(Office.EventType.ItemChanged, handler, cb)));
    if (!add.ok) return { status: "error", summary: "addHandlerAsync(ItemChanged) failed", data: { addError: add.error } };
    const timeout = new Promise<null>((r) => setTimeout(() => r(null), 30_000));
    ctx.status("Select a different message…");
    const got = await Promise.race([fired, timeout]);
    const item = mailItem();
    const remove = await attempt(() => asyncCall<void>((cb) => Office.context.mailbox.removeHandlerAsync(Office.EventType.ItemChanged, cb)));
    const data = {
      fired: !!got,
      ms: got?.ms ?? null,
      newItemNull: got ? !item : null,
      newItemType: got && item ? String(item.itemType) : null,
      newMode: got ? mailMode(item) : null,
      removeHandler: remove.ok ? true : remove.error,
    };
    return { status: got ? "pass" : "fail", summary: got ? `fired after ${got.ms} ms; new item ${data.newItemNull ? "null" : data.newItemType}` : "did not fire within 30 s", data };
  },
};

export const replyFormProbe = outlookProbe({
  id: "outlook.reply.form",
  title: "Open a reply form (never sends)",
  group: "Outlook · read",
  mode: "read",
  interactive: { instructions: "This opens a reply form with an HTML body (and a tiny probe.txt attachment on Mailbox 1.15). It will NOT send. Click Start, then discard the draft." },
  async run(_ctx, item) {
    const htmlBody = "<p>Counsel probe</p>";
    let path: string;
    let r: Awaited<ReturnType<typeof attempt>>;
    if (isSetSupported("Mailbox", "1.15")) {
      path = "displayReplyFormAsync(htmlBody + base64 attachment)";
      r = await attempt(() =>
        asyncCall<void>((cb) =>
          item.displayReplyFormAsync(
            { htmlBody, attachments: [{ type: Office.MailboxEnums.AttachmentType.Base64, name: "probe.txt", base64file: btoa("probe") }] },
            cb,
          ),
        ),
      );
    } else if (isSetSupported("Mailbox", "1.9")) {
      path = "displayReplyFormAsync(htmlBody)";
      r = await attempt(() => asyncCall<void>((cb) => item.displayReplyFormAsync({ htmlBody }, cb)));
    } else {
      path = "displayReplyForm(htmlBody)";
      r = await attempt(() => item.displayReplyForm(htmlBody));
    }
    return { status: r.ok ? "pass" : "fail", summary: `${path}: ${r.ok ? "ok" : "failed"}`, data: { path, ok: r.ok, ms: r.ms, error: r.ok ? undefined : r.error } };
  },
});
