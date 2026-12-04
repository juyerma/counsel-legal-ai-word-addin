import "../styles.css";
import { isSetSupported } from "../core/office";

const statusEl = document.getElementById("status");
const say = (msg: string) => {
  if (statusEl) statusEl.textContent = msg;
};

void Office.onReady(() => {
  const payload = JSON.stringify({ v: 1, type: "probe.hello", href: location.href, hasOpener: !!window.opener });
  try {
    if (isSetSupported("DialogOrigin", "1.1")) {
      Office.context.ui.messageParent(payload, { targetOrigin: location.origin });
      say("Sent message to parent (with targetOrigin). This dialog should close.");
    } else {
      Office.context.ui.messageParent(payload);
      say("Sent message to parent (no DialogOrigin). This dialog should close.");
    }
  } catch (e) {
    say(`messageParent failed: ${e instanceof Error ? e.message : String(e)}`);
  }
});
