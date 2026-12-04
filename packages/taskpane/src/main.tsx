import { StrictMode } from "react";
import { createRoot } from "react-dom/client";
import { BootGate } from "./app/BootGate";
import { bootHost, loadServiceConfig } from "./boot/boot";

const boot = () => bootHost(window);
const loadConfig = () => loadServiceConfig((input, init) => fetch(input, init));
// Dev and e2e only: BootGate ignores it unless the host boots in fake mode.
const scenario = new URLSearchParams(window.location.search).get("scenario") ?? undefined;

const container = document.getElementById("root");
if (container) {
  createRoot(container).render(
    <StrictMode>
      <BootGate boot={boot} loadConfig={loadConfig} scenario={scenario} />
    </StrictMode>,
  );
}
