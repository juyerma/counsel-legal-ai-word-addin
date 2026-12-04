import { Title3 } from "@fluentui/react-components";
import type { ApiClient } from "../api/apiClient";
import type { HostContext } from "../boot/boot";
import { t } from "../strings/t";

export type AppProps = { host: HostContext; api: ApiClient };

/** The booted pane. The header and the Ask panel come later. */
export function App({ host }: AppProps) {
  return (
    <main data-host-mode={host.mode}>
      <Title3 as="h1">{t("app.title")}</Title3>
    </main>
  );
}
