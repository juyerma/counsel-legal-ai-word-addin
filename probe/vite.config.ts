import { fileURLToPath } from "node:url";
import path from "node:path";
import { defineConfig, type PluginOption, type ServerOptions } from "vite";
import basicSsl from "@vitejs/plugin-basic-ssl";
import { probeApi } from "./server/probeApi.ts";

const root = path.dirname(fileURLToPath(import.meta.url));
const PORT = 3100;

export default defineConfig(async ({ command }) => {
  // PROBE_INSECURE=1 → throwaway self-signed cert (for curl -k / headless checks).
  // Otherwise use the Office dev certs (run `npm run certs` once to trust them).
  const insecure = process.env.PROBE_INSECURE === "1";
  const plugins: PluginOption[] = [probeApi({ resultsDir: path.join(root, "results") })];
  let https: ServerOptions["https"];
  if (command === "serve") {
    if (insecure) {
      plugins.push(basicSsl({ name: "counsel-probe", domains: ["localhost"] }));
    } else {
      const devCerts = await import("office-addin-dev-certs");
      https = await devCerts.getHttpsServerOptions();
    }
  }
  const allowedHosts = process.env.PROBE_ALLOWED_HOSTS?.split(",").map((h) => h.trim()).filter(Boolean);

  return {
    plugins,
    server: { port: PORT, strictPort: true, https, ...(allowedHosts?.length ? { allowedHosts } : {}) },
    preview: { port: PORT, strictPort: true, https, ...(allowedHosts?.length ? { allowedHosts } : {}) },
    build: {
      target: "es2019",
      rolldownOptions: {
        input: {
          word: path.join(root, "word.html"),
          outlook: path.join(root, "outlook.html"),
          dialog: path.join(root, "dialog.html"),
        },
      },
    },
  };
});
