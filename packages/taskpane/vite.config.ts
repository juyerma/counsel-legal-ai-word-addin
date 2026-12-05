import path from "node:path";
import { fileURLToPath } from "node:url";
import basicSsl from "@vitejs/plugin-basic-ssl";
import react from "@vitejs/plugin-react";
import { defineConfig, type PluginOption, type ServerOptions, type UserConfig } from "vite";
import { AGENT_ORIGIN, configPlugin } from "./src/boot/configPlugin.ts";

const root = path.dirname(fileURLToPath(import.meta.url));

export default defineConfig(async ({ command }): Promise<UserConfig> => {
  const plugins: PluginOption[] = [react(), configPlugin()];
  let https: ServerOptions["https"];
  if (command === "serve") {
    // COUNSEL_INSECURE=1 → a throwaway self-signed cert (browser fake mode, curl -k, e2e). Otherwise the Office dev
    // certs, which Office trusts (installed on first use).
    if (process.env.COUNSEL_INSECURE === "1") {
      plugins.push(basicSsl({ name: "counsel-dev", domains: ["localhost"] }));
    } else {
      const devCerts = await import("office-addin-dev-certs");
      https = await devCerts.getHttpsServerOptions();
    }
  }

  return {
    plugins,
    server: {
      port: 3000,
      strictPort: true,
      https,
      // The pane and the API share this origin, so nothing is shared cross-origin: with Vite's default CORS
      // policy, any page on a localhost origin could read /config.json (the dev token) and preflight /api.
      cors: false,
      fs: {
        // Vite's defaults, plus the agent's dev token directory.
        deny: [
          ".env",
          ".env.*",
          "*.{crt,pem,key,p12,pfx,cer,der}",
          ".npmrc",
          ".yarnrc.yml",
          "**/.git/**",
          "**/.counsel/**",
        ],
      },
      proxy: {
        // The agent, on plain HTTP behind this HTTPS origin. http-proxy streams responses, so SSE isn't buffered.
        "/api": { target: AGENT_ORIGIN, rewrite: (p) => p.replace(/^\/api/, "") },
      },
    },
    build: {
      target: "es2019",
      outDir: "dist/web",
      rolldownOptions: { input: { word: path.join(root, "word.html") } },
    },
  };
});
