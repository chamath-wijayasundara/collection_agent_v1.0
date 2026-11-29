import fs from "node:fs";
import os from "node:os";
import path from "node:path";
import { defineConfig } from "vite";
import basicSsl from "@vitejs/plugin-basic-ssl";

// Office's web view trusts the certificates from `npm run certs` (office-addin-dev-certs); Vite's self-signed one
// is only a fallback for Excel on the web.
function devCerts(): { key: Buffer; cert: Buffer } | null {
  const dir = path.join(os.homedir(), ".office-addin-dev-certs");
  const key = path.join(dir, "localhost.key");
  const cert = path.join(dir, "localhost.crt");
  return fs.existsSync(key) && fs.existsSync(cert) ? { key: fs.readFileSync(key), cert: fs.readFileSync(cert) } : null;
}

export default defineConfig(({ command }) => {
  const certs = command === "serve" ? devCerts() : null;
  return {
    plugins: certs ? [] : [basicSsl()],
    build: { target: "es2022", rollupOptions: { input: "taskpane.html" } },
    server: {
      port: 3100,
      strictPort: true,
      https: certs ?? undefined,
      // The pane calls /api/... on its own https origin; Vite forwards to the Python API (no mixed content, no CORS).
      proxy: {
        "/api": {
          target: process.env.API_TARGET ?? "http://127.0.0.1:8000",
          changeOrigin: true,
          rewrite: (p: string) => p.replace(/^\/api/, ""),
        },
      },
    },
    test: { environment: "node", include: ["tests/**/*.test.ts"] },
  };
});
