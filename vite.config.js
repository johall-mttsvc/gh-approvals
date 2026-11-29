import react from "@vitejs/plugin-react";
import fs from "fs";
import { defineConfig } from "vite";

// Set by Agents Toolkit (devTool/install devCert) via .localConfigs when debugging locally.
const { SSL_CRT_FILE, SSL_KEY_FILE } = process.env;

export default defineConfig({
  plugins: [react()],
  base: "/gh-approvals/",
  define: {
    __APP_VERSION__: JSON.stringify(JSON.parse(fs.readFileSync("./package.json", "utf8")).version),
  },
  esbuild: {
    tsconfigRaw: fs.readFileSync("./tsconfig.app.json"),
  },
  server: {
    port: 53000,
    strictPort: true,
    https:
      SSL_CRT_FILE && SSL_KEY_FILE
        ? { cert: fs.readFileSync(SSL_CRT_FILE), key: fs.readFileSync(SSL_KEY_FILE) }
        : undefined,
  },
});
