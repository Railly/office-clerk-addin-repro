import react from "@vitejs/plugin-react";
import { existsSync, readFileSync } from "node:fs";
import { homedir } from "node:os";
import { join } from "node:path";
import { defineConfig, type ServerOptions } from "vite";

const certDir = join(homedir(), ".office-addin-dev-certs");
const certPath = join(certDir, "localhost.crt");
const keyPath = join(certDir, "localhost.key");

const https: ServerOptions["https"] =
  existsSync(certPath) && existsSync(keyPath)
    ? {
        cert: readFileSync(certPath),
        key: readFileSync(keyPath)
      }
    : undefined;

export default defineConfig({
  plugins: [react()],
  build: {
    rollupOptions: {
      output: {
        inlineDynamicImports: true
      }
    }
  },
  server: {
    host: "localhost",
    port: 3000,
    strictPort: true,
    https
  },
  preview: {
    host: "localhost",
    port: 3000,
    strictPort: true,
    https
  }
});
