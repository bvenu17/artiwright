/// <reference types="vitest/config" />
import path from "node:path";
import tailwindcss from "@tailwindcss/vite";
import react from "@vitejs/plugin-react";
import { type ProxyOptions, defineConfig } from "vite";

// The ADK server (app/fast_api_app.py). Override with BACKEND_URL=http://127.0.0.1:8010 npm run dev.
const backend = process.env.BACKEND_URL ?? "http://127.0.0.1:8000";

// Same paths on both sides (no rewrite). /run_sse is a text/event-stream: ask any proxy in front of
// us not to buffer it, so each event reaches the browser as soon as the agent emits it.
const proxy: ProxyOptions = {
  target: backend,
  changeOrigin: true,
  configure: (server) => {
    server.on("proxyRes", (res) => {
      if (String(res.headers["content-type"] ?? "").startsWith("text/event-stream")) {
        res.headers["cache-control"] = "no-cache, no-transform";
        res.headers["x-accel-buffering"] = "no";
      }
    });
  },
};

export default defineConfig({
  base: "/",
  plugins: [react(), tailwindcss()],
  resolve: {
    alias: { "@": path.resolve(import.meta.dirname, "src") },
  },
  server: {
    port: 5173,
    proxy: { "/api": proxy, "/apps": proxy, "/run_sse": proxy },
  },
  build: {
    outDir: "dist",
    emptyOutDir: true,
    rollupOptions: {
      output: {
        // Vendor code in its own long-cached chunks.
        manualChunks(id) {
          if (!id.includes("node_modules")) return undefined;
          if (/[\\/]node_modules[\\/](react|react-dom|scheduler)[\\/]/.test(id)) return "react";
          if (/[\\/]node_modules[\\/](@radix-ui|@floating-ui)[\\/]/.test(id)) return "radix";
          if (/[\\/]node_modules[\\/](lucide-react)[\\/]/.test(id)) return undefined;
          return "vendor";
        },
      },
    },
  },
  test: {
    environment: "node",
    include: ["src/**/*.test.ts"],
  },
});
