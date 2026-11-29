import { fileURLToPath } from "node:url";
import { defineConfig } from "vitest/config";

// Tests write TSX against this package's own runtime.
export default defineConfig({
  esbuild: { jsx: "automatic", jsxImportSource: "@artiwright/compose" },
  resolve: {
    alias: {
      "@artiwright/compose/jsx-runtime": fileURLToPath(new URL("./src/jsx-runtime.ts", import.meta.url)),
      "@artiwright/compose/jsx-dev-runtime": fileURLToPath(new URL("./src/jsx-runtime.ts", import.meta.url)),
    },
  },
});
