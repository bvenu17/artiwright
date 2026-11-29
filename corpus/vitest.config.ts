import { configDefaults, defineConfig } from "vitest/config";

// The build compiles the tests into dist/ too; run only the sources.
export default defineConfig({
  test: { exclude: [...configDefaults.exclude, "dist/**"] },
});
