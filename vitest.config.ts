import { defineConfig } from "vitest/config";

export default defineConfig({
  // Pin root so the Vitest VS Code/Cursor explorer does not walk up to "/"
  // (Fatal Error: Attempted to get parent of root folder "/").
  // See https://github.com/vitest-dev/vscode/issues/657
  root: import.meta.dirname,
  test: {
    include: ["tests/**/*.test.ts"],
    environment: "node",
    testTimeout: 30_000,
    sequence: { concurrent: false },
  },
});
