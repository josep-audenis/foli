import { defineConfig, devices } from "@playwright/test";

/**
 * Page agreement with Word (`pnpm corpus:pages`): each corpus document laid out by Foli and
 * compared, paragraph by paragraph, with the page Word puts it on, and page by page with Word's
 * PDF when `FOLI_WORD_PDF` names a folder of them. Not part of `pnpm check`: the numbers depend
 * on the fonts installed. See corpus/README.md.
 */
const PORT = 5176 + Number(process.env.FOLI_E2E_PORT_OFFSET ?? 0);

export default defineConfig({
  testDir: "apps/playground/word",
  testMatch: "**/*.word.ts",
  // The corpus run's renderer pass has a config of its own (`pnpm corpus:render`).
  testIgnore: "**/corpus.word.ts",
  workers: 1,
  reporter: [["list"]],
  projects: [
    {
      name: "chromium",
      use: { ...devices["Desktop Chrome"], baseURL: `http://localhost:${PORT}` },
    },
  ],
  webServer: {
    command: `pnpm --filter @folijs/playground dev --port ${PORT} --strictPort`,
    url: `http://localhost:${PORT}`,
    // Never another checkout's server on the same port (a worktree's, a dev server left open):
    // a port in use fails the run instead of testing other code.
    reuseExistingServer: false,
  },
});
