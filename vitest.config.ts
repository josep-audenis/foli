import { defaultClientConditions, defaultServerConditions } from "vite";
import { defineConfig } from "vitest/config";

export default defineConfig({
  resolve: { conditions: ["@folijs/source", ...defaultClientConditions] },
  ssr: { resolve: { conditions: ["@folijs/source", ...defaultServerConditions] } },
  test: {
    // Half the cores: a worker per core (19 on a 20-thread, 16 GB machine) ran out of memory with
    // the jsdom suites, and the docx imports' time bounds and timeouts failed under it (39.1).
    maxWorkers: "50%",
    include: [
      "packages/*/src/**/*.test.{ts,tsx}",
      "spikes/*/src/**/*.test.ts",
      "apps/*/src/**/*.test.ts",
      "scripts/*.test.mjs",
      "scripts/corpus/*.test.mjs",
    ],
  },
});
