import { defineConfig, devices } from "@playwright/test";

/** Added to every port: worktrees running e2e at once each set their own (e.g. 100, 200). */
const OFFSET = Number(process.env.FOLI_E2E_PORT_OFFSET ?? 0);

/** Each app's e2e/ folder runs against its own dev server, in every engine. */
const APPS: {
  name: string;
  dir: string;
  filter: string;
  port: number;
  tests?: string;
  command?: string;
}[] = [
  { name: "spike", dir: "spikes/two-page", filter: "@folijs/spike-two-page", port: 5174 + OFFSET },
  { name: "playground", dir: "apps/playground", filter: "@folijs/playground", port: 5175 + OFFSET },
  { name: "site", dir: "apps/site", filter: "@folijs/site", port: 5178 + OFFSET },
  // The site as deployed: built, then served by `vite preview`.
  {
    name: "site-build",
    dir: "apps/site",
    tests: "apps/site/e2e-build",
    filter: "@folijs/site",
    port: 5179 + OFFSET,
    command: `pnpm --filter @folijs/site build && pnpm --filter @folijs/site preview --port ${5179 + OFFSET} --strictPort`,
  },
];
const BROWSERS = [
  { name: "chromium", device: devices["Desktop Chrome"] },
  { name: "firefox", device: devices["Desktop Firefox"] },
  { name: "webkit", device: devices["Desktop Safari"] },
];

export default defineConfig({
  testIgnore: "**/node_modules/**",
  fullyParallel: true,
  // Unbounded workers starve the machine (Firefox compositor errors, timing-dependent failures).
  workers: 4,
  // In the Release workflow's runner (slower than a desktop): the WebKit timing tests listed
  // under "Known flaky tests" (docs/contributing.md) get one more try and twice the time.
  ...(process.env.GITHUB_ACTIONS ? { retries: 1, timeout: 60_000 } : {}),
  reporter: [["list"]],
  use: { trace: "retain-on-failure" },
  // Project names: "<app>-<browser>", e.g. `pnpm test:e2e --project=playground-firefox`.
  projects: APPS.flatMap((app) =>
    BROWSERS.map((browser) => ({
      name: `${app.name}-${browser.name}`,
      testDir: app.tests ?? `${app.dir}/e2e`,
      use: { ...browser.device, baseURL: `http://localhost:${app.port}` },
    })),
  ),
  webServer: APPS.map((app) => ({
    command: app.command ?? `pnpm --filter ${app.filter} dev --port ${app.port} --strictPort`,
    url: `http://localhost:${app.port}`,
    // Never another checkout's server on the same port (a worktree's, a dev server left open):
    // a port in use fails the run instead of testing other code.
    reuseExistingServer: false,
  })),
});
