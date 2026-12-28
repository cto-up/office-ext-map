import { defineConfig, devices } from "@playwright/test";

const engines = {
  chromium: { ...devices["Desktop Chrome"] },
  webkit: { ...devices["Desktop Safari"] },
};
/** The tests that measure time run after the others, one at a time. */
const timed = /slow computer/;

export default defineConfig({
  testDir: "test/browser",
  fullyParallel: true,
  use: { timezoneId: "Europe/Paris" },
  projects: [
    { name: "chromium", use: engines.chromium, grepInvert: timed },
    { name: "webkit", use: engines.webkit, grepInvert: timed },
    {
      name: "speed-chromium",
      use: engines.chromium,
      grep: timed,
      workers: 1,
      dependencies: ["chromium", "webkit"],
    },
    {
      name: "speed-webkit",
      use: engines.webkit,
      grep: timed,
      workers: 1,
      dependencies: ["speed-chromium"],
    },
  ],
});
