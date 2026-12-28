import { defineConfig, devices } from "@playwright/test";

const inBrowser = /browser\.spec\.ts$/;

export default defineConfig({
  testDir: "tests",
  fullyParallel: true,
  reporter: "list",
  projects: [
    { name: "node", testIgnore: inBrowser },
    { name: "chromium", testMatch: inBrowser, use: devices["Desktop Chrome"] },
    { name: "firefox", testMatch: inBrowser, use: devices["Desktop Firefox"] },
    { name: "webkit", testMatch: inBrowser, use: devices["Desktop Safari"] },
  ],
});
