// Fast browser tests: the built shim and the real WordCraft editor against a fake Nextcloud
// (tests/harness/fake-nextcloud.ts). No Docker. The compose suite is playwright.config.ts.
import { defineConfig } from '@playwright/test';

export default defineConfig({
  testDir: 'tests/e2e-fake',
  timeout: 180_000,
  expect: { timeout: 30_000 },
  workers: 1,
  reporter: [['list'], ['html', { open: 'never', outputFolder: 'playwright-report/fake' }]],
  use: {
    viewport: { width: 1200, height: 800 },
    launchOptions: { args: ['--use-angle=swiftshader', '--enable-unsafe-swiftshader', '--ignore-gpu-blocklist'] },
    trace: 'retain-on-failure',
  },
  webServer: [
    { command: 'node tests/harness/start-shim.mjs', url: 'http://127.0.0.1:9980/healthz', reuseExistingServer: false, timeout: 60_000 },
    { command: 'node --import tsx tests/harness/fake-nextcloud.ts', url: 'http://127.0.0.1:9800/test/log', reuseExistingServer: false, timeout: 60_000 },
  ],
});
