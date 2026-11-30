// The compose suite: real Nextcloud 33 + richdocuments 10.3.2 (compose/compose.yaml) with
// BACKEND=collabora or BACKEND=wordcraft. Start the stack first: bash compose/up.sh <backend>.
import { defineConfig } from '@playwright/test';

export default defineConfig({
  testDir: 'tests/e2e',
  timeout: 300_000,
  expect: { timeout: 30_000 },
  workers: 1,
  retries: process.env.CI ? 1 : 0,
  reporter: [['list'], ['html', { open: 'never', outputFolder: `playwright-report/${process.env.BACKEND ?? 'wordcraft'}` }], ['json', { outputFile: `test-results/e2e-${process.env.BACKEND ?? 'wordcraft'}.json` }]],
  use: {
    launchOptions: { args: ['--use-angle=swiftshader', '--enable-unsafe-swiftshader', '--ignore-gpu-blocklist'] },
    trace: 'retain-on-failure',
    screenshot: 'only-on-failure',
  },
});
