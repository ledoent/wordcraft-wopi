// Results: footprint and round-trip fidelity against the compose stack (BACKEND=collabora|wordcraft).
import { defineConfig } from '@playwright/test';

export default defineConfig({
  testDir: 'tests/bench',
  timeout: 600_000,
  expect: { timeout: 30_000 },
  workers: 1,
  reporter: [['list'], ['json', { outputFile: `test-results/bench-run-${process.env.BACKEND ?? 'wordcraft'}.json` }]],
  use: {
    launchOptions: { args: ['--use-angle=swiftshader', '--enable-unsafe-swiftshader', '--ignore-gpu-blocklist'] },
    trace: 'retain-on-failure',
  },
});
