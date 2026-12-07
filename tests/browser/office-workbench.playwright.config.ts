import { defineConfig } from '@playwright/test'
import { fileURLToPath } from 'node:url'

const workspaceRoot = fileURLToPath(new URL('../..', import.meta.url))

export default defineConfig({
  testDir: '.',
  testMatch: ['office-workbench.spec.ts', 'office-collaboration.spec.ts', 'office-programmatic-roundtrip.spec.ts', 'office-sync-journal.spec.ts'],
  outputDir: '../../test-results/office-workbench',
  fullyParallel: false,
  workers: 1,
  timeout: 45_000,
  expect: { timeout: 8_000 },
  reporter: 'list',
  use: {
    baseURL: 'http://127.0.0.1:4193',
    browserName: 'chromium',
    channel: 'msedge',
    headless: true,
    viewport: { width: 1440, height: 1000 },
    screenshot: 'off',
    video: 'off',
    trace: { mode: 'retain-on-failure', screenshots: false, snapshots: true, sources: false },
  },
  webServer: {
    env: { OFFICE_BROWSER_TEST: '1' },
    command: 'pnpm --filter @office-studio/workbench dev --host 127.0.0.1 --port 4193 --strictPort',
    url: 'http://127.0.0.1:4193/',
    reuseExistingServer: !process.env.CI,
    timeout: 30_000,
    cwd: workspaceRoot,
  },
})
