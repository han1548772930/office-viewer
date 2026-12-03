import { defineConfig } from '@playwright/test'
import { fileURLToPath } from 'node:url'

export default defineConfig({
  testDir: '.', testMatch: ['chart-sheet-view.spec.ts', 'sheet-chart-clipboard.spec.ts'], outputDir: '../../test-results/chart-sheet-view',
  workers: 1, timeout: 45_000, expect: { timeout: 10_000 }, reporter: 'list',
  use: { baseURL: 'http://127.0.0.1:4208', browserName: 'chromium', channel: 'msedge', headless: true,
    viewport: { width: 1400, height: 900 }, screenshot: 'off', video: 'off', trace: 'off' },
  webServer: { env: { OFFICE_BROWSER_TEST: '1' },
    command: 'pnpm --filter @office-studio/workbench dev --host 127.0.0.1 --port 4208 --strictPort',
    url: 'http://127.0.0.1:4208/', reuseExistingServer: !process.env.CI, timeout: 30_000,
    cwd: fileURLToPath(new URL('../..', import.meta.url)) },
})
