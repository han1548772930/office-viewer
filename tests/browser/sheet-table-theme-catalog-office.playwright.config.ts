import { defineConfig } from '@playwright/test'
import { fileURLToPath } from 'node:url'

export default defineConfig({
  testDir: '.', testMatch: 'sheet-table-theme-catalog-office.spec.ts', outputDir: '../../test-results/sheet-table-theme-catalog-office',
  timeout: 60_000, workers: 1, reporter: 'list',
  use: { baseURL: 'http://127.0.0.1:4199', browserName: 'chromium', channel: 'msedge', headless: true },
  webServer: {
    env: { OFFICE_BROWSER_TEST: '1' }, command: 'pnpm exec vite --host 127.0.0.1 --port 4199 --strictPort',
    url: 'http://127.0.0.1:4199/', reuseExistingServer: !process.env.CI,
    timeout: 30_000, cwd: fileURLToPath(new URL('../..', import.meta.url)) },
})
