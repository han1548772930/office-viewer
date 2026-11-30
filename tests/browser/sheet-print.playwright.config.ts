import { defineConfig } from '@playwright/test'
import { fileURLToPath } from 'node:url'
export default defineConfig({
  testDir: '.', testMatch: 'sheet-print.spec.ts', outputDir: '../../test-results/sheet-print', timeout: 60000, workers: 1, reporter: 'list',
  use: { baseURL: 'http://127.0.0.1:4208', browserName: 'chromium', channel: 'msedge', headless: true, viewport: { width: 1440, height: 1000 }, permissions: ['clipboard-read', 'clipboard-write'] },
  webServer: {
    env: { OFFICE_BROWSER_TEST: '1' }, command: 'pnpm exec vite --host 127.0.0.1 --port 4208 --strictPort', url: 'http://127.0.0.1:4208/', reuseExistingServer: !process.env.CI, timeout: 30000, cwd: fileURLToPath(new URL('../..', import.meta.url)) },
})
