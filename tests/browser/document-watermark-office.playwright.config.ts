import { defineConfig } from '@playwright/test'
import { fileURLToPath } from 'node:url'

const sharedBaseURL = process.env.OFFICE_DOCS_BASE_URL

export default defineConfig({
  testDir: '.', testMatch: 'document-watermark-office.spec.ts',
  outputDir: process.env.OFFICE_DOCS_WORD_REPORT ? '../../test-results/document-watermark-office/reopen'
    : '../../test-results/document-watermark-office/browser',
  timeout: 120_000, workers: 1, reporter: 'list',
  use: { baseURL: sharedBaseURL ?? 'http://127.0.0.1:4201', browserName: 'chromium', channel: 'msedge', headless: true },
  webServer: sharedBaseURL ? undefined : { env: { OFFICE_BROWSER_TEST: '1' },
    command: 'pnpm exec vite --host 127.0.0.1 --port 4201 --strictPort',
    url: 'http://127.0.0.1:4201/packages/office-studio/tests/fixtures/document-watermark-office.html',
    reuseExistingServer: !process.env.CI, timeout: 30_000, cwd: fileURLToPath(new URL('../..', import.meta.url)) },
})
