import { defineConfig } from '@playwright/test'
import { fileURLToPath } from 'node:url'

const sharedBaseURL = process.env.OFFICE_DOCS_BASE_URL

export default defineConfig({
  testDir: '.', testMatch: 'document-modal-focus*.spec.ts',
  outputDir: '../../test-results/document-modal-focus',
  timeout: 90_000, workers: 1, retries: 0, reporter: 'list',
  use: { baseURL: sharedBaseURL ?? 'http://127.0.0.1:4202', browserName: 'chromium', channel: 'msedge', headless: true,
    viewport: { width: 1440, height: 900 }, actionTimeout: 10_000 },
  webServer: sharedBaseURL ? undefined : { env: { OFFICE_BROWSER_TEST: '1' },
    command: 'pnpm exec vite --host 127.0.0.1 --port 4202 --strictPort',
    url: 'http://127.0.0.1:4202/packages/office-studio/tests/fixtures/document-structured-workbench.html',
    reuseExistingServer: !process.env.CI, timeout: 30_000, cwd: fileURLToPath(new URL('../..', import.meta.url)) },
})
