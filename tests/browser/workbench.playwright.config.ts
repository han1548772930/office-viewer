import { defineConfig } from '@playwright/test'
import { fileURLToPath } from 'node:url'

const workspaceRoot = fileURLToPath(new URL('../..', import.meta.url))

export default defineConfig({
  testDir: '.',
  testMatch: [
    'document-workbench.spec.ts',
    'document-comparison.spec.ts',
    'document-mail-merge-mapping.spec.ts',
    'document-native-editing-protection.spec.ts',
    'document-spelling.spec.ts',
  ],
  outputDir: '../../test-results/document-workbench',
  timeout: 60_000,
  expect: { timeout: 10_000 },
  reporter: 'list',
  use: {
    baseURL: 'http://127.0.0.1:4191',
    browserName: 'chromium',
    channel: 'msedge',
    headless: true,
    viewport: { width: 1440, height: 1000 },
  },
  webServer: {
    env: { OFFICE_BROWSER_TEST: '1' },
    command: 'pnpm exec vite --host 127.0.0.1 --port 4191 --strictPort',
    url: 'http://127.0.0.1:4191/',
    reuseExistingServer: !process.env.CI,
    timeout: 30_000,
    cwd: fileURLToPath(new URL('../../examples/workbench', import.meta.url)),
  },
})
