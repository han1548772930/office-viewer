import { defineConfig } from '@playwright/test'
import chartWorkbench from './chart-workbench.playwright.config'

/** All default chart behavior suites share one fresh source workbench. */
export default defineConfig({
  ...chartWorkbench,
  testMatch: ['chart-*.spec.ts'],
  testIgnore: ['chart-chord-worker.spec.ts'],
  outputDir: '../../test-results/chart-unified',
  workers: 1,
  fullyParallel: false,
  use: {
    ...chartWorkbench.use,
    screenshot: 'off',
    video: 'off',
    trace: { mode: 'retain-on-failure', screenshots: false, snapshots: true, sources: false },
  },
})
