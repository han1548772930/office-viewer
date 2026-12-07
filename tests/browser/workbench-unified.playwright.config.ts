import { defineConfig } from '@playwright/test'
import officeWorkbench from './office-workbench.playwright.config'

/** Default workbench suites that are independent of native Office roundtrips. */
export default defineConfig({
  ...officeWorkbench,
  testMatch: [
    'office-workbench.spec.ts', 'office-collaboration.spec.ts', 'office-programmatic-roundtrip.spec.ts', 'office-sync-journal.spec.ts', 'office-worker-smoke.spec.ts',
    'document-workbench.spec.ts', 'sheet-quick-validation.spec.ts',
    'sheet-view-toolbar.spec.ts', 'sheet-print.spec.ts',
    'sheet-outline-workbench.spec.ts', 'sheet-outline-dialogs.spec.ts',
  ],
  outputDir: '../../test-results/workbench-unified',
  timeout: 60_000,
})
