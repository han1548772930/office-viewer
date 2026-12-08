import { defineConfig } from '@playwright/test'
import officeWorkbench from './office-workbench.playwright.config'

/** Default workbench suites that are independent of native Office roundtrips. */
export default defineConfig({
  ...officeWorkbench,
  testMatch: [
    'office-workbench.spec.ts', 'office-collaboration.spec.ts', 'office-programmatic-roundtrip.spec.ts', 'office-sync-journal.spec.ts',
    'document-workbench.spec.ts', 'document-comparison.spec.ts', 'document-mail-merge-mapping.spec.ts',
    'document-native-editing-protection.spec.ts', 'document-spelling.spec.ts',
    'sheet-quick-validation.spec.ts', 'sheet-cell-editing.spec.ts', 'sheet-checkbox-feedback.spec.js', 'sheet-validation-cell.spec.js',
    'sheet-rich-text-input.spec.js', 'sheet-cell-inline-format.spec.js', 'sheet-format-painter.spec.js',
    'sheet-sparkline-settings.spec.js', 'sheet-sparkline-preparation.spec.js', 'sheet-slicer-drawing.spec.js',
    'slicer-settings-ui.spec.js', 'slicer-connections-ui.spec.js', 'timeline-settings-ui.spec.js', 'slicer-member-worker.spec.js',
    'sheet-native-slicer-roundtrip.spec.js',
    'pivot-chart-ui.spec.js', 'pivot-values-position-ui.spec.js', 'sheet-drawing-workbench.spec.js',
    'sheet-toolbar.spec.ts', 'sheet-data-toolbar.spec.ts', 'docs-toolbar-table.spec.ts', 'feature-panels.spec.ts',
    'sheet-view-toolbar.spec.ts', 'sheet-print.spec.ts',
    'sheet-outline-workbench.spec.ts', 'sheet-outline-dialogs.spec.ts',
  ],
  outputDir: '../../test-results/workbench-unified',
  timeout: 60_000,
})
