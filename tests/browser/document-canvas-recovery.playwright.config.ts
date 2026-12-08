import { defineConfig } from '@playwright/test'
import docs from './document-modal-focus.playwright.config'

export default defineConfig({ ...docs, testMatch: 'document-canvas-recovery.spec.ts',
  outputDir: '../../test-results/document-canvas-recovery', use: { ...docs.use, deviceScaleFactor: 1.25 } })
