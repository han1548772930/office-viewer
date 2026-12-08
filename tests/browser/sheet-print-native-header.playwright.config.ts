import { defineConfig } from '@playwright/test'
import base from './office-workbench.playwright.config'
export default defineConfig({ ...base, testMatch: 'sheet-print-native-header.spec.js', timeout: 120_000,
  outputDir: '../../test-results/sheet-print-native-header', webServer: { ...base.webServer, reuseExistingServer: false } })
