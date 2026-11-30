import { defineConfig } from '@playwright/test'
import production from './production-office-io.playwright.config.ts'

export default defineConfig(production, {
  testMatch: ['native-office-roundtrip.spec.ts'],
  outputDir: '../../test-results/native-office-browser',
})
