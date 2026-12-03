import { defineConfig } from '@playwright/test'
import chartUnified from './chart-unified.playwright.config'

export default defineConfig({ ...chartUnified, testMatch: ['chart-pivot-create-observed.diagnostic.ts'],
  outputDir: '../../test-results/unified-validation-2026-12-03/chart-pivot-create-observed-traces' })
