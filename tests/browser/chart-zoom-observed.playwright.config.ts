import { defineConfig } from '@playwright/test'
import base from './chart-unified.playwright.config'
export default defineConfig({...base,testMatch:['chart-zoom-observed.diagnostic.ts']})
