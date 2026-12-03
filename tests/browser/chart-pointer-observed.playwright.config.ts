import { defineConfig } from '@playwright/test'
import base from './chart-unified.playwright.config'
export default defineConfig({...base,testMatch:['chart-pointer-observed.diagnostic.ts']})
