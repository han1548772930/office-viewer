import vue from '@vitejs/plugin-vue'
import { defineConfig } from 'vitest/config'

export default defineConfig({
  plugins: [vue()],
  test: {
    include: ['packages/office-studio/tests/**/*.test.{js,ts}'],
    exclude: ['**/*.browser.test.{js,ts}', '**/tests/browser/**'],
    environment: 'node',
    pool: 'forks',
    maxWorkers: 4,
    testTimeout: 30_000,
    hookTimeout: 30_000,
  },
})
