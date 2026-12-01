import { defineConfig } from 'vitest/config'

// Pixel inspection is opt-in; ordinary unit/component runs remain behavioral.
export default defineConfig({
  test: {
    include: ['packages/office-studio/tests/browser/**/*.spec.{js,ts}'],
    environment: 'node',
    pool: 'forks',
    maxWorkers: 1,
    fileParallelism: false,
    testTimeout: 60_000,
    hookTimeout: 60_000,
  },
})
