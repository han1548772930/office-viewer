import { fileURLToPath } from 'node:url'
import { basename, resolve } from 'node:path'
import { defineConfig } from 'vite'

const workspaceRoot = fileURLToPath(new URL('../..', import.meta.url))
const benchmark = basename(process.argv[1] ?? 'benchmark')

export default defineConfig({
  worker: { format: 'es' },
  root: workspaceRoot,
  publicDir: resolve(workspaceRoot, 'public'),
  cacheDir: resolve(workspaceRoot, 'test-results/vite-cache/benchmarks', benchmark),
  optimizeDeps: { entries: ['tests/benchmarks/*.html'] },
  server: { fs: { allow: [workspaceRoot] }, watch: null, hmr: false },
  logLevel: 'error',
})
