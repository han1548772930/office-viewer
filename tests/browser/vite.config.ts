import { defineConfig } from 'vite'

export default defineConfig({
  worker: { format: 'es' },
  root: process.cwd(),
  publicDir: 'public',
  // This server owns only these Worker fixtures; avoid scanning every editor test page.
  optimizeDeps: { entries: ['tests/browser/compute-runtime.html', 'tests/browser/chart-chord-worker.html'] },
  server: { hmr: false, fs: { allow: [process.cwd()] },
    watch: { ignored: ['**/target/**', '**/test-results/**', '**/.research.local/**', '**/.codex-artifacts/**'] } },
})
