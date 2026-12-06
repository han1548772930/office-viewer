import vue from '@vitejs/plugin-vue'
import { defineConfig } from 'vite'

// The internal SSR fixture servers run concurrently across test workers.
const testServer = process.env.VITEST === 'true' || process.env.OFFICE_BROWSER_TEST === '1'
export default defineConfig({
  worker: { format: 'es' },
  plugins: [vue()],
  server: {
    hmr: testServer ? false : undefined,
    ws: testServer ? false : undefined,
    watch: { ignored: ['**/target/**', '**/test-results/**', '**/.research.local/**'] },
  },
})
