import vue from '@vitejs/plugin-vue'
import { defineConfig } from 'vite'

// https://vite.dev/config/
export default defineConfig({
  plugins: [vue()],
  server: {
    hmr: process.env.OFFICE_BROWSER_TEST === '1' ? false : undefined,
    watch: { ignored: ['**/target/**', '**/test-results/**', '**/.research.local/**'] },
  },
})
