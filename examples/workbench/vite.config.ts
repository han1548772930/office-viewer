import vue from '@vitejs/plugin-vue'
import { defineConfig } from 'vite'
import { fileURLToPath } from 'node:url'
import { pdfOcrAssets } from './pdf-ocr-assets.ts'

const librarySource = fileURLToPath(new URL('../../packages/office-studio/src/index.ts', import.meta.url))
const libraryStyles = fileURLToPath(new URL('../../packages/office-studio/src/style.css', import.meta.url))

export default defineConfig({
  worker: { format: 'es' },
  plugins: [vue(), pdfOcrAssets()],
  publicDir: fileURLToPath(new URL('../../public', import.meta.url)),
  resolve: {
    dedupe: ['vue', 'pinia'],
    alias: [
      { find: '@office-studio/office-studio/style.css', replacement: libraryStyles },
      { find: '@office-studio/office-studio', replacement: librarySource },
    ],
  },
  server: {
    port: 5174,
    hmr: process.env.OFFICE_BROWSER_TEST === '1' ? false : undefined,
    watch: { ignored: ['**/target/**', '**/test-results/**', '**/.research.local/**'] },
  },
})
