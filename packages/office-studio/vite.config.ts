import vue from '@vitejs/plugin-vue'
import { defineConfig } from 'vite'

export default defineConfig({
  worker: { format: 'es' },
  plugins: [vue()],
  experimental: {
    renderBuiltUrl(filename, { type, hostType }) {
      // Locale files travel with the library, including when its chunks are
      // served from a nested path or a CDN instead of the application's root.
      if (type === 'asset' && hostType === 'js' && /\.generated(?:-[\w-]+)?\.json$/.test(filename)) {
        return { relative: true }
      }
    },
  },
  build: {
    emptyOutDir: false,
    cssCodeSplit: false,
    lib: {
      entry: 'src/index.ts',
      formats: ['es'],
      fileName: 'office-studio',
      cssFileName: 'office-studio',
    },
    rollupOptions: {
      external: ['vue', 'pinia', 'antdv-next', 'lucide-vue-next', /^antdv-next\//, /^lucide-vue-next\//],
      output: { globals: { vue: 'Vue', pinia: 'Pinia' } },
    },
  },
})
