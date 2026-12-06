import { defineConfig } from 'vite'

export default defineConfig({
  worker: { format: 'es' },
  root: process.cwd(),
  publicDir: 'public',
  server: { hmr: false, fs: { allow: [process.cwd()] } },
})
