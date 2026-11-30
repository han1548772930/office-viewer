import { defineConfig } from 'vite'

export default defineConfig({
  root: process.cwd(),
  publicDir: 'public',
  server: { hmr: false, fs: { allow: [process.cwd()] } },
})
