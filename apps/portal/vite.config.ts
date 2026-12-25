import { defineConfig } from 'vite'

// standalone SPA served at `/` by apps/api
export default defineConfig({
  root: '.',
  base: './',
  build: {
    outDir: '../../out/web/portal',
    emptyOutDir: true,
  },
  server: {
    port: Number(process.env.PORTAL_DEV_PORT) || 5180,
    strictPort: true,
    proxy: {
      '/api': 'http://127.0.0.1:8787',
    },
  },
})
