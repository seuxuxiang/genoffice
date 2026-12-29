import { defineConfig } from 'vite'

// 由 apps/api 提供在 `/` 的独立 SPA
export default defineConfig({
  base: './',
  build: {
    outDir: '../../out/web/portal',
    emptyOutDir: true,
  },
  server: {
    port: Number(process.env.PORTAL_DEV_PORT) || 5180,
    proxy: { '/api': 'http://127.0.0.1:8787' },
  },
})
