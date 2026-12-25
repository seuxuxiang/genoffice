import { fileURLToPath, URL } from 'node:url'
import react from '@vitejs/plugin-react'
import { defineConfig } from 'vite'

const rendererRoot = fileURLToPath(new URL('./src/renderer', import.meta.url))

/**
 * Browser build of the docs editor.
 *
 * Kept separate from `vite.renderer.config.ts` (the Electron renderer) because
 * this one runs without preload: `web-main.tsx` installs the HTTP host first.
 */
export default defineConfig({
  root: rendererRoot,
  plugins: [react()],
  server: {
    host: '127.0.0.1',
    port: 5180,
    strictPort: true,
    proxy: {
      '/api': 'http://127.0.0.1:8787',
    },
  },
  build: {
    outDir: fileURLToPath(new URL('./out/web', import.meta.url)),
    emptyOutDir: true,
    rollupOptions: {
      input: fileURLToPath(new URL('./src/renderer/web.html', import.meta.url)),
    },
  },
})
