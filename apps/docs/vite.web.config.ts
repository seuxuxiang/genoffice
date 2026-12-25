import { resolve } from 'node:path'
import react from '@vitejs/plugin-react'
import { defineConfig } from 'vite'

// Standalone web build served by @genoffice/api: one HTML entry, hashed assets.
const localAlias = {
  '@genoffice/docx-engine/lazy-media': resolve(
    __dirname,
    '../../packages/docx-engine/src/lazy-media.ts',
  ),
  '@genoffice/docx-engine/zip-splice': resolve(
    __dirname,
    '../../packages/docx-engine/src/zip-splice.ts',
  ),
  '@genoffice/docx-engine': resolve(__dirname, '../../packages/docx-engine/src/index.ts'),
  '@genoffice/host-contract': resolve(__dirname, '../../packages/host-contract/src/index.ts'),
  '@genoffice/host-bridge': resolve(__dirname, '../../packages/host-bridge/src/index.ts'),
}

export default defineConfig({
  root: 'src/renderer',
  base: '/',
  plugins: [react()],
  resolve: { alias: localAlias },
  build: {
    outDir: '../../out/web',
    emptyOutDir: true,
    target: 'es2022',
    sourcemap: false,
    rollupOptions: {
      input: { web: resolve(__dirname, 'src/renderer/web.html') },
    },
  },
  server: {
    port: Number(process.env.DOCS_WEB_PORT) || 5180,
    proxy: {
      '/api': process.env.GENOFFICE_API_URL || 'http://127.0.0.1:8787',
    },
  },
})
