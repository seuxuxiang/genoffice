import { renameSync } from 'node:fs'
import { resolve } from 'node:path'
import react from '@vitejs/plugin-react'
import { defineConfig, type Plugin } from 'vite'

const root = import.meta.dirname
const renderer = resolve(root, 'src/renderer')
const outDir = resolve(root, '../../out/web/markdown')

/** npm hoists some @tiptap packages to the repo root (shared with docs at a
 *  different version) and nests others under this app — dedupe forces every
 *  import onto this app's single copy so the bundle never carries two cores. */
const TIPTAP_DEDUPE = [
  '@tiptap/core',
  '@tiptap/pm',
  '@tiptap/react',
  '@tiptap/extensions',
  '@tiptap/extension-list',
  '@tiptap/extension-table',
  '@tiptap/extension-image',
  '@tiptap/suggestion',
  '@tiptap/markdown',
  '@tiptap/extension-highlight',
  '@tiptap/extension-code-block',
]

/** The browser entry is `web.html` (the Electron one keeps `index.html`). */
const emitIndexHtml = (): Plugin => ({
  name: 'genoffice-web-index-html',
  closeBundle() {
    try {
      renameSync(resolve(outDir, 'web.html'), resolve(outDir, 'index.html'))
    } catch {
      /* dev server never writes the bundle */
    }
  },
})

/**
 * The browser build of Markdown. `base: './'` keeps every asset URL relative, so
 * the same output is served from `/markdown/` by apps/api (or any static host).
 */
export default defineConfig({
  root: renderer,
  base: './',
  plugins: [react(), emitIndexHtml()],
  resolve: {
    dedupe: TIPTAP_DEDUPE,
    alias: {
      '@genoffice/host-contract': resolve(root, '../../packages/host-contract/src/index.ts'),
      '@genoffice/host-bridge': resolve(root, '../../packages/host-bridge/src/index.ts'),
    },
  },
  build: {
    outDir,
    emptyOutDir: true,
    target: 'es2022',
    chunkSizeWarningLimit: 8192,
    rollupOptions: {
      input: { index: resolve(renderer, 'web.html') },
    },
  },
  server: {
    port: Number(process.env.MARKDOWN_WEB_PORT) || 5182,
    strictPort: true,
    proxy: { '/api': 'http://127.0.0.1:8787' },
  },
})
