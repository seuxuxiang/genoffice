import { build } from 'esbuild'
import { fileURLToPath } from 'node:url'
import { join } from 'node:path'

/**
 * One bundled ESM file: the server imports its workspace packages from source
 * (they publish `src/index.ts`), which Node cannot type-strip inside
 * node_modules, so the bundle step is what makes `node dist/index.js` runnable.
 * Native/optional drivers stay external and are imported only when configured.
 */
const root = fileURLToPath(new URL('..', import.meta.url))

await build({
  absWorkingDir: root,
  entryPoints: [join(root, 'src/index.ts')],
  outfile: join(root, 'dist/index.js'),
  bundle: true,
  platform: 'node',
  format: 'esm',
  target: 'node22',
  sourcemap: true,
  external: ['pg', '@aws-sdk/client-s3'],
  banner: {
    js: "import { createRequire } from 'node:module'; const require = createRequire(import.meta.url);",
  },
  logLevel: 'info',
})
