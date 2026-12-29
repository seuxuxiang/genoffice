import { build } from 'esbuild'
import { join } from 'node:path'
import { fileURLToPath } from 'node:url'

/**
 * 打成单个 ESM 文件：工作区包以 `src/index.ts` 发布，Node 无法在 node_modules
 * 里做类型剥离，因此需要 bundle 后 `node dist/index.js` 才能直接运行。
 * `node:sqlite` 保持动态导入，仅在 DB_DRIVER=sqlite 时加载。
 */
const root = fileURLToPath(new URL('..', import.meta.url))

await build({
  absWorkingDir: root,
  entryPoints: [join(root, 'src/index.ts')],
  outfile: join(root, 'dist/index.js'),
  bundle: true,
  platform: 'node',
  format: 'esm',
  target: 'node20',
  sourcemap: false,
  logLevel: 'info',
})
