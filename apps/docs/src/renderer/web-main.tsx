import { installRandomUuid, showBootError } from '@genoffice/host-bridge'
import { installDocsWebHost } from './web-host'

/** 浏览器入口：先装上 HTTP 版 `window.desktop`，再走与 Electron 相同的启动流程。 */
async function main(): Promise<void> {
  installRandomUuid()
  await installDocsWebHost()
  const { bootstrap } = await import('./bootstrap')
  await bootstrap()
}

void main().catch(showBootError)
