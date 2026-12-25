import { installRandomUuid, showBootError } from '@genoffice/host-bridge'
import { installDocsWebHost } from './web-host'

/**
 * Browser entry: publish the HTTP-backed `window.desktop`, then run the same
 * editor bootstrap the Electron renderer uses.
 */
async function main(): Promise<void> {
  installRandomUuid()
  await installDocsWebHost()
  const { bootstrap } = await import('./bootstrap')
  await bootstrap()
}

void main().catch(showBootError)
