import { installRandomUuid, showBootError } from '@genoffice/host-bridge'
import { installMarkdownWebHost } from './web-host'

/**
 * Browser entry: publish the HTTP-backed `window.markdownApi`, then run the same
 * editor bootstrap the Electron renderer uses. `main.tsx` reads the bridge at
 * import time, so the dynamic import is what guarantees the ordering.
 */
async function main(): Promise<void> {
  installRandomUuid()
  await installMarkdownWebHost()
  await import('./main')
}

void main().catch(showBootError)
