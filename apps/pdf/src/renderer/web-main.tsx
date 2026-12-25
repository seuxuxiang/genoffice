import { installRandomUuid, showBootError } from '@genoffice/host-bridge'
import { installPdfWebHost } from './web-host'

/**
 * Browser entry: publish the HTTP-backed `window.pdfApi`, then run the same
 * renderer bootstrap the Electron build uses (main.tsx runs at import).
 */
async function main(): Promise<void> {
  installRandomUuid()
  await installPdfWebHost()
  await import('./main')
}

void main().catch(showBootError)
