import { bootstrap } from './bootstrap'
import { installWebHost, requireSession } from './web-host'

/**
 * Web entry: install the HTTP host bridge, make sure there is a session, then
 * run the very same application bootstrap the desktop renderer uses.
 */
installWebHost()
void requireSession()
  .then((allowed) => (allowed ? bootstrap() : undefined))
  .catch((error: unknown) => {
    const box = document.getElementById('web-boot-error')
    if (box) {
      box.hidden = false
      box.textContent = `Failed to start: ${(error as Error)?.message ?? String(error)}`
    }
  })
