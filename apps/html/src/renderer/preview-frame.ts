/**
 * The browser stand-in for `html-preview://`.
 *
 * The editor renders `<iframe src=<previewInfo.url>>?v=<nonce>` and pushes the
 * instrumented document with `updatePreview`. Electron answers that URL from a
 * protocol handler bound to the view; a page cannot mint such a URL, so the URL
 * points at this static shell instead and the document arrives over
 * postMessage. The shell hosts the document in a nested frame, reloaded by
 * `srcdoc` on every push — the same sandbox the Electron preview frame uses —
 * and relays messages both ways so the inspector inside the document still
 * talks to the editor (whose listener checks `event.source` against *this*
 * window) and vice versa.
 */

const DOC = 'genoffice:preview-doc'
const READY = 'genoffice:preview-ready'

const frame = document.createElement('iframe')
frame.setAttribute('title', 'preview')
frame.setAttribute('sandbox', 'allow-scripts allow-forms allow-popups allow-modals')
frame.setAttribute('referrerpolicy', 'no-referrer')
document.body.appendChild(frame)

window.addEventListener('message', (event) => {
  const inner = frame.contentWindow
  // the document (its inspector included) -> the editor
  if (inner && event.source === inner) {
    window.parent.postMessage(event.data, '*')
    return
  }
  const data: unknown = event.data
  if (!data || typeof data !== 'object') return
  const message = data as { genoffice?: unknown; html?: unknown }
  // the editor -> this shell: show a new copy of the document
  if (message.genoffice === DOC && typeof message.html === 'string') {
    frame.srcdoc = message.html
    return
  }
  // anything else is an inspector instruction (select, highlight, style poke, …)
  inner?.postMessage(data, '*')
})

window.parent.postMessage({ genoffice: READY }, '*')
