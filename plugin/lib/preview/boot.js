// Alcove sidecar page: workspace identity, editor mounting, file watching,
// pending annotations and connection state.
(() => {
  'use strict'
  const FILE = new URLSearchParams(location.search).get('file') || ''
  // The host substitutes the workspace ID in the registered URL template.
  const BUCKET = new URLSearchParams(location.search).get('workspace') || ''
  const NARROW = 900
  const EVERY = 2000
  const $ = (id) => document.getElementById(id)
  const h = React.createElement

  document.title = (FILE.split('/').pop() || '预览') + ' · 预览'
  const narrow = window.innerWidth < NARROW
  // A narrow pane has no room beside the paper: the navigation pane starts
  // closed (the person can still open it), unless they chose otherwise.
  if (narrow) {
    try { if (localStorage.getItem('quire.docx.nav') === null) localStorage.setItem('quire.docx.nav', '0') } catch {}
  }

  async function post (name, body) {
    const res = await fetch('api/quire/' + name, { method: 'POST', headers: { 'content-type': 'application/json' }, body: JSON.stringify({ ...body, workspaceId: BUCKET }) })
    const data = await res.json().catch(() => ({}))
    if (!res.ok) throw new Error(data?.error?.message ?? 'HTTP ' + res.status)
    return data
  }

  // What the two components draw from: the file's version as last applied
  // (undefined until it first changes) and the revision of the pins.
  const state = { version: undefined, rev: 0 }
  const subs = new Set()
  const set = (patch) => { Object.assign(state, patch); for (const f of subs) f() }
  function useStore () {
    const [, tick] = React.useReducer((x) => x + 1, 0)
    React.useEffect(() => { subs.add(tick); return () => { subs.delete(tick) } }, [])
    return state
  }

  // The editor reloads in place when the version its host reports moves
  // (client.js, QuireBody): it asks for the file again and shows it only
  // when the content differs.
  function Editor ({ Body }) {
    const s = useStore()
    const address = 'quire-resource://file/session/' + encodeURIComponent(BUCKET) + '/' + FILE.split('/').map(encodeURIComponent).join('/')
    return h(Body, { resourceAddress: address, useResource: () => ({ value: { version: s.version } }) })
  }

  // The pill reloads pins when the sidecar reports a new revision.
  function Waiting ({ Dock }) {
    const s = useStore()
    return h(Dock, { sessionId: BUCKET, input: { phase: 'rev' + s.rev, queue: [], draft: '' }, session: { running: false, pendingSubmissions: [] } })
  }

  // An annotation being written keeps the page as it is: the box is tied to
  // what is on screen.
  const annotating = () => !!document.querySelector('.q-pinpop, .quire.q-pinning')

  let seen // the version last reported by the server
  let pending // a newer one waiting for the annotation box to close
  let misses = 0
  async function look () {
    let r
    try { r = await post('stat', { path: FILE }) } catch {
      // The sidecar is independent of the runtime; show when its HTTP server stops.
      if (++misses >= 3) $('qv-off').hidden = false
      return
    }
    misses = 0
    $('qv-off').hidden = true
    $('qv-msg').textContent = r.syncError || ''
    if (r.pins?.rev !== state.rev) set({ rev: r.pins?.rev ?? 0 })
    if (seen === undefined) { seen = r.version; return }
    if (r.version !== seen) { seen = r.version; pending = r.version }
    apply()
  }
  function apply () {
    if (pending === undefined || annotating()) return
    const v = pending
    pending = undefined
    set({ version: v })
  }

  function mount (Body, Dock) {
    ReactDOM.createRoot($('editor')).render(h(Editor, { Body }))
    ReactDOM.createRoot($('qv-pins')).render(h(Waiting, { Dock }))
    setInterval(look, EVERY)
    setInterval(apply, 400)
  }

  // The count beside the pill follows the pill itself.
  new MutationObserver(() => {
    const n = +($('qv-pins').querySelector('.qpd')?.dataset.quirePins ?? 0)
    $('qv-waiting').hidden = !n
    $('qv-pins-label').textContent = n ? `下一条消息会带上这 ${n} 条标注` : ''
  }).observe($('qv-pins'), { childList: true, subtree: true, attributes: true, attributeFilter: ['data-quire-pins'] })

  // In a narrow pane the comment pane starts closed too. The editor opens
  // it by itself for a document with open comments; close it that once.
  if (narrow) {
    const once = new MutationObserver(() => {
      const pane = document.querySelector('.qd-cpane')
      if (!pane) return
      once.disconnect()
      if (!pane.hidden) pane.querySelector('button[title="关闭批注栏"]')?.click()
    })
    once.observe($('editor'), { childList: true, subtree: true })
  }

  $('qv-word').addEventListener('click', async () => {
    const b = $('qv-word')
    b.disabled = true
    $('qv-msg').textContent = ''
    try { await post('external', { path: FILE }) } catch (err) { $('qv-msg').textContent = err.message }
    b.disabled = false
  })

  window.mountQuire = ({ Body, Dock, navigate }) => {
    navigate((address) => {
      const rel = address.split('/').slice(5).map(decodeURIComponent).join('/')
      location.href = '?file=' + encodeURIComponent(rel) + '&workspace=' + encodeURIComponent(BUCKET)
    })
    // Establish the initial version before mounting so an intervening change is noticed.
    look().finally(() => mount(Body, Dock))
  }
})()
