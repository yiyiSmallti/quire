// The page around quire's editor in Alcove's pane. client.js is quire's
// own, loaded as it is; this file gives it the three things dsh web would
// (the module loader, React, the slots its two components go in) and does
// what the pane needs besides: watch the file and swap the content in
// place when it changed, show the waiting annotations at the top, keep a
// narrow pane for the paper, and say so when the server is gone.
(() => {
  'use strict'
  const FILE = new URLSearchParams(location.search).get('file') || ''
  // What client.js takes for the Session: here only the name its pins go by.
  const BUCKET = 'alcove-workspace'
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
    const res = await fetch('api/quire/' + name, { method: 'POST', headers: { 'content-type': 'application/json' }, body: JSON.stringify(body) })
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
    const address = 'dsh-resource://file/session/' + BUCKET + '/' + FILE.split('/').map(encodeURIComponent).join('/')
    return h(Body, { resourceAddress: address, useResource: () => ({ value: { version: s.version } }) })
  }

  // The pill reads the pins again whenever what it is given moves on; in
  // dsh web that is the chat composer, here the revision the server reports.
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
      // The runtime exits when left idle, and the server with it.
      if (++misses >= 3) $('qv-off').hidden = false
      return
    }
    misses = 0
    $('qv-off').hidden = true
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

  // client.js calls this once, as dsh web's module loader would be called.
  window.__ModuleLoader__ = {
    load ({ factory }) {
      const mod = factory((name) => {
        if (name === 'react') return React
        throw new Error('quire preview: no module ' + name)
      })
      const slots = {}
      mod.apply({
        effect: (fn) => fn(),
        documentPreviews: { register: () => () => {} },
        slots: { inject: (name, fn) => fn(), register: (def, Component) => { slots[def.id ?? def.key] = Component; return () => {} } },
        get: () => undefined
      })
      // The first look sets what "changed" is measured from, before the
      // editor opens the file: a change in between is then not missed.
      look().finally(() => mount(slots['@precinct/quire/editor'], slots['quire-pins']))
    }
  }
})()
