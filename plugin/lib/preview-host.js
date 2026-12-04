// Loopback HTTP editor owned by the Node sidecar, independent of any runtime.
import http from 'node:http'
import fs from 'node:fs'
import path from 'node:path'
import crypto from 'node:crypto'
import { fileURLToPath } from 'node:url'
import { confined } from './files.js'
import { createUiRoutes } from './ui-host.js'
import { createPinStore } from './pins.js'
import { mediaType } from './pkg.js'

const here = path.dirname(fileURLToPath(import.meta.url))
const JS = 'text/javascript; charset=utf-8'
const ASSETS = new Map([
  ['', ['preview/index.html', 'text/html; charset=utf-8']],
  ['boot.js', ['preview/boot.js', JS]], ['client.js', ['client.js', JS]],
  ['react.js', ['preview/react.production.min.js', JS]],
  ['react-dom.js', ['preview/react-dom.production.min.js', JS]]
])
const POLICY = "default-src 'none'; script-src 'self'; style-src 'self' 'unsafe-inline'; img-src 'self' data: blob:; connect-src 'self'; font-src 'self' data:; frame-ancestors 'none'; base-uri 'none'; form-action 'none'"
const hash = (buf) => crypto.createHash('sha256').update(buf).digest('hex').slice(0, 24)

export async function startPreview ({ host, logger = console }) {
  const token = crypto.randomBytes(16).toString('hex')
  const tokenBytes = Buffer.from(token)
  const store = createPinStore()
  const syncing = new Map()
  const accepted = new Map()
  const versions = new Map()
  async function workspace (id) {
    if (typeof id !== 'string' || !id) throw new Error('workspaceId is required')
    const ws = await host.call('workspace.get', { id })
    if (!ws || ws.id !== id || typeof ws.dir !== 'string' || !path.isAbsolute(ws.dir)) throw new Error('Workspace is unavailable')
    // The v1 workspace API has no owner launch-policy field. Plugin-owned
    // workspaces stay read-only; only personal workspaces may edit here.
    return { ...ws, readOnly: process.env.ALCOVE_READ_ONLY === '1' || ws.owner !== 'personal' }
  }
  function wireItems (ws, snap) {
    return snap.items.map((p) => {
      let moved = false
      if (p.version) {
        try {
          const abs = confined(ws.dir, p.path)
          const st = fs.statSync(abs)
          const stamp = `${st.mtimeMs}:${st.ctimeMs}:${st.size}`
          let current = versions.get(abs)
          if (current?.stamp !== stamp) {
            if (!st.isFile() || st.size > 100 * 1024 * 1024) throw new Error('Invalid document')
            current = { stamp, hash: hash(fs.readFileSync(abs)) }
            versions.delete(abs)
            versions.set(abs, current)
            while (versions.size > 50) versions.delete(versions.keys().next().value)
          }
          moved = current.hash !== p.version
        } catch { moved = true }
      }
      return {
        id: p.id, path: p.path, where: p.where, quote: p.quote, extra: p.extra, note: p.note, moved,
        ...(p.image ? { image: p.image, mediaType: p.mediaType } : {})
      }
    })
  }
  async function sync (id) {
    if (syncing.has(id)) { await syncing.get(id); return sync(id) }
    const pending = (async () => {
      const ws = await workspace(id)
      const snap = store.snapshot(id)
      const items = wireItems(ws, snap)
      const key = snap.rev + ':' + items.map((p) => `${p.id}:${p.moved ? 1 : 0}`).join(',')
      if (accepted.get(id) === key) return
      const result = await host.call('pins.sync', {
        workspaceId: id, rev: snap.rev,
        items: items.map(({ image, ...pin }) => ({ ...pin, ...(image ? { imageBase64: image.toString('base64') } : {}) }))
      })
      if (!result?.ok) throw new Error(`Alcove refused annotations: ${result?.reason ?? 'no reply'}`)
      accepted.set(id, key)
    })()
    syncing.set(id, pending)
    try { await pending } finally { syncing.delete(id) }
  }
  const pins = { list: (id) => store.list(id) }
  for (const op of ['add', 'edit', 'remove', 'clear']) pins[op] = async (id, ...args) => {
    // Keep rejected annotations locally and report failure so the user can retry.
    const result = store[op](id, ...args)
    await sync(id)
    return result
  }
  // Word images keep content-addressed URLs; large pictures do not inflate
  // every open/save response. Retain only the latest three document models.
  const images = new Map()
  const routes = createUiRoutes({ workspace, pins, logger, docxOptions (file) {
    const key = file.id + ':' + file.abs
    const pictures = new Map()
    images.delete(key)
    images.set(key, { workspaceId: file.id, abs: file.abs, pictures })
    while (images.size > 3) images.delete(images.keys().next().value)
    return { imageSrc (part, bytes) {
      const type = mediaType(part)
      if (!bytes || !type || !/png|jpeg|gif|svg|bmp/.test(type)) return undefined
      const k = hash(bytes)
      pictures.set(k, { type, bytes })
      return 'api/quire/image?workspace=' + encodeURIComponent(file.id) + '&k=' + k
    } }
  } })
  const server = http.createServer((req, res) => {
    handle(req, res).catch((err) => {
      logger.warn(`quire preview: ${err.message}`)
      if (!res.headersSent) res.writeHead(500, { 'cache-control': 'no-store' })
      res.end()
    })
  })
  await new Promise((resolve, reject) => { server.once('error', reject); server.listen(0, '127.0.0.1', resolve) })
  const hostPort = `127.0.0.1:${server.address().port}`
  const origin = `http://${hostPort}`
  const base = `${origin}/${token}/`
  async function readBody (req) {
    const chunks = []
    let size = 0
    for await (const chunk of req) {
      size += chunk.length
      if (size > 16 * 1024 * 1024) throw new Error('Request exceeds 16 MB')
      chunks.push(chunk)
    }
    return JSON.parse(Buffer.concat(chunks).toString('utf8') || '{}')
  }
  async function handle (req, res) {
    const send = (status, type = 'text/plain', data = '') => {
      res.writeHead(status, { 'content-type': type, 'cache-control': 'no-store', 'x-content-type-options': 'nosniff', 'referrer-policy': 'no-referrer', 'content-security-policy': POLICY })
      res.end(data)
    }
    const json = (status, body) => send(status, 'application/json; charset=utf-8', JSON.stringify(body))
    if (req.headers.host !== hostPort) return send(403)
    const url = new URL(req.url, origin)
    const given = Buffer.from(url.pathname.slice(1, 33))
    if (url.pathname[0] !== '/' || url.pathname[33] !== '/' || given.length !== tokenBytes.length || !crypto.timingSafeEqual(given, tokenBytes)) return send(404)
    const name = url.pathname.slice(token.length + 2)
    const navigation = req.method === 'GET' && name === '' && req.headers['sec-fetch-mode'] === 'navigate' && req.headers['sec-fetch-dest'] === 'document'
    if (req.headers.origin !== undefined && req.headers.origin !== origin) return send(403)
    const site = req.headers['sec-fetch-site']
    if (site !== undefined && site !== 'same-origin' && site !== 'none' && !navigation) return send(403)
    if (req.method === 'POST' && req.headers.origin !== origin) return send(403)
    if (req.method === 'GET' && ASSETS.has(name)) {
      const [file, type] = ASSETS.get(name)
      return send(200, type, fs.readFileSync(path.join(here, file)))
    }
    if (req.method === 'GET' && name === 'api/quire/image') {
      const id = url.searchParams.get('workspace')
      const k = url.searchParams.get('k')
      try {
        const ws = await workspace(id)
        for (const file of images.values()) {
          if (file.workspaceId !== id) continue
          confined(ws.dir, file.abs)
          const picture = file.pictures.get(k)
          if (!picture) continue
          res.writeHead(200, { 'content-type': picture.type, 'cache-control': 'private, max-age=31536000, immutable', 'x-content-type-options': 'nosniff', 'content-security-policy': "sandbox; default-src 'none'; style-src 'unsafe-inline'" })
          return res.end(picture.bytes)
        }
      } catch { return send(403) }
      return send(404)
    }
    if (req.method !== 'POST' || !name.startsWith('api/quire/')) return send(404)
    let body
    try { body = await readBody(req) } catch (err) { return json(400, { error: { code: 'bad-json', message: err.message } }) }
    try {
      const id = body.workspaceId ?? body.sessionId
      const ws = await workspace(id)
      if (name === 'api/quire/stat') {
        const abs = confined(ws.dir, body.path)
        const st = fs.statSync(abs)
        let syncError
        if (store.snapshot(id).rev > 0) {
          try { await sync(id) } catch (err) { syncError = err.message }
        }
        const waiting = store.list(id)
        return json(200, { version: `${st.mtimeMs}:${st.size}`, pins: { rev: waiting.rev, count: waiting.items.length }, ...(syncError ? { syncError } : {}) })
      }
      if (name === 'api/quire/external') {
        const abs = confined(ws.dir, body.path)
        if (!fs.statSync(abs).isFile()) throw new Error('Not a regular file')
        const result = await host.call('file.open', { workspaceId: id, path: abs })
        if (!result?.ok) return json(409, { error: { code: 'refused', message: result?.reason ?? 'Alcove did not answer' } })
        return json(200, result)
      }
      const route = routes.get('/' + name)
      if (!route) return send(404)
      const response = await route(new Request(origin, { method: 'POST', body: JSON.stringify(body) }))
      return send(response.status, 'application/json; charset=utf-8', await response.text())
    } catch (err) { return json(403, { error: { code: 'workspace', message: err.message } }) }
  }
  return {
    template: `${base}?file={path}&workspace={workspace}`,
    async clearPins ({ workspaceId, items }) {
      if (typeof workspaceId !== 'string' || !workspaceId) return
      // An empty/stale acknowledgement must not consume annotations made later.
      if (Array.isArray(items)) store.consume(workspaceId, items)
      else store.clear(workspaceId)
      accepted.delete(workspaceId)
      await sync(workspaceId)
    },
    close () { server.closeAllConnections(); server.close() }
  }
}
