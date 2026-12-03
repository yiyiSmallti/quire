// The preview in Alcove. Alcove has no dsh web; beside the conversation it
// has a pane, a plain browser view. When Alcove's bridge gives quire its
// alcoveHost service (index.js), quire serves its own editor from this
// process, read-only, and tells Alcove where: a click on a .docx in Alcove
// then opens here, and office_preview asks Alcove to show it.
//
// The page (preview/index.html, preview/boot.js) loads client.js as it is
// and React from preview/. It talks to four routes: open a Word file of the
// workspace, read-only; one picture by its address; annotations; whether
// the file changed. A fifth passes the page's "用 Word 打开" on to Alcove.
//
// Who may ask: the server listens on 127.0.0.1 only; every address starts
// with a random 128-bit token; requests must name this host and port (no
// other name resolving here), and a page of another origin is refused. The
// token shows in the pane's address; programs on this machine can read the
// workspace's files anyway, so nothing more is guarded.
import http from 'node:http'
import fs from 'node:fs'
import path from 'node:path'
import crypto from 'node:crypto'
import { fileURLToPath } from 'node:url'
import { real } from './files.js'
import { kindOf } from './render.js'
import { docxUiModel } from './docx.js'
import { mediaType } from './pkg.js'

// The pins of the preview wait in one bucket for the workspace: Alcove runs
// one dsh process per workspace, and the next typed message of any of its
// Sessions takes them (pins.js).
export const WORKSPACE = 'alcove-workspace'

const MAX = 100 * 1024 * 1024
const MAX_BODY = 16 * 1024 * 1024
// Pictures stay in memory for this many files, the latest opened.
const KEEP = 3
const WHY = '预览，不能在这里改；要改请点「用 Word 打开」'
const READ_ONLY = '预览是只读的；要改请点「用 Word 打开」'

const here = path.dirname(fileURLToPath(import.meta.url))
const JS = 'text/javascript; charset=utf-8'
const ASSETS = new Map([
  ['', ['preview/index.html', 'text/html; charset=utf-8']],
  ['boot.js', ['preview/boot.js', JS]],
  ['client.js', ['client.js', JS]],
  ['react.js', ['preview/react.production.min.js', JS]],
  ['react-dom.js', ['preview/react-dom.production.min.js', JS]]
])
// The page runs quire's own scripts and nothing else, loads nothing from
// elsewhere, and cannot be framed.
const PAGE_POLICY = "default-src 'none'; script-src 'self'; style-src 'self' 'unsafe-inline'; img-src 'self' data: blob:; connect-src 'self'; font-src 'self' data:; frame-ancestors 'none'; base-uri 'none'; form-action 'none'"

const versionOf = (buf) => crypto.createHash('sha256').update(buf).digest('hex').slice(0, 24)

class Failure extends Error {
  constructor (status, code, message) { super(message); this.status = status; this.code = code }
}

// startPreview starts the service for the workspace at root and resolves
// to its handle once it listens. host is Alcove's alcoveHost service; pins
// the store the annotations wait in.
export async function startPreview ({ root, host, pins, logger }) {
  const token = crypto.randomBytes(16).toString('hex')
  const tokenBytes = Buffer.from(token)
  // What the page was last given of each file: its version, for the pins
  // made on it, and its pictures, for the picture route.
  const files = new Map()
  const assets = new Map()
  const server = http.createServer((req, res) => {
    handle(req, res).catch((err) => {
      logger?.warn?.(`quire preview: ${err?.stack ?? err}`)
      if (!res.headersSent) res.writeHead(500, { 'cache-control': 'no-store' })
      res.end()
    })
  })
  await new Promise((resolve, reject) => {
    server.once('error', reject)
    server.listen(0, '127.0.0.1', resolve)
  })
  const hostPort = `127.0.0.1:${server.address().port}`
  const origin = `http://${hostPort}`
  const base = `${origin}/${token}/`
  const address = (rel) => `${base}?file=${encodeURIComponent(rel)}`

  // relOf is a file's path inside the workspace, when it is a Word file
  // there; undefined otherwise. Where the file really is decides.
  function relOf (abs) {
    const rel = path.relative(real(root), real(abs))
    if (!rel || rel.startsWith('..') || path.isAbsolute(rel) || kindOf(abs) !== 'docx') return undefined
    return rel.split(path.sep).join('/')
  }

  function locate (rel) {
    if (typeof rel !== 'string' || !rel || rel.includes('\0')) throw new Failure(400, 'bad-request', 'path is required')
    if (path.isAbsolute(rel)) throw new Failure(403, 'outside', '预览只打开工作区里的文件')
    const abs = path.resolve(root, rel)
    const inside = path.relative(real(root), real(abs))
    if (!inside || inside.startsWith('..') || path.isAbsolute(inside)) throw new Failure(403, 'outside', '预览只打开工作区里的文件')
    if (kindOf(abs) !== 'docx') throw new Failure(415, 'not-word', '预览只打开 Word 文件')
    return abs
  }

  function readFile (abs) {
    let st
    try { st = fs.statSync(abs) } catch { throw new Failure(404, 'not-found', '文件不存在') }
    if (!st.isFile()) throw new Failure(400, 'not-file', '不是普通文件')
    if (st.size > MAX) throw new Failure(413, 'too-large', '文件超过 100 MB')
    return fs.readFileSync(abs)
  }

  // open reads a file as the editor sees it. A picture goes by an address
  // made from its content: the document data stays small however many
  // pictures there are, each picture is fetched once, and the browser may
  // keep it for good.
  function open (rel) {
    const abs = locate(rel)
    const buf = readFile(abs)
    const version = versionOf(buf)
    const pictures = new Map()
    const model = docxUiModel(buf, {
      imageSrc (part, bytes) {
        const type = mediaType(part)
        if (!bytes || !type || !/png|jpeg|gif|svg|bmp/.test(type)) return undefined
        const k = versionOf(bytes)
        pictures.set(k, { type, bytes })
        return 'api/quire/image?k=' + k
      }
    })
    files.delete(abs)
    files.set(abs, { version, pictures })
    for (const old of files.keys()) {
      if (files.size <= KEEP) break
      files.delete(old)
    }
    return { kind: 'docx', version, writable: false, why: WHY, model, undo: 0, redo: 0, undoLabels: [], redoLabels: [] }
  }

  // nowOf is a file's version now, read again only when the file changed.
  const seen = new Map()
  function nowOf (abs) {
    const st = fs.statSync(abs)
    const key = `${st.mtimeMs}:${st.size}`
    const had = seen.get(abs)
    if (had?.key === key) return had.version
    const version = versionOf(fs.readFileSync(abs))
    seen.set(abs, { key, version })
    return version
  }

  function isMoved (pin) {
    if (!pin.version) return false
    try { return nowOf(locate(pin.path)) !== pin.version } catch { return true }
  }

  const hasHostSync = typeof host?.syncPins === 'function'
  let syncedKey = '0:'
  let syncInFlight = null

  function pinSyncKey (snap) {
    return snap.rev + ':' + snap.items.map((x) => `${x.id}:${isMoved(x) ? 1 : 0}`).join(',')
  }

  async function syncWorkspacePins () {
    if (!hasHostSync) return
    if (syncInFlight) return syncInFlight
    syncInFlight = (async () => {
      for (;;) {
        const snap = pins.snapshot(WORKSPACE)
        const items = snap.items.map((p) => {
          const moved = isMoved(p)
          return {
            id: p.id,
            path: p.path,
            where: p.where,
            quote: p.quote,
            extra: p.extra,
            note: p.note,
            moved,
            ...(p.image && p.mediaType ? { imageBase64: p.image.toString('base64'), mediaType: p.mediaType } : {})
          }
        })
        const sentKey = snap.rev + ':' + items.map((x) => `${x.id}:${x.moved ? 1 : 0}`).join(',')
        if (sentKey === syncedKey) return
        try {
          const r = await host.syncPins({ rev: snap.rev, items })
          if (r && r.ok === false) {
            logger?.warn?.(`quire preview: syncPins refused: ${r.reason}`)
            return
          }
          syncedKey = sentKey
        } catch (err) {
          logger?.warn?.(`quire preview: syncPins failed: ${err?.message ?? err}`)
          return
        }
        if (pinSyncKey(pins.snapshot(WORKSPACE)) === syncedKey) return
      }
    })().finally(() => {
      syncInFlight = null
    })
    return syncInFlight
  }

  const offClearPins = typeof host?.onClearPins === 'function'
    ? host.onClearPins((ack) => {
        if (Array.isArray(ack?.items) && ack.items.length > 0) {
          pins.consume(WORKSPACE, ack.items)
          const after = pins.snapshot(WORKSPACE)
          if (after.items.length === 0) {
            syncedKey = `${after.rev}:`
          } else {
            // Unacknowledged edits or newly added pins remain: do not mark them
            // synchronized until host.syncPins accepts the updated snapshot.
            void syncWorkspacePins()
          }
          return
        }
        const cleared = pins.clear(WORKSPACE)
        syncedKey = `${cleared.rev}:`
      })
    : undefined

  const api = {
    open: (body) => open(body.path),
    // stat is what the page asks every two seconds: has the file changed,
    // and are annotations still waiting.
    stat (body) {
      const abs = locate(body.path)
      let st
      try { st = fs.statSync(abs) } catch {}
      if (hasHostSync) {
        const snap = pins.snapshot(WORKSPACE)
        if (pinSyncKey(snap) !== syncedKey) void syncWorkspacePins()
      }
      const waiting = pins.list(WORKSPACE)
      return { version: st ? `${st.mtimeMs}:${st.size}` : null, pins: { rev: waiting.rev, count: waiting.items.length } }
    },
    async pins (body) {
      if (body.op === 'add') {
        // The version the page shows is the one the pin's numbers are from.
        let version
        try { version = files.get(locate(body.pin?.path))?.version } catch {}
        const res = pins.add(WORKSPACE, { ...body.pin, version })
        await syncWorkspacePins()
        return res
      }
      if (body.op === 'edit') {
        const res = pins.edit(WORKSPACE, String(body.id ?? ''), body.note)
        await syncWorkspacePins()
        return res
      }
      if (body.op === 'remove') {
        const res = pins.remove(WORKSPACE, { id: typeof body.id === 'string' ? body.id : '', path: typeof body.path === 'string' ? body.path : '' })
        await syncWorkspacePins()
        return res
      }
      if (body.op === 'clear') {
        const res = pins.clear(WORKSPACE)
        await syncWorkspacePins()
        return res
      }
      return pins.list(WORKSPACE)
    },
    // external is the page's "用 Word 打开": Alcove opens the file with its
    // default application.
    async external (body) {
      const abs = locate(body.path)
      if (!fs.existsSync(abs)) throw new Failure(404, 'not-found', '文件不存在')
      const r = await host.openFile({ path: relOf(abs) })
      if (!r?.ok) throw new Failure(409, 'refused', `没能用 Word 打开：${r?.reason ?? 'Alcove 没有答复'}`)
      return { ok: true }
    }
  }
  // What the editor would use to change files: not here.
  const REFUSED = new Set(['save', 'undo', 'redo', 'new', 'copy', 'print'])

  function body (req) {
    return new Promise((resolve, reject) => {
      const chunks = []
      let size = 0
      req.on('data', (d) => {
        size += d.length
        if (size > MAX_BODY) { reject(new Failure(413, 'too-large', '请求太大')); req.destroy(); return }
        chunks.push(d)
      })
      req.on('end', () => {
        try { resolve(JSON.parse(Buffer.concat(chunks).toString('utf8') || '{}') ?? {}) } catch { reject(new Failure(400, 'bad-json', '请求不是 JSON')) }
      })
      req.on('error', reject)
    })
  }

  async function handle (req, res) {
    const send = (status, headers = {}, data = '') => {
      res.writeHead(status, { 'cache-control': 'no-store', 'x-content-type-options': 'nosniff', ...headers })
      res.end(data)
    }
    const json = (status, value) => send(status, { 'content-type': 'application/json; charset=utf-8' }, JSON.stringify(value))
    // Asked under another name (a name someone pointed at 127.0.0.1): no.
    if (req.headers.host !== hostPort) return send(403)
    const q = req.url.indexOf('?')
    const pathname = q < 0 ? req.url : req.url.slice(0, q)
    const given = Buffer.from(pathname.slice(1, 33))
    if (pathname[0] !== '/' || pathname[33] !== '/' || given.length !== tokenBytes.length || !crypto.timingSafeEqual(given, tokenBytes)) return send(404)
    const name = pathname.slice(34)
    // Asked by a page of another origin: no. The pane opening the page
    // itself is a navigation, also when it comes back to it from a web
    // page; everything the page then asks for is its own.
    const from = req.headers.origin
    const site = req.headers['sec-fetch-site']
    const navigation = req.method === 'GET' && name === '' && req.headers['sec-fetch-mode'] === 'navigate' && req.headers['sec-fetch-dest'] === 'document'
    if (from !== undefined && from !== origin) return send(403)
    if (site !== undefined && site !== 'same-origin' && site !== 'none' && !navigation) return send(403)
    if (req.method === 'POST' && from !== origin) return send(403)

    if (req.method === 'GET' && ASSETS.has(name)) {
      const [file, type] = ASSETS.get(name)
      if (!assets.has(name)) assets.set(name, fs.readFileSync(path.join(here, file)))
      const page = name === '' ? { 'content-security-policy': PAGE_POLICY, 'referrer-policy': 'no-referrer', 'x-frame-options': 'DENY' } : {}
      return send(200, { 'content-type': type, ...page }, assets.get(name))
    }
    if (req.method === 'GET' && name === 'api/quire/image') {
      const k = new URLSearchParams(q < 0 ? '' : req.url.slice(q + 1)).get('k') ?? ''
      for (const f of files.values()) {
        const pic = f.pictures.get(k)
        // The address changes only when the picture does. Shown on its own
        // it runs nothing (an SVG could carry script).
        if (pic) return send(200, { 'content-type': pic.type, 'cache-control': 'private, max-age=31536000, immutable', 'content-security-policy': "sandbox; default-src 'none'; style-src 'unsafe-inline'" }, pic.bytes)
      }
      return send(404)
    }
    if (req.method === 'POST' && name.startsWith('api/quire/')) {
      const route = name.slice('api/quire/'.length)
      try {
        if (REFUSED.has(route)) throw new Failure(403, 'read-only', READ_ONLY)
        if (!Object.hasOwn(api, route)) return send(404)
        return json(200, await api[route](await body(req)))
      } catch (err) {
        if (err instanceof Failure) return json(err.status, { error: { code: err.code, message: err.message } })
        logger?.warn?.(`quire preview: ${err?.stack ?? err}`)
        return json(422, { error: { code: 'failed', message: String(err?.message ?? err) } })
      }
    }
    return send(404)
  }

  return {
    // What Alcove is told: where files are previewed, {path} standing for
    // the file's path inside the workspace.
    template: `${base}?file={path}`,
    // show asks Alcove to open the pane on a Word file of the workspace.
    // It resolves to undefined for any other file: nothing was asked.
    async show (abs) {
      const rel = relOf(abs)
      if (rel === undefined) return undefined
      const r = await host.openPane({ url: address(rel) })
      return r?.ok ? { ok: true } : { ok: false, reason: String(r?.reason ?? 'Alcove did not answer') }
    },
    // shared is how injectPins takes the workspace's pins when the host has
    // no syncPins channel of its own; when host.syncPins is present, Alcove
    // delivers workspace pins across every runtime (dsh, Index, Pi, Codex)
    // and sends pins.clear back, so dsh must not consume WORKSPACE a second time.
    shared: hasHostSync
      ? undefined
      : {
          bucket: WORKSPACE,
          moved: isMoved
        },
    close () {
      offClearPins?.()
      server.close()
      server.closeAllConnections?.()
    }
  }
}
