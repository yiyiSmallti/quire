// Minimal Alcove host fixture. The packed MCP and sidecar processes are real.
import crypto from 'node:crypto'
import fs from 'node:fs'
import net from 'node:net'
import path from 'node:path'
import { node, rpcEndpoint, startProcess } from './index-runtime.mjs'
import { sleep } from './harness.mjs'

export const workspace = (id, dir, owner = 'personal') => ({ id, dir, name: id, owner, profile: 'personal' })
const EXTS = ['.docx', '.pptx', '.xlsx']
export const templatePattern = /^http:\/\/127\.0\.0\.1:(\d+)\/([0-9a-f]{32})\/\?file=\{path\}&workspace=\{workspace\}$/
const rpcError = (message, code = -32602) => Object.assign(new Error(message), { code })

export async function fakeHost (work, cleanup, ...workspaces) {
  const sources = new Map(workspaces.map((ws) => [ws.id, ws]))
  const socketPath = path.join(work, 'host.sock')
  const sockets = new Set()
  const tokens = new Map()
  const calls = []
  const refusals = new Map()
  const staged = new Map()
  let registration
  let sidecar

  function resolveFile (id, given) {
    const ws = sources.get(id)
    if (!ws || typeof given !== 'string' || !given) throw rpcError('file path and workspace are required')
    const abs = fs.realpathSync(path.resolve(ws.dir, given))
    const rel = path.relative(fs.realpathSync(ws.dir), abs)
    if (!rel || rel === '..' || rel.startsWith('..' + path.sep) || path.isAbsolute(rel) || !fs.statSync(abs).isFile()) {
      throw new Error('file is outside the workspace or is not a regular file')
    }
    return rel
  }

  function handle (channel, id, method, params = {}) {
    calls.push({ channel, workspaceId: id, method, params })
    switch (method) {
      case 'workspace.get':
        if (channel !== 'sidecar') break
        if (!params.id) throw rpcError('workspace.get needs id')
        if (!sources.has(params.id)) throw rpcError('Workspace not found', -32004)
        return sources.get(params.id)
      case 'preview.register':
        if (channel !== 'sidecar') break
        if (!templatePattern.test(params.url) || JSON.stringify([...params.extensions].sort()) !== JSON.stringify(EXTS)) {
          throw rpcError('Invalid preview registration')
        }
        if (refusals.has(method)) return { ok: false, reason: refusals.get(method) }
        registration = params
        return { ok: true }
      case 'file.open':
      case 'file.preview': {
        if (!id || (channel === 'mcp' && 'workspaceId' in params)) throw rpcError('Unexpected workspaceId')
        let rel
        try { rel = resolveFile(id, params.path) } catch (err) { return { ok: false, reason: err.message } }
        if (refusals.has(method)) return { ok: false, reason: refusals.get(method) }
        if (method === 'file.preview' && !registration?.extensions.includes(path.extname(rel))) return { ok: false, reason: 'No preview registered' }
        return { ok: true }
      }
      case 'pins.sync':
        if (channel !== 'sidecar' || !sources.has(id) || !Number.isInteger(params.rev) || !Array.isArray(params.items)) throw rpcError('Invalid pins.sync')
        if (refusals.has(method)) return { ok: false, reason: refusals.get(method) }
        staged.set(id, params.items)
        return { ok: true }
    }
    throw rpcError(`Unknown ${channel} method: ${method}`, -32601)
  }

  const server = net.createServer((socket) => {
    sockets.add(socket)
    socket.on('close', () => sockets.delete(socket))
    let id
    rpcEndpoint(socket, socket, { onRequest (method, params) {
      if (method === 'host.hello') {
        if (id || params.protocol !== 'alcove-plugin/1' || !tokens.has(params.token) || !Number.isInteger(params.pid) || params.pid <= 0) {
          throw rpcError('Invalid host handshake', -32002)
        }
        id = tokens.get(params.token)
        calls.push({ channel: 'mcp', workspaceId: id, method, params: { protocol: params.protocol, pid: params.pid } })
        return { protocol: params.protocol }
      }
      if (!id) throw rpcError('host.hello required', -32002)
      return handle('mcp', id, method, params)
    } })
  })
  await new Promise((resolve, reject) => {
    server.once('error', reject)
    server.listen(socketPath, resolve)
  })
  cleanup.add(() => new Promise((resolve) => {
    for (const socket of sockets) socket.destroy()
    server.close(resolve)
  }))

  const host = {
    calls, refusals,
    pinFiles () { return fs.mkdtempSync(path.join(work, 'staged-pins-')) },
    env (id) {
      if (!sources.has(id)) throw new Error(`Unknown fixture workspace ${id}`)
      const token = crypto.randomBytes(16).toString('hex')
      tokens.set(token, id)
      return { ALCOVE_PLUGIN_HOST: socketPath, ALCOVE_PLUGIN_HOST_TOKEN: token }
    },
    get registration () { return registration },
    url (file, id) {
      if (!registration?.extensions.includes(path.extname(file))) throw new Error('No sidecar preview registration')
      return registration.url.replace('{path}', encodeURIComponent(file)).replace('{workspace}', encodeURIComponent(id))
    },
    sent (method, channel) {
      return calls.filter((call) => call.method === method && (!channel || call.channel === channel))
    },
    pins (id) { return staged.get(id) ?? [] },
    acknowledge (id, items = host.pins(id)) {
      staged.set(id, host.pins(id).filter((pin) => !items.some((ack) => ack.id === pin.id && ack.note === pin.note)))
      sidecar.rpc.notify('onClearPins', { workspaceId: id, items })
    },
    async startSidecar (pkg, env = {}) {
      const spec = pkg.manifest.alcove
      if (!spec.sidecar?.node) throw new Error('Packed alcove.sidecar.node is missing')
      const home = fs.mkdtempSync(path.join(work, 'sidecar-'))
      const proc = startProcess(node, [path.resolve(pkg.root, spec.sidecar.node)], home, home, {
        ALCOVE_NODE: node, ...env
      }, cleanup, { onRequest: (method, params) => handle('sidecar', params?.workspaceId, method, params) })
      sidecar = proc
      try {
        const ready = await proc.rpc.call('hello', { protocol: 1, alcoveVersion: '0.2.0', dshVersion: '', grantedCaps: spec.capabilities })
        if (ready.name !== pkg.manifest.name || ready.version !== pkg.manifest.version || !Array.isArray(ready.uiContributions)) {
          throw new Error('Sidecar ready did not match the packed manifest')
        }
        for (const end = Date.now() + 10_000; !registration && Date.now() < end; await sleep(25)) {}
        if (!registration) throw new Error('Sidecar did not register a preview')
        return {
          ...proc,
          async stop () {
            await proc.stop()
            registration = undefined
            staged.clear()
          }
        }
      } catch (err) {
        await proc.stop()
        throw new Error(`${err.message}\n${proc.stderr()}`)
      }
    }
  }
  return host
}

// Simulate Alcove delivering the sidecar's staged items to a new Index turn,
// then notifying the sidecar that those specific revisions were sent.
// isImage: the page sends PNG, or JPEG for very large crops.
export const isImage = (b) => (b[0] === 0x89 && b[1] === 0x50 && b[2] === 0x4e && b[3] === 0x47) || (b[0] === 0xff && b[1] === 0xd8)

export async function sendPins (host, index, ws, sessionId, prompt) {
  const items = host.pins(ws.id)
  const dir = host.pinFiles()
  const ext = { 'image/png': '.png', 'image/jpeg': '.jpg', 'image/webp': '.webp' }
  const screenshots = []
  const text = items.map((p, i) => {
    let image = ''
    if (p.imageBase64 && ext[p.mediaType]) {
      const bytes = Buffer.from(p.imageBase64, 'base64')
      if (bytes.length) {
        const file = path.join(dir, 'pin-' + (i + 1) + ext[p.mediaType])
        fs.writeFileSync(file, bytes, { mode: 0o600 })
        screenshots.push({ file, bytes })
        image = `\n（框选区域截图：${file}）`
      }
    }
    return `${i + 1}. ${p.path} · ${p.where}${p.quote ? '「' + p.quote + '」' : ''}${p.extra ? '（' + p.extra + '）' : ''}：${p.note}` +
      (p.moved ? '\n（标注之后文件又被改过，编号可能已经错位，请按原文找）' : '') + image
  }).join('\n')
  await index.prompt(sessionId, [prompt, text].filter(Boolean).join('\n\n'))
  host.acknowledge(ws.id, items)
  return screenshots
}
