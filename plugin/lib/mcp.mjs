import net from 'node:net'
import fs from 'node:fs'
import { createTools } from './tools.js'
import { rpcPeer } from './rpc.mjs'

const manifest = JSON.parse(fs.readFileSync(new URL('../package.json', import.meta.url)))
let hostPromise
let socket
async function connectHost () {
  if (!hostPromise) {
    hostPromise = (async () => {
      if (!process.env.ALCOVE_PLUGIN_HOST || !process.env.ALCOVE_PLUGIN_HOST_TOKEN) throw new Error('Alcove plugin host channel is unavailable')
      socket = net.createConnection(process.env.ALCOVE_PLUGIN_HOST)
      await new Promise((resolve, reject) => { socket.once('connect', resolve); socket.once('error', reject) })
      const peer = rpcPeer(socket, socket, async (method) => {
        // Quire's tools do not hold pins; the sidecar owns the page's annotations.
        if (method === 'pins.clear') return {}
        throw Object.assign(new Error('Method not found'), { code: -32601 })
      })
      socket.on('close', () => { peer.close(); hostPromise = undefined })
      const hello = await peer.call('host.hello', { protocol: 'alcove-plugin/1', token: process.env.ALCOVE_PLUGIN_HOST_TOKEN, pid: process.pid }, 10000)
      if (hello?.ok === false) { socket.destroy(); throw new Error(hello.reason ?? 'Host handshake refused') }
      return peer
    })().catch((err) => { socket?.destroy(); hostPromise = undefined; throw err })
  }
  return hostPromise
}
const tools = createTools({ host: { call: async (method, params) => (await connectHost()).call(method, params) } })
const readonly = new Set(['office_read', 'office_preview'])
let initialized = false
const active = new Map()
rpcPeer(process.stdin, process.stdout, async (method, params, frame) => {
  if (method === 'initialize') {
    initialized = true
    return { protocolVersion: ['2024-11-05', '2025-03-26', '2025-06-18'].includes(params.protocolVersion) ? params.protocolVersion : '2025-06-18', capabilities: { tools: {} }, serverInfo: { name: manifest.name, version: manifest.version } }
  }
  if (method === 'notifications/initialized') return
  if (method === 'notifications/cancelled') { active.get(params.requestId)?.abort(); return }
  if (!initialized) throw Object.assign(new Error('Initialize first'), { code: -32000 })
  if (method === 'ping') return {}
  if (method === 'tools/list') return { tools: tools.map((t) => ({ name: t.name, description: t.description, inputSchema: t.parameters, annotations: { readOnlyHint: readonly.has(t.name) } })) }
  if (method === 'tools/call') {
    const t = tools.find((t) => t.name === params.name)
    if (!t) throw Object.assign(new Error('Unknown tool'), { code: -32602 })
    const controller = new AbortController()
    active.set(frame.id, controller)
    try {
      if (process.env.ALCOVE_READ_ONLY === '1' && !readonly.has(t.name)) throw new Error('file access denied under read-only mode')
      const result = await t.execute(params.arguments ?? {}, { signal: controller.signal })
      return { content: [{ type: 'text', text: result.text }] }
    } catch (err) {
      return { isError: true, content: [{ type: 'text', text: err.message }] }
    } finally { active.delete(frame.id) }
  }
  throw Object.assign(new Error('Method not found'), { code: -32601 })
})
process.stdin.on('end', () => { socket?.destroy() })
