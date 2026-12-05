import fs from 'node:fs'
import { rpcPeer } from './rpc.mjs'
import { startPreview } from './preview-host.js'

const manifest = JSON.parse(fs.readFileSync(new URL('../package.json', import.meta.url)))
let preview
let started = false
let stopped = false
const host = rpcPeer(process.stdin, process.stdout, async (method, params) => {
  if (method === 'hello') {
    if (params.protocol !== 1 || started) throw Object.assign(new Error('Unsupported or repeated hello'), { code: -32602 })
    started = true
    // Return ready first; host calls are legal only after the handshake reply.
    setImmediate(async () => {
      if (stopped) return
      try {
        preview = await startPreview({ host, logger: { warn: (message) => process.stderr.write(message + '\n') } })
        if (stopped) { preview.close(); return }
        const result = await host.call('preview.register', { extensions: manifest.alcove.previews, url: preview.template })
        if (!result?.ok) throw new Error(`Preview registration refused: ${result?.reason ?? 'no reply'}`)
      } catch (err) {
        // A stop while preview.register waits rejects the call as the channel
        // closes: that is a normal shutdown, and stop() has already cleaned up.
        if (stopped) return
        process.stderr.write(`quire sidecar: ${err.message}\n`)
        preview?.close()
        process.exitCode = 1
        host.close()
        process.stdin.destroy()
      }
    })
    return { name: manifest.name, version: manifest.version, uiContributions: [] }
  }
  if (method === 'onClearPins') { await preview?.clearPins(params); return {} }
  throw Object.assign(new Error('Method not found'), { code: -32601 })
})
function stop () { stopped = true; preview?.close(); host.close(); process.stdin.destroy() }
process.stdin.on('end', stop)
process.on('SIGTERM', stop)
process.on('SIGINT', stop)
