// Newline-delimited JSON-RPC shared by the MCP and sidecar host channels.

export function rpcPeer (input, output, handle = async () => { throw Object.assign(new Error('Method not found'), { code: -32601 }) }) {
  let sequence = 0
  let closed = false
  const pending = new Map()
  // Some Node readline versions also split Unicode line separators, which
  // are valid inside JSON strings. Frame on LF only and escape them on output
  // for peers using readline (including existing MCP clients).
  const send = (frame) => {
    if (!closed) output.write(JSON.stringify({ jsonrpc: '2.0', ...frame }).replace(/\u2028/g, '\\u2028').replace(/\u2029/g, '\\u2029') + '\n')
  }
  let buffer = ''
  input.setEncoding('utf8')
  input.on('data', (chunk) => {
    if (closed) return
    buffer += chunk
    let end
    while ((end = buffer.indexOf('\n')) >= 0) {
      const line = buffer.slice(0, end)
      buffer = buffer.slice(end + 1)
      void receive(line)
    }
  })
  async function receive (line) {
    let frame
    try { frame = JSON.parse(line) } catch { send({ id: null, error: { code: -32700, message: 'Invalid JSON' } }); return }
    if (!frame || frame.jsonrpc !== '2.0') { send({ id: frame?.id ?? null, error: { code: -32600, message: 'Invalid request' } }); return }
    if (!frame.method) {
      const p = pending.get(frame.id)
      if (!p) return
      pending.delete(frame.id); clearTimeout(p.timer)
      if (frame.error) p.reject(new Error(frame.error.message))
      else p.resolve(frame.result)
      return
    }
    try {
      const result = await handle(frame.method, frame.params ?? {}, frame)
      if (frame.id !== undefined) send({ id: frame.id, result: result ?? {} })
    } catch (err) {
      if (frame.id !== undefined) send({ id: frame.id, error: { code: err.code ?? -32603, message: err.message } })
      else process.stderr.write(`quire: ${err.message}\n`)
    }
  }
  function close () {
    closed = true
    for (const p of pending.values()) { clearTimeout(p.timer); p.reject(new Error('Host channel closed')) }
    pending.clear()
    buffer = ''
  }
  input.on('end', close)
  input.on('error', close)
  output.on('error', close)
  return {
    send, close,
    call (method, params = {}, timeout = 30000) {
      if (closed) return Promise.reject(new Error('Host channel closed'))
      const id = `quire-${++sequence}`
      return new Promise((resolve, reject) => {
        const timer = setTimeout(() => { pending.delete(id); reject(new Error(`Host call timed out: ${method}`)) }, timeout)
        pending.set(id, { resolve, reject, timer })
        send({ id, method, params })
      })
    }
  }
}
