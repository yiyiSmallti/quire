// 用子进程拉起 plugin/lib/mcp.mjs，按行收发 JSON-RPC。
import { spawn } from 'node:child_process'
import { lib } from './util.mjs'

export function startMcp (env = {}) {
  const child = spawn(process.execPath, [lib('mcp.mjs')], { env: { ...process.env, ...env }, stdio: ['pipe', 'pipe', 'pipe'] })
  let buf = ''
  const frames = []
  const waiters = []
  child.stdout.setEncoding('utf8')
  child.stdout.on('data', (d) => {
    buf += d
    let i
    while ((i = buf.indexOf('\n')) >= 0) {
      const line = buf.slice(0, i); buf = buf.slice(i + 1)
      const f = { line, json: JSON.parse(line) }
      frames.push(f)
      for (const w of [...waiters]) if (w.match(f.json)) { waiters.splice(waiters.indexOf(w), 1); w.resolve(f) }
    }
  })
  const wait = (match, ms = 10000) => new Promise((resolve, reject) => {
    const hit = frames.find((f) => match(f.json))
    if (hit) return resolve(hit)
    const t = setTimeout(() => reject(new Error('timeout waiting for frame')), ms)
    waiters.push({ match, resolve: (f) => { clearTimeout(t); resolve(f) } })
  })
  const sendRaw = (s) => child.stdin.write(s)
  const send = (obj) => sendRaw(JSON.stringify({ jsonrpc: '2.0', ...obj }) + '\n')
  const call = async (id, method, params) => { send({ id, method, params }); return (await wait((j) => j.id === id && !j.method)).json }
  const stop = () => { child.stdin.end(); child.kill() }
  return { child, send, sendRaw, call, wait, frames, stop }
}
