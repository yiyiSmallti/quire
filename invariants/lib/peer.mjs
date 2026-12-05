// 以子进程拉起 plugin/lib 下的某个入口，按行收发 JSON-RPC（假宿主一侧）。
import { spawn } from 'node:child_process'
import { lib } from './util.mjs'

export function startPeer (entry, env = {}) {
  const child = spawn(process.execPath, [lib(entry)], { env: { ...process.env, ...env }, stdio: ['pipe', 'pipe', 'pipe'] })
  let buf = ''
  let stderr = ''
  const frames = []
  const waiters = []
  child.stderr.setEncoding('utf8')
  child.stderr.on('data', (d) => { stderr += d })
  child.stdout.setEncoding('utf8')
  child.stdout.on('data', (d) => {
    buf += d
    let i
    while ((i = buf.indexOf('\n')) >= 0) {
      const line = buf.slice(0, i); buf = buf.slice(i + 1)
      const f = { line, json: JSON.parse(line), at: frames.length }
      frames.push(f)
      for (const w of [...waiters]) if (w.match(f.json)) { waiters.splice(waiters.indexOf(w), 1); w.resolve(f) }
    }
  })
  const exited = new Promise((resolve) => child.on('exit', (code, signal) => resolve({ code, signal })))
  const wait = (match, ms = 10000) => new Promise((resolve, reject) => {
    const hit = frames.find((f) => match(f.json))
    if (hit) return resolve(hit)
    const t = setTimeout(() => reject(new Error('timeout waiting for frame')), ms)
    waiters.push({ match, resolve: (f) => { clearTimeout(t); resolve(f) } })
  })
  const send = (obj) => child.stdin.write(JSON.stringify({ jsonrpc: '2.0', ...obj }) + '\n')
  const exitWithin = (ms) => Promise.race([exited, new Promise((resolve) => setTimeout(() => resolve(null), ms))])
  return { child, send, wait, frames, exited, exitWithin, stderr: () => stderr, kill: () => child.kill('SIGKILL') }
}
