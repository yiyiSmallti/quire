// Run the packed MCP server through real Index with a loopback model.
import { spawn } from 'node:child_process'
import fs from 'node:fs'
import http from 'node:http'
import path from 'node:path'
import { ROOT, attempt, run, tail } from './harness.mjs'

export const node = process.env.QUIRE_E2E_NODE ? path.resolve(process.env.QUIRE_E2E_NODE) : process.execPath

export function indexBin () {
  if (!process.env.QUIRE_E2E_INDEX_BIN) {
    throw new Error('Set QUIRE_E2E_INDEX_BIN to the real Index executable or bin.js')
  }
  const bin = path.resolve(process.env.QUIRE_E2E_INDEX_BIN)
  fs.accessSync(bin, /\.[cm]?js$/.test(bin) ? fs.constants.R_OK : fs.constants.X_OK)
  return bin
}

// Use npm's actual files allowlist and archive layout. npm and tar work offline.
export async function pack (work, dir = path.join(ROOT, 'plugin')) {
  const env = { npm_config_userconfig: '/dev/null', npm_config_cache: path.join(work, 'npm-cache') }
  const output = await run(env, work, 'npm', ['pack', '--offline', '--ignore-scripts', '--json', dir])
  const [{ filename }] = JSON.parse(output)
  const stage = fs.mkdtempSync(path.join(work, 'installed-'))
  await run({}, work, 'tar', ['-xzf', path.join(work, filename), '-C', stage])
  const root = path.join(stage, 'package')
  const manifest = JSON.parse(fs.readFileSync(path.join(root, 'package.json'), 'utf8'))
  return { root, manifest, lib: path.join(root, 'lib') }
}

export function mcpConfig (home, workspace, packages, hostEnv = {}, readOnly = false) {
  const mcpServers = {}
  const skillDirs = []
  for (const { root, manifest } of packages) {
    const expand = (s) => s.replaceAll('${package}', root)
    skillDirs.push(...(manifest.alcove?.skillDirs ?? []).map((dir) => path.resolve(root, dir)))
    const declarations = Object.entries(manifest.alcove?.mcp ?? {})
    if (!declarations.length) throw new Error(`${manifest.name} has no alcove.mcp in the npm package`)
    for (const [name, server] of declarations) {
      const prefix = manifest.name.split('/').at(-1) + '-' + name
      let key = prefix
      for (let n = 2; mcpServers[key]; n++) key = prefix + '-' + n
      const platform = process.platform === 'win32' ? 'windows' : process.platform
      const command = typeof server.command === 'string' ? server.command : server.command[platform]
      mcpServers[key] = {
        plugin: manifest.name,
        command: command === 'node' ? node : path.resolve(root, command),
        args: (server.args ?? []).map(expand),
        cwd: workspace.dir,
        env: {
          ...Object.fromEntries(Object.entries(server.env ?? {}).map(([k, v]) => [k, expand(v)])),
          ...hostEnv,
          ALCOVE_WORKSPACE_ID: workspace.id,
          ALCOVE_WORKSPACE_DIR: workspace.dir,
          ALCOVE_NODE: node,
          ...(readOnly ? { ALCOVE_READ_ONLY: '1' } : {})
        }
      }
    }
  }
  const config = path.join(home, 'mcp.json')
  fs.writeFileSync(config, JSON.stringify({ mcpServers }), { mode: 0o600 })
  return {
    ALCOVE_MCP_CONFIG: config,
    ...(skillDirs.length ? { ALCOVE_PLUGIN_SKILL_DIRS: skillDirs.join(path.delimiter) } : {}),
    ...(readOnly ? { ALCOVE_READ_ONLY: '1' } : {})
  }
}

export function rpcEndpoint (readable, writable, { onRequest, onNotify } = {}) {
  let next = 0
  let closed = false
  const pending = new Map()
  let buffer = ''
  const send = (frame) => writable.write(JSON.stringify({ jsonrpc: '2.0', ...frame }) + '\n')
  function close (err = new Error('JSON-RPC connection closed')) {
    if (closed) return
    closed = true
    for (const { reject } of pending.values()) reject(err)
    pending.clear()
  }
  readable.on('end', () => close())
  readable.on('close', () => close())
  readable.on('error', close)
  writable.on('error', close)
  readable.setEncoding('utf8')
  readable.on('data', (chunk) => {
    buffer += chunk
    // JSON can contain U+2028/U+2029 inside strings. Only LF ends a frame.
    let newline
    while (!closed && (newline = buffer.indexOf('\n')) >= 0) {
      const line = buffer.slice(0, newline)
      buffer = buffer.slice(newline + 1)
      if (line.trim()) void frame(line)
    }
  })
  async function frame (line) {
    let f
    try { f = JSON.parse(line) } catch {
      close(new Error('Invalid LF-delimited JSON-RPC frame'))
      return
    }
    if (!f.method) {
      const p = pending.get(f.id)
      if (!p) return
      if (f.error) p.reject(new Error(`JSON-RPC ${f.error.code}: ${f.error.message}`))
      else p.resolve(f.result)
      return
    }
    if (f.id == null) {
      onNotify?.(f)
      return
    }
    try {
      if (!onRequest) throw Object.assign(new Error(`unknown method: ${f.method}`), { code: -32601 })
      const result = await onRequest(f.method, f.params)
      if (!closed) send({ id: f.id, result })
    } catch (err) {
      if (!closed) send({ id: f.id, error: { code: err.code ?? -32603, message: err.message } })
    }
  }
  return {
    notify (method, params) { send({ method, params }) },
    async call (method, params, timeout = 20_000) {
      if (closed) throw new Error(`JSON-RPC connection closed before ${method}`)
      const id = ++next
      let timer
      try {
        return await new Promise((resolve, reject) => {
          timer = setTimeout(() => reject(new Error(`JSON-RPC ${method} timed out`)), timeout)
          pending.set(id, { resolve, reject })
          send({ id, method, params })
        })
      } finally {
        clearTimeout(timer)
        pending.delete(id)
      }
    }
  }
}

// A fresh env prevents real model credentials or unrelated plugin settings from
// entering either child. Both subprocesses have their own scratch home.
export function startProcess (command, args, cwd, home, env, cleanup, handler) {
  fs.mkdirSync(home, { recursive: true })
  const child = spawn(command, args, {
    cwd,
    env: { HOME: home, PATH: process.env.PATH, TMPDIR: process.env.TMPDIR || '/tmp', ...env },
    stdio: ['pipe', 'pipe', 'pipe']
  })
  let stderr = ''
  child.stderr.setEncoding('utf8')
  child.stderr.on('data', (data) => { stderr += data })
  child.on('error', (err) => { stderr += err.message })
  const exited = new Promise((resolve) => child.once('close', resolve))
  const rpc = rpcEndpoint(child.stdout, child.stdin, handler)
  let stopping
  function stop () {
    stopping ??= (async () => {
      await rpc.call('shutdown', {}, 1000).catch(() => {})
      child.stdin.end()
      const timer = setTimeout(() => child.kill('SIGKILL'), 3000)
      await exited
      clearTimeout(timer)
    })()
    return stopping
  }
  cleanup.add(stop)
  return { rpc, stop, pid: child.pid, stderr: () => stderr }
}

export async function startIndex (work, workspace, model, cleanup, packages, { hostEnv, readOnly } = {}) {
  const home = fs.mkdtempSync(path.join(work, 'index-'))
  const bin = indexBin()
  const args = ['--home', home]
  if (/\.[cm]?js$/.test(bin)) args.unshift(bin)
  const events = []
  const proc = startProcess(args[0] === bin ? node : bin, args, workspace.dir, home, {
    ...(process.env.ALCOVE_RUNTIME_MODULES ? { ALCOVE_RUNTIME_MODULES: process.env.ALCOVE_RUNTIME_MODULES } : {}),
    ...mcpConfig(home, workspace, packages, hostEnv, readOnly),
    ALCOVE_CUSTOM_BASE_URL: model.url,
    ALCOVE_CUSTOM_MODEL: 'quire-fixture',
    ALCOVE_CUSTOM_API: 'openai-completions',
    ALCOVE_CUSTOM_API_KEY: 'fake-quire-e2e',
    ALCOVE_COMPACTION: '{"auto":false}'
  }, cleanup, { onNotify: (f) => events.push(f) })
  try {
    const init = await proc.rpc.call('initialize', { cwd: workspace.dir, provider: 'custom', model: 'quire-fixture' })
    if (init?.serverInfo?.name !== 'precinct-index') throw new Error('The configured binary did not identify as precinct-index')
  } catch (err) {
    await proc.stop()
    throw new Error(`${err.message}\n${tail(proc.stderr(), 12)}`)
  }
  return {
    ...proc,
    async prompt (sessionId, text) {
      const from = events.length
      await proc.rpc.call('session/prompt', { sessionId, contentBlocks: [{ type: 'text', text }] })
      await proc.rpc.call('session/wait', { sessionId }, 55_000)
      const timeline = events.slice(from).filter((f) => f.method === 'session.event' && f.params.sessionId === sessionId).map((f) => f.params.event)
      const end = timeline.find((e) => e.type === 'turn/end')?.data.reason
      if (end?.kind !== 'completed') throw new Error(`Index turn ended with ${JSON.stringify(end)}`)
      if (model.error) throw model.error
      const results = timeline.filter((e) => e.type === 'tool/result').map((e) => e.data.message)
      if (results.length !== model.results.length) throw new Error(`Index produced ${results.length} tool results, model received ${model.results.length}`)
      // OpenAI chat completions do not transmit Index's isError bit.
      model.results.forEach((r, i) => { r.isError = results[i].isError === true })
    }
  }
}

export async function turn (work, workspace, model, cleanup, packages, text, session = 'main-quire-e2e', opts) {
  let index
  const err = await attempt(async () => {
    index = await startIndex(work, workspace, model, cleanup, packages, opts)
    await index.prompt(session, text)
  })
  await index?.stop()
  return { err, stderr: index?.stderr() ?? '' }
}

const contentText = (v) => typeof v === 'string' ? v : Array.isArray(v) ? v.map((b) => b?.text ?? '').join('\n') : ''

export async function startModel (cleanup, script = [], reply = 'done') {
  const model = { script, reply, results: [], tools: [], system: '', prompt: '' }
  const server = http.createServer(async (req, res) => {
    try {
      if (req.method !== 'POST' || req.url !== '/v1/chat/completions') throw new Error(`Unexpected model route ${req.method} ${req.url}`)
      let raw = ''
      for await (const chunk of req) raw += chunk
      const body = JSON.parse(raw)
      const messages = body.messages
      model.results = messages.filter((m) => m.role === 'tool').map((m) => ({ text: contentText(m.content) }))
      model.tools = (body.tools ?? []).map((t) => t.function.name)
      model.system = messages.filter((m) => ['developer', 'system'].includes(m.role)).map((m) => contentText(m.content)).join('\n')
      model.prompt = messages.map((m) => contentText(m.content)).join('\n')
        const i = model.results.length
      const call = model.script[i]
      const delta = call
        ? { tool_calls: [{ index: 0, id: `call-${i + 1}`, type: 'function', function: { name: call.name, arguments: JSON.stringify(call.input) } }] }
        : { content: model.reply }
      res.writeHead(200, { 'content-type': 'text/event-stream' })
      const send = (delta, finish_reason) => res.write(`data: ${JSON.stringify({
        id: 'quire-fixture', object: 'chat.completion.chunk', created: 1, model: body.model,
        choices: [{ index: 0, delta, finish_reason }]
      })}\n\n`)
      send({ role: 'assistant', ...delta }, null)
      send({}, call ? 'tool_calls' : 'stop')
      res.end('data: [DONE]\n\n')
    } catch (err) {
      model.error = err
      res.writeHead(400, { 'content-type': 'application/json' })
      res.end(JSON.stringify({ error: { message: err.message } }))
    }
  })
  await new Promise((resolve, reject) => {
    server.once('error', reject)
    server.listen(0, '127.0.0.1', resolve)
  })
  model.url = `http://127.0.0.1:${server.address().port}/v1`
  cleanup.add(() => new Promise((resolve) => { server.closeAllConnections(); server.close(resolve) }))
  return model
}
