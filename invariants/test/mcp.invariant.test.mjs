// quire 的 MCP 服务器（plugin/lib/mcp.mjs + rpc.mjs）协议不变量。
// QM-1 initialize 之前除 ping 外的请求一律报错，不执行工具。
// QM-2 tools/list：工具名唯一，满足模型接口的名字约束 ^[a-zA-Z0-9_-]{1,64}$，且加上 Charter 规定的前缀
//      "<键>__"（键 quire-office）后仍不超过 64 个字符；inputSchema 是 object。
// QM-3 只读工作区（ALCOVE_READ_ONLY=1）：readOnlyHint=false 的每个工具调用都失败且不落盘（8 个工具穷举）。
// QM-4 每个带 id 的请求恰好得到一个同 id 的响应（乱序并发、数字/字符串 id）。
// QM-5 帧化：任意字符串（含 U+2028/U+2029、拆在多字节中间的分片）经 rpcPeer 原样往返。
import { test } from 'node:test'
import assert from 'node:assert/strict'
import fs from 'node:fs'
import os from 'node:os'
import path from 'node:path'
import { PassThrough } from 'node:stream'
import fc from 'fast-check'
import { startMcp } from '../lib/mcp-client.mjs'
import { rpcPeer } from '../../plugin/lib/rpc.mjs'

const ws = () => fs.realpathSync(fs.mkdtempSync(path.join(os.tmpdir(), 'qm-')))
const init = (m) => m.call(0, 'initialize', { protocolVersion: '2025-06-18', capabilities: { sampling: {} }, clientInfo: { name: 't', version: '0' } })

test('QM-1 initialize 之前不执行工具', async () => {
  const dir = ws()
  const m = startMcp({ ALCOVE_WORKSPACE_DIR: dir })
  try {
    const r = await m.call(1, 'tools/call', { name: 'docx_create', arguments: { file_path: 'a.docx', markdown: 'x' } })
    assert.ok(r.error)
    assert.equal(fs.existsSync(path.join(dir, 'a.docx')), false)
    assert.ok((await m.call(2, 'tools/list', {})).error)
  } finally { m.stop() }
})

test('QM-2 工具名与 schema 满足宿主和模型接口的约束', async () => {
  const m = startMcp({ ALCOVE_WORKSPACE_DIR: ws() })
  try {
    await init(m)
    const { result } = await m.call(1, 'tools/list', {})
    const names = result.tools.map((t) => t.name)
    assert.equal(new Set(names).size, names.length)
    for (const t of result.tools) {
      assert.match(t.name, /^[a-zA-Z0-9_-]{1,64}$/)
      assert.ok(`quire-office__${t.name}`.length <= 64)
      assert.equal(t.inputSchema.type, 'object')
      assert.equal(typeof t.annotations?.readOnlyHint, 'boolean')
    }
  } finally { m.stop() }
})

test('QM-3 只读工作区里非只读工具全部失败且不落盘（穷举 8 个工具）', async () => {
  const dir = ws()
  fs.writeFileSync(path.join(dir, 'keep.txt'), 'k')
  const m = startMcp({ ALCOVE_WORKSPACE_DIR: dir, ALCOVE_READ_ONLY: '1' })
  try {
    await init(m)
    const { result } = await m.call(1, 'tools/list', {})
    const args = {
      docx_create: { file_path: 'a.docx', markdown: '# x' }, docx_edit: { file_path: 'a.docx', edits: [{ op: 'append', markdown: 'y' }] },
      xlsx_create: { file_path: 'a.xlsx', sheets: [{ name: 'S', rows: [[1]] }] }, xlsx_edit: { file_path: 'a.xlsx', edits: [{ op: 'set', cell: 'A1', value: 2 }] },
      pptx_create: { file_path: 'a.pptx', slides: [{ title: 't' }] }, pptx_edit: { file_path: 'a.pptx', edits: [{ op: 'notes', slide: 1, text: 'n' }] }
    }
    let id = 10
    for (const t of result.tools) {
      if (t.annotations.readOnlyHint) continue
      assert.ok(args[t.name], `没有为 ${t.name} 准备参数：工具集变了，更新本测试`)
      const r = await m.call(id++, 'tools/call', { name: t.name, arguments: args[t.name] })
      assert.equal(r.result?.isError, true, t.name)
    }
    assert.deepEqual(fs.readdirSync(dir), ['keep.txt'])
  } finally { m.stop() }
})

test('QM-4 每个请求恰好一个响应', async () => {
  const m = startMcp({ ALCOVE_WORKSPACE_DIR: ws() })
  try {
    await init(m)
    await fc.assert(fc.asyncProperty(fc.uniqueArray(fc.oneof(fc.integer({ min: 1, max: 1e9 }), fc.stringMatching(/^[a-z0-9-]{1,12}$/)), { minLength: 1, maxLength: 20 }), async (ids) => {
      const start = m.frames.length
      const methods = ['ping', 'tools/list', 'nope/unknown', 'tools/call']
      ids.forEach((id, i) => m.send({ id, method: methods[i % 4], params: methods[i % 4] === 'tools/call' ? { name: 'office_read', arguments: { file_path: 'missing.docx' } } : {} }))
      await Promise.all(ids.map((id) => m.wait((j) => j.id === id && !j.method && m.frames.indexOf(m.frames.find((f) => f.json === j)) >= start)))
      await new Promise((r) => setTimeout(r, 50))
      const got = m.frames.slice(start).map((f) => f.json.id)
      assert.deepEqual([...got].sort(), [...ids].sort())
    }), { numRuns: 60 })
  } finally { m.stop() }
})

test('QM-5 rpcPeer 帧化往返', async () => {
  await fc.assert(fc.asyncProperty(fc.array(fc.string({ unit: 'binary', maxLength: 50 }), { minLength: 1, maxLength: 6 }), fc.integer({ min: 1, max: 7 }), async (texts, cut) => {
    const a2b = new PassThrough(); const b2a = new PassThrough()
    // 把 a 写出的字节按 cut 字节一片转给 b，故意切在 UTF-8 多字节中间。
    const wire = new PassThrough()
    a2b.on('data', (d) => { for (let i = 0; i < d.length; i += cut) wire.write(d.subarray(i, i + cut)) })
    rpcPeer(wire, b2a, async (method, params) => ({ echo: params.t }))
    const a = rpcPeer(b2a, a2b)
    for (const t of texts) assert.equal((await a.call('echo', { t }, 2000)).echo, t)
  }), { numRuns: 300 })
})
