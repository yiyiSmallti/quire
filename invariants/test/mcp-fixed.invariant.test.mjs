// 已修复的反例（C1）：一个损坏的文件曾让整个 MCP 服务器失去响应，取消通知也无效。
// 运行：cd invariants && node --test test/mcp-fixed.invariant.test.mjs
import { test } from 'node:test'
import assert from 'node:assert/strict'
import fs from 'node:fs'
import os from 'node:os'
import path from 'node:path'
import { startMcp } from '../lib/mcp-client.mjs'
import { readZip, writeZip } from '../../plugin/lib/zip.js'

// QM-6 某个 tools/call 进行中（或被取消后），服务器仍在有限时间内回答别的请求（ping）。
test('QM-6 office_read 读损坏的 docx 时服务器仍能回答 ping', async () => {
  const dir = fs.realpathSync(fs.mkdtempSync(path.join(os.tmpdir(), 'qm6-')))
  const m = startMcp({ ALCOVE_WORKSPACE_DIR: dir })
  try {
    await m.call(0, 'initialize', { protocolVersion: '2025-06-18', capabilities: {} })
    await m.call(1, 'tools/call', { name: 'docx_create', arguments: { file_path: 'a.docx', markdown: 'hello' } })
    const file = path.join(dir, 'a.docx')
    fs.writeFileSync(file, writeZip(readZip(fs.readFileSync(file)).map((e) => e.name === 'word/document.xml'
      ? { name: e.name, data: Buffer.from(e.data.toString('utf8').replace(/<w:body>[\s\S]*$/, '<w:body><w:p/')) } : e)))
    m.send({ id: 2, method: 'tools/call', params: { name: 'office_read', arguments: { file_path: 'a.docx' } } })
    // office_read 先异步读文件，再同步解析；三条消息若同批到达，ping 会在解析开始前被回答。
    // 等 500ms 让解析真正开始，再发取消和 ping。
    await new Promise((resolve) => setTimeout(resolve, 500))
    m.send({ method: 'notifications/cancelled', params: { requestId: 2 } })
    m.send({ id: 3, method: 'ping' })
    let pong
    try { pong = await m.wait((j) => j.id === 3, 3000) } catch { pong = undefined }
    assert.ok(pong, '服务器的事件循环被同步解析占满：ping 没有回答，取消也不起作用')
  } finally { m.child.kill('SIGKILL') }
})
