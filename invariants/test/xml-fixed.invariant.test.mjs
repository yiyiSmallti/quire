// 已修复的反例（C1、C2）：plugin/lib/xml.js 的 parse 曾对截断的标签不终止（office_read 因此卡死），
// 曾对越界字符引用抛 RangeError。现在都抛 XmlError。
// 运行：cd invariants && node --test test/xml-fixed.invariant.test.mjs
import { test } from 'node:test'
import assert from 'node:assert/strict'
import { runIsolated, libUrl } from '../lib/util.mjs'

// QX-3 parse 对任意输入都在有限步内返回或抛 XmlError。
for (const input of ['<r><a/', '<r><a b="1"/', '<r><ab></abX']) {
  test(`QX-3 parse(${JSON.stringify(input)}) 在 3 秒内结束`, () => {
    const r = runIsolated(`const { parse } = await import(${JSON.stringify(libUrl('xml.js'))})
      try { parse(${JSON.stringify(input)}); console.log('returned') } catch (e) { console.log(e.constructor.name) }`, 3000)
    assert.equal(r.timedOut, false, '解析器死循环：在 i = end + 1 = 0 处回到文档开头反复解析，栈无限增长')
    assert.match(r.stdout, /XmlError/)
  })
}

// QX-4 parse 只抛 XmlError（调用方据此区分"文件坏了"和程序错误）。
test('QX-4 越界的字符引用抛 XmlError 而不是 RangeError', async () => {
  const { parse, XmlError } = await import('../../plugin/lib/xml.js')
  assert.throws(() => parse('<r>&#x110000;</r>'), XmlError)
})

// QX-5 office_read 对损坏的 .docx 在有限时间内回错误，而不是让 MCP 服务器整个卡住。
test('QX-5 office_read 读 document.xml 被截断的 docx 时不卡死', () => {
  const r = runIsolated(`
    import fs from 'node:fs'; import os from 'node:os'; import path from 'node:path'
    const { readZip, writeZip } = await import(${JSON.stringify(libUrl('zip.js'))})
    const { createTools } = await import(${JSON.stringify(libUrl('tools.js'))})
    const root = fs.mkdtempSync(path.join(os.tmpdir(), 'qx5-'))
    const tools = createTools({ root, host: { call: async () => ({ ok: true }) } })
    const t = (n) => tools.find((x) => x.name === n)
    await t('docx_create').execute({ file_path: 'a.docx', markdown: 'hello' }, {})
    const file = path.join(root, 'a.docx')
    const entries = readZip(fs.readFileSync(file)).map((e) => e.name === 'word/document.xml'
      ? { name: e.name, data: Buffer.from(e.data.toString('utf8').replace(/<\\/w:body>[\\s\\S]*$/, '').replace(/<w:p>[\\s\\S]*$/, '<w:p/')) } : e)
    fs.writeFileSync(file, writeZip(entries))
    try { await t('office_read').execute({ file_path: 'a.docx' }, {}); console.log('read') } catch (e) { console.log('error', e.message) }
  `, 5000)
  assert.equal(r.timedOut, false, 'office_read 在同步解析里死循环，工具调用永不返回，取消也无效')
})
