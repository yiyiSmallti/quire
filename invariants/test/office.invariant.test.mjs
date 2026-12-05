// docx / pptx 的生成→读取往返。
// QO-1 createDocx(纯文本段落) → readDocx 逐段返回原文（含 XML 特殊字符、中文、连续空格）。
// QO-2 createPptx(标题 + 要点) → readPptx 逐页返回原标题与原要点。
// QO-3 生成的包本身是合法 ZIP，且每个 XML 部件都能被 xml.js 解析、再序列化后重新解析得到同一棵树。
import { test } from 'node:test'
import assert from 'node:assert/strict'
import fc from 'fast-check'
import { libUrl } from '../lib/util.mjs'

const { createDocx, readDocx } = await import(libUrl('docx.js'))
const { createPptx, readPptx } = await import(libUrl('pptx.js'))
const { readZip } = await import(libUrl('zip.js'))
const xml = await import(libUrl('xml.js'))

// 不含 Markdown 记号（* _ # ` [ ] ! | > - 数字加点 等）的“纯文本”字符集；包含 XML 特殊字符。
const plainChar = fc.constantFrom(...'abcXYZ019 中文é<&"\'(),;:?'.split(''))
const plain = fc.array(plainChar, { minLength: 1, maxLength: 30 }).map((a) => a.join('').replace(/^ +| +$/g, '')).filter((s) => s.length > 0 && !/^\d/.test(s))

test('QO-1 docx 生成→读取保持段落文本', async () => {
  await fc.assert(fc.asyncProperty(fc.array(plain, { minLength: 1, maxLength: 6 }), async (paras) => {
    const { buffer } = await createDocx(paras.join('\n\n'), {})
    const lines = readDocx(buffer).split('\n').filter((l) => /^\[p\d+\] /.test(l)).map((l) => l.replace(/^\[p\d+\] /, ''))
    assert.deepEqual(lines, paras)
  }), { numRuns: 300 })
})

test('QO-2 pptx 生成→读取保持标题与要点', async () => {
  const slide = fc.record({ title: plain, bullets: fc.array(plain, { minLength: 1, maxLength: 4 }) })
  await fc.assert(fc.asyncProperty(fc.array(slide, { minLength: 1, maxLength: 4 }), async (slides) => {
    const { buffer } = await createPptx(slides, {}, {})
    const out = readPptx(buffer)
    const titles = [...out.matchAll(/^\[s\d+\.\d+\] title: (.*)$/gm)].map((m) => m[1])
    // 只有一条要点时 readPptx 写成同一行的 "content: 文本"，多条时逐行 "  - 文本"。
    const bullets = [...out.matchAll(/^\[s\d+\.\d+\] content: (.+)$|^ {2}- (.*)$/gm)].map((m) => m[1] ?? m[2])
    assert.deepEqual(titles, slides.map((s) => s.title))
    assert.deepEqual(bullets, slides.flatMap((s) => s.bullets))
  }), { numRuns: 200 })
})

test('QO-3 生成的包里每个 XML 部件都可解析且解析/序列化稳定', async () => {
  const d = (await createDocx('a\n\nb', {})).buffer
  const p = (await createPptx([{ title: 't', bullets: ['x'] }], {}, {})).buffer
  for (const buf of [d, p]) {
    const entries = readZip(buf)
    assert.ok(entries.some((e) => e.name === '[Content_Types].xml'))
    for (const { name: n, data } of entries.filter((e) => /\.(xml|rels)$/.test(e.name))) {
      const a = xml.parse(data.toString('utf8'))
      const b = xml.parse(xml.serialize(a))
      assert.deepEqual(b, a, n)
    }
  }
})
