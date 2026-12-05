// XML 树的序列化/解析不变量（plugin/lib/xml.js）。
// QX-1 parse(serialize(t)) ≡ norm(t)：norm 对文本与属性值做 xmlSafe，合并相邻文本，丢掉空文本。
// QX-2 serialize 的输出里没有 XML 1.0 不允许的字符（来自文本和属性值的部分）。
import { test } from 'node:test'
import assert from 'node:assert/strict'
import fc from 'fast-check'
import { parse, serialize, doc, el, xmlSafe } from '../../plugin/lib/xml.js'

const nameArb = fc.tuple(fc.stringMatching(/^[a-z][a-z0-9]{0,6}$/), fc.option(fc.stringMatching(/^[a-z]{1,4}$/), { nil: undefined }))
  .map(([n, p]) => p ? `${p}:${n}` : n)
const textArb = fc.string({ unit: 'binary', maxLength: 40 })
const attrsArb = fc.uniqueArray(fc.tuple(nameArb, textArb), { selector: (x) => x[0], maxLength: 4 })
  .map((pairs) => Object.fromEntries(pairs))
const commentArb = fc.stringMatching(/^[a-z ]{0,10}$/).map((s) => ({ raw: `<!--${s}-->` }))
const kidOf = (inner) => fc.oneof(inner, textArb.map((t) => ({ text: t })), commentArb)
const nodeAt = fc.memo((d) => d <= 0
  ? fc.record({ name: nameArb, attrs: attrsArb, kids: fc.array(fc.oneof(textArb.map((t) => ({ text: t })), commentArb), { maxLength: 3 }) })
  : fc.record({ name: nameArb, attrs: attrsArb, kids: fc.array(kidOf(nodeAt(d - 1)), { maxLength: 4 }) }))
const node = nodeAt(3)

function norm (n) {
  if (n.raw !== undefined) return { raw: n.raw }
  if (n.text !== undefined) return { text: xmlSafe(n.text) }
  const kids = []
  for (const k of n.kids.map(norm)) {
    if (k.text !== undefined) {
      if (k.text === '') continue
      const last = kids[kids.length - 1]
      if (last && last.text !== undefined) { last.text += k.text; continue }
    }
    kids.push(k)
  }
  return { name: n.name, attrs: Object.fromEntries(Object.entries(n.attrs).map(([k, v]) => [k, xmlSafe(v)])), kids }
}

test('QX-1 parse(serialize(t)) 与规范化后的 t 相等', () => {
  fc.assert(fc.property(node, (root) => {
    const back = parse(serialize(doc(root))).root
    assert.deepEqual(back, norm(root))
  }), { numRuns: 3000 })
})

// XML 1.0 Char 产生式之外的字符（不含代理对的一半，那在 UTF-8 编码时才出现）。
const FORBIDDEN = /[\x00-\x08\x0B\x0C\x0E-\x1F￾￿]|[\uD800-\uDFFF]/u
test('QX-2 serialize 不输出 XML 1.0 禁止的字符', () => {
  fc.assert(fc.property(node, (root) => {
    const out = serialize(doc(root))
    assert.ok(!FORBIDDEN.test(out), JSON.stringify(out))
  }), { numRuns: 3000 })
})
