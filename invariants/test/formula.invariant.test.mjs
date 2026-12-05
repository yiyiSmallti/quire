// 单元格地址与公式平移的不变量（plugin/lib/formula.js）。
// QF-1 colName 与 colNum 在 1..18278（A..ZZZ，覆盖 Excel 的 XFD=16384）上互为逆映射：有限域穷举，已证明。
// QF-2 parseCell(cellName(r, c)) = { r, c }，且 $ 绝对标记不改变解析结果。
// QF-3 shift(shift(f, dr, dc), -dr, -dc) = f（所有相对引用平移后仍在 ≥1 的范围内时）。
import { test } from 'node:test'
import assert from 'node:assert/strict'
import fc from 'fast-check'
import { colName, colNum, parseCell, cellName, shift, parseRange } from '../../plugin/lib/formula.js'

test('QF-1 colName/colNum 在 A..ZZZ 上互逆（穷举）', () => {
  const seen = new Set()
  for (let n = 1; n <= 18278; n++) {
    const s = colName(n)
    assert.match(s, /^[A-Z]{1,3}$/)
    assert.equal(colNum(s), n)
    assert.equal(colNum(s.toLowerCase()), n)
    seen.add(s)
  }
  assert.equal(seen.size, 18278) // 26 + 26² + 26³：每个 1–3 个字母的列名都被取到
})

test('QF-2 parseCell(cellName(r,c)) 往返', () => {
  fc.assert(fc.property(fc.integer({ min: 1, max: 1048576 }), fc.integer({ min: 1, max: 16384 }), fc.boolean(), fc.boolean(), (r, c, ac, ar) => {
    assert.deepEqual(parseCell(cellName(r, c)), { r, c })
    assert.deepEqual(parseCell(`${ac ? '$' : ''}${colName(c)}${ar ? '$' : ''}${r}`), { r, c })
    assert.deepEqual(parseRange(`${cellName(r, c)}:${cellName(r, c)}`), { r1: r, c1: c, r2: r, c2: c })
  }), { numRuns: 5000 })
})

const refArb = fc.record({ c: fc.integer({ min: 30, max: 300 }), r: fc.integer({ min: 30, max: 5000 }), ac: fc.boolean(), ar: fc.boolean(), sheet: fc.constantFrom('', 'Sheet2!', "'My Sheet'!") })
  .map(({ c, r, ac, ar, sheet }) => `${sheet}${ac ? '$' : ''}${colName(c)}${ar ? '$' : ''}${r}`)
const formulaArb = fc.array(fc.oneof(refArb, fc.tuple(refArb, refArb).map(([a, b]) => `${a}:${b.replace(/^.*!/, '')}`), fc.constantFrom('1', '"A1"', 'SUM(', ')', '+', '*', ',', ' ')), { minLength: 1, maxLength: 8 })
  .map((parts) => parts.join(''))

test('QF-3 shift 的反向平移还原公式', () => {
  fc.assert(fc.property(formulaArb, fc.integer({ min: -25, max: 25 }), fc.integer({ min: -25, max: 25 }), (f, dr, dc) => {
    let once
    try { once = shift(f, dr, dc) } catch { return } // 记号化不了的随机拼接跳过
    assert.equal(shift(once, -dr, -dc), f)
  }), { numRuns: 5000 })
})
