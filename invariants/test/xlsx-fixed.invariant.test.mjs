// 已修复的反例（C6、C7）：xlsx 读写路径。
// 运行：cd invariants && node --test test/xlsx-fixed.invariant.test.mjs
import { test } from 'node:test'
import assert from 'node:assert/strict'
import { createXlsx, editXlsx, readXlsx } from '../../plugin/lib/xlsx.js'

const lastRow = (buf) => readXlsx(buf, { sheet: 'Main' }).split('\n').at(-1)

// QS-3 删掉与区间无关的行时，=SUM(A3:A2) 与等价的 =SUM(A2:A3) 一样平移（Excel 把反向区间当同一个区间）。
test('QS-3 反向区间在删行后不变成 #REF!', () => {
  const rows = [[0], [1], [2], [0], [0, '', '=SUM(A3:A2)', '=SUM(A2:A3)']]
  const { buffer } = createXlsx([{ name: 'Main', rows }])
  const after = lastRow(editXlsx(buffer, [{ op: 'delete_rows', sheet: 'Main', at: 1, count: 1 }]).buffer)
  // 修复前：| 4 | 0 |  | =SUM(#REF!) → #REF! | =SUM(A1:A2) → 3 |
  assert.equal(after, '| 4 | 0 |  | =SUM(A2:A1) → 3 | =SUM(A1:A2) → 3 |')
})

// QS-4 office_read 用常规格式显示数字时，要么显示的数与存的数相等（15 位有效数字内），要么用科学计数法表明是近似。
for (const v of [123456789012, 9007199254740993, 1234567890123.5]) {
  test(`QS-4 office_read 不把 ${v} 显示成另一个定点数`, () => {
    const { buffer } = createXlsx([{ name: 'Main', rows: [[v]] }])
    const shown = lastRow(buffer).split('|')[2].trim()
    const ok = /e/i.test(shown) || Number(shown) === +v.toPrecision(15)
    assert.ok(ok, `存的是 ${v}，office_read 显示 ${shown}`)
  })
}
