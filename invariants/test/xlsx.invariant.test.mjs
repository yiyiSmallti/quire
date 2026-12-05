// xlsx 编辑的不变量（plugin/lib/xlsx.js，经 createXlsx/editXlsx/readXlsx 这条工具实际走的路径）。
// QS-1 在第 k 行前插入 n 行再删掉这 n 行，office_read 看到的整张表（值、公式、缓存结果）不变；列同理。
// QS-2 rename_sheet 再改回原名，公式与结果不变。
import { test } from 'node:test'
import assert from 'node:assert/strict'
import fc from 'fast-check'
import { createXlsx, editXlsx, readXlsx } from '../../plugin/lib/xlsx.js'
import { colName } from '../../plugin/lib/formula.js'

const R = 6
const C = 5
const cellRef = fc.record({ r: fc.integer({ min: 1, max: R }), c: fc.integer({ min: 1, max: C }) }).map(({ r, c }) => ({ r, c }))
const refIn = cellRef.map(({ r, c }) => colName(c) + r)
// 区间两端按左上、右下给出（反向区间的情况见 test/xlsx-fixed.invariant.test.mjs）。
const rangeIn = fc.tuple(cellRef, cellRef).map(([a, b]) => `${colName(Math.min(a.c, b.c))}${Math.min(a.r, b.r)}:${colName(Math.max(a.c, b.c))}${Math.max(a.r, b.r)}`)
const cellArb = fc.oneof(
  fc.integer({ min: -1000, max: 1000 }),
  fc.stringMatching(/^[a-z ]{0,6}$/),
  fc.constant(null),
  rangeIn.map((g) => `=SUM(${g})`),
  fc.tuple(refIn, refIn).map(([a, b]) => `=${a}+${b}`),
  refIn.map((a) => `=Data!${a}*2`)
)
const gridArb = fc.array(fc.array(cellArb, { minLength: C, maxLength: C }), { minLength: R, maxLength: R })
const read = (buf, sheet) => readXlsx(buf, { sheet, range: `A1:${colName(C + 4)}${R + 4}` })

test('QS-1 插入再删除同样的行/列是恒等', () => {
  fc.assert(fc.property(gridArb, gridArb, fc.integer({ min: 1, max: R + 1 }), fc.integer({ min: 1, max: 4 }), fc.boolean(), fc.boolean(), (g1, g2, at, n, cols, other) => {
    const { buffer } = createXlsx([{ name: 'Main', rows: g1 }, { name: 'Data', rows: g2.map((r) => r.map((v) => typeof v === 'string' && v.startsWith('=') ? 1 : v)) }])
    const sheet = other ? 'Data' : 'Main'
    const op = cols ? { ins: 'insert_cols', del: 'delete_cols', at: colName(at) } : { ins: 'insert_rows', del: 'delete_rows', at }
    const before = [read(buffer, 'Main'), read(buffer, 'Data')]
    const { buffer: after } = editXlsx(buffer, [{ op: op.ins, sheet, at: op.at, count: n }, { op: op.del, sheet, at: op.at, count: n }])
    assert.deepEqual([read(after, 'Main'), read(after, 'Data')], before)
  }), { numRuns: 300 })
})

test('QS-2 改表名再改回来，公式与结果不变', () => {
  fc.assert(fc.property(gridArb, fc.stringMatching(/^[A-Za-z][A-Za-z ]{0,10}$/), (g1, name) => {
    fc.pre(name.trim() === name && !['main', 'data'].includes(name.toLowerCase()))
    const { buffer } = createXlsx([{ name: 'Main', rows: g1 }, { name: 'Data', rows: [[1, 2, 3, 4, 5]] }])
    const { buffer: after } = editXlsx(buffer, [{ op: 'rename_sheet', sheet: 'Data', name }, { op: 'rename_sheet', sheet: name, name: 'Data' }])
    assert.equal(read(after, 'Main'), read(buffer, 'Main'))
  }), { numRuns: 200 })
})
