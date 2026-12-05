// Engine benchmark: node bench/engine.mjs [lib] [runs]
// Builds the large fixtures from e2e/gen/big.mjs once (into a temp dir) and
// times the operations an agent or the preview hits on them. Prints a
// table of median milliseconds per operation.
import fs from 'node:fs'
import os from 'node:os'
import path from 'node:path'
import { execFileSync } from 'node:child_process'
import { fileURLToPath } from 'node:url'

const here = path.dirname(fileURLToPath(import.meta.url))
const lib = path.resolve(process.argv[2] ?? path.join(here, '../plugin/lib'))
const runs = +(process.argv[3] ?? 3)
const ws = process.env.QUIRE_BENCH_WS ?? fs.mkdtempSync(path.join(os.tmpdir(), 'quire-bench-'))
const t0 = performance.now()
if (!fs.existsSync(path.join(ws, '大表格.xlsx'))) execFileSync(process.execPath, [path.join(here, '../e2e/gen/big.mjs'), lib, ws], { stdio: 'inherit' })
const gen = performance.now() - t0
const X = await import(path.join(lib, 'xlsx.js'))
const D = await import(path.join(lib, 'docx.js'))
const P = await import(path.join(lib, 'pptx.js'))
const xl = fs.readFileSync(path.join(ws, '大表格.xlsx'))
const doc = fs.readFileSync(path.join(ws, '长文档.docx'))
const deck = fs.readFileSync(path.join(ws, '大演示.pptx'))
const io = {}
// The generated workbook has no cached results; one recalculated copy
// stands for a file Excel saved.
const calced = X.editXlsx(xl, [{ op: 'set', sheet: '产品', cell: 'E1', value: 'x' }]).buffer

const ops = {
  'xlsx read (no cached results)': () => X.readXlsx(xl),
  'xlsx read (cached)': () => X.readXlsx(calced),
  'xlsx read sheet 汇总': () => X.readXlsx(calced, { sheet: '汇总' }),
  'xlsx edit one cell (full recalc)': () => X.editXlsx(calced, [{ op: 'set', sheet: '明细', cell: 'F2', value: 7 }]),
  'xlsx ui model': () => X.xlsxUiModel(calced),
  'xlsx render': () => X.renderXlsx(calced),
  'xlsx insert row': () => X.editXlsx(calced, [{ op: 'insert_rows', sheet: '明细', at: 5 }]),
  'docx read': () => D.readDocx(doc),
  'docx read full': () => D.readDocx(doc, { full: true }),
  'docx ui model': () => D.docxUiModel(doc),
  'docx render': () => D.renderDocx(doc),
  'docx replace text': () => D.editDocx(doc, [{ op: 'replace', find: '渠道结构', replace: '渠道布局', all: true }], io),
  'pptx read': () => P.readPptx(deck),
  'pptx ui model': () => P.pptxUiModel(deck),
  'pptx render': () => P.renderPptx(deck),
  'pptx replace text': () => P.editPptx(deck, [{ op: 'replace', find: '渠道结构', replace: '渠道布局', all: true }], io)
}
const only = process.env.QUIRE_BENCH_ONLY
const rows = [['generate fixtures (createXlsx etc.)', gen]]
for (const [name, fn] of Object.entries(ops)) {
  if (only && !name.includes(only)) continue
  const t = []
  for (let i = 0; i < runs; i++) {
    const s = performance.now()
    try { await fn() } catch (e) { console.error(name, e.message); break }
    t.push(performance.now() - s)
  }
  t.sort((a, b) => a - b)
  rows.push([name, t[Math.floor(t.length / 2)]])
}
for (const [n, ms] of rows) console.log(`${n.padEnd(36)} ${ms?.toFixed(1).padStart(10)} ms`)
if (!process.env.QUIRE_BENCH_WS) fs.rmSync(ws, { recursive: true, force: true })
