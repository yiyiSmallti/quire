// Equivalence check for engine changes that must not change behavior:
//   node --import ./bench/freeze.mjs bench/equivalence.mjs LIB OUT.json
// Generates the e2e fixtures with LIB, then reads, renders, models and edits
// them and every Office file under e2e/report, and writes a digest of each
// result. Run it with the old and the new lib and compare the two files.
import fs from 'node:fs'
import os from 'node:os'
import path from 'node:path'
import crypto from 'node:crypto'
import { execFileSync } from 'node:child_process'
import { fileURLToPath } from 'node:url'

const here = path.dirname(fileURLToPath(import.meta.url))
const root = path.resolve(here, '..')
const lib = path.resolve(process.argv[2])
const out = process.argv[3]
const ws = fs.mkdtempSync(path.join(os.tmpdir(), 'quire-eq-'))
const node = (args) => execFileSync(process.execPath, ['--import', path.join(here, 'freeze.mjs'), ...args], { stdio: ['ignore', 'ignore', 'inherit'] })
const gen = path.join(root, 'e2e/gen')
fs.copyFileSync(path.join(gen, 'photo.jpg'), path.join(ws, 'chart.png'))
for (const n of ['photo.jpg', 'a.png', 'b.png']) fs.copyFileSync(path.join(gen, 'photo.jpg'), path.join(ws, n))
for (const [script, ...args] of [['big.mjs', lib, ws], ['demo.mjs', lib, ws], ['fixture.mjs', lib, ws], ['edge.mjs', lib, path.join(ws, 'edge.docx')],
  ['review.mjs', lib, path.join(ws, 'review.docx')], ['smartart.mjs', lib, path.join(ws, 'smartart.pptx')], ['tender.mjs', lib, path.join(ws, 'tender.docx')],
  ['bid.mjs', lib, 'make', ws, 'bid']]) {
  try { node([path.join(gen, script), ...args]) } catch (e) { console.error(script, 'failed') }
}
const files = []
const walk = (d) => { for (const f of fs.readdirSync(d)) { const p = path.join(d, f); if (fs.statSync(p).isDirectory()) walk(p); else if (/\.(docx|xlsx|pptx)$/.test(f)) files.push(p) } }
walk(ws); walk(path.join(root, 'e2e/report'))
const X = await import(path.join(lib, 'xlsx.js'))
const D = await import(path.join(lib, 'docx.js'))
const P = await import(path.join(lib, 'pptx.js'))
const io = { loadImage: async (p) => fs.readFileSync(path.join(gen, 'photo.jpg')) }
const digest = (v) => {
  const h = crypto.createHash('sha256')
  if (Buffer.isBuffer(v)) h.update(v)
  else h.update(JSON.stringify(v, (k, x) => Buffer.isBuffer(x) ? crypto.createHash('sha256').update(x).digest('hex') : x) ?? 'undefined')
  return h.digest('hex').slice(0, 16)
}
const result = {}
const rec = async (name, fn) => {
  try { result[name] = digest(await fn()) } catch (e) { result[name] = 'error: ' + e.message }
}
const sheetNames = (buf) => { const m = X.readXlsx(buf).split('\n').filter((l) => l.startsWith('- ')).map((l) => l.slice(2).split(':')[0]); return m }
for (const f of files.sort()) {
  const buf = fs.readFileSync(f)
  const k = path.relative(ws, f).startsWith('..') ? path.relative(root, f) : path.basename(f)
  if (f.endsWith('.xlsx')) {
    await rec(k + ' read', () => X.readXlsx(buf))
    for (const s of sheetNames(buf)) {
      await rec(`${k} read ${s}`, () => X.readXlsx(buf, { sheet: s }))
      await rec(`${k} read ${s} from 50`, () => X.readXlsx(buf, { sheet: s, from: 50 }))
      await rec(`${k} read ${s} B2:D30`, () => X.readXlsx(buf, { sheet: s, range: 'B2:D30' }))
      await rec(`${k} set ${s}`, () => X.editXlsx(buf, [{ op: 'set', sheet: s, cell: 'B3', value: 42 }, { op: 'set', sheet: s, cell: 'Z9', formula: '=SUM(B2:B9)*2' }]))
      await rec(`${k} insert rows ${s}`, () => X.editXlsx(buf, [{ op: 'insert_rows', sheet: s, at: 3, count: 2 }]))
      await rec(`${k} delete col ${s}`, () => X.editXlsx(buf, [{ op: 'delete_cols', sheet: s, at: 'B' }]))
      await rec(`${k} style ${s}`, () => X.editXlsx(buf, [{ op: 'style', sheet: s, range: 'A1:C5', bold: true, fill: 'FFEEAA', number_format: '0.00' }]))
      await rec(`${k} rename ${s}`, () => X.editXlsx(buf, [{ op: 'rename_sheet', sheet: s, name: s + '改' }]))
      await rec(`${k} ui input ${s}`, () => X.editXlsxUi(buf, [{ op: 'input', sheet: s, cell: 'C4', text: '=A2&"x"' }, { op: 'inputs', sheet: s, at: 'AA1', rows: [['1', '2'], ['3', '=AA1+AB2']] }]))
      await rec(`${k} ui rows ${s}`, () => X.editXlsxUi(buf, [{ op: 'insert_rows', sheet: s, at: 2, count: 3 }, { op: 'delete_cols', sheet: s, at: 3, count: 1 }]))
      await rec(`${k} ui sort ${s}`, () => X.editXlsxUi(buf, [{ op: 'sort', sheet: s, range: 'A1:F40', col: 2, desc: true, header: true }]))
      await rec(`${k} ui autofill ${s}`, () => X.editXlsxUi(buf, [{ op: 'autofill', sheet: s, from: 'A2:C3', to: 'A2:C12' }]))
      await rec(`${k} ui name ${s}`, () => X.editXlsxUi(buf, [{ op: 'name_set', name: 'qty', ref: `'${s}'!$B$2:$B$9` }]))
      await rec(`${k} ui dedupe ${s}`, () => X.editXlsxUi(buf, [{ op: 'dedupe', sheet: s, range: 'A1:D30', header: true }]))
    }
    await rec(k + ' ui', () => X.xlsxUiModel(buf))
    await rec(k + ' render', () => X.renderXlsx(buf))
  } else if (f.endsWith('.docx')) {
    await rec(k + ' read', () => D.readDocx(buf))
    await rec(k + ' read full', () => D.readDocx(buf, { full: true }))
    await rec(k + ' read from 5', () => D.readDocx(buf, { from: 5 }))
    await rec(k + ' ui', () => D.docxUiModel(buf))
    await rec(k + ' render', () => D.renderDocx(buf))
    await rec(k + ' replace', () => D.editDocx(buf, [{ op: 'replace', find: '的', replace: '之', all: true }], io))
    await rec(k + ' replace 2', () => D.editDocx(buf, [{ op: 'replace', find: '。', replace: '；', all: true }], io))
    await rec(k + ' append', () => D.editDocx(buf, [{ op: 'append', markdown: '## 新增\n\n一段 **粗体** 文字。\n\n- a\n- b' }], io))
  } else {
    await rec(k + ' read', () => P.readPptx(buf))
    await rec(k + ' ui', () => P.pptxUiModel(buf))
    await rec(k + ' render', () => P.renderPptx(buf))
    await rec(k + ' replace', () => P.editPptx(buf, [{ op: 'replace', find: '的', replace: '之', all: true }], io))
    await rec(k + ' replace 2', () => P.editPptx(buf, [{ op: 'replace', find: '年', replace: '载', all: true }], io))
  }
}
fs.writeFileSync(out, JSON.stringify(result, null, 1))
fs.rmSync(ws, { recursive: true, force: true })
console.log(Object.keys(result).length, 'results,', Object.values(result).filter((v) => v.startsWith('error')).length, 'errors')
