// 工作区路径约束（plugin/lib/files.js）。
// QP-1 confined(root, p) 返回 abs 时，abs 最长的已存在前缀的真实路径在 real(root) 之内（含经符号链接、悬空链接、..）。
// （拒绝时可能是"outside the workspace"，也可能是 realpath 的 ENOTDIR 等原始错误；都算拒绝，见清单 QP-2。）
// QP-3 makeIO.write 不在 root 之外创建或修改任何文件（悬空的文件/目录链接、指向外部的链接）。
// QP-4 只读模式下 write 一律拒绝，且不留下临时文件。
import { test } from 'node:test'
import assert from 'node:assert/strict'
import fs from 'node:fs'
import os from 'node:os'
import path from 'node:path'
import fc from 'fast-check'
import { confined, makeIO, real } from '../../plugin/lib/files.js'

function sandbox () {
  const base = fs.realpathSync(fs.mkdtempSync(path.join(os.tmpdir(), 'qp-')))
  const root = path.join(base, 'ws')
  const out = path.join(base, 'outside')
  fs.mkdirSync(path.join(root, 'sub', 'deep'), { recursive: true })
  fs.mkdirSync(out)
  fs.writeFileSync(path.join(out, 'secret.docx'), 'x')
  fs.writeFileSync(path.join(root, 'sub', 'a.docx'), 'a')
  fs.symlinkSync(out, path.join(root, 'out-dir'))
  fs.symlinkSync(path.join(out, 'secret.docx'), path.join(root, 'out-file.docx'))
  fs.symlinkSync(path.join(out, 'missing-dir'), path.join(root, 'dangling-dir'))
  fs.symlinkSync(path.join(out, 'missing.docx'), path.join(root, 'dangling.docx'))
  fs.symlinkSync(path.join(root, 'sub'), path.join(root, 'in-dir'))
  fs.symlinkSync('..', path.join(root, 'sub', 'up'))
  return { base, root, out }
}
const segArb = fc.constantFrom('..', '.', 'sub', 'deep', 'in-dir', 'out-dir', 'dangling-dir', 'up', 'new', 'ws', 'outside', 'a.docx', 'secret.docx', 'dangling.docx', 'out-file.docx')
const relArb = fc.array(segArb, { minLength: 1, maxLength: 6 }).map((s) => s.join('/'))

function existingReal (p) {
  for (let head = p; ; head = path.dirname(head)) {
    try { return fs.realpathSync(head) } catch {}
    if (path.dirname(head) === head) return head
  }
}
const inside = (root, p) => { const rel = path.relative(root, p); return rel === '' || (!rel.startsWith('..') && !path.isAbsolute(rel)) }

test('QP-1 confined 的结果不逃出工作区', () => {
  const { root } = sandbox()
  fc.assert(fc.property(relArb, fc.boolean(), (rel, abs) => {
    const p = abs ? path.join(root, rel) : rel
    let got
    try { got = confined(root, p) } catch { return }
    assert.ok(inside(real(root), existingReal(got)), `${p} → ${got}`)
  }), { numRuns: 4000 })
})

test('QP-3 write 不在工作区外创建或改动文件', async () => {
  const { root, out } = sandbox()
  const snapshot = () => fs.readdirSync(out, { recursive: true }).sort().join('\n') + fs.readFileSync(path.join(out, 'secret.docx'), 'utf8')
  const before = snapshot()
  const io = makeIO({ root, readOnly: false })
  await fc.assert(fc.asyncProperty(relArb, async (rel) => {
    let r
    try { r = await io.resolve(rel + '/x.docx') } catch { return }
    try { await io.write(r, Buffer.from('new')) } catch {}
    assert.equal(snapshot(), before, `写 ${rel}/x.docx 改动了工作区外`)
  }), { numRuns: 1500 })
  for (const rel of ['dangling.docx', 'dangling-dir/x.docx', 'out-file.docx', 'in-dir/up/out-dir/y.docx']) {
    try { await io.write(await io.resolve(rel), Buffer.from('new')) } catch {}
    assert.equal(snapshot(), before, rel)
  }
})

test('QP-4 只读模式拒绝写入且不留临时文件', async () => {
  const { root } = sandbox()
  const io = makeIO({ root, readOnly: true })
  const r = await io.resolve('sub/new.docx')
  await assert.rejects(io.write(r, Buffer.from('x')), /read-only/)
  assert.deepEqual(fs.readdirSync(path.join(root, 'sub')).filter((n) => n.startsWith('.~quire')), [])
  assert.equal(fs.existsSync(path.join(root, 'sub', 'new.docx')), false)
})
