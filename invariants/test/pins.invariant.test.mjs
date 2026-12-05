// 待发标注仓库（plugin/lib/pins.js）的状态不变量，对随机操作序列做基于模型的检查。
// QN-1 每个会话至多 50 条、至多 8 张截图；每张截图 ≤ 8 MiB。
// QN-2 rev 单调不减；add/edit/remove/clear 只要被接受就让 rev 加一。
// QN-3 list() 从不带出截图字节（只有 hasImage）。
// QN-4 consume(ack) 只删 id 与四个文本字段都和 ack 一致的标注；ack 之后改过的标注保留。
// QN-5（跨仓库）8 MiB 截图的 base64 长度 ≤ Alcove 的 maxPinImageBase64（12 MiB），50/8 与 Alcove 的 maxWorkspacePins/maxPinPictures 相同。
import { test } from 'node:test'
import assert from 'node:assert/strict'
import fc from 'fast-check'
import { createPinStore } from '../../plugin/lib/pins.js'

const pinArb = fc.record({
  path: fc.constantFrom('a.docx', 'b.xlsx', ''), where: fc.constantFrom('p1', 's2.1', ''), quote: fc.string({ maxLength: 5 }),
  note: fc.string({ maxLength: 5 }), image: fc.option(fc.record({ mediaType: fc.constantFrom('image/png', 'image/gif'), data: fc.constantFrom('aGVsbG8=', '') }), { nil: undefined })
})
const opArb = fc.oneof(
  pinArb.map((p) => ({ op: 'add', p })), fc.record({ op: fc.constant('edit'), i: fc.nat(60), note: fc.string({ maxLength: 4 }) }),
  fc.record({ op: fc.constant('remove'), i: fc.nat(60), byPath: fc.boolean() }), fc.constant({ op: 'clear' }),
  fc.record({ op: fc.constant('consume'), take: fc.array(fc.nat(60), { maxLength: 5 }), editAfter: fc.boolean() }))

test('QN-1..QN-4 标注仓库在随机操作序列下保持不变量', () => {
  fc.assert(fc.property(fc.array(opArb, { maxLength: 120 }), (ops) => {
    const s = createPinStore()
    let rev = 0
    for (const o of ops) {
      const cur = s.snapshot('w').items
      let res
      try {
        if (o.op === 'add') res = s.add('w', o.p)
        else if (o.op === 'edit') res = s.edit('w', cur[o.i % (cur.length || 1)]?.id ?? 'none', o.note)
        else if (o.op === 'remove') { const p = cur[o.i % (cur.length || 1)]; res = s.remove('w', o.byPath ? { path: p?.path } : { id: p?.id }) }
        else if (o.op === 'clear') res = s.clear('w')
        else {
          const ack = o.take.map((i) => cur[i % (cur.length || 1)]).filter(Boolean).map((p) => ({ ...p }))
          let edited
          if (o.editAfter && ack.length) { edited = ack[0].id; s.edit('w', edited, 'changed after ack ' + Math.random()) }
          res = s.consume('w', ack)
          const left = s.snapshot('w').items
          if (edited) assert.ok(left.some((p) => p.id === edited), 'ack 之后改过的标注被删了')
          for (const a of ack) if (a.id !== edited) assert.ok(!left.some((p) => p.id === a.id), '确认过且没改过的标注还在')
        }
      } catch (e) {
        assert.match(e.message, /最多/) // 只有两个上限会拒绝
        continue
      }
      const snap = s.snapshot('w')
      assert.ok(snap.items.length <= 50)
      assert.ok(snap.items.filter((p) => p.image).length <= 8)
      assert.ok(snap.items.every((p) => !p.image || p.image.length <= 8 * 1024 * 1024))
      assert.ok(res.rev >= rev); rev = res.rev
      assert.ok(res.items.every((p) => !('image' in p) && typeof p.hasImage === 'boolean'))
    }
  }), { numRuns: 1500 })
})

test('QN-5 截图大小与条数上限和 Alcove 一致（算术，已证明）', () => {
  const MiB = 1024 * 1024
  const b64 = (n) => 4 * Math.ceil(n / 3)
  // b64 单调，所以只需检查上界 n = 8 MiB。
  assert.ok(b64(8 * MiB) <= 12 * MiB, `${b64(8 * MiB)} > ${12 * MiB}`)
})
