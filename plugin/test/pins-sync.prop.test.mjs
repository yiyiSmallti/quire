// Property tests for the annotation (pin) hand-over to Alcove (B10–B13 in
// docs/property-tests.md; 8866e70, f89cb89, e88bdd6, squashed into 3d27677
// and carried into lib/preview-host.js by d185544). Random sequences of
// editor operations, host failures and refusals, polls and acknowledgements,
// some of them sent at the same time, run against the real preview server
// with a stand-in for Alcove. Invariants:
//   - the store holds what a plain model of add/edit/remove/clear/ack holds;
//     an acknowledgement drops only the pins it names with the text it saw;
//   - whenever Alcove is reachable again and anything triggers a sync,
//     Alcove ends up holding exactly the store's pins and revision,
//     including an empty set after a clear.
import { test } from 'node:test'
import assert from 'node:assert/strict'
import fs from 'node:fs'
import os from 'node:os'
import path from 'node:path'
import http from 'node:http'
import fc from 'fast-check'
import { createDocx } from '../lib/docx.js'
import { startPreview } from '../lib/preview-host.js'

const WS = 'ws1'

async function setup () {
  const dir = fs.mkdtempSync(path.join(os.tmpdir(), 'quire-pins-'))
  fs.writeFileSync(path.join(dir, 'a.docx'), (await createDocx('x', {})).buffer)
  const alcove = { mode: 'ok', last: undefined, calls: 0 }
  const host = {
    async call (method, params) {
      if (method === 'workspace.get') return { id: params.id, dir, owner: 'personal' }
      if (method === 'pins.sync') {
        alcove.calls++
        await new Promise((resolve) => setImmediate(resolve))
        if (alcove.mode === 'throw') throw new Error('bridge gone')
        if (alcove.mode === 'refuse') return { ok: false, reason: 'busy' }
        alcove.last = structuredClone(params)
        return { ok: true }
      }
      throw new Error('unexpected host call ' + method)
    }
  }
  const preview = await startPreview({ host, logger: { warn () {} } })
  const u = new URL(preview.template.replace('{path}', 'a.docx').replace('{workspace}', WS))
  const base = u.origin + u.pathname
  function post (name, body) {
    return new Promise((resolve, reject) => {
      const data = Buffer.from(JSON.stringify(body))
      const req = http.request(base + name, { method: 'POST', headers: { origin: u.origin, 'content-type': 'application/json', 'content-length': data.length } }, (res) => {
        const chunks = []
        res.on('data', (c) => chunks.push(c))
        res.on('end', () => resolve({ status: res.statusCode, body: JSON.parse(Buffer.concat(chunks).toString() || 'null') }))
      })
      req.on('error', reject)
      req.end(data)
    })
  }
  const done = () => { preview.close(); fs.rmSync(dir, { recursive: true, force: true }) }
  return { alcove, preview, post, done }
}

const note = fc.constantFrom('', 'a', 'b', '改一下', 'long note '.repeat(3))
const pick = fc.nat(30)
const single = fc.oneof(
  { weight: 4, arbitrary: note.map((n) => ({ op: 'add', note: n })) },
  { weight: 2, arbitrary: fc.tuple(pick, note).map(([i, n]) => ({ op: 'edit', i, note: n })) },
  { weight: 1, arbitrary: pick.map((i) => ({ op: 'remove', i })) },
  { weight: 1, arbitrary: fc.constant({ op: 'clear' }) },
  { weight: 2, arbitrary: fc.constant({ op: 'stat' }) },
  { weight: 3, arbitrary: fc.constantFrom('ok', 'ok', 'throw', 'refuse').map((mode) => ({ op: 'host', mode })) },
  // ack: which of the pins Alcove saw it acknowledges, and whether the text
  // it acknowledges is stale (the pin was edited in between).
  { weight: 3, arbitrary: fc.record({ op: fc.constant('ack'), take: fc.array(fc.boolean(), { maxLength: 30 }), stale: fc.array(fc.boolean(), { maxLength: 30 }), bogus: fc.boolean() }) },
  { weight: 1, arbitrary: fc.constant({ op: 'ackAll' }) }
)
// Several editor operations sent at the same time.
const burst = fc.array(fc.oneof(note.map((n) => ({ op: 'add', note: n })), fc.tuple(pick, note).map(([i, n]) => ({ op: 'edit', i, note: n })), fc.constant({ op: 'stat' })), { minLength: 2, maxLength: 4 }).map((ops) => ({ op: 'burst', ops }))
const program = fc.array(fc.oneof({ weight: 6, arbitrary: single }, { weight: 1, arbitrary: burst }), { minLength: 1, maxLength: 25 })

const view = (items) => items.map((p) => `${p.where}=${p.note}`).sort()

test('B10–B13 Alcove converges on the store after failures, refusals, clears and partial acknowledgements', async () => {
  await fc.assert(fc.asyncProperty(program, async (steps) => {
    const { alcove, preview, post, done } = await setup()
    try {
      const model = new Map() // where -> note
      let made = 0
      const list = async () => (await post('api/quire/pins', { workspaceId: WS, op: 'list' })).body
      const byIndex = async (i) => { const items = (await list()).items; return items.length ? items[i % items.length] : undefined }
      async function run (s) {
        if (s.op === 'add') {
          const where = 'w' + ++made
          model.set(where, s.note)
          await post('api/quire/pins', { workspaceId: WS, op: 'add', pin: { path: 'a.docx', where, note: s.note } })
        } else if (s.op === 'edit') {
          const p = await byIndex(s.i)
          if (!p) return false
          model.set(p.where, s.note)
          await post('api/quire/pins', { workspaceId: WS, op: 'edit', id: p.id, note: s.note })
        } else if (s.op === 'remove') {
          const p = await byIndex(s.i)
          if (!p) return false
          model.delete(p.where)
          await post('api/quire/pins', { workspaceId: WS, op: 'remove', id: p.id })
        } else if (s.op === 'clear') {
          model.clear()
          await post('api/quire/pins', { workspaceId: WS, op: 'clear' })
        } else if (s.op === 'stat') {
          const r = await post('api/quire/stat', { workspaceId: WS, path: 'a.docx' })
          assert.equal(r.status, 200)
        } else if (s.op === 'host') {
          alcove.mode = s.mode
          return false
        } else if (s.op === 'ack') {
          // Alcove acknowledges pins it holds; a stale copy has other text.
          const items = (await list()).items
          const ack = []
          items.forEach((p, k) => {
            if (!s.take[k]) return
            const stale = s.stale[k]
            ack.push({ id: p.id, path: p.path, where: p.where, quote: p.quote, extra: p.extra, note: stale ? p.note + '(old)' : p.note })
            if (!stale) model.delete(p.where)
          })
          if (s.bogus) ack.push({ id: 'no-such-pin', where: 'x', note: '' })
          await preview.clearPins({ workspaceId: WS, items: ack }).catch(() => {})
        } else if (s.op === 'ackAll') {
          model.clear()
          await preview.clearPins({ workspaceId: WS }).catch(() => {})
        } else if (s.op === 'burst') {
          // Edits in a burst pick their pin before any request goes, at most
          // one edit per pin, so that the model does not depend on the order
          // the requests arrive in.
          const items = (await list()).items
          const edited = new Set()
          const reqs = []
          for (const o of s.ops) {
            if (o.op !== 'edit') { reqs.push(() => run(o)); continue }
            const p = items.length ? items[o.i % items.length] : undefined
            if (!p || edited.has(p.id)) continue
            edited.add(p.id)
            model.set(p.where, o.note)
            reqs.push(() => post('api/quire/pins', { workspaceId: WS, op: 'edit', id: p.id, note: o.note }))
          }
          if (!reqs.length) return false
          await Promise.all(reqs.map((f) => f()))
        }
        return true
      }
      async function converged (why) {
        const store = await list()
        if (store.rev === 0) return
        assert.ok(alcove.last, 'Alcove was never told')
        assert.equal(alcove.last.rev, store.rev, `Alcove holds an old revision (${why})`)
        assert.deepEqual(alcove.last.items.map((p) => p.id + ':' + p.note).sort(), store.items.map((p) => p.id + ':' + p.note).sort(), `Alcove holds other pins than the store (${why})`)
      }
      for (const s of steps) {
        const touched = await run(s)
        const store = await list()
        assert.deepEqual(view(store.items), [...model].map(([w, n]) => `${w}=${n}`).sort(), 'store against the model')
        if (alcove.mode !== 'ok') continue
        // What the step sent reached Alcove at once ...
        if (touched) await converged('right after ' + s.op)
        // ... and the page's next poll of the file brings Alcove up to date
        // after earlier failures or refusals.
        assert.equal((await post('api/quire/stat', { workspaceId: WS, path: 'a.docx' })).status, 200)
        await converged('after the next poll')
      }
    } finally { done() }
  }), { numRuns: 60 })
})
