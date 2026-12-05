// Property tests for the Word engine fixes (B05, B07–B09 in
// docs/property-tests.md): tracked changes around characters beyond the basic
// plane (4cceffa), deleting a range with bookmarks beside tables, a formatted
// replace across several w:t of one run, and list start overrides that hold
// each time a level starts again (7bc823d).
import { test } from 'node:test'
import assert from 'node:assert/strict'
import fc from 'fast-check'
import { createDocx, editDocxUi, docxUiModel } from '../lib/docx.js'
import { Package } from '../lib/pkg.js'
import { parse, child, children } from '../lib/xml.js'
import { ListNumbers } from '../lib/listnum.js'

const W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main'

// docxWith returns a document the engine made, with its body replaced by
// the given WordprocessingML (the section properties stay).
async function docxWith (bodyXml) {
  const pkg = Package.fromBuffer((await createDocx('x', {})).buffer)
  const main = 'word/document.xml'
  const sect = child(child(pkg.xml(main).root, 'w:body'), 'w:sectPr')
  const d = parse(`<w:document xmlns:w="${W}"><w:body>${bodyXml}</w:body></w:document>`)
  child(d.root, 'w:body').kids.push(sect)
  pkg.setXml(main, d)
  return pkg.toBuffer()
}
const bodyOf = (buf) => child(Package.fromBuffer(buf).xml('word/document.xml').root, 'w:body')
function walk (node, fn, up = []) {
  if (!node?.name) return
  fn(node, up)
  for (const k of node.kids) walk(k, fn, [...up, node])
}
const textIn = (n) => n.kids.map((k) => k.text ?? '').join('')

// ------------------------------------------------------------------ B05
// A tracked edit keeps every character whole: what Word shows after
// accepting is the new text, after rejecting the old text, and no half of a
// surrogate pair becomes U+FFFD.
const chars = fc.constantFrom('a', 'b', '中', '😀', '😁', '😂', '𠀀', '𠀁', '🙂')
const str = fc.array(chars, { maxLength: 8 }).map((a) => a.join(''))
const edit = fc.oneof(
  fc.tuple(str, str),
  // one character swapped for another: old and new share a start and an end
  fc.tuple(fc.array(chars, { minLength: 1, maxLength: 8 }), fc.nat(), chars).map(([a, i, c]) => {
    const b = [...a]
    b[i % b.length] = c
    return [a.join(''), b.join('')]
  })
)

test('B05 a tracked edit never cuts a character beyond the basic plane in half', async () => {
  await fc.assert(fc.asyncProperty(edit, async ([before, after]) => {
    const start = await editDocxUi(await docxWith('<w:p><w:r><w:t>x</w:t></w:r></w:p>'), [{ op: 'para', block: 'p1', runs: [{ t: 'text', text: before }] }], {})
    const out = await editDocxUi(start.buffer, [{ op: 'track', on: true }, { op: 'para', block: 'p1', runs: [{ t: 'text', text: after }], author: 'T' }], {})
    let accepted = ''
    let rejected = ''
    walk(bodyOf(out.buffer), (n, up) => {
      const inDel = up.some((u) => u.name === 'w:del')
      const inIns = up.some((u) => u.name === 'w:ins')
      if (n.name === 'w:t') { if (!inDel) accepted += textIn(n); if (!inIns) rejected += textIn(n) }
      if (n.name === 'w:delText' && !inIns) rejected += textIn(n)
    })
    assert.ok(!accepted.includes('�') && !rejected.includes('�'), JSON.stringify({ accepted, rejected }))
    assert.equal(accepted, after)
    assert.equal(rejected, before)
  }), { numRuns: 150 })
})

// ------------------------------------------------------------------ B07
// Deleting a range of blocks removes exactly the bookmarks with an end in
// it, whether the end sits in a paragraph or beside a table, and leaves
// every remaining start with its end.
const para = (i) => `<w:p><w:r><w:t>para ${i}</w:t></w:r></w:p>`
const table = (i) => `<w:tbl><w:tblPr><w:tblW w:w="0" w:type="auto"/></w:tblPr><w:tblGrid><w:gridCol w:w="4000"/></w:tblGrid><w:tr><w:tc><w:p><w:r><w:t>cell ${i}</w:t></w:r></w:p></w:tc></w:tr></w:tbl>`
const layout = fc.array(fc.constantFrom('p', 't'), { minLength: 2, maxLength: 7 })
const span = (n) => fc.tuple(fc.nat(n - 1), fc.nat(n - 1)).map(([a, b]) => [Math.min(a, b), Math.max(a, b)])
const scenario = layout.chain((kinds) => fc.record({
  kinds: fc.constant(kinds),
  marks: fc.array(span(kinds.length), { maxLength: 5 }),
  cut: span(kinds.length)
}))
function refsOf (kinds) {
  const seen = { p: 0, t: 0 }
  return kinds.map((k) => k + ++seen[k])
}

test('B07 delete from/to drops exactly the bookmarks with an end in the range and keeps the rest paired', async () => {
  await fc.assert(fc.asyncProperty(scenario, async ({ kinds, marks, cut }) => {
    const refs = refsOf(kinds)
    const buf = await docxWith(kinds.map((k, i) => (k === 'p' ? para(i) : table(i))).join(''))
    const named = await editDocxUi(buf, marks.map(([a, b], k) => ({ op: 'bookmark', name: 'bm' + k, from: refs[a], to: refs[b] })), {})
    const out = await editDocxUi(named.buffer, [{ op: 'delete', from: refs[cut[0]], to: refs[cut[1]] }], {})
    const inCut = (i) => i >= cut[0] && i <= cut[1]
    const want = marks.map(([a, b], k) => (!inCut(a) && !inCut(b) ? 'bm' + k : null)).filter(Boolean).sort()
    const starts = []
    const ends = []
    walk(bodyOf(out.buffer), (n) => {
      if (n.name === 'w:bookmarkStart') starts.push(n.attrs)
      if (n.name === 'w:bookmarkEnd') ends.push(n.attrs['w:id'])
    })
    assert.deepEqual(starts.map((s) => s['w:id']).sort(), [...ends].sort(), 'every bookmark start has its end')
    assert.equal(new Set(ends).size, ends.length, 'one end per bookmark')
    assert.deepEqual(starts.map((s) => s['w:name']).sort(), want)
    assert.deepEqual(docxUiModel(out.buffer, { full: true }).bookmarks.map((b) => b.name).sort(), want)
  }), { numRuns: 150 })
})

// ------------------------------------------------------------------ B08
// A formatted replace inside one run: the paragraph reads as before with the
// match replaced, only the new text carries the new format, everything else
// keeps its underline, and no empty w:t is left.
const runShape = fc.record({
  u: fc.boolean(),
  items: fc.array(fc.oneof(fc.constant('tab'), fc.integer({ min: 1, max: 3 })), { minLength: 1, maxLength: 5 })
})
const paraShape = fc.array(runShape, { minLength: 1, maxLength: 3 }).filter((rs) => rs.some((r) => r.items.some((x) => x !== 'tab')))
// Every generated letter is distinct, so a match is found only where it was
// taken. A paragraph uses at most 3 runs × 5 texts × 3 letters = 45 of them.
const LETTERS = 'abcdefghijklmnopqrstuvwxyz0123456789αβγδεζηθικλμνξοπρστυφχψω'
function build (runs) {
  let next = 0
  const tokens = [] // { ch, u, run }
  const xml = runs.map((r, ri) => {
    const kids = r.items.map((x) => {
      if (x === 'tab') { tokens.push({ ch: '\t', u: r.u, run: ri }); return '<w:tab/>' }
      const s = LETTERS.slice(next, next + x)
      next += x
      for (const ch of s) tokens.push({ ch, u: r.u, run: ri })
      return `<w:t>${s}</w:t>`
    }).join('')
    return `<w:r>${r.u ? '<w:rPr><w:u w:val="single"/></w:rPr>' : ''}${kids}</w:r>`
  }).join('')
  return { xml: `<w:p>${xml}</w:p>`, tokens }
}
const replaceCase = paraShape.chain((runs) => {
  const { xml, tokens } = build(runs)
  // A match within one run's letters, possibly across several w:t of it.
  const spans = []
  for (let i = 0; i < tokens.length; i++) {
    for (let j = i; j < tokens.length && tokens[j].run === tokens[i].run && tokens[j].ch !== '\t'; j++) spans.push([i, j])
  }
  return fc.record({ xml: fc.constant(xml), tokens: fc.constant(tokens), span: fc.constantFrom(...spans), repl: fc.constantFrom('X', 'XY', 'XYZ') })
})
function tokensOf (p) {
  const out = []
  for (const r of children(p, 'w:r')) {
    const pr = child(r, 'w:rPr')
    const u = !!child(pr, 'w:u')
    const hi = !!child(pr, 'w:highlight')
    for (const k of r.kids) {
      if (k.name === 'w:tab') out.push({ ch: '\t', u, hi })
      if (k.name === 'w:t') {
        assert.ok(textIn(k).length > 0, 'an empty w:t is left in the paragraph')
        for (const ch of textIn(k)) out.push({ ch, u, hi })
      }
    }
  }
  return out
}

test('B08 a formatted replace across w:t elements of one run formats only the new text', async () => {
  await fc.assert(fc.asyncProperty(replaceCase, async ({ xml, tokens, span: [i, j], repl }) => {
    const find = tokens.slice(i, j + 1).map((t) => t.ch).join('')
    const out = await editDocxUi(await docxWith(xml), [{ op: 'replace', within: 'p1', find, replace: repl, format: { highlight: 'yellow' } }], {})
    const got = tokensOf(children(bodyOf(out.buffer), 'w:p')[0])
    const want = [...tokens.slice(0, i).map((t) => ({ ch: t.ch, u: t.u, hi: false })), ...[...repl].map((ch) => ({ ch, hi: true })), ...tokens.slice(j + 1).map((t) => ({ ch: t.ch, u: t.u, hi: false }))]
    assert.equal(got.map((t) => t.ch).join(''), want.map((t) => t.ch).join(''), 'paragraph text')
    assert.deepEqual(got.map((t) => t.hi), want.map((t) => t.hi), 'highlight only on the new text')
    // The text around the match keeps its underline.
    const keep = (t) => !t.hi
    assert.deepEqual(got.filter(keep).map((t) => t.u), want.filter(keep).map((t) => t.u), 'underline around the match')
  }), { numRuns: 200 })
})

// ------------------------------------------------------------------ B09
// A level's startOverride applies each time that level starts again, not
// only the first time: an independent model of Word's counting for one list.
const numbering = (starts, over) => parse(`<w:numbering xmlns:w="${W}">` +
  '<w:abstractNum w:abstractNumId="1">' +
  starts.map((s, i) => `<w:lvl w:ilvl="${i}"><w:start w:val="${s}"/><w:numFmt w:val="decimal"/><w:lvlText w:val="${Array.from({ length: i + 1 }, (_, k) => '%' + (k + 1)).join('.')}"/></w:lvl>`).join('') +
  '</w:abstractNum>' +
  '<w:num w:numId="1"><w:abstractNumId w:val="1"/>' +
  over.map((o, i) => (o === null ? '' : `<w:lvlOverride w:ilvl="${i}"><w:startOverride w:val="${o}"/></w:lvlOverride>`)).join('') +
  '</w:num>' +
  '<w:num w:numId="2"><w:abstractNumId w:val="1"/><w:lvlOverride w:ilvl="0"><w:startOverride w:val="7"/></w:lvlOverride></w:num>' +
  '</w:numbering>').root
const item = (numId, lvl) => parse(`<w:p xmlns:w="${W}"><w:pPr><w:numPr><w:ilvl w:val="${lvl}"/><w:numId w:val="${numId}"/></w:numPr></w:pPr></w:p>`).root
const levels = fc.array(fc.integer({ min: 0, max: 2 }), { minLength: 1, maxLength: 16 })
const starts = fc.array(fc.integer({ min: 1, max: 3 }), { minLength: 3, maxLength: 3 })
const overrides = fc.array(fc.option(fc.integer({ min: 1, max: 9 }), { nil: null }), { minLength: 3, maxLength: 3 })

test('B09 a start override holds each time its level starts again', () => {
  fc.assert(fc.property(starts, overrides, levels, (st, ov, seq) => {
    const ln = new ListNumbers(numbering(st, ov), () => undefined, undefined)
    const c = [undefined, undefined, undefined]
    for (const L of seq) {
      c[L] = c[L] === undefined ? (ov[L] ?? st[L]) : c[L] + 1
      for (let k = L + 1; k < 3; k++) c[k] = undefined
      const want = Array.from({ length: L + 1 }, (_, k) => c[k] ?? Math.max(0, st[k] - 1)).join('.')
      assert.equal(ln.next(item(1, L)).label, want, `levels ${seq.join(' ')}`)
    }
  }), { numRuns: 300 })
})

test('B09 a second list of the same definition with a start override restarts there', () => {
  fc.assert(fc.property(starts, overrides, levels, (st, ov, seq) => {
    const ln = new ListNumbers(numbering(st, ov), () => undefined, undefined)
    for (const L of seq) ln.next(item(1, L))
    assert.equal(ln.next(item(2, 0)).label, '7')
    assert.equal(ln.next(item(2, 0)).label, '8')
  }), { numRuns: 100 })
})
