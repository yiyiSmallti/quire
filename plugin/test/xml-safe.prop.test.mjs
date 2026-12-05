// Property tests for the "characters a file cannot hold" fixes of 4cceffa
// (B01–B04, B06 in docs/property-tests.md): whatever text a model or a paste
// hands the engine, every XML part written holds only what XML 1.0 allows,
// the text read back is xmlSafe(text), workbooks take names and cell text in
// the way the file holds them, and slides split text on every kind of line end.
import { test } from 'node:test'
import assert from 'node:assert/strict'
import fc from 'fast-check'
import { el, text, serializeNode, parse, xmlSafe } from '../lib/xml.js'
import { readZip } from '../lib/zip.js'
import { createDocx, editDocxUi } from '../lib/docx.js'
import { createXlsx, editXlsx, xlsxUiModel } from '../lib/xlsx.js'
import { createPptx, editPptx, readPptx } from '../lib/pptx.js'

// Characters XML 1.0 forbids, the three controls it allows, the markup
// characters, U+FFFD itself, a character beyond the basic plane, and halves
// of a surrogate pair; mixed with ordinary characters and any UTF-16 unit.
const nasty = fc.constantFrom('\x00', '\x01', '\x08', '\x0B', '\x0C', '\x0E', '\x1F', '\x7F', '\t', '\n', '\r', '\uFFFE', '\uFFFF', '\uD800', '\uDBFF', '\uDC00', '\uDFFF', '\uFFFD', '&', '<', '>', '"', "'", '\u2028')
const plain = fc.constantFrom('a', 'Z', '0', ' ', '中', '文', '😀', '𠀀')
const unit = fc.integer({ min: 0, max: 0xFFFF }).map((c) => String.fromCharCode(c))
const anyText = fc.string({ unit: fc.oneof(nasty, plain, unit), maxLength: 40 })

// legal reports whether every character of s may appear in an XML 1.0 part.
function legal (s) {
  for (let i = 0; i < s.length; i++) {
    const c = s.charCodeAt(i)
    if (c >= 0xD800 && c <= 0xDBFF) {
      const d = s.charCodeAt(i + 1)
      if (!(d >= 0xDC00 && d <= 0xDFFF)) return false
      i++
      continue
    }
    if (c === 0x9 || c === 0xA || c === 0xD) continue
    if (c < 0x20 || (c >= 0xDC00 && c <= 0xDFFF) || c === 0xFFFE || c === 0xFFFF) return false
  }
  return true
}
// A numeric reference to a forbidden character is as bad as the character.
const refs = (s) => [...s.matchAll(/&#(x[0-9a-fA-F]+|[0-9]+);/g)].map((m) => m[1][0] === 'x' ? parseInt(m[1].slice(1), 16) : parseInt(m[1], 10))
const refsLegal = (s) => refs(s).every((n) => n <= 0x10FFFF && legal(String.fromCodePoint(n)))

function assertPartsLegal (buf) {
  for (const { name, data } of readZip(buf)) {
    if (!/\.(xml|rels)$/.test(name)) continue
    const s = data.toString('utf8')
    assert.ok(legal(s), `${name} holds a character XML 1.0 forbids`)
    assert.ok(refsLegal(s), `${name} holds a reference to a forbidden character`)
  }
}

// B01: text and attribute values leave the serializer legal, and parse back
// as xmlSafe of what was given.
test('B01 serializeNode writes only XML 1.0 characters, and reads back as xmlSafe(text)', () => {
  fc.assert(fc.property(anyText, anyText, (t, a) => {
    const out = serializeNode(el('w:t', { 'w:val': a }, [text(t)])).join('')
    assert.ok(legal(out), JSON.stringify(out))
    assert.ok(refsLegal(out), out)
    const back = parse(out).root
    assert.equal(back.kids.map((k) => k.text ?? '').join(''), xmlSafe(t))
    assert.equal(back.attrs['w:val'], xmlSafe(a))
  }))
})

test('B01 xmlSafe is idempotent and legal, and drops nothing but the forbidden characters', () => {
  fc.assert(fc.property(anyText, (s) => {
    const once = xmlSafe(s)
    assert.equal(xmlSafe(once), once)
    assert.ok(legal(once))
    if (legal(s) && !/[\x0B\x0C]/.test(s)) assert.equal(once, s)
    // Only the forbidden controls and U+FFFE/U+FFFF go; VT and FF become a
    // space and a lone half of a surrogate pair becomes U+FFFD, so no other
    // character (private use, beyond the basic plane, U+FFFD) is lost.
    const kept = [...s].filter((c) => !/^[\x00-\x08\x0E-\x1F\uFFFE\uFFFF]$/.test(c))
    assert.equal([...once].length, kept.length)
    assert.ok(!/[\x0B\x0C]/.test(once))
  }))
})

// B02: the three formats, through the public create/edit functions.
test('B02 Word, Excel and PowerPoint files written from any text hold only legal characters', async () => {
  await fc.assert(fc.asyncProperty(anyText, anyText, async (s, t) => {
    const d = await createDocx('x', {})
    const docx = await editDocxUi(d.buffer, [{ op: 'para', block: 'p1', runs: [{ t: 'text', text: s }] }, { op: 'insert', after: 'p1', runs: [{ t: 'text', text: t, link: 'https://example.com/' + t }] }], {})
    assertPartsLegal(docx.buffer)
    const xlsx = createXlsx([{ name: 'S', rows: [['x' + s, 'y' + t]] }])
    assertPartsLegal(xlsx.buffer)
    assertPartsLegal(editXlsx(xlsx.buffer, [{ op: 'set', sheet: 'S', cell: 'B2', value: 'z' + s }]).buffer)
    const pptx = await createPptx([{ layout: 'title', title: s, subtitle: t, notes: s + t }], {}, {})
    assertPartsLegal(pptx.buffer)
  }), { numRuns: 60 })
})

// B03: a sheet's name is taken in as the file will hold it.
const forbidden = fc.constantFrom('\x00', '\x01', '\x02', '\x08', '\x0E', '\x1F', '\uFFFE', '\uFFFF')
const sheetBase = fc.string({ unit: fc.constantFrom('a', 'b', 'Q', '7', ' ', '表'), minLength: 1, maxLength: 12 })
// sprinkle inserts forbidden characters at the given positions of base.
const sprinkled = sheetBase.chain((base) => fc.array(fc.tuple(fc.nat(base.length), forbidden), { maxLength: 4 }).map((ins) => {
  const a = [...base]
  for (const [at, c] of ins.sort((x, y) => y[0] - x[0])) a.splice(at, 0, c)
  return { base, name: a.join('') }
}))

test('B03 add_sheet, set and rename_sheet see and report the name the workbook holds', () => {
  fc.assert(fc.property(sprinkled, sprinkled, fc.array(forbidden, { minLength: 1, maxLength: 3 }), ({ base, name }, other, junk) => {
    fc.pre(base.trim() && other.base.trim() && base.toLowerCase() !== 'base' && other.base.toLowerCase() !== 'base' && other.base.toLowerCase() !== base.toLowerCase())
    const wb = createXlsx([{ name: 'Base', rows: [] }]).buffer
    const r = editXlsx(wb, [{ op: 'add_sheet', name }, { op: 'set', sheet: name, cell: 'A1', value: 'v' }])
    assert.equal(r.summary.split('; ')[0], `added sheet ${base}`)
    const m = xlsxUiModel(r.buffer)
    assert.deepEqual(m.sheets.map((s) => s.name), ['Base', base])
    assert.equal(m.sheets[1].cells['1,1'][0], 'v')
    // A name that differs only by forbidden characters is the same name.
    const twin = junk.join('') + base
    assert.throws(() => editXlsx(r.buffer, [{ op: 'add_sheet', name: twin }]), /already exists/)
    // A name of forbidden characters only is empty.
    assert.throws(() => editXlsx(wb, [{ op: 'add_sheet', name: junk.join('') }]), /not a valid sheet name/)
    // Renaming reports the names the next call has to use.
    const rn = editXlsx(r.buffer, [{ op: 'rename_sheet', sheet: name, name: other.name }, { op: 'set', sheet: other.name, cell: 'A2', value: 'w' }])
    assert.equal(rn.summary.split('; ')[0], `renamed ${base} to ${other.base}`)
    assert.deepEqual(xlsxUiModel(rn.buffer).sheets.map((s) => s.name), ['Base', other.base])
  }), { numRuns: 80 })
})

// B04: a cell's text is taken in as the file will hold it, so a formula's
// cached result agrees with the stored text.
test('B04 a formula over a cell computes from the text the file holds', () => {
  const bmp = fc.string({ unit: fc.oneof(forbidden, fc.constantFrom('\x0B', '\x0C', 'a', 'b', ' ', '中')), minLength: 1, maxLength: 20 })
  fc.assert(fc.property(bmp, (s) => {
    const v = 'x' + s
    const wb = createXlsx([{ name: 'S', rows: [] }]).buffer
    const r = editXlsx(wb, [{ op: 'set', sheet: 'S', cell: 'A1', value: v }, { op: 'set', sheet: 'S', cell: 'A2', formula: '=LEN(A1)' }, { op: 'set', sheet: 'S', cell: 'A3', formula: '=A1' }])
    const cells = xlsxUiModel(r.buffer).sheets[0].cells
    assert.equal(cells['1,1'][0], xmlSafe(v))
    assert.equal(cells['2,1'][0], String(xmlSafe(v).length))
    assert.equal(cells['3,1'][0], xmlSafe(v))
  }), { numRuns: 80 })
})

// B06: slides split text on LF, CRLF, a lone CR, U+2028 and U+2029.
const lineEnd = fc.constantFrom('\n', '\r\n', '\r', '\u2028', '\u2029')
const lines = fc.array(fc.string({ unit: fc.constantFrom('a', 'b', '中', ' '), minLength: 1, maxLength: 6 }).filter((l) => l.trim() === l && l.length > 0), { minLength: 1, maxLength: 5 })
const joined = lines.chain((ls) => fc.array(lineEnd, { minLength: ls.length - 1, maxLength: ls.length - 1 }).map((ends) => ({ ls, s: ls.map((l, i) => l + (ends[i] ?? '')).join('') })))
const subtitleLines = (out) => {
  const head = out.split('\n').find((l) => l.startsWith('[s1.2] subTitle:'))
  const inline = head.slice('[s1.2] subTitle:'.length).trim()
  if (inline) return [inline]
  const at = out.indexOf(head)
  return out.slice(at).split('\n').slice(1).filter((l) => l.startsWith('  - ')).map((l) => l.slice(4))
}

test('B06 pptx create and edit split notes and shape text on every kind of line end', async () => {
  await fc.assert(fc.asyncProperty(joined, joined, async (a, b) => {
    const p = await createPptx([{ layout: 'title', title: 'T', subtitle: a.s, notes: b.s }], {}, {})
    const read = readPptx(p.buffer)
    assert.deepEqual(subtitleLines(read), a.ls)
    assert.ok(read.includes('notes: ' + b.ls.join(' / ')), read)
    const e = await editPptx(p.buffer, [{ op: 'set_text', shape: 's1.2', text: b.s }, { op: 'notes', slide: 1, text: a.s }], {})
    const again = readPptx(e.buffer)
    assert.deepEqual(subtitleLines(again), b.ls)
    assert.ok(again.includes('notes: ' + a.ls.join(' / ')), again)
    for (const { name, data } of readZip(e.buffer)) {
      if (name.endsWith('.xml')) assert.ok(!/<a:t>[^<]*[\r\u2028\u2029]/.test(data.toString('utf8')), name)
    }
  }), { numRuns: 60 })
})
