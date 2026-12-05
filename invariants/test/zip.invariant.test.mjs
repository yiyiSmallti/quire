// zip 容器不变量（plugin/lib/zip.js）。
// QZ-1 readZip(writeZip(E)) ≡ E（名字不以 / 结尾；顺序、重名、UTF-8 名、任意内容都保留）。
// QZ-2 crc32 与 zlib.crc32 一致（Node ≥ 22.2 自带），即写出的 CRC 是标准值。
import { test } from 'node:test'
import assert from 'node:assert/strict'
import zlib from 'node:zlib'
import fc from 'fast-check'
import { readZip, writeZip, crc32 } from '../../plugin/lib/zip.js'

const nameArb = fc.string({ unit: 'grapheme', minLength: 1, maxLength: 30 }).filter((s) => !s.endsWith('/') && Buffer.byteLength(s) < 65535)
const dataArb = fc.oneof(fc.uint8Array({ maxLength: 2000 }), fc.string({ maxLength: 3000 }).map((s) => new TextEncoder().encode(s.repeat(3))))
const entryArb = fc.record({ name: fc.oneof(nameArb, fc.constantFrom('a.png', 'word/document.xml', 'x.docx')), data: dataArb.map((u) => Buffer.from(u)) })

test('QZ-1 readZip(writeZip(E)) 还原全部条目', () => {
  fc.assert(fc.property(fc.array(entryArb, { maxLength: 12 }), (entries) => {
    const back = readZip(writeZip(entries))
    assert.equal(back.length, entries.length)
    back.forEach((e, i) => { assert.equal(e.name, entries[i].name); assert.ok(e.data.equals(entries[i].data)) })
  }), { numRuns: 1500 })
})

test('QZ-2 crc32 等于标准 CRC-32', { skip: typeof zlib.crc32 !== 'function' }, () => {
  fc.assert(fc.property(fc.uint8Array({ maxLength: 4096 }), (u) => {
    assert.equal(crc32(Buffer.from(u)), zlib.crc32(u))
  }), { numRuns: 3000 })
})
