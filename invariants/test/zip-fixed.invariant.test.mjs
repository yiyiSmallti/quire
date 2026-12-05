// 已修复的反例（C3、C4、C5）：readZip 对恶意/损坏的输入。
// 运行：cd invariants && node --test test/zip-fixed.invariant.test.mjs
import { test } from 'node:test'
import assert from 'node:assert/strict'
import { readZip, writeZip, ZipError } from '../../plugin/lib/zip.js'

// QZ-3 readZip 对任何输入要么返回、要么抛 ZipError（tools 把它当"文件坏了"报给模型）。
test('QZ-3 中央目录偏移越界时抛 ZipError', () => {
  const z = writeZip([{ name: 'a.xml', data: Buffer.from('<a/>') }])
  z.writeUInt32LE(z.length + 100, z.length - 22 + 16) // EOCD 的中央目录偏移指向文件外
  assert.throws(() => readZip(z), ZipError)
})

// QZ-4 解出来的内容与中央目录记录的 CRC-32 一致（否则损坏的文件被静默"修复"并以正确 CRC 写回）。
test('QZ-4 CRC 不符的条目被拒绝', () => {
  const z = writeZip([{ name: 'a.xml', data: Buffer.from('<a>hello</a>') }])
  const cd = z.length - 22 - (46 + 5)
  z.writeUInt32LE((z.readUInt32LE(cd + 16) ^ 1) >>> 0, cd + 16)
  assert.throws(() => readZip(z), ZipError)
})

// QZ-5 解压后的大小受限：files.js 把读入限制在 100 MB，解压不受任何限制（中央目录的 usize 也不核对）。
test('QZ-5 不会把 200 KB 的文件解成 200 MB', () => {
  const big = Buffer.alloc(200 * 1024 * 1024)
  const z = writeZip([{ name: 'word/document.xml', data: big }])
  assert.ok(z.length < 1024 * 1024)
  let out
  try { out = readZip(z) } catch (e) { if (e instanceof ZipError) return; throw e }
  assert.ok(out[0].data.length <= 100 * 1024 * 1024, `从 ${z.length} 字节解出 ${out[0].data.length} 字节`)
})
