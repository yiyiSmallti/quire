// Shared reporting, subprocess and file inspection helpers. Node built-ins only.
import { spawn } from 'node:child_process'
import fs from 'node:fs'
import os from 'node:os'
import path from 'node:path'
import zlib from 'node:zlib'

export const E2E = import.meta.dirname
export const ROOT = path.dirname(E2E)
export const REPORT = path.join(E2E, 'report')

// Sidecar addresses are bearer URLs. Report paths without their token.
const redact = (value) => value.replace(/\/[0-9a-f]{32}(?=\/|[?"\s]|$)/g, '/<token>')

export const sleep = (ms) => new Promise((resolve) => setTimeout(resolve, ms))

// attempt runs fn and returns the error it threw, or null.
export async function attempt (fn) {
  try {
    await fn()
    return null
  } catch (err) {
    return err instanceof Error ? err : new Error(String(err))
  }
}

export const check = (cond, message) => cond ? null : new Error(message)

export function clip (s, n) {
  const r = [...String(s)]
  return r.length > n ? r.slice(0, n).join('') + '…' : String(s)
}

export function tail (s, n) {
  const lines = String(s).replace(/\n+$/, '').split('\n')
  return lines.slice(-n).join('\n')
}

export const count = (s, sub) => s.split(sub).length - 1
// goList prints a list the way the report has always shown one: [a b].
export const goList = (a) => '[' + a.join(' ') + ']'

// ---------------------------------------------------------------- report

export class Report {
  sections = []

  section (title) {
    const s = new Section(title)
    this.sections.push(s)
    return s
  }

  get fails () { return this.sections.reduce((n, s) => n + s.fails, 0) }

  write (filename = 'quire-e2e.md') {
    if (!this.sections.length) return
    const total = this.sections.reduce((n, s) => n + s.lines.length, 0)
    const now = new Date()
    const pad = (n) => String(n).padStart(2, '0')
    const zone = now.toLocaleTimeString('en-US', { timeZoneName: 'short' }).split(' ').pop()
    const stamp = `${now.getFullYear()}-${pad(now.getMonth() + 1)}-${pad(now.getDate())} ${pad(now.getHours())}:${pad(now.getMinutes())}:${pad(now.getSeconds())} ${zone}`
    let b = `# quire 端到端报告\n\n${stamp} · ${process.platform}/${process.arch}\n\n结果：${total} 步，失败 ${this.fails}。\n`
    for (const s of this.sections) {
      b += `\n## ${s.title}\n\n| | 步骤 | 详情 |\n| --- | --- | --- |\n${s.lines.join('\n')}\n${s.appendix}`
    }
    fs.mkdirSync(REPORT, { recursive: true })
    fs.writeFileSync(path.join(REPORT, filename), redact(b))
  }
}

class Section {
  lines = []
  fails = 0
  appendix = ''

  constructor (title) { this.title = title }

  // step records one line and reports whether it passed.
  step (name, err, detail = '') {
    let mark = '✅'
    if (err) {
      mark = '❌'
      this.fails++
      console.error(`FAIL ${name}: ${redact(err.message)}`)
      if (detail) detail += '；'
      detail += '错误：' + err.message
    } else {
      console.log(`ok   ${name}`)
    }
    detail = detail.replaceAll('|', '\\|').replaceAll('\n', '<br>')
    this.lines.push(`| ${mark} | ${name} | ${detail} |`)
    return !err
  }
}

// keep copies a generated file into the report directory.
export function keep (src, name) {
  try {
    const data = fs.readFileSync(src)
    fs.mkdirSync(REPORT, { recursive: true })
    fs.writeFileSync(path.join(REPORT, name), data)
  } catch {}
}

// Cleanup runs registered undo functions last-in first-out.
export class Cleanup {
  fns = []
  add (fn) { this.fns.push(fn) }
  async run () {
    for (const fn of this.fns.reverse()) {
      try { await fn() } catch {}
    }
    this.fns = []
  }
}

// shortTemp keeps socket paths under macOS's 104-byte limit.
export function shortTemp (cleanup) {
  const dir = fs.mkdtempSync(path.join(process.platform === 'win32' ? os.tmpdir() : '/tmp', 'quire-e2e-'))
  cleanup.add(() => fs.rmSync(dir, { recursive: true, force: true }))
  return dir
}

export function which (name) {
  for (const dir of (process.env.PATH ?? '').split(path.delimiter)) {
    if (!dir) continue
    const p = path.join(dir, name)
    try {
      fs.accessSync(p, fs.constants.X_OK)
      if (fs.statSync(p).isFile()) return p
    } catch {}
  }
  return ''
}

// run runs a command to the end (3 minutes at most) and returns its
// combined output; a failure carries the output as err.out.
export function run (env, dir, name, args) {
  return new Promise((resolve, reject) => {
    const child = spawn(name, args, { cwd: dir, env: { ...process.env, ...env }, stdio: ['ignore', 'pipe', 'pipe'] })
    let out = ''
    child.stdout.on('data', (d) => { out += d })
    child.stderr.on('data', (d) => { out += d })
    const timer = setTimeout(() => child.kill('SIGKILL'), 3 * 60 * 1000)
    const fail = (why) => {
      const err = new Error(`${name} ${args.join(' ')}: ${why}\n${tail(out, 20)}`)
      err.out = out
      reject(err)
    }
    child.on('error', (err) => { clearTimeout(timer); fail(err.message) })
    child.on('close', (code, signal) => {
      clearTimeout(timer)
      if (code === 0) resolve(out)
      else fail(signal ? `signal: ${signal}` : `exit status ${code}`)
    })
  })
}

// Quick Look cannot initialize in some macOS sandboxes. Preserve the first
// native failure and avoid launching it repeatedly when the OS denies access.
let blockedQuickLook
export async function runQuickLook (cwd, args) {
  if (blockedQuickLook) throw blockedQuickLook
  try {
    return await run({}, cwd, 'qlmanage', args)
  } catch (err) {
    if (/sandbox (initialization failed|extension)|sandbox_extension/.test(err.message)) blockedQuickLook = err
    throw err
  }
}
export const quickLookBlocked = () => blockedQuickLook

// quireTools is the tools the model was offered that quire registers.
export const quireTools = (tools) => tools.filter((n) => /^(office|docx|xlsx|pptx)_/.test(n))

// ------------------------------------------------------------------ zip

// unzip lists a zip archive's entries; data() inflates one. It reads the
// central directory, so a file caught mid-write throws instead of lying.
export function unzip (buf) {
  let eocd = -1
  for (let i = buf.length - 22; i >= Math.max(0, buf.length - 22 - 65535); i--) {
    if (buf.readUInt32LE(i) === 0x06054b50) { eocd = i; break }
  }
  if (eocd < 0) throw new Error('zip: not a valid zip file')
  const total = buf.readUInt16LE(eocd + 10)
  let at = buf.readUInt32LE(eocd + 16)
  const entries = []
  for (let k = 0; k < total; k++) {
    if (buf.readUInt32LE(at) !== 0x02014b50) throw new Error('zip: not a valid zip file')
    const method = buf.readUInt16LE(at + 10)
    const csize = buf.readUInt32LE(at + 20)
    const nlen = buf.readUInt16LE(at + 28)
    const xlen = buf.readUInt16LE(at + 30)
    const clen = buf.readUInt16LE(at + 32)
    const local = buf.readUInt32LE(at + 42)
    const name = buf.toString('utf8', at + 46, at + 46 + nlen)
    at += 46 + nlen + xlen + clen
    entries.push({
      name,
      data () {
        if (buf.readUInt32LE(local) !== 0x04034b50) throw new Error('zip: not a valid zip file')
        const start = local + 30 + buf.readUInt16LE(local + 26) + buf.readUInt16LE(local + 28)
        const raw = buf.subarray(start, start + csize)
        if (method === 0) return Buffer.from(raw)
        if (method === 8) return zlib.inflateRawSync(raw)
        throw new Error(`zip: unsupported method ${method}`)
      }
    })
  }
  return entries
}

export function zipPart (file, name) {
  const e = unzip(fs.readFileSync(file)).find((x) => x.name === name)
  if (!e) throw new Error(`${path.basename(file)} 里没有 ${name}`)
  return e.data().toString('utf8')
}

export function zipPartOr (file, name) {
  try { return zipPart(file, name) } catch { return '' }
}

// partsLike joins every part whose name starts with prefix.
export function partsLike (file, prefix) {
  try {
    return unzip(fs.readFileSync(file)).filter((e) => e.name.startsWith(prefix)).map((e) => e.data().toString('utf8')).join('')
  } catch { return '' }
}

// XML 1.0 holds tab, line feed, carriage return, U+0020 to U+D7FF, U+E000
// to U+FFFD and the planes above; one character outside that set and a
// part is not XML any more. badXml lists the XML parts of an Office file
// that have such characters and, where xmllint (libxml2, a reader that is
// not quire) is installed, the parts it refuses. work is a folder to unpack
// into.
const NOT_XML = /[^\x09\x0A\x0D\x20-\uD7FF\uE000-\uFFFD\u{10000}-\u{10FFFF}]/gu
export async function badXml (file, work) {
  const bad = []
  const dir = fs.mkdtempSync(path.join(work, 'xml-'))
  const lint = which('xmllint')
  let parts = 0
  for (const e of unzip(fs.readFileSync(file))) {
    if (!/\.(xml|rels|vml)$/.test(e.name)) continue
    const data = e.data()
    const odd = [...new Set(data.toString('utf8').match(NOT_XML) ?? [])].map((c) => 'U+' + c.codePointAt(0).toString(16).toUpperCase().padStart(4, '0'))
    if (odd.length) bad.push(`${e.name} 里有 ${odd.join('、')}`)
    if (lint) {
      const flat = path.join(dir, `${parts}.xml`)
      fs.writeFileSync(flat, data)
      try { await run({}, dir, lint, ['--noout', flat]) } catch (err) { bad.push(`xmllint 读不了 ${e.name}：${clip(String(err.out ?? err.message).split('\n')[0], 120)}`) }
    }
    parts++
  }
  return { bad, parts, lint: !!lint }
}

// ODD is text with everything that is hard to put into an XML part: four
// control characters, U+FFFE and U+FFFF, which no part can hold; vertical
// tab and form feed, which no part can hold either but which stand for a
// break; half of a surrogate pair on its own; and three kinds a careless
// cure would take along: a private-use character, one beyond the basic
// plane, and U+FFFD. EVEN is what has to be left of it: the first group
// gone, vertical tab and form feed a space each, the lone half U+FFFD,
// the last three still there.
export const ODD = '甲\x00\x01\x08\x1F乙丙\x0B丁\x0C戊己\u{FFFE}\u{FFFF}庚辛\u{D83D}壬\u{E000}\u{1F600}\u{FFFD}癸'
export const EVEN = '甲乙丙 丁 戊己庚辛\u{FFFD}壬\u{E000}\u{1F600}\u{FFFD}癸'

// waitFile waits until the part satisfies every condition (the editor
// saves on its own, a moment after the change).
export async function waitFile (file, part, ...conds) {
  const deadline = Date.now() + 15000
  let x = ''
  while (Date.now() < deadline) {
    x = part ? zipPartOr(file, part) : ''
    let ok = !part || x !== ''
    for (const c of conds) ok = ok && c(x)
    if (ok) return
    await sleep(300)
  }
  throw new Error(`${path.basename(file)} 没有按预期保存（${part} 片段：${clip(x, 160)}）`)
}

// ------------------------------------------------------------- writers

// chart writes a small bar chart PNG for the documents to embed; bars are
// [height, [r, g, b]], three of them.
export function chart (file, bars = [[60, [0x44, 0x72, 0xc4]], [95, [0x44, 0x72, 0xc4]], [130, [0xed, 0x7d, 0x31]]]) {
  const W = 320
  const H = 180
  const px = Buffer.alloc(W * H * 4, 0xff)
  bars.forEach(([h, c], i) => {
    for (let y = 170 - h; y < 170; y++) {
      for (let x = 40 + i * 90; x < 100 + i * 90; x++) {
        const o = (y * W + x) * 4
        px[o] = c[0]; px[o + 1] = c[1]; px[o + 2] = c[2]
      }
    }
  })
  const rows = Buffer.alloc((W * 4 + 1) * H)
  for (let y = 0; y < H; y++) px.copy(rows, y * (W * 4 + 1) + 1, y * W * 4, (y + 1) * W * 4)
  const chunk = (type, data) => {
    const len = Buffer.alloc(4)
    len.writeUInt32BE(data.length)
    const td = Buffer.concat([Buffer.from(type, 'latin1'), data])
    const crc = Buffer.alloc(4)
    crc.writeUInt32BE(zlib.crc32(td))
    return Buffer.concat([len, td, crc])
  }
  const ihdr = Buffer.alloc(13)
  ihdr.writeUInt32BE(W, 0)
  ihdr.writeUInt32BE(H, 4)
  ihdr[8] = 8 // bit depth
  ihdr[9] = 6 // RGBA
  fs.writeFileSync(file, Buffer.concat([
    Buffer.from([0x89, 0x50, 0x4e, 0x47, 0x0d, 0x0a, 0x1a, 0x0a]),
    chunk('IHDR', ihdr), chunk('IDAT', zlib.deflateSync(rows)), chunk('IEND', Buffer.alloc(0))
  ]))
}

// plainModel writes a document model for comparing: pictures ride in it
// as data: URIs, whose bytes are checked against the file itself, so here
// each becomes a placeholder.
export const plainModel = (model) => JSON.stringify(model, (k, v) => (k === 'src' && typeof v === 'string' && v.startsWith('data:') ? '<picture>' : v), 1) + '\n'

// png makes a picture of w × h pixels: paint(x, y) gives [r, g, b].
export function png (w, h, paint) {
  const rows = Buffer.alloc((w * 3 + 1) * h)
  for (let y = 0; y < h; y++) {
    const o = y * (w * 3 + 1)
    for (let x = 0; x < w; x++) {
      const c = paint(x, y)
      rows[o + 1 + x * 3] = c[0]; rows[o + 2 + x * 3] = c[1]; rows[o + 3 + x * 3] = c[2]
    }
  }
  const chunk = (type, data) => {
    const len = Buffer.alloc(4)
    len.writeUInt32BE(data.length)
    const td = Buffer.concat([Buffer.from(type, 'latin1'), data])
    const crc = Buffer.alloc(4)
    crc.writeUInt32BE(zlib.crc32(td))
    return Buffer.concat([len, td, crc])
  }
  const ihdr = Buffer.alloc(13)
  ihdr.writeUInt32BE(w, 0)
  ihdr.writeUInt32BE(h, 4)
  ihdr[8] = 8 // bit depth
  ihdr[9] = 2 // RGB
  return Buffer.concat([
    Buffer.from([0x89, 0x50, 0x4e, 0x47, 0x0d, 0x0a, 0x1a, 0x0a]),
    chunk('IHDR', ihdr), chunk('IDAT', zlib.deflateSync(rows)), chunk('IEND', Buffer.alloc(0))
  ])
}
