// All tool and image access stays inside the host-provided workspace.
import fs from 'node:fs'
import path from 'node:path'
import crypto from 'node:crypto'

const MAX_READ = 100 * 1024 * 1024
const MAX_IMAGE = 20 * 1024 * 1024

// Resolve the longest existing prefix so new paths cannot escape via a symlink.
export function real (p) {
  let head = path.resolve(p)
  const rest = []
  for (;;) {
    try { return path.join(fs.realpathSync.native(head), ...rest) } catch (err) {
      if (err.code !== 'ENOENT') throw err
      const up = path.dirname(head)
      if (up === head) throw err
      rest.unshift(path.basename(head))
      head = up
    }
  }
}

export function confined (root, p) {
  if (typeof root !== 'string' || !path.isAbsolute(root)) throw new Error('ALCOVE_WORKSPACE_DIR must be an absolute workspace directory')
  if (typeof p !== 'string' || !p.trim() || p.includes('\0')) throw new Error('file_path must be a non-empty string')
  const abs = real(path.resolve(root, p))
  const rel = path.relative(real(root), abs)
  if (rel === '..' || rel.startsWith('..' + path.sep) || path.isAbsolute(rel)) throw new Error(`file access denied: "${p}" is outside the workspace`)
  return abs
}

export function makeIO ({ root = process.env.ALCOVE_WORKSPACE_DIR, readOnly = process.env.ALCOVE_READ_ONLY === '1' } = {}, exec) {
  const check = (r) => { exec?.signal?.throwIfAborted(); return confined(root, r.abs) }
  async function resolve (p) { return { abs: confined(root, p), display: p } }
  async function exists (r) { return fs.existsSync(check(r)) }
  async function read (r, max = MAX_READ) {
    const abs = check(r)
    const st = fs.statSync(abs)
    if (!st.isFile()) throw new Error(`cannot read "${r.display}": not a regular file`)
    if (st.size > max) throw new Error(`cannot read "${r.display}": larger than ${max >> 20} MB`)
    return fs.readFileSync(abs)
  }
  async function write (r, buf) {
    if (readOnly) throw new Error('file access denied under read-only mode')
    const abs = check(r)
    const dir = path.dirname(abs)
    fs.mkdirSync(dir, { recursive: true })
    confined(root, abs)
    const tmp = path.join(dir, `.~quire-${crypto.randomBytes(6).toString('hex')}.tmp`)
    try {
      fs.writeFileSync(tmp, buf, { flag: 'wx' })
      try { fs.chmodSync(tmp, fs.statSync(abs).mode & 0o7777) } catch (err) { if (err.code !== 'ENOENT') throw err }
      check(r)
      fs.renameSync(tmp, abs)
    } finally { fs.rmSync(tmp, { force: true }) }
  }
  async function loadImage (src) {
    if (/^https?:\/\//i.test(src)) throw new Error('Download images into the workspace first, then give their path')
    return read(await resolve(src.replace(/^file:\/\//, '')), MAX_IMAGE)
  }
  return { resolve, exists, read, write, loadImage }
}
