// Workspace-scoped pending annotations; Alcove acknowledges delivery over onClearPins.
import crypto from 'node:crypto'

const MAX_PINS = 50
const MAX_IMAGE = 8 * 1024 * 1024
// Match the host channel limit for screenshot-bearing annotations.
const MAX_PICTURES = 8
const MEDIA = new Set(['image/png', 'image/jpeg', 'image/webp'])
const cap = (v, n) => typeof v === 'string' ? v.slice(0, n) : ''
// A pin's picture bytes stay on the server; the composer gets the preview.
const pub = ({ image, mediaType, ...p }) => ({ ...p, hasImage: !!image })

export function createPinStore () {
  const sessions = new Map()
  const slot = (sid) => {
    let s = sessions.get(sid)
    if (!s) { s = { rev: 0, items: [] }; sessions.set(sid, s) }
    return s
  }
  const out = (sid) => {
    const s = sessions.get(sid)
    return { rev: s?.rev ?? 0, items: (s?.items ?? []).map(pub) }
  }
  const bump = (sid, s) => {
    s.rev++
    return out(sid)
  }
  return {
    list: out,
    snapshot (sid) {
      const s = sessions.get(sid)
      return { rev: s?.rev ?? 0, items: s?.items ? [...s.items] : [] }
    },
    add (sid, p) {
      const s = slot(sid)
      if (s.items.length >= MAX_PINS) throw new Error('最多保留 50 条待发送标注')
      const pin = {
        id: crypto.randomUUID(),
        path: cap(p?.path, 500),
        where: cap(p?.where, 300),
        quote: cap(p?.quote, 200),
        extra: cap(p?.extra, 300),
        note: cap(p?.note, 4000),
        thumb: typeof p?.thumb === 'string' && p.thumb.startsWith('data:image/') && p.thumb.length < 200000 ? p.thumb : '',
        // The file's version when the pin was made, where the server knows
        // it (the preview in Alcove); elsewhere a pin has no such field.
        ...(typeof p?.version === 'string' && p.version ? { version: cap(p.version, 64) } : {})
      }
      if (!pin.path || !pin.where) return out(sid)
      if (MEDIA.has(p?.image?.mediaType) && typeof p.image.data === 'string') {
        if (s.items.filter((x) => x.image).length >= MAX_PICTURES) throw new Error('一条消息最多带 8 张标注截图')
        const data = Buffer.from(p.image.data, 'base64')
        if (data.length && data.length <= MAX_IMAGE) { pin.image = data; pin.mediaType = p.image.mediaType }
      }
      s.items = [...s.items, pin]
      return bump(sid, s)
    },
    edit (sid, id, note) {
      const s = sessions.get(sid)
      if (!s) return out(sid)
      s.items = s.items.map((p) => p.id === id ? { ...p, note: cap(note, 4000) } : p)
      return bump(sid, s)
    },
    // remove drops one pin by id, or every pin of one file by path.
    remove (sid, { id, path }) {
      const s = sessions.get(sid)
      if (!s) return out(sid)
      s.items = s.items.filter((p) => id ? p.id !== id : p.path !== path)
      return bump(sid, s)
    },
    clear (sid) {
      const s = sessions.get(sid)
      if (!s) return out(sid)
      s.items = []
      return bump(sid, s)
    },
    // consume drops only the pins whose id and text fields match an entry in
    // ackItems, retaining any annotations added or edited while a turn started.
    consume (sid, ackItems) {
      const s = sessions.get(sid)
      if (!s || !Array.isArray(ackItems) || !ackItems.length) return out(sid)
      const byId = new Map(ackItems.filter((x) => x?.id).map((x) => [x.id, x]))
      const before = s.items.length
      s.items = s.items.filter((p) => {
        const a = byId.get(p.id)
        if (!a) return true
        return p.note !== (a.note ?? '') ||
          p.where !== (a.where ?? '') ||
          p.quote !== (a.quote ?? '') ||
          p.extra !== (a.extra ?? '')
      })
      return s.items.length === before ? out(sid) : bump(sid, s)
    }
  }
}
