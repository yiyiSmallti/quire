// The text of automatic numbers. Word stores a numbered paragraph as a
// reference to a list and a level; the "第三章", "1.1" or "（一）" in front
// of it is worked out from the numbering definitions whenever the document
// is shown. Reading a document for its structure needs the same text, so
// ListNumbers counts the way Word does: one set of counters per list
// definition, shared by every list that uses it; a list restarts only when
// it says so; a level starts over when a higher level moves on.
import { child, children, path as xpath } from './xml.js'
import { symbolText } from './symbol.js'

const on = (n) => !!n && !['0', 'false', 'off'].includes(n.attrs['w:val'])

// ------------------------------------------------------------ number formats

const DIGIT = '〇一二三四五六七八九'

// group writes 1 to 9999 with the units 十 百 千 (or their formal forms).
function group (n, d, u) {
  let out = ''
  let gap = false
  for (const [val, unit] of [[1000, u[2]], [100, u[1]], [10, u[0]], [1, '']]) {
    const q = Math.floor(n / val) % 10
    if (!q) { gap = out !== ''; continue }
    if (gap) out += d[0]
    gap = false
    out += d[q] + unit
  }
  return out
}

// spoken writes a number the way it is read: 一百零五, 壹仟零贰拾.
function spoken (n, d, u, shortTen) {
  if (n <= 0) return d[0]
  if (n >= 100000000) return String(n)
  const low = n % 10000
  const high = Math.floor(n / 10000)
  let out = high ? group(high, d, u) + u[3] + (low && low < 1000 ? d[0] : '') + (low ? group(low, d, u) : '') : group(low, d, u)
  if (shortTen && n >= 10 && n < 20) out = out.slice(1)
  return out
}

const READ = '零一二三四五六七八九'
const FORMAL = '零壹贰叁肆伍陆柒捌玖'
const FORMAL_T = '零壹貳參肆伍陸柒捌玖'
const digital = (n) => String(Math.max(0, n)).split('').map((c) => DIGIT[+c]).join('')
const counting = (n) => (n < 100 ? spoken(n, DIGIT, ['十', '百', '千', '万'], true) : digital(n))
const thousand = (n) => spoken(n, READ, ['十', '百', '千', '万'], true)

function roman (n) {
  if (n <= 0 || n >= 4000) return String(n)
  let s = ''
  for (const [v, r] of [[1000, 'M'], [900, 'CM'], [500, 'D'], [400, 'CD'], [100, 'C'], [90, 'XC'], [50, 'L'], [40, 'XL'], [10, 'X'], [9, 'IX'], [5, 'V'], [4, 'IV'], [1, 'I']]) {
    while (n >= v) { s += r; n -= v }
  }
  return s
}

// Word counts letters A…Z, AA, BB…ZZ, AAA.
const letters = (n) => (n <= 0 ? '' : String.fromCharCode(65 + (n - 1) % 26).repeat(Math.ceil(n / 26)))
const ranged = (n, first, count) => (n >= 1 && n <= count ? String.fromCodePoint(first + n - 1) : String(n))
const cycle = (n, s) => (n <= 0 ? '' : s[(n - 1) % s.length])

function ordinal (n) {
  const t = n % 100
  return n + (t >= 11 && t <= 13 ? 'th' : ['th', 'st', 'nd', 'rd'][n % 10] ?? 'th')
}

function circled (n) {
  if (n >= 1 && n <= 20) return String.fromCodePoint(0x2460 + n - 1)
  if (n >= 21 && n <= 35) return String.fromCodePoint(0x3251 + n - 21)
  if (n >= 36 && n <= 50) return String.fromCodePoint(0x32b1 + n - 36)
  return String(n)
}

const FORMATS = {
  decimal: (n) => String(n),
  decimalZero: (n) => String(n).padStart(2, '0'),
  upperRoman: roman,
  lowerRoman: (n) => roman(n).toLowerCase(),
  upperLetter: letters,
  lowerLetter: (n) => letters(n).toLowerCase(),
  ordinal,
  hex: (n) => n.toString(16).toUpperCase(),
  numberInDash: (n) => `- ${n} -`,
  chicago: (n) => cycle(n, '*†‡§').repeat(Math.max(1, Math.ceil(n / 4))),
  chineseCounting: counting,
  taiwaneseCounting: counting,
  chineseCountingThousand: thousand,
  taiwaneseCountingThousand: thousand,
  japaneseCounting: thousand,
  chineseLegalSimplified: (n) => spoken(n, FORMAL, ['拾', '佰', '仟', '萬'], false),
  ideographLegalTraditional: (n) => spoken(n, FORMAL_T, ['拾', '佰', '仟', '萬'], false),
  japaneseLegal: (n) => spoken(n, FORMAL_T, ['拾', '佰', '仟', '萬'], false),
  ideographDigital: digital,
  taiwaneseDigital: digital,
  japaneseDigitalTenThousand: digital,
  ideographTraditional: (n) => cycle(n, '甲乙丙丁戊己庚辛壬癸'),
  ideographZodiac: (n) => cycle(n, '子丑寅卯辰巳午未申酉戌亥'),
  ideographZodiacTraditional: (n) => cycle(n, '甲乙丙丁戊己庚辛壬癸') + cycle(n, '子丑寅卯辰巳午未申酉戌亥'),
  decimalEnclosedCircle: circled,
  decimalEnclosedCircleChinese: circled,
  decimalEnclosedFullstop: (n) => ranged(n, 0x2488, 20),
  decimalEnclosedParen: (n) => ranged(n, 0x2474, 20),
  ideographEnclosedCircle: (n) => ranged(n, 0x3280, 10),
  decimalFullWidth: (n) => String(n).replace(/\d/g, (c) => String.fromCharCode(0xff10 + +c)),
  decimalFullWidth2: (n) => String(n).replace(/\d/g, (c) => String.fromCharCode(0xff10 + +c)),
  decimalHalfWidth: (n) => String(n),
  none: () => ''
}

// formatNumber writes n in one of Word's number formats; a format this
// does not know reads as plain digits. custom is the pattern of a custom
// format ("001, 002, 003, ..."): digits padded to its width.
export function formatNumber (n, fmt, custom) {
  if (fmt === 'custom') {
    const first = /^\s*(0*\d)/.exec(custom ?? '')?.[1]
    return first ? String(n).padStart(first.length, '0') : String(n)
  }
  return (Object.hasOwn(FORMATS, fmt) ? FORMATS[fmt] : FORMATS.decimal)(n)
}

// ------------------------------------------------------------ definitions

function levelOf (l) {
  // A custom format comes wrapped for readers that do not know it.
  const alt = child(l, 'mc:AlternateContent')
  const fmt = child(l, 'w:numFmt') ?? child(child(alt, 'mc:Choice'), 'w:numFmt') ?? child(child(alt, 'mc:Fallback'), 'w:numFmt')
  const text = child(l, 'w:lvlText')
  const fonts = xpath(l, 'w:rPr', 'w:rFonts')
  const restart = child(l, 'w:lvlRestart')
  return {
    start: +(child(l, 'w:start')?.attrs['w:val'] ?? 0),
    fmt: fmt?.attrs['w:val'] ?? 'decimal',
    custom: fmt?.attrs['w:format'],
    text: text && !on({ attrs: { 'w:val': text.attrs['w:null'] ?? '0' } }) ? text.attrs['w:val'] ?? '' : '',
    restart: restart ? +restart.attrs['w:val'] : undefined,
    legal: !!child(l, 'w:isLgl') && on(child(l, 'w:isLgl')),
    style: child(l, 'w:pStyle')?.attrs['w:val'],
    font: fonts ? fonts.attrs['w:ascii'] ?? fonts.attrs['w:hAnsi'] : undefined,
    picture: !!child(l, 'w:lvlPicBulletId')
  }
}

const levelsOf = (owner) => new Map(children(owner, 'w:lvl').map((l) => [+(l.attrs['w:ilvl'] ?? 0), levelOf(l)]))

export class ListNumbers {
  // root is the w:numbering element (may be undefined); styleOf(id) gives
  // a paragraph style as { node, basedOn }; normal is the id of the
  // default paragraph style.
  constructor (root, styleOf, normal) {
    this.styleOf = styleOf
    this.normal = normal
    this.nums = new Map()
    this.counts = new Map()
    this.begun = new Set()
    const abstracts = new Map()
    const linked = new Map()
    for (const a of children(root, 'w:abstractNum')) {
      const def = { id: a.attrs['w:abstractNumId'], levels: levelsOf(a), link: child(a, 'w:numStyleLink')?.attrs['w:val'] }
      abstracts.set(def.id, def)
      const name = child(a, 'w:styleLink')?.attrs['w:val']
      if (name) linked.set(name, def)
    }
    for (const n of children(root, 'w:num')) {
      let def = abstracts.get(child(n, 'w:abstractNumId')?.attrs['w:val'])
      // A definition may only point at the one a list style holds.
      if (def?.link && linked.has(def.link)) def = linked.get(def.link)
      if (!def) continue
      const over = new Map()
      for (const o of children(n, 'w:lvlOverride')) {
        const start = child(o, 'w:startOverride')?.attrs['w:val']
        const l = child(o, 'w:lvl')
        over.set(+(o.attrs['w:ilvl'] ?? 0), { start: start === undefined ? undefined : +start, level: l ? levelOf(l) : undefined })
      }
      this.nums.set(n.attrs['w:numId'], { def, over })
    }
  }

  // listOf finds the list and level that number a paragraph: its own
  // numbering properties, else its style's (a style may leave the level
  // to the definition, which names the style of each level).
  listOf (p) {
    const ppr = child(p, 'w:pPr')
    const own = child(ppr, 'w:numPr')
    const styleId = child(ppr, 'w:pStyle')?.attrs['w:val'] ?? this.normal
    let numId = child(own, 'w:numId')?.attrs['w:val']
    let ilvl = child(own, 'w:ilvl')?.attrs['w:val']
    if (numId !== undefined && ilvl === undefined) ilvl = '0'
    const styles = []
    for (let id = styleId, k = 0; id && k < 12 && numId === undefined; k++) {
      const st = this.styleOf(id)
      if (!st) break
      styles.push(id)
      const np = xpath(st.node, 'w:pPr', 'w:numPr')
      if (np) {
        numId = child(np, 'w:numId')?.attrs['w:val']
        ilvl ??= child(np, 'w:ilvl')?.attrs['w:val']
      }
      id = st.basedOn
    }
    if (numId === undefined || numId === '0') return undefined
    const num = this.nums.get(numId)
    if (!num) return undefined
    if (ilvl === undefined) {
      const named = [...num.def.levels].find(([, l]) => l.style && styles.includes(l.style))
      ilvl = named ? named[0] : 0
    }
    return { numId, num, level: +ilvl }
  }

  // next gives the paragraph's number as text, or undefined for a
  // paragraph without one. Call it once per paragraph, in document order:
  // it moves the counters on.
  next (p) {
    const at = this.listOf(p)
    if (!at) return undefined
    const { num, numId, level } = at
    const lv = (k) => num.over.get(k)?.level ?? num.def.levels.get(k)
    const mine = lv(level)
    if (!mine) return undefined
    let c = this.counts.get(num.def.id)
    if (!c) { c = []; this.counts.set(num.def.id, c) }
    const key = numId + ':' + level
    const startOver = num.over.get(level)?.start
    // An overridden start holds each time the level starts again, not only
    // the first time this list uses it.
    if (c[level] === undefined) c[level] = startOver ?? mine.start
    else if (startOver !== undefined && !this.begun.has(key)) c[level] = startOver
    else c[level] += 1
    this.begun.add(key)
    for (let k = level + 1; k < 9; k++) {
      const after = lv(k)?.restart
      if (after === 0) continue
      if (after === undefined || level <= after - 1) c[k] = undefined
    }
    const out = { level, numId, bullet: mine.fmt === 'bullet' || mine.picture }
    if (out.bullet) {
      out.label = symbolText(mine.text, mine.font) || (mine.picture ? '•' : '')
      return out
    }
    out.label = mine.text.replace(/%(\d)/g, (m, d) => {
      const k = +d - 1
      const def = lv(k)
      if (k > level || !def) return ''
      // A higher level nobody has used yet stands one before its start.
      const n = c[k] ?? Math.max(0, def.start - 1)
      return formatNumber(n, mine.legal ? 'decimal' : def.fmt, def.custom)
    }).trim()
    return out
  }
}
