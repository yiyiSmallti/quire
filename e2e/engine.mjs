// A plugin that is not quire uses quire's Word engine. Real dsh runs with
// two packages: quire itself, and a probe that carries a copy of the engine
// files (as a plugin built on the engine would) and calls readDocx,
// docxUiModel, editDocx and editDocxUi on a tender document written in raw
// WordprocessingML. A fake model drives both. Every check carries the
// number of the failure it guards against in docs/engine-failure-modes.md;
// the files are checked with a small XML reader of this run's own, with
// textutil, and with Quick Look's reading of Office files.
import fs from 'node:fs'
import path from 'node:path'
import {
  Cleanup, Dsh, E2E, EVEN, ODD, ROOT, badXml, check, clip, findDsh, keep, packDir, packPlugin, plainModel, png,
  quireTools, run, shortTemp, startModel, tail, unzip, which, zipPart
} from './harness.mjs'

// ------------------------------------------------------------ reading XML

const decode = (s) => s.replace(/&(#x[0-9a-fA-F]+|#\d+|lt|gt|amp|quot|apos);/g, (m, e) => (e[0] === '#' ? String.fromCodePoint(e[1] === 'x' ? parseInt(e.slice(2), 16) : +e.slice(1)) : { lt: '<', gt: '>', amp: '&', quot: '"', apos: "'" }[e]))

function parseXml (src) {
  const root = { name: '', attrs: {}, kids: [] }
  const stack = [root]
  const re = /<\?[\s\S]*?\?>|<!--[\s\S]*?-->|<\/[^>]+>|<([^\s/>]+)((?:\s+[^\s=/>]+\s*=\s*(?:"[^"]*"|'[^']*'))*)\s*(\/?)>|([^<]+)/g
  for (let m; (m = re.exec(src));) {
    if (m[1]) {
      const node = { name: m[1], attrs: {}, kids: [] }
      for (const a of m[2].matchAll(/([^\s=]+)\s*=\s*(?:"([^"]*)"|'([^']*)')/g)) node.attrs[a[1]] = decode(a[2] ?? a[3])
      stack[stack.length - 1].kids.push(node)
      if (!m[3]) stack.push(node)
    } else if (m[4] !== undefined) stack[stack.length - 1].kids.push({ text: decode(m[4]) })
    else if (m[0].startsWith('</')) stack.pop()
  }
  return root.kids.find((k) => k.name)
}

const kids = (n, name) => (n?.kids ?? []).filter((k) => k.name === name)
const kid = (n, ...names) => names.reduce((c, name) => c?.kids.find((k) => k.name === name), n)
const all = (n, name, out = []) => {
  for (const k of n?.kids ?? []) {
    if (k.name === name) out.push(k)
    if (k.kids) all(k, name, out)
  }
  return out
}
const textOf = (n) => all(n, 'w:t').map((t) => t.kids.map((k) => k.text ?? '').join('')).join('')
const xmlOf = (n) => (n.text !== undefined ? n.text : `<${n.name}${Object.entries(n.attrs).map(([k, v]) => ` ${k}="${v}"`).join('')}>${n.kids.map(xmlOf).join('')}</${n.name}>`)
const has = (n, name) => all(n, name).length > 0
const val = (n, ...names) => kid(n, ...names)?.attrs['w:val']

// openDoc reads a document's body: blocks by the refs office_read gives.
function openDoc (file) {
  const root = parseXml(zipPart(file, 'word/document.xml'))
  const body = kid(root, 'w:body')
  const order = body.kids.filter((k) => k.name === 'w:p' || k.name === 'w:tbl')
  const refs = {}
  let p = 0
  let t = 0
  for (const k of order) refs[k.name === 'w:p' ? 'p' + ++p : 't' + ++t] = k
  return { body, order, refs, sect: kids(body, 'w:sectPr') }
}
const cellOf = (tbl, r, c) => kids(kids(tbl, 'w:tr')[r - 1], 'w:tc')[c - 1]
const runsOf = (p) => all(p, 'w:r').map((r) => ({ text: textOf(r), pr: kid(r, 'w:rPr'), node: r }))
const blockWith = (doc, s) => doc.order.find((k) => textOf(k).includes(s))

// pictures lists a document's pictures by their alternative text.
function pictures (doc) {
  const out = {}
  doc.order.forEach((block, at) => {
    for (const frame of [...all(block, 'wp:inline'), ...all(block, 'wp:anchor')]) {
      const pr = kid(frame, 'wp:docPr')
      const ext = kid(frame, 'wp:extent')
      const inner = all(frame, 'a:xfrm').map((x) => kid(x, 'a:ext'))[0]
      out[pr.attrs.descr] = {
        id: pr.attrs.id, name: pr.attrs.name, at, block, cx: +ext.attrs.cx, cy: +ext.attrs.cy,
        inner: inner ? [+inner.attrs.cx, +inner.attrs.cy] : undefined, rid: all(frame, 'a:blip')[0]?.attrs['r:embed'], crop: has(frame, 'a:srcRect')
      }
    }
  })
  return out
}

// relsOf maps the relationship ids of the main part to their targets.
const relsOf = (file) => Object.fromEntries(kids(parseXml(zipPart(file, 'word/_rels/document.xml.rels')), 'Relationship').map((r) => [r.attrs.Id, r.attrs.Target]))
const partNames = (file) => unzip(fs.readFileSync(file)).map((e) => e.name)

// sectionsOf lists a document's sections in order, each with its page and
// the header and footer in force for it.
function sectionsOf (doc) {
  const inForce = {}
  return [...all(doc.body, 'w:sectPr')].map((s) => {
    for (const r of s.kids.filter((k) => k.name === 'w:headerReference' || k.name === 'w:footerReference')) inForce[r.name.slice(2, 8) + ':' + (r.attrs['w:type'] ?? 'default')] = r.attrs['r:id']
    const sz = kid(s, 'w:pgSz').attrs
    return { node: s, land: +sz['w:w'] > +sz['w:h'], left: +kid(s, 'w:pgMar').attrs['w:left'], header: inForce['header:default'], footer: inForce['footer:default'], own: s.kids.filter((k) => /Reference$/.test(k.name)).map((k) => k.attrs['r:id']) }
  })
}

// quickLook reads a Word file with Apple's Office importer: the HTML
// Quick Look shows for it.
async function quickLook (work, file) {
  const dir = fs.mkdtempSync(path.join(work, 'ql-'))
  await run({}, work, 'qlmanage', ['-p', '-o', dir, file])
  return fs.readFileSync(path.join(dir, path.basename(file) + '.qlpreview', 'Preview.html'), 'utf8')
}

// imports lists the files a module reaches through its relative imports.
function imports (dir, entry, seen = new Set()) {
  if (seen.has(entry)) return seen
  seen.add(entry)
  for (const m of fs.readFileSync(path.join(dir, entry), 'utf8').matchAll(/^import\s[^'"]*['"]\.\/([^'"]+)['"]/gm)) imports(dir, m[1], seen)
  return seen
}

const SP = (n) => ' '.repeat(n)
const num = (ref) => +ref.slice(1)

// ----------------------------------------------------------------- the run

export async function engine (rep) {
  const s = rep.section('引擎：别的插件带着引擎文件来调（编号见 docs/engine-failure-modes.md）')
  const cleanup = new Cleanup()
  try {
    await suite(s, cleanup)
  } finally {
    await cleanup.run()
  }
}

async function suite (s, cleanup) {
  const dshBin = findDsh()
  if (!dshBin) {
    s.step('找到 dsh', new Error('PATH 上没有 dsh，也没设 QUIRE_E2E_DSH'))
    return
  }
  const work = shortTemp(cleanup)
  const d = new Dsh(dshBin, work)
  const lib = path.join(ROOT, 'plugin', 'lib')

  // The probe package: this run's plugin plus the engine files, copied the
  // way a plugin built on the engine copies them at build time.
  const copied = [...imports(lib, 'docx.js')].sort()
  let err = null
  try {
    const stage = path.join(work, 'probe')
    fs.cpSync(path.join(E2E, 'probe'), stage, { recursive: true })
    fs.mkdirSync(path.join(stage, 'lib', 'engine'))
    for (const f of copied) fs.copyFileSync(path.join(lib, f), path.join(stage, 'lib', 'engine', f))
    const got = await d.install('quire-engine', packPlugin(work), packDir(stage, path.join(work, 'probe.tgz')))
    err = check(got.dump.includes('id: quire') && got.dump.includes('@precinct/quire-engine-probe'), 'the profile lacks quire or the probe')
  } catch (e) { err = e }
  if (!s.step('装进真实 dsh：quire 包，加一个带着引擎文件拷贝的探针插件', err, `拷进探针的引擎文件：${copied.join('、')}`)) return

  // The workspace: the tender, the pictures, and copies for the Agent's tools to edit in place.
  const ws = path.join(work, 'ws')
  fs.mkdirSync(ws)
  const at = (name) => path.join(ws, name)
  let M = {}
  err = null
  try {
    await run({}, work, process.execPath, [path.join(E2E, 'gen', 'tender.mjs'), lib, at('tender.docx'), at('tender.json')])
    M = JSON.parse(fs.readFileSync(at('tender.json'), 'utf8'))
    await run({}, work, process.execPath, [path.join(E2E, 'gen', 'edge.mjs'), lib, at('edge.docx')])
    fs.writeFileSync(at('wide.png'), png(2000, 1000, (x, y) => [230 - (x >> 4), 240, 200 + (y >> 5)]))
    fs.writeFileSync(at('tall.png'), png(1440, 3000, (x, y) => [250, 235 - (y >> 5), 200 + (x >> 6)]))
    fs.writeFileSync(at('small.png'), png(400, 300, (x) => [90 + (x >> 2), 160, 220]))
    fs.copyFileSync(path.join(E2E, 'gen', 'photo.jpg'), at('photo.jpg'))
    for (const f of ['agent', 'agent-many', 'agent-del', 'agent-md']) fs.copyFileSync(at('tender.docx'), at(f + '.docx'))
  } catch (e) { err = e }
  if (!s.step('准备工作区：一份手写 WordprocessingML 的招标文件（5 节、样式带的多级编号、格子里的列表、符号字体、内容控件、嵌套表、填空线、书签、图片），四张图', err, `${Object.keys(M).length} 个有名字的块`)) return
  const tender = fs.readFileSync(at('tender.docx'))
  const call = (name, input) => ({ name, input })
  const batches = []
  // eng queues a list of engine calls as one tool call; each call has a name its result is found by.
  const eng = (calls) => { batches.push(Object.keys(calls)); return call('engine_call', { dir: ws, calls: Object.values(calls) }) }
  const ui = (file, save, ops) => ({ fn: 'editDocxUi', file, save, ops })
  const ag = (file, save, ops) => ({ fn: 'editDocx', file, save, ops })
  const model = (file, dump) => ({ fn: 'docxUiModel', file, dump, opts: { full: true } })
  const out = {}
  // turn runs a script and files the results of engine calls under their names.
  const turn = async (name, script, session) => {
    const m = await startModel(cleanup, script)
    const t = await d.turn('quire-engine', ws, m, name, session)
    const res = m.results
    let e = t.err
    if (!e && res.length < script.length) e = new Error(`只有 ${res.length} 个工具结果；dsh stderr：${tail(t.stderr, 8)}`)
    if (e) console.error('dsh stderr: ' + tail(t.stderr, 40))
    let b = 0
    script.forEach((c, i) => {
      if (c.name !== 'engine_call' || !res[i]) return
      let list = []
      try { list = JSON.parse(res[i].text).results } catch {}
      batches[b++].forEach((key, k) => { out[key] = list[k] ?? { error: `no result: ${clip(res[i].text, 200)}` } })
    })
    batches.length = 0
    return { res, err: e, tools: m.tools }
  }
  const T = (id, name, fn) => {
    let detail = ''
    let e = null
    try { detail = fn() ?? '' } catch (x) { e = x instanceof Error ? x : new Error(String(x)) }
    s.step(`${id}　${name}`, e, detail)
  }
  const must = (cond, message) => { if (!cond) throw new Error(message) }
  const same = (a, b, what) => must(a === b, `${what}：是 ${JSON.stringify(a)}，应为 ${JSON.stringify(b)}`)
  const failed = (key, ...parts) => {
    const r = out[key]
    must(r?.error && parts.every((p) => r.error.includes(p)), `应当报错并含 ${JSON.stringify(parts)}，实际：${JSON.stringify(r)}`)
    must(!fs.existsSync(at(key + '.docx')), '报了错却写出了文件')
    return r.error
  }
  const done = (key) => { must(out[key]?.ok !== undefined, `${key} 没有成功：${JSON.stringify(out[key])}`); return openDoc(at(key + '.docx')) }

  // ------------------------------------------------------- turn 1: reading
  const t1 = await turn('读这份招标文件', [
    call('office_read', { file_path: 'tender.docx' }),
    eng({
      'read-default': { fn: 'readDocx', file: 'tender.docx', dump: 'read-default.txt' },
      'read-full': { fn: 'readDocx', file: 'tender.docx', dump: 'read-full.txt', opts: { full: true } },
      'model-default': { fn: 'docxUiModel', file: 'tender.docx', dump: 'model-default.json' },
      'model-full': model('tender.docx', 'model-full.json'),
      symbols: { fn: 'symbolChar', codes: [['Wingdings', 0xAB], ['Wingdings', 0xF0A8], ['Wingdings 2', 0x52], ['Wingdings 3', 0x70], ['Symbol', 0xB7], ['Monotype Sorts', 0x48], ['宋体', 0xF0AB]] }
    })
  ], 'engine-read')
  if (!s.step('第一回合：假模型调 office_read，再让探针用引擎读同一份文件（默认和全读各一次）', t1.err, `模型看到的工具：${quireTools(t1.tools).length} 个 quire 工具，加 engine_call`)) return

  const golden = (name) => fs.readFileSync(path.join(E2E, 'gen', 'golden', name), 'utf8')
  const MF = JSON.parse(fs.readFileSync(at('model-full.json'), 'utf8'))
  const blk = (name) => MF.blocks.find((b) => b.ref === M[name])
  const label = (name) => blk(name).label
  const readFull = fs.readFileSync(at('read-full.txt'), 'utf8')
  const orig = openDoc(at('tender.docx'))

  T('K1', 'office_read 读出的文字和改动前的引擎逐字相同', () => {
    const body = t1.res[0].text.slice(t1.res[0].text.indexOf('\n') + 1)
    same(body, golden('tender-read.txt'), 'office_read 的输出')
    same(fs.readFileSync(at('read-default.txt'), 'utf8'), golden('tender-read.txt'), 'readDocx 的默认输出')
    return `${body.length} 个字符，和 e2e/gen/golden/tender-read.txt 相同`
  })
  T('K2', 'docxUiModel 的默认模型和改动前的引擎逐字相同，图片仍整张内嵌', () => {
    const m = JSON.parse(fs.readFileSync(at('model-default.json'), 'utf8'))
    same(plainModel(m), golden('tender-model.json'), '默认模型')
    const uri = 'data:image/png;base64,' + unzip(tender).find((e) => e.name === 'word/media/image1.png').data().toString('base64')
    const srcs = m.blocks.flatMap((b) => b.runs ?? []).filter((r) => r.t === 'img').map((r) => r.src)
    must(srcs.length === 3 && srcs.every((x) => x === uri), '图片的 src 不是文件里那张图的 data URI')
    must(!('bookmarks' in m) && m.blocks.every((b) => !('segs' in b) && !('label' in b)), '默认模型里出现了全读才有的字段')
    return '和 e2e/gen/golden/tender-model.json 相同'
  })
  T('K4', '探针只带了 docx.js 顺着 import 走得到的文件，没有编辑器、宿主和工具注册', () => {
    same(copied.join(','), 'docx.js,image.js,listnum.js,md.js,pkg.js,symbol.js,xml.js,zip.js', '拷贝的文件')
    must(t1.tools.includes('engine_call'), '模型没有看到 engine_call')
    return copied.join('、')
  })

  T('N1', '标题样式带的多级编号', () => {
    const got = ['ch1', 'h11', 'h12', 'ch2', 'h21', 'h211', 'h212', 'ch3', 'ch4'].map(label).join(' ')
    same(got, '第一章 1.1 1.2 第二章 2.1 （一） （二） 第三章 第四章', '各级标题的编号')
    return got
  })
  T('N2', '上一级前进后，下一级从头数', () => { same(label('h21'), '2.1', '「第二章」下第一个二级标题') })
  T('N3', '要求全用阿拉伯数字的级别（w:isLgl）不写成「一.1」', () => { same(label('h11'), '1.1', '二级标题') })
  T('N4', '共用一套定义的列表：没说重新开始的接着数，说了的从头数', () => {
    same([label('soft1'), label('soft2'), label('soft3')].join(' '), '7) 1) 2)', '第二、第三个列表')
  })
  const reqCell = (r) => MF.blocks.find((b) => b.ref === M.tReq).rows[r - 1][2].paras
  T('N5', '正文和表格格子共用一套计数', () => {
    same([label('req1'), label('req2'), ...reqCell(2).slice(0, 2).map((p) => p.label), label('req6')].join(' '), '1) 2) 3) 4) 6)', '正文、格子、正文')
  })
  T('N6', '格子里的项目符号', () => { same(reqCell(2).slice(2).map((p) => p.label + p.text).join(' '), '●原厂质保 □提供彩页', '格子里的后两段') })
  T('N7', '编号写在段落样式里、段落自己没有 numPr', () => {
    must(!has(orig.refs[M.ch2], 'w:numPr'), '夹具里这个标题自己带了 numPr')
    same(label('ch2'), '第二章', '标题的编号')
  })
  T('N8', 'numId 为 0 的段落没有编号', () => {
    must(blk('plain2').label === undefined && blk('plain2').heading === 2, `label = ${blk('plain2').label}`)
    same(label('cn9'), '九、', '它后面的列表不受影响')
  })
  T('N9', '汉字数字过十', () => {
    const run3 = (name) => [0, 1, 2].map((k) => MF.blocks[MF.blocks.indexOf(blk(name)) + k].label).join(' ')
    same(run3('cn9') + ' / ' + run3('cn19'), '九、 十、 十一、 / 十九、 二十、 二十一、', '两个汉字编号的列表')
  })
  T('N10', '不认识的编号格式按阿拉伯数字给出', () => { same(label('odd1') + ' ' + label('odd2'), '1. 2.', '格式写成 bogusFormat 的列表') })
  T('N11', '格子里被内容控件包住的段落读得出', () => {
    same(reqCell(3)[0].text, '控件里的要求：容量不少于 100TB', '格子的第一段')
    must(readFull.includes('控件里的要求：容量不少于 100TB') && !golden('tender-read.txt').includes('控件里的要求'), '全读的文字里没有，或者默认输出里本来就有')
  })
  T('N12', '分节符：方向，下一节怎么开始', () => {
    same(JSON.stringify([blk('H1').sect, blk('H3').sect].map((x) => [x.orient, x.width, x.left, x.next])), '[["portrait",11906,1800,"nextPage"],["landscape",16838,1134,"nextPage"]]', '第一节和第三节的末尾')
    must(blk('intro').sect === undefined && /\[p\d+\] {2}\[section break: the section above is landscape, 29\.7×21\.0 cm; the next begins on a new page\]/.test(readFull), 'readDocx 的全读结果里没有横向那一节的分节符')
  })
  T('N13', '段前分页：写在段落上的和写在样式里的', () => {
    must(blk('pbb1').pageBreakBefore === true && blk('form1').pageBreakBefore === true && blk('intro').pageBreakBefore === undefined, '三段的 pageBreakBefore 不对')
    must(readFull.includes(`[${M.form1}] [page break before] {表单标题} 一、投标函`), 'readDocx 的全读结果里没标出')
  })
  T('N14', '嵌套表里的段落只数一遍', () => {
    const nested = reqCell(3)[1].table
    same(nested[0][0].paras[0].label + ' ' + label('req6'), '5) 6)', '嵌套表里的一段和表格后面的一段')
    same(reqCell(3).map((p) => (p.table ? 'table' : 'n' + p.n)).join(' '), 'n1 table n2', '格子里的东西')
  })
  T('N16', '编号和正文分开给', () => {
    same(JSON.stringify([blk('ch1').label, blk('ch1').text]), '["第一章","总则"]', '标题')
    must(readFull.includes(`[${M.ch1}] # 第一章 总则`) && readFull.includes('| 3) CPU 不少于 28 核<br>4) 内存不少于 512GB<br>● 原厂质保<br>□ 提供彩页 |'), 'readDocx 的全读结果')
  })
  T('N17', '列表定义指向另一套定义（numStyleLink）', () => { same(label('link1'), '(1)', '这一段的编号') })
  T('N18', '被内容控件包住的表格行也计数；行号够不着它，读的时候说明有几行', () => {
    const t = MF.blocks.find((b) => b.ref === M.tCtl)
    same([t.rows[0][0].paras[0].label, label('ctlAfter'), t.rows.length, t.rowsInControls].join(' '), '1） 3） 1 1', '控件外的一行、表格后面的一段、列出的行数、控件里的行数')
    must(readFull.includes(`[${M.tCtl}] table 1 rows × 2 columns (and 1 more row(s) inside content controls, which row numbers do not reach)`) && MF.blocks.find((b) => b.ref === M.tReq).rowsInControls === 0, 'readDocx 的全读结果没说明')
  })

  T('S1', '插入的符号（Wingdings F0AB）', () => { same(blk('sym1').text, '★带星号的核心参数', '这一段') })
  T('S2', '方框、对勾、带勾的方框', () => { same(blk('sym2').text, '□是 √否 ☑适用', '这一段') })
  T('S3', '直接打出来的私用区字符', () => { must(blk('sym3').text.startsWith('★私用区里的星；'), blk('sym3').text) })
  T('S4', '键盘打的字符配符号字体', () => { must(blk('sym3').text.endsWith('★重要键盘打出来的星'), blk('sym3').text) })
  T('S5', '列表的项目符号', () => { same([label('dot'), ...reqCell(2).slice(2).map((p) => p.label)].join(' '), '• ● □', 'Symbol 和 Wingdings 的项目符号') })
  T('S6', '认不出字体的私用区字符读成 ★', () => { same(blk('sym6').text, '★认不出字体的私用区字符', '这一段') })
  T('S7', '符号字体的 run 里的汉字原样', () => { must(blk('sym3').text.includes('★重要'), blk('sym3').text) })
  T('S8', '别的符号字体：▲、※、☑', () => { same(blk('sym8').text, '▲三角；※参考号；☑打勾的框', '这一段') })
  T('S9', '表格格子里的符号', () => { same(reqCell(3)[2].text, '★核心指标', '格子的最后一段') })
  T('S10', '电话这类图形不读成 ★；字符表可以单独调', () => {
    must(!blk('sym10').text.startsWith('★') && blk('sym10').text.endsWith('电话：010-12345678'), blk('sym10').text)
    same(out.symbols.ok, '★|□|☑|▲|•|★|', 'symbolChar 的结果')
    return `电话读成 ${blk('sym10').text[0]}${blk('sym10').text[1]}`
  })
  T('B6', '列出原有的书签：标题上的、跨段的、表格格子里的', () => {
    same(JSON.stringify(MF.bookmarks), JSON.stringify([{ name: '_Toc000000001', from: M.ch1, to: M.ch1 }, { name: '跨段书签', from: M.req2, to: M.blankA }, { name: '_cell_mark', from: M.tDev, to: M.tDev }]), '书签')
    must(readFull.endsWith(`Bookmarks:\n- _Toc000000001: ${M.ch1}\n- 跨段书签: ${M.req2}–${M.blankA}\n- _cell_mark: ${M.tDev}`), 'readDocx 的全读结果末尾')
  })

  // Quick Look's importer counts lists on its own. It knows neither w:isLgl
  // nor a list that starts over, and draws the Wingdings box as ◻.
  const mac = process.platform === 'darwin' && !!which('qlmanage')
  if (mac) {
    const html = await quickLook(work, at('tender.docx')).catch((e) => e)
    T('N1–N17', 'Quick Look（Apple 的 Office 读取器）自己算出的自动编号和引擎一致', () => {
      if (html instanceof Error) throw html
      const mine = new Map()
      const take = (paras) => { for (const p of paras) { if (p.table) p.table.forEach((row) => row.forEach((c) => take(c.paras))); else if (p.label) mine.set(p.text, p.label) } }
      for (const b of MF.blocks) { if (b.kind === 'p') take([b]); else b.rows.forEach((r) => r.forEach((c) => take(c.paras))) }
      const theirs = []
      for (const m of html.replace(/<style[\s\S]*?<\/style>/g, '').matchAll(/<div class="s\d+">([\s\S]*?)<\/div>/g)) {
        const spans = [...m[1].matchAll(/<span[^>]*>([\s\S]*?)<\/span>/g)].map((x) => decode(x[1]))
        if (spans.length >= 2 && spans[0].endsWith(' ')) theirs.push([spans.slice(1).join(''), spans[0].trim().replace('◻', '□')])
      }
      const apple = { 项目概况: '一.1', 投标人资格: '一.2', 技术要求: '二.1', '支持国产操作系统。': '8)', '支持国产数据库。': '9)', 表格后面接着数: '2）' }
      const differ = theirs.filter(([text, l]) => mine.get(text) !== l && apple[text] !== l)
      must(theirs.length === mine.size && !differ.length, `Quick Look 给出 ${theirs.length} 个编号，引擎 ${mine.size} 个；不一致的：${JSON.stringify(differ)}`)
      return `${theirs.length} 个带编号的段落逐个相同，正文、格子和嵌套表连着数这一点也一致；只在 Quick Look 不认的三处不同：w:isLgl（它写「一.1」）、列表重新开始（它接着数成「8)」）、内容控件里的表格行（它整行不读，后面少数一个）`
    })
  }

  // ------------------------------------------------------- turn 2: editing
  const B = { A: M.blankA, B: M.blankB, C: M.blankC, D: M.blankD, E: M.blankE }
  const dAt = blk('blankD').segs.find((g) => g.u && g.text === SP(6))?.at
  const table3 = '| 甲 | 乙 |\n| --- | --- |\n| 1 | 2 |'
  const t2 = await turn('照着改', [
    call('docx_create', { file_path: 'plain.docx', markdown: '# 普通文档\n\n一段正文。\n' }),
    call('docx_edit', { file_path: 'agent.docx', edits: [{ op: 'replace', within: B.B, find: SP(8), nth: 2, replace: '010-88886666' }, { op: 'cell', table: M.tDev, row: 2, col: 4, text: '纯文字' }] }),
    // block, table, row and col are fields docx_edit declares for other ops: with a replace they change nothing.
    call('docx_edit', { file_path: 'agent-many.docx', edits: [{ op: 'replace', find: SP(8), replace: 'x', block: B.B, table: M.tF, row: 1, col: 2 }] }),
    call('docx_edit', { file_path: 'agent-del.docx', edits: [{ op: 'delete', blocks: [M.H1] }] }),
    call('docx_edit', { file_path: 'agent-md.docx', edits: [{ op: 'insert', after: M.capA, markdown: '![宽图](wide.png)' }] }),
    eng({
      'r-nth': ui('tender.docx', 'r-nth.docx', [{ op: 'replace', within: B.B, find: SP(8), nth: 2, replace: '010-88886666' }]),
      'r-split': ui('tender.docx', 'r-split.docx', [{ op: 'replace', within: B.C, find: SP(10), replace: '张三' }]),
      'r-at': ui('tender.docx', 'r-at.docx', [{ op: 'replace', within: B.D, at: dAt, find: SP(6), replace: '2026' }]),
      'r-at-bad': ui('tender.docx', 'r-at-bad.docx', [{ op: 'replace', within: B.D, at: 1, find: SP(6), replace: 'x' }]),
      'r-fmt': ui('tender.docx', 'r-fmt.docx', [{ op: 'replace', within: B.A, find: SP(10), replace: '【待填：投标人名称】', format: { highlight: 'yellow', b: true } }]),
      'r-unfmt': ui('tender.docx', 'r-unfmt.docx', [{ op: 'replace', within: B.E, find: '【待填：统一社会信用代码】', replace: '91330000MA2XXXXX0A', format: { highlight: null } }]),
      'r-cell': ui('tender.docx', 'r-cell.docx', [{ op: 'replace', within: { table: M.tF, row: 1, col: 2 }, find: SP(8), replace: '李四' }]),
      'r-many': ui('tender.docx', 'r-many.docx', [{ op: 'replace', within: B.B, find: SP(8), replace: 'x' }]),
      'r-none': ui('tender.docx', 'r-none.docx', [{ op: 'replace', within: B.A, find: '没有这段字', replace: 'x' }]),
      'r-xml': ui('tender.docx', 'r-xml.docx', [{ op: 'replace', within: B.A, find: SP(10), replace: 'A<B&C' }]),
      'x-odd': ui('tender.docx', 'x-odd.docx', [
        { op: 'replace', within: B.A, find: SP(10), replace: ODD },
        { op: 'picture', after: M.capA, src: 'small.png', alt: `图${ODD}` }
      ]),
      'x-pair': ui('tender.docx', 'x-pair.docx', [
        { op: 'replace', within: B.A, find: SP(10), replace: 'a\u{1F600}b\u{1F600}c' },
        { op: 'track', on: true },
        { op: 'para', block: B.A, runs: [{ t: 'text', text: '投标人名称：a\u{1F601}b\u{1FA00}c（盖章）' }] }
      ]),
      'r-paras': ui('tender.docx', 'r-paras.docx', [
        { op: 'cell', table: M.tDev, row: 2, col: 4, paras: ['第一段：满足', [{ text: '★', b: true }, { text: '第二段带标记' }], [{ text: '【待确认】', highlight: 'yellow' }]] },
        { op: 'cell', table: M.tDev, row: 3, col: 4, paras: ['空格子里写的字'] }
      ]),
      'r-agent': ag('tender.docx', 'r-agent.docx', [{ op: 'replace', within: B.A, find: SP(10), replace: '某某公司' }, { op: 'cell', table: M.tDev, row: 2, col: 4, paras: ['甲'] }]),
      'r-mark': ui('tender.docx', 'r-mark.docx', [{ op: 'cell', table: M.tDev, row: 2, col: 2, paras: [[{ text: '★', b: true }, { text: '服务器（两台）' }], '第二段'] }]),
      'r-again': ui('r-mark.docx', 'r-again.docx', [{ op: 'cell', table: M.tDev, row: 2, col: 2, paras: ['再写一次'] }, { op: 'cell', table: M.tDev, row: 1, col: 1, paras: ['表头格'] }]),
      'r-symbol': ui('tender.docx', 'r-symbol.docx', [{ op: 'cell', table: M.tG, row: 2, col: 5, paras: ['ABC 123 满足'] }]),
      'r-ctl': ui('tender.docx', 'r-ctl.docx', [{ op: 'cell', table: M.tDev, row: 3, col: 6, paras: ['新的说明'] }]),
      'r-tab': ui('tender.docx', 'r-tab.docx', [{ op: 'replace', within: M.blankT, find: SP(8), replace: '【待填：户名】', format: { highlight: 'yellow' } }]),
      // edge.docx p3: one run holding <w:t>ab</w:t><w:t>cd</w:t><w:tab/><w:t>ef</w:t>.
      'r-tab2': ui('edge.docx', 'r-tab2.docx', [{ op: 'replace', within: 'p3', find: 'abcd', replace: '【已填】', format: { highlight: 'yellow' } }]),
      'r-tab3': ui('edge.docx', 'r-tab3.docx', [{ op: 'replace', within: 'p9', find: 'ghij', replace: '【也填了】', format: { highlight: 'yellow' } }]),
      'k-image': ui('tender.docx', 'k-image.docx', [{ op: 'image', after: M.capA, src: 'wide.png', alt: '老写法' }]),
      'k-row': ui('tender.docx', 'k-row.docx', [{ op: 'row', table: M.tG, row: 2, action: 'below' }]),
      'k-delete': ui('tender.docx', 'k-delete.docx', [{ op: 'delete', blocks: [M.picA, M.picA2, M.grp] }])
    }),
    eng({
      'b-new': ui('tender.docx', 'b-new.docx', [{ op: 'bookmark', name: '_Mun_ch3', from: M.ch3, to: B.E }, { op: 'bookmark', name: '表格范围', from: M.tF, to: M.tF }]),
      'b-new-model': model('b-new.docx', 'b-new.json'),
      'b-grow': ui('b-new.docx', 'b-grow.docx', [{ op: 'insert', after: B.A, runs: [{ t: 'text', text: '范围里新加的一段' }] }]),
      'b-grow-model': model('b-grow.docx', 'b-grow.json'),
      'b-digit': ui('tender.docx', 'b-digit.docx', [{ op: 'bookmark', name: '1abc', from: M.ch3 }]),
      'b-space': ui('tender.docx', 'b-space.docx', [{ op: 'bookmark', name: 'a b', from: M.ch3 }]),
      'b-long': ui('tender.docx', 'b-long.docx', [{ op: 'bookmark', name: 'x'.repeat(41), from: M.ch3 }]),
      'b-twice': ui('tender.docx', 'b-twice.docx', [{ op: 'bookmark', name: '_cell_mark', from: M.ch3 }]),
      'b-move': ui('tender.docx', 'b-move.docx', [{ op: 'bookmark', name: '_cell_mark', from: M.form1, to: B.A, move: true }]),
      'b-back': ui('tender.docx', 'b-back.docx', [{ op: 'bookmark', name: 'ok', from: B.E, to: M.ch3 }])
    }),
    call('docx_edit', { file_path: 'b-new.docx', edits: [{ op: 'replace', block: M.ch3, find: '投标文件格式', replace: '投标文件格式（已定位）' }] }),
    eng({
      'd-main': ui('tender.docx', 'd-main.docx', [{ op: 'delete', from: M.title, to: M.H1 }, { op: 'delete', from: M.ch4, to: M.annexLast }]),
      'd-agent': ag('tender.docx', 'd-agent.docx', [{ op: 'delete', from: M.title, to: M.H1 }, { op: 'delete', from: M.ch4, to: M.annexLast }]),
      'd-table': ui('tender.docx', 'd-table.docx', [{ op: 'delete', from: M.pD, to: M.devTitle }]),
      'd-para': ui('tender.docx', 'd-para.docx', [{ op: 'delete', from: M.H2, to: M.devTitle }]),
      'd-back': ui('tender.docx', 'd-back.docx', [{ op: 'delete', from: M.ch4, to: M.title }]),
      'd-none': ui('tender.docx', 'd-none.docx', [{ op: 'delete', from: 'p999', to: M.title }]),
      'd-all': ui('tender.docx', 'd-all.docx', [{ op: 'delete', from: M.title, to: M.annexLast }]),
      // The old delete leaves the last section without a block; the range that follows does not touch it.
      'd-empty0': ag('tender.docx', 'd-empty0.docx', [{ op: 'delete', blocks: [M.annex1, M.annexLast] }]),
      'd-empty': ui('d-empty0.docx', 'd-empty.docx', [{ op: 'delete', from: M.con1 }]),
      // edge.docx: a bookmark around table t1 sits beside it, not in it; one more spans p1 to t1, one is on p1 alone.
      'd-tbm0': ui('edge.docx', 'd-tbm0.docx', [{ op: 'bookmark', name: '表格', from: 't1' }, { op: 'bookmark', name: '跨到表格', from: 'p1', to: 't1' }, { op: 'bookmark', name: '前一段', from: 'p1' }]),
      'd-tbm': ui('d-tbm0.docx', 'd-tbm.docx', [{ op: 'delete', from: 't1' }]),
      'd-tbm-model': model('d-tbm.docx', 'd-tbm.json'),
      'edge-model': model('edge.docx', 'edge-model.json'),
      't-style': ag('tender.docx', 't-style.docx', [
        { op: 'insert', after: M.pD, markdown: table3, tableStyle: 'Table Grid' },
        { op: 'append', markdown: table3.replace('甲', '丙'), tableStyle: 'a5' },
        { op: 'append', markdown: table3.replace('甲', '戊') }
      ]),
      't-none': ag('tender.docx', 't-none.docx', [{ op: 'append', markdown: table3, tableStyle: '没有的样式' }]),
      't-ui': ui('tender.docx', 't-ui.docx', [{ op: 'table', after: M.pD, rows: 2, cols: 3, style: 'Table Grid' }]),
      'w-row': ui('tender.docx', 'w-row.docx', [{ op: 'row', table: M.tG, row: 2, action: 'below', keepFont: true }]),
      'w-write': ui('w-row.docx', 'w-write.docx', [{ op: 'cell', table: M.tG, row: 3, col: 2, text: '超融合一体机' }, { op: 'cell', table: M.tG, row: 3, col: 3, paras: [[{ text: '某品牌' }]] }])
    }),
    eng({
      'p-fit': ui('tender.docx', 'p-fit.docx', [
        { op: 'picture', after: M.tDev, src: 'wide.png', alt: '图 01-1', caption: '图 01-1 横向一节里的宽图' },
        { op: 'picture', after: M.goodsTitle, src: 'wide.png', alt: '图 01-2', caption: ['图 01-2 纵向一节里的宽图', '来源：https://example.com/a，2026-11-28'] },
        { op: 'picture', after: M.proofTitle, src: 'tall.png', alt: '图 01-3', caption: '图 01-3 整页截图' },
        { op: 'picture', after: M.capA, src: 'small.png', alt: '图 01-4', cm: 6 },
        { op: 'picture', after: M.picA2, src: 'small.png', alt: '图 01-5', cm: 40 },
        { op: 'picture', after: M.H3, src: 'wide.png', alt: '图 01-6' },
        { op: 'picture', src: 'wide.png', alt: '图 01-7' }
      ]),
      'p-agent': ag('tender.docx', 'p-agent.docx', [{ op: 'picture', after: M.tDev, src: 'wide.png', alt: '图 01-1', caption: '图 01-1 横向一节里的宽图' }]),
      'p-fit-model': model('p-fit.docx', 'p-fit.json'),
      'p-plain': ui('plain.docx', 'p-plain.docx', [{ op: 'picture', after: 'p2', src: 'small.png', alt: '普通文档里的图', caption: '图题' }]),
      'p-cell': ui('tender.docx', 'p-cell.docx', [{ op: 'picture', table: M.tDev, row: 2, col: 6, src: 'small.png' }]),
      'p-twins': ui('tender.docx', 'p-twins.docx', [{ op: 'picture', after: M.capA, src: 'small.png', alt: '原图A' }, { op: 'picture_replace', name: '原图A', src: 'photo.jpg' }]),
      'p-nobody': ui('tender.docx', 'p-nobody.docx', [{ op: 'picture_replace', name: '没有这张图', src: 'photo.jpg' }]),
      'p-group': ui('tender.docx', 'p-group.docx', [{ op: 'picture_replace', name: '组合 5', src: 'photo.jpg' }])
    })
  ], 'engine-edit')
  if (!s.step('第二回合：假模型用 docx_edit 走限定替换，再让探针做替换、整格写入、书签、删范围、插表格、复制行、插图', t2.err, `${Object.keys(out).length} 次引擎调用`)) return
  const r2 = t2.res

  T('K5', '不带新字段、不用新操作时，Agent 的工具和编辑器的操作都和以前一样', () => {
    must(r2[2].isError && r2[2].text.includes('occurs') && r2[2].text.includes('all: true') && fs.readFileSync(at('agent-many.docx')).equals(tender), `replace 带着 block、table、row、col 应当照旧不限定：${clip(r2[2].text, 200)}`)
    const a = openDoc(at('agent.docx'))
    const c = cellOf(a.refs[M.tDev], 2, 4)
    must(textOf(c) === '纯文字' && !has(c, 'w:tbl'), 'cell 带 text 不再是原来的纯文字写法')
    const del = openDoc(at('agent-del.docx'))
    must(del.order.length === orig.order.length && all(del.body, 'w:sectPr').length === 5, 'delete 带 blocks 遇到分节符不再只清内容')
    same(pictures(openDoc(at('agent-md.docx')))['宽图'].cx, 5760000, 'Markdown 里的宽图的宽')
    const old = pictures(done('k-image'))['老写法']
    same(old.cx + ' ' + xmlOf(kid(old.block, 'w:pPr')), '5760000 <w:pPr><w:jc w:val="center"></w:jc></w:pPr>', '编辑器的 image 操作插的宽图：宽，和段落属性')
    const row = kids(done('k-row').refs[M.tG], 'w:tr')[2]
    must(kids(done('k-row').refs[M.tG], 'w:tr').length === 4 && !has(row, 'w:rFonts') && !has(row, 'w:pPr'), '编辑器的 row 操作复制出的行带上了字体')
    done('k-delete')
    must(relsOf(at('k-delete.docx')).rId8 === 'media/image1.png' && partNames(at('k-delete.docx')).length === partNames(at('tender.docx')).length, 'delete 带 blocks 删掉带图的段落之后清了图片')
    return 'replace 带着 docx_edit 参数表里的 block、table、row、col 照旧在全文里找，遇到多处照旧报错；cell 的 text 照旧压成纯文字；delete 的 blocks 照旧留着分节符、不清图片；Markdown 的图和编辑器的 image 照旧 16 厘米；row 照旧不记字体'
  })
  T('R1', '限定在一块里，别的块一个字不变；同样的限定经 docx_edit 也生效', () => {
    const doc = done('r-nth')
    const changed = doc.order.filter((k, i) => xmlOf(k) !== xmlOf(orig.order[i]))
    must(changed.length === 1 && changed[0] === doc.refs[B.B], `变了 ${changed.length} 块`)
    must(!r2[1].isError && xmlOf(openDoc(at('agent.docx')).refs[B.B]) === xmlOf(doc.refs[B.B]), `docx_edit 的结果不同：${clip(r2[1].text, 200)}`)
    return '只有这一段变了；docx_edit 带 block 和 nth 得到同样的段落'
  })
  T('R3', '第 2 处：三处相同的空白只换中间一处', () => {
    same(JSON.stringify(runsOf(done('r-nth').refs[B.B]).map((r) => r.text)), JSON.stringify(['地址：', SP(8), '  电话：', '010-88886666', '  传真：', SP(8)]), '这一段的各个 run')
  })
  let underline
  if (which('textutil')) underline = await run({}, ws, 'textutil', ['-convert', 'html', '-stdout', 'r-nth.docx']).catch((e) => e)
  T('R5', '只替换空白，下划线还在', () => {
    must(has(runsOf(done('r-nth').refs[B.B])[3].pr, 'w:u'), '值所在的 run 没有 w:u')
    if (underline === undefined) return 'XML 里有 w:u（本机没有 textutil）'
    if (underline instanceof Error) throw underline
    const cls = [...underline.matchAll(/span\.(s\d+) \{[^}]*text-decoration: underline/g)].map((m) => m[1])
    must(cls.some((c) => underline.includes(`<span class="${c}">010-88886666</span>`)), 'textutil 转出的 HTML 里，值不在带下划线的 span 里')
    return 'textutil 读到的值带下划线'
  })
  T('R6', '被拆成三个 run 的空白整段吃掉', () => {
    const rs = runsOf(done('r-split').refs[B.C])
    same(JSON.stringify(rs.map((r) => r.text)), JSON.stringify(['法定代表人：', '张三', '（签字）']), '各个 run')
    must(has(rs[1].pr, 'w:u'), '值没有下划线')
  })
  T('R7 N15', '空白前紧挨着普通空格：用读到的 at 换，普通空格原样', () => {
    same(dAt, 5, '全读给出的偏移')
    const rs = runsOf(done('r-at').refs[B.D])
    same(JSON.stringify(rs.map((r) => [r.text, has(r.pr ?? { kids: [] }, 'w:u')])), JSON.stringify([['日期：  ', false], ['2026', true], ['年', false]]), '各个 run 和有没有下划线')
  })
  T('R4', 'at 指的位置上不是 find', () => failed('r-at-bad', 'offset 1', 'read the document again'))
  T('R8', '加高亮和加粗只落在新文字上', () => {
    const rs = runsOf(done('r-fmt').refs[B.A])
    const was = runsOf(orig.refs[B.A])
    same(JSON.stringify(rs.map((r) => r.text)), JSON.stringify(['投标人名称：', '【待填：投标人名称】', '（盖章）']), '各个 run')
    must(val(rs[1].pr, 'w:highlight') === 'yellow' && has(rs[1].pr, 'w:b') && has(rs[1].pr, 'w:u'), '新文字的 run 没有高亮、加粗或下划线')
    must(xmlOf(rs[0].node) === xmlOf(was[0].node) && xmlOf(rs[2].node) === xmlOf(was[2].node), '前后的 run 变了')
  })
  T('R9', '去高亮：下划线和字体还在', () => {
    const r = runsOf(done('r-unfmt').refs[B.E])[1]
    must(r.text === '91330000MA2XXXXX0A' && !has(r.pr, 'w:highlight') && has(r.pr, 'w:u') && kid(r.pr, 'w:rFonts').attrs['w:eastAsia'] === '仿宋', xmlOf(r.node))
  })
  T('R2', '限定在一格里，别的格和别的块不变', () => {
    const doc = done('r-cell')
    const t = doc.refs[M.tF]
    const r = runsOf(cellOf(t, 1, 2))[0]
    must(r.text === '李四' && has(r.pr, 'w:u'), xmlOf(r.node))
    for (const [row, col] of [[1, 1], [1, 3], [1, 4], [2, 1], [2, 2]]) must(xmlOf(cellOf(t, row, col)) === xmlOf(cellOf(orig.refs[M.tF], row, col)), `第 ${row} 行第 ${col} 格变了`)
    must(doc.order.every((k, i) => k === t || xmlOf(k) === xmlOf(orig.order[i])), '别的块变了')
  })
  T('R10', '范围里有几处、又没说第几处', () => failed('r-many', 'occurs 3 times', 'nth'))
  T('R11', '范围里没有这段文字', () => failed('r-none', 'was not found'))
  let escaped
  if (which('textutil')) escaped = await run({}, ws, 'textutil', ['-convert', 'txt', '-stdout', 'r-xml.docx']).catch((e) => e)
  T('R12', '新文字里的 < 和 & 转义了', () => {
    same(textOf(done('r-xml').refs[B.A]), '投标人名称：A<B&C（盖章）', '这一段的文字')
    if (escaped instanceof Error) throw escaped
    must(escaped === undefined || escaped.includes('投标人名称：A<B&C（盖章）'), 'textutil 读回的不同')
  })
  // Characters a part cannot hold (section 8 of the list): the file written
  // from ODD is checked part by part, by this run's reader and by textutil.
  let oddParts = { bad: ['没有写出 x-odd.docx'], parts: 0, lint: false }
  let oddRead
  if (fs.existsSync(at('x-odd.docx'))) {
    oddParts = await badXml(at('x-odd.docx'), work).catch((e) => ({ bad: [e.message], parts: 0, lint: false }))
    if (which('textutil')) oddRead = await run({}, ws, 'textutil', ['-convert', 'txt', '-stdout', 'x-odd.docx']).catch((e) => e)
  }
  const oddText = () => textOf(done('x-odd').refs[B.A])
  T('X1', '新文字里 XML 放不进去的字符不进文件，其余的字都在', () => {
    must(!oddParts.bad.length, oddParts.bad.join('；'))
    must(oddText().startsWith('投标人名称：甲乙丙') && oddText().includes('戊己庚辛'), `这一段的文字：${JSON.stringify(oddText())}`)
    if (oddRead instanceof Error) throw oddRead
    must(oddRead === undefined || oddRead.includes(`投标人名称：${EVEN}（盖章）`), `textutil 读回的不同：${JSON.stringify(clip(String(oddRead), 300))}`)
    return `${oddParts.parts} 个部件` + (oddParts.lint ? '，xmllint（libxml2）逐个读过' : '；本机没有 xmllint，只查了字符')
  })
  T('X2', '属性里的同样处理：图的替代文字', () => {
    const alts = Object.keys(pictures(done('x-odd'))).filter((a) => a.startsWith('图甲'))
    same(JSON.stringify(alts), JSON.stringify([`图${EVEN}`]), '替代文字')
  })
  T('X3', '私用区的字、基本平面之外的字和 U+FFFD 没有被一起去掉', () => {
    must(oddText().includes('壬\u{E000}\u{1F600}\u{FFFD}癸'), `这一段的文字：${JSON.stringify(oddText())}`)
  })
  T('X4', '垂直制表符和换页符各换成一个空格', () => {
    must(oddText().includes('丙 丁 戊'), `这一段的文字：${JSON.stringify(oddText())}`)
    same(oddText(), `投标人名称：${EVEN}（盖章）`, '整段')
  })
  T('X7', '半个代理对写成 U+FFFD，没有被悄悄去掉', () => {
    must(oddText().includes('辛\u{FFFD}壬'), `这一段的文字：${JSON.stringify(oddText())}`)
  })
  T('X10', '带修订的改动里，新旧两个字只差半个代理对：删掉的、插入的、留下的都是完整的字', () => {
    const p = done('x-pair').refs[B.A]
    const del = all(p, 'w:delText').map((n) => n.kids.map((k) => k.text ?? '').join('')).join('')
    const ins = all(p, 'w:ins').map((n) => textOf(n)).join('')
    same(del, '\u{1F600}b\u{1F600}', '删掉的文字')
    same(ins, '\u{1F601}b\u{1FA00}', '插入的文字')
    must(!xmlOf(p).includes('\u{FFFD}'), '这一段里有 U+FFFD')
    must(textOf(p).startsWith('投标人名称：a') && textOf(p).endsWith('c（盖章）'), `留下的文字：${JSON.stringify(textOf(p))}`)
  })
  const marks = (doc) => ({ starts: all(doc.body, 'w:bookmarkStart'), ends: all(doc.body, 'w:bookmarkEnd') })
  const fontOf = (pr) => `${kid(pr, 'w:rFonts')?.attrs['w:eastAsia']} ${val(pr, 'w:sz')}`
  const paras = () => cellOf(done('r-paras').refs[M.tDev], 2, 4)
  const was24 = cellOf(orig.refs[M.tDev], 2, 4)
  T('R13', '整格写入：嵌套表还在，一字未动', () => { same(xmlOf(kid(paras(), 'w:tbl')), xmlOf(kid(was24, 'w:tbl')), '嵌套表') })
  T('R14', '整格写入：只有写了 highlight 的 run 有高亮', () => {
    same(JSON.stringify(kids(paras(), 'w:p').flatMap(runsOf).filter((r) => has(r.pr, 'w:highlight')).map((r) => r.text)), '["【待确认】"]', '带高亮的 run')
  })
  T('R15', '整格写入：新文字是原来的字体字号', () => {
    const rs = kids(paras(), 'w:p').flatMap(runsOf)
    must(rs.length === 4 && rs.every((r) => kid(r.pr, 'w:rFonts')?.attrs['w:eastAsia'] === '仿宋' && val(r.pr, 'w:sz') === '21'), rs.map((r) => xmlOf(r.node)).join(' '))
  })
  T('R16', '整格写入：原来的空格子，字体取自段落标记', () => {
    const r = runsOf(cellOf(done('r-paras').refs[M.tDev], 3, 4))[0]
    must(r.text === '空格子里写的字' && kid(r.pr, 'w:rFonts')?.attrs['w:eastAsia'] === '仿宋' && val(r.pr, 'w:sz') === '21', xmlOf(r.node))
  })
  T('R17', '整格写入：三段，逐段对上，带标记的一段加粗', () => {
    const ps = paras().kids.filter((k) => k.name === 'w:p' || k.name === 'w:tbl')
    same(JSON.stringify(ps.map((k) => (k.name === 'w:tbl' ? '(表)' : textOf(k)))), '["第一段：满足","★第二段带标记","【待确认】","(表)",""]', '格子里的各块')
    must(has(runsOf(ps[1])[0].pr, 'w:b') && !has(runsOf(ps[1])[1].pr, 'w:b'), '★ 没有加粗，或者后面的字也加粗了')
  })
  T('R18', '整格写入：格子以段落结尾', () => { same(paras().kids[paras().kids.length - 1].name, 'w:p', '最后一个子节点') })
  T('R19', '整格写入：内容控件里的旧字清掉了', () => { must(!has(paras(), 'w:sdt') && !textOf(paras()).includes('控件里的旧字') && !textOf(paras()).includes('响应内容'), textOf(paras())) })
  T('R20', '整格写入：格子的宽度和底纹不变', () => { same(xmlOf(kid(paras(), 'w:tcPr')), xmlOf(kid(was24, 'w:tcPr')), 'w:tcPr') })
  T('R21', '整格写入：格子里原有的书签还在，圈着新文字', () => {
    const c = cellOf(done('r-mark').refs[M.tDev], 2, 2)
    const ps = kids(c, 'w:p')
    must(ps.length === 2 && ps[0].kids.find((k) => k.name !== 'w:pPr').attrs['w:name'] === '_cell_mark' && ps[1].kids[ps[1].kids.length - 1].name === 'w:bookmarkEnd', xmlOf(c))
    same(JSON.stringify(marks(done('r-mark')).starts.map((x) => x.attrs['w:name'])), '["_Toc000000001","跨段书签","_cell_mark"]', '书签')
  })
  T('R22', '整格写入：上一次写的加粗、原来表头的加粗，都不带给新文字', () => {
    const doc = done('r-again')
    const [again, head] = [runsOf(cellOf(doc.refs[M.tDev], 2, 2))[0], runsOf(cellOf(doc.refs[M.tDev], 1, 1))[0]]
    must(again.text === '再写一次' && !has(again.pr ?? { kids: [] }, 'w:b') && head.text === '表头格' && !has(head.pr ?? { kids: [] }, 'w:b'), xmlOf(again.node) + xmlOf(head.node))
    must(has(runsOf(cellOf(done('r-mark').refs[M.tDev], 2, 2))[0].pr, 'w:b'), '第一次写的 ★ 没有加粗')
  })
  T('R23', '整格写入：格子开头是符号字体的方框时，新文字不跟着用符号字体', () => {
    const c = cellOf(done('r-symbol').refs[M.tG], 2, 5)
    const r = runsOf(c)[0]
    must(r.text === 'ABC 123 满足' && fontOf(r.pr) === '仿宋 21' && !xmlOf(c).includes('Wingdings'), xmlOf(c))
  })
  T('R24', '整格写入：内容控件里既有字又有嵌套表，旧字清掉、嵌套表留下', () => {
    const c = cellOf(done('r-ctl').refs[M.tDev], 3, 6)
    const was = cellOf(orig.refs[M.tDev], 3, 6)
    must(!textOf(c).includes('控件里和嵌套表在一起的字') && textOf(kids(c, 'w:p')[0]) === '新的说明', textOf(c))
    same(xmlOf(all(c, 'w:tbl')[0]), xmlOf(all(was, 'w:tbl')[0]), '控件里的嵌套表')
    must(c.kids[c.kids.length - 1].name === 'w:p' && all(c, 'w:sdtContent').every((x) => x.kids.length > 0), '格子不以段落结尾，或者留下了空的内容控件')
  })
  T('R25', '加高亮：空白后面同一个 run 里的制表符不跟着变', () => {
    const rs = all(done('r-tab').refs[M.blankT], 'w:r')
    same(JSON.stringify(rs.map((r) => [textOf(r), has(r, 'w:tab'), has(r, 'w:highlight'), has(r, 'w:u')])), JSON.stringify([['户名：', false, false, false], ['【待填：户名】', false, true, true], ['', true, false, true], ['（开户行）', false, false, false]]), '各个 run：文字、有没有制表符、高亮、下划线')
  })
  T('R25', '加高亮：替换跨过同一个 run 里的几个文字元素时，后面的制表符和文字也不跟着变', () => {
    const rs = all(done('r-tab2').refs.p3, 'w:r')
    const look = rs.map((r) => [textOf(r), has(r, 'w:tab'), has(r, 'w:highlight')])
    const lit = look.filter((r) => r[2])
    must(lit.length === 1 && lit[0][0] === '【已填】' && !lit[0][1], `高亮的 run：${JSON.stringify(lit)}`)
    must(look.some((r) => r[1] && !r[2]) && textOf(done('r-tab2').refs.p3) === '【已填】ef' && !all(done('r-tab2').refs.p3, 'w:t').some((t) => !t.kids.some((k) => k.text)), `各个 run：${JSON.stringify(look)}`)
    const p9 = done('r-tab3').refs.p9
    const ts = all(p9, 'w:t')
    must(all(p9, 'w:r').length === 1 && ts.length === 1 && textOf(p9) === '【也填了】' && has(p9, 'w:highlight'), `后面什么都没有时：${xmlOf(p9)}`)
    return JSON.stringify(look)
  })
  T('R1–R25', 'editDocx 也认这些写法', () => {
    const doc = done('r-agent')
    const r = runsOf(doc.refs[B.A])[1]
    must(r.text === '某某公司' && has(r.pr, 'w:u') && textOf(kids(cellOf(doc.refs[M.tDev], 2, 4), 'w:p')[0]) === '甲' && has(cellOf(doc.refs[M.tDev], 2, 4), 'w:tbl'), '替换或整格写入的结果不对')
    return out['r-agent'].ok
  })

  // ---- bookmarks
  const BN = () => done('b-new')
  T('B1', '新书签起止成对，id 不和原有的撞', () => {
    const { starts, ends } = marks(BN())
    const ids = starts.map((x) => x.attrs['w:id'])
    must(starts.length === 5 && ends.length === 5 && new Set(ids).size === 5 && ids.every((id) => ends.filter((x) => x.attrs['w:id'] === id).length === 1), `id：${ids.join(',')}`)
    return `id：${ids.join('、')}`
  })
  T('B2', '书签圈住从起点块到终点块', () => {
    const doc = BN()
    const first = doc.refs[M.ch3].kids.filter((k) => k.name !== 'w:pPr')[0]
    const lastP = doc.refs[B.E]
    const end = lastP.kids[lastP.kids.length - 1]
    must(first.name === 'w:bookmarkStart' && first.attrs['w:name'] === '_Mun_ch3' && end.name === 'w:bookmarkEnd' && end.attrs['w:id'] === first.attrs['w:id'], '起点不在第一块开头，或终点不在最后一块末尾')
  })
  T('B3', '不合法的名字', () => [failed('b-digit', 'starts with a letter'), failed('b-space', 'starts with a letter'), failed('b-long', '40 characters')].length + ' 种都报错')
  T('B4', '重名报错；带 move 时只剩一对，圈的是新范围', () => {
    failed('b-twice', 'already', 'move: true')
    const doc = done('b-move')
    const mine = marks(doc).starts.filter((x) => x.attrs['w:name'] === '_cell_mark')
    must(mine.length === 1 && doc.refs[M.form1].kids.includes(mine[0]) && doc.refs[B.A].kids.some((k) => k.name === 'w:bookmarkEnd' && k.attrs['w:id'] === mine[0].attrs['w:id']), '挪动后的位置不对')
    must(!has(doc.refs[M.tDev], 'w:bookmarkStart') && marks(doc).ends.length === 3, '旧的标记还在')
  })
  T('B5', '起止都是表格：标记在表格前后，不在表格里面', () => {
    const doc = BN()
    const i = doc.body.kids.indexOf(doc.refs[M.tF])
    const [a, b] = [doc.body.kids[i - 1], doc.body.kids[i + 1]]
    must(a.name === 'w:bookmarkStart' && a.attrs['w:name'] === '表格范围' && b.name === 'w:bookmarkEnd' && b.attrs['w:id'] === a.attrs['w:id'] && !has(doc.refs[M.tF], 'w:bookmarkStart'), `表格前后是 ${a.name}、${b.name}`)
  })
  T('B7', '列出的位置就是 docx_edit 的块编号', () => {
    const list = JSON.parse(fs.readFileSync(at('b-new.json'), 'utf8')).bookmarks
    same(JSON.stringify(list.filter((x) => ['_Mun_ch3', '表格范围'].includes(x.name))), JSON.stringify([{ name: '_Mun_ch3', from: M.ch3, to: B.E }, { name: '表格范围', from: M.tF, to: M.tF }]), '新书签的位置')
    must(!r2[8].isError && textOf(BN().order.find((k) => all(k, 'w:bookmarkStart').some((x) => x.attrs['w:name'] === '_Mun_ch3'))) === '投标文件格式（已定位）', `拿 ${M.ch3} 去 docx_edit，改到的不是书签开头那一段`)
  })
  T('B8', '往范围里插一段，书签照样圈住', () => {
    done('b-grow')
    same(JSON.stringify(JSON.parse(fs.readFileSync(at('b-grow.json'), 'utf8')).bookmarks.find((x) => x.name === '_Mun_ch3')), JSON.stringify({ name: '_Mun_ch3', from: M.ch3, to: 'p' + (num(B.E) + 1) }), '书签的位置')
  })
  T('B9', '起点在终点后面', () => failed('b-back', 'comes after'))
  let anchors
  if (mac) anchors = await quickLook(work, at('b-new.docx')).catch((e) => e)
  if (mac) {
    T('B1 B2', 'Quick Look 认得新书签，位置在那一章标题前', () => {
      if (anchors instanceof Error) throw anchors
      must(/<a name="_Mun_ch3"><\/a><span[^>]*>投标文件格式（已定位）/.test(anchors) && anchors.includes('<a name="表格范围">'), 'Quick Look 的 HTML 里没有这两个书签，或者位置不对')
    })
  }

  // ---- deleting a range
  const DM = () => done('d-main')
  const para = (sects) => sects.slice(0, -1)
  T('D1', '被删光的节不留只有分节符的空段', () => {
    const doc = DM()
    same(JSON.stringify(doc.order.filter((k) => has(k, 'w:sectPr')).map((k) => textOf(k))), '["",""]', '带分节符的段落')
    same(textOf(doc.order[0]), '投标文件格式', '第一块')
    return `剩 ${doc.order.length} 块，3 节`
  })
  T('D2', '留下的偏离表还在横向的一节里', () => {
    const doc = DM()
    const i = doc.order.indexOf(blockWith(doc, '招标文件要求'))
    const next = doc.order.slice(i).find((k) => k.name === 'w:p' && has(k, 'w:sectPr'))
    must(kid(next, 'w:pPr', 'w:sectPr', 'w:pgSz').attrs['w:orient'] === 'landscape', '表格后面的分节符不是横向')
  })
  T('D3', '文末的页面设置是留下的最后一节的', () => {
    const last = sectionsOf(DM()).pop()
    must(!last.land && last.left === 1800 && last.own.join() === 'rId6', `文末：left ${last.left}，自带的页眉页脚 ${last.own}`)
    return '页边距是第四节的 1800，页眉是第四节自己的'
  })
  T('D4', '分节符所在的段落被删：设置挪到这一节留下的最后一块上', () => {
    const a = done('d-table')
    const i = a.order.indexOf(a.refs[M.tF])
    const after = a.order[i + 1]
    must(after.name === 'w:p' && textOf(after) === '' && kid(after, 'w:pPr', 'w:sectPr', 'w:pgMar').attrs['w:left'] === '1134', '表格后面没有补上带分节符的空段')
    const b = done('d-para')
    const p = blockWith(b, '日期：    年  月  日')
    must(kid(p, 'w:pPr', 'w:sectPr', 'w:pgMar')?.attrs['w:left'] === '1134' && b.order.length === orig.order.length - 2, '分节符没有挪到留下的最后一段上')
    must(sectionsOf(a).map((x) => x.land).join() === 'false,false,true,false,false' && sectionsOf(b).map((x) => x.land).join() === 'false,false,true,false,false', '各节的方向变了')
    return '留下的最后一块是表格时补了一个空段；是段落时直接放在它上面'
  })
  T('D5', '前面的节没了，靠继承拿的页眉页脚自己带上', () => {
    const ss = sectionsOf(DM())
    same(JSON.stringify(ss.map((x) => [x.header, x.footer])), '[["rId4","rId5"],["rId4","rId5"],["rId6","rId5"]]', '各节生效的页眉页脚')
    must(ss[0].own.join() === 'rId4,rId5' && partNames(at('d-main.docx')).includes('word/header1.xml'), '第一节没有自己带上，或者页眉部件没了')
  })
  T('D6', '文末恰好一个 w:sectPr', () => {
    const doc = DM()
    must(doc.sect.length === 1 && doc.body.kids[doc.body.kids.length - 1] === doc.sect[0], `正文直接下面有 ${doc.sect.length} 个`)
  })
  T('D7', '没有哪个段落带两个 w:sectPr', () => {
    for (const f of ['d-main', 'd-table', 'd-para']) must(done(f).order.every((k) => all(k, 'w:sectPr').length <= 1), f)
    must(para(sectionsOf(DM())).length === 2, '段落里的分节符不是两个')
  })
  T('D8', '范围写反了，或者块不存在', () => failed('d-back', 'comes after') + '；' + failed('d-none', 'no block p999'))
  T('D11', '最后一节本来就是空的：删别处的块不动它', () => {
    const before = sectionsOf(done('d-empty0'))
    const after = sectionsOf(done('d-empty'))
    must(before.length === 5 && !blockWith(done('d-empty0'), '附件'), '夹具没有造出空的最后一节')
    same(JSON.stringify(after.map((x) => [x.land, x.left, x.own.join()])), JSON.stringify(before.map((x) => [x.land, x.left, x.own.join()])), '各节的设置')
    must(!blockWith(done('d-empty'), '合同条款正文一') && done('d-empty').order.length === done('d-empty0').order.length - 1, '该删的那一段没删')
  })
  T('D12', '整本删光：文末那一节靠继承拿的页眉自己带上', () => {
    const doc = done('d-all')
    const last = sectionsOf(doc)
    must(doc.order.length === 1 && textOf(doc.order[0]) === '' && last.length === 1, `剩 ${doc.order.length} 块、${last.length} 节`)
    same([last[0].left, last[0].header, last[0].footer].join(), '1701,rId6,rId7', '文末一节的页边距、页眉、页脚')
  })
  T('D9', '一头在被删范围里的书签，另一头也清掉', () => {
    const { starts, ends } = marks(DM())
    must(starts.length === 1 && ends.length === 1 && starts[0].attrs['w:name'] === '_cell_mark' && ends[0].attrs['w:id'] === starts[0].attrs['w:id'], `剩下的书签：${starts.map((x) => x.attrs['w:name'])}，${ends.length} 个终点`)
  })
  T('D9', '删掉加了书签的表格：表格旁边的书签标记一起清掉，跨到表格的书签也清掉', () => {
    const { starts, ends } = marks(done('d-tbm'))
    const bm = JSON.parse(fs.readFileSync(at('d-tbm.json'), 'utf8')).bookmarks
    must(starts.length === 1 && ends.length === 1 && starts[0].attrs['w:name'] === '前一段', `剩下的书签：${starts.map((x) => x.attrs['w:name'])}，${ends.length} 个终点`)
    same(JSON.stringify(bm.map((b) => [b.name, b.from, b.to])), JSON.stringify([['前一段', 'p1', 'p1']]), '模型列出的书签')
    return JSON.stringify(bm)
  })
  T('N19', '下一级有 startOverride：上一级前进后，下一级回到改过的起始值', () => {
    const labels = JSON.parse(fs.readFileSync(at('edge-model.json'), 'utf8')).blocks.filter((b) => b.label).map((b) => b.label)
    same(labels.join(' '), '1 1.5 1.6 2 2.5', 'edge.docx 两级列表的编号')
    return labels.join(' ')
  })
  let kept
  if (which('textutil')) kept = await run({}, ws, 'textutil', ['-convert', 'txt', '-stdout', 'd-main.docx']).catch((e) => e)
  T('D10', '别的读者读到的内容：留下的都在，删掉的都不在', () => {
    if (kept === undefined) return '本机没有 textutil'
    if (kept instanceof Error) throw kept
    must(['投标文件格式', '三、技术偏离表', '四、货物说明一览表', '五、技术偏离证明材料'].every((x) => kept.includes(x)) && ['总则', '采购需求', '合同条款', '附件正文'].every((x) => !kept.includes(x)), clip(kept, 300))
  })
  T('D1–D9', 'editDocx 删同样的范围，得到同样的正文', () => {
    done('d-agent')
    same(zipPart(at('d-agent.docx'), 'word/document.xml'), zipPart(at('d-main.docx'), 'word/document.xml'), 'word/document.xml')
  })
  let sections
  if (mac) sections = await quickLook(work, at('d-main.docx')).catch((e) => e)
  if (mac) {
    T('D5', 'Quick Look 读到的页眉：前两节还是原来第一节的，最后一节是它自己的', () => {
      if (sections instanceof Error) throw sections
      const flat = sections.replace(/<style[\s\S]*?<\/style>/g, '').replace(/<[^>]+>/g, '\n')
      const seen = flat.split('\n').filter((x) => x === '某某项目招标文件' || x === '合同与格式部分的页眉')
      same(seen.join(' / '), '某某项目招标文件 / 某某项目招标文件 / 合同与格式部分的页眉', '依次出现的页眉')
    })
  }

  // ---- tables in the document's style, copied rows
  const tableWith = (doc, s) => doc.order.find((k) => k.name === 'w:tbl' && textOf(k).includes(s))
  T('T1', '指定样式的表格没有写死的边框、底纹和表头加粗', () => {
    const t = tableWith(done('t-style'), '甲')
    must(!has(t, 'w:tblBorders') && !xmlOf(t).includes('D9E2F3') && !has(t, 'w:b') && has(kids(t, 'w:tr')[0], 'w:tblHeader'), xmlOf(kid(t, 'w:tblPr')))
    const plain = tableWith(done('t-style'), '戊')
    must(has(plain, 'w:tblBorders') && xmlOf(plain).includes('D9E2F3') && has(plain, 'w:b'), '不指定样式的表格不再是原来的样子')
  })
  T('T2', '样式写名字和写 id 都认', () => {
    const doc = done('t-style')
    same([val(tableWith(doc, '甲'), 'w:tblPr', 'w:tblStyle'), val(tableWith(doc, '丙'), 'w:tblPr', 'w:tblStyle')].join(), 'a5,a5', '两张表的 w:tblStyle')
    same(JSON.stringify(MF.tableStyles) + MF.blocks.find((b) => b.ref === M.tDev).style, '[{"id":"a1","name":"Normal Table"},{"id":"a5","name":"Table Grid"}]a5', '读到的表格样式')
  })
  T('T3', '样式不存在', () => failed('t-none', 'no table style', 'Table Grid (a5)'))
  T('T4', 'editDocxUi 的 table 也认 style', () => {
    const doc = done('t-ui')
    const t = doc.order[doc.order.indexOf(blockWith(doc, '日期：    年  月  日')) + 1]
    must(t.name === 'w:tbl' && val(t, 'w:tblPr', 'w:tblStyle') === 'a5' && !has(t, 'w:tblBorders') && kids(t, 'w:tr').length === 2, xmlOf(kid(t, 'w:tblPr')))
  })
  T('W1', '复制出的行（带 keepFont）：每格的段落标记记着字体', () => {
    const rows = kids(done('w-row').refs[M.tG], 'w:tr')
    same(rows.length, 4, '行数')
    same(kids(rows[2], 'w:tc').map((c) => textOf(c) + fontOf(kid(c, 'w:p', 'w:pPr', 'w:rPr'))).join('|'), Array(5).fill('仿宋 21').join('|'), '新行各格的文字和段落标记上的字体')
  })
  let sizes
  if (which('textutil')) sizes = await run({}, ws, 'textutil', ['-convert', 'html', '-stdout', 'w-write.docx']).catch((e) => e)
  T('W2', '往新行写字，字体字号和被复制的那一行相同', () => {
    const row = kids(done('w-write').refs[M.tG], 'w:tr')[2]
    const got = [2, 3].map((c) => runsOf(kids(row, 'w:tc')[c - 1])[0]).map((r) => r.text + ' ' + fontOf(r.pr)).join('|')
    same(got, '超融合一体机 仿宋 21|某品牌 仿宋 21', '用 text 和用 paras 写的两格')
    if (sizes === undefined) return got
    if (sizes instanceof Error) throw sizes
    const cls = /<p class="(p\d+)">(?:<span[^>]*>)?超融合一体机/.exec(sizes)?.[1]
    must(new RegExp(`p\\.${cls} \\{[^}]*font: 10\\.5px`).test(sizes), `textutil 读到的字号不是 10.5：${cls}`)
    return got + '；textutil 读到 10.5 磅'
  })
  T('W3', '被复制的那一行不变', () => { same(xmlOf(kids(done('w-row').refs[M.tG], 'w:tr')[1]), xmlOf(kids(orig.refs[M.tG], 'w:tr')[1]), '第 2 行') })
  T('W4', '新行不带纵向合并', () => { must(!has(kids(done('w-row').refs[M.tG], 'w:tr')[2], 'w:vMerge'), '新行有 w:vMerge') })
  T('W5', '被复制的格子开头是符号字体的方框：记下的是后面文字的字体，不是符号字体', () => {
    const row = kids(done('w-row').refs[M.tG], 'w:tr')[2]
    must(xmlOf(kids(orig.refs[M.tG], 'w:tr')[1]).includes('Wingdings') && !xmlOf(row).includes('Wingdings') && fontOf(kid(kids(row, 'w:tc')[4], 'w:p', 'w:pPr', 'w:rPr')) === '仿宋 21', xmlOf(kids(row, 'w:tc')[4]))
  })

  // ---- pictures
  const PF = () => done('p-fit')
  const pic = (name) => { const p = pictures(PF())[name]; must(p, `没有「${name}」这张图`); return p }
  const EMU = 635
  const room = { land: [14570 * EMU, 9638 * EMU], s4: [8306 * EMU, 13958 * EMU], s5: [8504 * EMU, 13436 * EMU] }
  T('P1', '指定宽度', () => { same([pic('图 01-4').cx, pic('图 01-4').cy].join(), '2160000,1620000', '6 厘米宽的 400×300') })
  T('P2', '宽不超过版心', () => { same(pic('图 01-2').cx, room.s4[0], '2000×1000 的图在纵向一节里的宽') })
  T('P3', '高不超过版心的九成', () => {
    const p = pic('图 01-3')
    same(p.cy, Math.round(room.s4[1] * 0.9), '1440×3000 的图的高')
    must(Math.abs(p.cx / p.cy - 1440 / 3000) < 0.001, `宽高比变了：${p.cx}×${p.cy}`)
    return `${(p.cx / 360000).toFixed(2)}×${(p.cy / 360000).toFixed(2)} 厘米`
  })
  T('P4', '版心按图所在的那一节算', () => {
    same(['图 01-1', '图 01-2', '图 01-6', '图 01-7'].map((n) => pic(n).cx).join(), [room.land[0], room.s4[0], room.s4[0], room.s5[0]].join(), '同一张宽图在横向一节、纵向一节、分节符之后、文末的宽')
    return '横向一节 25.70 厘米，纵向一节 14.65 厘米，文末一节 15.00 厘米'
  })
  T('P5', '指定的宽度比版心宽', () => { same(pic('图 01-5').cx, room.s4[0], '要 40 厘米的图的宽') })
  T('P6', '图上两处尺寸一致', () => {
    for (const n of ['图 01-1', '图 01-2', '图 01-3', '图 01-4', '图 01-5', '图 01-6', '图 01-7']) same(pic(n).inner.join(), [pic(n).cx, pic(n).cy].join(), `${n} 的 a:ext`)
  })
  T('P7', '图题紧跟在图下面，居中', () => {
    const doc = PF()
    const cap = doc.order[pic('图 01-1').at + 1]
    must(textOf(cap) === '图 01-1 横向一节里的宽图' && val(cap, 'w:pPr', 'w:jc') === 'center' && val(pic('图 01-1').block, 'w:pPr', 'w:jc') === 'center', xmlOf(cap))
  })
  T('P8', '图和图题留在同一页：keepNext', () => {
    const doc = PF()
    const at2 = pic('图 01-2').at
    const flags = [doc.order[at2], doc.order[at2 + 1], doc.order[at2 + 2]].map((k) => has(kid(k, 'w:pPr'), 'w:keepNext'))
    same(flags.join(), 'true,true,false', '图、图题第一行、图题第二行的 keepNext')
    same(textOf(doc.order[at2 + 2]), '来源：https://example.com/a，2026-11-28', '图题第二行')
    must(!has(kid(pic('图 01-4').block, 'w:pPr'), 'w:keepNext'), '没有图题的图也带了 keepNext')
  })
  T('P15', '原文件里本来没人用的图片不动', () => {
    for (const f of ['p-fit', 'r-nth', 'd-main']) must(partNames(at(f + '.docx')).includes('word/media/image9.png') && relsOf(at(f + '.docx')).rId9 === 'media/image9.png', f)
  })
  T('P17', '往表格格子里插图', () => failed('p-cell', 'table cell'))
  T('P9', '名字相同的图有两张', () => failed('p-twins', '2 pictures are named'))
  T('P18', '找不到这个名字的图', () => failed('p-nobody', 'no picture named'))
  T('P22', '名字对上的是一个组合，不是单张图', () => failed('p-group', 'a group of pictures'))
  T('P1–P8', 'editDocx 也认 picture，结果一样', () => {
    const a = pictures(done('p-agent'))['图 01-1']
    same([a.cx, a.cy, textOf(done('p-agent').order[a.at + 1])].join(), [pic('图 01-1').cx, pic('图 01-1').cy, '图 01-1 横向一节里的宽图'].join(), 'editDocx 插的图 01-1')
  })
  T('P19', '默认段落样式带首行缩进和固定行距：图所在的段落自己写明不缩进、单倍行距', () => {
    const ppr = kid(pic('图 01-1').block, 'w:pPr')
    same(xmlOf(ppr), '<w:pPr><w:keepNext></w:keepNext><w:spacing w:line="240" w:lineRule="auto"></w:spacing><w:ind w:firstLineChars="0" w:firstLine="0"></w:ind><w:jc w:val="center"></w:jc></w:pPr>', '图所在段落的 w:pPr')
    same(xmlOf(kid(PF().order[pic('图 01-1').at + 1], 'w:pPr')), '<w:pPr><w:keepLines></w:keepLines><w:ind w:firstLineChars="0" w:firstLine="0"></w:ind><w:jc w:val="center"></w:jc></w:pPr>', '图题的 w:pPr')
    const plain = done('p-plain')
    same(xmlOf(kid(blockWith(plain, '图题'), 'w:pPr')) + xmlOf(kid(plain.order[2], 'w:pPr')), '<w:pPr><w:keepLines></w:keepLines><w:jc w:val="center"></w:jc></w:pPr><w:pPr><w:keepNext></w:keepNext><w:jc w:val="center"></w:jc></w:pPr>', '普通文档里图题和图的 w:pPr')
    return '样式没有缩进和固定行距的文档里，段落属性只有居中和 keepNext'
  })
  let shown
  if (mac) shown = await quickLook(work, at('p-fit.docx')).catch((e) => e)
  if (mac) {
    T('P20', 'Quick Look 读到每一张图，尺寸对得上', () => {
      if (shown instanceof Error) throw shown
      const sizes = new Set([...shown.matchAll(/\{width:(\d+); height:(\d+);\}/g)].map((m) => m[1] + '×' + m[2]))
      const want = ['图 01-1', '图 01-2', '图 01-3', '图 01-4', '图 01-7'].map((n) => Math.floor(pic(n).cx / 12700) + '×' + Math.floor(pic(n).cy / 12700))
      must(want.every((x) => sizes.has(x)), `Quick Look 给的尺寸（磅）：${[...sizes].join(' ')}；应有 ${want.join(' ')}`)
      same((shown.replace(/<style[\s\S]*?<\/style>/g, '').match(/<img /g) ?? []).length, 9 + 2 + 3, '图片数：正文 9 张，组合里 2 张，页眉里那张在三节各出现一次')
      return `尺寸（磅）：${want.join('、')}`
    })
  }

  // ------------------------------------------- turn 3: swapping and deleting
  const fit = JSON.parse(fs.readFileSync(at('p-fit.json'), 'utf8'))
  const holding = (alt) => fit.blocks.find((b) => b.kind === 'p' && b.segs.some((g) => g.alt === alt))?.ref
  const t3 = await turn('换图、删图', [eng({
    'p-swap': ui('p-fit.docx', 'p-swap.docx', [{ op: 'picture_replace', name: '图 01-1', src: 'photo.jpg' }, { op: 'picture_replace', name: '图 01-2', src: 'tall.png' }, { op: 'picture_replace', name: '原图A', src: 'tall.png' }]),
    'p-swap-agent': ag('p-fit.docx', 'p-swap-agent.docx', [{ op: 'picture_replace', name: '图 01-1', src: 'photo.jpg' }]),
    'p-one': ui('p-fit.docx', 'p-one.docx', [{ op: 'delete', from: holding('原图A') }]),
    'p-gone': ui('p-fit.docx', 'p-gone.docx', ['原图A', '原图A-副本', '两张图的组合', '图 01-4'].map((alt) => ({ op: 'delete', from: holding(alt) })))
  })], 'engine-swap')
  if (!s.step('第三回合：按全读给出的位置换图、删图', t3.err, `带图的段落：原图A 在 ${holding('原图A')}，图 01-4 在 ${holding('图 01-4')}`)) return
  const before = pictures(PF())
  const SW = () => pictures(done('p-swap'))
  T('P10', '换图之后位置、名字都不变', () => {
    const doc = done('p-swap')
    for (const n of ['图 01-1', '图 01-2', '原图A']) {
      const [a, b] = [before[n], SW()[n]]
      must(a.at === b.at && a.id === b.id && a.name === b.name && textOf(doc.order[b.at + 1]) === textOf(PF().order[a.at + 1]) && textOf(doc.order[b.at - 1]) === textOf(PF().order[a.at - 1]), `${n} 挪了位置或者换了名字`)
    }
    same(doc.order.length, PF().order.length, '块数')
  })
  T('P11', '换图之后的尺寸：宽不变，高按新图的比例，仍不超过版心的九成', () => {
    const g = SW()
    same([g['图 01-1'].cx, g['图 01-1'].cy].join(), [room.land[0], Math.round(40 * room.land[0] / 160)].join(), '换成 160×40 的图 01-1')
    same([g['原图A'].cx, g['原图A'].cy].join(), '1905000,3968750', '换成 1440×3000 的原图A')
    same(g['图 01-2'].cy, Math.round(room.s4[1] * 0.9), '换成 1440×3000 的图 01-2 的高')
    must(g['图 01-2'].cx < room.s4[0] && Math.abs(g['图 01-2'].cx / g['图 01-2'].cy - 0.48) < 0.001 && g['原图A'].inner.join() === '1905000,3968750', '宽高比或 a:ext 不对')
    must(before['原图A'].crop && !g['原图A'].crop, '原图的裁剪跟到了新图上')
    return '原图带的裁剪没有跟到新图上'
  })
  T('P12', '换图之后旧图片不在包里', () => {
    const [was, now] = [relsOf(at('p-fit.docx')), relsOf(at('p-swap.docx'))]
    const names = partNames(at('p-swap.docx'))
    for (const n of ['图 01-1', '图 01-2']) {
      must(!(before[n].rid in now) && !names.includes('word/' + was[before[n].rid]), `${n} 的旧图片还在`)
      must(names.includes('word/' + now[SW()[n].rid]), `${n} 的新图片不在`)
    }
    must(names.includes('word/media/image1.png') && now[SW()['原图A-副本'].rid] === 'media/image1.png', '原图A 的图片还有别处在用，却被清掉了')
    same(names.filter((x) => x.startsWith('word/media/')).length, partNames(at('p-fit.docx')).filter((x) => x.startsWith('word/media/')).length + 1, '包里的图片数：换了三张、清了两张')
  })
  T('P16', '新格式的图片登记了内容类型', () => {
    must(/<Default Extension="jpeg" ContentType="image\/jpeg"/.test(zipPart(at('p-swap.docx'), '[Content_Types].xml')), '[Content_Types].xml 里没有 jpeg')
    done('p-swap-agent')
    same(pictures(openDoc(at('p-swap-agent.docx')))['图 01-1'].cy, SW()['图 01-1'].cy, 'editDocx 换同一张图得到的高')
  })
  T('P13', '按范围删掉带图的段落，图片不在包里', () => {
    done('p-gone')
    const was = relsOf(at('p-fit.docx'))
    const rid = before['图 01-4'].rid
    must(!(rid in relsOf(at('p-gone.docx'))) && !partNames(at('p-gone.docx')).includes('word/' + was[rid]), '图 01-4 的图片还在')
  })
  T('P14', '还有别处在用的图片不清', () => {
    done('p-one')
    must(relsOf(at('p-one.docx')).rId8 === 'media/image1.png' && partNames(at('p-one.docx')).includes('word/media/image1.png'), '两段共用的图片，删掉一段后没了')
    must(!('rId8' in relsOf(at('p-gone.docx'))) && partNames(at('p-gone.docx')).includes('word/media/image1.png') && zipPart(at('p-gone.docx'), 'word/_rels/header1.xml.rels').includes('media/image1.png'), '正文不用了、页眉还在用的图片被清掉了，或者正文的关系没清')
    return '两段共用的删一段还在；正文都删了，页眉还在用，部件留着'
  })

  // ---- every file, by readers that are not quire
  const made = fs.readdirSync(ws).filter((f) => f.endsWith('.docx')).sort()
  const bad = []
  for (const f of made) {
    try { await run({}, ws, 'unzip', ['-tq', f]) } catch (e) { bad.push(f) }
  }
  s.step('unzip -t：写出的每个文件都是完整的 zip', check(!bad.length, bad.join(' ')), `${made.length} 个文件`)
  if (mac) {
    const failedToOpen = []
    for (const f of made) {
      try { if (!(await quickLook(work, at(f))).includes('<body')) failedToOpen.push(f) } catch { failedToOpen.push(f) }
    }
    s.step('Quick Look 打得开写出的每个文件', check(!failedToOpen.length, failedToOpen.join(' ')), `${made.length} 个文件`)
    const dir = path.join(work, 'thumbs')
    fs.mkdirSync(dir)
    const shots = []
    for (const [f, name] of [['tender.docx', 'engine-ql-tender.png'], ['d-main.docx', 'engine-ql-delete.png']]) {
      try {
        await run({}, ws, 'qlmanage', ['-t', '-s', '900', '-o', dir, f])
        keep(path.join(dir, f + '.png'), name)
        shots.push(name)
      } catch {}
    }
    s.appendix += '\nQuick Look 画出的第一页：夹具本身，和删掉格式章以外的内容之后（页眉还在，标题的自动编号从「第三章」变成了「第一章」，Word 里也会这样重新数）。\n' + shots.map((n) => `\n![${n}](${n})\n`).join('')
  }
  for (const [f, name] of [['tender.docx', 'engine-tender.docx'], ['d-main.docx', 'engine-delete.docx'], ['r-paras.docx', 'engine-cell.docx'], ['p-swap.docx', 'engine-pictures.docx'], ['read-full.txt', 'engine-read-full.txt']]) keep(at(f), name)
  s.appendix += '\n夹具和几个结果留在报告目录里：`engine-tender.docx`（夹具）、`engine-delete.docx`（删掉格式章以外的内容）、`engine-cell.docx`（整格写入）、`engine-pictures.docx`（插图和换图之后）、`engine-read-full.txt`（全读的文字）。\n'
}
