// Alcove's wire contracts exercised by the packed Quire sidecar and MCP server.
// Boundary checks here cover both host channels, workspace isolation, restart,
// and the read-only browser; web.mjs exercises the writable browser.
import { spawnSync } from 'node:child_process'
import crypto from 'node:crypto'
import fs from 'node:fs'
import http from 'node:http'
import path from 'node:path'
import { Chrome, Page, chromePath } from './chrome.mjs'
import {
  Cleanup, E2E, attempt, chart, check, clip, quireTools, run, shortTemp, sleep, unzip, which
} from './harness.mjs'

import { mcpConfig, pack, startIndex, startModel, startProcess, turn } from './index-runtime.mjs'
import { fakeHost, isImage, sendPins, templatePattern, workspace } from './host.mjs'

const DOC = '标书/投标文件-审阅稿 +1.docx'
const NOTICE = '示意分页，页眉页脚按最后一节显示，表格里的图不显示，页码以 Word 为准'
const DECK = '流程.pptx'
const SHEET = '报价.xlsx'
const MOVED = '编号可能已经错位，请按原文找'

const call = (name, input) => ({ name, input })
const sha = (b) => crypto.createHash('sha256').update(b).digest('hex')

// request is one HTTP request to the preview service, with exactly the
// headers given (fetch would add or forbid some of them).
function request (port, method, pathname, { headers = {}, body } = {}) {
  return new Promise((resolve, reject) => {
    const data = body === undefined ? undefined : Buffer.from(typeof body === 'string' ? body : JSON.stringify(body))
    const req = http.request({
      host: '127.0.0.1', port, method, path: pathname,
      headers: { host: `127.0.0.1:${port}`, ...(data ? { 'content-type': 'application/json', 'content-length': data.length } : {}), ...headers }
    }, (res) => {
      const chunks = []
      res.on('data', (d) => chunks.push(d))
      res.on('end', () => {
        const bytes = Buffer.concat(chunks)
        let json
        try { json = JSON.parse(bytes.toString('utf8')) } catch {}
        resolve({ status: res.statusCode, headers: res.headers, bytes, json })
      })
    })
    req.setTimeout(8000, () => req.destroy(new Error('Preview HTTP request timed out')))
    req.on('error', reject)
    req.end(data)
  })
}

// listeners lists the TCP sockets a process listens on, as lsof names them.
function listeners (pid) {
  const lsof = which('lsof')
  if (!lsof) return undefined
  const out = spawnSync(lsof, ['-a', '-p', String(pid), '-iTCP', '-sTCP:LISTEN', '-P', '-n'], { encoding: 'utf8' }).stdout ?? ''
  return out.split('\n').slice(1).filter(Boolean).map((l) => l.trim().split(/\s+/).slice(-2)[0])
}

// pictures are the picture runs of an editing model.
function pictures (model) {
  const out = []
  const walk = (v) => {
    if (Array.isArray(v)) { for (const x of v) walk(x); return }
    if (!v || typeof v !== 'object') return
    if (v.t === 'img') out.push(v)
    for (const x of Object.values(v)) walk(x)
  }
  walk(model)
  return out
}

export async function alcove (rep) {
  const s = rep.section('Alcove 里的预览：本机页面服务、只读页面、标注、office_preview')
  const cleanup = new Cleanup()
  try {
    await suite(s, cleanup)
  } finally {
    await cleanup.run()
  }
}

async function suite (s, cleanup) {
  const chromeBin = chromePath()
  const work = shortTemp(cleanup)
  const ws = path.join(work, 'ws')
  const roDir = path.join(work, 'readonly')
  const docFile = path.join(roDir, DOC)
  const main = workspace('personal +1', ws)
  const ro = workspace('read-only +2', roDir, '@fixture/owner')
  const model = await startModel(cleanup)
  let pkg
  let host
  let al
  let gen
  let err = await attempt(async () => {
    pkg = await pack(work)
    gen = (...args) => run({}, work, process.execPath, [path.join(E2E, 'gen', 'bid.mjs'), pkg.lib, ...args])
    fs.mkdirSync(path.dirname(docFile), { recursive: true })
    chart(path.join(roDir, 'a.png'))
    chart(path.join(roDir, 'b.png'), [[40, [0x2e, 0x7d, 0x32]], [150, [0x2e, 0x7d, 0x32]], [90, [0xc6, 0x28, 0x28]]])
    await gen('make', roDir, DOC)
    fs.cpSync(roDir, ws, { recursive: true })
    await gen('replace', path.join(ws, DOC), '初稿', '个人工作区')
    await gen('sheet', path.join(ws, SHEET))
    await run({}, work, process.execPath, [path.join(E2E, 'gen', 'smartart.mjs'), pkg.lib, path.join(ws, DECK)])
    fs.copyFileSync(docFile, path.join(work, 'outside.docx'))
    fs.copyFileSync(path.join(roDir, 'a.png'), path.join(work, 'outside.png'))
    fs.symlinkSync(path.join(work, 'outside.docx'), path.join(roDir, 'link.docx'))
    fs.symlinkSync(path.join(work, 'outside.docx'), path.join(ws, 'link.docx'))
    fs.symlinkSync(path.join(work, 'outside.png'), path.join(ws, 'link.png'))
    fs.symlinkSync(roDir, path.join(ws, 'other-workspace'))
    host = await fakeHost(work, cleanup, main, ro)
    al = await host.startSidecar(pkg)
  })
  if (!s.step('边车 hello/ready 后登记 Word、Excel 和 PowerPoint，登记地址含文件和工作区参数（Q2、Q4）', err)) return
  const [, rawPort, token] = templatePattern.exec(host.registration.url)
  const port = +rawPort
  const on = listeners(al.pid)
  if (on === undefined) s.step('只监听 127.0.0.1（Q3）', new Error('这台机器没有 lsof'))
  else s.step('只监听 127.0.0.1（Q3）', check(on.length === 1 && on[0] === `127.0.0.1:${port}`, `监听着 ${on.join(' ')}`))

  const origin = `http://127.0.0.1:${port}`
  const base = `/${token}/`
  const same = { origin }
  const api = (name, body, headers = same) => request(port, 'POST', base + 'api/quire/' + name, { headers, body })
  const open = (file, headers = same) => api('open', { workspaceId: ro.id, path: file }, headers)
  const pageURL = host.url(DOC, ro.id)

  await mcpChecks(s, work, cleanup, pkg, host, main, ro, model)

  // ---- The token (Q5).
  err = await attempt(async () => {
    const bad = token.replace(/.$/, (c) => c === '0' ? '1' : '0')
    const cases = [
      ['GET', `/${bad}/`], ['GET', `/${bad}/client.js`], ...['open', 'save', 'undo', 'redo', 'new', 'copy', 'print'].map((name) => ['POST', `/${bad}/api/quire/${name}`]), ['GET', `/${bad}/api/quire/image?k=0`],
      ['POST', `/${bad}/api/quire/pins`], ['POST', `/${bad}/api/quire/stat`], ['POST', `/${bad}/api/quire/external`],
      ['GET', '/'], ['GET', '/client.js'], ['POST', '/api/quire/open'], ['GET', `/${token}`], ['GET', `/${token.slice(0, 16)}/`]
    ]
    for (const [method, p] of cases) {
      const r = await request(port, method, p, { headers: same, body: method === 'POST' ? { workspaceId: ro.id, path: DOC } : undefined })
      if (r.status !== 404 || r.bytes.length > 0) throw new Error(`${method} ${p.replace(bad, '<错令牌>').replace(token, '<令牌>')} 答了 ${r.status}，${r.bytes.length} 字节`)
    }
  })
  s.step('令牌不对或没有令牌：页面和每个接口都答 404，不带任何内容（Q5）', err)

  // ---- Where a request comes from (Q6).
  err = await attempt(async () => {
    const ok = await open(DOC)
    if (ok.status !== 200) throw new Error(`同源的请求答了 ${ok.status}：${clip(ok.bytes.toString(), 200)}`)
    const cases = [
      ['别的来源', () => open(DOC, { origin: 'https://evil.example' })],
      ['没有来源的 POST', () => open(DOC, {})],
      ['来源是 null', () => open(DOC, { origin: 'null' })],
      ['别的主机名（DNS 重绑定）', () => open(DOC, { origin, host: `evil.example:${port}` })],
      ['跨站的子资源', () => request(port, 'GET', base + 'client.js', { headers: { 'sec-fetch-site': 'cross-site', 'sec-fetch-mode': 'no-cors', 'sec-fetch-dest': 'script' } })],
      ['别的网站用 iframe 嵌入', () => request(port, 'GET', base + '?file=x', { headers: { 'sec-fetch-site': 'cross-site', 'sec-fetch-mode': 'navigate', 'sec-fetch-dest': 'iframe' } })],
      ['同机别的端口上的页面', () => request(port, 'GET', base + 'client.js', { headers: { 'sec-fetch-site': 'same-site', 'sec-fetch-mode': 'no-cors', 'sec-fetch-dest': 'script' } })]
    ]
    for (const [name, send] of cases) {
      const r = await send()
      if (r.status !== 403 || r.bytes.length > 0) throw new Error(`${name}：答了 ${r.status}，${r.bytes.length} 字节`)
    }
    // The pane itself: a navigation the browser starts, also when it comes
    // back to the page from another site with the back button.
    for (const site of ['none', 'cross-site']) {
      const r = await request(port, 'GET', base + '?file=x', { headers: { 'sec-fetch-site': site, 'sec-fetch-mode': 'navigate', 'sec-fetch-dest': 'document' } })
      if (r.status !== 200) throw new Error(`窗格直接打开页面（sec-fetch-site: ${site}）答了 ${r.status}`)
      const csp = r.headers['content-security-policy'] ?? ''
      if (!csp.includes("frame-ancestors 'none'") || r.headers['referrer-policy'] !== 'no-referrer') throw new Error('页面没有带上禁止嵌入和不发 Referer 的响应头')
    }
  })
  s.step('来源不对：别的来源、别的主机名、跨站的子资源和嵌入都答 403；窗格自己打开页面照常（Q6）', err)

  // ---- Which files (Q7).
  err = await attempt(async () => {
    const cases = [['..', '../outside.docx', 403], ['绝对路径', path.join(work, 'outside.docx'), 403], ['指到外面的链接', 'link.docx', 403], ['不是 Office 文件', 'a.png', 415], ['不存在', '没有.docx', 404], ['空', '', 403]]
    for (const [name, file, want] of cases) {
      const r = await open(file)
      if (r.status !== want || r.json?.model) throw new Error(`${name}：答了 ${r.status}`)
    }
  })
  s.step('只开工作区里的 Office 文件：..、绝对路径、指到外面的链接、别的类型都不开（Q7）', err)

  err = await attempt(async () => {
    const implicit = await api('open', { path: DOC })
    const unknown = await api('open', { workspaceId: 'missing', path: DOC })
    const personal = await api('open', { sessionId: main.id, path: DOC })
    const other = await open(DOC)
    const escaped = await api('open', { workspaceId: main.id, path: 'other-workspace/' + DOC })
    if (implicit.status !== 403 || unknown.status !== 403 || escaped.status !== 403 ||
      personal.json?.writable !== true || !personal.bytes.includes('个人工作区') ||
      other.json?.writable !== false || !other.bytes.includes('初稿')) {
      throw new Error('missing/unknown workspace, legacy sessionId or root isolation failed')
    }
  })
  s.step('工作区隔离：拒绝缺失与未知 ID，sessionId 兼容；同名文档来自各自目录，跨工作区软链接被拒绝（Q7）', err)

  // ---- Read-only (Q8), and the document as the page gets it.
  let first
  err = await attempt(async () => {
    const before = sha(fs.readFileSync(docFile))
    first = await open(DOC)
    if (first.json?.kind !== 'docx' || first.json.writable !== false || !first.json.why) throw new Error(`打开的结果 ${clip(first.bytes.toString(), 200)}`)
    for (const name of ['save', 'undo', 'redo', 'new', 'copy', 'print']) {
      const r = await request(port, 'POST', base + 'api/quire/' + name, { headers: same, body: { workspaceId: ro.id, path: DOC, version: first.json.version, ops: [{ op: 'para', block: 'p2', runs: [{ t: 'text', text: '改掉' }] }], kind: 'docx', name: '新文件' } })
      if (r.status !== 403 || r.json?.error?.code !== 'read-only') throw new Error(`${name} 答了 ${r.status} ${clip(r.bytes.toString(), 120)}`)
    }
    if (sha(fs.readFileSync(docFile)) !== before || fs.readdirSync(path.dirname(docFile)).length !== 1) throw new Error('文件被改了，或者旁边多出了文件')
  })
  s.step('只读：文档以 writable:false 打开，保存、撤销、重做、新建、另存、打印的接口都答 403，文件一个字节没变（Q8、Q16）', err)

  const validPicture = (src, id) => {
    if (typeof src !== 'string') return false
    const url = new URL(src, origin + base)
    return url.origin === origin && url.pathname === base + 'api/quire/image' &&
      url.searchParams.get('workspace') === id && /^[0-9a-f]{24}$/.test(url.searchParams.get('k'))
  }

  // ---- Pictures by address (Q10 to Q13).
  let pics = []
  err = await attempt(async () => {
    const text = first.bytes.toString('utf8')
    pics = pictures(first.json.model)
    if (text.includes('data:image')) throw new Error('文档数据里还有整张内嵌的图')
    if (pics.length !== 2 || !pics.every((p) => validPicture(p.src, ro.id))) throw new Error(`图的地址是 ${JSON.stringify(pics.map((p) => p.src))}`)
    if (pics[0].src === pics[1].src) throw new Error('两张不同的图得到了同一个地址')
    const media = new Set(unzip(fs.readFileSync(docFile)).filter((e) => e.name.startsWith('word/media/')).map((e) => sha(e.data())))
    for (const p of pics) {
      const r = await request(port, 'GET', base + p.src, {})
      if (r.status !== 200 || r.headers['content-type'] !== 'image/png' || !media.has(sha(r.bytes))) throw new Error(`${p.src} 答了 ${r.status} ${r.headers['content-type']}，${r.bytes.length} 字节，不是文件里的图`)
      if (!/immutable/.test(r.headers['cache-control'] ?? '')) throw new Error('图没有带上可以一直缓存的响应头')
      const other = new URL(p.src, origin + base)
      other.searchParams.set('workspace', 'missing')
      const denied = await request(port, 'GET', other.pathname + other.search)
      if (denied.status < 400 || denied.bytes.equals(r.bytes)) throw new Error('未知工作区可以读取图片')
    }
  })
  const docSize = fs.existsSync(docFile) ? fs.statSync(docFile).size : 0
  s.step('图按地址给：文档数据里没有内嵌的图，每个地址取到的就是文件里那张图，可以一直缓存（Q10、Q11）', err, `Word 文件 ${docSize} 字节，文档数据 ${first?.bytes.length ?? 0} 字节`)

  err = await attempt(async () => {
    await gen('replace', docFile, '初稿', '二稿')
    const next = await open(DOC)
    const now = pictures(next.json.model).map((p) => p.src)
    if (next.json.version === first.json.version) throw new Error('改了文件，版本没变')
    if (JSON.stringify(now) !== JSON.stringify(pics.map((p) => p.src))) throw new Error(`地址变成了 ${JSON.stringify(now)}`)
  })
  s.step('改了文字：图的地址不变（Q12）', err)

  err = await attempt(async () => {
    await gen('drop-picture', docFile, '图二')
    const next = await open(DOC)
    const now = pictures(next.json.model).map((p) => p.src)
    if (now.length !== 1 || now[0] !== pics[0].src) throw new Error(`留下的图是 ${JSON.stringify(now)}`)
    const kept = await request(port, 'GET', base + pics[0].src, {})
    const gone = await request(port, 'GET', base + pics[1].src, {})
    if (kept.status !== 200 || gone.status !== 404) throw new Error(`留下的答 ${kept.status}，删掉的答 ${gone.status}`)
    // Put the second picture back for the page.
    await gen('make', roDir, DOC)
  })
  s.step('删掉一张图：它的地址失效，留下的还在（Q13）', err)

  err = await attempt(async () => {
    for (const [file, kind, content] of [[DOC, 'docx', '个人工作区'], [SHEET, 'xlsx', '服务器'], [DECK, 'pptx', '流程']]) {
      const u = new URL(host.url(file, main.id))
      const page = await request(port, 'GET', u.pathname + u.search)
      const opened = await api('open', { workspaceId: main.id, path: file })
      if (page.status !== 200 || opened.status !== 200 || opened.json.kind !== kind || !opened.json.writable || !opened.bytes.includes(content)) {
        throw new Error(`${kind} registered page/model mismatch (${page.status}/${opened.status})`)
      }
    }
    const body = { workspaceId: main.id, path: DOC }
    const file = path.join(main.dir, DOC)
    const original = fs.readFileSync(file)
    const { version } = (await api('open', body)).json
    const saved = await api('save', { ...body, version, ops: [{ op: 'para', block: 'p1', runs: [{ t: 'text', text: '宿主编辑后的标题' }] }] })
    if (saved.status !== 200 || !saved.bytes.includes('宿主编辑后的标题') || fs.readFileSync(file).equals(original)) {
      throw new Error(`Writable workspace save failed (${saved.status})`)
    }
    const undone = await api('undo', body)
    if (undone.status !== 200 || !fs.readFileSync(file).equals(original)) throw new Error(`Undo did not restore the original file (${undone.status})`)
  })
  s.step('三种注册地址提供各自的可写模型，个人工作区保存生效且撤销恢复原始文件', err)

  err = await attempt(async () => {
    const model = await startModel(cleanup)
    const index = await startIndex(work, ro, model, cleanup, [pkg], { readOnly: true, hostEnv: host.env(ro.id) })
    try {
      const { version } = (await open(DOC)).json
      const bytes = fs.readFileSync(path.join(ro.dir, 'a.png'))
      const body = { workspaceId: ro.id, path: DOC }
      const added = await api('pins', { ...body, op: 'add', pin: {
        path: DOC, version, where: '[p1]', note: '请核对标题',
        image: { data: bytes.toString('base64'), mediaType: 'image/png' }
      } })
      if (added.status !== 200) throw new Error(`pin add failed (${added.status})`)
      await gen('replace', docFile, '初稿', '二稿')
      await api('stat', body)
      const staged = host.pins(ro.id)
      if (staged.length !== 1 || staged[0].workspaceId || !staged[0].moved || staged[0].imageBase64 !== bytes.toString('base64')) {
        throw new Error('host did not receive the pin, stale flag and image bytes')
      }
      const [shot] = await sendPins(host, index, ro, 'attachment', '按标注改一下')
      if (!shot || !fs.readFileSync(shot.file).equals(bytes) ||
        ![shot.file, DOC, '请核对标题', MOVED].every((part) => model.prompt.includes(part))) {
        throw new Error('fixture host did not deliver the screenshot path and stale reference warning to the model')
      }
      await gen('make', roDir, DOC)
    } finally { await index.stop() }
  })
  s.step('边车把截图字节和过期标记交给宿主，真实 Index 的下一轮模型请求收到截图路径与提示（Q22、Q23）', err)

  await restartChecks(s, work, cleanup, pkg, host, main, ro, al, pageURL, chromeBin, token, request, gen, docFile, validPicture)
}

async function readonlyBrowser (s, work, cleanup, host, ro, pageURL, gen, docFile, validPicture, chromeBin, preview, model, index) {
  let detail = ''
  // ---- The page, in a pane-sized Chrome.
  let c
  let err = await attempt(async () => { c = await Chrome.start(chromeBin, work, cleanup) })
  if (!s.step('无头 Chrome 当窗格', err)) return
  const p = new Page(c)
  await c.send(c.session, 'Page.addScriptToEvaluateOnNewDocument', {
    // Chrome reports a layout that took a second pass as an error event
    // ("ResizeObserver loop completed…"); nothing failed, so it is not kept.
    source: `window.__errs = []
addEventListener('error', (e) => { if (!/^ResizeObserver loop/.test(e.message ?? '')) __errs.push('error: ' + (e.message || e.target?.src || e.target?.tagName)) }, true)
addEventListener('unhandledrejection', (e) => __errs.push('rejection: ' + (e.reason?.message ?? e.reason)))
addEventListener('securitypolicyviolation', (e) => __errs.push('csp: ' + e.violatedDirective + ' ' + e.blockedURI))`
  })
  const size = (width, height) => c.send(c.session, 'Emulation.setDeviceMetricsOverride', { width, height, deviceScaleFactor: 1, mobile: false })
  const load = async () => {
    await c.navigate(pageURL)
    await c.waitLoaded()
    await p.waitJS(`return document.querySelectorAll('.quire .qd-page .qd-p').length > 3 && document.querySelectorAll('.qd-page img.qd-img').length === 2 && [...document.querySelectorAll('.qd-page img.qd-img')].every((i) => i.complete && i.naturalWidth > 0)`, 30000)
  }

  err = await attempt(async () => {
    await size(1280, 900)
    await load()
    const v = await p.js(`return { nav: !document.querySelector('.qd-nav').hidden, errs: __errs }`)
    if (!v.nav) throw new Error('宽窗口里导航窗格没有按原样打开')
    if (v.errs.length) throw new Error(`页面报错：${v.errs.join('；')}`)
  })
  s.step('页面在宽窗口里打开：编辑器、两张图都画出来，导航窗格照原样开着，没有脚本错误和被内容策略拦下的请求（Q15）', err)
  await p.shot('alcove-wide.png')

  detail = ''
  err = await attempt(async () => {
    await size(580, 900)
    await load()
    const v = await p.js(`const vis = (e) => !!e && e.getClientRects().length > 0
const page = document.querySelector('.qd-page')
const sheet = document.querySelector('.qd-sheet').getBoundingClientRect()
return {
  editable: page.isContentEditable,
  nav: vis(document.querySelector('.qd-nav')),
  comments: vis(document.querySelector('.qd-cpane')),
  hasComment: !!document.querySelector('.qd-page [data-cm], .qd-page .qd-cm, .qd-page mark'),
  print: [...document.querySelectorAll('.quire .q-btn')].filter((b) => /打印|导出 PDF/.test(b.title + b.textContent) && vis(b)).length,
  pin: vis(document.querySelector('.quire .q-btn.q-pin')),
  sheet: Math.round(sheet.width),
  overflow: document.documentElement.scrollWidth > innerWidth,
  pics: [...document.querySelectorAll('.qd-page img.qd-img')].map((i) => new URL(i.src).pathname + new URL(i.src).search),
  status: document.querySelector('.qd-stxt')?.textContent ?? '',
  errs: __errs
}`)
    if (v.editable) throw new Error('正文可以编辑')
    if (v.nav || v.comments) throw new Error(`窄窗格里 ${v.nav ? '导航窗格' : '批注栏'} 开着`)
    if (v.print) throw new Error('打印或导出 PDF 的按钮还在')
    if (!v.pin) throw new Error('标注按钮不见了')
    if (v.sheet < 300 || v.overflow) throw new Error(`纸张只有 ${v.sheet} 像素宽${v.overflow ? '，页面横向溢出' : ''}`)
    if (!v.pics.every((u) => validPicture(u, ro.id))) throw new Error('图片地址缺少正确的工作区或内容哈希')
    if (v.errs.length) throw new Error(`页面报错：${v.errs.join('；')}`)
    detail = `纸张 ${v.sheet} 像素宽；${v.status}`
  })
  s.step('页面在窄窗格里打开（580 像素宽）：正文不能编辑，导航窗格和批注栏收着，没有打印和导出 PDF，标注按钮在，纸张没被挤掉（Q15、Q16、Q18）', err, detail)
  await p.shot('alcove-narrow.png')

  err = await attempt(async () => {
    const bar = await p.js(`return { note: document.getElementById('qv-note')?.textContent ?? '', word: document.getElementById('qv-word')?.textContent ?? '', banner: [...document.querySelectorAll('.q-banner')].filter((b) => b.getClientRects().length).length }`)
    if (!bar.note.includes(NOTICE) ) throw new Error(`顶上写的是「${bar.note}」`)
    if (bar.word !== '用默认应用打开') throw new Error(`按钮写的是「${bar.word}」`)
    const n = host.sent('file.open', 'sidecar').length
    await p.clickJS(`return __q.centre(document.getElementById('qv-word'))`)
    await p.waitJS(`return !document.getElementById('qv-word').disabled`, 5000)
    const calls = host.sent('file.open', 'sidecar').slice(n)
    if (calls.length !== 1 || calls[0].workspaceId !== ro.id || path.resolve(ro.dir, calls[0].params.path) !== fs.realpathSync(docFile)) throw new Error('file.open did not carry the correct file and workspace')
    host.refusals.set('file.open', 'default app refused by fixture')
    try {
      await p.clickJS(`return __q.centre(document.getElementById('qv-word'))`)
      await p.waitJS(`return document.getElementById('qv-msg').textContent.includes('default app refused by fixture')`, 5000)
    } finally { host.refusals.delete('file.open') }
  })
  s.step('「用默认应用打开」带正确工作区和文件调用 file.open，宿主拒绝时页面显示原因（Q17）', err)

  // ---- Annotations at the top of the page (Q21).
  const pin = async (text, note, submit = true) => {
    await p.clickJS(`return __q.centre(document.querySelector('.quire .q-btn.q-pin'))`)
    await p.waitJS(`return document.querySelector('.quire').matches('.q-pinning')`, 5000)
    await p.dragJS(`const para = [...document.querySelectorAll('.qd-page > .qd-p')].find((x) => x.textContent.includes(${JSON.stringify(text)})); para.scrollIntoView({ block: 'center' }); const r = para.getBoundingClientRect(); return { x1: r.left + 4, y1: r.top + 3, x2: r.left + Math.min(r.width - 4, 220), y2: r.bottom - 3 }`)
    await p.waitJS(`return document.activeElement?.matches('.q-pin-in') && !!document.querySelector('.q-pinpop .q-pin-shot')`, 10000)
    await p.typeText(note)
    if (submit) await p.key('Enter')
  }
  const label = (n) => p.waitJS(`return document.getElementById('qv-pins-label')?.textContent === '下一条消息会带上这 ${n} 条标注' && document.querySelector('#qv-pins .qpd-pill')?.textContent.startsWith('${n} 条标注')`, 10000)
  detail = ''
  err = await attempt(async () => {
    await pin('响应时间', '甲：响应时间写清楚依据')
    await label(1)
    await pin('售后服务', '乙：这一条不要了')
    await label(2)
    const cards = await p.js(`document.querySelector('#qv-pins .qpd-tog').click(); await new Promise((r) => setTimeout(r, 300)); return [...document.querySelectorAll('#qv-pins .qpd-card')].map((c) => ({ where: c.querySelector('.qpd-where').textContent, note: c.querySelector('.qpd-note').textContent, thumb: !!c.querySelector('.qpd-thumb'), top: c.getBoundingClientRect().top, visible: c.getClientRects().length > 0 }))`)
    if (cards.length !== 2 || !cards.every((x) => x.visible && x.thumb && x.where.startsWith(DOC + ' · [p')) || cards[0].top < 0) throw new Error(`卡片是 ${JSON.stringify(cards)}`)
    detail = cards.map((x) => x.where + '：' + x.note).join('；')
  })
  s.step('标注显示在页面顶上：框选、写下意见，顶上多出一栏写着「下一条消息会带上这 N 条标注」，点开是带截图的卡片（Q21）', err, detail)
  await p.shot('alcove-pins.png')

  err = await attempt(async () => {
    await p.clickJS(`const c = [...document.querySelectorAll('#qv-pins .qpd-card')].find((x) => x.textContent.includes('乙：')); return __q.centre(c.querySelector('.qpd-btn[title="移除这条标注"]'))`)
    await label(1)
    await p.js(`document.querySelector('#qv-pins .qpd-tog').click(); return true`)
  })
  s.step('删掉一条标注：顶上的条数跟着变（Q21）', err)

  // ---- Following the file (Q19, Q20).
  err = await attempt(async () => {
    await p.js(`window.__mark = 'kept'; return true`)
    await gen('replace', docFile, '初稿', '二稿')
    await p.waitJS(`return document.querySelector('.qd-page').textContent.includes('二稿')`, 10000)
    const v = await p.js(`return { mark: window.__mark, old: document.querySelector('.qd-page').textContent.includes('初稿'), pics: [...document.querySelectorAll('.qd-page img.qd-img')].filter((i) => i.complete && i.naturalWidth > 0).length }`)
    if (v.mark !== 'kept') throw new Error('页面整页重载了')
    if (v.old || v.pics !== 2) throw new Error(`换内容之后：旧文字还在=${v.old}，图 ${v.pics} 张`)
  })
  s.step('文件变了：几秒内原地换成新内容，不整页重载，图还在（Q19）', err)

  err = await attempt(async () => {
    await pin('质保期', '丙：质保期和招标文件对一下', false)
    await gen('replace', docFile, '二稿', '三稿')
    await sleep(6000)
    const v = await p.js(`return { pop: !!document.querySelector('.q-pinpop'), draft: document.querySelector('.q-pin-in')?.value ?? '', swapped: document.querySelector('.qd-page').textContent.includes('三稿') }`)
    if (!v.pop || v.draft !== '丙：质保期和招标文件对一下') throw new Error(`标注框${v.pop ? '里的字变成了 ' + JSON.stringify(v.draft) : '没了'}`)
    if (v.swapped) throw new Error('标注框还开着，内容已经换了')
    await p.key('Enter')
    await label(2)
    await p.waitJS(`return document.querySelector('.qd-page').textContent.includes('三稿')`, 10000)
  })
  s.step('标注框开着时不换内容：文件又变了，6 秒里正在写的标注和页面都不动；标注加上之后才换（Q20）', err)

  // ---- The next typed message takes them, whichever session (Q22, Q23).
  let seen = ''
  err = await attempt(async () => {
    // A third annotation, made on the content as it is now.
    await pin('交货期', '丁：交货期改成 30 天')
    await label(3)
    model.script = []
    model.reply = '收到三条标注'
    const screenshots = await sendPins(host, index, ro, 'chat-another-task', '按标注改一下')
    seen = model.prompt
    const line = (who) => seen.split('\n').find((l) => l.includes(who)) ?? ''
    const next = (who) => { const ls = seen.split('\n'); const i = ls.findIndex((l) => l.includes(who)); return i < 0 ? '' : ls.slice(i, i + 3).join('\n') }
    for (const who of ['甲：', '丙：', '丁：']) if (!line(who).includes(DOC + ' · [p')) throw new Error(`模型没收到 ${who} 这条：${JSON.stringify(seen)}`)
    if (seen.includes('乙：')) throw new Error('删掉的那条也发出去了')
    if (!next('甲：').includes(MOVED) || !next('丙：').includes(MOVED)) throw new Error(`文件改过之前的标注没带上提醒：${JSON.stringify(seen)}`)
    if (next('丁：').includes(MOVED)) throw new Error('文件没再改过的那条也带了提醒')
    if (screenshots.length !== 3 || screenshots.some(({ file, bytes }) => !seen.includes(file) || !isImage(bytes) || !fs.readFileSync(file).equals(bytes))) {
      throw new Error('模型没有收到三张可读的标注截图路径')
    }
    await p.waitJS(`return !document.querySelector('#qv-pins .qpd') && !document.getElementById('qv-pins-label')?.textContent`, 10000)
  })
  s.step('下一条亲手输入的消息带走标注：在另一个会话里发消息，模型同一轮收到三条标注和三个截图路径；文件改过之前标的两条带着「编号可能已经错位，请按原文找」，之后标的那条没有；页面顶上的一栏随之消失（Q22、Q23）', err, clip(seen.split('\n').filter((l) => /^\d\. /.test(l)).join(' / '), 400))

  err = await attempt(async () => {
    await preview.stop()
    await p.waitJS(`const off = document.getElementById('qv-off'); return !!off && off.getClientRects().length > 0 && off.textContent.includes('预览已断开') && off.textContent.includes('打开预览')`, 15000)
  })
  s.step('边车退出后，页面显示「预览已断开」（Q24）', err)
  await p.shot('alcove-off.png')
}

async function mcpChecks (s, work, cleanup, pkg, host, main, ro, model) {
  const script = [DOC, SHEET, DECK].map((file) => call('office_preview', { file_path: file }))
  const first = host.sent('file.preview', 'mcp').length
  model.script = script
  const preview = await turn(work, main, model, cleanup, [pkg], '打开三份 Office 预览', 'previews', { hostEnv: host.env(main.id) })
  const files = host.sent('file.preview', 'mcp').slice(first)
  s.step('office_preview：Index 通过认证的宿主通道打开三种文件，工具结果没有预览地址（Q26、Q29）', preview.err ?? check(
    host.sent('host.hello', 'mcp').some((c) => c.workspaceId === main.id) &&
    files.length === script.length && files.every((f, i) => f.workspaceId === main.id && path.resolve(main.dir, f.params.path) === fs.realpathSync(path.join(main.dir, script[i].input.file_path))) &&
    model.results.every((r) => !r.isError && r.text.includes('Opened the preview') && !/https?:/.test(r.text)), 'MCP preview dispatch or result did not match'))

  model.script = [script[0]]
  const reason = 'the user has taken over the pane'
  host.refusals.set('file.preview', reason)
  try {
    const refused = await turn(work, main, model, cleanup, [pkg], '预览被宿主拒绝', 'refused', { hostEnv: host.env(main.id) })
    const r = model.results[0]
    s.step('宿主拒绝打开时，office_preview 返回原因（Q27）', refused.err ?? check(r && !r.isError && r.text.includes(reason) && !/https?:/.test(r.text), 'host refusal was not reported'))
  } finally { host.refusals.delete('file.preview') }

  const hostless = await turn(work, main, model, cleanup, [pkg], '没有宿主通道时请求预览', 'no-host')
  s.step('宿主通道缺失时，office_preview 明确报错（Q1、Q28）', hostless.err ?? check(model.results[0]?.isError && /host channel is unavailable/i.test(model.results[0].text), 'missing host did not become a tool error'))

  const outside = fs.readFileSync(path.join(work, 'outside.docx'))
  const escaped = [
    call('office_read', { file_path: '../outside.docx' }),
    call('office_read', { file_path: path.join(work, 'outside.docx') }),
    call('office_read', { file_path: 'link.docx' }),
    call('docx_edit', { file_path: 'link.docx', edits: [{ op: 'replace', find: '初稿', replace: '不应修改' }] }),
    call('docx_create', { file_path: 'other-workspace/escaped.docx', markdown: '不应写入' }),
    call('docx_create', { file_path: 'bad-image.docx', markdown: '![工作区外的图](link.png)' }),
    call('office_preview', { file_path: '../outside.docx' })
  ]
  const before = host.sent('file.preview', 'mcp').length
  model.script = escaped
  const denied = await turn(work, main, model, cleanup, [pkg], '检查文件及图片边界', 'confinement', { hostEnv: host.env(main.id) })
  s.step('MCP 拒绝越界读、写、预览和图片软链接，工作区外的文件未被改动（Q7）', denied.err ?? check(
    model.results.length === escaped.length && model.results.every((r) => r.isError && /outside the workspace/i.test(r.text)) &&
    host.sent('file.preview', 'mcp').length === before && fs.readFileSync(path.join(work, 'outside.docx')).equals(outside) &&
    !fs.existsSync(path.join(ro.dir, 'escaped.docx')) && !fs.existsSync(path.join(main.dir, 'bad-image.docx')),
    'boundary results: ' + model.results.map((r) => clip(r.text, 140)).join(' / ')))

  const mutation = call('docx_create', { file_path: 'blocked.docx', markdown: '不应写入' })
  model.script = [call('office_read', { file_path: DOC }), script[0], mutation]
  const readOnly = await turn(work, ro, model, cleanup, [pkg], '尝试只读工作区操作', 'readonly', { hostEnv: host.env(ro.id), readOnly: true })
  s.step('Index 只读工作区只向模型提供读取和预览，强行调用创建也失败（Q8）', readOnly.err ?? check(
    quireTools(model.tools).sort().join(',') === 'office_preview,office_read' && model.results.length === 3 &&
    model.results.slice(0, 2).every((r) => !r.isError) && model.results[2].isError &&
    !fs.existsSync(path.join(ro.dir, mutation.input.file_path)), 'Index read-only routing failed'))

  const err = await attempt(async () => {
    const home = fs.mkdtempSync(path.join(work, 'direct-mcp-'))
    const env = mcpConfig(home, ro, [pkg], host.env(ro.id), true)
    const { mcpServers } = JSON.parse(fs.readFileSync(env.ALCOVE_MCP_CONFIG))
    const [entry] = Object.values(mcpServers)
    const proc = startProcess(entry.command, entry.args, entry.cwd, home, entry.env, cleanup)
    try {
      const version = '2025-06-18'
      await proc.rpc.call('initialize', { protocolVersion: version, capabilities: {}, clientInfo: { name: 'quire-e2e', version: '1' } })
      proc.rpc.notify('notifications/initialized')
      const { tools } = await proc.rpc.call('tools/list', {})
      const hinted = tools.filter((t) => t.annotations?.readOnlyHint).map((t) => t.name).sort().join(',')
      const writeTools = tools.filter((t) => /_(create|edit)$/.test(t.name))
      if (hinted !== 'office_preview,office_read' || writeTools.length !== 6) throw new Error('Bad MCP readOnlyHint annotations')
      const original = fs.readFileSync(path.join(ro.dir, DOC))
      const before = fs.readdirSync(ro.dir).sort().join()
      for (const tool of writeTools) {
        const [kind] = tool.name.split('_')
        const args = { file_path: tool.name === 'docx_edit' ? DOC : 'forbidden.' + kind, markdown: '不应写入', edits: [] }
        const result = await proc.rpc.call('tools/call', { name: tool.name, arguments: args })
        if (!result.isError || !result.content.some((b) => /read-only/.test(b.text))) throw new Error(`${tool.name} did not enforce read-only mode`)
      }
      if (fs.readdirSync(ro.dir).sort().join() !== before || !fs.readFileSync(path.join(ro.dir, DOC)).equals(original)) throw new Error('Read-only MCP modified the workspace')
    } finally { await proc.stop() }
  })
  s.step('绕过 Index 直接调用 MCP 的六个写工具，全部因只读拒绝且磁盘无变化（Q8）', err)
}

async function restartChecks (s, work, cleanup, pkg, host, main, ro, sidecar, pageURL, chromeBin, token, send, gen, docFile, validPicture) {
  let browserError
  if (!chromeBin) {
    s.step('无头 Chrome 当窗格', new Error('没有找到 Chrome 或 Edge，请设置 QUIRE_E2E_CHROME'))
  } else {
    const err = await attempt(async () => {
      const model = await startModel(cleanup)
      const index = await startIndex(work, ro, model, cleanup, [pkg], { hostEnv: host.env(ro.id), readOnly: true })
      await readonlyBrowser(s, work, cleanup, host, ro, pageURL, gen, docFile, validPicture, chromeBin, sidecar, model, index)
    })
    if (err) browserError = err
  }
  if (browserError) s.step('只读浏览器检查运行到底', browserError)
  await sidecar.stop()

  const old = new URL(pageURL)
  const gone = await attempt(() => send(+old.port, 'GET', old.pathname + old.search))
  s.step('边车退出后旧地址停止服务，宿主丢弃注册（Q24）', check(!!gone && !host.registration, 'Old sidecar registration remains usable'))

  let restarted
  let post
  let err = await attempt(async () => {
    restarted = await host.startSidecar(pkg)
    const [, rawPort, nextToken] = templatePattern.exec(host.registration.url)
    if (nextToken === token) throw new Error('Sidecar reused its previous token')
    const port = +rawPort
    const headers = { origin: `http://127.0.0.1:${port}` }
    const url = new URL(host.url(DOC, ro.id))
    const page = await send(port, 'GET', url.pathname + url.search)
    const stale = await send(port, 'GET', old.pathname + old.search)
    if (page.status !== 200 || stale.status !== 404) throw new Error('Restarted sidecar rejected its new token or accepted the stale one')
    post = (name, body, id = ro.id) => send(port, 'POST', url.pathname + 'api/quire/' + name, {
      headers, body: { workspaceId: id, path: DOC, ...body }
    })
    const open = await post('open', {})
    if (open.status !== 200 || open.json.kind !== 'docx') throw new Error('Fresh sidecar cannot open the document')
  })
  if (!s.step('重启重新登记三种格式并换令牌，旧令牌被拒绝，新页面可读（Q4）', err)) return

  err = await attempt(async () => {
    const add = (note, id = ro.id) => post('pins', { op: 'add', pin: { path: DOC, where: '[p1]', note } }, id)
    await add('另一个工作区的待发标注', main.id)
    await add('已发送的标注')
    const sent = host.pins(ro.id)
    if (sent.length !== 1) throw new Error('missing staged pin')
    await add('发送后新加的标注')
    host.acknowledge(ro.id, sent)
    let remaining
    for (const end = Date.now() + 5000; Date.now() < end; await sleep(100)) {
      remaining = (await post('pins', {})).json?.items
      if (remaining?.length === 1 && remaining[0].note === '发送后新加的标注') break
    }
    if (remaining?.length !== 1 || remaining[0].note !== '发送后新加的标注') throw new Error('ack discarded a new pin or left a sent pin')
    host.acknowledge(ro.id)
    let count
    for (const end = Date.now() + 5000; Date.now() < end; await sleep(100)) {
      count = (await post('pins', {})).json?.items?.length
      if (count === 0) break
    }
    if (count !== 0 || (await post('pins', {}, main.id)).json?.items?.[0]?.note !== '另一个工作区的待发标注') {
      throw new Error('ack did not clear the right workspace')
    }
  })
  s.step('onClearPins 只清理已发送条目，待发新标注与另一工作区标注保留（Q21、Q22）', err)

  err = await attempt(async () => {
    const count = () => host.sent('pins.sync', 'sidecar').length
    host.refusals.set('pins.sync', 'temporary host refusal')
    try {
      const add = await post('pins', { op: 'add', pin: { path: DOC, where: '[p1]', note: '重试验证标注' } })
      if (add.status < 400 || !(await post('stat', {})).json?.syncError?.includes('temporary host refusal')) throw new Error('Pin refusal not reported')
    } finally { host.refusals.delete('pins.sync') }
    const before = count()
    await post('stat', {})
    if (count() <= before || host.pins(ro.id).length !== 1) throw new Error('stat did not retry refused pins')
    const stable = count()
    await post('stat', {})
    if (count() !== stable) throw new Error('idle stat re-sent accepted pins')
    host.refusals.set('pins.sync', 'clear temporarily refused')
    try {
      const clear = await post('pins', { op: 'clear' })
      if (clear.status < 400 || host.pins(ro.id).length !== 1) throw new Error('Expected a refused clear and the host pin still staged')
    } finally { host.refusals.delete('pins.sync') }
    await post('stat', {})
    if (host.pins(ro.id).length !== 0) throw new Error('stat did not retry the refused empty pin snapshot')
  })
  s.step('宿主拒绝 pins.sync 后，后续 stat 自动重发，包括清空为 0 条，并且成功后不重复发送', err)

  await restarted.stop()
  err = await attempt(async () => {
    await host.startSidecar(pkg, { ALCOVE_READ_ONLY: '1' })
    const url = new URL(host.url(DOC, main.id))
    const r = await send(+url.port, 'POST', url.pathname + 'api/quire/open', {
      headers: { origin: url.origin }, body: { workspaceId: main.id, path: DOC }
    })
    if (r.status !== 200 || r.json.writable !== false) throw new Error('Sidecar did not respect ALCOVE_READ_ONLY')
  })
  s.step('边车 ALCOVE_READ_ONLY=1 时，个人工作区也以只读打开（Q8）', err)
}
