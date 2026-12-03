// The preview in Alcove: real dsh with the plugin package and a stand-in for
// Alcove's bridge (fake-alcove, a dsh plugin that provides the alcoveHost
// service and writes down what quire asks of it). quire then serves its
// editor, read-only, on 127.0.0.1; a headless Chrome is the pane.
//
// What can go wrong, each with the step that would catch it:
//
// The service
//
//   Q1  without alcoveHost quire still listens on a port
//       → "没有 alcoveHost：不起服务"
//   Q2  with alcoveHost it does not register .docx, or the address it
//       registers does not open
//       → "拿到 alcoveHost：登记 .docx" and every later step
//   Q3  it listens beyond 127.0.0.1
//       → "只监听 127.0.0.1"
//   Q4  the token is not 128 random bits, or is the same on the next start
//       → "登记的地址带 32 位十六进制令牌" and "重启后令牌和端口都换了"
//   Q5  a route answers without the token, or with a wrong one
//       → "令牌不对：每个接口都不认"
//   Q6  another web page can use the service with the right token: a request
//       from another origin, under another host name (DNS rebinding), or a
//       cross-site subresource or frame
//       → "来源不对：不放行"
//   Q7  it opens files outside the workspace (.., absolute, a link out), or
//       files that are not Word documents
//       → "只开工作区里的 Word 文件"
//   Q8  the preview can change the file (save, undo, new, copy answer)
//       → "只读：改文件的接口都不给"
//
// Pictures by address
//
//   Q10 pictures still ride inline in the document data
//       → "图按地址给"
//   Q11 a picture's address gives no picture, another one, or the wrong type
//       → same step: each address returns the bytes of a picture in the file
//   Q12 the address does not follow the content: an unrelated edit renames
//       every picture, and the browser's cache is useless
//       → "改了文字：图的地址不变"
//   Q13 pictures the document no longer has stay in memory for good
//       → "删掉一张图：它的地址失效，留下的还在"
//   Q14 in dsh web pictures became addresses too (there is no route for
//       them there, so they would all break)
//       → web suite, "文档：粘贴一张图片…": the pictures are data: and drawn
//
// The page
//
//   Q15 the page does not come up (React missing, client.js not found, the
//       content policy blocks the editor)
//       → "页面在窄窗格里打开"
//   Q16 the text can be edited
//       → same step, and "只读" above
//   Q17 the notice or the "用 Word 打开" button is missing, or the button
//       does not reach the host
//       → "顶上的提示和「用 Word 打开」"
//   Q18 in a narrow pane the navigation and comment panes open and squeeze
//       the paper away; print and export still show
//       → "页面在窄窗格里打开"
//   Q19 the page does not follow the file, or follows it by reloading
//       → "文件变了：原地换内容"
//   Q20 the content is swapped while an annotation is being written
//       → "标注框开着时不换内容"
//   Q21 an annotation does not show at the top of the page, cannot be
//       removed, or the count is wrong
//       → "标注显示在页面顶上" and "删掉一条标注"
//   Q24 the page says nothing when its server is gone
//       → "运行时退出：页面显示预览已断开"
//
// Annotations to the agent
//
//   Q22 the next typed message does not carry them, in whichever session of
//       the workspace it is sent, or their pictures are lost
//       → "下一条亲手输入的消息带走标注"
//   Q23 an annotation made before the file changed goes out without the
//       warning that its numbers may have moved, or one made after gets it
//       → same step
//
// office_preview
//
//   Q26 in Alcove it still writes an HTML file, or its result carries the
//       page's address (the token would enter the conversation)
//       → "office_preview：请宿主开窗格"
//   Q27 the host refuses (the user holds the pane) and the tool fails
//       → "宿主不让开：只在返回里说明"
//   Q28 outside Alcove its behaviour changed
//       → "没有 alcoveHost：office_preview 照旧写 HTML", and the vanilla suite
//   Q29 Excel and PowerPoint files, which the pane does not preview yet,
//       stop getting their HTML preview in Alcove
//       → "office_preview：表格照旧写 HTML"
//
// The package
//
//   Q30 package.json lacks the alcove field Alcove installs by, or the
//       page's files are not among those published
//       → "package.json：alcove 字段与随包文件"
import { spawnSync } from 'node:child_process'
import crypto from 'node:crypto'
import fs from 'node:fs'
import http from 'node:http'
import path from 'node:path'
import { Chrome, Page, chromePath } from './chrome.mjs'
import {
  Cleanup, Dsh, E2E, ROOT, attempt, chart, check, clip, findDsh, packDir, packPlugin, run, shortTemp, sleep, startModel, unzip, which
} from './harness.mjs'

const DOC = '标书/投标文件-审阅稿 +1.docx'
const NOTICE = '示意分页，页眉页脚按最后一节显示，表格里的图不显示，页码以 Word 为准'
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
    req.on('error', reject)
    req.end(data)
  })
}

// hostLog reads what quire asked of the stand-in host.
function hostLog (file) {
  try {
    return fs.readFileSync(file, 'utf8').split('\n').filter(Boolean).map((l) => JSON.parse(l))
  } catch { return [] }
}

async function waitLog (file, pick, limit = 20000) {
  for (const end = Date.now() + limit; Date.now() < end; await sleep(100)) {
    const hit = hostLog(file).filter(pick).pop()
    if (hit) return hit
  }
  throw new Error(`宿主 ${limit / 1000} 秒内没有收到预期的调用；收到的是 ${JSON.stringify(hostLog(file).map((l) => l.method))}`)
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
  const dshBin = findDsh()
  const chromeBin = chromePath()
  if (!dshBin || !chromeBin) {
    s.step('找到 dsh 和 Chrome', new Error(`缺少 dsh=${JSON.stringify(dshBin)} chrome=${JSON.stringify(chromeBin)}`))
    return
  }
  const lib = path.join(ROOT, 'plugin', 'lib')
  const work = shortTemp(cleanup)
  const ws = path.join(work, 'ws')
  const docFile = path.join(ws, DOC)
  const log = path.join(work, 'host.jsonl')
  fs.mkdirSync(path.dirname(docFile), { recursive: true })
  const d = new Dsh(dshBin, work)
  const model = await startModel(cleanup)
  const gen = (...args) => run({}, work, process.execPath, [path.join(E2E, 'gen', 'bid.mjs'), lib, ...args])

  let ver = ''
  let detail = ''
  let err = await attempt(async () => {
    chart(path.join(ws, 'a.png'))
    chart(path.join(ws, 'b.png'), [[40, [0x2e, 0x7d, 0x32]], [150, [0x2e, 0x7d, 0x32]], [90, [0xc6, 0x28, 0x28]]])
    await gen('make', ws, DOC)
    fs.copyFileSync(docFile, path.join(work, 'outside.docx'))
    fs.symlinkSync(path.join(work, 'outside.docx'), path.join(ws, 'link.docx'))
    const quire = packPlugin(work)
    const host = packDir(path.join(E2E, 'fake-alcove'), path.join(work, 'fake-alcove.tgz'))
    ver = (await d.install('quire-plain', quire)).ver
    // As Alcove assembles a profile: the bridge first, then the plugins.
    const got = await d.install('quire-alcove', host, quire)
    if (!got.dump.includes('id: quire') || !got.dump.includes('id: quire-e2e-alcove')) throw new Error('quire or the stand-in host is missing from dump-config')
  })
  if (!s.step('准备：一份带两张图和一条批注的审阅稿；两个 profile，一个只有 quire，一个另装了代替 Alcove bridge 的假宿主', err, 'dsh ' + ver)) return

  // ---- Without alcoveHost (Q1, Q28).
  let plain
  err = await attempt(async () => {
    plain = await d.start('quire-plain', ws, model, cleanup)
    model.script = [call('office_preview', { file_path: DOC })]
    await plain.prompt('main-plain', '预览一下')
    const got = model.results[0]
    if (!got || got.isError || !got.text.includes('Wrote the preview')) throw new Error(`office_preview 返回 ${JSON.stringify(got)}`)
  })
  s.step('没有 alcoveHost：office_preview 照旧写 HTML（Q28）', err)
  const heard = plain ? listeners(plain.pid) : undefined
  if (heard === undefined) s.step('没有 alcoveHost：不起服务（Q1）', new Error('这台机器没有 lsof，没法看进程监听了哪些端口'))
  else s.step('没有 alcoveHost：不起服务，dsh 进程没有监听任何端口（Q1）', check(heard.length === 0, `监听着 ${heard.join(' ')}`))
  await plain?.stop()

  // ---- With alcoveHost: the registration (Q2, Q3, Q4).
  let al
  let reg
  let port = 0
  let token = ''
  err = await attempt(async () => {
    al = await d.start('quire-alcove', ws, model, cleanup, { QUIRE_E2E_HOST_LOG: log })
    reg = await waitLog(log, (l) => l.method === 'registerPreview')
    const m = /^http:\/\/127\.0\.0\.1:(\d+)\/([0-9a-f]{32})\/\?file=\{path\}$/.exec(reg.args?.url ?? '')
    if (!m || JSON.stringify(reg.args.extensions) !== '[".docx"]') throw new Error(`登记的是 ${JSON.stringify(reg.args)}`)
    port = +m[1]
    token = m[2]
  })
  if (!s.step('拿到 alcoveHost：登记 .docx，地址是 http://127.0.0.1:端口/<32 位十六进制令牌>/?file={path}（Q2、Q4）', err)) return
  const on = listeners(al.pid)
  if (on === undefined) s.step('只监听 127.0.0.1（Q3）', new Error('这台机器没有 lsof'))
  else s.step('只监听 127.0.0.1（Q3）', check(on.length === 1 && on[0] === `127.0.0.1:${port}`, `监听着 ${on.join(' ')}`), on.join(' '))

  const origin = `http://127.0.0.1:${port}`
  const base = `/${token}/`
  const same = { origin }
  const open = (file, headers = same) => request(port, 'POST', base + 'api/quire/open', { headers, body: { sessionId: 'x', path: file } })
  const pageURL = `${origin}${base}?file=${encodeURIComponent(DOC)}`

  // ---- The token (Q5).
  err = await attempt(async () => {
    const bad = token.replace(/.$/, (c) => c === '0' ? '1' : '0')
    const cases = [
      ['GET', `/${bad}/`], ['GET', `/${bad}/client.js`], ['POST', `/${bad}/api/quire/open`], ['GET', `/${bad}/api/quire/image?k=0`],
      ['POST', `/${bad}/api/quire/pins`], ['POST', `/${bad}/api/quire/stat`], ['POST', `/${bad}/api/quire/external`],
      ['GET', '/'], ['GET', '/client.js'], ['POST', '/api/quire/open'], ['GET', `/${token}`], ['GET', `/${token.slice(0, 16)}/`]
    ]
    for (const [method, p] of cases) {
      const r = await request(port, method, p, { headers: same, body: method === 'POST' ? { sessionId: 'x', path: DOC } : undefined })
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
    const cases = [['..', '../outside.docx', 403], ['绝对路径', path.join(work, 'outside.docx'), 403], ['指到外面的链接', 'link.docx', 403], ['不是 Word 文件', 'a.png', 415], ['不存在', '没有.docx', 404], ['空', '', 400]]
    for (const [name, file, want] of cases) {
      const r = await open(file)
      if (r.status !== want || r.json?.model) throw new Error(`${name}：答了 ${r.status}`)
    }
  })
  s.step('只开工作区里的 Word 文件：..、绝对路径、指到外面的链接、别的类型都不开（Q7）', err)

  // ---- Read-only (Q8), and the document as the page gets it.
  let first
  err = await attempt(async () => {
    const before = sha(fs.readFileSync(docFile))
    first = await open(DOC)
    if (first.json?.kind !== 'docx' || first.json.writable !== false || !first.json.why) throw new Error(`打开的结果 ${clip(first.bytes.toString(), 200)}`)
    for (const name of ['save', 'undo', 'redo', 'new', 'copy', 'print']) {
      const r = await request(port, 'POST', base + 'api/quire/' + name, { headers: same, body: { sessionId: 'x', path: DOC, version: first.json.version, ops: [{ op: 'para', block: 'p2', runs: [{ t: 'text', text: '改掉' }] }], kind: 'docx', name: '新文件' } })
      if (r.status !== 403 || r.json?.error?.code !== 'read-only') throw new Error(`${name} 答了 ${r.status} ${clip(r.bytes.toString(), 120)}`)
    }
    if (sha(fs.readFileSync(docFile)) !== before || fs.readdirSync(path.dirname(docFile)).length !== 1) throw new Error('文件被改了，或者旁边多出了文件')
  })
  s.step('只读：文档以 writable:false 打开，保存、撤销、重做、新建、另存、打印的接口都答 403，文件一个字节没变（Q8、Q16）', err)

  // ---- Pictures by address (Q10 to Q13).
  let pics = []
  err = await attempt(async () => {
    const text = first.bytes.toString('utf8')
    pics = pictures(first.json.model)
    if (text.includes('data:image')) throw new Error('文档数据里还有整张内嵌的图')
    if (pics.length !== 2 || !pics.every((p) => /^api\/quire\/image\?k=[0-9a-f]{24}$/.test(p.src ?? ''))) throw new Error(`图的地址是 ${JSON.stringify(pics.map((p) => p.src))}`)
    if (pics[0].src === pics[1].src) throw new Error('两张不同的图得到了同一个地址')
    const media = new Set(unzip(fs.readFileSync(docFile)).filter((e) => e.name.startsWith('word/media/')).map((e) => sha(e.data())))
    for (const p of pics) {
      const r = await request(port, 'GET', base + p.src, {})
      if (r.status !== 200 || r.headers['content-type'] !== 'image/png' || !media.has(sha(r.bytes))) throw new Error(`${p.src} 答了 ${r.status} ${r.headers['content-type']}，${r.bytes.length} 字节，不是文件里的图`)
      if (!/immutable/.test(r.headers['cache-control'] ?? '')) throw new Error('图没有带上可以一直缓存的响应头')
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
    await gen('make', ws, DOC)
  })
  s.step('删掉一张图：它的地址失效，留下的还在（Q13）', err)

  // ---- The page, in a pane-sized Chrome.
  let c
  err = await attempt(async () => { c = await Chrome.start(chromeBin, work, cleanup) })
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
  const shown = (text) => p.js(`return document.querySelector('.qd-page').textContent.includes(${JSON.stringify(text)})`)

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
    if (!v.pics.every((u) => u.startsWith(base + 'api/quire/image?k='))) throw new Error(`图的地址 ${JSON.stringify(v.pics)}`)
    if (v.errs.length) throw new Error(`页面报错：${v.errs.join('；')}`)
    detail = `纸张 ${v.sheet} 像素宽；${v.status}`
  })
  s.step('页面在窄窗格里打开（580 像素宽）：正文不能编辑，导航窗格和批注栏收着，没有打印和导出 PDF，标注按钮在，纸张没被挤掉（Q15、Q16、Q18）', err, detail)
  await p.shot('alcove-narrow.png')

  err = await attempt(async () => {
    const bar = await p.js(`return { note: document.getElementById('qv-note')?.textContent ?? '', word: document.getElementById('qv-word')?.textContent ?? '', banner: [...document.querySelectorAll('.q-banner')].filter((b) => b.getClientRects().length).length }`)
    if (!bar.note.includes(NOTICE) || !bar.note.includes('只读')) throw new Error(`顶上写的是「${bar.note}」`)
    if (bar.word !== '用 Word 打开') throw new Error(`按钮写的是「${bar.word}」`)
    const n = hostLog(log).length
    await p.clickJS(`return __q.centre(document.getElementById('qv-word'))`)
    const got = await waitLog(log, (l) => l.method === 'openFile', 5000)
    if (got.args?.path !== DOC || hostLog(log).length !== n + 1) throw new Error(`宿主收到 ${JSON.stringify(got.args)}`)
  })
  s.step('顶上的提示和「用 Word 打开」：点按钮，宿主收到 openFile，路径是这份文件在工作区里的相对路径（Q17）', err)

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
    await al.prompt('chat-another-task', '按标注改一下')
    seen = model.prompt
    const line = (who) => seen.split('\n').find((l) => l.includes(who)) ?? ''
    const next = (who) => { const ls = seen.split('\n'); const i = ls.findIndex((l) => l.includes(who)); return i < 0 ? '' : ls.slice(i, i + 3).join('\n') }
    for (const who of ['甲：', '丙：', '丁：']) if (!line(who).includes(DOC + ' · [p')) throw new Error(`模型没收到 ${who} 这条：${JSON.stringify(seen)}`)
    if (seen.includes('乙：')) throw new Error('删掉的那条也发出去了')
    if (!next('甲：').includes(MOVED) || !next('丙：').includes(MOVED)) throw new Error(`文件改过之前的标注没带上提醒：${JSON.stringify(seen)}`)
    if (next('丁：').includes(MOVED)) throw new Error('文件没再改过的那条也带了提醒')
    if (model.images !== 3) throw new Error(`模型应收到 3 张截图，实际 ${model.images} 张`)
    await p.waitJS(`return !document.querySelector('#qv-pins .qpd') && !document.getElementById('qv-pins-label')?.textContent`, 10000)
  })
  s.step('下一条亲手输入的消息带走标注：在另一个会话里发消息，模型同一轮收到三条标注和三张截图；文件改过之前标的两条带着「编号可能已经错位，请按原文找」，之后标的那条没有；页面顶上的一栏随之消失（Q22、Q23）', err, clip(seen.split('\n').filter((l) => /^\d\. /.test(l)).join(' / '), 400))

  // ---- office_preview (Q26, Q27, Q29).
  detail = ''
  err = await attempt(async () => {
    const n = hostLog(log).filter((l) => l.method === 'openPane').length
    model.script = [call('office_preview', { file_path: DOC })]
    model.reply = 'done'
    await al.prompt('chat-preview-1', '打开预览')
    const got = model.results[0]
    const panes = hostLog(log).filter((l) => l.method === 'openPane')
    if (panes.length !== n + 1) throw new Error(`宿主收到 ${panes.length - n} 次 openPane`)
    const u = new URL(panes.at(-1).args.url)
    if (u.origin !== origin || u.pathname !== base || u.searchParams.get('file') !== DOC) throw new Error(`请宿主打开的是别的地址（文件参数 ${JSON.stringify(u.searchParams.get('file'))}）`)
    if (!got || got.isError) throw new Error(`office_preview 返回 ${JSON.stringify(got)}`)
    if (got.text.includes('127.0.0.1') || got.text.includes(token) || got.text.includes('Wrote the preview') || /https?:/.test(got.text)) throw new Error(`返回里带了地址或者还在写 HTML：${got.text}`)
    detail = got.text
  })
  s.step('office_preview：请宿主把窗格开到这份文件的预览页，返回里不带地址，也不再写 HTML 文件（Q26）', err, detail)

  detail = ''
  err = await attempt(async () => {
    fs.writeFileSync(log + '.refuse', 'the user has taken over the pane')
    model.script = [call('office_preview', { file_path: DOC })]
    await al.prompt('chat-preview-2', '打开预览')
    fs.rmSync(log + '.refuse')
    const got = model.results[0]
    if (!got || got.isError || !got.text.includes('the user has taken over the pane') || got.text.includes(token)) throw new Error(`office_preview 返回 ${JSON.stringify(got)}`)
    detail = got.text
  })
  s.step('宿主不让开：工具不报错，只在返回里说明原因（Q27）', err, detail)

  err = await attempt(async () => {
    const n = hostLog(log).filter((l) => l.method === 'openPane').length
    await gen('sheet', path.join(ws, '报价.xlsx'))
    model.script = [call('office_preview', { file_path: '报价.xlsx' })]
    await al.prompt('chat-preview-3', '预览报价')
    const got = model.results[0]
    if (!got || got.isError || !got.text.includes('Wrote the preview')) throw new Error(`office_preview 返回 ${JSON.stringify(got)}`)
    if (hostLog(log).filter((l) => l.method === 'openPane').length !== n) throw new Error('为表格也请宿主开了窗格')
  })
  s.step('office_preview：表格照旧写 HTML（Q29）', err)

  // ---- The server goes with the runtime (Q24, Q4).
  err = await attempt(async () => {
    await al.stop()
    await p.waitJS(`const off = document.getElementById('qv-off'); return !!off && off.getClientRects().length > 0 && off.textContent.includes('预览已断开') && off.textContent.includes('打开预览')`, 15000)
  })
  s.step('运行时退出：页面顶上显示「预览已断开，说「打开预览」重开」（Q24）', err)
  await p.shot('alcove-off.png')

  err = await attempt(async () => {
    fs.rmSync(log, { force: true })
    const again = await d.start('quire-alcove', ws, model, cleanup, { QUIRE_E2E_HOST_LOG: log, QUIRE_E2E_HOST_SYNC: '1' })
    try {
      const r2 = await waitLog(log, (l) => l.method === 'registerPreview')
      const m = /^http:\/\/127\.0\.0\.1:(\d+)\/([0-9a-f]{32})\/\?file=\{path\}$/.exec(r2.args?.url ?? '')
      if (!m) throw new Error(`登记的是 ${JSON.stringify(r2.args)}`)
      if (m[2] === token) throw new Error('两次启动的令牌一样')
      const p2 = +m[1]
      const b2 = `/${m[2]}/`
      const h2 = { origin: `http://127.0.0.1:${p2}` }

      // Verify syncPins retry on failure: both when adding a pin AND when clearing to empty!
      fs.writeFileSync(log + '.refuse-sync', 'temporary bridge error')
      const addRes = await request(p2, 'POST', b2 + 'api/quire/pins', {
        headers: h2,
        body: { op: 'add', pin: { path: DOC, where: '[p1]', note: '重试验证标注' } }
      })
      if (addRes.status !== 200 || addRes.json?.items?.length !== 1) throw new Error(`add 返回 ${addRes.status}`)
      // Wait for initial refused syncPins attempt
      await waitLog(log, (l) => l.method === 'syncPins' && l.args?.items?.length === 1, 5000)
      fs.rmSync(log + '.refuse-sync', { force: true })
      const beforeRetryCount = hostLog(log).filter((l) => l.method === 'syncPins').length
      await request(p2, 'POST', b2 + 'api/quire/stat', { headers: h2, body: { path: DOC } })
      await waitLog(log, (l) => l.method === 'syncPins' && hostLog(log).filter((x) => x.method === 'syncPins').length > beforeRetryCount, 5000)

      // Once synced, an idle stat must NOT re-send syncPins
      await sleep(100)
      const steadyCount = hostLog(log).filter((l) => l.method === 'syncPins').length
      await request(p2, 'POST', b2 + 'api/quire/stat', { headers: h2, body: { path: DOC } })
      await sleep(100)
      if (hostLog(log).filter((l) => l.method === 'syncPins').length !== steadyCount) {
        throw new Error('已同步成功后空闲 stat 仍在重复发送 syncPins')
      }

      // Now fail syncPins on clear (empty items) and verify stat retries clearing too!
      fs.writeFileSync(log + '.refuse-sync', 'temporary bridge error on clear')
      await request(p2, 'POST', b2 + 'api/quire/pins', { headers: h2, body: { op: 'clear' } })
      await waitLog(log, (l) => l.method === 'syncPins' && Array.isArray(l.args?.items) && l.args.items.length === 0, 5000)
      const failedClearCount = hostLog(log).filter((l) => l.method === 'syncPins').length
      fs.rmSync(log + '.refuse-sync', { force: true })
      await request(p2, 'POST', b2 + 'api/quire/stat', { headers: h2, body: { path: DOC } })
      await waitLog(log, (l) => l.method === 'syncPins' && hostLog(log).filter((x) => x.method === 'syncPins').length > failedClearCount && l.args?.items?.length === 0, 5000)
    } finally {
      fs.rmSync(log + '.refuse-sync', { force: true })
      await again.stop()
    }
  })
  s.step('重启后令牌换了，且 syncPins 失败时后续 stat 自动补发（含清空至 0 条，Q4）', err)

  // ---- The package (Q30).
  err = await attempt(async () => {
    const pj = JSON.parse(fs.readFileSync(path.join(ROOT, 'plugin', 'package.json'), 'utf8'))
    const a = pj.alcove
    if (a?.protocol !== 1 || typeof a.host !== 'string' || !a.host || JSON.stringify(a.previews) !== '[".docx"]' || JSON.stringify(a.profiles) !== '["personal"]' || !Array.isArray(a.capabilities)) throw new Error(`alcove 字段是 ${JSON.stringify(a)}`)
    const served = ['lib/preview/index.html', 'lib/preview/boot.js', 'lib/preview/react.production.min.js', 'lib/preview/react-dom.production.min.js', 'lib/preview/LICENSE-react', 'lib/client.js', 'lib/preview-host.js']
    for (const f of served) {
      if (!fs.existsSync(path.join(ROOT, 'plugin', f))) throw new Error(`缺少 ${f}`)
      if (!pj.files.some((x) => f === x || f.startsWith(x + '/'))) throw new Error(`${f} 不在 package.json 的 files 里，发布时会漏掉`)
    }
  })
  s.step('package.json：alcove 字段声明 protocol 1、personal、previews [".docx"]；页面用到的文件都在随包发布的 files 里（Q30）', err)
}
