// Capture a sample workspace in the standalone editor into e2e/report/shots/.
// node e2e/shots.mjs    (Chrome or Edge, npm and tar)
import fs from 'node:fs'
import path from 'node:path'
import { Chrome, Page, chromePath } from './chrome.mjs'
import { Cleanup, E2E, REPORT, chart, run, shortTemp, sleep } from './harness.mjs'
import { pack } from './index-runtime.mjs'
import { fakeHost, workspace } from './host.mjs'
import { opener } from './web.mjs'

const OUT = path.join(REPORT, 'shots')

const cleanup = new Cleanup()
try {
  await shots()
} finally {
  await cleanup.run()
}

async function shots () {
  const chromeBin = chromePath()
  if (!chromeBin) throw new Error('没有找到 Chrome 或 Edge，请设置 QUIRE_E2E_CHROME')
  const work = shortTemp(cleanup)
  const ws = path.join(work, '季度经营')
  fs.mkdirSync(ws, { recursive: true })
  const root = workspace('shots', ws)
  const pkg = await pack(work)

  chart(path.join(ws, 'chart.png'))
  await run({}, work, process.execPath, [path.join(E2E, 'gen', 'demo.mjs'), pkg.lib, ws])
  const host = await fakeHost(work, cleanup, root)
  await host.startSidecar(pkg)
  const c = await Chrome.start(chromeBin, work, cleanup)
  await c.send(c.session, 'Emulation.setDeviceMetricsOverride', { width: 1440, height: 900, deviceScaleFactor: 2, mobile: false })
  const p = new Page(c)
  const open = opener(c, host, root)
  fs.mkdirSync(OUT, { recursive: true })
  const shot = async (name) => {
    await sleep(600)
    const { data } = await c.send(c.session, 'Page.captureScreenshot', { format: 'webp', quality: 88 })
    fs.writeFileSync(path.join(OUT, name), Buffer.from(data, 'base64'))
    console.log('wrote e2e/report/shots/' + name)
  }
  const full = async (on) => {
    if (await p.js(`return __q.cur().matches('.q-full')`) !== on) await p.clickJS(`return __q.centre(__q.cur().querySelector('button[title="全屏"], button[title^="退出全屏"]'))`)
    await sleep(800)
  }

  // Overview: the report with its annotation dock open.
  await open('季度报告.docx')
  await p.waitJS(`return !!__q.cur()?.querySelector('.qd-page')`, 20000)
  await sleep(1000)
  await p.clickJS(`return __q.centre(__q.cur().querySelector('.q-btn.q-pin'))`)
  await p.waitJS(`return __q.cur().matches('.q-pinning')`, 5000)
  await p.dragJS(`const q = [...__q.cur().querySelectorAll('.qd-page > .qd-p')].find((x) => x.textContent.startsWith('华东区受益')); q.scrollIntoView({ block: 'center' }); const r = q.getBoundingClientRect(); return { x1: r.left - 4, y1: r.top - 4, x2: r.right + 4, y2: r.bottom + 4 }`)
  await p.waitJS(`return document.activeElement?.matches('.q-pin-in')`, 5000)
  await p.typeText('华北增速放缓这里展开一点，补上推迟订单的金额和预计确认时间')
  await p.key('Enter')
  await p.waitJS(`return __q.pins().length === 1`, 10000)
  await p.clickJS(`return __q.centre(document.querySelector('.qpd-pill'))`)
  await p.waitJS(`return !document.querySelector('.qpd-list').hidden`, 5000)
  await sleep(5000) // the "added" notice fades
  await shot('overview.webp')

  // Each editor in focus mode.
  await open('预算.xlsx')
  await p.waitJS(`return !!__q.cur()?.querySelector('.qx-canvas')`, 20000)
  await full(true)
  await p.goCell('E11')
  await shot('xlsx.webp')
  await full(false)

  await open('季度报告.docx')
  await p.waitJS(`return !!__q.cur()?.querySelector('.qd-page')`, 20000)
  await full(true)
  await p.js(`const r = __q.cur().querySelector('.q-zoom-r'); r.value = '100'; r.dispatchEvent(new Event('input')); __q.cur().querySelector('.qd-page').scrollIntoView({ block: 'start' }); return true`)
  await p.clickJS(`return __q.centre([...__q.cur().querySelectorAll('.qd-nav-i')].find((x) => x.textContent === '一、分区经营情况'))`)
  await shot('docx.webp')
  await full(false)

  await open('经营回顾.pptx')
  await p.waitJS(`return __q.cur()?.querySelectorAll('.qp-thumb').length === 5`, 20000)
  await full(true)
  await p.clickJS(`return __q.centre(__q.cur().querySelectorAll('.qp-thumb')[1])`)
  await p.clickJS(`return __q.centre(__q.cur().querySelector('.qp-stage .slide [data-k="2"]'))`)
  await shot('pptx.webp')
}
