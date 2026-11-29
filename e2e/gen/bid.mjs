// The files of the alcove run, written with quire's own engine:
//   node bid.mjs LIB make WS REL          a review draft with two pictures and a comment
//   node bid.mjs LIB replace FILE A B     replace text, as the Agent would between looks
//   node bid.mjs LIB drop-picture FILE T  delete the block with the picture captioned T
//   node bid.mjs LIB sheet FILE           a small workbook
import fs from 'node:fs'
import path from 'node:path'
const [lib, cmd, ...args] = process.argv.slice(2)
const { createDocx, editDocx, readDocx } = await import(path.join(lib, 'docx.js'))
const { createXlsx } = await import(path.join(lib, 'xlsx.js'))

// Written the way quire writes: a temp file beside it, then a rename.
function write (file, buf) {
  const tmp = file + '.tmp-e2e'
  fs.writeFileSync(tmp, buf)
  fs.renameSync(tmp, file)
}

if (cmd === 'make') {
  const [ws, rel] = args
  const io = { loadImage: async (p) => fs.readFileSync(path.resolve(ws, p)) }
  const md = `# 投标文件（初稿）

## 一、技术方案

本项目的响应时间不超过 15 分钟，由驻场工程师负责。

![图一](a.png)

## 二、商务响应

售后服务按招标文件第三章执行。

质保期为三年，自验收合格之日起算。

交货期为合同签订后 45 天。

| 项目 | 响应 |
| --- | --- |
| 付款方式 | 完全响应 |
| 交货地点 | 完全响应 |

![图二](b.png)

## 三、附件

以上内容以正式盖章版本为准。
`
  let buf = (await createDocx(md, io)).buffer
  buf = (await editDocx(buf, [{ op: 'comment', block: 'p3', text: '响应时间请与技术部确认', author: '专员' }], io)).buffer
  write(path.join(ws, rel), buf)
} else if (cmd === 'replace') {
  const [file, find, replace] = args
  write(file, (await editDocx(fs.readFileSync(file), [{ op: 'replace', find, replace, all: true }], {})).buffer)
} else if (cmd === 'drop-picture') {
  const [file, caption] = args
  const buf = fs.readFileSync(file)
  const line = readDocx(buf, {}).split('\n').find((l) => l.includes(caption) && /^\[p\d+\]/.test(l))
  if (!line) throw new Error(`no block with the picture ${caption}`)
  write(file, (await editDocx(buf, [{ op: 'delete', blocks: [/^\[(p\d+)\]/.exec(line)[1]] }], {})).buffer)
} else if (cmd === 'sheet') {
  write(args[0], createXlsx([{ name: '报价', header: true, rows: [['项目', '单价'], ['服务器', 8000]] }]).buffer)
} else {
  throw new Error(`unknown command ${cmd}`)
}
