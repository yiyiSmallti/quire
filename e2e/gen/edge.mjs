// A small document for edge cases the tender does not hold, built on a
// document the engine itself creates: a table between two paragraphs (to
// bookmark around and delete), a run with two text elements and a tab after
// them and another with nothing after them (to replace across and
// highlight), and a two-level list whose second
// level has a start override (to number after the first level moves on).
// node edge.mjs LIB FILE
import fs from 'node:fs'
import path from 'node:path'
const [lib, file] = process.argv.slice(2)
const { createDocx } = await import(path.join(lib, 'docx.js'))
const { Package, REL } = await import(path.join(lib, 'pkg.js'))
const { parse } = await import(path.join(lib, 'xml.js'))

const W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main'
const p = (t) => `<w:p><w:r><w:t>${t}</w:t></w:r></w:p>`
const tbl = '<w:tbl><w:tblPr><w:tblW w:w="0" w:type="auto"/></w:tblPr><w:tblGrid><w:gridCol w:w="4000"/></w:tblGrid><w:tr><w:tc><w:tcPr><w:tcW w:w="4000" w:type="dxa"/></w:tcPr><w:p><w:r><w:t>表格里的字</w:t></w:r></w:p></w:tc></w:tr></w:tbl>'
const item = (lvl, t) => `<w:p><w:pPr><w:numPr><w:ilvl w:val="${lvl}"/><w:numId w:val="71"/></w:numPr></w:pPr><w:r><w:t>${t}</w:t></w:r></w:p>`
const body = [
  p('表格前一段'), // p1
  tbl, // t1
  p('表格后一段'), // p2
  '<w:p><w:r><w:t>ab</w:t><w:t>cd</w:t><w:tab/><w:t>ef</w:t></w:r></w:p>', // p3
  // p4–p8: levels 0 1 1 0 1
  item(0, '甲'), item(1, '甲一'), item(1, '甲二'), item(0, '乙'), item(1, '乙一'),
  '<w:p><w:r><w:t>gh</w:t><w:t>ij</w:t></w:r></w:p>' // p9: two text elements and nothing after
]
const lvl = (i, text) => `<w:lvl w:ilvl="${i}"><w:start w:val="1"/><w:numFmt w:val="decimal"/><w:lvlText w:val="${text}"/></w:lvl>`
const numbering = `<w:abstractNum w:abstractNumId="71">${lvl(0, '%1')}${lvl(1, '%1.%2')}</w:abstractNum>` +
  '<w:num w:numId="71"><w:abstractNumId w:val="71"/><w:lvlOverride w:ilvl="1"><w:startOverride w:val="5"/></w:lvlOverride></w:num>'

const pkg = Package.fromBuffer((await createDocx('x')).buffer)
const main = 'word/document.xml'
const sect = pkg.xml(main).root.kids.find((k) => k.name === 'w:body').kids.find((k) => k.name === 'w:sectPr')
const doc = parse(`<w:document xmlns:w="${W}"><w:body>${body.join('')}</w:body></w:document>`)
doc.root.kids.find((k) => k.name === 'w:body').kids.push(sect)
pkg.setXml(main, doc)
const numPart = pkg.relsOfType(main, 'numbering')[0]?.part ?? 'word/numbering.xml'
const old = pkg.has(numPart) ? pkg.xml(numPart).root : undefined
const add = parse(`<w:numbering xmlns:w="${W}">${numbering}</w:numbering>`)
if (old) {
  // abstractNum elements come before num elements.
  const firstNum = old.kids.findIndex((k) => k.name === 'w:num')
  const [a, n] = [add.root.kids.filter((k) => k.name === 'w:abstractNum'), add.root.kids.filter((k) => k.name === 'w:num')]
  if (firstNum < 0) old.kids.push(...a, ...n)
  else old.kids.splice(firstNum, 0, ...a), old.kids.push(...n)
  pkg.touch(numPart)
} else {
  pkg.setXml(numPart, add)
  pkg.addRel(main, REL('numbering'), numPart)
  pkg.setOverride(numPart, 'application/vnd.openxmlformats-officedocument.wordprocessingml.numbering+xml')
}
fs.writeFileSync(file, pkg.toBuffer())
