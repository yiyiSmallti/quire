// A tender document the way Word writes one, in raw WordprocessingML, for
// the engine run: five sections (one landscape), headings numbered through
// their styles, lists inside table cells, symbol fonts, content controls
// around a paragraph, around a nested table and around a table row,
// fill-in blanks, bookmarks, pictures and a group of pictures.
// node tender.mjs LIB FILE MAP   (MAP gets the block ref of every named block)
import fs from 'node:fs'
import path from 'node:path'
import { png } from '../harness.mjs'
const [lib, file, mapFile] = process.argv.slice(2)
const { Package } = await import(path.join(lib, 'pkg.js'))

const W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main'
const R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
const NS = `xmlns:w="${W}" xmlns:r="${R}" xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture" xmlns:wpg="http://schemas.microsoft.com/office/word/2010/wordprocessingGroup"`
const DECL = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\r\n'
const REL = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/'

const esc = (s) => s.replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;')
const r = (text, rpr = '') => `<w:r>${rpr ? `<w:rPr>${rpr}</w:rPr>` : ''}<w:t xml:space="preserve">${esc(text)}</w:t></w:r>`
const sym = (font, char) => `<w:r><w:sym w:font="${font}" w:char="${char}"/></w:r>`
const p = (inner, ppr = '') => `<w:p>${ppr ? `<w:pPr>${ppr}</w:pPr>` : ''}${inner}</w:p>`
const U = '<w:u w:val="single"/>'
const FS = '<w:rFonts w:ascii="仿宋" w:hAnsi="仿宋" w:eastAsia="仿宋"/><w:sz w:val="21"/><w:szCs w:val="21"/>'
const font = (name) => `<w:rFonts w:ascii="${name}" w:hAnsi="${name}"/>`
const num = (id, lvl = 0) => `<w:numPr><w:ilvl w:val="${lvl}"/><w:numId w:val="${id}"/></w:numPr>`
const sp = (n) => ' '.repeat(n)

const tc = (inner, w, { span, vm, shd } = {}) => `<w:tc><w:tcPr><w:tcW w:w="${w}" w:type="dxa"/>${span ? `<w:gridSpan w:val="${span}"/>` : ''}${vm === 'restart' ? '<w:vMerge w:val="restart"/>' : vm ? '<w:vMerge/>' : ''}${shd ? `<w:shd w:val="clear" w:color="auto" w:fill="${shd}"/>` : ''}</w:tcPr>${inner}</w:tc>`
const tr = (cells, head) => `<w:tr>${head ? '<w:trPr><w:tblHeader/></w:trPr>' : ''}${cells.join('')}</w:tr>`
const tbl = (widths, rows) => `<w:tbl><w:tblPr><w:tblStyle w:val="a5"/><w:tblW w:w="0" w:type="auto"/><w:tblLook w:val="04A0" w:firstRow="1" w:lastRow="0" w:firstColumn="1" w:lastColumn="0" w:noHBand="0" w:noVBand="1"/></w:tblPr><w:tblGrid>${widths.map((x) => `<w:gridCol w:w="${x}"/>`).join('')}</w:tblGrid>${rows.join('')}</w:tbl>`

const sect = ({ land, mar, refs = '' }) => {
  const [w, h] = land ? [16838, 11906] : [11906, 16838]
  return `<w:sectPr>${refs}<w:type w:val="nextPage"/><w:pgSz w:w="${w}" w:h="${h}"${land ? ' w:orient="landscape"' : ''}/><w:pgMar w:top="${mar[0]}" w:right="${mar[1]}" w:bottom="${mar[0]}" w:left="${mar[1]}" w:header="851" w:footer="992" w:gutter="0"/><w:cols w:space="425"/><w:docGrid w:type="lines" w:linePitch="312"/></w:sectPr>`
}
const inGroup = (x) => `<pic:pic><pic:nvPicPr><pic:cNvPr id="0" name="image1.png"/><pic:cNvPicPr/></pic:nvPicPr><pic:blipFill><a:blip r:embed="rId8"/><a:stretch><a:fillRect/></a:stretch></pic:blipFill><pic:spPr><a:xfrm><a:off x="${x}" y="0"/><a:ext cx="952500" cy="714375"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></pic:spPr></pic:pic>`
const group = (id, name, descr) => `<w:r><w:drawing><wp:inline distT="0" distB="0" distL="0" distR="0"><wp:extent cx="1905000" cy="714375"/><wp:effectExtent l="0" t="0" r="0" b="0"/><wp:docPr id="${id}" name="${name}" descr="${descr}"/><wp:cNvGraphicFramePr/><a:graphic><a:graphicData uri="http://schemas.microsoft.com/office/word/2010/wordprocessingGroup"><wpg:wgp><wpg:cNvGrpSpPr/><wpg:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="1905000" cy="714375"/><a:chOff x="0" y="0"/><a:chExt cx="1905000" cy="714375"/></a:xfrm></wpg:grpSpPr>${inGroup(0)}${inGroup(952500)}</wpg:wgp></a:graphicData></a:graphic></wp:inline></w:drawing></w:r>`
const picture = (id, name, descr, rid, crop = '') => `<w:r><w:drawing><wp:inline distT="0" distB="0" distL="0" distR="0"><wp:extent cx="1905000" cy="1428750"/><wp:effectExtent l="0" t="0" r="0" b="0"/><wp:docPr id="${id}" name="${name}" descr="${descr}"/><wp:cNvGraphicFramePr><a:graphicFrameLocks noChangeAspect="1"/></wp:cNvGraphicFramePr><a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture"><pic:pic><pic:nvPicPr><pic:cNvPr id="0" name="image1.png"/><pic:cNvPicPr/></pic:nvPicPr><pic:blipFill><a:blip r:embed="${rid}"/>${crop}<a:stretch><a:fillRect/></a:stretch></pic:blipFill><pic:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="1905000" cy="1428750"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></pic:spPr></pic:pic></a:graphicData></a:graphic></wp:inline></w:drawing></w:r>`

// --------------------------------------------------------------- the body
const body = []
const map = {}
let np = 0
let nt = 0
const P = (name, xml) => { np++; if (name) map[name] = 'p' + np; body.push(xml) }
const T = (name, xml) => { nt++; if (name) map[name] = 't' + nt; body.push(xml) }
const H = (name, level, text, extra = '') => P(name, p(extra + r(text), `<w:pStyle w:val="${level}"/>`))
const form = (name, text) => P(name, p(r(text), '<w:pStyle w:val="FormTitle"/>'))

// Section 1: front matter and the requirements, portrait, its own header and footer.
P('title', p(r('某某项目招标文件', '<w:b/><w:sz w:val="44"/>'), '<w:jc w:val="center"/>'))
H('ch1', 1, '总则', '<w:bookmarkStart w:id="1" w:name="_Toc000000001"/>')
body[body.length - 1] = body[body.length - 1].replace('</w:p>', '<w:bookmarkEnd w:id="1"/></w:p>')
H('h11', 2, '项目概况')
P('intro', p(r('本项目采购服务器和存储设备，详见采购需求。')))
H('h12', 2, '投标人资格')
H('ch2', 1, '采购需求')
H('h21', 2, '技术要求')
H('h211', 3, '硬件')
P('req1', p(r('设备应为全新。'), num(2)))
P('req2', p('<w:bookmarkStart w:id="2" w:name="跨段书签"/>' + r('支持双电源。'), num(2)))
T('tReq', tbl([900, 1800, 5600], [
  tr([tc(p(r('序号', '<w:b/>')), 900), tc(p(r('名称', '<w:b/>')), 1800), tc(p(r('技术参数', '<w:b/>')), 5600)], true),
  tr([tc(p(r('1')), 900), tc(p(r('服务器')), 1800), tc(
    p(r('CPU 不少于 28 核'), num(2)) + p(r('内存不少于 512GB'), num(2)) + p(r('原厂质保'), num(5, 1)) + p(r('提供彩页'), num(5, 2)), 5600)]),
  tr([tc(p(r('2')), 900), tc(p(r('存储')), 1800), tc(
    `<w:sdt><w:sdtPr><w:id w:val="12345"/></w:sdtPr><w:sdtContent>${p(r('控件里的要求：容量不少于 100TB'))}</w:sdtContent></w:sdt>` +
    tbl([2700, 2700], [tr([tc(p(r('嵌套表里的要求'), num(2)), 2700), tc(p(r('嵌套表第二格')), 2700)])]) +
    p(sym('Wingdings', 'F0AB') + r('核心指标')), 5600)])
]))
P('req6', p(r('提供三年质保。'), num(2)))
H('h212', 3, '软件')
P('soft1', p(r('界面为简体中文。'), num(3)))
P('soft2', p(r('支持国产操作系统。'), num(4)))
P('soft3', p(r('支持国产数据库。'), num(4)))
P('plain2', p(r('补充说明（不编号）'), '<w:pStyle w:val="2"/><w:numPr><w:ilvl w:val="0"/><w:numId w:val="0"/></w:numPr>'))
for (const s of ['交货期', '质保期', '付款方式']) P(s === '交货期' ? 'cn9' : null, p(r(s), num(6)))
for (const s of ['培训', '安装', '验收']) P(s === '培训' ? 'cn19' : null, p(r(s), num(7)))
P('odd1', p(r('格式不认识的第一条'), num(8)))
P('odd2', p(r('格式不认识的第二条'), num(8)))
P('link1', p(r('靠另一套定义编号的一条'), num(9)))
P('dot', p(r('带圆点的一条'), num(5)))
T('tCtl', tbl([4100, 4100], [
  tr([tc(p(r('控件外面的一行'), num(10)), 4100), tc(p(r('右边一格')), 4100)]),
  `<w:sdt><w:sdtPr><w:id w:val="888"/></w:sdtPr><w:sdtContent>${tr([tc(p(r('控件里面的一行'), num(10)), 4100), tc(p(r('右边又一格')), 4100)])}</w:sdtContent></w:sdt>`
]))
P('ctlAfter', p(r('表格后面接着数'), num(10)))
P('sym1', p(sym('Wingdings', 'F0AB') + r('带星号的核心参数')))
P('sym2', p(sym('Wingdings', 'F0A8') + r('是 ') + sym('Wingdings', 'F0FC') + r('否 ') + sym('Wingdings', 'F0FE') + r('适用')))
P('sym3', p(r('\uF0AB', font('Wingdings')) + r('私用区里的星；') + r('«重要', font('Wingdings')) + r('键盘打出来的星')))
P('sym6', p(r('\uF0AB', '<w:rFonts w:ascii="宋体" w:hAnsi="宋体"/>') + r('认不出字体的私用区字符')))
P('sym8', p(r('p', font('Wingdings 3')) + r('三角；') + r('\uF0F8', font('Wingdings 2')) + r('参考号；') + r('R', font('Wingdings 2')) + r('打勾的框')))
P('sym10', p(r('\uF028', font('Wingdings')) + r('电话：010-12345678')))
P('pbb1', p(r('写在段落上的段前分页'), '<w:pageBreakBefore/>'))
P('H1', p('', sect({ mar: [1440, 1800], refs: '<w:headerReference w:type="default" r:id="rId4"/><w:footerReference w:type="default" r:id="rId5"/>' })))

// Section 2: the format chapter begins; portrait, narrower margins, header and footer inherited.
H('ch3', 1, '投标文件格式')
form('form1', '一、投标函')
P('blankA', p(r('投标人名称：') + r(sp(10), U) + r('（盖章）') + '<w:bookmarkEnd w:id="2"/>'))
P('blankB', p(r('地址：') + r(sp(8), U) + r('  电话：') + r(sp(8), U) + r('  传真：') + r(sp(8), U)))
P('blankC', p(r('法定代表人：') + r(sp(3), U) + r(sp(4), U) + r(sp(3), U) + r('（签字）')))
P('blankD', p(r('日期：  ') + r(sp(6), U) + r('年')))
P('blankE', p(r('统一社会信用代码：') + r('【待填：统一社会信用代码】', FS + '<w:highlight w:val="yellow"/>' + U)))
P('blankT', p(r('户名：') + `<w:r><w:rPr>${U}</w:rPr><w:t xml:space="preserve">${sp(8)}</w:t><w:tab/></w:r>` + r('（开户行）')))
form('form2', '二、法定代表人身份证明')
T('tF', tbl([1600, 2500, 1600, 2500], [
  tr([tc(p(r('姓名')), 1600), tc(p(r(sp(8), U)), 2500), tc(p(r('职务')), 1600), tc(p(r(sp(8), U)), 2500)]),
  tr([tc(p(r('身份证号')), 1600), tc(p(r(sp(8), U)), 6600, { span: 3 })])
]))
P('pD', p(r('日期：    年  月  日')))
P('H2', p('', sect({ mar: [1134, 1134] })))

// Section 3: the deviation table, landscape.
form('devTitle', '三、技术偏离表')
T('tDev', tbl([800, 1600, 4200, 4200, 1600, 2100], [
  tr(['序号', '名称', '招标文件要求', '投标响应', '偏离情况', '说明'].map((s, i) => tc(p(r(s, '<w:b/>')), [800, 1600, 4200, 4200, 1600, 2100][i])), true),
  tr([tc(p(r('1')), 800), tc(p('<w:bookmarkStart w:id="3" w:name="_cell_mark"/>' + r('服务器') + '<w:bookmarkEnd w:id="3"/>'), 1600), tc(p(r('CPU 不少于 28 核')), 4200), tc(
    p(r('【待填：响应内容】', FS + '<w:highlight w:val="yellow"/>')) +
    `<w:sdt><w:sdtPr><w:id w:val="777"/></w:sdtPr><w:sdtContent>${p(r('控件里的旧字'))}</w:sdtContent></w:sdt>` +
    tbl([2000, 2000], [tr([tc(p(r('嵌套表内容')), 2000), tc(p(r('不要动')), 2000)])]) +
    p(''), 4200, { shd: 'FFF2CC' }), tc(p(r('…')), 1600), tc(p(''), 2100)]),
  tr([tc(p(r('2')), 800), tc(p(r('存储')), 1600), tc(p(r('容量不少于 100TB')), 4200), tc(p('', `<w:rPr>${FS}</w:rPr>`), 4200), tc(p(''), 1600), tc(
    `<w:sdt><w:sdtPr><w:id w:val="999"/></w:sdtPr><w:sdtContent>${p(r('控件里和嵌套表在一起的字'))}${tbl([900, 900], [tr([tc(p(r('控件里的嵌套表')), 900), tc(p(r('也不要动')), 900)])])}${p('')}</w:sdtContent></w:sdt>` + p(''), 2100)])
]))
P('H3', p('', sect({ land: true, mar: [1134, 1134] })))

// Section 4: more forms and the contract chapter; portrait, a header of its own.
form('goodsTitle', '四、货物说明一览表')
T('tG', tbl([800, 2600, 1700, 1700, 1500], [
  tr(['序号', '货物名称', '品牌', '型号', '数量'].map((s, i) => tc(p(r(s, '<w:b/>')), [800, 2600, 1700, 1700, 1500][i])), true),
  tr([tc(p(r('1', FS)), 800, { vm: 'restart' }), tc(p(r('…', FS)), 2600), tc(p(r('…', FS)), 1700), tc(p(r('…', FS)), 1700), tc(p(r('\uF0A8', font('Wingdings')) + r(' 满足', FS)), 1500)]),
  tr([tc(p(''), 800, { vm: 'continue' }), tc(p(r('合计', FS)), 2600), tc(p(''), 1700), tc(p(''), 1700), tc(p(''), 1500)])
]))
form('proofTitle', '五、技术偏离证明材料')
P('picA', p(picture(1, '图片 1', '原图A', 'rId8', '<a:srcRect l="5000" r="5000"/>'), '<w:jc w:val="center"/>'))
P('capA', p(r('图 A 原有的图题'), '<w:jc w:val="center"/>'))
P('picA2', p(picture(2, '图片 2', '原图A-副本', 'rId8'), '<w:jc w:val="center"/>'))
P('grp', p(group(3, '组合 5', '两张图的组合'), '<w:jc w:val="center"/>'))
H('ch4', 1, '合同条款')
P('con1', p(r('合同条款正文一。')))
P('H4', p(r('合同条款正文二。'), sect({ mar: [1440, 1800], refs: '<w:headerReference w:type="default" r:id="rId6"/>' })))

// Section 5: the annex, to the end of the document.
P('annex1', p(r('附件：评分办法')))
P('annexLast', p(r('附件正文。')))
const last = sect({ mar: [1701, 1701], refs: '<w:footerReference w:type="default" r:id="rId7"/>' })

// ------------------------------------------------------------ other parts
const style = (type, id, name, inner, attrs = '') => `<w:style w:type="${type}"${attrs} w:styleId="${id}"><w:name w:val="${name}"/>${inner}</w:style>`
const styles = `<w:styles xmlns:w="${W}"><w:docDefaults><w:rPrDefault><w:rPr><w:rFonts w:ascii="Times New Roman" w:hAnsi="Times New Roman" w:eastAsia="宋体"/><w:sz w:val="24"/><w:szCs w:val="24"/></w:rPr></w:rPrDefault></w:docDefaults>` +
  style('paragraph', 'a', 'Normal', '<w:qFormat/><w:pPr><w:spacing w:line="400" w:lineRule="exact"/><w:ind w:firstLineChars="200" w:firstLine="480"/></w:pPr>', ' w:default="1"') +
  [1, 2, 3].map((n) => style('paragraph', String(n), `heading ${n}`, `<w:basedOn w:val="a"/><w:next w:val="a"/><w:qFormat/><w:pPr><w:keepNext/>${n === 1 ? '' : `<w:numPr><w:ilvl w:val="${n - 1}"/><w:numId w:val="1"/></w:numPr>`}${n === 1 ? '<w:numPr><w:numId w:val="1"/></w:numPr>' : ''}<w:spacing w:line="240" w:lineRule="auto"/><w:ind w:firstLineChars="0" w:firstLine="0"/><w:outlineLvl w:val="${n - 1}"/></w:pPr><w:rPr><w:b/><w:sz w:val="${36 - n * 4}"/></w:rPr>`)).join('') +
  style('paragraph', 'FormTitle', '表单标题', '<w:basedOn w:val="a"/><w:pPr><w:pageBreakBefore/><w:ind w:firstLineChars="0" w:firstLine="0"/><w:jc w:val="center"/></w:pPr><w:rPr><w:b/><w:sz w:val="32"/></w:rPr>', ' w:customStyle="1"') +
  style('character', 'a0', 'Default Paragraph Font', '<w:uiPriority w:val="1"/><w:semiHidden/>', ' w:default="1"') +
  style('table', 'a1', 'Normal Table', '<w:semiHidden/><w:tblPr><w:tblInd w:w="0" w:type="dxa"/><w:tblCellMar><w:top w:w="0" w:type="dxa"/><w:left w:w="108" w:type="dxa"/><w:bottom w:w="0" w:type="dxa"/><w:right w:w="108" w:type="dxa"/></w:tblCellMar></w:tblPr>', ' w:default="1"') +
  style('table', 'a5', 'Table Grid', `<w:basedOn w:val="a1"/><w:tblPr><w:tblBorders>${['top', 'left', 'bottom', 'right', 'insideH', 'insideV'].map((s) => `<w:${s} w:val="single" w:sz="4" w:space="0" w:color="000000"/>`).join('')}</w:tblBorders></w:tblPr>`) +
  '</w:styles>'

const lvl = (i, fmt, text, { start = 1, pStyle, lgl, font: f } = {}) => `<w:lvl w:ilvl="${i}"><w:start w:val="${start}"/><w:numFmt w:val="${fmt}"/>${pStyle ? `<w:pStyle w:val="${pStyle}"/>` : ''}${lgl ? '<w:isLgl/>' : ''}<w:lvlText w:val="${text}"/><w:lvlJc w:val="left"/><w:pPr><w:ind w:left="${420 * (i + 1)}" w:hanging="420"/></w:pPr>${f ? `<w:rPr><w:rFonts w:ascii="${f}" w:hAnsi="${f}" w:hint="default"/></w:rPr>` : ''}</w:lvl>`
const abs = (id, inner, multi) => `<w:abstractNum w:abstractNumId="${id}"><w:multiLevelType w:val="${multi ? 'multilevel' : 'hybridMultilevel'}"/>${inner}</w:abstractNum>`
const numbering = `<w:numbering xmlns:w="${W}">` +
  abs(0, lvl(0, 'chineseCounting', '第%1章', { pStyle: '1' }) + lvl(1, 'decimal', '%1.%2', { pStyle: '2', lgl: true }) + lvl(2, 'chineseCounting', '（%3）', { pStyle: '3' }) + lvl(3, 'decimal', '%4)'), true) +
  abs(1, lvl(0, 'decimal', '%1)')) +
  abs(2, lvl(0, 'bullet', '\uF0B7', { font: 'Symbol' }) + lvl(1, 'bullet', '\uF06C', { font: 'Wingdings' }) + lvl(2, 'bullet', '\uF0A8', { font: 'Wingdings' })) +
  abs(3, lvl(0, 'chineseCounting', '%1、', { start: 9 })) +
  abs(4, lvl(0, 'chineseCounting', '%1、', { start: 19 })) +
  abs(5, lvl(0, 'bogusFormat', '%1.')) +
  abs(6, '<w:styleLink w:val="ListA"/>' + lvl(0, 'decimal', '(%1)')) +
  abs(7, '<w:numStyleLink w:val="ListA"/>') +
  abs(8, lvl(0, 'decimal', '%1）')) +
  [[1, 0], [2, 1], [3, 1], [5, 2], [6, 3], [7, 4], [8, 5], [9, 7], [10, 8]].map(([n, a]) => `<w:num w:numId="${n}"><w:abstractNumId w:val="${a}"/></w:num>`).join('') +
  '<w:num w:numId="4"><w:abstractNumId w:val="1"/><w:lvlOverride w:ilvl="0"><w:startOverride w:val="1"/></w:lvlOverride></w:num>' +
  '</w:numbering>'

const image1 = png(400, 300, (x, y) => [40 + (x >> 1), 90 + (y >> 2), 180])
const orphan = png(16, 16, () => [200, 60, 60])
const headerPic = `<w:r><w:drawing><wp:inline distT="0" distB="0" distL="0" distR="0"><wp:extent cx="381000" cy="285750"/><wp:docPr id="90" name="页眉图" descr="页眉图"/><a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture"><pic:pic><pic:nvPicPr><pic:cNvPr id="0" name="image1.png"/><pic:cNvPicPr/></pic:nvPicPr><pic:blipFill><a:blip r:embed="rId1"/><a:stretch><a:fillRect/></a:stretch></pic:blipFill><pic:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="381000" cy="285750"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></pic:spPr></pic:pic></a:graphicData></a:graphic></wp:inline></w:drawing></w:r>`
const rels = (list) => `${DECL}<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">${list.map(([id, type, target]) => `<Relationship Id="${id}" Type="${type.includes(':') ? type : REL + type}" Target="${target}"/>`).join('')}</Relationships>`
const CT = 'application/vnd.openxmlformats-officedocument.wordprocessingml.'

const pkg = new Package([])
const put = (name, s) => pkg.setBytes(name, Buffer.isBuffer(s) ? s : Buffer.from(s, 'utf8'))
put('[Content_Types].xml', `${DECL}<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Default Extension="png" ContentType="image/png"/>` +
  [['document', 'document.main'], ['styles', 'styles'], ['numbering', 'numbering'], ['settings', 'settings'], ['header1', 'header'], ['header2', 'header'], ['footer1', 'footer'], ['footer2', 'footer']].map(([n, t]) => `<Override PartName="/word/${n}.xml" ContentType="${CT}${t}+xml"/>`).join('') + '</Types>')
put('_rels/.rels', rels([['rId1', 'officeDocument', 'word/document.xml']]))
put('word/document.xml', `${DECL}<w:document ${NS}><w:body>${body.join('')}${last}</w:body></w:document>`)
put('word/_rels/document.xml.rels', rels([['rId1', 'styles', 'styles.xml'], ['rId2', 'numbering', 'numbering.xml'], ['rId3', 'settings', 'settings.xml'], ['rId4', 'header', 'header1.xml'], ['rId5', 'footer', 'footer1.xml'], ['rId6', 'header', 'header2.xml'], ['rId7', 'footer', 'footer2.xml'], ['rId8', 'image', 'media/image1.png'], ['rId9', 'image', 'media/image9.png']]))
put('word/styles.xml', DECL + styles)
put('word/numbering.xml', DECL + numbering)
put('word/settings.xml', `${DECL}<w:settings xmlns:w="${W}"><w:defaultTabStop w:val="420"/><w:characterSpacingControl w:val="compressPunctuation"/></w:settings>`)
put('word/header1.xml', `${DECL}<w:hdr ${NS}>${p(headerPic + r('某某项目招标文件'), '<w:jc w:val="center"/>')}</w:hdr>`)
put('word/_rels/header1.xml.rels', rels([['rId1', 'image', 'media/image1.png']]))
put('word/header2.xml', `${DECL}<w:hdr ${NS}>${p(r('合同与格式部分的页眉'), '<w:jc w:val="center"/>')}</w:hdr>`)
put('word/footer1.xml', `${DECL}<w:ftr ${NS}>${p('<w:fldSimple w:instr=" PAGE "><w:r><w:t>1</w:t></w:r></w:fldSimple>', '<w:jc w:val="center"/>')}</w:ftr>`)
put('word/footer2.xml', `${DECL}<w:ftr ${NS}>${p(r('附件页脚'), '<w:jc w:val="center"/>')}</w:ftr>`)
put('word/media/image1.png', image1)
put('word/media/image9.png', orphan)
fs.writeFileSync(file, pkg.toBuffer())
if (mapFile) fs.writeFileSync(mapFile, JSON.stringify(map, null, 1))
