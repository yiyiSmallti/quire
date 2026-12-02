# quire 端到端报告

2026-12-02 03:22:47 PST · darwin/arm64

结果：285 步，失败 0。

## 原版 dsh

| | 步骤 | 详情 |
| --- | --- | --- |
| ✅ | 装进真实 dsh：sdk 模板 profile + quire 包，--dump-config 通过 | dsh 0.2.2-rc.5 |
| ✅ | 准备工作区：图表图片、一个文本文件、一份别的程序（textutil）写的 .docx、一份带别人修订的 .docx、一份带 SmartArt 和组合的 .pptx | legacy.docx 3700 字节 |
| ✅ | 一个回合：假模型依次调用 quire 工具 | 模型收到 46 个工具结果 |
| ✅ | 模型看到八个 quire 工具，系统提示里有 Office 文件的用法 | docx_create、docx_edit、office_preview、office_read、pptx_create、pptx_edit、xlsx_create、xlsx_edit |
| ✅ | docx_create：Markdown 新建 Word 文档（标题、粗斜体、表格、嵌套列表、图片、引用） | Created /private/tmp/quire-e2e-DzLhAc/ws/report.docx (9 blocks, 6946 bytes). |
| ✅ | office_read（Word）：块编号、标题级别、粗体、表格、列表缩进、图片 | /private/tmp/quire-e2e-DzLhAc/ws/report.docx<br>Word document: 8 paragraphs, 1 tables, 1 images.<br>Refs [p…] and [t…] name blocks for docx_edit.<br><br>[p1] # 季度报告（草稿）<br>[p2] 本季度收入 **120 万元**，比上季度增长 *12%*。<br>[p3] ## 分区数据<br>[t1] table 3 rows × 3 columns<br>\| 地区 \| 收入 \| 增长 \|<br>\| --- \| --- \| --- \|<br>\| 华东 \| 120 \| 12% \|<br>\| 华北 \| 9… |
| ✅ | docx_edit：替换、改单元格、在块后插入、删除块、追加，一次调用 | Edited /private/tmp/quire-e2e-DzLhAc/ws/report.docx: replaced 1×; set t1 row 3 col 2; inserted 1 block(s) after p3; deleted 1 block(s); appended 2 block(s). |
| ✅ | office_read：编辑都落在对的位置（插入在 p3 之后、表格之前，引用已删） | /private/tmp/quire-e2e-DzLhAc/ws/report.docx<br>Word document: 10 paragraphs, 1 tables, 1 images.<br>Refs [p…] and [t…] name blocks for docx_edit.<br><br>[p1] # 季度报告（终稿）<br>[p2] 本季度收入 **120 万元**，比上季度增长 *12%*。<br>[p3] ## 分区数据<br>[p4] 本节数据来自**财务系统**。<br>[t1] table 3 rows × 3 columns<br>\| 地区 \| 收入 \| 增长 \|<br>\| --- \| --- \| --- \|<br>\| 华东 … |
| ✅ | docx_create 不覆盖已有文件：报错并提示用 docx_edit 或 overwrite | Error: "/tmp/quire-e2e-DzLhAc/ws/report.docx" already exists; read it with office_read and change it with docx_edit, or pass overwrite: true to replace it |
| ✅ | xlsx_create：两张工作表、表头、公式、跨表引用 | Created /private/tmp/quire-e2e-DzLhAc/ws/budget.xlsx (2 sheet(s), 4378 bytes). |
| ✅ | xlsx_edit：改单元格、设数字格式、加工作表、改名 | Edited /private/tmp/quire-e2e-DzLhAc/ws/budget.xlsx: set 预算!C2; styled 预算!B2:D4; added sheet 备注; renamed 预算 to 明细. |
| ✅ | office_read（Excel）：重算后汇总 = 8000×5 + 1200×12 = 54400，改名后公式跟着改 | /private/tmp/quire-e2e-DzLhAc/ws/budget.xlsx<br>Excel workbook: 3 sheets<br>- 明细: A1:D4 (4 rows × 4 columns), frozen at A2<br>- 汇总: A1:B2 (2 rows × 2 columns)<br>- 备注: A1:A2 (2 rows × 1 columns)<br><br>Sheet "汇总", A1:B2:<br>\| \| A \| B \|<br>\| --- \| --- \| --- \|<br>\| 1 \| 总预算 \| =明细!D4 → 54400 \|<br>\| 2 \| 平均单价 \| =AVERAGE(明细!B2:B3) → 46… |
| ✅ | pptx_create：标题页、要点页（两级）、表格页、图片页、备注、主题色 | Created /private/tmp/quire-e2e-DzLhAc/ws/deck.pptx (4 slide(s), 19810 bytes). |
| ✅ | pptx_edit：替换、改形状文字、备注、移页、删页、加页 | Edited /private/tmp/quire-e2e-DzLhAc/ws/deck.pptx: replaced 1×; set text of s2.2; set notes of slide 1; moved slide 4 to 2; deleted slide 3; added a slide. |
| ✅ | office_read（PowerPoint）：页序、改过的文字、备注都对，删掉的页不在 | /private/tmp/quire-e2e-DzLhAc/ws/deck.pptx<br>PowerPoint presentation: 4 slides, 33.9×19.1 cm. Refs [sN.k] name shapes for pptx_edit set_text.<br>Layouts: Title Slide, Title and Content, Section Header, Two Content, Title Only, Blank<br><br>## Slide 1 · Title Slide<br>[s1.1] ctrTitle: 季度经营回顾<br>[s1.2] subTitle: 战略部<br>n… |
| ✅ | docx_edit 别的程序写的文档：替换一处文字 | Edited /private/tmp/quire-e2e-DzLhAc/ws/legacy.docx: replaced 1×. |
| ✅ | office_read 读回：改了的地方变了，其余内容都在 | /private/tmp/quire-e2e-DzLhAc/ws/legacy.docx<br>Word document: 9 paragraphs, 0 tables, 0 images.<br>Refs [p…] and [t…] name blocks for docx_edit.<br><br>[p1] **旧文档**<br>[p2] 第一段，由别的程序写的。<br>[p3] 第二段已改好。<br>[p4] 	•	条目一<br>[p5] 	•	条目二<br>[p6] 甲<br>[p7] 乙<br>[p8] 丙<br>[p9] 丁 |
| ✅ | office_preview（原版 dsh）：预览写成 HTML 文件 | Wrote the preview of /private/tmp/quire-e2e-DzLhAc/ws/report.docx to /var/folders/gn/wvr5dzpd4hs7hl3v5gh9mcj00000gn/T/quire/report.docx-80a839ab767b.html; open it in a browser. |
| ✅ | 沙箱 workspace-write：工作区外的路径拒绝写入 | Error: [sandbox: file access denied under workspace-write mode] "/tmp/quire-e2e-DzLhAc/ws/../outside.xlsx" is outside the workspace /tmp/quire-e2e-DzLhAc/ws |
| ✅ | 工作区外没有留下文件 |  |
| ✅ | office_read 非 Office 文件：明确报错 | Error: "notes.txt" is not a Word, Excel or PowerPoint file (.docx, .xlsx or .pptx) |
| ✅ | docx_edit 编号不存在：报错并提示重新 office_read | Error: edit delete: there is no block p99; call office_read for the current refs |
| ✅ | 失败的编辑不动文件 |  |
| ✅ | xlsx_edit：插入一行、写入、按区域加图表（数据标签、图例、轴标题），再改成条形图 | Edited /private/tmp/quire-e2e-DzLhAc/ws/budget.xlsx: inserted 明细 row 3; wrote 1 row(s) at 明细!A3; added chart 1 on 明细 from A1:B4; edited chart 1 on 明细. |
| ✅ | office_read（Excel）：插入行后下面的公式跟着下移、合计范围扩大；图表和外观设置都列出来 | /private/tmp/quire-e2e-DzLhAc/ws/budget.xlsx<br>Excel workbook: 3 sheets<br>- 明细: A1:D5 (5 rows × 4 columns), frozen at A2<br>  - chart 1: bar "单价对比" at F2:M16; series 单价; labels value, legend none, y_title "元", y_min 0, no gridlines<br>- 汇总: A1:B2 (2 rows × 2 columns)<br>- 备注: A1:A2 (2 rows × 1 columns)<br><br>Sheet "明… |
| ✅ | office_read：别的表引用插入行下方的单元格，也跟着改 | /private/tmp/quire-e2e-DzLhAc/ws/budget.xlsx<br>Excel workbook: 3 sheets<br>- 明细: A1:D5 (5 rows × 4 columns), frozen at A2<br>  - chart 1: bar "单价对比" at F2:M16; series 单价; labels value, legend none, y_title "元", y_min 0, no gridlines<br>- 汇总: A1:B2 (2 rows × 2 columns)<br>- 备注: A1:A2 (2 rows × 1 columns)<br><br>Sheet "汇… |
| ✅ | docx_edit：在一段里的「120 万元」上加批注 | Edited /private/tmp/quire-e2e-DzLhAc/ws/report.docx: added comment 0 on p2. |
| ✅ | docx_edit：回复批注并标为已解决 | Edited /private/tmp/quire-e2e-DzLhAc/ws/report.docx: replied to comment 0; resolved comment 0. |
| ✅ | office_read（Word）：批注、作者、锚定文字、回复和解决状态都列出来，正文不变 | /private/tmp/quire-e2e-DzLhAc/ws/report.docx<br>Word document: 10 paragraphs, 1 tables, 1 images; 2 comments.<br>Refs [p…] and [t…] name blocks for docx_edit.<br><br>[p1] # 季度报告（终稿）<br>[p2] 本季度收入 **120 万元**，比上季度增长 *12%*。<br>[p3] ## 分区数据<br>[p4] 本节数据来自**财务系统**。<br>[t1] table 3 rows × 3 columns<br>\| 地区 \| 收入 \| 增长 \|<br>\| --- \| --- \|… |
| ✅ | office_read（Word）：别人的修订按作者、段落、增删列出 | /private/tmp/quire-e2e-DzLhAc/ws/review.docx<br>Word document: 3 paragraphs, 0 tables, 0 images; 4 tracked changes (the text shows them accepted); track changes is on.<br>Refs [p…] and [t…] name blocks for docx_edit.<br><br>[p1] # 合同草稿<br>[p2] 付款期限为六十天。<br>[p3] 违约金按日万分之三计算。<br><br>Tracked changes (docx_edit accept or rejec… |
| ✅ | docx_edit：接受 p2 的修订，拒绝其余的，关掉修订 | Edited /private/tmp/quire-e2e-DzLhAc/ws/review.docx: accepted the changes in p2; rejected every change; track changes off. |
| ✅ | office_read 读回：接受的留下、拒绝的复原，文档里不再有修订 | /private/tmp/quire-e2e-DzLhAc/ws/review.docx<br>Word document: 3 paragraphs, 0 tables, 0 images.<br>Refs [p…] and [t…] name blocks for docx_edit.<br><br>[p1] # 合同草稿<br>[p2] 付款期限为六十天。<br>[p3] 违约金按日万分之五计算。 |
| ✅ | office_read（PowerPoint）：SmartArt 按节点层级列出，组合里的文本框也列出来 | /private/tmp/quire-e2e-DzLhAc/ws/flow.pptx<br>PowerPoint presentation: 3 slides, 33.9×19.1 cm. Refs [sN.k] name shapes for pptx_edit set_text.<br>Layouts: Title Slide, Title and Content, Section Header, Two Content, Title Only, Blank<br><br>## Slide 1 · Title Only<br>[s1.1] title: 项目流程<br>[s1.2] SmartArt "流程图" (set_t… |
| ✅ | pptx_edit：改 SmartArt 的子节点、顶层节点和组合里的文本框 | Edited /private/tmp/quire-e2e-DzLhAc/ws/flow.pptx: set text of s1.2.4; set text of s1.2.1; set text of s3.3. |
| ✅ | office_read 读回：SmartArt 节点和组合文字都改了，层级不变 | /private/tmp/quire-e2e-DzLhAc/ws/flow.pptx<br>PowerPoint presentation: 3 slides, 33.9×19.1 cm. Refs [sN.k] name shapes for pptx_edit set_text.<br>Layouts: Title Slide, Title and Content, Section Header, Two Content, Title Only, Blank<br><br>## Slide 1 · Title Only<br>[s1.1] title: 项目流程<br>[s1.2] SmartArt "流程图" (set_t… |
| ✅ | SmartArt 的数据模型和 PowerPoint 存下的绘图都改了，子节点仍是缩进一级的段落 | data1.xml 与 drawing1.xml 都已更新 |
| ✅ | X5　docx_create：正文、表格的格子和图的替代文字里带着 XML 放不进去的字符 | Created /private/tmp/quire-e2e-DzLhAc/ws/odd.docx (4 blocks, 6146 bytes). |
| ✅ | X5　docx_edit：追加的文字、批注和批注的作者里带着同样的字符 | Edited /private/tmp/quire-e2e-DzLhAc/ws/odd.docx: appended 1 block(s); added comment 0 on p2. |
| ✅ | X5　office_read（Word）：放不进去的字符没了，垂直制表符和换页符各成一个空格，私用区的字、表情和 U+FFFD 都在 | /private/tmp/quire-e2e-DzLhAc/ws/odd.docx<br>Word document: 4 paragraphs, 1 tables, 1 images; 1 comments.<br>Refs [p…] and [t…] name blocks for docx_edit.<br><br>[p1] # 怪字符<br>[p2] 正文：甲乙丙 丁 戊己庚辛�壬😀�癸。<br>[t1] table 2 rows × 2 columns<br>\| 列 \| 值 \|<br>\| --- \| --- \|<br>\| 格子 \| 甲乙丙 丁 戊己庚辛�壬😀�癸 \|<br>[p3] [image: 图甲乙丙 丁 戊己庚辛�壬😀�癸 8.… |
| ✅ | X5　xlsx_create：工作表名和格子里带着同样的字符 | Created /private/tmp/quire-e2e-DzLhAc/ws/odd.xlsx (1 sheet(s), 3480 bytes). |
| ✅ | X5 X6　xlsx_edit：按清过的名字找到了带着这种字符建的表；报出的新表名就是文件里的名字 | Edited /private/tmp/quire-e2e-DzLhAc/ws/odd.xlsx: set 表一!A3; added sheet 二 表. |
| ✅ | X5 X6　office_read（Excel）：工作表名和格子里的字同样处理，列出的名字和工具报的相同 | /private/tmp/quire-e2e-DzLhAc/ws/odd.xlsx<br>Excel workbook: 2 sheets<br>- 表一: A1:B3 (3 rows × 2 columns)<br>- 二 表: A1:A1 (1 rows × 1 columns)<br><br>Sheet "表一", A1:B3:<br>\| \| A \| B \|<br>\| --- \| --- \| --- \|<br>\| 1 \| 名称 \| 值 \|<br>\| 2 \| 格甲乙丙 丁 戊己庚辛�壬😀�癸 \| 1 \|<br>\| 3 \| 改甲乙丙 丁 戊己庚辛�壬😀�癸 \|  \| |
| ✅ | X5　pptx_create：标题、要点和备注里带着同样的字符 | Created /private/tmp/quire-e2e-DzLhAc/ws/odd.pptx (1 slide(s), 14913 bytes). |
| ✅ | X5　pptx_edit：改的文字和新加的一页里带着同样的字符 | Edited /private/tmp/quire-e2e-DzLhAc/ws/odd.pptx: set text of s1.2; added a slide. |
| ✅ | X5　office_read（PowerPoint）：标题、正文、备注和新的一页同样处理 | /private/tmp/quire-e2e-DzLhAc/ws/odd.pptx<br>PowerPoint presentation: 2 slides, 33.9×19.1 cm. Refs [sN.k] name shapes for pptx_edit set_text.<br>Layouts: Title Slide, Title and Content, Section Header, Two Content, Title Only, Blank<br><br>## Slide 1 · Title and Content<br>[s1.1] title: 题甲乙丙 丁 戊己庚辛�壬😀�癸<br>[s1.2] co… |
| ✅ | X8　xlsx_create：两张表的名字只差一个控制字符，清过之后重名，报错 | Error: a sheet named "A" already exists |
| ✅ | X8　xlsx_create：名字里全是控制字符，清过之后是空的，报错 | Error: "" is not a valid sheet name (1–31 characters, none of \ / ? * [ ] :) |
| ✅ | X8　这两次都没有写出文件 |  |
| ✅ | X8　xlsx_edit：改名改成和另一张表只差一个控制字符的名字，报错 | Error: a sheet named "表一" already exists |
| ✅ | X6　xlsx_edit：按带着垂直制表符的旧写法也找得到「二 表」；报出的新旧名字都是文件里的名字 | Edited /private/tmp/quire-e2e-DzLhAc/ws/odd.xlsx: renamed 二 表 to 三表; set 三表!B1; set 三表!C1; set 三表!D1. |
| ✅ | X9　office_read（Excel）：公式存下的结果是照清过的文字算的 | /private/tmp/quire-e2e-DzLhAc/ws/odd.xlsx<br>Excel workbook: 2 sheets<br>- 表一: A1:B3 (3 rows × 2 columns)<br>- 三表: A1:D1 (1 rows × 4 columns)<br><br>Sheet "三表", A1:D1:<br>\| \| A \| B \| C \| D \|<br>\| --- \| --- \| --- \| --- \| --- \|<br>\| 1 \| 新甲乙丙 丁 戊己庚辛�壬😀�癸 \| x \| =LEN(B1) → 1 \| =B1="x" → TRUE \| |
| ✅ | X11　pptx_create：备注里有 CR LF、单个 CR 和 U+2028，不再抛错 | Created /private/tmp/quire-e2e-DzLhAc/ws/lines.pptx (1 slide(s), 14820 bytes). |
| ✅ | X11　pptx_edit：正文里有 CR LF，不再抛错 | Edited /private/tmp/quire-e2e-DzLhAc/ws/lines.pptx: set text of s1.2. |
| ✅ | X11　office_read（PowerPoint）：四种换行都成了分行 | /private/tmp/quire-e2e-DzLhAc/ws/lines.pptx<br>PowerPoint presentation: 1 slides, 33.9×19.1 cm. Refs [sN.k] name shapes for pptx_edit set_text.<br>Layouts: Title Slide, Title and Content, Section Header, Two Content, Title Only, Blank<br><br>## Slide 1 · Title and Content<br>[s1.1] title: 换行<br>[s1.2] content:<br>  - 甲<br>… |
| ✅ | unzip -t：所有文件都是完整的 zip | report.docx、budget.xlsx、deck.pptx、review.docx、flow.pptx、odd.docx、odd.xlsx、odd.pptx、legacy.docx |
| ✅ | X5　odd.docx：每个部件都是合法的 XML | 9 个部件，xmllint（libxml2）逐个读过 |
| ✅ | X5　odd.xlsx：每个部件都是合法的 XML | 10 个部件，xmllint（libxml2）逐个读过 |
| ✅ | X5　odd.pptx：每个部件都是合法的 XML | 32 个部件，xmllint（libxml2）逐个读过 |
| ✅ | textutil（Apple 的 Word 读取器）读 report.docx：内容与编辑一致 | 季度报告（终稿） 本季度收入 120 万元，比上季度增长 12%。 分区数据 本节数据来自财务系统。 地区 收入 增长 华东 120 12% 华北 101 8% • 华东区贡献最大 • 新客户 30 家 • 成本下降 5% 结论 继续保持增长。 |
| ✅ | 保真：别的程序写的 .docx 改一处文字后，只有 word/document.xml 变了，其余部件逐字节相同 | 变化的部件：[word/document.xml] |
| ✅ | textutil 读 legacy.docx：改动生效，列表与表格都在 | 旧文档 第一段，由别的程序写的。 第二段已改好。 • 条目一 • 条目二 甲 乙 丙 丁 |
| ✅ | X5　textutil 读 odd.docx：读得开，其余的字都在 | 怪字符 正文：甲乙丙 丁 戊己庚辛�壬😀�癸。 列 值 格子 甲乙丙 丁 戊己庚辛�壬😀�癸 追加：甲乙丙 丁 戊己庚辛�壬😀�癸。 |
| ✅ | Quick Look（macOS 的 Office 渲染器）给四个文件各出一张缩略图 | vanilla-ql-report.docx.png、vanilla-ql-budget.xlsx.png、vanilla-ql-deck.pptx.png、vanilla-ql-flow.pptx.png |
| ✅ | X5　Quick Look 给写进过这些字符的三个文件各出一张缩略图 | odd.docx、odd.xlsx、odd.pptx |
| ✅ | 预览 HTML：内容是改后的文档，图片内联，没有脚本，带 CSP | report.docx-80a839ab767b.html |
| ✅ | Chrome 打开预览页截图 | vanilla-preview-report.png |

本机 python3 没有 python-docx/openpyxl，跳过这一项核对。

![vanilla-ql-report.docx.png](vanilla-ql-report.docx.png)

![vanilla-ql-budget.xlsx.png](vanilla-ql-budget.xlsx.png)

![vanilla-ql-deck.pptx.png](vanilla-ql-deck.pptx.png)

![vanilla-ql-flow.pptx.png](vanilla-ql-flow.pptx.png)

预览页截图：

![vanilla-preview-report.png](vanilla-preview-report.png)

### 模型收到的工具结果

1. `docx_create`（is_error=false）

```
Created /private/tmp/quire-e2e-DzLhAc/ws/report.docx (9 blocks, 6946 bytes).
```

2. `office_read`（is_error=false）

```
/private/tmp/quire-e2e-DzLhAc/ws/report.docx
Word document: 8 paragraphs, 1 tables, 1 images.
Refs [p…] and [t…] name blocks for docx_edit.

[p1] # 季度报告（草稿）
[p2] 本季度收入 **120 万元**，比上季度增长 *12%*。
[p3] ## 分区数据
[t1] table 3 rows × 3 columns
| 地区 | 收入 | 增长 |
| --- | --- | --- |
| 华东 | 120 | 12% |
| 华北 | 98 | 8% |
[p4] - 华东区贡献最大
[p5]   - 新客户 30 家
[p6] - 成本下降 5%
[p7] [image: 趋势图 8.5×4.8 cm]
[p8] {Quote} 数据截至 2026-09-30。
```

3. `docx_edit`（is_error=false）

```
Edited /private/tmp/quire-e2e-DzLhAc/ws/report.docx: replaced 1×; set t1 row 3 col 2; inserted 1 block(s) after p3; deleted 1 block(s); appended 2 block(s).
```

4. `office_read`（is_error=false）

```
/private/tmp/quire-e2e-DzLhAc/ws/report.docx
Word document: 10 paragraphs, 1 tables, 1 images.
Refs [p…] and [t…] name blocks for docx_edit.

[p1] # 季度报告（终稿）
[p2] 本季度收入 **120 万元**，比上季度增长 *12%*。
[p3] ## 分区数据
[p4] 本节数据来自**财务系统**。
[t1] table 3 rows × 3 columns
| 地区 | 收入 | 增长 |
| --- | --- | --- |
| 华东 | 120 | 12% |
| 华北 | 101 | 8% |
[p5] - 华东区贡献最大
[p6]   - 新客户 30 家
[p7] - 成本下降 5%
[p8] [image: 趋势图 8.5×4.8 cm]
[p9] ## 结论
[p10] 继续保持增长。
```

5. `docx_create`（is_error=true）

```
Error: "/tmp/quire-e2e-DzLhAc/ws/report.docx" already exists; read it with office_read and change it with docx_edit, or pass overwrite: true to replace it
```

6. `xlsx_create`（is_error=false）

```
Created /private/tmp/quire-e2e-DzLhAc/ws/budget.xlsx (2 sheet(s), 4378 bytes).
```

7. `xlsx_edit`（is_error=false）

```
Edited /private/tmp/quire-e2e-DzLhAc/ws/budget.xlsx: set 预算!C2; styled 预算!B2:D4; added sheet 备注; renamed 预算 to 明细.
```

8. `office_read`（is_error=false）

```
/private/tmp/quire-e2e-DzLhAc/ws/budget.xlsx
Excel workbook: 3 sheets
- 明细: A1:D4 (4 rows × 4 columns), frozen at A2
- 汇总: A1:B2 (2 rows × 2 columns)
- 备注: A1:A2 (2 rows × 1 columns)

Sheet "汇总", A1:B2:
| | A | B |
| --- | --- | --- |
| 1 | 总预算 | =明细!D4 → 54400 |
| 2 | 平均单价 | =AVERAGE(明细!B2:B3) → 4600 |
```

9. `pptx_create`（is_error=false）

```
Created /private/tmp/quire-e2e-DzLhAc/ws/deck.pptx (4 slide(s), 19810 bytes).
```

10. `pptx_edit`（is_error=false）

```
Edited /private/tmp/quire-e2e-DzLhAc/ws/deck.pptx: replaced 1×; set text of s2.2; set notes of slide 1; moved slide 4 to 2; deleted slide 3; added a slide.
```

11. `office_read`（is_error=false）

```
/private/tmp/quire-e2e-DzLhAc/ws/deck.pptx
PowerPoint presentation: 4 slides, 33.9×19.1 cm. Refs [sN.k] name shapes for pptx_edit set_text.
Layouts: Title Slide, Title and Content, Section Header, Two Content, Title Only, Blank

## Slide 1 · Title Slide
[s1.1] ctrTitle: 季度经营回顾
[s1.2] subTitle: 战略部
notes: 开场白

## Slide 2 · Title and Content
[s2.1] title: 趋势
[s2.2] picture "chart.png"

## Slide 3 · Title and Content
[s3.1] title: 核心要点
[s3.2] content:
  - 收入增长 13%
    - 华东区贡献最大
  - 成本下降 5%
notes: 强调华东

## Slide 4 · Title Slide
[s4.1] ctrTitle: 谢谢
[s4.2] subTitle: Q&A
```

12. `docx_edit`（is_error=false）

```
Edited /private/tmp/quire-e2e-DzLhAc/ws/legacy.docx: replaced 1×.
```

13. `office_read`（is_error=false）

```
/private/tmp/quire-e2e-DzLhAc/ws/legacy.docx
Word document: 9 paragraphs, 0 tables, 0 images.
Refs [p…] and [t…] name blocks for docx_edit.

[p1] **旧文档**
[p2] 第一段，由别的程序写的。
[p3] 第二段已改好。
[p4] 	•	条目一
[p5] 	•	条目二
[p6] 甲
[p7] 乙
[p8] 丙
[p9] 丁
```

14. `office_preview`（is_error=false）

```
Wrote the preview of /private/tmp/quire-e2e-DzLhAc/ws/report.docx to /var/folders/gn/wvr5dzpd4hs7hl3v5gh9mcj00000gn/T/quire/report.docx-80a839ab767b.html; open it in a browser.
```

15. `xlsx_create`（is_error=true）

```
Error: [sandbox: file access denied under workspace-write mode] "/tmp/quire-e2e-DzLhAc/ws/../outside.xlsx" is outside the workspace /tmp/quire-e2e-DzLhAc/ws
```

16. `office_read`（is_error=true）

```
Error: "notes.txt" is not a Word, Excel or PowerPoint file (.docx, .xlsx or .pptx)
```

17. `docx_edit`（is_error=true）

```
Error: edit delete: there is no block p99; call office_read for the current refs
```

18. `xlsx_edit`（is_error=false）

```
Edited /private/tmp/quire-e2e-DzLhAc/ws/budget.xlsx: inserted 明细 row 3; wrote 1 row(s) at 明细!A3; added chart 1 on 明细 from A1:B4; edited chart 1 on 明细.
```

19. `office_read`（is_error=false）

```
/private/tmp/quire-e2e-DzLhAc/ws/budget.xlsx
Excel workbook: 3 sheets
- 明细: A1:D5 (5 rows × 4 columns), frozen at A2
  - chart 1: bar "单价对比" at F2:M16; series 单价; labels value, legend none, y_title "元", y_min 0, no gridlines
- 汇总: A1:B2 (2 rows × 2 columns)
- 备注: A1:A2 (2 rows × 1 columns)

Sheet "明细", A1:D5:
| | A | B | C | D |
| --- | --- | --- | --- | --- |
| 1 | 项目 | 单价 | 数量 | 小计 |
| 2 | 服务器 | 8,000 | 5 | =B2*C2 → 40,000 |
| 3 | 存储 | 500 | 4 | =B3*C3 → 2000 |
| 4 | 带宽 | 1,200 | 12 | =B4*C4 → 14,400 |
| 5 | 合计 |  |  | =SUM(D2:D4) → 56,400 |
```

20. `office_read`（is_error=false）

```
/private/tmp/quire-e2e-DzLhAc/ws/budget.xlsx
Excel workbook: 3 sheets
- 明细: A1:D5 (5 rows × 4 columns), frozen at A2
  - chart 1: bar "单价对比" at F2:M16; series 单价; labels value, legend none, y_title "元", y_min 0, no gridlines
- 汇总: A1:B2 (2 rows × 2 columns)
- 备注: A1:A2 (2 rows × 1 columns)

Sheet "汇总", A1:B2:
| | A | B |
| --- | --- | --- |
| 1 | 总预算 | =明细!D5 → 56400 |
| 2 | 平均单价 | =AVERAGE(明细!B2:B4) → 3233.3333333 |
```

21. `docx_edit`（is_error=false）

```
Edited /private/tmp/quire-e2e-DzLhAc/ws/report.docx: added comment 0 on p2.
```

22. `docx_edit`（is_error=false）

```
Edited /private/tmp/quire-e2e-DzLhAc/ws/report.docx: replied to comment 0; resolved comment 0.
```

23. `office_read`（is_error=false）

```
/private/tmp/quire-e2e-DzLhAc/ws/report.docx
Word document: 10 paragraphs, 1 tables, 1 images; 2 comments.
Refs [p…] and [t…] name blocks for docx_edit.

[p1] # 季度报告（终稿）
[p2] 本季度收入 **120 万元**，比上季度增长 *12%*。
[p3] ## 分区数据
[p4] 本节数据来自**财务系统**。
[t1] table 3 rows × 3 columns
| 地区 | 收入 | 增长 |
| --- | --- | --- |
| 华东 | 120 | 12% |
| 华北 | 101 | 8% |
[p5] - 华东区贡献最大
[p6]   - 新客户 30 家
[p7] - 成本下降 5%
[p8] [image: 趋势图 8.5×4.8 cm]
[p9] ## 结论
[p10] 继续保持增长。

Comments (docx_edit reply, resolve or delete_comment take the number):
- comment 0 by 审阅人 (resolved) on p2 "120 万元": 数字请财务复核
  - comment 1 by Agent: 已复核，无误
```

24. `office_read`（is_error=false）

```
/private/tmp/quire-e2e-DzLhAc/ws/review.docx
Word document: 3 paragraphs, 0 tables, 0 images; 4 tracked changes (the text shows them accepted); track changes is on.
Refs [p…] and [t…] name blocks for docx_edit.

[p1] # 合同草稿
[p2] 付款期限为六十天。
[p3] 违约金按日万分之三计算。

Tracked changes (docx_edit accept or reject take the number, or a block, or neither for all):
- change 1: deleted by 王芳 in p2 "三"
- change 2: inserted by 王芳 in p2 "六"
- change 3: deleted by 李雷 in p3 "五"
- change 4: inserted by 李雷 in p3 "三"
```

25. `docx_edit`（is_error=false）

```
Edited /private/tmp/quire-e2e-DzLhAc/ws/review.docx: accepted the changes in p2; rejected every change; track changes off.
```

26. `office_read`（is_error=false）

```
/private/tmp/quire-e2e-DzLhAc/ws/review.docx
Word document: 3 paragraphs, 0 tables, 0 images.
Refs [p…] and [t…] name blocks for docx_edit.

[p1] # 合同草稿
[p2] 付款期限为六十天。
[p3] 违约金按日万分之五计算。
```

27. `office_read`（is_error=false）

```
/private/tmp/quire-e2e-DzLhAc/ws/flow.pptx
PowerPoint presentation: 3 slides, 33.9×19.1 cm. Refs [sN.k] name shapes for pptx_edit set_text.
Layouts: Title Slide, Title and Content, Section Header, Two Content, Title Only, Blank

## Slide 1 · Title Only
[s1.1] title: 项目流程
[s1.2] SmartArt "流程图" (set_text takes s1.2.k for node k):
  - [s1.2.1] 需求调研
  - [s1.2.2] 方案设计
  - [s1.2.3] 开发上线
    - [s1.2.4] 灰度发布

## Slide 2 · Title and Content
[s2.1] title: 人员分工
[s2.2] table 3×3 "Table 3"
| 阶段 | 负责人 | 周期 |
| --- | --- | --- |
| 调研 | 王芳 | 2 周 |
| 开发 | 李雷 | 6 周 |

## Slide 3 · Title Only
[s3.1] title: 备注
[s3.2] 文本框 3: 组合里的第一段
[s3.3] 文本框 4: 组合里的第二段
```

28. `pptx_edit`（is_error=false）

```
Edited /private/tmp/quire-e2e-DzLhAc/ws/flow.pptx: set text of s1.2.4; set text of s1.2.1; set text of s3.3.
```

29. `office_read`（is_error=false）

```
/private/tmp/quire-e2e-DzLhAc/ws/flow.pptx
PowerPoint presentation: 3 slides, 33.9×19.1 cm. Refs [sN.k] name shapes for pptx_edit set_text.
Layouts: Title Slide, Title and Content, Section Header, Two Content, Title Only, Blank

## Slide 1 · Title Only
[s1.1] title: 项目流程
[s1.2] SmartArt "流程图" (set_text takes s1.2.k for node k):
  - [s1.2.1] 需求评审
  - [s1.2.2] 方案设计
  - [s1.2.3] 开发上线
    - [s1.2.4] 全量发布

## Slide 2 · Title and Content
[s2.1] title: 人员分工
[s2.2] table 3×3 "Table 3"
| 阶段 | 负责人 | 周期 |
| --- | --- | --- |
| 调研 | 王芳 | 2 周 |
| 开发 | 李雷 | 6 周 |

## Slide 3 · Title Only
[s3.1] title: 备注
[s3.2] 文本框 3: 组合里的第一段
[s3.3] 文本框 4: 组合里改过的第二段
```

30. `docx_create`（is_error=false）

```
Created /private/tmp/quire-e2e-DzLhAc/ws/odd.docx (4 blocks, 6146 bytes).
```

31. `docx_edit`（is_error=false）

```
Edited /private/tmp/quire-e2e-DzLhAc/ws/odd.docx: appended 1 block(s); added comment 0 on p2.
```

32. `office_read`（is_error=false）

```
/private/tmp/quire-e2e-DzLhAc/ws/odd.docx
Word document: 4 paragraphs, 1 tables, 1 images; 1 comments.
Refs [p…] and [t…] name blocks for docx_edit.

[p1] # 怪字符
[p2] 正文：甲乙丙 丁 戊己庚辛�壬😀�癸。
[t1] table 2 rows × 2 columns
| 列 | 值 |
| --- | --- |
| 格子 | 甲乙丙 丁 戊己庚辛�壬😀�癸 |
[p3] [image: 图甲乙丙 丁 戊己庚辛�壬😀�癸 8.5×4.8 cm]
[p4] 追加：甲乙丙 丁 戊己庚辛�壬😀�癸。

Comments (docx_edit reply, resolve or delete_comment take the number):
- comment 0 by 审甲乙丙 丁 戊己庚辛�壬😀�癸阅 on p2 "正文": 批注：甲乙丙 丁 戊己庚辛�壬😀�癸
```

33. `xlsx_create`（is_error=false）

```
Created /private/tmp/quire-e2e-DzLhAc/ws/odd.xlsx (1 sheet(s), 3480 bytes).
```

34. `xlsx_edit`（is_error=false）

```
Edited /private/tmp/quire-e2e-DzLhAc/ws/odd.xlsx: set 表一!A3; added sheet 二 表.
```

35. `office_read`（is_error=false）

```
/private/tmp/quire-e2e-DzLhAc/ws/odd.xlsx
Excel workbook: 2 sheets
- 表一: A1:B3 (3 rows × 2 columns)
- 二 表: A1:A1 (1 rows × 1 columns)

Sheet "表一", A1:B3:
| | A | B |
| --- | --- | --- |
| 1 | 名称 | 值 |
| 2 | 格甲乙丙 丁 戊己庚辛�壬😀�癸 | 1 |
| 3 | 改甲乙丙 丁 戊己庚辛�壬😀�癸 |  |
```

36. `pptx_create`（is_error=false）

```
Created /private/tmp/quire-e2e-DzLhAc/ws/odd.pptx (1 slide(s), 14913 bytes).
```

37. `pptx_edit`（is_error=false）

```
Edited /private/tmp/quire-e2e-DzLhAc/ws/odd.pptx: set text of s1.2; added a slide.
```

38. `office_read`（is_error=false）

```
/private/tmp/quire-e2e-DzLhAc/ws/odd.pptx
PowerPoint presentation: 2 slides, 33.9×19.1 cm. Refs [sN.k] name shapes for pptx_edit set_text.
Layouts: Title Slide, Title and Content, Section Header, Two Content, Title Only, Blank

## Slide 1 · Title and Content
[s1.1] title: 题甲乙丙 丁 戊己庚辛�壬😀�癸
[s1.2] content: 改甲乙丙 丁 戊己庚辛�壬😀�癸
notes: 注甲乙丙 丁 戊己庚辛�壬😀�癸

## Slide 2 · Title Only
[s2.1] title: 加甲乙丙 丁 戊己庚辛�壬😀�癸
```

39. `xlsx_create`（is_error=true）

```
Error: a sheet named "A" already exists
```

40. `xlsx_create`（is_error=true）

```
Error: "" is not a valid sheet name (1–31 characters, none of \ / ? * [ ] :)
```

41. `xlsx_edit`（is_error=true）

```
Error: a sheet named "表一" already exists
```

42. `xlsx_edit`（is_error=false）

```
Edited /private/tmp/quire-e2e-DzLhAc/ws/odd.xlsx: renamed 二 表 to 三表; set 三表!B1; set 三表!C1; set 三表!D1.
```

43. `office_read`（is_error=false）

```
/private/tmp/quire-e2e-DzLhAc/ws/odd.xlsx
Excel workbook: 2 sheets
- 表一: A1:B3 (3 rows × 2 columns)
- 三表: A1:D1 (1 rows × 4 columns)

Sheet "三表", A1:D1:
| | A | B | C | D |
| --- | --- | --- | --- | --- |
| 1 | 新甲乙丙 丁 戊己庚辛�壬😀�癸 | x | =LEN(B1) → 1 | =B1="x" → TRUE |
```

44. `pptx_create`（is_error=false）

```
Created /private/tmp/quire-e2e-DzLhAc/ws/lines.pptx (1 slide(s), 14820 bytes).
```

45. `pptx_edit`（is_error=false）

```
Edited /private/tmp/quire-e2e-DzLhAc/ws/lines.pptx: set text of s1.2.
```

46. `office_read`（is_error=false）

```
/private/tmp/quire-e2e-DzLhAc/ws/lines.pptx
PowerPoint presentation: 1 slides, 33.9×19.1 cm. Refs [sN.k] name shapes for pptx_edit set_text.
Layouts: Title Slide, Title and Content, Section Header, Two Content, Title Only, Blank

## Slide 1 · Title and Content
[s1.1] title: 换行
[s1.2] content:
  - 甲
  - 乙
notes: 第一行 / 第二行 / 第三行 / 第四行
```


## dsh web：人在右侧栏直接编辑 Word / Excel / PowerPoint

| | 步骤 | 详情 |
| --- | --- | --- |
| ✅ | 准备：用 quire 写出三个文件，sdk profile 跑一轮建出会话，web 模板 profile 装上本包 |  |
| ✅ | 启动 dsh web（随机端口） |  |
| ✅ | 无头 Chrome |  |
| ✅ | 客户端模块：boot 清单里有 @precinct/quire，apply 已运行（样式已注入） |  |
| ✅ | 在会话的右侧栏打开 预算.xlsx，显示的是 Quire 编辑器 |  |
| ✅ | 表格：A5 输入文字、D5 输入公式，自动保存；文件里有公式和重算后的缓存值 3264 |  |
| ✅ | 表格：选区 ⌘B 加粗写进样式；工具栏撤销把文件恢复到加粗前 |  |
| ✅ | Agent 在外部改了 B2：编辑器自动载入新内容（编辑栏显示 9000） |  |
| ✅ | 表格：输入 =SUM 弹出函数提示，Tab 补全后写成 SUM(D2:D3)，缓存值 59400 |  |
| ✅ | 表格：选中 A1:D3 升序排序，带宽排到第 2 行，公式随行移动 |  |
| ✅ | 表格：拖动填充柄把 G1「第1周」向下填充，得到 第2周、第3周 |  |
| ✅ | 表格：右键菜单「所有框线」给 A1:D4 加上细边框 |  |
| ✅ | 表格：开启筛选，在 A 列筛选面板里去掉「带宽」，第 2 行被隐藏 |  |
| ✅ | 表格：选中 A1:C3 插入柱形图，系列引用 B2:B3、分类 A2:A3，网格上画出图表 |  |
| ✅ | 表格：筛选隐藏的第 2 行（带宽）不画进图表，系列引用不变 |  |
| ✅ | 表格：拖动图表，锚点写进 drawing 的 twoCellAnchor |  |
| ✅ | 表格：右键图表改成折线图 |  |
| ✅ | 表格：右键「图表选项…」打开数据标签、写数值轴标题和最小值、关掉网格线，写进图表部件并画出来 |  |
| ✅ | 表格：选中图表按 Delete 删除，图表部件一并移除 |  |
| ✅ | 文档：段尾打字、回车分段、选中加粗，自动保存；图片原样保留 |  |
| ✅ | 文档：改表格单元格（120 → 130） |  |
| ✅ | 文档：选中段落改字体为黑体、行距 1.5 倍，写进 w:rFonts 和 w:spacing |  |
| ✅ | 文档：⌘F 查找栏显示 1/1，全部替换「华东区」→「华东地区」 |  |
| ✅ | 文档：粘贴一张图片，插在当前段落后并保存进文件 |  |
| ✅ | 文档：在页眉写「内部资料」，工具栏 # 在页脚插入页码 |  |
| ✅ | 文档：页面设置改为横向，纸张变宽 |  |
| ✅ | 文档：选中「本季度收入」新建批注，写进 comments.xml，正文有批注范围和引用 |  |
| ✅ | 文档：回复批注写进 commentsExtended（paraIdParent），再标记为已解决 |  |
| ✅ | 文档：在开头插入目录（TOC 域 + 书签），目录列出「季度报告」「结论」，每项带点线和页码（PAGEREF） |  |
| ✅ | 文档：标题改成「结论与展望」后更新目录，目录项跟着变 |  |
| ✅ | 文档：粘贴网页里复制的 HTML 表格，插成 Word 表格（表头行、单元格内换行） |  |
| ✅ | 演示：双击标题进入编辑，⌘A 全选后改写，Esc 保存 |  |
| ✅ | 演示：拖动副标题，位置写进 a:xfrm |  |
| ✅ | 演示：改备注，切换页面时保存（原有备注没有被清掉） |  |
| ✅ | 演示：用文件自己的版式新建幻灯片，再撤销 |  |
| ✅ | 演示：插入五角星形状，填充改成红色 |  |
| ✅ | 演示：⌘D 复制出一个相同的形状 |  |
| ✅ | 演示：Shift 多选两个星形，组合写进 p:grpSp，再取消组合 |  |
| ✅ | 演示：两个星形加「淡入」动画写进 p:timing（编辑区显示序号），切换效果「推入」写进 p:transition |  |
| ✅ | 通用：撤销下拉按步列出操作，选「撤销 2 步」一次撤掉切换和动画，形状保留 |  |
| ✅ | 演示：幻灯片母版视图里插入文本框，写进 slideMaster1.xml；回到普通视图，幻灯片上也显示 |  |
| ✅ | 通用：状态栏显示「幻灯片 1 / 2」，缩放滑块 + 放大一档（比例与画面一致），点百分比回到适应窗口 |  |
| ✅ | 演示：放映从当前页开始，→ 翻到第 2 页，Esc 退出 |  |
| ✅ | 演示：一个星形加「强调 · 脉冲」、另一个加「退出 · 飞出」，写成 emph / exit 动画（退出结束时隐藏） |  |
| ✅ | 演示：浏览器拦截观众窗口时，改在本窗口全屏显示观众画面，右下角按钮切回演示者视图 |  |
| ✅ | 通用：文件 › 新建 › 空白 Word 文档，写进工作区并在新标签里用 Quire 打开 |  |
| ✅ | SmartArt：双击节点「方案设计」改写，数据模型和 PowerPoint 存的绘图都改了 |  |
| ✅ | SmartArt：在父节点的形状里改子节点那一行，子节点的数据跟着改，绘图里仍缩进一级；没有自带颜色的文字按形状样式（fontRef）显示为白色 |  |
| ✅ | 表格：右键单元格在下方插入行、在右侧插入列，再删掉「周期」列，行列和网格宽度一起写进文件 |  |
| ✅ | 组合：双击组合里的文本框直接改字，组合保持不变 |  |
| ✅ | 大文件：脚本生成、公式不带结果的 2 万行表格打开时算出全部公式，用时 4.1 秒；函数核对页 71 个难点函数与 Excel 的答案一致（71/71） |  |
| ✅ | 大文件：改 F2 后整本重算并写回（3.9 秒），汇总页 SUMIFS 合计与明细累计、SUMPRODUCT 两项核对都为 0 |  |
| ✅ | 大文件：长文档按纸张分成 107 页，打开并排好版用时 1.7 秒 |  |
| ✅ | 大文件：120 页演示文稿打开用时 1.0 秒，缩略图栏翻到最后一页 |  |
| ✅ | 标注：点工具栏的「标注」进入框选，在第 120 页拖框框住文本框后写下问题，弹窗里带上框选区域的截图；回车后聊天框上方只多一个「1 条标注」胶囊，卡片「大演示.pptx · 第 120 页 [s120.2]「原文」：问题」连同截图收在胶囊里，聊天框文字不变；形状描上虚线框、缩略图带圆点 |  |
| ✅ | 文档：导航窗格列出长文档的 161 个标题，点「第 30 章」跳到第 79 页并高亮这一章，折叠后它下面的 3 个小节收起 |  |
| ✅ | 标注：⇧⌘M 进入框选，框住标题和下一段，标注写成首尾两个段落编号 [p814]–[p815]；Esc 关掉不留痕迹 |  |
| ✅ | 标注：在文档里框住「毛利率同比上升」再标注，胶囊里累积到 2 条，第二条带 office_read 的段落编号 [pN] 和这段文字的截图，原文在文档里标出 |  |
| ✅ | 标注：表格里点「标注」拖框，框到的单元格选中并写成 汇总!B3:D5，带上框内的值；取消后不加卡片 |  |
| ✅ | 标注：表格单元格右键「标注问题…」，第三条写明 汇总!N2、显示的值和公式；三个文件的标注都收在聊天框上方的「3 条标注」胶囊里，不占地方 |  |
| ✅ | 标注：从标注菜单移除这个表格的标注，聊天框上方剩下另外两张卡片，表格上的标记随之消失 |  |
| ✅ | 标注卡片：点胶囊展开列表，每条带截图；点 ✎ 改写第一张卡片的说明，回车保存；点第二张卡片的 × 移除它，胶囊变成「1 条标注」 |  |
| ✅ | 发送：在聊天框输入「按标注改一下」回车，卡片和编辑器里的标记随即清空；模型在同一轮收到这句话、附带的标注 "1. 大演示.pptx · 第 120 页 [s120.2]「•渠道结构进一步优化 –线上占比提升到 42% •新产品线贡献三成收入」：要点改成三条，每条带数字" 和 1 张框选截图，删掉的那条没有发出 |  |

## Alcove 里的预览：本机页面服务、只读页面、标注、office_preview

| | 步骤 | 详情 |
| --- | --- | --- |
| ✅ | 准备：一份带两张图和一条批注的审阅稿；两个 profile，一个只有 quire，一个另装了代替 Alcove bridge 的假宿主 | dsh 0.2.2-rc.5 |
| ✅ | 没有 alcoveHost：office_preview 照旧写 HTML（Q28） |  |
| ✅ | 没有 alcoveHost：不起服务，dsh 进程没有监听任何端口（Q1） |  |
| ✅ | 拿到 alcoveHost：登记 .docx，地址是 http://127.0.0.1:端口/<32 位十六进制令牌>/?file={path}（Q2、Q4） |  |
| ✅ | 只监听 127.0.0.1（Q3） | 127.0.0.1:55962 |
| ✅ | 令牌不对或没有令牌：页面和每个接口都答 404，不带任何内容（Q5） |  |
| ✅ | 来源不对：别的来源、别的主机名、跨站的子资源和嵌入都答 403；窗格自己打开页面照常（Q6） |  |
| ✅ | 只开工作区里的 Word 文件：..、绝对路径、指到外面的链接、别的类型都不开（Q7） |  |
| ✅ | 只读：文档以 writable:false 打开，保存、撤销、重做、新建、另存、打印的接口都答 403，文件一个字节没变（Q8、Q16） |  |
| ✅ | 图按地址给：文档数据里没有内嵌的图，每个地址取到的就是文件里那张图，可以一直缓存（Q10、Q11） | Word 文件 8703 字节，文档数据 3973 字节 |
| ✅ | 改了文字：图的地址不变（Q12） |  |
| ✅ | 删掉一张图：它的地址失效，留下的还在（Q13） |  |
| ✅ | 无头 Chrome 当窗格 |  |
| ✅ | 页面在宽窗口里打开：编辑器、两张图都画出来，导航窗格照原样开着，没有脚本错误和被内容策略拦下的请求（Q15） |  |
| ✅ | 页面在窄窗格里打开（580 像素宽）：正文不能编辑，导航窗格和批注栏收着，没有打印和导出 PDF，标注按钮在，纸张没被挤掉（Q15、Q16、Q18） | 纸张 541 像素宽；第 1 页，共 1 页　　126 字 |
| ✅ | 顶上的提示和「用 Word 打开」：点按钮，宿主收到 openFile，路径是这份文件在工作区里的相对路径（Q17） |  |
| ✅ | 标注显示在页面顶上：框选、写下意见，顶上多出一栏写着「下一条消息会带上这 N 条标注」，点开是带截图的卡片（Q21） | 标书/投标文件-审阅稿 +1.docx · [p3]「本项目的响应时间不超过 15 分钟，由驻场工程师负」：甲：响应时间写清楚依据；标书/投标文件-审阅稿 +1.docx · [p6]「售后服务按招标文件第三章执行。」：乙：这一条不要了 |
| ✅ | 删掉一条标注：顶上的条数跟着变（Q21） |  |
| ✅ | 文件变了：几秒内原地换成新内容，不整页重载，图还在（Q19） |  |
| ✅ | 标注框开着时不换内容：文件又变了，6 秒里正在写的标注和页面都不动；标注加上之后才换（Q20） |  |
| ✅ | 下一条亲手输入的消息带走标注：在另一个会话里发消息，模型同一轮收到三条标注和三张截图；文件改过之前标的两条带着「编号可能已经错位，请按原文找」，之后标的那条没有；页面顶上的一栏随之消失（Q22、Q23） | 1. 标书/投标文件-审阅稿 +1.docx · [p3]「本项目的响应时间不超过 15 分钟，由驻场工程师负」：甲：响应时间写清楚依据 / 2. 标书/投标文件-审阅稿 +1.docx · [p7]「质保期为三年，自验收合格之日起算。」：丙：质保期和招标文件对一下 / 3. 标书/投标文件-审阅稿 +1.docx · [p8]「交货期为合同签订后 45 天。」：丁：交货期改成 30 天 |
| ✅ | office_preview：请宿主把窗格开到这份文件的预览页，返回里不带地址，也不再写 HTML 文件（Q26） | Opened the preview of /private/tmp/quire-e2e-60x9di/ws/标书/投标文件-审阅稿 +1.docx in Alcove's pane, beside the conversation. |
| ✅ | 宿主不让开：工具不报错，只在返回里说明原因（Q27） | The preview of /private/tmp/quire-e2e-60x9di/ws/标书/投标文件-审阅稿 +1.docx was not opened in Alcove's pane: the user has taken over the pane. The file itself is fine; the user can open the preview by clicking the file in Alcove. |
| ✅ | office_preview：表格照旧写 HTML（Q29） |  |
| ✅ | 运行时退出：页面顶上显示「预览已断开，说「打开预览」重开」（Q24） |  |
| ✅ | 重启后令牌换了，且 syncPins 失败时后续 stat 自动补发（含清空至 0 条，Q4） |  |
| ✅ | package.json：alcove 字段声明 protocol 1、personal、previews [".docx"]；页面用到的文件都在随包发布的 files 里（Q30） |  |

## 引擎：别的插件带着引擎文件来调（编号见 docs/engine-failure-modes.md）

| | 步骤 | 详情 |
| --- | --- | --- |
| ✅ | 装进真实 dsh：quire 包，加一个带着引擎文件拷贝的探针插件 | 拷进探针的引擎文件：docx.js、image.js、listnum.js、md.js、pkg.js、symbol.js、xml.js、zip.js |
| ✅ | 准备工作区：一份手写 WordprocessingML 的招标文件（5 节、样式带的多级编号、格子里的列表、符号字体、内容控件、嵌套表、填空线、书签、图片），四张图 | 60 个有名字的块 |
| ✅ | 第一回合：假模型调 office_read，再让探针用引擎读同一份文件（默认和全读各一次） | 模型看到的工具：8 个 quire 工具，加 engine_call |
| ✅ | K1　office_read 读出的文字和改动前的引擎逐字相同 | 1928 个字符，和 e2e/gen/golden/tender-read.txt 相同 |
| ✅ | K2　docxUiModel 的默认模型和改动前的引擎逐字相同，图片仍整张内嵌 | 和 e2e/gen/golden/tender-model.json 相同 |
| ✅ | K4　探针只带了 docx.js 顺着 import 走得到的文件，没有编辑器、宿主和工具注册 | docx.js、image.js、listnum.js、md.js、pkg.js、symbol.js、xml.js、zip.js |
| ✅ | N1　标题样式带的多级编号 | 第一章 1.1 1.2 第二章 2.1 （一） （二） 第三章 第四章 |
| ✅ | N2　上一级前进后，下一级从头数 |  |
| ✅ | N3　要求全用阿拉伯数字的级别（w:isLgl）不写成「一.1」 |  |
| ✅ | N4　共用一套定义的列表：没说重新开始的接着数，说了的从头数 |  |
| ✅ | N5　正文和表格格子共用一套计数 |  |
| ✅ | N6　格子里的项目符号 |  |
| ✅ | N7　编号写在段落样式里、段落自己没有 numPr |  |
| ✅ | N8　numId 为 0 的段落没有编号 |  |
| ✅ | N9　汉字数字过十 |  |
| ✅ | N10　不认识的编号格式按阿拉伯数字给出 |  |
| ✅ | N11　格子里被内容控件包住的段落读得出 |  |
| ✅ | N12　分节符：方向，下一节怎么开始 |  |
| ✅ | N13　段前分页：写在段落上的和写在样式里的 |  |
| ✅ | N14　嵌套表里的段落只数一遍 |  |
| ✅ | N16　编号和正文分开给 |  |
| ✅ | N17　列表定义指向另一套定义（numStyleLink） |  |
| ✅ | N18　被内容控件包住的表格行也计数；行号够不着它，读的时候说明有几行 |  |
| ✅ | S1　插入的符号（Wingdings F0AB） |  |
| ✅ | S2　方框、对勾、带勾的方框 |  |
| ✅ | S3　直接打出来的私用区字符 |  |
| ✅ | S4　键盘打的字符配符号字体 |  |
| ✅ | S5　列表的项目符号 |  |
| ✅ | S6　认不出字体的私用区字符读成 ★ |  |
| ✅ | S7　符号字体的 run 里的汉字原样 |  |
| ✅ | S8　别的符号字体：▲、※、☑ |  |
| ✅ | S9　表格格子里的符号 |  |
| ✅ | S10　电话这类图形不读成 ★；字符表可以单独调 | 电话读成 🕿 |
| ✅ | B6　列出原有的书签：标题上的、跨段的、表格格子里的 |  |
| ✅ | N1–N17　Quick Look（Apple 的 Office 读取器）自己算出的自动编号和引擎一致 | 32 个带编号的段落逐个相同，正文、格子和嵌套表连着数这一点也一致；只在 Quick Look 不认的三处不同：w:isLgl（它写「一.1」）、列表重新开始（它接着数成「8)」）、内容控件里的表格行（它整行不读，后面少数一个） |
| ✅ | 第二回合：假模型用 docx_edit 走限定替换，再让探针做替换、整格写入、书签、删范围、插表格、复制行、插图 | 65 次引擎调用 |
| ✅ | K5　不带新字段、不用新操作时，Agent 的工具和编辑器的操作都和以前一样 | replace 带着 docx_edit 参数表里的 block、table、row、col 照旧在全文里找，遇到多处照旧报错；cell 的 text 照旧压成纯文字；delete 的 blocks 照旧留着分节符、不清图片；Markdown 的图和编辑器的 image 照旧 16 厘米；row 照旧不记字体 |
| ✅ | R1　限定在一块里，别的块一个字不变；同样的限定经 docx_edit 也生效 | 只有这一段变了；docx_edit 带 block 和 nth 得到同样的段落 |
| ✅ | R3　第 2 处：三处相同的空白只换中间一处 |  |
| ✅ | R5　只替换空白，下划线还在 | textutil 读到的值带下划线 |
| ✅ | R6　被拆成三个 run 的空白整段吃掉 |  |
| ✅ | R7 N15　空白前紧挨着普通空格：用读到的 at 换，普通空格原样 |  |
| ✅ | R4　at 指的位置上不是 find | ops[0] (replace): the text at offset 1 is "期：    ", not "      "; read the document again |
| ✅ | R8　加高亮和加粗只落在新文字上 |  |
| ✅ | R9　去高亮：下划线和字体还在 |  |
| ✅ | R2　限定在一格里，别的格和别的块不变 |  |
| ✅ | R10　范围里有几处、又没说第几处 | ops[0] (replace): "        " occurs 3 times there; give nth to pick one, or set all: true |
| ✅ | R11　范围里没有这段文字 | ops[0] (replace): "没有这段字" was not found there |
| ✅ | R12　新文字里的 < 和 & 转义了 |  |
| ✅ | X1　新文字里 XML 放不进去的字符不进文件，其余的字都在 | 12 个部件，xmllint（libxml2）逐个读过 |
| ✅ | X2　属性里的同样处理：图的替代文字 |  |
| ✅ | X3　私用区的字、基本平面之外的字和 U+FFFD 没有被一起去掉 |  |
| ✅ | X4　垂直制表符和换页符各换成一个空格 |  |
| ✅ | X7　半个代理对写成 U+FFFD，没有被悄悄去掉 |  |
| ✅ | X10　带修订的改动里，新旧两个字只差半个代理对：删掉的、插入的、留下的都是完整的字 |  |
| ✅ | R13　整格写入：嵌套表还在，一字未动 |  |
| ✅ | R14　整格写入：只有写了 highlight 的 run 有高亮 |  |
| ✅ | R15　整格写入：新文字是原来的字体字号 |  |
| ✅ | R16　整格写入：原来的空格子，字体取自段落标记 |  |
| ✅ | R17　整格写入：三段，逐段对上，带标记的一段加粗 |  |
| ✅ | R18　整格写入：格子以段落结尾 |  |
| ✅ | R19　整格写入：内容控件里的旧字清掉了 |  |
| ✅ | R20　整格写入：格子的宽度和底纹不变 |  |
| ✅ | R21　整格写入：格子里原有的书签还在，圈着新文字 |  |
| ✅ | R22　整格写入：上一次写的加粗、原来表头的加粗，都不带给新文字 |  |
| ✅ | R23　整格写入：格子开头是符号字体的方框时，新文字不跟着用符号字体 |  |
| ✅ | R24　整格写入：内容控件里既有字又有嵌套表，旧字清掉、嵌套表留下 |  |
| ✅ | R25　加高亮：空白后面同一个 run 里的制表符不跟着变 |  |
| ✅ | R25　加高亮：替换跨过同一个 run 里的几个文字元素时，后面的制表符和文字也不跟着变 | [["【已填】",false,true],["",true,false],["ef",false,false]] |
| ✅ | R1–R25　editDocx 也认这些写法 | replaced 1×; set t4 row 2 col 4 |
| ✅ | B1　新书签起止成对，id 不和原有的撞 | id：1、2、4、5、3 |
| ✅ | B2　书签圈住从起点块到终点块 |  |
| ✅ | B3　不合法的名字 | 3 种都报错 |
| ✅ | B4　重名报错；带 move 时只剩一对，圈的是新范围 |  |
| ✅ | B5　起止都是表格：标记在表格前后，不在表格里面 |  |
| ✅ | B7　列出的位置就是 docx_edit 的块编号 |  |
| ✅ | B8　往范围里插一段，书签照样圈住 |  |
| ✅ | B9　起点在终点后面 | ops[0] (bookmark): p42 comes after p36 |
| ✅ | B1 B2　Quick Look 认得新书签，位置在那一章标题前 |  |
| ✅ | D1　被删光的节不留只有分节符的空段 | 剩 22 块，3 节 |
| ✅ | D2　留下的偏离表还在横向的一节里 |  |
| ✅ | D3　文末的页面设置是留下的最后一节的 | 页边距是第四节的 1800，页眉是第四节自己的 |
| ✅ | D4　分节符所在的段落被删：设置挪到这一节留下的最后一块上 | 留下的最后一块是表格时补了一个空段；是段落时直接放在它上面 |
| ✅ | D5　前面的节没了，靠继承拿的页眉页脚自己带上 |  |
| ✅ | D6　文末恰好一个 w:sectPr |  |
| ✅ | D7　没有哪个段落带两个 w:sectPr |  |
| ✅ | D8　范围写反了，或者块不存在 | ops[0] (delete): p55 comes after p1；ops[0] (delete): there is no block p999; reload the document |
| ✅ | D11　最后一节本来就是空的：删别处的块不动它 |  |
| ✅ | D12　整本删光：文末那一节靠继承拿的页眉自己带上 |  |
| ✅ | D9　一头在被删范围里的书签，另一头也清掉 |  |
| ✅ | D9　删掉加了书签的表格：表格旁边的书签标记一起清掉，跨到表格的书签也清掉 | [{"name":"前一段","from":"p1","to":"p1"}] |
| ✅ | N19　下一级有 startOverride：上一级前进后，下一级回到改过的起始值 | 1 1.5 1.6 2 2.5 |
| ✅ | D10　别的读者读到的内容：留下的都在，删掉的都不在 |  |
| ✅ | D1–D9　editDocx 删同样的范围，得到同样的正文 |  |
| ✅ | D5　Quick Look 读到的页眉：前两节还是原来第一节的，最后一节是它自己的 |  |
| ✅ | T1　指定样式的表格没有写死的边框、底纹和表头加粗 |  |
| ✅ | T2　样式写名字和写 id 都认 |  |
| ✅ | T3　样式不存在 | there is no table style "没有的样式" in this document; it has: Normal Table (a1), Table Grid (a5), Quire Table (QuireTable) |
| ✅ | T4　editDocxUi 的 table 也认 style |  |
| ✅ | W1　复制出的行（带 keepFont）：每格的段落标记记着字体 |  |
| ✅ | W2　往新行写字，字体字号和被复制的那一行相同 | 超融合一体机 仿宋 21\|某品牌 仿宋 21；textutil 读到 10.5 磅 |
| ✅ | W3　被复制的那一行不变 |  |
| ✅ | W4　新行不带纵向合并 |  |
| ✅ | W5　被复制的格子开头是符号字体的方框：记下的是后面文字的字体，不是符号字体 |  |
| ✅ | P1　指定宽度 |  |
| ✅ | P2　宽不超过版心 |  |
| ✅ | P3　高不超过版心的九成 | 10.64×22.16 厘米 |
| ✅ | P4　版心按图所在的那一节算 | 横向一节 25.70 厘米，纵向一节 14.65 厘米，文末一节 15.00 厘米 |
| ✅ | P5　指定的宽度比版心宽 |  |
| ✅ | P6　图上两处尺寸一致 |  |
| ✅ | P7　图题紧跟在图下面，居中 |  |
| ✅ | P8　图和图题留在同一页：keepNext |  |
| ✅ | P15　原文件里本来没人用的图片不动 |  |
| ✅ | P17　往表格格子里插图 | ops[0] (picture): a picture goes after or before a block; a table cell cannot take one |
| ✅ | P9　名字相同的图有两张 | ops[1] (picture_replace): 2 pictures are named "原图A"; give each its own name |
| ✅ | P18　找不到这个名字的图 | ops[0] (picture_replace): there is no picture named "没有这张图" |
| ✅ | P22　名字对上的是一个组合，不是单张图 | ops[0] (picture_replace): "组合 5" is a group of pictures; only a single picture can be replaced |
| ✅ | P1–P8　editDocx 也认 picture，结果一样 |  |
| ✅ | P19　默认段落样式带首行缩进和固定行距：图所在的段落自己写明不缩进、单倍行距 | 样式没有缩进和固定行距的文档里，段落属性只有居中和 keepNext |
| ✅ | P20　Quick Look 读到每一张图，尺寸对得上 | 尺寸（磅）：728×364、415×207、301×628、170×127、425×212 |
| ✅ | 第三回合：按全读给出的位置换图、删图 | 带图的段落：原图A 在 p59，图 01-4 在 p61 |
| ✅ | P10　换图之后位置、名字都不变 |  |
| ✅ | P11　换图之后的尺寸：宽不变，高按新图的比例，仍不超过版心的九成 | 原图带的裁剪没有跟到新图上 |
| ✅ | P12　换图之后旧图片不在包里 |  |
| ✅ | P16　新格式的图片登记了内容类型 |  |
| ✅ | P13　按范围删掉带图的段落，图片不在包里 |  |
| ✅ | P14　还有别处在用的图片不清 | 两段共用的删一段还在；正文都删了，页眉还在用，部件留着 |
| ✅ | unzip -t：写出的每个文件都是完整的 zip | 51 个文件 |
| ✅ | Quick Look 打得开写出的每个文件 | 51 个文件 |

Quick Look 画出的第一页：夹具本身，和删掉格式章以外的内容之后（页眉还在，标题的自动编号从「第三章」变成了「第一章」，Word 里也会这样重新数）。

![engine-ql-tender.png](engine-ql-tender.png)

![engine-ql-delete.png](engine-ql-delete.png)

夹具和几个结果留在报告目录里：`engine-tender.docx`（夹具）、`engine-delete.docx`（删掉格式章以外的内容）、`engine-cell.docx`（整格写入）、`engine-pictures.docx`（插图和换图之后）、`engine-read-full.txt`（全读的文字）。
