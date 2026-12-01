<p align="center"><img src="market/icon.svg" width="80" alt="Quire 图标"></p>

<h1 align="center">Quire</h1>

让 dsh 里的 Agent 像处理文本文件一样处理 Word 文档（.docx）、Excel 表格（.xlsx）和 PowerPoint 演示文稿（.pptx）：读出带编号的结构化内容，从零新建，按需修改。只改要改的地方，样式、批注、图表、母版这些没碰到的内容原样写回。

- **原版 dsh 就能用**：装上插件包即可，纯 JS、零依赖，不需要 Office、LibreOffice 或任何服务端。
- **dsh web 里能直接编辑**：右侧边栏打开工作区里的 Office 文件时，用 Quire 编辑器代替官方只读预览，人可以直接改、给 Agent 做标注。

Quire（一叠对折的纸，书的一帖）。

![dsh web 里的 Quire：左边是对话，右边编辑季度报告，聊天框上方是一条带截图的标注](docs/images/overview.webp)

## 安装

dsh 还没有官方插件市场，下面几种方式任选其一，装进任何带文件系统插件的 profile（例如 web、sdk 模板）。

**npm**：dsh web 侧栏「插件」→「添加插件」输入 `@precinct/quire`，或

```bash
dsh plugin --profile web add @precinct/quire
```

**GitHub**（包在仓库的 `plugin/` 子目录）：

```bash
dsh plugin --profile web add "git+https://github.com/yiyiSmallti/quire.git#main&path:/plugin"
```

**插件市场索引**：在「插件」页「实验性插件」里启用「自定义插件市场」，到「发现」标签页添加索引源 `https://raw.githubusercontent.com/yiyiSmallti/quire/main/market/index.json`，即可搜索并一键安装。索引文件是 [market/index.json](market/index.json)（dsh 插件市场索引 format 1）。

**本地源码**：

```bash
(cd plugin && pnpm pack)
```

```bash
dsh plugin --profile <profile> add plugin/precinct-quire-0.1.2.tgz
```

## Agent 工具

| 工具 | 做什么 |
| --- | --- |
| `office_read` | 读 .docx/.xlsx/.pptx：Word 按块 `[p3]`、`[t1]` 写成 Markdown；Excel 列出工作表，再把一块区域读成带列标行号的表，公式写成 `=SUM(B2:B4) → 60`；PowerPoint 逐页列出形状 `[s3.2]`、SmartArt 节点 `[s1.2.3]` 和备注；批注、修订、图表也一并列出。长内容分段读 |
| `docx_create` / `docx_edit` | Markdown 新建 Word（标题、粗斜体、列表、表格、图片、引用、分页）；替换文字（跨格式片段也能匹配）、在块前后插入、改写或删除块、改单元格、追加；批注、回复、解决，接受或拒绝修订，开关修订 |
| `xlsx_create` / `xlsx_edit` | 二维数组新建工作簿，`=` 开头是公式；写单元格或区域、设数字格式和样式、列宽、冻结、清空、增删改名工作表（公式跟着改名）、插入删除行列（公式、图表跟着移）、按区域加图表并改类型和外观（数据标签、图例、轴标题、数值轴范围、网格线）。自带公式求值器（约 110 个函数，支持数组运算），写完立即整本重算并缓存结果；打开不带公式结果的文件时先算一遍 |
| `pptx_create` / `pptx_edit` | 标题页、章节页、要点页、两栏页、空白页，可带表格、图片、备注；替换文字、改形状文字（含 SmartArt 节点和组合里的形状）、加页（用文件自己的版式）、复制、删除、移动、改备注 |
| `office_preview` | 把预览写成 HTML 文件并返回路径；在 Alcove 里，工作区里的 Word 文件改为请 Alcove 在对话旁的窗格里打开预览 |

写入是原子的（同目录临时文件再 rename），遵守 dsh 的沙箱策略（`read-only` 不写，`workspace-write` 只写工作区内）；文件被 Office 打开着（有 `~$` 锁文件）时拒绝修改，提示先关掉。

## dsh web 编辑器

在 dsh web 右侧边栏打开工作区里的 .docx/.xlsx/.pptx 就会进入 Quire 编辑器。

**界面**：顶部是 Office 式的功能区选项卡，Word 蓝、Excel 绿、PowerPoint 红三种主色，跟随 dsh 的明暗主题，记住上次用的选项卡。最前面是「文件」：新建空白 Word/Excel/PowerPoint、另存副本、导出 PDF、打印、键盘快捷键（⌘/）。三种文件都有右键菜单、查找替换（⌘F）、⌘S 立即保存，底部状态栏带页数/字数/选区统计和缩放滑块。

**保存与撤销**：改动自动保存回原文件；撤销/重做按操作步骤记录（最多 100 步），下拉列表能一次撤销多步；Agent 同时改了文件时编辑器自动重载，不会互相覆盖。

**标注**：点顶行橙色的「标注」（或 ⇧⌘M）进入框选，在文件上拖框框住要说的单元格、文字或形状（单击标一处），写下问题，同时自动截下框选的范围。标注收在聊天框上方的「N 条标注」胶囊里，点开才列出每条的截图、文件、位置编号和原文，可改写说明、单条移除或一键清空，不占用聊天框文字。下一条消息发出时，这些标注连同截图（以图片形式）随消息一起交给 Agent；还没发送的标注在编辑器原处标出。

**表格**（开始、插入、页面布局、公式、数据、审阅、视图）：

![表格编辑器：公式栏、数字格式和柱形图](docs/images/xlsx.webp)

- 公式栏与函数提示补全、插入函数、自动求和、名称框与名称管理器。
- 冻结窗格、合并、行列增删隐藏、框线、单元格样式、格式刷。
- 条件格式（突出显示、数据条、色阶）与数据验证（下拉列表、数值范围）。
- 排序（含多列）、自动筛选、删除重复项、分列、行列分组折叠。
- 批注、链接、图片、保护工作表；纸张方向大小、页边距、打印区域、打印标题行与缩放。
- 柱形、条形、折线、面积、饼、圆环、散点图，可拖动缩放、改类型、堆积、改标题，设数据标签、图例、坐标轴标题与范围、网格线；筛选隐藏的行不画进图表。

**文档**（开始、插入、表格、布局、审阅、视图）：

![文档编辑器：导航窗格、表格和列表，标注过的段落带橙色下划线](docs/images/docx.webp)

- 左侧导航窗格按标题跳转、高亮当前章节、可折叠；按纸张真实分页显示。
- 字体字号、删除线上下标、段落边框底纹、首行缩进、列表样式与多级列表、格式刷。
- 粘贴网页或其它编辑器复制的格式文字和表格；图片、表格（合并拆分单元格、底纹边框、对齐、表格样式、平均分布列）、分页符、分栏、首字下沉、脚注尾注、链接。
- 页眉页脚、页码，纸张、方向、页边距。
- 批注与修订（接受、拒绝、上一处/下一处）；按标题生成带点线和页码的目录，一键更新。

**演示**（开始、插入、设计、形状格式、切换、动画、放映、视图）：

![演示编辑器：缩略图、选中的文本框和备注](docs/images/pptx.webp)

- 拖动缩放旋转形状（对齐参考线吸附），框选与 Shift 多选、组合/取消组合，组合里的文字直接改；SmartArt 双击改节点文字；表格增删行列。
- 填充、渐变、轮廓、阴影、艺术字，文本框边距与自动调整，图片裁剪；项目符号、编号与行距。
- 更换版式、主题颜色与字体、背景（纯色、渐变、图片）、幻灯片母版视图。
- 切换效果与进入、强调、退出、动作路径动画（动画窗格、编辑区序号、预览）。
- 全屏放映与演示者视图（计时、下一张、备注）；浏览器拦截观众窗口时改在本窗口全屏显示。

## Alcove 里的预览

Alcove 没有 dsh web，对话旁边有一个窗格。Quire 在 Alcove 里运行时，在「文件」里点一份 .docx，或者让 Agent 调 `office_preview`，窗格里打开的就是上面这个编辑器，只读：按页显示、带页眉页脚，不能改字，可以框选标注；要改就点顶上的「用 Word 打开」。窄窗格里导航窗格和批注栏默认收起。

- **页面从哪来**：Alcove 的 bridge 提供 `alcoveHost` 服务时，Quire 才在 dsh 进程里起一个只监听 127.0.0.1 的小服务并登记 `.docx`（`package.json` 的 `alcove.previews`）。地址带一段 128 位随机令牌，服务只认发给本机这个端口的请求，不给别的来源的网页放行；它只读地打开工作区里的 Word 文件。别处没有这个服务，行为和以前一样。
- **跟着文件变**：页面每两秒问一次文件变了没有，变了就原地换内容，不整页重载；正在写标注时不换。图片按内容定的地址单独取，文档数据不随图片变大。运行时退出后页面顶上显示「预览已断开」。
- **标注**：加上的标注显示在页面顶上，写着「下一条消息会带上这 N 条标注」，可以改、可以删。它们按工作区存，这个工作区里下一条亲手输入的消息带走，连同位置编号、原文和截图；标注之后文件又改过的，带走时加一句「编号可能已经错位，请按原文找」。

## 仓库结构

| 部分 | 位置 | 说明 |
| --- | --- | --- |
| dsh bundle | `plugin/lib/` | 工具注册（`index.js`）、路径与原子写（`files.js`）、预览页（`render.js`）；自带 zip（`zip.js`）与保真 XML（`xml.js`）、OPC 包模型（`pkg.js`）、Markdown 子集（`md.js`）、三种格式（`docx.js`、`xlsx.js`、`pptx.js`）、公式求值器（`formula.js`）、自动编号的文字（`listnum.js`）和符号字体的字符表（`symbol.js`） |
| 给别的插件用的 Word 引擎 | `docs/engine-failure-modes.md` | `docx.js` 只吃字节，别的插件可以把它和它引用的文件拷进自己的包来读、改 Word；这一页写怎么调、可能怎么错、哪条测试拦它 |
| 插件包 `@precinct/quire` | `plugin/package.json` | `dsh.bundle.patch` 把 bundle 装进 profile，`dsh.client` 声明 web 客户端模块 |
| 网页编辑器 | `plugin/lib/client.js`、`plugin/lib/ui-host.js` | `dsh.client` 声明的 web 客户端模块，接管侧边栏的文档预览；Host 侧在 Connection 的 `/api/quire/open\|save\|undo\|redo\|print` 上读写文件 |
| Alcove 里的预览 | `plugin/lib/preview-host.js`、`plugin/lib/preview/` | 本机页面服务（只读打开、按地址取图、标注、查文件变没变），和包着 `client.js` 的独立页面；`preview/` 里带 React 18.3.1 的运行文件（MIT，见 `LICENSE-react`） |
| 端到端测试 | `e2e/` | `run.mjs` 入口，`vanilla.mjs`、`web.mjs`、`alcove.mjs`、`engine.mjs` 四组用例，`gen/` 生成测试文件，`fake-alcove/` 是代替 Alcove bridge 的假宿主，`probe/` 是 `engine` 用的探针插件，报告写在 `e2e/report/`；`shots.mjs` 拍 README 截图到 `docs/images/` |
| 市场索引 | `market/index.json` | dsh 插件市场索引 |

## 测试

端到端是唯一的测试机制，只用 Node 内置模块：

```bash
node e2e/run.mjs
```

只跑一组时加 `vanilla`、`web`、`alcove` 或 `engine`。报告、生成的文件、预览页和截图写在 `e2e/report/`（`quire-e2e.md`）。

- **vanilla**：真实 dsh（sdk 模板 + 本包），假模型在一个回合里新建、读回、编辑三种文件，改一份别的程序写的 .docx，给表格插行加图表、给文档加批注、处理别人的修订、改 SmartArt 和组合里的文字，导出预览，并验证沙箱、错误提示；生成的文件再交给不经本插件的读者核对（textutil、Quick Look、unzip，装了的话还有 python-docx / openpyxl）。
- **web**：真实 dsh web（web 模板 + 本包），无头 Chrome 像人一样在侧边栏里编辑三种文件，每一步解开磁盘上的文件核对：
  - 表格：输入公式（含函数补全）、加粗后撤销、排序、拖填充柄、右键加框线、筛选，插入图表（筛掉的行不画）后拖动、改类型、设数据标签和坐标轴、删除；在编辑器外改文件（模拟 Agent），确认编辑器跟着重载。
  - 文档：打字分段、改单元格、改字体行距、查找替换、粘贴图片、写页眉加页码、改横向、批注回复并解决、插入带页码的目录并更新、粘贴 HTML 表格。
  - 演示：改标题、拖动形状、改备注、新建幻灯片、插入并填色形状、⌘D 复制、组合、动画与切换（含强调、退出）、母版、放映翻页、弹窗被拦时的观众画面；SmartArt 节点、表格行列、组合里的文字。
  - 标注：在三种文件上框选标注，核对截图、默认收起的标注胶囊与编辑器里的标记，展开后改写、移除卡片再发送一条消息，核对模型在同一轮收到附带的标注和截图。
  - 大文件：2 万行公式表格（含 71 个函数核对）、长文档（导航窗格跳转与折叠）、120 页演示文稿的打开、编辑与用时。
- **alcove**：真实 dsh（sdk 模板 + 假宿主 + 本包），假宿主提供 `alcoveHost` 并记下 Quire 请它做的事；无头 Chrome 当窗格。核对：没有 `alcoveHost` 时不起服务；登记的地址、只监听本机、令牌和来源的检查、只开工作区里的 Word 文件、只读；图按地址取；页面在宽窄两种窗格里的样子；文件变了原地换内容、写标注时不换；标注显示在顶上并由下一条消息带走；`office_preview` 请宿主开窗格；运行时退出后页面的提示。可能失败的方式列在 `e2e/alcove.mjs` 开头，逐条对应步骤。
- **engine**：真实 dsh（sdk 模板 + 本包 + 一个带着引擎文件拷贝的探针插件），假模型让探针像别的插件那样直接调 Word 引擎：读出自动编号、符号字体、分节和书签，在一块或一格里按位置替换，整格写入，建书签，删一段范围并收拾分节，按文档的样式插表格，复制表格行，按版心插图、换图。每条断言对应 `docs/engine-failure-modes.md` 里的一种失败方式；默认输出拿上一版引擎的结果（`e2e/gen/golden/`）逐字比。

README 的截图用 `node e2e/shots.mjs` 重拍：示例工作区由 `e2e/gen/demo.mjs` 生成，图写到 `docs/images/`。

需要 node 和 PATH 上的 dsh 0.2.x（0.2.1-rc.5 起，已在 0.2.2-rc.1 上跑通；或 `QUIRE_E2E_DSH`，可指向 bin.js 配 `QUIRE_E2E_NODE`）；web 和 alcove 还需要 Chrome 或 Edge（或 `QUIRE_E2E_CHROME`）。

## 许可

MIT
