<p align="center"><img src="market/icon.svg" width="80" alt="Quire 图标"></p>

<h1 align="center">Quire</h1>

Quire 是 Alcove 的 Word（.docx）、Excel（.xlsx）和 PowerPoint（.pptx）文档插件：Agent 通过 MCP 读出带编号的内容、新建及修改文件，人通过独立的 Node 边车预览、编辑和标注。文档引擎只改请求指定的内容，保留其它样式、批注、图表和母版。

插件为零运行时依赖的 Node ESM，要求 Node >=20、Alcove >=0.1.7（0.1.6 之后第一个带插件 MCP 与 Node 边车预览的版本）。工具经 Alcove 的 MCP 配置交给 Index、pi 或 Codex；本仓库 e2e 验证真实 Index。不需要 dsh 或 Office 服务端。

## 打包与安装

```bash
cd plugin
npm pack --ignore-scripts
```

将生成的 `precinct-quire-0.3.0.tgz` 按 Alcove 插件安装流程安装；正式版由 Dovetail 签名后上架 Alcove 市场。包内 `alcove.mcp.office` 启动 `lib/mcp.mjs`，`alcove.sidecar.node` 启动 `lib/sidecar.mjs`，`alcove.skillDirs` 提供 Office 使用说明。包不再包含 dsh bundle、Cordis patch 或客户端注入声明。

## Agent 工具

| 工具 | 做什么 |
| --- | --- |
| `office_read` | 读 .docx/.xlsx/.pptx：Word 按块 `[p3]`、`[t1]` 写成 Markdown；Excel 列出工作表，再把一块区域读成带列标行号的表，公式写成 `=SUM(B2:B4) → 60`；PowerPoint 逐页列出形状 `[s3.2]`、SmartArt 节点 `[s1.2.3]` 和备注；批注、修订、图表也一并列出。长内容分段读 |
| `docx_create` / `docx_edit` | Markdown 新建 Word（标题、粗斜体、列表、表格、图片、引用、分页）；替换文字（跨格式片段也能匹配）、在块前后插入、改写或删除块、改单元格、追加；批注、回复、解决，接受或拒绝修订，开关修订 |
| `xlsx_create` / `xlsx_edit` | 二维数组新建工作簿，`=` 开头是公式；写单元格或区域、设数字格式和样式、列宽、冻结、清空、增删改名工作表（公式跟着改名）、插入删除行列（公式、图表跟着移）、按区域加图表并改类型和外观（数据标签、图例、轴标题、数值轴范围、网格线）。自带公式求值器（约 110 个函数，支持数组运算），写完立即整本重算并缓存结果；打开不带公式结果的文件时先算一遍 |
| `pptx_create` / `pptx_edit` | 标题页、章节页、要点页、两栏页、空白页，可带表格、图片、备注；替换文字、改形状文字（含 SmartArt 节点和组合里的形状）、加页（用文件自己的版式）、复制、删除、移动、改备注 |
| `office_preview` | 经宿主 `file.preview` 在 Alcove 窗格打开对应文件的预览；宿主拒绝打开时返回原因 |

写入是原子的（同目录临时文件再 rename），只访问 `ALCOVE_WORKSPACE_DIR` 内的文件及图片（解析符号链接后检查），`ALCOVE_READ_ONLY=1` 拒绝写入；文件被 Office 打开着（有 `~$` 锁文件）时拒绝修改，提示先关掉。交给工具的文字里如果带着 XML 放不进去的控制字符（模型的回答里偶尔会有），写文件时去掉，垂直制表符和换页符换成空格；不去掉的话 Office 会拒绝打开整个文件。

## 边车编辑器

在 Alcove 文件窗格打开 .docx/.xlsx/.pptx，或调用 `office_preview`，即可进入边车提供的 Quire 编辑器。个人工作区可编辑；插件托管的工作区只读，因为当前边车协议不返回其运行时的写入策略。

**界面**：顶部是 Office 式的功能区选项卡，Word 蓝、Excel 绿、PowerPoint 红三种主色，记住上次用的选项卡。最前面是「文件」：新建空白 Word/Excel/PowerPoint、另存副本、导出 PDF、打印、键盘快捷键（⌘/）。三种文件都有右键菜单、查找替换（⌘F）、⌘S 立即保存，底部状态栏带页数/字数/选区统计和缩放滑块。

**保存与撤销**：改动自动保存回原文件；撤销/重做按操作步骤记录（最多 100 步），下拉列表能一次撤销多步；Agent 同时改了文件时编辑器自动重载，不会互相覆盖。

**标注**：点顶行橙色的「标注」（或 ⇧⌘M）进入框选，在文件上拖框框住要说的单元格、文字或形状（单击标一处），写下问题，同时自动截下框选的范围。标注收在预览页上方的「N 条标注」胶囊里，点开才列出每条的截图、文件、位置编号和原文，可改写说明、单条移除或一键清空，不占用聊天框文字。下一条消息发出时，这些标注连同截图（以图片形式）随消息一起交给 Agent；还没发送的标注在编辑器原处标出。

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

## 宿主通道与预览生命周期

边车在 stdio 上回答 `hello {protocol:1}`，返回包名、版本和空 `uiContributions`。握手完成后，它监听 `127.0.0.1` 的随机端口，并通过 `preview.register` 登记 `.docx`、`.xlsx`、`.pptx`。URL 模板同时包含 `{path}` 和 `{workspace}`；每次重启重新登记新地址。页面请求带工作区 ID，边车向 `workspace.get {id}` 查询根目录，文件及本地图片均不得越过该目录。地址使用随机令牌，并检查 Host、Origin 和 Sec-Fetch-Site；页面所需 React 及脚本全部随包提供。

MCP 工具访问 `ALCOVE_WORKSPACE_DIR`，不再依赖运行时的文件系统插件。`office_read` 和 `office_preview` 标记 `annotations.readOnlyHint: true`；其余六个写工具在 `ALCOVE_READ_ONLY=1` 下直接拒绝调用。`office_preview` 连接 `ALCOVE_PLUGIN_HOST`，先发送 `host.hello {protocol:"alcove-plugin/1", token, pid}`，再调用 `file.preview {path}`。它不另起 HTTP 服务，也不在工作区外写临时预览。原先工具没有标注操作；标注全部由边车持有和同步。

页面每两秒检查文件变化，原地重载；写标注期间暂停更新。标注按工作区保存，发送 `pins.sync {workspaceId, rev, items}`，图片内联为 base64；文件改变时带 `moved`。宿主拒绝同步时，页面显示原因并保留待同步内容。`onClearPins {workspaceId, items}` 只消费与回执相符的标注，保留期间新增或改写的标注。Index 退出不会关闭预览；边车停止后页面显示断开提示。未发送标注及编辑器撤销历史保存在边车内存中，边车重启后不恢复。

当前 `workspace.get` 不返回插件托管工作区的运行时只读策略，因此该类工作区的页面禁写；个人工作区可编辑。边车环境 `ALCOVE_READ_ONLY=1` 也会禁用全部文件写入。MCP 的读写限制独立执行，不依赖页面状态。

## 仓库结构

| 部分 | 位置 | 说明 |
| --- | --- | --- |
| MCP 工具 | `plugin/lib/mcp.mjs`、`tools.js`、`files.js` | stdio MCP、原有工具 schema、工作区访问与原子写 |
| 边车 | `plugin/lib/sidecar.mjs`、`preview-host.js`、`rpc.mjs` | hello/ready、预览登记、HTTP 服务和宿主调用 |
| 编辑器 | `plugin/lib/client.js`、`ui-host.js`、`preview/` | 三种文档编辑、保存冲突、撤销/重做、标注；内置 React 18.3.1（MIT） |
| 文档引擎 | `plugin/lib/docx.js`、`xlsx.js`、`pptx.js` 及其依赖 | 纯字节处理；Word 扩展接口与失败模式见 `docs/engine-failure-modes.md` |
| 提示说明 | `plugin/skills/office/SKILL.md` | 运行时读取的工具使用约定 |
| e2e | `e2e/` | 实际 npm 包、真实 Index、假模型/宿主、无头浏览器；生成报告在 `e2e/report/` |

## 测试

端到端是本仓库唯一的测试机制。`QUIRE_E2E_INDEX_BIN` 必须显式指定真实 Index 的 `bin.js` 或可执行文件；没有隐含的相邻仓库回退。浏览器使用本机 Chrome/Edge，可通过 `QUIRE_E2E_CHROME` 指定。

本机可重复命令：

```bash
TMPDIR=/private/tmp \
ALCOVE_RUNTIME_MODULES=/private/tmp/alcove-proxy-deps/node_modules \
QUIRE_E2E_INDEX_BIN=/Volumes/OpenClawSSD/Projects/precinct/precinct-index-p3/bin.js \
/Users/a1/node-v24.17.0-darwin-arm64/bin/node e2e/run.mjs
```

`ALCOVE_RUNTIME_MODULES` 提供 Index 所需的 pi-ai 依赖；Quire 自身没有 npm 运行时依赖。测试只连接本机假模型，使用假密钥，不访问外部模型。工具和边车均从实际 `npm pack` 解包目录启动，MCP 配置和技能路径按包声明展开。

- `vanilla`：假模型通过真实 Index 调用全部 Office 工具，核对生成文件、错误提示及宿主预览调用。
- `web`：无头浏览器打开边车页面，保留 Word、Excel、PowerPoint 编辑、撤销、图表、批注、放映、标注与大文件检查，并核对落盘文件。
- `alcove`：stdio 假宿主驱动边车，验证握手、预览登记、工作区隔离、只读、HTTP 来源、标注同步及消费、重启和断开提示。
- `engine`：经真实 Index 调用携带 Word 引擎副本的 MCP 探针，核对基准输出及扩展编辑行为。失败模式编号与 `docs/engine-failure-modes.md` 对应。

可在命令后追加组名只运行指定组。完整报告 `e2e/report/quire-e2e.md`、文档及截图由测试生成，不手工修改。提交前必须运行完整 e2e。若 `web` 保存等待超时，先记录 `uptime`，机器负载下降后重跑，不能仅凭超时认定代码缺陷。

## 许可

MIT
