# 修过的 bug 与属性测试

这一页把 Quire 历史上修过的每一个 bug 列出来，并给出覆盖它的属性测试（property-based test）。属性测试不重放当年那一个输入，而是随机生成同一类输入（随机文字、随机文档结构、随机的操作序列和失败时机），检查一条不变式或者和一个独立的模型比对。

## 怎么跑

```sh
cd plugin/test
npm ci          # 只装 fast-check（devDependency，不进发布的包）
npm test        # node --test，三个文件、12 条属性，约 3 秒
```

`plugin/test/` 是一个不发布的小包（`private: true`），有自己的 `package.json` 和锁文件；`plugin/package.json` 的 `files` 不含它，npm 上的 `@precinct/quire` 不受影响。测试直接 `import ../lib/*.js`，不改任何产品代码。

## 盘点范围

来源：`main` 的全部提交（`git log --all`）、合并的 PR #1–#4、远端分支 `engine-and-preview`、`feat/colophon-pins`、`feat/standalone-p3`、`release/0.2.0`。仓库没有 issue。

- `engine-and-preview`（到 7bc823d）的树和 `main` 上的 3d27677 逐字相同（squash 合并），所以那条分支上的修复都在 `main` 上。
- `feat/colophon-pins` 的三个 `fix(preview)` 提交（8866e70、f89cb89、e88bdd6）经 PR #1（2b8cbf3）进了 `engine-and-preview`，再随 3d27677 进了 `main`；之后 d185544（PR #4，改成 Node 边车）重写了 `lib/preview-host.js`，但三条修复的行为都还在（`sync` 只在成功后记下 `accepted`；空快照照样同步；`clearPins` 带 `items` 时走 `pins.consume`；确认之后 `accepted.delete` 再 `sync`）。测试针对的是现在的代码。
- 没有只在未合并分支上的修复。

## 清单

| 编号 | 来源 | 错的行为 | 修在哪里 | 属性测试 | 回退验证 |
| --- | --- | --- | --- | --- | --- |
| B01 | 4cceffa（PR #2；X1–X4、X7） | 文字和属性值里 XML 1.0 不许的字符（U+0000–U+0008、U+000B、U+000C、U+000E–U+001F、U+FFFE、U+FFFF）原样写进部件，Word/Excel/PowerPoint 拒绝打开 | `plugin/lib/xml.js` `xmlSafe`、`escText`、`escAttr` | `plugin/test/xml-safe.prop.test.mjs`：`B01 serializeNode writes only XML 1.0 characters…`（任意 UTF-16 文字和属性值序列化后只含合法字符、没有指向非法字符的字符引用，读回等于 `xmlSafe(原文)`）；`B01 xmlSafe is idempotent and legal…`（幂等、合法；只去掉禁用的控制字符，VT/FF 变空格，落单的半个代理对变 U+FFFD，私用区、基本平面之外的字和 U+FFFD 都不丢） | 是：去掉 `escText`/`escAttr` 里的 `xmlSafe` 后第一条失败，反例 `["", "\u0000"]`。第二条是 `xmlSafe` 本身的规格（修复前没有这个函数），用变异验证：半个代理对改成删掉时反例 `"\ud800"`，VT/FF 改成删掉时反例 `"\u000b"` |
| B02 | 4cceffa（X5） | 只管了某一种格式或者只管了新建：Excel、PowerPoint、编辑时写进去的文字照样写坏文件 | 同上，三种格式都经 `xml.js` 写出 | `xml-safe.prop.test.mjs`：`B02 Word, Excel and PowerPoint files written from any text hold only legal characters`（随机文字经 `editDocxUi` 的 `para`/`insert`（含超链接）、`createXlsx`/`editXlsx`、`createPptx`（标题、副标题、备注）写出，zip 里每个 `.xml`/`.rels` 部件都合法） | 是：同 B01 的回退，反例 `["\u0000", ""]` |
| B03 | 4cceffa（X6、X8） | 工作表名里带禁用字符：文件里的名字清过了，工具报的、按名字找的还是原样，下一次找不到这张表；清过之后为空或重名的名字没拦 | `plugin/lib/xlsx.js` `sheet`、`addSheet`、`renameSheet`，`editXlsx` 的 `add_sheet`/`rename_sheet`/`delete_sheet` 报告 | `xml-safe.prop.test.mjs`：`B03 add_sheet, set and rename_sheet see and report the name the workbook holds`（随机名字里随机位置插入禁用字符：报告和工作簿里的名字是清过的；按原样的名字能找到；只差禁用字符的名字报重名；全是禁用字符的名字报不合法；改名报告用工作簿自己的名字） | 是：`git show 4cceffa -- plugin/lib/xlsx.js \| git apply -R`，反例 `name: "a"`，`junk: ["\u0000"]`（`"\u0000a"` 没报重名） |
| B04 | 4cceffa（X9） | 格子文字照没清过的字存进公式结果：存的是 `x`，`=LEN(B1)` 存的却是 4 | `plugin/lib/xlsx.js` `Sheet.set` | `xml-safe.prop.test.mjs`：`B04 a formula over a cell computes from the text the file holds`（随机含禁用字符、VT、FF 的文字：存下的值、`=LEN(A1)`、`=A1` 的缓存结果都和 `xmlSafe(文字)` 一致） | 是：同 B03 的回退，反例 `"\u0000"` |
| B05 | 4cceffa（X10） | 带修订的改动，新旧文字只差一个基本平面之外的字（表情、扩展区汉字）时，公共前缀/后缀从代理对中间切开，留下的、删掉的、插入的各成了 U+FFFD | `plugin/lib/docx.js` `writePara` | `plugin/test/docx-engine.prop.test.mjs`：`B05 a tracked edit never cuts a character beyond the basic plane in half`（随机新旧文字（BMP 与共享高位代理的表情、扩展区汉字混排），开修订后用 `para` 改：接受全部修订读到新文字，拒绝全部修订读到旧文字，没有 U+FFFD） | 是：删掉两行 `pre--`/`suf--` 的调整，反例 `["😀", "😁"]` |
| B06 | 4cceffa（X11） | `pptx_create` 的备注、`pptx_edit` 的 `set_text`、`notes` 遇到 CR LF、单个 CR 或 U+2028 抛错或者不分行 | `plugin/lib/pptx.js` `linesOf` 及各处 `split('\n')` | `xml-safe.prop.test.mjs`：`B06 pptx create and edit split notes and shape text on every kind of line end`（随机行用随机的 LF/CRLF/CR/U+2028/U+2029 连起来：新建和编辑都不抛错，副标题和备注恰好分成这些行，`a:t` 里没有 CR、U+2028、U+2029） | 是：`git show 4cceffa -- plugin/lib/pptx.js \| git apply -R`，反例副标题 `"a a"` 读成一行 |
| B07 | 7bc823d（3d27677；D9） | 删掉一段范围时，表格两旁的书签标记（书签圈着表格时起点在表格前、终点在表格后）没跟着删，一头在范围里的书签另一头留着，书签不成对 | `plugin/lib/docx.js` `deleteRange` | `docx-engine.prop.test.mjs`：`B07 delete from/to drops exactly the bookmarks with an end in the range and keeps the rest paired`（随机的段落/表格排列、随机的书签范围、随机删除范围：留下的书签恰好是两头都不在删除范围里的那些；每个 `bookmarkStart` 恰好有一个同 id 的 `bookmarkEnd`；`docxUiModel` 列出的一致） | 是：反向应用 7bc823d 里 `deleteRange` 的两块，反例 `kinds: [p, t]`，书签圈 `t1`，删 `p1`–`t1` |
| B08 | 7bc823d（R25） | 带 `format` 的替换跨过同一个 run 里的几个 `w:t` 时，后面的制表符和文字也被加上高亮；后面什么都没有时留下空的 `w:t` | `plugin/lib/docx.js` `replaceAt` | `docx-engine.prop.test.mjs`：`B08 a formatted replace across w:t elements of one run formats only the new text`（随机的 run（有无下划线）由随机的 `w:t` 和 `w:tab` 组成，在一个 run 里随机取一段匹配（可跨几个 `w:t`），加高亮替换：段落文字等于替换后的文字，只有新文字有高亮，其余字和制表符的下划线不变，不留空 `w:t`） | 是：反向应用 7bc823d 里 `replaceAt` 那一块，反例 `<w:r><w:t>a</w:t><w:t>bc</w:t><w:tab/></w:r>` 换 `abc` |
| B09 | 7bc823d（N19） | 下一级有 `startOverride` 时，上一级前进之后下一级回到定义里的起始值，而不是改过的 | `plugin/lib/listnum.js` `ListNumbers.next` | `docx-engine.prop.test.mjs`：`B09 a start override holds each time its level starts again`（随机三级列表的起始值、随机的 `startOverride`、随机的级别序列，与一个独立的 Word 数法模型逐段比对编号）；另有 `B09 a second list of the same definition with a start override restarts there`（N4 的行为，作回归保护，不对应历史修复） | 是：`git show 7bc823d -- plugin/lib/listnum.js \| git apply -R`，第一条失败，反例 起始值 `[1,1,1]`、第三级 `startOverride` 2、级别序列 `2 0 2 0`（第二次出现的第三级应为 `1.0.2`，旧代码给 `1.0.1`） |
| B10 | 8866e70（PR #1 → 3d27677 → d185544） | `syncPins` 失败或被拒之后没有重试：发送前就把这一版记成已同步，宿主一直拿着旧的标注 | `plugin/lib/preview-host.js` `sync`（`accepted.set` 只在成功之后） | `plugin/test/pins-sync.prop.test.mjs`：`B10–B13 Alcove converges on the store…`（真实的预览服务器加一个替身 Alcove；随机序列：加/改/删/清空标注、`stat` 轮询、宿主抛错或拒绝或恢复、部分确认（含过期的确认、不存在的 id）、全部确认，以及几条请求同时发出。不变式：存储和一个纯模型一致；宿主可达时这一步发出的同步立刻到达、下一次轮询之后宿主持有的 rev 和标注与存储完全相同） | 是：把 `accepted.set(id, key)` 移到 `host.call('pins.sync')` 之前，反例：宿主抛错时加一条，恢复后轮询，宿主还是空的 |
| B11 | 8866e70 | 清空之后的空快照不发给宿主（旧代码 `if (snap.items.length)` 才同步），宿主一直显示已经清掉的标注 | 同上（`sync` 不跳过空快照；`stat` 在 `rev > 0` 时都同步） | 同 B10 | 是：在 `sync` 里加回 `if (!snap.items.length) return`，反例：加一条、全部确认之后宿主还拿着那一条 |
| B12 | f89cb89 | 宿主按条确认（`onClearPins` 带 `items`）时整个清空，确认之后才加的、确认时已经改过的标注也被丢掉 | `plugin/lib/pins.js` `consume`；`preview-host.js` `clearPins` | 同 B10（模型里的确认只删 id 和文字都对上的条目） | 是：`clearPins` 改回一律 `store.clear`，反例：空的确认清掉了刚加的标注 |
| B13 | e88bdd6 | 部分确认之后剩下的标注（没确认的、改过的）被直接记成已同步，不再发给宿主 | `preview-host.js` `clearPins`（`accepted.delete` 再 `sync`） | 同 B10 | 是：确认之后按当前快照记 `accepted` 而不发送（e88bdd6 之前的做法），反例：加一条、确认它之后轮询，宿主还拿着那一条 |

12 条属性（3 个文件）覆盖 13 个修复，13 个都做了回退验证：先把修复的产品代码回退或手工改回旧逻辑，跑对应属性，确认失败并记下缩小后的反例；再恢复代码，确认通过。B01 的第二条属性和 B09 的第二条属性是补充（一个是 `xmlSafe` 的规格，一个是回归保护），前者用变异验证过。

## 不算可测试修复的

| 来源 | 内容 | 原因 |
| --- | --- | --- |
| d185544（PR #4） | e2e 截图检查接受 PNG 与 JPEG | 只改端到端测试脚本 |
| 2cd7c3e | e2e 适配 dsh 0.2.2 的「未分组」分组、侧栏要再点一次「文件」 | 只改端到端测试脚本 |
| ebceb6a | `docxUiModel` 从 `opts` 读 `full`，代替 `arguments[1]` | 重构，提交说明写明所有不抛错的调用结果相同，不是行为修复 |
| 8188b80、22f0420、3303f1e、4cbda20、960d39b、ef9f310、ec6e9ed、d9e865e、927632a | 功能、发布、文档 | 不是 bug 修复（22f0420 里「形状文字取形状样式 fontRef 的颜色」等是 SPEC 未完成项的实现，不是修正已发布的错误行为） |
| PR #3（a10b0d1）、PR #4 删除 `market/index.json` | 市场索引、README 包名 | 数据和文档 |

## 新发现的 bug

没有。所有属性在未改动的 `main` 上都通过。

## 现在跑不了的

- 仓库自己的测试只有端到端的 `node e2e/run.mjs`（四组），要真实的 dsh/Index、Alcove 的桥和无头 Chrome，这里没有，没跑。属性测试不依赖它们。
