# quire 不变量清单

范围：`plugin/lib/` 下的 MCP 服务器（mcp.mjs、rpc.mjs、tools.js）、Alcove 边车（sidecar.mjs、preview-host.js、pins.js）、
文档引擎（xml.js、zip.js、formula.js、xlsx.js、docx.js、pptx.js）与工作区路径（files.js）。

运行（不进 CI；仓库原有的唯一测试机制是 `e2e/run.mjs`，需要真实 Index 与 Chrome，本环境无法运行）：

```sh
cd invariants && npm ci
npm test        # test/*.invariant.test.mjs：应当全部通过
npm run cex     # cex/*.invariant-cex.test.mjs：尚未修复的反例，预期失败（C1–C8 均已修复并转入 test/，目前为空）
# TLA+：见 proofs/quire/README.md
```

状态取值：**已证明**（有限域穷举、TLC 穷举、或算术证明）、**仅测试未证伪**（fast-check 随机测试或定点测试通过）、**反例**（在真实代码上复现）、**已修复（反例测试转正）**（反例已修复，原反例测试移入 test/ 并通过）。

| 编号 | 陈述 | 出处（文件:行） | 方法 | 状态 | 证据 | 反例摘要 |
|---|---|---|---|---|---|---|
| QX-1 | `parse(serialize(t))` 等于 `norm(t)`（文本/属性值经 xmlSafe，相邻文本合并，空文本丢弃） | plugin/lib/xml.js:32,146 | fast-check，深度 3 的随机树 | 仅测试未证伪 | test/xml.invariant.test.mjs | — |
| QX-2 | serialize 的输出不含 XML 1.0 不允许的字符 | xml.js:123,128 | fast-check | 仅测试未证伪 | 同上 | — |
| QX-3 | parse 对任意输入都在有限步内返回或抛 XmlError | xml.js:65,70 | 定点输入，隔离子进程加 3 s 超时 | 已修复（反例测试转正） | test/xml-fixed.invariant.test.mjs | 曾：`<r><a/` 等截断标签死循环（见 C1） |
| QX-4 | parse 只抛 XmlError | xml.js:24 | 定点 | 已修复（反例测试转正） | test/xml-fixed.invariant.test.mjs | 曾：`&#x110000;` 抛 RangeError（见 C2） |
| QX-5 | office_read 对损坏的 .docx 在有限时间内回错误 | tools.js → docx.js:701 → xml.js | 真实 MCP 子进程 | 已修复（反例测试转正） | test/xml-fixed.invariant.test.mjs | 曾：截断的 document.xml 让工具调用永不返回（C1） |
| QZ-1 | `readZip(writeZip(E)) ≡ E`（顺序、重名、UTF-8 名、任意内容） | zip.js:26,66 | fast-check | 仅测试未证伪 | test/zip.invariant.test.mjs | — |
| QZ-2 | crc32 与 zlib.crc32 一致 | zip.js:17 | fast-check | 仅测试未证伪 | 同上 | — |
| QZ-3 | readZip 对任何输入要么返回要么抛 ZipError | zip.js:26-60 | 定点 | 已修复（反例测试转正） | test/zip-fixed.invariant.test.mjs | 曾：中央目录偏移越界抛 RangeError（C3） |
| QZ-4 | 解出的数据与中央目录的 CRC-32 一致 | zip.js:50-56 | 定点 | 已修复（反例测试转正） | test/zip-fixed.invariant.test.mjs | 曾：从不核对 CRC（C4） |
| QZ-5 | 解压大小受限 | zip.js:55 | 定点 | 已修复（反例测试转正） | test/zip-fixed.invariant.test.mjs | 曾：203974 字节解出 209715200 字节（C5） |
| QF-1 | colName 与 colNum 在 1..18278（A..ZZZ）上互为逆映射 | formula.js:13,19 | 有限域穷举 | **已证明** | test/formula.invariant.test.mjs | — |
| QF-2 | `parseCell(cellName(r,c)) = {r,c}`，`$` 不改变解析 | formula.js:25 | fast-check | 仅测试未证伪 | 同上 | — |
| QF-3 | 引用全在 ≥1 范围内时 `shift(shift(f,dr,dc),-dr,-dc) = f` | formula.js:71 | fast-check | 仅测试未证伪 | 同上 | — |
| QS-1 | 插入 n 行/列再删掉，office_read 看到的整张表不变（正向区间） | xlsx.js:1251,2706 | fast-check，走 createXlsx/editXlsx/readXlsx | 仅测试未证伪 | test/xlsx.invariant.test.mjs | — |
| QS-2 | rename_sheet 再改回原名，公式与结果不变 | xlsx.js:1238,2763 | fast-check | 仅测试未证伪 | 同上 | — |
| QS-3 | 删掉与区间无关的行时，反向区间 `A3:A2` 与 `A2:A3` 一样平移 | xlsx.js:2698,2732 | 定点 | 已修复（反例测试转正） | test/xlsx-fixed.invariant.test.mjs | 曾：变成 `=SUM(#REF!)`（C6） |
| QS-4 | office_read 用常规格式显示的数要么等于存的数（15 位内），要么是科学计数法 | xlsx.js:95 | 定点 | 已修复（反例测试转正） | test/xlsx-fixed.invariant.test.mjs | 曾：123456789012 显示成 123456789010（C7） |
| QP-1 | `confined(root,p)` 返回的路径，其最长已存在前缀的真实路径在 `real(root)` 内（含符号链接、悬空链接、`..`） | files.js:10,24 | fast-check，真实临时目录树 | 仅测试未证伪 | test/files.invariant.test.mjs | — |
| QP-2 | 拒绝时的错误类型统一 | files.js:24 | 观察 | 仅测试未证伪（说明） | 同上 | 经文件符号链接时抛 realpath 的 ENOTDIR 而非“outside the workspace”；仍是拒绝，无害 |
| QP-3 | makeIO.write 不在 root 之外创建或修改任何文件 | files.js:33-56 | fast-check | 仅测试未证伪 | 同上 | — |
| QP-4 | 只读模式下 write 一律拒绝且不留临时文件 | files.js:33 | fast-check | 仅测试未证伪 | 同上 | — |
| QM-1 | initialize 之前除通知外的请求一律报错，不执行工具 | mcp.mjs:30-39 | 真实子进程 | 仅测试未证伪 | test/mcp.invariant.test.mjs | — |
| QM-2 | 工具名唯一，满足 `^[a-zA-Z0-9_-]{1,64}$`，加 Charter 前缀 `quire-office__` 后仍 ≤ 64 | mcp.mjs:41；charter docs/protocols.md §插件 MCP | 真实子进程 tools/list | 仅测试未证伪 | 同上 | — |
| QM-3 | ALCOVE_READ_ONLY=1 时，readOnlyHint=false 的每个工具都失败且不落盘 | mcp.mjs:48 | 8 个写工具穷举 | **已证明**（有限集穷举） | 同上 | — |
| QM-4 | 每个带 id 的请求恰好得到一个同 id 的响应 | rpc.mjs:25-43 | fast-check 并发乱序 | 仅测试未证伪 | 同上 | — |
| QM-5 | 任意字符串（含 U+2028/2029、多字节被拆分）经 rpcPeer 原样往返 | rpc.mjs:10-23 | fast-check | 仅测试未证伪 | 同上 | — |
| QM-6 | 某个 tools/call 进行中或被取消后，服务器仍在有限时间内回答 ping | mcp.mjs:38 | 真实子进程 | 已修复（反例测试转正） | test/mcp-fixed.invariant.test.mjs | 曾：解析死循环占满事件循环，取消无效（C1） |
| QO-1 | createDocx(纯文本段落) → readDocx 逐段返回原文 | docx.js:701,774 | fast-check | 仅测试未证伪 | test/office.invariant.test.mjs | — |
| QO-2 | createPptx(标题+要点) → readPptx 返回原标题与原要点 | pptx.js:459,887 | fast-check | 仅测试未证伪 | 同上 | — |
| QO-3 | 生成包内每个 XML 部件可解析，解析/序列化稳定 | xml.js、zip.js | 定点 | 仅测试未证伪 | 同上 | — |
| QN-1 | 每会话 ≤ 50 条标注、≤ 8 张截图、每张 ≤ 8 MiB | pins.js:4-7,36,51-53 | fast-check 基于模型的操作序列 | 仅测试未证伪 | test/pins.invariant.test.mjs | — |
| QN-2 | rev 单调不减 | pins.js:25 | 同上 | 仅测试未证伪 | 同上 | — |
| QN-3 | list/snapshot 的公开项不带截图字节 | pins.js:22 | 同上 | 仅测试未证伪 | 同上 | — |
| QN-4 | consume(ack) 只删 id 与文本字段都一致的标注，ack 之后改过的保留 | pins.js:77-79 | 同上 | 仅测试未证伪 | 同上 | — |
| QN-5 | 8 MiB 截图的 base64 长度 ≤ Alcove maxPinImageBase64（12 MiB）；50/8 与 Alcove 相同 | pins.js:4-7；precinct-alcove internal/app/preview.go | 算术：4·⌈8388608/3⌉ = 11184812 ≤ 12582912，base64 长度单调 | **已证明** | 同上；跨仓库另见 precinct-charter invariants/cross-repo.md X-PIN | — |
| QL-1 | preview.register 只在 hello 回答发出之后发出 | sidecar.mjs:10-19 | TLC 穷举 + 真实子进程 | **已证明**（模型）/ 测试通过 | proofs/quire/Sidecar.tla，test/sidecar.invariant.test.mjs | — |
| QL-2 | 协议号非 1 或重复 hello 被 -32602 拒绝，不会第二次注册 | sidecar.mjs:11 | 同上 | **已证明**（模型）/ 测试通过 | 同上 | — |
| QL-3 | 停止后预览服务器不悬挂，进程退出（StopLeadsToExit，弱公平） | sidecar.mjs:34-37 | 同上 | **已证明**（模型）/ 测试通过 | 同上 | — |
| QL-4 | 宿主拒绝或不答时预览关闭、退出码 1 | sidecar.mjs:20-26 | 同上 | **已证明**（模型）/ 测试通过 | 同上 | — |
| QL-5 | hello 之前 stdin 结束：退出且从不注册 | sidecar.mjs:15 | 真实子进程 | 仅测试未证伪 | test/sidecar.invariant.test.mjs | — |
| QL-6 | hello 与 stdin 结束同批到达：不注册，不悬挂 | sidecar.mjs:15,18 | 真实子进程 | 仅测试未证伪 | 同上 | — |
| QL-7 | 宿主未出错时，正常停止的退出码为 0 | sidecar.mjs:20-26,34 | TLC（Sidecar_cex.cfg 复现，SidecarFixed.cfg 修复后穷举）+ 真实子进程 | 已修复（反例测试转正） | test/sidecar-fixed.invariant.test.mjs；proofs/quire/SidecarFixed.tla | 曾：注册等待期间 SIGTERM → 退出码 1（C8） |

“已证明（模型）”指 TLA+ 模型上的穷举，模型与代码的对应关系见 proofs/quire/README.md；真实代码上相应的是“仅测试未证伪”。

## 反例

### C1 截断的标签让 XML 解析死循环，整个 MCP 服务器失去响应（QX-3、QX-5、QM-6）— 影响：高
- 最小输入：`parse('<r><a/')`；也可 `<r><a b="1"/`、`<r><ab></abX`。
- 实际：不返回。`xml.js:65,70` 的 `end = src.indexOf('>', lt)` 为 -1 时 `i = end + 1 = 0`，回到文档开头重新解析。经 office_read 读一个 document.xml 被截断的 .docx，同步循环占满事件循环：这个工具调用永不返回，`notifications/cancelled` 也无法打断，之后的 ping 等一切请求都没有回答。
- 期望：抛 `XmlError('unterminated tag')`，office_read 回“文件损坏”。
- 复现（修复前）：`node --test cex/xml.invariant-cex.test.mjs`、`node --test cex/mcp.invariant-cex.test.mjs`；现为 test/xml-fixed.invariant.test.mjs、test/mcp-fixed.invariant.test.mjs。
- 建议：两处 `indexOf('>')` 返回 -1 时抛 XmlError；另可让 parse 在每轮检查 `i` 严格递增。
- **已修复**：结束标签（xml.js:72）与开始标签（xml.js:102）的 `indexOf('>')` 为 -1 时抛 `XmlError`（`unterminated closing tag` / `unterminated tag <名>`）。此后每个分支都令 `i` 严格大于本轮的 `lt ≥ i`，循环必然终止。测试转正：test/xml-fixed.invariant.test.mjs、test/mcp-fixed.invariant.test.mjs。

### C2 越界字符引用抛 RangeError（QX-4）— 影响：低
- 输入：`<r>&#x110000;</r>`。实际：`String.fromCodePoint` 抛 `RangeError: Invalid code point 1114112`（xml.js:24 只检查 `Number.isFinite`）。期望：XmlError。
- 建议：`n <= 0x10FFFF` 且不在代理区时才转换，否则抛 XmlError。
- **已修复**：`n > 0x10FFFF` 时抛 `XmlError('invalid character reference …')`。代理区（`&#xD800;` 等）没有收紧：它原来不抛错，收紧会让以前能打开的（不规范的）文件打不开，且不在 QX-4 的范围内。测试转正：test/xml-fixed.invariant.test.mjs。

### C3 中央目录偏移越界抛 RangeError（QZ-3）— 影响：低
- 输入：`writeZip([{name:'a.xml',data:'<a/>'}])` 后把 EOCD 的中央目录偏移改为 `文件长 + 100`。实际：`RangeError: The value of "offset" is out of range`。期望：ZipError。
- 建议：每次 `readUInt*` 前检查边界，越界抛 ZipError。
- **已修复**：中央目录与本地头的每次读取、文件名与条目数据的切片都先检查边界，越界抛 `ZipError`；inflate 自身的错误也包成 `ZipError`。测试转正：test/zip-fixed.invariant.test.mjs。

### C4 不核对 CRC-32（QZ-4）— 影响：中
- 输入：`writeZip([{name:'a.xml',data:'<a>hello</a>'}])` 后把中央目录里记录的 CRC 翻转最低位（等价于内容与 CRC 不符）。实际：readZip 照常返回，不报错；对真正被篡改的内容同样如此，随后 edit 写回时按新内容计算出“正确”的 CRC，损坏被静默固化。期望：ZipError。
- 建议：解出后比较 `crc32(data)` 与中央目录 CRC（与 usize）。
- **已修复**：解出后核对长度等于中央目录的 usize、CRC-32 等于中央目录的 CRC（有 `zlib.crc32` 时用它，否则用本文件的 crc32），不符抛 `ZipError`。兼容性：CRC 或大小记录错误的 zip 以前能静默打开，现在报“damaged zip entry”。测试转正：同上。

### C5 解压不设上限（QZ-5）— 影响：中
- 输入：`writeZip` 打包一个 200 MiB 全零的 `word/document.xml`，得 203974 字节。实际：`inflateRawSync` 解出 209715200 字节；files.js 只限制压缩后 100 MB 的读入。期望：按 usize 或总量上限拒绝。
- 建议：`inflateRawSync(raw, { maxOutputLength: 限额 })`，并核对 usize。
- **已修复**：`ZIP_LIMITS`（zip.js 导出）：单个条目解压后 ≤ 512 MiB（约等于 V8 字符串上限，更大的 XML 部件本来也无法解码）、全部条目合计 ≤ 1 GiB、解压后超过 10 MiB 的条目压缩比 ≤ 200:1；先按中央目录声明的 usize 检查，inflate 时 `maxOutputLength = usize`，不会解出多于声明的字节。普通 XML 压缩比在 5～30:1，图片等按原样存储，正常的大文档不受影响。测试转正：同上。

### C6 反向区间在删除无关行后变 #REF!（QS-3）— 影响：中
- 输入：第 5 行 `=SUM(A3:A2)`（A1..A3 = 0,1,2），删第 1 行。
- 实际：`| 4 | 0 |  | =SUM(#REF!) → #REF! | =SUM(A1:A2) → 3 |`；期望：`=SUM(A2:A1) → 3`（或规范化为 A1:A2）。写回文件的公式被破坏。
- 原因：moveRefs（xlsx.js:2698,2732）假设 lo ≤ hi。
- 建议：平移前先把区间两端规范化为左上、右下。
- **已修复**：moveRefs（公式）与 moveRange（合并单元格、超链接等的 ref 属性）在平移前把反向的两端交换成 lo ≤ hi，平移后再换回，保持原写法：`=SUM(A3:A2)` 删第 1 行后为 `=SUM(A2:A1)`。测试转正：test/xlsx-fixed.invariant.test.mjs。

### C7 常规格式把大数显示成另一个定点数（QS-4）— 影响：中
- 输入：单元格值 123456789012。实际：office_read 显示 `123456789010`（另有 9007199254740992 → `9007199254700000`，1234567890123.5 → `1234567890100`）。期望：显示原数，或用科学计数法表明是近似（Excel 的常规格式两者之一）。模型据此读到的是错误的数字。
- 原因：xlsx.js:95 `fmtGeneral(+v.toPrecision(11))` 后按定点输出。
- 建议：舍入到 11 位有效数字后若整数位超过 11 位则改用科学计数法，或直接显示 15 位精度。
- **已修复**：常规格式舍入到 11 位有效数字后，绝对值 ≥ 1e11（整数位超过 11 位）时改用科学计数法（与 JS 对 ≥ 1e21 的写法一致，如 `1.2345678901e+11`），11 位以内的显示不变。只影响 office_read 等的显示文本，不改存储的值。测试转正：同上。

### C8 注册等待期间正常停止，边车以退出码 1 结束（QL-7）— 影响：低
- 步骤（TLC 轨迹，真实代码复现）：hello → 边车发出 preview.register → 宿主在回答之前发 SIGTERM。
- 实际：`stop()` 调用 `host.close()`，等待中的调用被 reject，catch 分支置 `process.exitCode = 1` 并打印 `quire sidecar: Host channel closed`。期望：退出码 0、不打印错误。
- 影响评估：Alcove 的 sidecar 管理器在 `stopping` 时把退出视为预期（precinct-alcove internal/plugins/sidecar/manager.go:338），不会计为崩溃；只是日志里多一条误导性错误，其他宿主可能误判。
- 建议：catch 分支开头 `if (stopped) return`。
- **已修复**：照建议在 catch 分支开头 `if (stopped) return`（stop() 已关预览、通道与 stdin）。宿主拒绝或超时（未停止）仍以 1 退出（QL-4 不变）。测试转正：test/sidecar-fixed.invariant.test.mjs；TLC：proofs/quire/SidecarFixed.tla + SidecarFixed.cfg（Inv、StopIsClean、StopLeadsToExit 全部通过）。

## 未覆盖
- files.js write 的“检查—写临时文件—再检查—rename”之间存在 TOCTOU 窗口（同一工作区内另一进程把目录换成符号链接），未写并发测试。
- preview-host.js 的 HTTP 接口（令牌、Origin、workspaceId 校验）只做了阅读，没有写测试；e2e 覆盖了它。
- docx/pptx 的编辑操作（editDocx/editPptx 的几十种 op）只覆盖了生成→读取往返；xlsx 只覆盖了行列插删与改名。
- 仓库原有 e2e 需要真实 Index 与 Chrome，本环境没有，未运行。
