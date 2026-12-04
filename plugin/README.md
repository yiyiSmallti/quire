# @precinct/quire

Alcove >=0.2.0 的 Office 文档插件，Node >=20、零运行时依赖。MCP 工具保持原有名称和参数：`office_read`、`docx_create`、`docx_edit`、`xlsx_create`、`xlsx_edit`、`pptx_create`、`pptx_edit`、`office_preview`。

工具只访问 `ALCOVE_WORKSPACE_DIR` 内的文件和图片；`ALCOVE_READ_ONLY=1` 拒绝写入。`office_read` 与 `office_preview` 标为只读工具。预览通过 `alcove-plugin/1` 宿主通道的 `file.preview` 打开。

独立 Node 边车在 hello/ready 后登记 `.docx`、`.xlsx` 和 `.pptx`，在 127.0.0.1 提供预览与编辑页。URL 包含文件路径和工作区 ID。个人工作区可编辑；插件托管工作区保持只读。标注经边车 `pins.sync` 发给 Alcove，宿主 `onClearPins` 回执清除已消费项，期间新建或改写的标注保留。边车重启重新登记地址；未发送标注及撤销历史不跨重启恢复。

包由 `npm pack --ignore-scripts` 构建，按 Alcove 插件安装流程安装。MCP、边车和技能在 `package.json` 的 `alcove` 字段声明，不再使用 dsh bundle。

源码、完整功能说明及可重复 Index e2e 命令见 [GitHub 仓库](https://github.com/yiyiSmallti/quire)。
