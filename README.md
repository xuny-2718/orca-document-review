# Orca Document Review

**简体中文** · [English](README.en.md)

在 Orca 里打开 Word 或 PowerPoint，选中要改的地方，写下修改要求。AI 在副本上修改，原文件保留。

Review Word documents and PowerPoint slides in Orca. Select text, a chart element, or any region and ask your AI agent to edit a copy. The original stays intact.

## 安装

在 Orca 的 **设置 → 插件** 中搜索 **Document Review**，安装并启用。

Windows、macOS 和 Linux 均可使用内置预览，无需安装 Office 或 Python。Windows 上配置好 Office 高保真预览后，插件会优先使用它。

## 使用

1. 点击聊天中的文件链接，或从右侧 **文档审阅** 打开 `.docx` 或 `.pptx` 文件。
2. 拖选文字、点击图表中的元素，或框选任意区域。点 **提出修改要求**，写下批注，按 Enter 保存。
3. 在不同页面添加批注后，点 **发送批注** 一次提交。要指定聊天，点按钮旁的箭头。
4. AI 保存后，预览会自动打开修订版。点 **修改前** 和 **修改后** 逐处核对。

关闭预览后，点击聊天里的批注条数即可重新打开修订版。右上角的时钟可查看历史版本。

## 批注示例

| 选中内容 | 写下批注 |
| --- | --- |
| Word 表格中的一个单元格 | 把这里的 92% 改为 95%，加粗并标红。 |
| 公式中的分母 | 把 n 改成 n−1，保留可编辑公式。 |
| PPT 图表中的一根柱子 | 把这根柱子改成红色，其他配色不变。 |

支持有文件读写权限的 Orca 原生聊天 Agent。

预览和批注在本机完成。发送后，Agent 可读取修订副本、选文和局部截图。

[安装与使用说明](docs/INSTALL.md) · [第三方依赖](docs/DEPENDENCIES.md) · [MIT 许可证](LICENSE)
