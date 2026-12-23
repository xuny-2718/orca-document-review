# Orca Document Review

在 Orca 中给 Word 和 PPT 加批注，让 AI 按选区修改文档。修改结果另存为修订版，原文件保留。

在 Orca **设置 → 插件** 中搜索 **Document Review**，或[从 Git 地址安装](docs/INSTALL.md)。需要 Windows、桌面版 Word 或 PowerPoint 和 Python（推荐 3.13）。首次打开文档时，点 **安装并打开**。

## 使用方法

1. 点击聊天中的文档链接，或从右侧 **文档审阅** 打开 `.docx` 或 `.pptx` 文件。
2. 拖选文字、点击图表或框选区域，点 **提出修改要求**，输入批注后按 Enter 保存。
3. 点 **发送批注**，将多页批注一次发到当前聊天。AI 保存后，预览会自动切换到修订版。

关闭预览后，点击聊天中的批注条数可重新打开修订版。点击预览右上角的时钟可查看历史版本。

支持有文件读写权限的 Orca 原生聊天 Agent，目前仅测试过 Codex 和 DeepSeek Harness（dsh）。

预览和批注在本机完成。发送后，Agent 可读取修订副本、选文和局部截图。

[开发与测试](docs/DEVELOPMENT.md) · [第三方依赖](docs/DEPENDENCIES.md) · [MIT 许可证](LICENSE)
