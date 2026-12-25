# 开发与测试

开发环境使用 Node.js 24。

## Windows 本地联调

按[安装说明](INSTALL.md)准备 Office、Python 和 Orca。请先停用已安装的同名插件，再在源码根目录打开 PowerShell。

```powershell
python -m venv .venv
.\.venv\Scripts\python.exe -m pip install -r tests/requirements.txt
$cli = Join-Path $env:LOCALAPPDATA 'Programs\orca\resources\bin\orca.exe'
$dir = '.'
& $cli plugin check $dir --json
& $cli plugin inspect $dir --json
& $cli plugin dev load $dir --json
```

核对权限后，按 Orca 提示使用本次指纹完成加载。要卸载开发版，可运行 `& $cli plugin dev unload $dir --json`。

```powershell
npm.cmd ci --ignore-scripts
npm.cmd run build
npm.cmd test
.\.venv\Scripts\python.exe -m unittest discover -s tests
.\.venv\Scripts\python.exe tests/fixtures.py
node tests/portable.mjs
node tests/portable.mjs --failure
node tests/portable.mjs --office
.\.venv\Scripts\python.exe tests/stress.py
node tests/portable.mjs --stress
node tests/portable.mjs --office --stress
node tests/bridge.mjs
node tests/bridge.mjs '演示 示例.pptx' --crops
node tests/bridge.mjs '原生图表测试.pptx'
```

构建脚本将通用渲染器和许可打包到 plugin/ooxml.mjs，使用浏览器原生解压，内嵌图片供离线截图使用。portable.mjs 在无界面 Edge 中测试首次使用、组件故障和双模式切换。仅 --office 需要本机 Office。

压力测试使用 100 页 Word 和 100 张幻灯片，含 4K 图片。记录首屏、逐页加载时间、保留页面数与 JS 堆内存（不含图像解码及 GPU 内存）。

同时指定 `--office --stress` 可分别测量点击到只读首屏、Office 批注就绪的耗时，并验证从第 1 页跳到第 73 页只生成两张高清图。Office 使用本机管道复用只读文档，空闲 45 秒后关闭。旧版缓存仍可读取。

最后三项需要运行中的 Orca、对应开发目录已加载并聚焦本项目。fixtures.py 会重建 .test 内的合成样稿。使用 --crops 可验证单条和多条批注的目标文件、清单和截图。测试使用模拟发送回执，不调用 AI。测试产物、Office 文档、预览和虚拟环境不纳入版本管理。

| 文件 | 职责 |
| --- | --- |
| plugin/editor.mjs、shell.mjs、style.css | 阅读视图、草稿队列和文件变化处理 |
| plugin/selection.mjs、interaction.mjs、search.mjs | 字符、选区、正文查找和高亮几何计算 |
| plugin/anchors.mjs | 按需提取段落、表格、公式、形状和图表定位信息 |
| plugin/storage.mjs | 可清理文件范围、占用统计和过期检查 |
| plugin/worker.mjs | Orca 请求、文档会话和分页缓存 |
| plugin/local.mjs | 路径验证、备份恢复、CLI 会话发现与提交 |
| plugin/composer.ps1 | 识别当前聊天标签，按需在空白输入框中预填草稿 |
| plugin/portable.mjs | 通用预览、选区几何与截图 |
| plugin/render.py | Office 固定版式导出、PDFium 文字层和 Pillow 裁图 |

[第三方依赖](DEPENDENCIES.md)
