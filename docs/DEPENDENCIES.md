# 第三方依赖

通用模式的浏览器依赖已打包在 [ooxml.mjs](../plugin/ooxml.mjs)，文件头保留许可证。未打包 Office、Orca 或 Python 运行环境。安装与再分发请保留各发行包的许可证及附带声明。

| 依赖 | 用途 | 发行包标注 |
| --- | --- | --- |
| [ooxml-pages](https://github.com/Kai-Jungsthoefel/ooxml-pages) | Word 和 PowerPoint 排版 | MIT |
| [zip.js](https://github.com/gildas-lormeau/zip.js) | 读取 Office 文档容器 | BSD-3-Clause |
| [esbuild](https://github.com/evanw/esbuild)、[Playwright](https://github.com/microsoft/playwright) | 打包和浏览器测试 | MIT、Apache-2.0 |
| [pywin32](https://github.com/mhammond/pywin32) | Office COM | PSF |
| [pypdfium2](https://github.com/pypdfium2-team/pypdfium2) | 页面渲染和文本几何 | BSD-3-Clause、Apache-2.0 及所含 PDFium 组件的各自许可 |
| [Pillow](https://github.com/python-pillow/Pillow) | PNG 和裁图 | MIT-CMU |
| [python-docx](https://github.com/python-openxml/python-docx)、[python-pptx](https://github.com/scanny/python-pptx) | 生成测试样稿 | MIT |
| [jsdom](https://github.com/jsdom/jsdom) | DOM 测试 | MIT，传递依赖见 package-lock.json |

本机 Microsoft Office、Orca 及选用的 Agent 由使用者安装或配置，并遵循相应服务条款。Orca 官方插件仅作接口与交互参考。
