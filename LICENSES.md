# 依赖许可证清单

本项目所有依赖均为免费开源协议。不存在付费模块、Pro 功能、订阅、水印或商用授权依赖。

| 组件 | 版本 | 许可证 | 来源 | 用途 |
|---|---|---|---|---|
| Electron | 33.2.1 | MIT | https://github.com/electron/electron | Windows 桌面运行环境 |
| electron-builder | 25.1.8 | MIT | https://github.com/electron-userland/electron-builder | 编译打包（仅开发阶段） |
| xlsx-js-style | 1.2.0 | Apache-2.0 | https://github.com/gitbrent/xlsx-js-style | xlsx/csv 读写与样式支持 |
| PDF.js（pdfjs-dist） | 3.11.174 | Apache-2.0 | https://github.com/mozilla/pdf.js | PDF 查看与文本提取 |
| mammoth.js | 1.8.0 | BSD-2-Clause | https://github.com/mwilliamson/mammoth.js | 读取 docx 文档 |
| html-docx-js | 0.3.1 | MIT | https://github.com/evidenceprime/html-docx-js | 生成 docx 文档（已内置 JSZip） |
| jpeg-js | 0.4.4 | BSD-3-Clause | https://github.com/eugeneware/jpeg-js | 仅构建期：解码图片生成图标 |
| 本项目源码 | 1.1.0 | Apache-2.0 | 本仓库 | 全部自研代码 |

## 说明

- `src/vendor/xlsx.min.js` 来自 xlsx-js-style 1.2.0，完整许可证文本见 `src/vendor/LICENSE.xlsx-js-style.txt`。
- xlsx-js-style 基于 SheetJS 社区版，延续 Apache-2.0 协议。
- `src/vendor/pdf.min.js` / `pdf.worker.min.js` 来自 PDF.js 3.11.174（Apache-2.0），文件头内含许可证声明。
- `src/vendor/mammoth.browser.min.js` 来自 mammoth.js 1.8.0，许可证见 `LICENSE.mammoth.txt`（BSD-2-Clause）。
- `src/vendor/html-docx.js` 来自 html-docx-js 0.3.1，许可证见 `LICENSE.html-docx-js.txt`（MIT）；其内置 JSZip 同属 MIT 协议。
- 图标源图 `build/icon-source.jpg` 来自用户提供的桌面 `1.jpg`，由 `build/make-icon.js` 借助 `build/vendor/jpeg-js`（BSD-3-Clause，仅构建期使用）转换为 Windows 图标；许可证原文见 `build/vendor/jpeg-js/LICENSE.txt`。
- 项目未使用任何字体、模板等需要额外授权的第三方资源；除用户提供的图标源图外，全部图形界面元素均由代码绘制。
- 项目未集成任何 AI SDK、广告 SDK、统计/埋点 SDK。
- 运行时不加载任何外部网络资源；`src/index.html` 的 Content-Security-Policy 明确禁止网络连接。

## 许可证原文

- MIT License: https://opensource.org/licenses/MIT
- Apache License 2.0: https://www.apache.org/licenses/LICENSE-2.0
