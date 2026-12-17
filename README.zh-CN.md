# 한장 Hanjang

[![GitHub Sponsors](https://img.shields.io/badge/Sponsor-%E2%9D%A4-db61a2?logo=githubsponsors&logoColor=white)](https://github.com/sponsors/PavlovKim) [![Ko-fi](https://img.shields.io/badge/Ko--fi-Support-ff5e5b?logo=ko-fi&logoColor=white)](https://ko-fi.com/pavlovkim) [![Release](https://img.shields.io/github/v/release/PavlovKim/hanjang)](https://github.com/PavlovKim/hanjang/releases/latest) [![License: MIT](https://img.shields.io/badge/License-MIT-blue.svg)](LICENSE)

[English](README.md) | [한국어](README.ko.md) | [日本語](README.ja.md) | **简体中文**

**在 VS Code 中离线查看和编辑韩文 HWP/HWPX、Word、Excel、PowerPoint 和 PDF 文档，显示效果与原文档一致。**

한장（Hanjang，韩语意为"一张"）可以在 VS Code 中直接打开 **HWP/HWPX**、**DOCX**、**XLSX/XLS/CSV**、**PPTX**、**PDF** 和 **Markdown** 文件，远程环境（Remote-SSH、WSL、Codespaces）中也能使用。不依赖任何云服务，文件不会被上传；所有库都在扩展内部运行。

| 版本 | 功能 |
|---|---|
| **한장 에디터 / Hanjang Editor** (`hanjang-editor`) | 查看 + 编辑 + 按 `Ctrl+S` 保存为原格式 + 新建文档 + AI 助手 |
| **한장 뷰어 / Hanjang Viewer** (`hanjang-viewer`) | 只读，文档不会被修改。适合只需要查看的场景 |

请只安装其中一个。两个都安装时，每次打开文件 VS Code 都会询问用哪一个打开。

## 功能

| 格式 | 编辑器中可以 |
|---|---|
| **hwp · hwpx** | 字符和段落格式、表格（合并/拆分单元格）、图片和形状、图表、页眉/页脚/脚注、分栏、页面设置、批注、拼写检查、水平和垂直标尺（拖动调整页边距） |
| **docx** | 字符和段落格式、表格、图片（裁剪、亮度）、形状（旋转、翻转、颜色）、文本框、图表、公式、页眉/页脚、脚注/尾注、目录、批注、修订、拼写检查、标尺 |
| **xlsx · xls · csv** | 公式（按 Enter 计算、函数向导）、格式、筛选、数据透视表、拆分窗口、图片/形状/图表、10 万行也很快、CSV 保留原编码（如 CP949）和分隔符 |
| **pptx** | 幻灯片编辑、形状/文本框/图片/表格/图表、编辑嵌入的 Excel/Word 对象、备注、切换和动画、放映、拼写检查 |
| **pdf** | 查看、注释（高亮、文本框、画笔、图片、签名） |
| **md** | 在渲染后的预览中直接编辑，Mermaid 图表 |

- 所有格式：查找和替换、缩放、导出为 PDF（用于打印）
- 活动栏：新建文档 · 最近的文档 · 本文件夹中的文档 · AI 连接
- **用 AI 生成**（仅编辑器）：在文档中右键单击或按 `Ctrl+Shift+A`。可选择 Claude、Gemini、ChatGPT、Grok 等。订阅账号通过各厂商的官方 CLI（Claude Code、Gemini CLI、Codex）调用，한장 不会读取登录令牌。只有在你点击按钮时才会发送。
- 界面语言为韩语。
- **深色模式**：自动跟随 VS Code 主题并沿用其配色。工具栏的「深色主题 / 白色主题」按钮可切换文档本身（PowerPoint 仅降低亮度，保留原有颜色与设计），图片保持原色；保存、打印和 PDF 始终为白色。设置：`hanjang.theme`（auto · light · dark）、`hanjang.darkPaper`
- **更多格式**：旧格式 `.doc`、`.ppt` 和 OpenDocument `.odt`、`.odp` 打开时转换为 docx、pptx 进行编辑，保存时保留原文件并另存为新格式。`.ods` 原地保存。韩文模板 `.hwt`、启用宏的文件、模板和放映文件（`.docm` `.dotx` `.xltx` `.xltm` `.pptm` `.potx` `.ppsx` 等）按原格式保存并保留宏，也支持 `.tsv`

## 安装

- 在 VS Code Marketplace / Open VSX 中搜索"한장"或 `hanjang` *（即将上架）*
- 或从 [Releases](https://github.com/PavlovKim/hanjang/releases) 下载 `.vsix`，然后选择 `扩展 → … → 从 VSIX 安装`

## 限制

- 我们正在逐步增加在 Microsoft Office 和 Hancom Office 中重新打开的验证。目前已通过 LibreOffice 和 OOXML 架构验证进行检查。重要文档请先用副本试用。
- 无法打开旧版 PowerPoint（.ppt）文件（请另存为 .pptx 后再打开）。
- 非常复杂的内容（特殊对象、宏的运行等）只会原样保留，或可能部分丢失。

## 构建

```bash
cd build && npm ci && node build-docx.mjs   # 打包 docx 编辑器
cd .. && ./pack.sh                          # dist/hanjang-editor-*.vsix · dist/hanjang-viewer-*.vsix
```

- 如需重新构建 HWP 引擎（rhwp），请参阅 `build/rhwp-src/build-wasm.sh`（需要 Rust 和 wasm-bindgen）。已构建的引擎位于 `ext/media/lib/rhwp/`。
- 测试（`test/*.test.mjs`）需要 Playwright 和示例文档（`test/samples/`，不在仓库中）。

## 许可证与来源

- 代码：[MIT](LICENSE)。内置的开源组件：[THIRD_PARTY.md](THIRD_PARTY.md)
- 最初由 FraxGen Inc. 开发，该团队还开发了 AI 歌曲与乐谱服务 [INGKM](https://ingkm.com)。
- 本产品参考 Hancom 公开的 HWP 文档文件格式资料开发。"한글（Hangul）"是 Hancom Inc. 的商标，Word、Excel、PowerPoint 是 Microsoft 的商标。한장 是独立项目，与上述公司无关。

## 赞助

如果 한장 对你有帮助，欢迎赞助。赞助将用于维护和支持更多格式。

- [**Ko-fi**](https://ko-fi.com/pavlovkim) — 信用卡或 PayPal，无需注册
- [**GitHub Sponsors**](https://github.com/sponsors/PavlovKim) — 一次性或每月
- **KakaoPay · Toss**（韩国）— 用手机扫描二维码

  **KakaoPay**<br>
  <a href="https://qr.kakaopay.com/281006011167695172004204"><img src=".github/kakaopay-qr.png" width="180" alt="KakaoPay QR"></a>

  **Toss**<br>
  <img src=".github/toss-qr.png" width="180" alt="Toss QR">
