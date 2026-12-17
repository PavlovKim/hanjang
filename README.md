# 한장 Hanjang

[![GitHub Sponsors](https://img.shields.io/badge/Sponsor-%E2%9D%A4-db61a2?logo=githubsponsors&logoColor=white)](https://github.com/sponsors/PavlovKim) [![Ko-fi](https://img.shields.io/badge/Ko--fi-Support-ff5e5b?logo=ko-fi&logoColor=white)](https://ko-fi.com/pavlovkim) [![Release](https://img.shields.io/github/v/release/PavlovKim/hanjang)](https://github.com/PavlovKim/hanjang/releases/latest) [![License: MIT](https://img.shields.io/badge/License-MIT-blue.svg)](LICENSE)

**English** | [한국어](README.ko.md) | [日本語](README.ja.md) | [简体中文](README.zh-CN.md)

**View and edit Hangul (HWP/HWPX), Word, Excel, PowerPoint and PDF documents inside VS Code — offline, looking just like the original.**

Hanjang ("one sheet" in Korean) opens **HWP/HWPX**, **DOCX**, **XLSX/XLS/CSV**, **PPTX**, **PDF** and **Markdown** files right inside VS Code, including on remote machines (Remote-SSH, WSL, Codespaces). There is no cloud service and nothing is uploaded: every library runs inside the extension.

| Edition | What it does |
|---|---|
| **Hanjang Editor** (`hanjang-editor`) | View + edit + save back to the original format with `Ctrl+S` + create new documents + AI assistant |
| **Hanjang Viewer** (`hanjang-viewer`) | Read-only — documents cannot be changed. For when you only want to look |

Install only one of them. With both installed, VS Code asks which one to use every time you open a file.

## Features

| Format | In the editor |
|---|---|
| **hwp · hwpx** | Character and paragraph formatting, tables (merge/split cells), pictures and shapes, charts, headers/footers/footnotes, columns, page setup, memos, spell check, horizontal and vertical rulers (drag to change margins) |
| **docx** | Character and paragraph formatting, tables, pictures (crop, brightness), shapes (rotate, flip, colors), text boxes, charts, equations, headers/footers, footnotes/endnotes, table of contents, comments, track changes, spell check, rulers |
| **xlsx · xls · csv** | Formulas (calculated on Enter, function wizard), formatting, filters, pivot tables, split panes, pictures/shapes/charts, fast with 100k rows, CSV keeps its encoding (e.g. CP949) and delimiter |
| **pptx** | Slide editing, shapes/text boxes/pictures/tables/charts, embedded Excel/Word objects, notes, transitions and animations, slideshow, spell check |
| **pdf** | Viewing, annotations (highlight, text box, pen, image, signature) |
| **md** | Edit in the rendered preview, Mermaid diagrams |

- All formats: find & replace, zoom, export to PDF (for printing)
- **Dark mode**: follows your VS Code theme automatically, using its colors. A toolbar Dark theme / White theme button switches the document itself too (PowerPoint only dims slides, keeping their colors); pictures keep their colors, and saving, printing and PDF always stay white. Settings: `hanjang.theme` (auto · light · dark), `hanjang.darkPaper`
- **More formats**: legacy `.doc` / `.ppt` and OpenDocument `.odt` / `.odp` are converted to docx/pptx when opened; saving writes a new file next to the original and leaves it untouched. `.ods` is saved in place. Hangul templates `.hwt`, macro-enabled, template and show files (`.docm` `.dotx` `.xltx` `.xltm` `.pptm` `.potx` `.ppsx` …) are saved in their own format with macros kept, and `.tsv` works too
- Activity bar: new document · recent documents · documents in this folder · AI connection
- **Make with AI** (editor only): right-click in a document or press `Ctrl+Shift+A`. Choose Claude, Gemini, ChatGPT, Grok and more. Subscription accounts are used through each vendor's official CLI (Claude Code, Gemini CLI, Codex); Hanjang never reads their login tokens. Nothing is sent until you press the button.
- The user interface is in Korean.

## Install

- Search for "한장" or `hanjang` in the VS Code Marketplace / Open VSX *(coming soon)*
- Or download a `.vsix` from [Releases](https://github.com/PavlovKim/hanjang/releases) and use `Extensions → … → Install from VSIX`

## Limitations

- We keep expanding round-trip checks in real Microsoft Office and Hancom Office. So far files have been checked with LibreOffice and OOXML schema validation. Try important documents on a copy first.
- Legacy PowerPoint (.ppt) files cannot be opened (save them as .pptx).
- Very complex content (special objects, running macros, etc.) is preserved as-is or may be partly lost.

## Build

```bash
cd build && npm ci && node build-docx.mjs   # bundle the docx editor
cd .. && ./pack.sh                          # dist/hanjang-editor-*.vsix · dist/hanjang-viewer-*.vsix
```

- To rebuild the HWP engine (rhwp), see `build/rhwp-src/build-wasm.sh` (needs Rust and wasm-bindgen). The built engine is already in `ext/media/lib/rhwp/`.
- Tests (`test/*.test.mjs`) need Playwright and sample documents (`test/samples/`, not in the repository).

## License and origin

- Code: [MIT](LICENSE). Bundled open-source components: [THIRD_PARTY.md](THIRD_PARTY.md).
- Originally made by FraxGen Inc., the team behind [INGKM](https://ingkm.com), an AI song and sheet-music service.
- This product was developed with reference to the publicly released Hancom HWP document file format specification. "Hangul" (한글) is a trademark of Hancom Inc.; Word, Excel and PowerPoint are trademarks of Microsoft. Hanjang is an independent project not affiliated with either company.

## Sponsor

If Hanjang is useful to you, please support it. Sponsorships go to maintenance and support for more formats.

- [**Ko-fi**](https://ko-fi.com/pavlovkim) — card or PayPal, no account needed
- [**GitHub Sponsors**](https://github.com/sponsors/PavlovKim) — one-time or monthly
- **KakaoPay · Toss** (Korea) — scan with your phone

  **KakaoPay**<br>
  <a href="https://qr.kakaopay.com/281006011167695172004204"><img src=".github/kakaopay-qr.png" width="180" alt="KakaoPay QR"></a>

  **Toss**<br>
  <img src=".github/toss-qr.png" width="180" alt="Toss QR">
