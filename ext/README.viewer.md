# 한장 뷰어 Hanjang Viewer

[한국어](#한국어) · [English](#english) · [日本語](https://github.com/PavlovKim/hanjang/blob/main/README.ja.md) · [简体中文](https://github.com/PavlovKim/hanjang/blob/main/README.zh-CN.md)

## 한국어

**VS Code 안에서 한글(HWP·HWPX)·워드·엑셀·파워포인트·PDF 문서를 인터넷 없이 원래 모양대로 봅니다. 보기 전용이라 문서가 바뀌지 않습니다.**

**HWP·HWPX**, **DOCX**, **XLSX·XLS·CSV**, **PPTX**, **PDF**, **Markdown** 을 VS Code 안에서 바로 엽니다. 원격(Remote-SSH·WSL·Codespaces)에서도 됩니다. 클라우드 서비스를 쓰지 않고 파일을 밖으로 보내지 않습니다.

| 판 | 하는 일 |
|---|---|
| **한장 에디터** (`hanjang-editor`) | 보기 + 편집 + `Ctrl+S` 로 원래 형식에 저장 + 새 문서 만들기 + AI 연결 |
| **한장 뷰어** (`hanjang-viewer`) | 보기 전용(문서를 바꿀 수 없음) — 가볍게 열어 보기만 할 때 |

둘 중 하나만 설치하세요. 둘 다 설치하면 VS Code 가 파일을 열 때마다 어느 쪽으로 열지 묻습니다.

### 되는 것

- **hwp · hwpx · docx · xlsx · xls · csv · pptx · pdf · md · zip** 을 원래 모양대로 보기(보기 전용 — 문서가 바뀌지 않음)
- 확대·축소, 쪽·슬라이드·시트 넘기기, 찾기, 글 골라 복사, 슬라이드 쇼
- PDF 로 내보내기(인쇄용)
- **다크 모드**: VS Code 테마를 따라 자동으로 어두워집니다(VS Code 테마 색 그대로). 도구 줄 「다크 테마 / 화이트 테마」 단추로 문서 바탕도 바꿀 수 있고(파워포인트는 색·디자인 그대로 밝기만 낮춤) 그림은 원래 색, 저장·인쇄·PDF 는 늘 흰 바탕. 설정 `hanjangViewer.theme`(auto·light·dark) · `hanjangViewer.darkPaper`
- **더 많은 형식**: 옛 형식 `.doc` · `.ppt`, 오픈오피스 `.odt` · `.odp` · `.ods`, 한글 서식 `.hwt`, 매크로·서식 파일·쇼(`.docm` `.dotx` `.xltx` `.pptm` `.potx` `.ppsx` …), `.tsv` 도 원래 모양대로 보기
- 왼쪽 활동 막대: 최근 문서 · 이 폴더의 문서

고치고 저장하려면 **한장 에디터**(`PavKim.hanjang-editor`)를 쓰세요.

### 설치

- VS Code 마켓플레이스 / Open VSX 에서 「한장」 또는 `hanjang` 검색 *(게시 준비 중)*
- 또는 [Releases](https://github.com/PavlovKim/hanjang/releases) 에서 `.vsix` 를 받아 `확장 → … → VSIX에서 설치`

### 한계

- 실제 MS 오피스·한컴오피스에서 다시 열어 본 확인은 계속 늘려 가는 중입니다. 지금까지는 LibreOffice 와 OOXML 스키마 검사로 확인했습니다. 중요한 문서는 사본으로 먼저 써 보세요.
- 옛 PowerPoint(.ppt)는 열지 못합니다(.pptx 로 저장해서 여세요).
- 아주 복잡한 서식(특수 개체, 매크로 실행 등)은 그대로 보존만 하거나 일부가 빠질 수 있습니다.

### 라이선스 · 만든 곳

- 코드: [MIT](https://github.com/PavlovKim/hanjang/blob/main/LICENSE). 함께 들어 있는 오픈소스는 [THIRD_PARTY.md](https://github.com/PavlovKim/hanjang/blob/main/THIRD_PARTY.md).
- 처음 만든 곳: 주식회사 프랙젠 (FraxGen Inc.) — AI 노래·악보 서비스 [잉큼 INGKM](https://ingkm.com) 을 만듭니다.
- 본 제품은 한글과컴퓨터의 한/글 문서 파일(.hwp) 공개 문서를 참고하여 개발하였습니다. "한글"은 (주)한글과컴퓨터의, Word · Excel · PowerPoint 는 Microsoft 의 상표이며, 한장은 이들 회사와 관계없는 독립 프로젝트입니다.

### 후원

한장이 쓸모 있었다면 후원해 주세요. 유지보수와 새 형식 지원에 씁니다. [**Ko-fi**](https://ko-fi.com/pavlovkim) (카드·PayPal, 가입 없이) · [**GitHub Sponsors**](https://github.com/sponsors/PavlovKim)

---

## English

**View Hangul (HWP/HWPX), Word, Excel, PowerPoint and PDF documents inside VS Code — offline, exactly as they look. Read-only: documents are never changed.**

Hanjang ("one sheet" in Korean) opens **HWP/HWPX**, **DOCX**, **XLSX/XLS/CSV**, **PPTX**, **PDF** and **Markdown** files right inside VS Code, including on remote machines (Remote-SSH, WSL, Codespaces). There is no cloud service and nothing is uploaded: every library runs inside the extension.

| Edition | What it does |
|---|---|
| **Hanjang Editor** (`hanjang-editor`) | View + edit + save back to the original format with `Ctrl+S` + create new documents + AI assistant |
| **Hanjang Viewer** (`hanjang-viewer`) | Read-only — documents cannot be changed. For when you only want to look |

Install only one of them. With both installed, VS Code asks which one to use every time you open a file.

### Features

- View **hwp · hwpx · docx · xlsx · xls · csv · pptx · pdf · md · zip** exactly as they look (read-only — documents are never changed)
- Zoom, move between pages/slides/sheets, find, select and copy text, slideshow
- Export to PDF (for printing)
- **Dark mode**: follows your VS Code theme automatically, using its colors. Pages can be shown dark too while pictures keep their colors; saving, printing and PDF always stay white. Settings: `hanjangViewer.theme` (auto · light · dark), `hanjangViewer.darkPaper`
- **More formats**: legacy `.doc` / `.ppt`, OpenDocument `.odt` / `.odp` / `.ods`, Hangul templates `.hwt`, macro-enabled, template and show files (`.docm` `.dotx` `.xltx` `.pptm` `.potx` `.ppsx` …) and `.tsv`
- Activity bar: recent documents · documents in this folder
- The user interface is in Korean.

To edit and save, use **Hanjang Editor** (`PavKim.hanjang-editor`).

### Install

- Search for "한장" or `hanjang` in the VS Code Marketplace / Open VSX *(coming soon)*
- Or download a `.vsix` from [Releases](https://github.com/PavlovKim/hanjang/releases) and use `Extensions → … → Install from VSIX`

### Limitations

- We keep expanding round-trip checks in real Microsoft Office and Hancom Office. So far files have been checked with LibreOffice and OOXML schema validation. Try important documents on a copy first.
- Legacy PowerPoint (.ppt) files cannot be opened (save them as .pptx).
- Very complex content (special objects, running macros, etc.) is preserved as-is or may be partly lost.

### License and origin

- Code: [MIT](https://github.com/PavlovKim/hanjang/blob/main/LICENSE). Bundled open-source components: [THIRD_PARTY.md](https://github.com/PavlovKim/hanjang/blob/main/THIRD_PARTY.md).
- Originally made by FraxGen Inc., the team behind [INGKM](https://ingkm.com), an AI song and sheet-music service.
- This product was developed with reference to the publicly released Hancom HWP document file format specification. "Hangul" (한글) is a trademark of Hancom Inc.; Word, Excel and PowerPoint are trademarks of Microsoft. Hanjang is an independent project not affiliated with either company.

### Sponsor

If Hanjang is useful to you, please support it. Sponsorships go to maintenance and support for more formats. [**Ko-fi**](https://ko-fi.com/pavlovkim) (card or PayPal, no account needed) · [**GitHub Sponsors**](https://github.com/sponsors/PavlovKim)
