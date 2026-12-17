# 한장 Hanjang

[![GitHub Sponsors](https://img.shields.io/badge/Sponsor-%E2%9D%A4-db61a2?logo=githubsponsors&logoColor=white)](https://github.com/sponsors/PavlovKim) [![Ko-fi](https://img.shields.io/badge/Ko--fi-Support-ff5e5b?logo=ko-fi&logoColor=white)](https://ko-fi.com/pavlovkim) [![Release](https://img.shields.io/github/v/release/PavlovKim/hanjang)](https://github.com/PavlovKim/hanjang/releases/latest) [![License: MIT](https://img.shields.io/badge/License-MIT-blue.svg)](LICENSE)

[English](README.md) | **한국어** | [日本語](README.ja.md) | [简体中文](README.zh-CN.md)

**VS Code 안에서 한글(HWP·HWPX)·워드·엑셀·파워포인트·PDF 문서를 인터넷 없이 원래 모양대로 보고 고칩니다.**

**HWP·HWPX**, **DOCX**, **XLSX·XLS·CSV**, **PPTX**, **PDF**, **Markdown** 을 VS Code 안에서 바로 엽니다. 원격(Remote-SSH·WSL·Codespaces)에서도 됩니다. 클라우드 서비스를 쓰지 않고 파일을 밖으로 보내지 않습니다. 모든 라이브러리가 확장 안에서 돕니다.

| 판 | 하는 일 |
|---|---|
| **한장 에디터** (`hanjang-editor`) | 보기 + 편집 + `Ctrl+S` 로 원래 형식에 저장 + 새 문서 만들기 + AI 연결 |
| **한장 뷰어** (`hanjang-viewer`) | 보기 전용(문서를 바꿀 수 없음) — 가볍게 열어 보기만 할 때 |

둘 중 하나만 설치하세요. 둘 다 설치하면 VS Code 가 파일을 열 때마다 어느 쪽으로 열지 묻습니다.

## 되는 것

| 형식 | 에디터에서 |
|---|---|
| **hwp · hwpx** | 글자·문단 서식, 표(칸 합치기·나누기), 그림·도형, 차트, 머리말·꼬리말·각주, 다단, 편집 용지, 메모, 맞춤법, 위·옆 눈금자(여백 끌기) |
| **docx** | 글자·문단 서식, 표, 그림(자르기·밝기), 도형(회전·대칭·색), 글상자, 차트, 수식, 머리말·꼬리말, 각주·미주, 목차, 메모, 변경 내용 추적, 맞춤법, 눈금자 |
| **xlsx · xls · csv** | 수식(Enter 로 계산, 함수 마법사), 서식, 필터, 피벗, 창 나누기, 그림·도형·차트, 10만 행도 빠르게, csv 인코딩(CP949)·구분자 유지 |
| **pptx** | 슬라이드 편집, 도형·글상자·그림·표·차트, 포함된 개체(엑셀·워드) 편집, 노트, 전환·애니메이션, 슬라이드 쇼, 맞춤법 |
| **pdf** | 보기, 주석(강조·글상자·펜·그림·서명) |
| **md** | 미리보기 모양 그대로 편집, 머메이드(mermaid) 그림 |

- 모든 형식: 찾기·바꾸기, 확대·축소, PDF 로 내보내기(인쇄용)
- **다크 모드**: VS Code 테마를 따라 자동으로 어두워집니다(VS Code 테마 색 그대로). 도구 줄 「다크 테마 / 화이트 테마」 단추로 문서 바탕도 바꿀 수 있고(파워포인트는 색·디자인 그대로 밝기만 낮춤) 그림은 원래 색, 저장·인쇄·PDF 는 늘 흰 바탕. 설정 `hanjang.theme`(auto·light·dark) · `hanjang.darkPaper`
- **더 많은 형식**: 옛 형식 `.doc` · `.ppt`, 오픈오피스 `.odt` · `.odp` 는 열 때 docx·pptx 로 바꿔 편집하고, 저장하면 원본은 두고 새 형식 파일로 저장합니다. `.ods` 는 그 자리에 저장. 한글 서식 `.hwt`, 매크로·서식 파일·쇼(`.docm` `.dotx` `.xltx` `.xltm` `.pptm` `.potx` `.ppsx` …)는 원래 형식 그대로 저장(매크로 유지), `.tsv` 도 지원
- 왼쪽 활동 막대: 새 문서 · 최근 문서 · 이 폴더의 문서 · AI 연결
- **AI로 만들기**(에디터만): 문서에서 우클릭 또는 `Ctrl+Shift+A`. Claude · Gemini · ChatGPT · Grok 등을 고를 수 있고, 구독 계정은 각 회사의 공식 CLI(Claude Code · Gemini CLI · Codex)를 호출해서 씁니다. 로그인 토큰을 꺼내 쓰지 않습니다. 사용자가 누를 때만 보냅니다.

## 설치

- VS Code 마켓플레이스 / Open VSX 에서 「한장」 또는 `hanjang` 검색 *(게시 준비 중)*
- 또는 [Releases](https://github.com/PavlovKim/hanjang/releases) 에서 `.vsix` 를 받아 `확장 → … → VSIX에서 설치`

## 한계

- 실제 MS 오피스·한컴오피스에서 다시 열어 본 확인은 계속 늘려 가는 중입니다. 지금까지는 LibreOffice 와 OOXML 스키마 검사로 확인했습니다. 중요한 문서는 사본으로 먼저 써 보세요.
- 옛 PowerPoint(.ppt)는 열지 못합니다(.pptx 로 저장해서 여세요).
- 아주 복잡한 서식(특수 개체, 매크로 실행 등)은 그대로 보존만 하거나 일부가 빠질 수 있습니다.

## 직접 만들기

```bash
cd build && npm ci && node build-docx.mjs   # docx 편집기 묶기
cd .. && ./pack.sh                          # dist/hanjang-editor-*.vsix · dist/hanjang-viewer-*.vsix
```

- hwp 엔진(rhwp)을 다시 빌드하려면 `build/rhwp-src/build-wasm.sh` 를 보세요(Rust · wasm-bindgen 필요). 빌드된 결과는 `ext/media/lib/rhwp/` 에 들어 있습니다.
- 시험(`test/*.test.mjs`)은 Playwright 와 견본 문서(`test/samples/`, 저장소에 없음)가 필요합니다.

## 라이선스 · 만든 곳

- 코드: [MIT](LICENSE). 함께 들어 있는 오픈소스는 [THIRD_PARTY.md](THIRD_PARTY.md).
- 처음 만든 곳: 주식회사 프랙젠 (FraxGen Inc.) — AI 노래·악보 서비스 [잉큼 INGKM](https://ingkm.com) 을 만듭니다.
- 본 제품은 한글과컴퓨터의 한/글 문서 파일(.hwp) 공개 문서를 참고하여 개발하였습니다. "한글"은 (주)한글과컴퓨터의, Word · Excel · PowerPoint 는 Microsoft 의 상표이며, 한장은 이들 회사와 관계없는 독립 프로젝트입니다.

## 후원

한장이 쓸모 있었다면 후원해 주세요. 유지보수와 새 형식 지원에 씁니다.

- [**Ko-fi**](https://ko-fi.com/pavlovkim) — 카드·PayPal, 가입 없이
- [**GitHub Sponsors**](https://github.com/sponsors/PavlovKim) — 한 번 또는 매달
- **카카오페이 · 토스** — 휴대폰으로 QR 을 찍으세요

  **카카오페이**<br>
  <a href="https://qr.kakaopay.com/281006011167695172004204"><img src=".github/kakaopay-qr.png" width="180" alt="KakaoPay QR"></a>

  **토스**<br>
  <img src=".github/toss-qr.png" width="180" alt="Toss QR">
