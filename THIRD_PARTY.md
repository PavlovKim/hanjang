# 함께 들어 있는 오픈소스 (Third-party components)

한장의 코드는 MIT 라이선스입니다(`LICENSE`). 확장 안에 함께 묶인 아래 구성 요소는 각자의 라이선스를 따르며, 원문은 `ext/media/licenses/` 에 있습니다.

| 구성 요소 | 쓰는 곳 | 라이선스 | 고친 점 |
|---|---|---|---|
| [@eigenpal/docx-editor](https://github.com/eigenpal/docx-editor) (React · ProseMirror 포함) | docx 편집 | Apache-2.0 (포함 구성 요소: `docx-editor-THIRD-PARTY.txt`) | 묶을 때 패치(`build/build-docx.mjs`): 도형·글상자 그리기, 큰 문서 속도, 머리말·각주 저장, 쪽 설정, 화면 굴림 등 |
| [rhwp](https://crates.io/crates/rhwp) 0.9.2 | hwp · hwpx 읽기·그리기·편집 | MIT | 패치 5개(`build/rhwp-src/patches/`)로 다시 빌드 |
| [SheetJS CE](https://sheetjs.com) | xls · csv 읽기·쓰기 | Apache-2.0 | 없음 |
| [ExcelJS](https://github.com/exceljs/exceljs) | xlsx 읽기·쓰기 | MIT | 없음 |
| [fast-formula-parser](https://github.com/LesterLyu/fast-formula-parser) | 엑셀 수식 계산 | MIT | 없음 |
| [pdf.js](https://mozilla.github.io/pdf.js/) | PDF 보기·주석 | Apache-2.0 | 없음(웹뷰용 CSP 만 바꿔 끼움) |
| [Milkdown](https://milkdown.dev) | 마크다운 편집 | MIT | 없음 |
| [Temml](https://temml.org) | 수식 그리기 | MIT | 없음 |
| [JSZip](https://stuk.github.io/jszip/) | zip 읽기·쓰기 | MIT 선택(MIT 또는 GPLv3 이중 라이선스) | 없음 |
| [pako](https://github.com/nodeca/pako) | 압축 풀기 | MIT | 없음 |
| [UTIF.js](https://github.com/photopea/UTIF.js) | TIFF 그림 | MIT | 없음 |
| [rtf.js EMFJS · WMFJS](https://github.com/tbluemel/rtf.js) | EMF · WMF 그림 | MIT | EMF 원·호 그리기 보정 |
| [nspell](https://github.com/wooorm/nspell) · 영어 사전(SCOWL) | 맞춤법 | MIT · SCOWL | 없음 |
| [Noto Sans · Serif CJK](https://github.com/notofonts/noto-cjk) | 한글 대체 글꼴(일부 글자만 골라 담음) | SIL OFL 1.1 | 글자 고르기·이름 바꿈(fxsans · fxserif) |
| VS Code Seti 아이콘 | 파일 아이콘 테마 | MIT | 문서 형식 아이콘 추가 |
| [Anthropic TypeScript SDK](https://github.com/anthropics/anthropic-sdk-typescript) | AI 연결(API 방식, 에디터만) | MIT | 없음 |

GPL · AGPL · LGPL 구성 요소는 넣지 않습니다.

## 한글 문서 형식

본 제품은 한글과컴퓨터의 한/글 문서 파일(.hwp) 공개 문서를 참고하여 개발하였습니다.

"한글", "한컴오피스"는 (주)한글과컴퓨터의 상표이고, Microsoft Word · Excel · PowerPoint 는 Microsoft 의 상표입니다. 한장은 이들 회사와 관계없는 독립 프로젝트입니다.
