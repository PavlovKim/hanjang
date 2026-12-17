# Changelog

## 1.0.3
- ZIP: on a narrow screen the file preview moves below the list instead of being squeezed into a thin column. / ZIP: 좁은 화면에서 미리보기를 목록 아래로(글자가 세로로 쪼개지지 않게).

## 1.0.2
- Markdown: ```mermaid code blocks are drawn as diagrams (offline, follows the dark theme). / 마크다운: ```mermaid 코드 블록을 그림으로(오프라인, 다크 테마 따라감).
- PowerPoint: move a selected table by dragging its border or the ✥ handle (also while typing in a cell). / 파워포인트: 고른 표를 테두리·✥ 손잡이로 끌어 옮기기(칸에 글 쓰는 중에도).
- AI with a table selected (Word · Hangul · PowerPoint · Markdown): the result fills the selected cells and adds rows if needed, instead of a separate text box. / 표를 고르고 AI로 만들기(워드·한글·파워포인트·마크다운): 결과가 표 바깥이 아니라 고른 칸에 들어가고, 줄이 모자라면 늘림.
- Chart with a table selected (Word · Hangul · PowerPoint): the chart starts with the table's values (numbers like 300,000 or 8권 are read). / 표를 고르고 차트(워드·한글·파워포인트): 표 값으로 미리 채움(300,000·8권 같은 칸도 숫자로).
- "Paper light/dark" button renamed to "Dark theme / White theme" in every format. / 모든 형식의 「종이 밝게/어둡게」 단추를 「다크 테마 / 화이트 테마」로.
- PowerPoint gets the theme button back: dark theme only dims slides (no color inversion, design unchanged), always opens in white. / 파워포인트에도 테마 단추: 다크 테마는 슬라이드 밝기만 낮춤(반전 없음·디자인 그대로), 열 때는 늘 화이트.

## 1.0.1
- PowerPoint: clicking into a table cell no longer makes the slide jitter. / 파워포인트: 표 칸을 눌러도 슬라이드가 떨리지 않음.
- PowerPoint: no horizontal scroll in the slide thumbnail panel (two-digit slide numbers). / 파워포인트: 슬라이드 미리보기 줄 가로 스크롤 없앰(두 자리 번호).

## 1.0.0
- First stable release: Hanjang Editor and Hanjang Viewer. / 첫 정식판: 한장 에디터 · 한장 뷰어.
- Edit HWP/HWPX, DOCX, XLSX/XLS/CSV, PPTX and Markdown; view PDF and ZIP — fully offline. / 한글·워드·엑셀·파워포인트·마크다운 편집, PDF·ZIP 보기 — 인터넷 없이.
- Dark mode, legacy DOC/PPT and OpenDocument support, optional AI assistant (only when you press the button). / 다크 모드, 옛 DOC·PPT·오픈문서, AI 도우미(단추를 누를 때만).
- Sponsor button on the extension page (Ko-fi). / 확장 화면에 ♥ 후원 단추(Ko-fi).

## 0.4.2
- PowerPoint slides always keep their original colors in dark mode (no paper toggle for pptx). / 어두운 화면에서도 pptx 슬라이드는 늘 원래 색.

## 0.4.1
- Paper light/dark toggle in the same place (top-right) for every format, with a clearer colored button. / 「종이 밝게/어둡게」 단추를 모든 형식 같은 자리·색 단추로.
- PDF toolbar matches the other editors. / PDF 도구 줄 모양 통일.
- Browse zip files inside zip files. / zip 안의 zip 열기.

## 0.4.0
- Dark mode that follows the VS Code theme, with optional dark paper. / VS Code 테마를 따르는 다크 모드.
- Opens legacy DOC/PPT and OpenDocument ODT/ODP/ODS (saved as DOCX/PPTX next to the original). / 옛 DOC·PPT, ODT·ODP·ODS 열기.
- Office variants (docm, dotx, xltx, pptm, potx, ppsx …), HWT and TSV. / 오피스 변형 형식·hwt·tsv.
- Word: section columns, column breaks, Korean numbering. PowerPoint: notes on first render. / 워드 다단·단 나눔, 파워포인트 첫 노트.

## 0.3.0
- First public release of Hanjang Editor and Hanjang Viewer. / 한장 에디터·뷰어 첫 공개판.
