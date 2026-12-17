// 마크다운 · PDF · zip 시료 만들기: node test/gen/make-docs.mjs
// 만드는 것(test/samples/): t.md · t.pdf · t.zip — 내용은 모두 지어낸 것(동네 도서관 독서 모임 안내 · 카페 판매 실적)
//   t.md  : 제목 · 문단 · 굵게/기울임/취소선/인라인 코드 · 링크 · 글머리/번호/중첩/할 일 목록 · 표 · 인용 · 코드 블록 · 가로줄 · 영어 문단
//   t.pdf : Chrome(Playwright)으로 HTML 을 인쇄. 글꼴은 확장에 든 ext/media/fonts(Noto CJK KR, OFL) — 4쪽, 표 · 목록 · SVG 차트
//   t.zip : 한글 이름 · 폴더 · 그림(png) · 글(txt · md · json) · 작은 xlsx, 그리고 CP949 이름/내용 항목 하나(윈도 zip 흉내)
import fs from "node:fs"; import path from "node:path"; import os from "node:os"; import zlib from "node:zlib";
import { createRequire } from "node:module"; import { fileURLToPath } from "node:url";
const require = createRequire(import.meta.url);
const HERE = path.dirname(fileURLToPath(import.meta.url)), ROOT = path.resolve(HERE, "../.."), S = path.join(ROOT, "test/samples");
const B = path.join(ROOT, "build/node_modules");
const ExcelJS = require(B + "/exceljs"), iconv = require(B + "/iconv-lite"), { chromium } = require(B + "/playwright-core");
fs.mkdirSync(S, { recursive: true });
const TMP = fs.mkdtempSync(path.join(os.tmpdir(), "hanjang-docs-"));

// ---------------- t.md ----------------
const MD = `# 햇살 도서관 독서 모임 안내

햇살 도서관은 매달 둘째 주 토요일에 **독서 모임**을 엽니다. 처음 오시는 분도 *편하게* 들르세요. 이 문서는 시험용으로 지어낸 안내문입니다.

모임 장소는 2층 \`세미나실 B\`이고, 자세한 일정은 [도서관 누리집](https://example.com/library)에서 볼 수 있습니다. ~~1층 열람실~~은 공사 중이라 쓰지 않습니다.

## 이번 달 읽을 책

1. 『바람이 지나간 자리』 — 가상의 장편 소설
2. 『작은 정원 가꾸기』 — 실용서
3. *The Quiet Lighthouse* — 영어 단편집

### 준비물

- 읽은 책 한 권
- 마음에 남은 문장 세 개
  - 쪽 번호를 같이 적어 오면 좋습니다
  - 짧은 감상도 환영합니다
- 따뜻한 차를 담을 컵

### 할 일

- [x] 참가 신청서 내기
- [x] 책 빌리기
- [ ] 발표 순서 정하기
- [ ] 다음 달 책 투표하기

## 월별 참가 현황

| 달 | 참가자 | 새 회원 | 읽은 책 |
|---|---:|---:|---|
| 1월 | 12 | 3 | 바람이 지나간 자리 |
| 2월 | 15 | 4 | 작은 정원 가꾸기 |
| 3월 | 18 | 2 | The Quiet Lighthouse |
| **합계** | **45** | **9** | |

> 책은 혼자 읽지만, 이야기는 함께 나눌 때 깊어집니다.
> — 모임 안내 게시판에서

## 참가 신청 방법

신청은 아래 명령처럼 간단한 형식의 글로 보내면 됩니다.

\`\`\`text
이름: 홍길동
연락처: 010-0000-0000
희망 날짜: 2026-01-10
\`\`\`

도서관 안내 화면에 쓰는 코드 예시입니다.

\`\`\`js
const books = ["바람이 지나간 자리", "작은 정원 가꾸기"];
for (const [i, title] of books.entries()) console.log(\`\${i + 1}. \${title}\`);
\`\`\`

---

## English summary

The Sunshine Library book club meets on the **second Saturday** of every month. Everyone is welcome — bring a book, three favourite sentences and a cup for tea.

- Place: Seminar room B (2nd floor)
- Time: 10:00 – 12:00
- Contact: \`club@example.com\`

마지막 줄: 질문은 언제든 사서에게 물어보세요.
`;

// ---------------- 공용: SVG 막대 차트(PDF · zip 그림) ----------------
const SALES = [["1분기", 42, 18], ["2분기", 38, 22], ["3분기", 51, 15], ["4분기", 47, 27]];
function svgChart(w = 520, h = 260) {
  const max = 60, x0 = 50, y0 = h - 40, cw = (w - x0 - 20) / SALES.length;
  let g = `<svg xmlns="http://www.w3.org/2000/svg" width="${w}" height="${h}" viewBox="0 0 ${w} ${h}" font-family="FxSans" font-size="13"><rect width="${w}" height="${h}" fill="#fff"/>`;
  g += `<text x="${w / 2}" y="22" text-anchor="middle" font-size="16" font-weight="700">분기별 음료 판매(잔, 천 단위)</text>`;
  for (let v = 0; v <= max; v += 20) { const y = y0 - (v / max) * (y0 - 40); g += `<line x1="${x0}" x2="${w - 20}" y1="${y}" y2="${y}" stroke="#ddd"/><text x="${x0 - 8}" y="${y + 4}" text-anchor="end" fill="#555">${v}</text>`; }
  SALES.forEach(([q, a, b], i) => {
    const x = x0 + i * cw + cw * 0.18, bw = cw * 0.3, ha = (a / max) * (y0 - 40), hb = (b / max) * (y0 - 40);
    g += `<rect x="${x}" y="${y0 - ha}" width="${bw}" height="${ha}" fill="#2F5597"/><rect x="${x + bw + 4}" y="${y0 - hb}" width="${bw}" height="${hb}" fill="#C55A11"/>`;
    g += `<text x="${x + bw}" y="${y0 + 18}" text-anchor="middle">${q}</text>`;
  });
  g += `<rect x="${w - 150}" y="34" width="12" height="12" fill="#2F5597"/><text x="${w - 133}" y="45">커피</text><rect x="${w - 90}" y="34" width="12" height="12" fill="#C55A11"/><text x="${w - 73}" y="45">녹차</text>`;
  return g + "</svg>";
}
const FONT = (f) => "file://" + path.join(ROOT, "ext/media/fonts", f);
const CSS = `@font-face{font-family:FxSans;font-weight:400;src:url("${FONT("fxsans-regular.woff2")}")}@font-face{font-family:FxSans;font-weight:700;src:url("${FONT("fxsans-bold.woff2")}")}
@font-face{font-family:FxSerif;font-weight:400;src:url("${FONT("fxserif-regular.woff2")}")}@font-face{font-family:FxSerif;font-weight:700;src:url("${FONT("fxserif-bold.woff2")}")}
body{font-family:FxSans,sans-serif;font-size:11pt;line-height:1.6;color:#222;margin:0}h1,h2{font-family:FxSerif,serif;color:#1F3864}h1{font-size:26pt;margin:0 0 8mm}
.page{page-break-after:always}.page:last-child{page-break-after:auto}.cover{text-align:center;padding-top:60mm}.cover p{font-size:14pt;color:#555}
table{border-collapse:collapse;width:100%;margin:4mm 0}th,td{border:1px solid #999;padding:2mm 3mm}th{background:#DEEAF6}td.n{text-align:right}
blockquote{border-left:3px solid #2F5597;margin:4mm 0;padding:1mm 4mm;color:#444}code{background:#eee;padding:0 1mm}.small{font-size:9pt;color:#777}`;
const won = (n) => n.toLocaleString("ko-KR");
const HTML = `<!DOCTYPE html><html lang="ko"><head><meta charset="utf-8"><title>별빛 카페 분기 보고서(시험용)</title><style>${CSS}</style></head><body>
<section class="page cover"><h1>별빛 카페 2026년 분기 보고서</h1><p>Starlight Café — Quarterly Report</p><p>시험용으로 지어낸 문서입니다 · 모든 숫자는 가상</p></section>
<section class="page"><h2>1. 한눈에 보기</h2><p>올해 별빛 카페는 계절 음료 덕분에 <b>3분기에 가장 많이</b> 팔았습니다. 커피는 꾸준했고 녹차는 4분기에 다시 늘었습니다. 아래 표는 분기별 판매 잔 수(천 잔)와 매출입니다.</p>
<table><tr><th>분기</th><th>커피</th><th>녹차</th><th>매출(원)</th><th>메모</th></tr>${SALES.map(([q, a, b]) => `<tr><td>${q}</td><td class="n">${a}</td><td class="n">${b}</td><td class="n">${won((a * 3500 + b * 4200) * 1000)}</td><td>${{ "1분기": "새 원두", "2분기": "봄 행사", "3분기": "여름 빙수", "4분기": "유자차 출시" }[q]}</td></tr>`).join("")}</table>
${svgChart()}
<blockquote>좋은 한 잔은 좋은 하루를 만든다. — 가게 벽에 걸린 글귀</blockquote></section>
<section class="page"><h2>2. 메뉴별 이야기</h2><ol><li><b>아메리카노</b> — 가장 많이 팔린 메뉴. 아침 8시~10시에 주문이 몰립니다.</li><li><b>카페라테</b> — 우유를 귀리 음료로 바꿀 수 있게 한 뒤 주문이 늘었습니다.</li><li><b>유자차</b> — 겨울 한정 메뉴였지만 손님 요청으로 계속 팝니다.</li><li><b>Croissant</b> — 동네 빵집과 함께 만든 새 메뉴입니다.</li></ol>
<h2>3. 다음 분기 할 일</h2><ul><li>매장 안 콘센트 자리 늘리기</li><li>종이 빨대를 다회용 빨대로 바꾸기</li><li>단골 도장 카드 10칸 → 8칸</li></ul>
<p>${"손님 의견을 모아 보면 조용한 자리와 넓은 탁자를 바라는 목소리가 많았습니다. ".repeat(6)}</p></section>
<section class="page"><h2>4. English notes</h2><p>The café sold the most drinks in the third quarter, thanks to seasonal specials. Green tea recovered in Q4 after the yuzu tea launch. All figures in this document are fictional and exist only to test the PDF viewer.</p>
<table><tr><th>Item</th><th>Q1</th><th>Q2</th><th>Q3</th><th>Q4</th></tr><tr><td>Coffee</td>${SALES.map((s) => `<td class="n">${s[1]}</td>`).join("")}</tr><tr><td>Green tea</td>${SALES.map((s) => `<td class="n">${s[2]}</td>`).join("")}</tr></table>
<p class="small">글꼴: Noto Sans/Serif CJK KR(SIL Open Font License). 이 쪽은 마지막 쪽입니다.</p></section>
</body></html>`;

// ---------------- 작은 zip 쓰기(이름 인코딩을 항목마다 고르려고 직접 쓴다) ----------------
function zipBuild(entries, date) {
  const dt = ((date.getHours() << 11) | (date.getMinutes() << 5) | (date.getSeconds() >> 1)) & 0xffff;
  const dd = (((date.getFullYear() - 1980) << 9) | ((date.getMonth() + 1) << 5) | date.getDate()) & 0xffff;
  const locals = [], central = []; let off = 0;
  for (const e of entries) {
    const dir = e.name.endsWith("/"), name = e.cp949 ? iconv.encode(e.name, "cp949") : Buffer.from(e.name, "utf8");
    const raw = dir ? Buffer.alloc(0) : Buffer.isBuffer(e.data) ? e.data : Buffer.from(e.data, "utf8");
    const method = dir ? 0 : 8, data = dir ? raw : zlib.deflateRawSync(raw, { level: 9 });
    const flag = e.cp949 ? 0 : 0x0800, crc = zlib.crc32(raw) >>> 0;
    const h = Buffer.alloc(30); h.writeUInt32LE(0x04034b50, 0); h.writeUInt16LE(20, 4); h.writeUInt16LE(flag, 6); h.writeUInt16LE(method, 8);
    h.writeUInt16LE(dt, 10); h.writeUInt16LE(dd, 12); h.writeUInt32LE(crc, 14); h.writeUInt32LE(data.length, 18); h.writeUInt32LE(raw.length, 22); h.writeUInt16LE(name.length, 26); h.writeUInt16LE(0, 28);
    const c = Buffer.alloc(46); c.writeUInt32LE(0x02014b50, 0); c.writeUInt16LE(20, 4); c.writeUInt16LE(20, 6); c.writeUInt16LE(flag, 8); c.writeUInt16LE(method, 10);
    c.writeUInt16LE(dt, 12); c.writeUInt16LE(dd, 14); c.writeUInt32LE(crc, 16); c.writeUInt32LE(data.length, 20); c.writeUInt32LE(raw.length, 24); c.writeUInt16LE(name.length, 28);
    c.writeUInt32LE(dir ? 0x10 : 0x20, 38); c.writeUInt32LE(off, 42);
    locals.push(h, name, data); central.push(c, name); off += 30 + name.length + data.length;
  }
  const cd = Buffer.concat(central), end = Buffer.alloc(22);
  end.writeUInt32LE(0x06054b50, 0); end.writeUInt16LE(entries.length, 8); end.writeUInt16LE(entries.length, 10); end.writeUInt32LE(cd.length, 12); end.writeUInt32LE(off, 16);
  return Buffer.concat([...locals, cd, end]);
}

async function smallXlsx() {
  const wb = new ExcelJS.Workbook(); wb.creator = wb.lastModifiedBy = "Hanjang test"; wb.created = wb.modified = new Date("2026-01-02T09:00:00Z");
  const ws = wb.addWorksheet("주문"); ws.addRow(["메뉴", "잔 수", "단가", "금액"]).font = { bold: true };
  [["아메리카노", 3, 3500], ["유자차", 2, 4800], ["Croissant", 1, 3900]].forEach((r, i) => ws.addRow([...r, { formula: `B${i + 2}*C${i + 2}`, result: r[1] * r[2] }]));
  ws.addRow(["합계", null, null, { formula: "SUM(D2:D4)", result: 3 * 3500 + 2 * 4800 + 3900 }]);
  return Buffer.from(await wb.xlsx.writeBuffer());
}

(async () => {
  fs.writeFileSync(path.join(S, "t.md"), MD);
  const htmlFile = path.join(TMP, "report.html"); fs.writeFileSync(htmlFile, HTML);
  const browser = await chromium.launch({ executablePath: "/usr/bin/google-chrome", headless: true, args: ["--no-sandbox", "--allow-file-access-from-files"] });
  try {
    const page = await browser.newPage();
    await page.goto("file://" + htmlFile); await page.evaluate(() => document.fonts.ready);
    let pdf; try { pdf = await page.pdf({ format: "A4", margin: { top: "18mm", bottom: "18mm", left: "18mm", right: "18mm" }, printBackground: true, displayHeaderFooter: true, headerTemplate: "<span></span>", footerTemplate: '<div style="font-size:8pt;width:100%;text-align:center;color:#888"><span class="pageNumber"></span> / <span class="totalPages"></span></div>', outline: true, tagged: true }); }
    catch { pdf = await page.pdf({ format: "A4", margin: { top: "18mm", bottom: "18mm", left: "18mm", right: "18mm" }, printBackground: true }); }
    fs.writeFileSync(path.join(S, "t.pdf"), pdf);
    // zip 에 넣을 그림: 같은 차트를 png 로
    await page.setViewportSize({ width: 520, height: 260 });
    await page.setContent(`<html><head><style>${CSS}</style></head><body style="margin:0">${svgChart()}</body></html>`); await page.evaluate(() => document.fonts.ready);
    const png = await page.screenshot({ clip: { x: 0, y: 0, width: 520, height: 260 } });
    const date = new Date(2026, 0, 2, 10, 30, 0);
    const zip = zipBuild([
      { name: "읽어보기.txt", data: "한장 zip 보기 시험용 묶음입니다.\n모든 내용은 지어낸 것입니다.\n\n- 자료/ : 문서와 표\n- 그림/ : 차트 그림\n- data/ : 영어 이름 파일\n" },
      { name: "자료/" },
      { name: "자료/독서 모임 안내.md", data: MD },
      { name: "자료/카페 주문.xlsx", data: await smallXlsx() },
      { name: "그림/" },
      { name: "그림/분기별 판매.png", data: png },
      { name: "data/" },
      { name: "data/menu.json", data: JSON.stringify({ cafe: "Starlight", menu: [{ name: "Americano", price: 3500 }, { name: "유자차", price: 4800 }] }, null, 2) + "\n" },
      { name: "윈도에서 만든 메모.txt", cp949: true, data: iconv.encode("윈도 탐색기로 압축한 파일처럼 이름과 내용이 CP949 입니다.\r\n", "cp949") },
    ], date);
    fs.writeFileSync(path.join(S, "t.zip"), zip);
  } finally { await browser.close(); fs.rmSync(TMP, { recursive: true, force: true }); }
  for (const f of ["t.md", "t.pdf", "t.zip"]) console.log("만듦", f, fs.statSync(path.join(S, f)).size, "B");
})().catch((e) => { console.error(e); process.exit(1); });
