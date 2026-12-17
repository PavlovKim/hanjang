// 기본 시험 덱 만들기 — node test/gen/make-pptx-deck.mjs → test/samples/t.pptx
// 지어낸 발표 「한장 견본 발표 — 견본마을 작은 도서관」 11장(16:9 넓은 화면 16256000×9144000), 장마다 노트.
// 시험이 이름으로 찾는 도형: 2번 슬라이드 problem-1-card · problem-1-title(22pt 굵게) · problem-1-icon(그림) · problem-2-card · problem-2-icon
// 찾아 바꾸기 시험 낱말 「견본마을」 이 여러 장에 있다. 그림(아이콘)은 PIL 로 그린 작은 PNG.
import fs from "node:fs"; import path from "node:path"; import os from "node:os"; import { execFileSync } from "node:child_process";
import { deckFromBlank, writeZip, run, para, sp, pic, table, RT, SAM, ROOT, drawIcons } from "./pptx-lib.mjs";
if (!fs.existsSync(path.join(SAM, "pptx-img.png"))) execFileSync("node", [path.join(ROOT, "test/gen/make-pptx-media.mjs")], { stdio: "inherit" });

const W = 16256000, H = 9144000;
const INK = "1E2B25", BODY = "1C1B1A", ACC = "2F6B4F", SOFT = "F4F1EA", LINE = "E0DDD6";
const shadow = `<a:effectLst><a:outerShdw blurRad="152400" dist="50800" dir="5400000" algn="bl" rotWithShape="0"><a:srgbClr val="000000"><a:alpha val="35000"/></a:srgbClr></a:outerShdw></a:effectLst>`;
const T = (t, o = {}) => para(run(t, { sz: o.sz || 1800, b: o.b, color: o.color || BODY }), { algn: o.algn || "l", noBu: true });
const txt = (id, name, x, y, w, h, lines, o = {}) => sp(id, name, x, y, w, h, { paras: (Array.isArray(lines) ? lines : [lines]).map((l) => T(l, o)), ins: 0, anchor: o.anchor });
const card = (id, name, x, y, w, h, fill = "FFFFFF") => sp(id, name, x, y, w, h, { fill, line: LINE, effects: shadow });
const rule = (id, name) => sp(id, name, 762000, 508000, 1524000, 76200, { fill: ACC });
const head = (id, pre, title, sub) => rule(id, pre + "-rule") + txt(id + 1, pre + "-title", 762000, 762000, 14000000, 1016000, title, { sz: 4000, b: true, color: INK }) + (sub ? txt(id + 2, pre + "-subtitle", 762000, 1828800, 14000000, 609600, sub, { sz: 2000, color: "5A5A55" }) : "");
const page = (id, pre, n) => txt(id, pre + "-page", 14986000, 8458200, 762000, 381000, String(n), { sz: 1400, color: "8A8A85", algn: "r" });

// 아이콘 그리기
const tmp = fs.mkdtempSync(path.join(os.tmpdir(), "pxdeck-"));
const ICONS = [["book.png", "square", "2F6B4F"], ["clock.png", "circle", "C9772B"], ["map.png", "triangle", "3D6FA8"], ["star.png", "diamond", "B8860B"], ["chart.png", "bars", "6A4C93"],
  ["kid.png", "circle", "3D6FA8"], ["elder.png", "square", "C9772B"], ["step1.png", "diamond", "2F6B4F"], ["step2.png", "triangle", "2F6B4F"], ["step3.png", "bars", "2F6B4F"]];
drawIcons(tmp, ICONS);
const files = { "ppt/media/cover.png": fs.readFileSync(path.join(SAM, "pptx-img.png")) };
for (const [f] of ICONS) files["ppt/media/" + f] = fs.readFileSync(path.join(tmp, f));
fs.rmSync(tmp, { recursive: true, force: true });
const img = (rid, f) => [rid, RT("image"), "../media/" + f];

const slides = [];
// 1. 표지
slides.push({ notes: "인사하고 발표 주제를 한 문장으로 소개한다.\n시간: 1분.", rels: [img("rId2", "cover.png")], bg: `<a:solidFill><a:srgbClr val="${SOFT}"/></a:solidFill>`, body:
  rule(2, "cover-rule") + txt(3, "cover-kicker", 762000, 1524000, 8000000, 508000, "한장 견본 발표 · Sample Deck", { sz: 2000, b: true, color: ACC }) +
  txt(4, "cover-title", 762000, 2159000, 8500000, 2032000, ["견본마을 작은 도서관", "A Tiny Library for Everyone"], { sz: 4800, b: true, color: INK }) +
  txt(5, "cover-subtitle", 762000, 4445000, 8000000, 1016000, "동네 빈집 한 칸을 책 읽는 곳으로 바꾸는 지어낸 계획입니다.", { sz: 2200, color: "5A5A55" }) +
  sp(6, "cover-divider", 762000, 5715000, 7620000, 12700, { fill: LINE }) +
  ["주민 모임", "책 나눔", "Open Hours"].map((t, i) => sp(7 + i, "cover-pill" + (i + 1), 762000 + i * 2540000, 6096000, 2286000, 558800, { prst: "roundRect", fill: "FFFFFF", line: ACC, anchor: "ctr", paras: [para(run(t, { sz: 1600, color: ACC }), { algn: "ctr", noBu: true })] })).join("") +
  pic(10, "cover-picture", "rId2", 9652000, 1524000, 5842000, 4381500, "언덕과 해를 그린 그림") +
  txt(11, "cover-footer", 762000, 8458200, 8000000, 381000, "한장 Hanjang · 시험용 견본 문서", { sz: 1400, color: "8A8A85" }) + page(12, "cover", 1) });
// 2. 문제 카드 셋(시험이 이름으로 찾는다)
{
  const P = [["book.png", "책을 둘 곳이 없다", ["집집마다 다 읽은 책이 쌓여 있습니다.", "나눌 자리가 마땅치 않습니다."]],
    ["clock.png", "모일 시간이 맞지 않다", ["평일 저녁과 주말 오전에", "모이고 싶은 사람이 갈립니다."]],
    ["map.png", "가까운 도서관이 멀다", ["걸어서 30분 넘게 걸립니다.", "아이와 어르신에게는 더 멉니다."]]];
  let b = head(2, "opportunity", "견본마을이 겪는 세 가지 불편") + txt(4, "opportunity-label", 762000, 2032000, 6000000, 508000, "PROBLEMS · 문제", { sz: 1600, b: true, color: ACC });
  const rel = [];
  P.forEach(([ic, title, body], i) => {
    const x = 762000 + i * 5080000, id = 5 + i * 4;
    rel.push(img("rId" + (2 + i), ic));
    b += card(id, `problem-${i + 1}-card`, x, 2768600, 4572000, 3632200) + pic(id + 1, `problem-${i + 1}-icon`, "rId" + (2 + i), x + 330200, 3124200, 431800, 431800, ic) +
      txt(id + 2, `problem-${i + 1}-title`, x + 330200, 3835400, 3733800, 736600, title, { sz: 2200, b: true, color: INK }) + txt(id + 3, `problem-${i + 1}-body`, x + 330200, 4699000, 3708400, 1270000, body, { sz: 1800 });
  });
  b += sp(17, "opportunity-callout", 762000, 6858000, 14732000, 1143000, { fill: ACC }) + txt(18, "opportunity-callout-text", 1092200, 7099300, 14000000, 660400, "빈집 한 칸이면 세 가지를 한꺼번에 풀 수 있습니다.", { sz: 2200, b: true, color: "FFFFFF" }) + page(19, "opportunity", 2);
  slides.push({ notes: "문제 세 가지를 차례로 짚는다.\n카드마다 한 문장씩만 읽는다.", rels: rel, body: b });
}
// 3. 누구를 위한가(카드 둘)
{
  let b = head(2, "audience", "누구를 위한 곳인가", "Who is it for?");
  [["kid", "kid.png", "어린이와 부모", "방과 후 한 시간, 그림책 읽어 주기"], ["elder", "elder.png", "어르신", "큰 글자 책과 돋보기, 오전 모임"]].forEach(([k, ic, title, body], i) => {
    const x = 762000 + i * 7620000, id = 5 + i * 6;
    b += card(id, `${k}-card`, x, 2794000, 7112000, 4826000) + pic(id + 1, `${k}-icon`, "rId" + (2 + i), x + 406400, 3200400, 609600, 609600, ic) +
      txt(id + 2, `${k}-title`, x + 406400, 4064000, 6000000, 762000, title, { sz: 2800, b: true, color: INK }) + sp(id + 3, `${k}-divider`, x + 406400, 4953000, 1016000, 25400, { fill: ACC }) +
      txt(id + 4, `${k}-body`, x + 406400, 5207000, 6200000, 1524000, [body, "Reading together, close to home."], { sz: 1800 }) + txt(id + 5, `${k}-value`, x + 406400, 6858000, 6200000, 508000, "견본마을 누구나", { sz: 1600, b: true, color: ACC });
  });
  slides.push({ notes: "대상은 둘: 어린이와 어르신.", rels: [img("rId2", "kid.png"), img("rId3", "elder.png")], body: b + page(17, "audience", 3) });
}
// 4. 세 단계
{
  let b = head(2, "steps", "이렇게 만듭니다", "세 단계 · Three steps");
  [["step1.png", "1. 공간 빌리기", "빈집 주인과 한 해 계약"], ["step2.png", "2. 책 모으기", "집집마다 다섯 권씩"], ["step3.png", "3. 문 열기", "주 3회, 자원봉사 당번"]].forEach(([ic, t, d], i) => {
    const x = 762000 + i * 5080000, id = 5 + i * 4;
    b += sp(id, `step${i + 1}-card`, x, 2794000, 4572000, 3810000, { prst: "roundRect", fill: SOFT, line: LINE }) + pic(id + 1, `step${i + 1}-icon`, "rId" + (2 + i), x + 1778000, 3124200, 1016000, 1016000, ic) +
      txt(id + 2, `step${i + 1}-title`, x + 330200, 4445000, 3900000, 635000, t, { sz: 2400, b: true, color: INK, algn: "ctr" }) + txt(id + 3, `step${i + 1}-body`, x + 330200, 5207000, 3900000, 1016000, d, { sz: 1800, algn: "ctr" });
    if (i < 2) b += sp(20 + i, `step-arrow-${i + 1}`, x + 4648200, 4445000, 355600, 508000, { prst: "rightArrow", fill: ACC });
  });
  slides.push({ notes: "단계마다 걸리는 시간을 덧붙인다.", rels: [img("rId2", "step1.png"), img("rId3", "step2.png"), img("rId4", "step3.png")], body: b + page(25, "steps", 4) });
}
// 5. 일정(점과 선) — 시험은 이 장을 건드리지 않고 바이트 그대로인지 본다
{
  let b = head(2, "tier", "한 해 일정", "Timeline") + sp(5, "tier-line", 1270000, 4064000, 13716000, 38100, { fill: LINE });
  [["봄", "공간 계약 · 청소"], ["여름", "책 모으기 잔치"], ["가을", "문 열기 · 첫 모임"], ["겨울", "한 해 돌아보기"]].forEach(([s, d], i) => {
    const x = 762000 + i * 3683000, id = 6 + i * 6;
    b += sp(id, `tier${i + 1}-card`, x, 4572000, 3429000, 2794000, { fill: "FFFFFF", line: LINE }) + sp(id + 1, `tier${i + 1}-dot`, x + 1524000, 3911600, 381000, 381000, { prst: "ellipse", fill: ACC }) +
      txt(id + 2, `tier${i + 1}-num`, x + 254000, 4826000, 2900000, 508000, `0${i + 1}`, { sz: 2000, b: true, color: ACC }) + txt(id + 3, `tier${i + 1}-title`, x + 254000, 5334000, 2900000, 635000, s, { sz: 2600, b: true, color: INK }) +
      txt(id + 4, `tier${i + 1}-copy`, x + 254000, 6000000, 2900000, 762000, d, { sz: 1700 }) + txt(id + 5, `tier${i + 1}-tag`, x + 254000, 2794000, 2900000, 508000, `${i * 3 + 3}월`, { sz: 1600, color: "8A8A85" });
  });
  slides.push({ notes: "계절마다 한 줄씩.", body: b + page(30, "tier", 5) });
}
// 6. 표
slides.push({ notes: "숫자는 모두 지어낸 값이다.", body: head(2, "budget", "필요한 것과 비용(예시)") +
  table(5, "budget-table", 762000, 2286000, [4064000, 3048000, 3048000, 4572000], 762000, [
    [{ t: "항목", b: true }, { t: "수량", b: true }, { t: "금액(원)", b: true }, { t: "비고", b: true }],
    ["책꽂이", "6", "300,000", "중고 · 나눔"], ["탁자와 의자", "4 / 12", "240,000", "Second-hand"], ["전등", "8", "96,000", "LED"], ["합계", "", "636,000", "견본마을 모금"],
  ], { sz: 1800 }) + page(6, "budget", 6) });
// 7. 아이콘 다섯
{
  const L = [["book.png", "책 나눔"], ["clock.png", "여는 시간"], ["map.png", "찾아오는 길"], ["star.png", "추천 책"], ["chart.png", "이용 기록"]];
  let b = head(2, "services", "도서관에서 하는 일", "Services");
  L.forEach(([ic, t], i) => { const x = 762000 + i * 2946400, id = 5 + i * 2; b += pic(id, `svc${i + 1}-icon`, "rId" + (2 + i), x + 711200, 3048000, 1219200, 1219200, ic) + txt(id + 1, `svc${i + 1}-label`, x, 4572000, 2641600, 635000, t, { sz: 2200, b: true, color: INK, algn: "ctr" }); });
  slides.push({ notes: "아이콘마다 한 단어로 설명한다.", rels: L.map(([ic], i) => img("rId" + (2 + i), ic)), body: b + page(16, "services", 7) });
}
// 8. 막대(도형으로 그린 그래프)
{
  const V = [["1월", 12], ["2월", 18], ["3월", 25], ["4월", 31], ["5월", 40]];
  let b = head(2, "usage", "달마다 빌려 간 책(예상)", "Books borrowed per month") + sp(5, "usage-axis", 1524000, 7366000, 12700000, 25400, { fill: "8A8A85" });
  V.forEach(([m, v], i) => { const h = v * 120000, x = 2032000 + i * 2413000, id = 6 + i * 3;
    b += sp(id, `usage-bar${i + 1}`, x, 7366000 - h, 1270000, h, { fill: ACC }) + txt(id + 1, `usage-val${i + 1}`, x, 7366000 - h - 508000, 1270000, 457200, String(v), { sz: 1800, b: true, algn: "ctr", color: INK }) + txt(id + 2, `usage-month${i + 1}`, x, 7493000, 1270000, 457200, m, { sz: 1600, algn: "ctr" }); });
  slides.push({ notes: "그래프는 도형으로 그렸다(차트 개체 아님).", body: b + page(22, "usage", 8) });
}
// 9. 인용
slides.push({ notes: "인용은 지어낸 주민의 말이다.", bg: `<a:solidFill><a:srgbClr val="${ACC}"/></a:solidFill>`, body:
  txt(2, "quote-mark", 1524000, 1524000, 2000000, 1524000, "“", { sz: 12000, b: true, color: "FFFFFF" }) +
  txt(3, "quote-text", 1524000, 3048000, 13208000, 2540000, ["책 한 권을 두고 가면, 이웃 한 명을 얻습니다.", "Leave a book, meet a neighbour."], { sz: 3600, b: true, color: "FFFFFF" }) +
  txt(4, "quote-who", 1524000, 6096000, 13208000, 635000, "— 견본마을 주민 모임", { sz: 2200, color: "E8F0EA" }) + page(5, "quote", 9) });
// 10. 함께할 일
{
  let b = head(2, "ask", "함께해 주세요", "How you can help");
  ["책 다섯 권 가져오기", "한 달에 한 번 당번 서기", "이웃에게 알리기 · Tell a friend"].forEach((t, i) => { b += sp(5 + i * 2, `ask-check${i + 1}`, 1270000, 2794000 + i * 1270000, 508000, 508000, { prst: "ellipse", fill: ACC }) + txt(6 + i * 2, `ask-item${i + 1}`, 2032000, 2794000 + i * 1270000, 12000000, 635000, t, { sz: 2600, color: INK }); });
  slides.push({ notes: "마지막 부탁 세 가지.", body: b + page(12, "ask", 10) });
}
// 11. 마무리
slides.push({ notes: "질문을 받는다.", bg: `<a:solidFill><a:srgbClr val="${SOFT}"/></a:solidFill>`, body:
  txt(2, "end-title", 762000, 3048000, 14732000, 1524000, "고맙습니다 · Thank you", { sz: 6000, b: true, color: INK, algn: "ctr" }) +
  txt(3, "end-sub", 762000, 4826000, 14732000, 762000, "견본마을 작은 도서관 준비 모임", { sz: 2400, color: "5A5A55", algn: "ctr" }) + page(4, "end", 11) });

const zip = await deckFromBlank({ slides, files, defaults: { png: "image/png" }, size: [W, H], title: "한장 견본 발표 — 견본마을 작은 도서관" });
await writeZip(zip, "t.pptx");
