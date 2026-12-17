// 한글(hwp·hwpx) 시험 표본을 처음부터 만든다 — node test/gen/make-hwp-samples.mjs
//   빈 틀(ext/media/templates/blank.hwp·hwpx)을 편집기(Playwright)로 열고 rhwp 문서 API 로 글·표·그림·각주·머리말을 넣은 뒤
//   exportHwp()/exportHwpx() 로 내보낸다. 내용은 모두 지어낸 것(가상의 마을·도서관)이다.
//   만드는 파일(test/samples/):
//     t.hwpx         — 짧은 견본(한 쪽): 안내 글 · 제목 · 칸 합친 표 · 그린 그림 1개
//     t.hwp          — 긴 견본(여러 쪽): 장 제목 · 문단 · 칸 합친 표 여러 개 · 그린 그림 1개 · 각주
//     zz-ax.hwp      — 더 긴 문서(굴리기·쪽 다시 나누기 시험): 머리말 · 쪽 번호 · 각주 · 표
//     hwp-chart.hwpx — 빈 hwpx 에 OOXML 차트(Chart/chart1.xml) 하나를 손으로 넣은 것
import { open, stop } from "../lib.mjs";
import fs from "node:fs"; import path from "node:path"; import zlib from "node:zlib"; import { fileURLToPath } from "node:url";
import { createRequire } from "node:module";
const require = createRequire(import.meta.url);
const JSZip = require("../../build/node_modules/jszip");
const HERE = path.dirname(fileURLToPath(import.meta.url));
const SAMPLES = path.join(HERE, "..", "samples"), TPL = path.join(HERE, "..", "..", "ext", "media", "templates");

// ---- 그림: 픽셀 함수 → PNG(RGB) ----
function png(w, h, px) {
  const raw = Buffer.alloc((w * 3 + 1) * h);
  for (let y = 0; y < h; y++) { raw[y * (w * 3 + 1)] = 0; for (let x = 0; x < w; x++) { const [r, g, b] = px(x, y); const o = y * (w * 3 + 1) + 1 + x * 3; raw[o] = r; raw[o + 1] = g; raw[o + 2] = b; } }
  const T = []; for (let n = 0; n < 256; n++) { let c = n; for (let k = 0; k < 8; k++) c = c & 1 ? 0xedb88320 ^ (c >>> 1) : c >>> 1; T[n] = c >>> 0; }
  const crc = (b) => { let c = 0xffffffff; for (const x of b) c = T[(c ^ x) & 0xff] ^ (c >>> 8); return (c ^ 0xffffffff) >>> 0; };
  const ch = (t, d) => { const l = Buffer.alloc(4); l.writeUInt32BE(d.length); const td = Buffer.concat([Buffer.from(t), d]); const c = Buffer.alloc(4); c.writeUInt32BE(crc(td)); return Buffer.concat([l, td, c]); };
  const ih = Buffer.alloc(13); ih.writeUInt32BE(w, 0); ih.writeUInt32BE(h, 4); ih[8] = 8; ih[9] = 2;
  return Buffer.concat([Buffer.from([0x89, 0x50, 0x4e, 0x47, 0x0d, 0x0a, 0x1a, 0x0a]), ch("IHDR", ih), ch("IDAT", zlib.deflateSync(raw, { level: 9 })), ch("IEND", Buffer.alloc(0))]);
}
// 텃밭 배치도: 베이지 바탕 · 3×4 초록 구획(갈색 테두리) · 파란 물통 · 가운데 길
const gardenPng = () => png(240, 150, (x, y) => {
  if ((x - 205) ** 2 + (y - 120) ** 2 < 15 ** 2) return [60, 120, 200];
  if (y >= 70 && y < 80) return [200, 190, 160];
  const gx = (x - 12) % 46, gy = y < 70 ? (y - 10) % 60 : (y - 88) % 60, row = y < 70 ? y >= 10 && y < 62 : y >= 88 && y < 140;
  if (x >= 12 && x < 12 + 46 * 4 - 6 && row && gx < 40) {
    if (gx < 2 || gx >= 38 || gy < 2 || gy >= 50) return [120, 80, 40];
    return (gx + gy) % 9 < 2 ? [90, 160, 80] : [120, 190, 100];
  }
  return [245, 238, 220];
});
// 월별 방문 막대: 흰 바탕 · 축 · 막대 12개(높이는 사인 모양)
const barsPng = () => png(260, 140, (x, y) => {
  if (x === 20 && y < 125) return [60, 60, 60];
  if (y === 125 && x >= 20) return [60, 60, 60];
  const i = Math.floor((x - 26) / 19), dx = (x - 26) % 19;
  if (i >= 0 && i < 12 && dx < 13) { const hgt = 40 + Math.round(60 * (0.5 + 0.5 * Math.sin(i / 1.9))); if (y < 125 && y >= 125 - hgt) return i % 2 ? [237, 125, 49] : [68, 114, 196]; }
  return [255, 255, 255];
});

// ---- 지어낸 글 ----
const NOTE = "이 문서는 한장 편집기 시험을 위해 지어낸 견본입니다. 실제 기관이나 사람과는 관계가 없습니다.";
const LIB = {
  intro: [
    "한빛마을 작은도서관은 주민이 함께 꾸려 가는 동네 도서관입니다. 올해는 문을 연 지 다섯 해째 되는 해로, 책을 빌려 가는 사람보다 머물다 가는 사람이 더 많아졌습니다.",
    "이 보고서는 한 해 동안의 이용 현황과 프로그램, 자료 구입, 시설 관리, 자원봉사 활동을 정리하고 다음 해 계획을 적은 것입니다. 숫자는 모두 예시로 만든 값입니다.",
  ],
  use: [
    "올해 도서관을 찾은 사람은 모두 만 이천여 명으로 지난해보다 조금 늘었습니다. 방학이 있는 여름과 겨울에 어린이 방문이 많았고, 봄과 가을에는 어르신 독서 모임이 자리를 채웠습니다.",
    "대출 권수는 방문자 수만큼 늘지는 않았습니다. 열람실에서 읽고 돌아가는 사람이 많아진 까닭으로 보이며, 신간 진열대 앞이 가장 붐볐습니다.",
    "새로 회원이 된 사람은 삼백여 명이며, 그 가운데 절반 가까이가 초등학생과 그 보호자였습니다. 회원 카드는 종이 대신 휴대전화 번호로 바꾸어 발급 시간을 줄였습니다.",
  ],
  prog: [
    "그림책 읽어 주기, 동네 어르신 이야기 모임, 청소년 글쓰기 교실을 꾸준히 열었습니다. 프로그램마다 자원봉사자 두세 명이 함께 준비하고 정리했습니다.",
    "글쓰기 교실에서는 참여한 학생들이 쓴 짧은 글을 모아 얇은 문집을 엮었습니다. 문집은 열람실 한쪽에 두어 누구나 읽을 수 있게 했습니다.",
    "여름에는 마당에 그늘막을 치고 책 소풍을 열었습니다. 비가 온 날에는 열람실로 옮겨 진행했으며, 참여자들의 만족도가 높았습니다.",
  ],
  books: [
    "자료 구입은 주민 희망 도서를 먼저 반영하고, 남은 예산으로 분야별 균형을 맞추었습니다. 그림책과 과학 읽을거리의 요청이 특히 많았습니다.",
    "낡거나 찢어진 책은 고쳐 쓸 수 있는 것과 버릴 것을 나누어 정리했습니다. 버리는 책 가운데 상태가 괜찮은 것은 책 나눔 행사에서 주민에게 드렸습니다.",
  ],
  fac: [
    "열람실 조명을 밝은 것으로 바꾸고 낮은 책장 모서리에 덮개를 씌웠습니다. 어린이 공간의 바닥 매트도 새로 깔았습니다.",
    "난방기와 냉방기는 계절이 바뀔 때마다 점검했고, 소화기와 비상등은 매달 확인했습니다. 큰 고장 없이 한 해를 보냈습니다.",
  ],
  vol: [
    "자원봉사자는 모두 스물네 명으로, 책 정리와 대출 안내, 프로그램 진행을 나누어 맡았습니다. 한 달에 한 번 모여 일정을 맞추고 어려운 점을 나누었습니다.",
    "올해 처음으로 청소년 봉사자가 함께했습니다. 학생들은 주로 그림책 정리와 어린이 프로그램 보조를 맡아 큰 힘이 되었습니다.",
  ],
  plan: [
    "다음 해에는 저녁 시간 운영을 한 시간 늘리고, 직장인을 위한 주말 독서 모임을 새로 열 계획입니다. 큰 글자 책도 더 들여 어르신 이용을 돕겠습니다.",
    "도서관 마당에 작은 책 상자를 두어 문이 닫힌 시간에도 책을 바꾸어 볼 수 있게 하려 합니다. 필요한 비용은 주민 모임에서 함께 의논하겠습니다.",
  ],
  end: [
    "한 해 동안 도서관을 아끼고 찾아 준 모든 이웃에게 고마운 마음을 전합니다. 다음 해에도 편하게 들러 쉬어 가는 곳이 되도록 힘쓰겠습니다.",
  ],
};
const FEST = [
  "마을 축제 준비 모임은 봄부터 한 달에 두 번씩 열렸습니다. 모임에서는 장소와 날짜, 먹거리와 공연 순서를 하나씩 정했습니다.",
  "축제 장소는 마을 회관 앞 공터로 정했습니다. 비가 올 때를 대비해 천막 여덟 동을 빌리기로 하고, 전기는 회관에서 끌어 쓰기로 했습니다.",
  "먹거리 장터에는 주민 모임 일곱 곳이 참여하기로 했습니다. 일회용품을 줄이려고 그릇과 수저를 빌려 주고 돌려받는 방식을 쓰기로 했습니다.",
  "공연은 어린이 합창, 어르신 풍물, 청소년 밴드 순서로 꾸렸습니다. 공연 사이에는 마을 사진 이야기와 작은 퀴즈를 넣어 쉬는 시간을 두었습니다.",
  "안전 담당은 길 안내와 응급 상황 대응을 맡았습니다. 구급상자 두 개와 휠체어 한 대를 회관 입구에 두고, 쉬는 자리도 따로 마련했습니다.",
  "준비 비용은 주민 회비와 작은 후원으로 마련했습니다. 쓴 돈은 날짜별로 장부에 적고, 축제가 끝난 뒤 모두에게 알리기로 했습니다.",
  "홍보는 회관 게시판과 마을 소식지, 동네 가게 창문에 붙인 알림으로 했습니다. 알림 그림은 어린이 미술 모임이 그려 주었습니다.",
  "축제 당일 아침에는 자원봉사자들이 일찍 모여 천막을 세우고 자리를 나누었습니다. 점심 무렵부터 사람들이 모여들어 장터가 금세 붐볐습니다.",
  "저녁에는 모두 함께 공터를 치우고 빌린 물건을 돌려주었습니다. 남은 음식은 나누어 가져가고, 쓰레기는 종류별로 모아 내놓았습니다.",
  "다음 모임에서는 잘된 점과 아쉬운 점을 적어 다음 해 준비에 쓰기로 했습니다. 특히 그늘이 부족했다는 의견이 많아 천막을 더 빌리기로 했습니다.",
];
const para = (text, kind = "body") => ({ t: "p", text, kind });
const table = (rows, merges = [], opt = {}) => ({ t: "table", rows, merges, ...opt });

// 첫 문단(시험이 글을 넣는 「본문 문단」)은 원래 표본처럼 한 줄짜리 짧은 글로 둔다
const SPEC_HWPX = [
  para("한장 견본 문서 · 시험용"),
  para("푸른마을 공동 텃밭 운영 안내", "title"),
  para(NOTE),
  para("1. 운영 개요", "head"),
  para("푸른마을 공동 텃밭은 주민 누구나 신청해 한 구획씩 가꿀 수 있는 작은 밭입니다. 봄에는 상추와 감자를, 가을에는 배추와 무를 심습니다."),
  para("물 주기와 잡초 뽑기는 구획을 맡은 사람이 하고, 공용 도구는 창고에서 빌려 씁니다. 거둔 채소 가운데 일부는 마을 경로당에 나눕니다."),
  para("2. 일정과 담당", "head"),
  table([["시기", "할 일", "담당", "비고"], ["3월", "밭 갈기 · 퇴비 넣기", "운영 모임", "주말 오전"], ["4월", "모종 심기", "구획 주인", ""], ["6월", "첫 수확 · 나눔", "모두 함께", "경로당 전달"]], [[1, 3, 2, 3]]),
  para("3. 텃밭 배치도", "head"),
  { t: "pic", png: "garden", mm: 70 },
  para("배치도의 파란 원은 빗물을 모으는 물통입니다. 가운데 길은 손수레가 다닐 수 있도록 넓게 비워 둡니다."),
];
const SPEC_HWP = [
  para("한장 견본 문서 · 시험용"),
  para("한빛마을 작은도서관 한 해 운영 보고(견본)", "title"),
  para(NOTE),
  para("1. 머리말", "head"), ...LIB.intro.map((x) => para(x)),
  para("2. 이용 현황", "head"), para(LIB.use[0]), { t: "fn", text: "방문자 수는 출입문 계수기로 센 값을 반올림한 것입니다." },
  table([["구분", "이용 지표", "", ""], ["", "방문자", "대출 권수", "신규 회원"], ["1분기", "2,600", "1,850", "70"], ["2분기", "2,900", "2,010", "65"], ["3분기", "3,400", "2,240", "95"], ["4분기", "3,100", "2,050", "80"], ["합계", "12,000", "8,150", "310"]], [[0, 1, 0, 3], [0, 0, 1, 0]]),
  para(LIB.use[1]), { t: "pic", png: "bars", mm: 80 }, para("그림 1. 달마다 찾은 사람 수(예시)", "caption"), para(LIB.use[2]),
  para("3. 프로그램 운영", "head"), para(LIB.prog[0]),
  table([["프로그램", "대상", "횟수", "참여 인원"], ["그림책 읽어 주기", "어린이", "48", "620"], ["책 소풍", "어린이", "4", "210"], ["이야기 모임", "어르신", "24", "290"], ["글쓰기 교실", "청소년", "20", "160"]], [[1, 1, 2, 1]]),
  para(LIB.prog[1]), para(LIB.prog[2]),
  para("4. 자료 구입", "head"), para(LIB.books[0]),
  table([["분야", "권수", "비율"], ["그림책", "420", "35%"], ["어린이 읽을거리", "300", "25%"], ["문학", "240", "20%"], ["과학 · 생활", "180", "15%"], ["기타", "60", "5%"]]),
  para(LIB.books[1]),
  para("5. 시설 관리", "head"), para(LIB.fac[0]),
  table([["항목", "점검 주기", "올해 상태", "다음 할 일"], ["조명", "분기", "교체 끝", "-"], ["냉난방기", "계절", "좋음", "필터 청소"], ["소화기 · 비상등", "매달", "좋음", "-"], ["어린이 공간", "매달", "매트 교체", "책장 덮개 추가"]]),
  para(LIB.fac[1]),
  para("6. 자원봉사", "head"), para(LIB.vol[0]),
  table([["맡은 일", "인원", "주로 하는 때"], ["책 정리", "8", "평일 오후"], ["대출 안내", "7", "주말"], ["프로그램 진행", "6", "주말"], ["청소년 보조", "3", "방학"]]),
  para(LIB.vol[1]),
  para("7. 다음 해 계획", "head"), para(LIB.plan[0]),
  table([["계획", "시기", "필요한 것"], ["저녁 운영 한 시간 늘리기", "3월부터", "봉사자 두 명 더"], ["주말 독서 모임", "4월부터", "모임 공간"], ["큰 글자 책 들이기", "상반기", "도서 구입비"], ["마당 책 상자", "하반기", "상자 · 비가림"]], [[3, 1, 4, 1]]),
  para(LIB.plan[1]),
  para("8. 맺음말", "head"), ...LIB.end.map((x) => para(x)),
];
const SPEC_LONG = [para("한장 견본 문서 · 시험용"), para("가람마을 가을 축제 준비 기록(견본)", "title"), para(NOTE)];
for (let k = 0; k < 14; k++) {
  SPEC_LONG.push(para(`${k + 1}. ${["첫 모임", "장소 정하기", "먹거리 장터", "공연 순서", "안전 계획", "비용 마련", "홍보", "물품 빌리기", "자원봉사 나누기", "전날 점검", "축제 당일", "정리", "돌아보기", "다음 해를 위해"][k]}`, "head"));
  for (let j = 0; j < 4; j++) SPEC_LONG.push(para(FEST[(k + j) % FEST.length] + " " + FEST[(k + j + 3) % FEST.length]));
  if (k % 4 === 2) SPEC_LONG.push(table([["항목", "맡은 사람", "끝낸 날"], ["천막", "준비 모임", `${k + 1}일`], ["전기", "회관", `${k + 2}일`], ["안내판", "미술 모임", `${k + 3}일`]], [[1, 1, 2, 1]]));
}

// ---- 편집기 안에서 만들기 ----
async function build(template, spec, opt = {}) {
  const t = await open("../../ext/media/templates/" + template); await t.page.waitForTimeout(300);
  const pngs = { garden: [...gardenPng()], bars: [...barsPng()] };
  const r = await t.page.evaluate(async ([spec, pngs, opt]) => {
    const S = window.__fraxgenState(), d = S.doc, J = (x) => (typeof x === "string" ? JSON.parse(x) : x);
    const busy = () => new Set(J(d.getObjects()).map((o) => o.para));
    let first = true;
    // 끝에 글 문단 하나: 첫 빈 문단은 그대로 쓰고, 아니면 마지막 문단을 끝에서 나눈다
    const nextPara = () => {
      let p = d.getParagraphCount(0) - 1;
      if (first) { first = false; return p; }
      if (d.getParagraphLength(0, p) === 0 && !busy().has(p)) return p;
      return J(d.splitParagraph(0, p, d.getParagraphLength(0, p))).paraIdx;
    };
    const CH = { body: { fontSize: 1000, bold: false, italic: false }, title: { fontSize: 1600, bold: true, italic: false }, head: { fontSize: 1200, bold: true, italic: false }, caption: { fontSize: 900, bold: false, italic: true } };
    // 장 제목에 문단 위 간격(spacingBefore)을 주면 표와 섞인 긴 문서에서 엔진이 만든 배치(6쪽)와
    // 저장 후 다시 연 배치(7쪽)가 달라진다(rhwp 한계) — 그래서 간격 없이 굵은 12pt 로만 둔다.
    const PA = { body: { alignment: "justify" }, title: { alignment: "center", spacingAfter: 800 }, head: { alignment: "left" }, caption: { alignment: "center" } };
    let lastText = -1; const notes = [], pics = [];
    for (const b of spec) {
      if (b.t === "p") {
        const p = nextPara(); d.insertText(0, p, 0, b.text);
        d.applyCharFormat(0, p, 0, b.text.length, JSON.stringify(CH[b.kind]));
        if (b.kind !== "body" || p > 0) d.applyParaFormat(0, p, JSON.stringify(PA[b.kind]));
        lastText = p;
      } else if (b.t === "fn") {
        // 바로 앞 글 문단 끝에 각주 — 뒤 문단을 나눌 때 각주가 딸려 가지 않게 다 만든 뒤 넣는다
        notes.push([lastText, d.getParagraphLength(0, lastText), b.text]);
      } else if (b.t === "table") {
        const p = nextPara(), R = b.rows.length, C = b.rows[0].length;
        const tb = J(d.createTableEx(JSON.stringify({ sectionIdx: 0, paraIdx: p, charOffset: 0, rowCount: R, colCount: C, treatAsChar: false })));
        const base = { controlIndex: tb.controlIdx, cellIndex: 0, cellParaIndex: 0 }, pj = JSON.stringify([base]);
        for (const [r1, c1, r2, c2] of b.merges) d.mergeTableCellsByPath(0, tb.paraIdx, pj, r1, c1, r2, c2);
        const n = J(d.getTableDimensionsByPath(0, tb.paraIdx, pj)).cellCount;
        for (let i = 0; i < n; i++) {
          const cp = JSON.stringify([{ ...base, cellIndex: i }]), c = J(d.getCellInfoByPath(0, tb.paraIdx, cp)), txt = b.rows[c.row][c.col];
          if (txt) {
            d.insertTextInCellByPath(0, tb.paraIdx, cp, 0, txt);
            if (c.row === 0 || c.col === 0) d.applyCharFormatInCellByPath(0, tb.paraIdx, cp, 0, txt.length, JSON.stringify({ bold: true }));
          }
          if (c.row === 0) d.setCellPropertiesByPath(0, tb.paraIdx, pj, i, JSON.stringify({ fillType: "solid", fillColor: "#dce6f2" }));
        }
      } else if (b.t === "pic") {
        // 자리 글자(@) 문단을 만들어 두고, 다 만든 뒤 그 자리를 그림으로 바꾼다(뒤 글이 그림 문단에 붙지 않게)
        const p = nextPara(); d.insertText(0, p, 0, "@"); d.applyParaFormat(0, p, JSON.stringify({ alignment: "center" }));
        pics.push([p, b]);
      }
    }
    for (const [p, b] of pics) {
      const bytes = new Uint8Array(pngs[b.png]);
      const bmp = await createImageBitmap(new Blob([bytes], { type: "image/png" }));
      const w = Math.round(b.mm * 7200 / 25.4), h = Math.round(w * bmp.height / bmp.width);
      d.deleteText(0, p, 0, 1);
      const pr = J(d.insertPictureEx(JSON.stringify({ sectionIdx: 0, paraIdx: p, charOffset: 0, width: w, height: h, naturalWidthPx: bmp.width, naturalHeightPx: bmp.height, extension: "png", description: b.png === "garden" ? "텃밭 배치도" : "월별 방문 막대" }), bytes));
      d.setPictureProperties(0, pr.paraIdx, pr.controlIdx, JSON.stringify({ treatAsChar: true }));   // 글자처럼(가운데 맞춘 문단 안)
    }
    for (const [p, off, text] of notes.reverse()) { const f = J(d.insertFootnote(0, p, off)); d.insertTextInFootnote(0, f.paraIdx ?? p, f.controlIdx, 0, 2, text); }
    if (opt.header) { d.createHeaderFooter(0, true, 0); d.insertTextInHeaderFooter(0, true, 0, 0, 0, opt.header); }
    if (opt.pageNumber) d.setPageNumberPosition(0, 5, 0, true);
    // 문서 요약: 빈 틀에 실린 남의 지은이·날짜를 견본 값으로 바꾼다
    d.setDocumentSummary(JSON.stringify({ title: opt.title || "", subject: "", author: "한장 견본", date: "", keywords: "", comments: "", lastSavedBy: "한장 견본", createdAt: "2026-01-01T00:00:00Z", lastSavedAt: "2026-01-01T00:00:00Z" }));
    const out = { pages: d.pageCount(), paras: d.getParagraphCount(0), objs: J(d.getObjects()).map((o) => o.kind).join(",") };
    out.bytes = Array.from(opt.ext === "hwpx" ? d.exportHwpx() : d.exportHwp());
    return out;
  }, [spec, pngs, opt]);
  if (t.errors.length) throw new Error("편집기 오류: " + t.errors.join(" | "));
  await t.close();
  return r;
}
// 저장한 파일을 한 번 더 열고 내보내 안정된 꼴로(다시 열어도 같은 배치)
async function settle(name, bytes) {
  const tmp = "_gen_" + name; fs.writeFileSync(path.join(SAMPLES, tmp), bytes);
  try {
    const t = await open(tmp); await t.page.waitForTimeout(300);
    const r = await t.page.evaluate((x) => { const d = window.__fraxgenState().doc; return { pages: d.pageCount(), bytes: Array.from(x ? d.exportHwpx() : d.exportHwp()) }; }, name.endsWith("x"));
    if (t.errors.length) throw new Error("다시 열기 오류: " + t.errors.join(" | "));
    await t.close(); return r;
  } finally { fs.unlinkSync(path.join(SAMPLES, tmp)); }
}

// ---- 차트 hwpx: 빈 hwpx 의 첫 문단에 hp:chart + Chart/chart1.xml ----
async function chartHwpx() {
  const zip = await JSZip.loadAsync(fs.readFileSync(path.join(TPL, "blank.hwpx")));
  const ser = (i, name, color, vals) => `<c:ser><c:idx val="${i}"/><c:order val="${i}"/><c:tx><c:strRef><c:f>Sheet1!$${"BC"[i]}$1</c:f><c:strCache><c:ptCount val="1"/><c:pt idx="0"><c:v>${name}</c:v></c:pt></c:strCache></c:strRef></c:tx><c:spPr><a:solidFill><a:srgbClr val="${color}"/></a:solidFill></c:spPr><c:cat><c:strRef><c:f>Sheet1!$A$2:$A$4</c:f><c:strCache><c:ptCount val="3"/>${["1분기", "2분기", "3분기"].map((c, k) => `<c:pt idx="${k}"><c:v>${c}</c:v></c:pt>`).join("")}</c:strCache></c:strRef></c:cat><c:val><c:numRef><c:f>Sheet1!$${"BC"[i]}$2:$${"BC"[i]}$4</c:f><c:numCache><c:formatCode>General</c:formatCode><c:ptCount val="3"/>${vals.map((v, k) => `<c:pt idx="${k}"><c:v>${v}</c:v></c:pt>`).join("")}</c:numCache></c:numRef></c:val></c:ser>`;
  const chart = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><c:chartSpace xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><c:chart><c:title><c:tx><c:rich><a:bodyPr/><a:p><a:r><a:t>분기별 텃밭 수확(상자)</a:t></a:r></a:p></c:rich></c:tx><c:overlay val="0"/></c:title><c:plotArea><c:layout/><c:barChart><c:barDir val="col"/><c:grouping val="clustered"/><c:varyColors val="0"/>${ser(0, "올해", "4472C4", [10, 20, 15])}${ser(1, "작년", "ED7D31", [8, 12, 18])}<c:axId val="1"/><c:axId val="2"/></c:barChart><c:catAx><c:axId val="1"/><c:scaling><c:orientation val="minMax"/></c:scaling><c:delete val="0"/><c:axPos val="b"/><c:crossAx val="2"/></c:catAx><c:valAx><c:axId val="2"/><c:scaling><c:orientation val="minMax"/></c:scaling><c:delete val="0"/><c:axPos val="l"/><c:crossAx val="1"/></c:valAx></c:plotArea><c:legend><c:legendPos val="r"/></c:legend><c:plotVisOnly val="1"/></c:chart></c:chartSpace>`;
  const CH = `<hp:run charPrIDRef="0"><hp:chart id="1" zOrder="0" numberingType="PICTURE" textWrap="TOP_AND_BOTTOM" textFlow="BOTH_SIDES" lock="0" dropcapstyle="None" chartIDRef="Chart/chart1.xml"><hp:sz width="30000" widthRelTo="ABSOLUTE" height="18000" heightRelTo="ABSOLUTE" protect="0"/><hp:pos treatAsChar="1" affectLSpacing="0" flowWithText="1" allowOverlap="0" holdAnchorAndSO="0" vertRelTo="PARA" horzRelTo="PARA" vertAlign="TOP" horzAlign="LEFT" vertOffset="0" horzOffset="0"/><hp:outMargin left="0" right="0" top="0" bottom="0"/></hp:chart><hp:t></hp:t></hp:run>`;
  let sec = await zip.file("Contents/section0.xml").async("string");
  // 첫 문단(구역 정의가 든 문단)의 첫 run 뒤에 차트 run 을 넣고, 빈 글 run 은 뺀다
  const p0 = sec.indexOf("<hp:p "), runEnd = sec.indexOf("</hp:run>", p0) + "</hp:run>".length;
  let rest = sec.slice(runEnd);
  rest = rest.replace(/^<hp:run charPrIDRef="\d+"><hp:t\s*\/><\/hp:run>|^<hp:run charPrIDRef="\d+"><hp:t><\/hp:t><\/hp:run>/, "");
  sec = sec.slice(0, runEnd) + CH + rest;
  let hpf = await zip.file("Contents/content.hpf").async("string");
  hpf = hpf.replace(/(<opf:item id="section0"[^>]*\/>)/, `$1<opf:item id="chart1" href="Chart/chart1.xml" media-type="application/xml"/>`);
  // 날짜를 고정해 다시 만들어도 같은 바이트가 나오게
  const date = new Date(Date.UTC(2026, 0, 1)), z2 = new JSZip(); z2.file("mimetype", "application/hwp+zip", { compression: "STORE", date });
  for (const n of Object.keys(zip.files)) {
    if (n === "mimetype" || zip.files[n].dir) continue;
    const data = n === "Contents/section0.xml" ? sec : n === "Contents/content.hpf" ? hpf : await zip.file(n).async("uint8array");
    z2.file(n, data, { date, createFolders: false });
    if (n === "Contents/section0.xml") z2.file("Chart/chart1.xml", chart, { date, createFolders: false });
  }
  return z2.generateAsync({ type: "nodebuffer", compression: "DEFLATE" });
}

// rhwp 빈 틀(blank.hwp)의 DocOptions/_LinkDoc 에는 rhwp 쪽 개발자 PC 의 임시 경로(C:\Users\<이름>\…)가 들어 있다.
// 무압축 스트림이라 파일 바이트에서 같은 길이의 다른 이름으로 바꿔 쓴다(구조·길이 그대로).
function scrubHwp(name, buf) {
  if (!name.endsWith(".hwp")) return buf;
  const from = Buffer.from("\\Users\\cabso\\", "utf16le"), to = Buffer.from("\\Users\\hanja\\", "utf16le");
  for (let i = buf.indexOf(from); i >= 0; i = buf.indexOf(from, i + 1)) to.copy(buf, i);
  if (buf.indexOf(Buffer.from("cabso", "utf16le")) >= 0) console.warn(`  ! ${name}: _LinkDoc 경로를 다 못 바꿈`);
  return buf;
}
const jobs = [
  ["t.hwpx", "blank.hwpx", SPEC_HWPX, { ext: "hwpx", title: "푸른마을 공동 텃밭 운영 안내(견본)" }],
  ["t.hwp", "blank.hwp", SPEC_HWP, { ext: "hwp", title: "한빛마을 작은도서관 한 해 운영 보고(견본)" }],
  ["zz-ax.hwp", "blank.hwp", SPEC_LONG, { ext: "hwp", title: "가람마을 가을 축제 준비 기록(견본)", header: "가람마을 가을 축제 준비 기록 · 견본", pageNumber: true }],
];
const only = process.argv[2] ? process.argv[2].split(",") : null;
for (const [name, tpl, spec, opt] of jobs) {
  if (only && !only.includes(name)) continue;
  const r = await build(tpl, spec, opt);
  // 열기 → 내보내기를 쪽 수가 더 바뀌지 않을 때까지(최대 4번) 되풀이
  let s = await settle(name, Buffer.from(r.bytes));
  for (let k = 0; k < 4; k++) { const s2 = await settle(name, Buffer.from(s.bytes)); const same = s2.pages === s.pages; s = s2; if (same) break; }
  fs.writeFileSync(path.join(SAMPLES, name), scrubHwp(name, Buffer.from(s.bytes)));
  console.log(`${name}: ${r.pages}쪽(다시 열어 ${s.pages}쪽) · 문단 ${r.paras} · 개체 ${r.objs} · ${s.bytes.length}B`);
}
if (!only || only.includes("hwp-chart.hwpx")) {
  const b = await chartHwpx(); fs.writeFileSync(path.join(SAMPLES, "hwp-chart.hwpx"), b);
  console.log(`hwp-chart.hwpx: ${b.length}B`);
}
stop();
