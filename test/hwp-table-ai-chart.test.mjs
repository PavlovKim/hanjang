// 표를 고르고 AI로 만들기 → 결과가 표 칸에 들어감(표 밖 글 아님) · 줄 늘림 · 되돌리기 한 번 / 표 안에서 차트 → 표 값으로 미리 채움 · 표 아래에 넣음 (node test/hwp-table-ai-chart.test.mjs)
import { open, ok, finish, D, DJ, clickAt, bodyPara, cellClick, reopen } from "./hwp-help.mjs";

const tables = (t) => D(t, "return JSON.parse(doc.getObjects()).filter(o=>o.kind==='table').length");
const paraCount = (t) => D(t, "return doc.getParagraphCount(0)");
const dims = (t, ppi, ci) => DJ(t, "return doc.getTableDimensionsByPath(0,arg[0],JSON.stringify([{controlIndex:arg[1],cellIndex:0,cellParaIndex:0}]))", [ppi, ci]);
// 바깥 표 [줄,칸] 글
const cell = (t, ppi, ci, row, col) => D(t, `
  const base={controlIndex:arg[1],cellIndex:0,cellParaIndex:0};
  const n=JSON.parse(doc.getTableDimensionsByPath(0,arg[0],JSON.stringify([base]))).cellCount;
  for(let i=0;i<n;i++){const p=JSON.stringify([{...base,cellIndex:i}]);const c=JSON.parse(doc.getCellInfoByPath(0,arg[0],p));
    if(c.row===arg[2]&&c.col===arg[3])return doc.getTextInCellByPath(0,arg[0],p,0,doc.getCellParagraphLengthByPath(0,arg[0],p));}
  return null`, [ppi, ci, row, col]);
const grid = async (t, ppi, ci) => { const d = await dims(t, ppi, ci), g = []; for (let r = 0; r < d.rowCount; r++) { const l = []; for (let c = 0; c < d.colCount; c++) l.push(await cell(t, ppi, ci, r, c)); g.push(l); } return g; };
const cellIdx = (t, ppi, ci, row, col) => D(t, `
  const base={controlIndex:arg[1],cellIndex:0,cellParaIndex:0};
  const n=JSON.parse(doc.getTableDimensionsByPath(0,arg[0],JSON.stringify([base]))).cellCount;
  for(let i=0;i<n;i++){const c=JSON.parse(doc.getCellInfoByPath(0,arg[0],JSON.stringify([{...base,cellIndex:i}])));if(c.row===arg[2]&&c.col===arg[3])return i;}return -1`, [ppi, ci, row, col]);
const put = (t, ppi, ci, i, text) => D(t, "doc.insertTextInCellByPath(0,arg[0],JSON.stringify([{controlIndex:arg[1],cellIndex:arg[2],cellParaIndex:0}]),0,arg[3])", [ppi, ci, i, text]);
const goCell = (t, ppi, ci, i, off = 0) => D(t, "T.pos={sec:0,ppi:arg[0],path:[{controlIndex:arg[1],cellIndex:arg[2],cellParaIndex:0}],off:arg[3]}", [ppi, ci, i, off]);
// 가짜 AI(확장 대신 답함) — hwp-ai.test.mjs 와 같은 방식, 바깥 요청 없음
const fakeAi = (t, answer) => t.page.evaluate((answer) => {
  window.__aiAnswer = answer;
  if (window.__aiFake) return;
  window.__aiFake = true;
  const prev = window.__onMsg;
  window.__onMsg = (m) => {
    if (prev) try { prev(m); } catch {}
    if (m.type !== "ai") return;
    const send = (x) => setTimeout(() => window.postMessage({ id: m.id, ...x }, "*"), 5);
    if (m.op === "state") send({ type: "aiReply", current: { provider: "x", model: "" }, providers: [{ id: "x", name: "가짜", ready: true }] });
    else if (m.op === "models") send({ type: "aiReply", models: [{ id: "", name: "기본" }] });
    else if (m.op === "gen") { window.__aiPrompt = m.prompt; window.__aiSystem = m.system; const a = window.__aiAnswer, h = Math.floor(a.length / 2); send({ type: "aiDelta", text: a.slice(0, h) }); setTimeout(() => send({ type: "aiDelta", text: a.slice(h) }), 10); setTimeout(() => send({ type: "aiReply" }), 30); }
    else send({ type: "aiReply" });
  };
}, answer);
const run = async (t, ask, label) => {
  await t.page.fill(".fxai textarea:not(.fxai-out)", ask);
  await t.page.click('.fxai-foot button:text-is("만들기")');
  await t.page.waitForFunction(() => /다 만들었습니다/.test(document.querySelector(".fxai-msg")?.textContent || ""), null, { timeout: 5000 });
  await t.page.click(`.fxai-foot button:text-is("${label}")`);
  await t.page.waitForTimeout(200);
};

for (const ext of ["hwpx", "hwp"]) {
  console.log(`\n== t.${ext} 표 + AI · 차트`);
  const t = await open("t." + ext); await t.page.waitForTimeout(300);
  const P = await bodyPara(t);
  await clickAt(t, P, await D(t, "return doc.getParagraphLength(0,arg)", P));
  const n0 = await tables(t);
  await D(t, "T.insertTable(3,3)");
  ok(await tables(t) === n0 + 1, "3×3 표 만듦");
  const tp = await D(t, "return T.pos"), ppi = tp.ppi, ci = tp.path[0].controlIndex;
  const DATA = [["", "1월", "2월"], ["사과", "10", "20"], ["배", "30", "40"]];
  for (let r = 0; r < 3; r++) for (let c = 0; c < 3; c++) if (DATA[r][c]) await put(t, ppi, ci, await cellIdx(t, ppi, ci, r, c), DATA[r][c]);
  await D(t, "T.renderAll()");

  // ---- 1) 칸 블록(2줄×2칸) 고르고 우클릭 → AI로 만들기 → 결과 4줄이 칸에 들어가고 표가 1줄 늘어남 ----
  await cellClick(t, ppi, ci, [1, 1]);
  await cellClick(t, ppi, ci, [2, 2], { shift: true });
  const cs = await D(t, "return T.cellSel");
  ok(cs && cs.r1 === 1 && cs.c1 === 1 && cs.r2 === 2 && cs.c2 === 2, "Shift+누름 → 칸 블록 2줄×2칸");
  const paras0 = await paraCount(t);
  await fakeAi(t, "11\t21\n31\t41\n51\t61");
  await cellClick(t, ppi, ci, [1, 1], { button: "right" });
  const items = await t.page.$$eval(".fx-menu .fx-item:not(.hwpoff) > span:first-child", (x) => x.map((e) => e.textContent.trim()));
  ok(items.includes("AI로 만들기…"), "칸 블록 우클릭 차림표에 「AI로 만들기…」");
  ok(!!(await D(t, "return T.cellSel")), "우클릭해도 칸 블록 유지");
  await t.page.click('.fx-menu .fx-item:has(> span:text-is("AI로 만들기…"))');
  await t.page.waitForSelector(".fxai .fx-dlg");
  ok(/대상: 선택한 글/.test(await t.page.textContent(".fxai-sel")), "고른 칸을 대상으로 잡음");
  await run(t, "값을 바꿔 줘", "선택 바꾸기");
  ok(/\[선택한 글 — 작업 대상\]\n\[표 2행 × 2열\]\n10\t20\n30\t40/.test(await D(t, "return window.__aiPrompt")), "AI 에 고른 칸을 탭 구분 표로 보냄");
  ok(/고른 표 칸/.test(await D(t, "return window.__aiSystem")), "kind cells 지시문");
  let g = await grid(t, ppi, ci);
  ok(JSON.stringify(g) === JSON.stringify([["", "1월", "2월"], ["사과", "11", "21"], ["배", "31", "41"], ["", "51", "61"]]), "결과가 고른 칸부터 채워지고 줄 하나 늘어남 " + JSON.stringify(g));
  ok(await paraCount(t) === paras0, `표 밖 문단은 그대로 (${paras0} → ${await paraCount(t)})`);
  ok(await tables(t) === n0 + 1, "새 표·글 상자 안 생김");
  await t.page.keyboard.press("Control+z"); await t.page.waitForTimeout(150);
  g = await grid(t, ppi, ci);
  ok(JSON.stringify(g) === JSON.stringify(DATA), "Ctrl+Z 한 번 → 줄 수·칸 글 원래대로 " + JSON.stringify(g));
  await t.page.keyboard.press("Control+y"); await t.page.waitForTimeout(150);
  ok((await dims(t, ppi, ci)).rowCount === 4, "다시 하기 → 4줄");
  await t.page.keyboard.press("Control+z"); await t.page.waitForTimeout(150);

  // ---- 2) 탭 없는 여러 줄 결과 → 한 칸씩 아래로, 넓은 결과는 표 칸 수에서 자름 ----
  await D(t, "T.cellSelRange(arg[0],0,1,0,2)", [{ sec: 0, ppi, path: [{ controlIndex: ci, cellIndex: 0, cellParaIndex: 0 }], off: 0 }]);
  await D(t, "T.aiAdapter().insert(arg,{replace:true})", "가\t나\t다\t라");
  g = await grid(t, ppi, ci);
  ok(g[0][1] === "가" && g[0][2] === "나" && g[0][0] === "", "넓은 결과는 표 칸 수까지만 " + JSON.stringify(g[0]));
  ok(/버림/.test(await t.page.textContent("#status")), "자른 칸 알림: " + await t.page.textContent("#status"));
  await t.page.keyboard.press("Control+z"); await t.page.waitForTimeout(100);

  // ---- 3) 칸 안 캐럿(블록 없음) → kind cells, 칸 글을 대상으로 · 바꾸기 / 여러 줄 → 아래 칸으로 ----
  await goCell(t, ppi, ci, await cellIdx(t, ppi, ci, 1, 0), 1);
  const ad = await D(t, "const a=T.aiAdapter();return {kind:a.kind,sel:a.selection(),rep:a.canReplace}");
  ok(ad.kind === "cells" && ad.sel === "사과" && ad.rep, `칸 캐럿 → kind cells · 대상 「${ad.sel}」`);
  await fakeAi(t, "포도");
  await t.page.evaluate(() => window.postMessage({ type: "aiOpen" }, "*"));   // VS Code Ctrl+Shift+A(블록 없음) → AI 창
  await t.page.waitForSelector(".fxai .fx-dlg");
  await run(t, "과일 바꿔", "선택 바꾸기");
  ok(await cell(t, ppi, ci, 1, 0) === "포도", "선택 바꾸기 → 칸 글이 「포도」 (표 밖 아님)");
  ok(await paraCount(t) === paras0, "표 밖 문단 그대로");
  // 커서 뒤에 넣기(한 칸짜리) → 캐럿 자리에
  await goCell(t, ppi, ci, await cellIdx(t, ppi, ci, 2, 0), 1);
  await D(t, "T.aiAdapter().insert(arg,{replace:false})", "X");
  ok(await cell(t, ppi, ci, 2, 0) === "배X", "한 칸 결과 넣기 → 캐럿 자리에 (" + await cell(t, ppi, ci, 2, 0) + ")");
  // 탭 없는 여러 줄 → 캐럿 칸부터 아래로
  await goCell(t, ppi, ci, await cellIdx(t, ppi, ci, 0, 0), 0);
  await D(t, "T.aiAdapter().insert(arg,{replace:true})", "품목\n감\n귤");
  g = await grid(t, ppi, ci);
  ok(g[0][0] === "품목" && g[1][0] === "감" && g[2][0] === "귤", "여러 줄 → 첫 칸부터 한 칸씩 아래로 " + JSON.stringify(g.map((l) => l[0])));
  // 칸 블록에서 VS Code Ctrl+Shift+A 는 여전히 블록 평균(AI 창 안 염)
  ok(await D(t, "T.cellSelRange(T.pos,1,1,2,2); return Fx.aiAdapter()") === null, "칸 블록 + VS Code Ctrl+Shift+A → 블록 평균(창 안 염)");
  await t.page.keyboard.press("Control+z"); await t.page.waitForTimeout(100);
  // 데이터 원래대로
  for (let k = 0; k < 3; k++) { await t.page.keyboard.press("Control+z"); await t.page.waitForTimeout(80); }
  g = await grid(t, ppi, ci);
  ok(JSON.stringify(g) === JSON.stringify(DATA), "되돌리기로 원래 표 " + JSON.stringify(g));

  // ---- 4) 표 안 캐럿 → 차트 → 표 값으로 미리 채운 창 → 확인 → 표 아래에 차트 ----
  await cellClick(t, ppi, ci, [1, 1]);
  const ch0 = (await DJ(t, "return doc.listCharts()")).length, pc0 = await paraCount(t);
  await t.page.locator(".fx-btn", { hasText: /^차트$/ }).click(); await t.page.waitForSelector(".fx-dlg");
  const dlgCells = await t.page.$$eval(".fx-dlg-grid tr", (trs) => trs.map((tr) => [...tr.querySelectorAll("td,th")].map((c) => (c.querySelector("input") ? c.querySelector("input").value : c.textContent).trim())));
  const flat = JSON.stringify(dlgCells);
  ok(["1월", "2월", "사과", "배", "10", "40"].every((x) => flat.includes(`"${x}"`)) && !flat.includes("계열1"), "차트 창에 표 값이 들어감 " + flat.slice(0, 160));
  await t.page.click('.fx-dlg button:text("확인")'); await t.page.waitForTimeout(1500);
  const list = await DJ(t, "return doc.listCharts()");
  ok(list.length === ch0 + 1, `차트 하나 생김 (${ch0}→${list.length})`);
  const data = await DJ(t, "return doc.getChartDataByIndex(arg)", list.at(-1).index);
  ok(data.ok && JSON.stringify(data.labels) === JSON.stringify(["사과", "배"]) && data.series.length === 2 && JSON.stringify(data.series.map((s) => s.values.map(Number))) === "[[10,30],[20,40]]", "차트 데이터 = 표 값 " + JSON.stringify({ l: data.labels, s: data.series && data.series.map((s) => [s.name, s.values]) }));
  ok(list.at(-1).paragraph === ppi + 1, `차트는 표 바로 아래 문단 (표 ${ppi} · 차트 ${list.at(-1).paragraph})`);
  ok(await paraCount(t) === pc0 + 1, "표 아래 새 문단 하나");
  ok(await tables(t) === n0 + 1 && JSON.stringify(await grid(t, ppi, ci)) === JSON.stringify(DATA), "표는 그대로");
  await t.page.keyboard.press("Control+z"); await t.page.waitForTimeout(300);
  ok((await DJ(t, "return doc.listCharts()")).length === ch0 && await paraCount(t) === pc0, "Ctrl+Z 한 번 → 차트·새 문단 모두 없어짐");
  await t.page.keyboard.press("Control+y"); await t.page.waitForTimeout(300);
  // 표가 아닌 곳은 보기 데이터 그대로
  await clickAt(t, P, 1);
  await t.page.locator(".fx-btn", { hasText: /^차트$/ }).click(); await t.page.waitForSelector(".fx-dlg");
  ok((await t.page.$$eval(".fx-dlg-grid input", (x) => x.map((i) => i.value))).some((v) => v === "계열1") || /계열1/.test(await t.page.textContent(".fx-dlg-grid")), "본문에서는 보기 데이터(계열1…)");
  await t.page.click('.fx-dlg button:text("취소")');
  ok(t.errors.length === 0, "오류 없음 " + t.errors.join(" | ").slice(0, 300));
  ok(t.external.length === 0, "바깥 요청 없음");
  await t.shot(`out/hwp-table-ai-chart-${ext}.png`);
  await reopen(t, ext, async (u) => {
    ok((await DJ(u, "return doc.listCharts()")).length === ch0 + 1, "다시 열기: 차트 남음");
    ok(await tables(u) === n0 + 1, "다시 열기: 표 남음");
  });
  await t.close();
}
finish();
