// 표: Ctrl+N,T · F5 칸 블록 · 블록 합계/평균 · 표/셀 속성(L) · 칸 너비 같게(W) · 계산식 · 표 안 표 지우기 · 표↔글 (node test/hwp-table.test.mjs)
import { open, ok, finish, D, DJ, clickAt, bodyPara, reopen, menu, dlgFill, dlgOk } from "./hwp-help.mjs";

const tables = (t) => D(t, "return JSON.parse(doc.getObjects()).filter(o=>o.kind==='table').length");
// 바깥 표(ppi, ci) 의 [줄,칸] 글
const cell = (t, ppi, ci, row, col) => D(t, `
  const base={controlIndex:arg[1],cellIndex:0,cellParaIndex:0};
  const n=JSON.parse(doc.getTableDimensionsByPath(0,arg[0],JSON.stringify([base]))).cellCount;
  for(let i=0;i<n;i++){const p=JSON.stringify([{...base,cellIndex:i}]);const c=JSON.parse(doc.getCellInfoByPath(0,arg[0],p));
    if(c.row===arg[2]&&c.col===arg[3])return doc.getTextInCellByPath(0,arg[0],p,0,doc.getCellParagraphLengthByPath(0,arg[0],p));}
  return null`, [ppi, ci, row, col]);
const cellIdx = (t, ppi, ci, row, col) => D(t, `
  const base={controlIndex:arg[1],cellIndex:0,cellParaIndex:0};
  const n=JSON.parse(doc.getTableDimensionsByPath(0,arg[0],JSON.stringify([base]))).cellCount;
  for(let i=0;i<n;i++){const c=JSON.parse(doc.getCellInfoByPath(0,arg[0],JSON.stringify([{...base,cellIndex:i}])));if(c.row===arg[2]&&c.col===arg[3])return i;}return -1`, [ppi, ci, row, col]);
const put = (t, ppi, ci, i, text) => D(t, "doc.insertTextInCellByPath(0,arg[0],JSON.stringify([{controlIndex:arg[1],cellIndex:arg[2],cellParaIndex:0}]),0,arg[3])", [ppi, ci, i, text]);
const key = async (t, k, n = 1) => { for (let i = 0; i < n; i++) { await t.page.keyboard.press(k); await t.page.waitForTimeout(40); } };
const goCell = (t, ppi, ci, i) => D(t, "T.pos={sec:0,ppi:arg[0],path:[{controlIndex:arg[1],cellIndex:arg[2],cellParaIndex:0}],off:0}", [ppi, ci, i]);

for (const ext of ["hwpx", "hwp"]) {
  console.log(`\n== t.${ext} 표`);
  const t = await open("t." + ext); await t.page.waitForTimeout(300);
  const P = await bodyPara(t);
  const n0 = await tables(t);
  await clickAt(t, P, await D(t, "return doc.getParagraphLength(0,arg)", P));
  // Ctrl+N,T → 표 만들기 4줄 × 3칸
  await t.page.keyboard.press("Control+n"); await t.page.keyboard.press("t");
  await t.page.waitForSelector(".hwpdlg");
  await dlgFill(t, { r: 4, c: 3 }); await dlgOk(t);
  ok(await tables(t) === n0 + 1, "Ctrl+N,T → 4×3 표 만들어짐");
  const tp = await D(t, "return T.pos");
  ok(tp && tp.path && tp.path.length === 1, "캐럿이 새 표 칸 안");
  const ppi = tp.ppi, ci = tp.path[0].controlIndex;
  // 숫자: A열 1·2·3, B열 10·20·30, 넷째 줄 비움
  for (const [r, a, b] of [[0, "1", "10"], [1, "2", "20"], [2, "3", "30"]]) { await put(t, ppi, ci, await cellIdx(t, ppi, ci, r, 0), a); await put(t, ppi, ci, await cellIdx(t, ppi, ci, r, 1), b); }
  await D(t, "T.renderAll()");
  await goCell(t, ppi, ci, await cellIdx(t, ppi, ci, 0, 0));
  // F5 한 번 → 칸 하나, 두 번 → 넓히기, 화살표로 넓힘
  await key(t, "F5");
  let cs = await D(t, "return T.cellSel");
  ok(cs && cs.r1 === 0 && cs.r2 === 0 && cs.c1 === 0 && cs.c2 === 0, "F5 → 칸 블록 한 칸");
  await key(t, "F5"); await key(t, "ArrowDown", 3); await key(t, "ArrowRight");
  cs = await D(t, "return T.cellSel");
  ok(cs && cs.r1 === 0 && cs.r2 === 3 && cs.c1 === 0 && cs.c2 === 1, `F5 두 번 + 화살표 → 4줄×2칸 블록 (${cs && [cs.r1, cs.c1, cs.r2, cs.c2]})`);
  // 블록 합계 (Ctrl+Shift+S): 맨 아래 빈 줄에
  await t.page.keyboard.press("Control+Shift+S"); await t.page.waitForTimeout(150);
  ok(await cell(t, ppi, ci, 3, 0) === "6" && await cell(t, ppi, ci, 3, 1) === "60", `블록 합계 → 6 · 60 (${await cell(t, ppi, ci, 3, 0)} · ${await cell(t, ppi, ci, 3, 1)})`);
  // 블록 평균 (Ctrl+Shift+A): 맨 아래 줄이 차 있으면 줄을 넣어
  await D(t, "T.cellSelRange(T.pos,0,0,2,1)");
  await t.page.keyboard.press("Control+Shift+A"); await t.page.waitForTimeout(150);
  const dims = await DJ(t, "return doc.getTableDimensionsByPath(0,arg[0],JSON.stringify([{controlIndex:arg[1],cellIndex:0,cellParaIndex:0}]))", [ppi, ci]);
  ok(dims.rowCount === 5 && await cell(t, ppi, ci, 3, 0) === "2" && await cell(t, ppi, ci, 3, 1) === "20", `블록 평균 → 줄 넣고 2 · 20 (줄 ${dims.rowCount})`);
  // 계산식 (차림표: 표 → 계산식…)
  await goCell(t, ppi, ci, await cellIdx(t, ppi, ci, 0, 2));
  await menu(t, "표", "계산식…");
  await dlgFill(t, { f: "=SUM(A1:A3)" }); await dlgOk(t);
  ok(await cell(t, ppi, ci, 0, 2) === "6", `계산식 =SUM(A1:A3) → ${await cell(t, ppi, ci, 0, 2)}`);
  // 표/셀 속성 (칸 블록 + L)
  await goCell(t, ppi, ci, await cellIdx(t, ppi, ci, 0, 0));
  await D(t, "T.cellSelRange(T.pos,0,0,1,1)");
  await key(t, "l"); await t.page.waitForSelector(".hwpdlg");
  await dlgFill(t, { pl: 2, bwhere: "all", btype: 2, bwidth: 7, bcolor: "#ff0000", diag: "x", fill: true, fc: "#ffff00", w: 40 });
  await dlgOk(t); await t.page.waitForTimeout(150);
  const c0 = await DJ(t, "return doc.getCellPropertiesByPath(0,arg[0],JSON.stringify([{controlIndex:arg[1],cellIndex:arg[2],cellParaIndex:0}]),arg[2])", [ppi, ci, await cellIdx(t, ppi, ci, 0, 0)]);
  ok(c0.paddingLeft === 567, `칸 안 여백 2mm (${c0.paddingLeft})`);
  ok(c0.borderLeft && c0.borderLeft.type === 2 && c0.borderLeft.width === 7 && /ff0000/i.test(c0.borderLeft.color), `테두리 파선·0.5mm·빨강 (${JSON.stringify(c0.borderLeft)})`);
  ok(c0.diagonalSlash && c0.diagonalBackSlash, "대각선 ╳");
  ok(c0.fillType === "solid" && /ffff00/i.test(c0.fillColor), `배경 노랑 (${c0.fillColor})`);
  ok(Math.abs(c0.width - 11339) < 30, `칸 너비 40mm (${c0.width})`);
  const c40 = await DJ(t, "return doc.getCellPropertiesByPath(0,arg[0],JSON.stringify([{controlIndex:arg[1],cellIndex:arg[2],cellParaIndex:0}]),arg[2])", [ppi, ci, await cellIdx(t, ppi, ci, 4, 0)]);
  ok(Math.abs(c40.width - 11339) < 30, `너비는 그 칸 줄 전체(맨 아래 줄도 40mm: ${c40.width})`);
  // 칸 너비 같게 (W) — 첫 줄 세 칸
  await D(t, "T.cellSelRange(T.pos,0,0,0,2)");
  await key(t, "w"); await t.page.waitForTimeout(150);
  // 칸 너비 같게는 표 격자를 다시 나누므로(블록 밖 칸 제자리) 첫 줄 칸 상자 너비로 본다
  const ws = (await DJ(t, "return doc.getTableCellBboxesByPath(0,arg[0],JSON.stringify([{controlIndex:arg[1],cellIndex:0,cellParaIndex:0}]))", [ppi, ci])).filter((b) => b.row === 0).sort((a, b) => a.col - b.col).map((b) => Math.round(b.w));
  ok(ws.length === 3 && Math.max(...ws) - Math.min(...ws) <= 1, `칸 너비 같게 (첫 줄 ${ws})`);
  await key(t, "Escape");
  // 표 안 표: 칸(1,2)에 2×2 표를 넣고 그 표만 지운다
  // (칸 너비 같게가 격자를 다시 나눴으므로 둘째 줄 맨 오른쪽 칸을 새로 찾는다)
  const last1 = await D(t, `const base={controlIndex:arg[1],cellIndex:0,cellParaIndex:0};const n=JSON.parse(doc.getTableDimensionsByPath(0,arg[0],JSON.stringify([base]))).cellCount;
    let b=-1,bc=-1;for(let i=0;i<n;i++){const c=JSON.parse(doc.getCellInfoByPath(0,arg[0],JSON.stringify([{...base,cellIndex:i}])));if(c.row===1&&c.col>bc){bc=c.col;b=i;}}return b`, [ppi, ci]);
  await goCell(t, ppi, ci, last1);
  await D(t, "T.insertTable(2,2)");
  const inner = await D(t, "return T.pos.path.length");
  ok(inner === 2, "칸 안에 표 넣기 → 캐럿이 안쪽 표");
  await menu(t, "표", "표 지우기");
  const after = await D(t, "return T.pos");
  ok(await tables(t) === n0 + 1 && after.path && after.path.length === 1, `안쪽 표만 지움(바깥 표 남음, 캐럿 깊이 ${after.path && after.path.length})`);
  // 표를 글로
  await goCell(t, ppi, ci, 0);
  await menu(t, "표", "표를 글로");
  ok(await tables(t) === n0, "표를 글로 → 표 없어짐");
  const txt = await D(t, "const out=[];for(let i=0;i<doc.getParagraphCount(0);i++)out.push(doc.getTextRange(0,i,0,doc.getParagraphLength(0,i)));return out.join('\\n')");
  ok(txt.includes("1\t10\t6") && txt.includes("2\t20"), "글에 칸이 탭으로 남음");
  // 글을 표로: 방금 줄들 중 세 줄을 골라
  const p1 = await D(t, "for(let i=0;i<doc.getParagraphCount(0);i++)if(doc.getTextRange(0,i,0,doc.getParagraphLength(0,i)).startsWith('1\\t10'))return i;return -1");
  await D(t, "T.anchor={sec:0,para:arg,off:0}; T.pos={sec:0,para:arg+2,off:doc.getParagraphLength(0,arg+2)}; T.anchor={sec:0,para:arg,off:0}", p1);
  await D(t, "T.textToTable()"); await t.page.waitForSelector(".hwpdlg"); await dlgOk(t);
  ok(await tables(t) === n0 + 1, "글을 표로 → 표 다시 생김");
  const tp2 = await D(t, "return T.pos");
  ok(tp2.path && await cell(t, tp2.ppi, tp2.path[0].controlIndex, 0, 1) === "10", "표로 바꾼 칸 글 맞음");
  ok(t.errors.length === 0, "오류 없음 " + t.errors.join(" | ").slice(0, 200));
  await t.shot(`out/hwp-table-${ext}.png`);
  await reopen(t, ext, async (u) => { ok(await tables(u) === n0 + 1, "다시 열기: 표 수 같음"); });
  await t.close();
}
finish();
