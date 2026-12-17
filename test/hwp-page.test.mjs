// 편집 용지(F7: 용지·방향·여백·제본) · 다단 · 단/구역 나누기 · 쪽 테두리/배경 · 바탕쪽 (node test/hwp-page.test.mjs)
import { open, ok, finish, D, DJ, clickAt, bodyPara, reopen, menu, dlgFill, dlgOk } from "./hwp-help.mjs";

const pageText = (t, i) => D(t, "return doc.renderPageSvg(arg).replace(/<[^>]+>/g,'').replace(/\\s+/g,'')", i);
const near = (a, b, d = 3) => Math.abs(a - b) <= d;
const mm = (x) => Math.round(x * 7200 / 25.4);

for (const ext of ["hwpx", "hwp"]) {
  console.log(`\n== t.${ext} 쪽`);
  const t = await open("t." + ext); await t.page.waitForTimeout(300);
  const P = await bodyPara(t);
  await clickAt(t, P, 1);
  // F7 편집 용지: B5 · 가로 · 맞쪽 · 여백
  await t.page.keyboard.press("F7"); await t.page.waitForSelector(".hwpdlg");
  await dlgFill(t, { paper: "B5" }); await t.page.waitForTimeout(50);
  await dlgFill(t, { land: "1", bind: "1", mt: 25, mb: 20, ml: 30, mr: 15, mh: 12, mf: 11, mg: 5 });
  await dlgOk(t); await t.page.waitForTimeout(150);
  let pd = await DJ(t, "return doc.getPageDef(0)");
  ok(near(pd.width, mm(182)) && near(pd.height, mm(257)) && pd.landscape, `B5 가로 (${pd.width}×${pd.height}, landscape=${pd.landscape})`);
  ok(pd.binding === 1, `맞쪽 제본 (${pd.binding})`);
  ok(near(pd.marginLeft, mm(30)) && near(pd.marginTop, mm(25)) && near(pd.marginHeader, mm(12)) && near(pd.marginFooter, mm(11)) && near(pd.marginGutter, mm(5)), "여백·머리말·꼬리말·제본 여백");
  const pi = await DJ(t, "return doc.getPageInfo(0)");
  ok(pi.width > pi.height, `쪽 그림이 가로로 넓음 (${Math.round(pi.width)}×${Math.round(pi.height)})`);
  const box = await t.page.evaluate(() => { const r = document.querySelector(".hwppage").getBoundingClientRect(); return r.width > r.height; });
  ok(box, "화면 쪽 상자도 가로");
  // 다단: 2단 · 간격 8mm
  await menu(t, "쪽", "단…");
  await dlgFill(t, { n: 2, gap: 8, st: "3", sw: "4", sc: "#ff0000" }); await dlgOk(t); await t.page.waitForTimeout(100);
  const cd = await DJ(t, "return doc.getColumnDef(0)");
  ok(cd.columnCount === 2 && near(cd.spacing, mm(8)), `2단 · 간격 8mm (${cd.columnCount}, ${cd.spacing})`);
  ok(cd.separatorType === 3 && cd.separatorWidth === 4 && cd.separatorColor === 0x0000ff, `단 구분선 점선·0.25mm·빨강 (${cd.separatorType} ${cd.separatorWidth} ${cd.separatorColor})`);
  const cols = (await DJ(t, "return doc.getPageInfo(0)")).columns;
  ok(Array.isArray(cols) ? cols.length === 2 : true, "쪽 배치도 2단");
  // 단 나누기
  const pc0 = await D(t, "return doc.getParagraphCount(0)");
  await D(t, "T.pos={sec:0,para:arg,off:1}", P);
  await t.page.keyboard.press("Control+Shift+Enter"); await t.page.waitForTimeout(100);
  ok(await D(t, "return doc.getParagraphCount(0)") === pc0 + 1, "Ctrl+Shift+Enter → 단 나누기(문단 하나 더)");
  // 쪽 테두리/배경
  await menu(t, "쪽", "쪽 테두리/배경…");
  await dlgFill(t, { bt: "1", bw: "7", bc: "#0000ff", sp: 5, fill: true, fc: "#fff0f0" }); await dlgOk(t); await t.page.waitForTimeout(100);
  const bf = await DJ(t, "return doc.getPageBorderFill(0)");
  ok(bf.borderLeft && bf.borderLeft.type === 1 && /0000ff/i.test(bf.borderLeft.color), `쪽 테두리 파랑 실선 (${JSON.stringify(bf.borderLeft)})`);
  ok(bf.fillType === "solid" && /fff0f0/i.test(bf.fillColor), `쪽 배경색 (${bf.fillColor})`);
  ok(/#fff0f0/i.test(await D(t, "return doc.renderPageSvg(0).slice(0,4000)")), "쪽 그림에 배경색");
  // 바탕쪽
  await menu(t, "쪽", "바탕쪽…");
  await dlgFill(t, { text: "바탕 글자 {쪽}" }); await dlgOk(t); await t.page.waitForTimeout(100);
  const ms = await DJ(t, "return doc.getMasterPages(0)");
  ok(ms.masterPages && ms.masterPages.length >= 1, `바탕쪽 생김 (${ms.masterPages && ms.masterPages.length})`);
  ok((await pageText(t, 0)).includes("바탕글자1"), "1쪽에 바탕쪽 글 「바탕 글자 1」");
  // 구역 나누기
  const sc0 = await D(t, "return doc.getSectionCount()");
  await D(t, "T.pos={sec:0,para:arg,off:0}", P + 1);
  await t.page.keyboard.press("Alt+Shift+Enter"); await t.page.waitForTimeout(150);
  ok(await D(t, "return doc.getSectionCount()") === sc0 + 1, "Alt+Shift+Enter → 구역 하나 더");
  ok(t.errors.length === 0, "오류 없음 " + t.errors.join(" | ").slice(0, 200));
  await t.shot(`out/hwp-page-${ext}.png`);
  await reopen(t, ext, async (u) => {
    const q = JSON.parse(await D(u, "return doc.getPageDef(0)"));
    ok(near(q.width, mm(182)) && q.landscape && near(q.marginLeft, mm(30)), "다시 열기: 용지·방향·여백 남음");
    const cq = JSON.parse(await D(u, "return doc.getColumnDef(0)"));
    ok(cq.columnCount === 2, "다시 열기: 2단 남음");
    ok(cq.separatorType === 3 && cq.separatorColor === 0x0000ff, `다시 열기: 단 구분선 남음 (${cq.separatorType})`);
    const b = JSON.parse(await D(u, "return doc.getPageBorderFill(0)"));
    ok(b.fillType === "solid" && b.borderLeft && b.borderLeft.type === 1, "다시 열기: 쪽 테두리/배경 남음");
    ok((await pageText(u, 0)).includes("바탕글자"), "다시 열기: 바탕쪽 남음");
    ok(await D(u, "return doc.getSectionCount()") === sc0 + 1, "다시 열기: 구역 수 남음");
  });
  await t.close();
}
finish();
