// 스타일: 목록 상자 · Ctrl+1~3 · F6 창(적용·고친 내용 저장·새 스타일) · 칸 안 스타일 · 다시 열기 (node test/hwp-style.test.mjs)
import { open, ok, finish, D, DJ, clickAt, bodyPara, reopen, dlgFill, dlgOk } from "./hwp-help.mjs";

const styleOf = (t, para) => D(t, "return JSON.parse(doc.getStyleAt(0,arg)).id", para);
const idOf = (t, name) => D(t, "return (JSON.parse(doc.getStyleList()).find(s=>s.name===arg)||{}).id ?? -1", name);

for (const ext of ["hwpx", "hwp"]) {
  console.log(`\n== t.${ext} 스타일`);
  const t = await open("t." + ext); await t.page.waitForTimeout(300);
  const P = await bodyPara(t);
  await clickAt(t, P, 1);
  const opts = await t.page.$$eval(".hwpstyle option", (x) => x.map((o) => o.textContent));
  ok(opts.includes("바탕글") && opts.includes("개요 1"), `스타일 목록 상자 (${opts.length}개)`);
  // 목록 상자로 개요 2
  await t.page.selectOption(".hwpstyle", String(await idOf(t, "개요 2")));
  ok(await styleOf(t, P) === await idOf(t, "개요 2"), "목록 상자 → 개요 2");
  // Ctrl+3 → 개요 1, Ctrl+2 → 본문, Ctrl+1 → 바탕글
  await t.page.keyboard.press("Control+3");
  ok(await styleOf(t, P) === await idOf(t, "개요 1"), "Ctrl+3 → 개요 1");
  ok(await t.page.$eval(".hwpstyle", (s) => s.options[s.selectedIndex].textContent) === "개요 1", "목록 상자가 캐럿 문단 스타일을 따라감");
  await t.page.keyboard.press("Control+2");
  ok(await styleOf(t, P) === await idOf(t, "본문"), "Ctrl+2 → 본문");
  await t.page.keyboard.press("Control+1");
  ok(await styleOf(t, P) === 0, "Ctrl+1 → 바탕글");
  // F6: 본문 스타일을 고쳐 저장(18pt · 굵게 · 가운데)
  await t.page.keyboard.press("F6"); await t.page.waitForSelector(".hwpdlg");
  const body = await idOf(t, "본문");
  await dlgFill(t, { id: String(body) }); await t.page.waitForTimeout(50);
  await dlgFill(t, { size: 18, bold: true, align: "center" });
  await dlgOk(t, "고친 내용 저장"); await t.page.waitForTimeout(100);
  const det = await DJ(t, "return doc.getStyleDetail(arg)", body);
  ok(det.charProps && det.charProps.fontSize === 1800 && det.charProps.bold, `본문 스타일 글자 18pt·굵게 (${det.charProps && det.charProps.fontSize})`);
  ok(det.paraProps && det.paraProps.alignment === "center", `본문 스타일 가운데 (${det.paraProps && det.paraProps.alignment})`);
  // F6 → 「설정(적용)」 으로 본문 입히기
  await t.page.keyboard.press("F6"); await t.page.waitForSelector(".hwpdlg");
  await dlgFill(t, { id: String(body) }); await dlgOk(t);
  ok(await styleOf(t, P) === body, "F6 설정 → 본문 입힘");
  const cp = await DJ(t, "return doc.getCharPropertiesAt(0,arg,1)", P);
  ok(cp.fontSize === 1800 && cp.bold, `입힌 문단 글자가 18pt·굵게 (${cp.fontSize})`);
  // 새 스타일
  await t.page.keyboard.press("F6"); await t.page.waitForSelector(".hwpdlg");
  await dlgFill(t, { name: "내 제목", size: 20, color: "#c00000" });
  await dlgOk(t, "새 스타일"); await t.page.waitForTimeout(100);
  const mine = await idOf(t, "내 제목");
  ok(mine > 0 && await styleOf(t, P) === mine, `새 스타일 「내 제목」 만들고 입힘 (${mine})`);
  // 칸 안 스타일
  const tbl = await D(t, "return JSON.parse(doc.getObjects()).find(o=>o.kind==='table')");
  if (tbl) {
    await D(t, "T.pos={sec:0,ppi:arg.para,path:[{controlIndex:arg.controlIndex,cellIndex:0,cellParaIndex:0}],off:0}", tbl);
    await t.page.keyboard.press("Control+3");
    const cs = await D(t, "return JSON.parse(doc.getCellStyleAt(0,arg.para,arg.controlIndex,0,0)).id", tbl);
    ok(cs === await idOf(t, "개요 1"), "칸 안 문단에 Ctrl+3 → 개요 1");
  }
  // 되돌리기
  await t.page.keyboard.press("Control+z");
  ok(t.errors.length === 0, "오류 없음 " + t.errors.join(" | ").slice(0, 200));
  await reopen(t, ext, async (u) => {
    const id = await idOf(u, "내 제목");
    ok(id > 0, "다시 열기: 새 스타일 남음");
    ok(await styleOf(u, P) === id, "다시 열기: 문단 스타일 남음");
    const d = JSON.parse(await D(u, "return doc.getStyleDetail(arg)", await idOf(u, "본문")));
    ok(d.charProps.fontSize === 1800 && d.paraProps.alignment === "center", "다시 열기: 고친 본문 스타일 남음");
  });
  await t.close();
}
finish();
