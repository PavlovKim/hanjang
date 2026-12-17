// 눈금자(공용 lib/fxruler.js): 한글·워드 모두 왼쪽 세로 눈금자 — 보고 있는 쪽을 따라가고, 여백은 회색·본문은 흰색,
// 위쪽 여백 표시를 끌면 여백이 바뀌어 저장되고, 가로·세로 눈금자를 두 번 누르면 쪽 여백 창(워드 「쪽 설정」 · 한글 「편집 용지」)이 열린다
import { open, stop } from "./lib.mjs";
import JSZip from "../build/node_modules/jszip/lib/index.js";
const ok = (c, m) => { console.log((c ? "통과 " : "실패 ") + m); if (!c) process.exitCode = 1; };
const box = (P, s) => P.evaluate((s) => { const e = document.querySelector(s); return e && !e.closest("[hidden]") ? e.getBoundingClientRect().toJSON() : null; }, s);
const drag = async (P, x, y, dy) => { await P.mouse.move(x, y); await P.mouse.down(); for (let i = 1; i <= 6; i++) await P.mouse.move(x, y + dy * i / 6); await P.mouse.up(); await P.waitForTimeout(1000); };

console.log("워드(docx)");
{
  const t = await open("t.docx", { width: 1400, height: 900 }); const P = t.page; await P.waitForTimeout(2000);
  ok(await P.evaluate(() => getComputedStyle(document.querySelector(".docx-vertical-ruler") || document.body).display) === "none" || !(await box(P, ".docx-vertical-ruler")), "라이브러리 세로 눈금자는 숨김");
  let v = await box(P, ".fxr-v"), inn = await box(P, ".fxr-vin"), pg = await box(P, ".layout-page"), body = await box(P, ".fxr-body"), ct = await box(P, ".layout-page-content");
  const hr = await box(P, ".docx-horizontal-ruler");
  ok(v && v.x === 0 && v.width < 24, "세로 눈금자가 창 왼쪽에");
  ok(v && hr && v.y >= hr.bottom - 1, `가로 눈금자 아래부터 (${v && Math.round(v.y)} ≥ ${hr && Math.round(hr.bottom)})`);
  ok(Math.abs(inn.y - pg.y) < 1.5 && Math.abs(inn.height - pg.height) < 1.5, "쪽 위아래와 맞음");
  ok(Math.abs(body.y - ct.y) < 1.5 && Math.abs(body.bottom - ct.bottom) < 1.5, "흰 본문 칸 = 본문 영역(여백은 회색)");
  ok(await P.evaluate(() => document.querySelectorAll(".fxr-v text").length) >= 20, "cm 숫자");
  // 굴리면 따라감
  await P.evaluate(() => { document.querySelector(".docx-editor__scroll-container").scrollTop = 1500; }); await P.waitForTimeout(500);
  inn = await box(P, ".fxr-vin");
  const pgs = await P.evaluate(() => [...document.querySelectorAll(".layout-page")].map((e) => e.getBoundingClientRect().top));
  ok(pgs.some((y) => Math.abs(y - inn.y) < 1.5), "굴린 뒤에도 보이는 쪽에 맞춤");
  await P.evaluate(() => { document.querySelector(".docx-editor__scroll-container").scrollTop = 0; }); await P.waitForTimeout(400);
  // 위쪽 여백 끌기(아래로 40px)
  ct = await box(P, ".layout-page-content"); const mk = await box(P, ".fxr-mk-t");
  await drag(P, 9, mk.y + mk.height / 2, 40);
  const ct2 = await box(P, ".layout-page-content");
  ok(Math.abs(ct2.y - ct.y - 40) < 3, `위쪽 여백을 끌면 본문이 내려감 (${Math.round(ct2.y - ct.y)}px)`);
  ok(Math.abs((await box(P, ".fxr-body")).y - ct2.y) < 1.5, "흰 칸도 따라 바뀜");
  // 세로 눈금자 두 번 → 쪽 설정
  await P.mouse.dblclick(9, ct2.y + 200); await P.waitForTimeout(500);
  ok(await P.locator(".fxd-pagesetup").count() === 1, "세로 눈금자 두 번 → 쪽 설정 창");
  const top = await P.locator(".fxd-pagesetup .fxd-row", { has: P.locator(".fxd-lab", { hasText: /^위쪽$/ }) }).locator("input").first().inputValue();
  ok(Math.abs(parseFloat(top) - 2.86) < 0.02, "창의 위쪽 여백도 끈 값 " + top);
  await P.keyboard.press("Escape"); await P.waitForTimeout(300);
  const h = await box(P, ".docx-horizontal-ruler");
  await P.mouse.dblclick(h.x + h.width / 2, h.y + 4); await P.waitForTimeout(500);
  ok(await P.locator(".fxd-pagesetup").count() === 1, "가로 눈금자 두 번 → 쪽 설정 창");
  await P.keyboard.press("Escape"); await P.waitForTimeout(300);
  const b = await t.save("out/ruler.docx");
  const xml = await (await JSZip.loadAsync(Buffer.from(b))).file("word/document.xml").async("string");
  const pm = (xml.match(/<w:pgMar\b[^>]*>/g) || []).pop() || "";
  ok(/w:top="1620"/.test(pm) && /w:bottom="1020"/.test(pm), "저장: pgMar 위쪽만 바뀜 " + pm);
  ok(/<w:pgSz w:w="12240"/.test(xml), "용지 크기는 그대로");
  ok(!(t.errors || []).length, "오류 0");
  await t.close();
}

console.log("한글(hwp)");
{
  const t = await open("t.hwp", { width: 1400, height: 900 }); const P = t.page; await P.waitForTimeout(2000);
  const v = await box(P, ".fxr-v"), inn = await box(P, ".fxr-vin"), pg = await box(P, ".hwppage"), hr = await box(P, ".hwpruler");
  ok(v && v.x === 0, "세로 눈금자가 창 왼쪽에");
  ok(v && hr && v.y >= hr.bottom - 1, "가로 눈금자 아래부터");
  ok(Math.abs(inn.y - pg.y) < 1.5, "첫 쪽 위와 맞음");
  ok(await P.evaluate(() => document.querySelectorAll(".hwprulerin text").length) >= 15, "가로 눈금자 cm 숫자");
  const g = await P.evaluate(() => { const d = window.__fraxgenState().doc; return JSON.parse(d.getPageDef(0)); });
  const mk = await box(P, ".fxr-mk-t");
  await drag(P, 9, mk.y + mk.height / 2, 38);
  const g2 = await P.evaluate(() => JSON.parse(window.__fraxgenState().doc.getPageDef(0)));
  ok(Math.abs((g2.marginTop - g.marginTop) / 75 - 38 / (pg.width / (g.width / 75))) < 3, `위쪽 여백 끌기 → 편집 용지 위쪽 ${(g.marginTop / 283.46).toFixed(1)} → ${(g2.marginTop / 283.46).toFixed(1)}mm`);
  ok(g2.marginBottom === g.marginBottom && g2.width === g.width, "나머지는 그대로");
  await P.mouse.dblclick(9, mk.y + 300); await P.waitForTimeout(500);
  ok(await P.evaluate(() => [...document.querySelectorAll(".hwpdlgt")].some((e) => e.textContent === "편집 용지")), "세로 눈금자 두 번 → 편집 용지 창");
  await P.keyboard.press("Escape"); await P.waitForTimeout(300);
  await P.evaluate(() => document.querySelectorAll(".hwpdlgbg").forEach((e) => e.remove()));
  await P.mouse.dblclick(hr.x + hr.width / 2, hr.y + hr.height / 2); await P.waitForTimeout(500);
  ok(await P.evaluate(() => [...document.querySelectorAll(".hwpdlgt")].some((e) => e.textContent === "편집 용지")), "가로 눈금자 두 번 → 편집 용지 창");
  ok(!(t.errors || []).length, "오류 0");
  await t.close();
}
stop();
