// docx 도형 시험: 회전·좌우 대칭·텍스트 앞 배치·끌어 옮기기·선 굵기/종류 → 저장 XML → 다시 열어도 유지
import { open, stop } from "./lib.mjs";
import JSZip from "../build/node_modules/jszip/lib/index.js";
import fs from "node:fs";
const ok = (c, m) => { console.log((c ? "통과 " : "실패 ") + m); if (!c) process.exitCode = 1; };
const t = await open("t.docx"); const p = t.page; await p.waitForTimeout(1200);
await p.getByText("솔숲 도서관 운영 보고서").first().click(); await p.keyboard.press("End"); await p.keyboard.press("Enter");
await p.locator(".fxd-extra button", { hasText: "도형" }).click(); await p.locator('.fxd-shape[title="오른쪽 화살표"]').click(); await p.waitForTimeout(500);
const img = () => p.locator('img[alt="rightArrow"]').first();
const pick = async () => { const b = await img().boundingBox(); await p.mouse.click(b.x + b.width / 2, b.y + b.height / 2); await p.waitForTimeout(400); };
const node = () => p.evaluate(() => { let o; window.__fxDocx.view.state.doc.descendants((x) => { if (x.type.name === "shape") o = x.attrs; }); return o; });
const menu = async (title) => { await pick(); await p.locator(`button[title="${title}"],button[aria-label="${title}"]`).first().click(); await p.waitForTimeout(300); };
await menu("회전/대칭"); await p.locator('[title="오른쪽으로 회전"],[aria-label="오른쪽으로 회전"]').first().click(); await p.waitForTimeout(300);
ok(/rotate\(90deg\)/.test((await node()).transform || ""), "오른쪽으로 회전");
await menu("회전/대칭"); await p.locator('[title="좌우 대칭"],[aria-label="좌우 대칭"]').first().click(); await p.waitForTimeout(300);
ok(/scaleX\(-1\)/.test((await node()).transform || ""), "회전한 도형을 다시 골라 좌우 대칭");
// 자유 회전 손잡이: 가운데 아래쪽으로 끌면 180°(Shift 로 15° 단위)
await pick(); await p.waitForTimeout(250);
{ const h = await p.locator(".fxd-rot").boundingBox(); ok(!!h && h.width > 0, "자유 회전 손잡이 보임");
  const b = await img().boundingBox(), cx = b.x + b.width / 2, cy = b.y + b.height / 2;
  await p.mouse.move(h.x + 6, h.y + 6); await p.mouse.down(); await p.keyboard.down("Shift");
  await p.mouse.move(cx + 40, cy + 40, { steps: 6 }); await p.mouse.move(cx + 1, cy + 120, { steps: 6 }); await t.shot("out/docx-rotdrag.png");
  await p.mouse.up(); await p.keyboard.up("Shift"); await p.waitForTimeout(300); }
ok(/rotate\(180deg\)/.test((await node()).transform || "") && /scaleX\(-1\)/.test((await node()).transform || ""), "손잡이로 180° 회전(대칭 유지): " + (await node()).transform);
await pick(); await p.waitForTimeout(250);
{ const h = await p.locator(".fxd-rot").boundingBox(), b = await img().boundingBox(); ok(h.y > b.y + b.height / 2, "회전 뒤 손잡이가 도형을 따라 아래로"); }
await menu("배치: 텍스트 줄 안"); await p.getByText("텍스트 앞", { exact: true }).first().click(); await p.waitForTimeout(500);
ok((await node()).wrapType === "inFront", "배치 툴팁 한국어 · 텍스트 앞");
await pick(); const c = await img().boundingBox();
await p.mouse.move(c.x + c.width / 2, c.y + c.height / 2); await p.mouse.down(); await p.mouse.move(c.x + 150, c.y + 110, { steps: 10 }); await p.mouse.move(c.x + 300, c.y + 220, { steps: 10 }); await p.mouse.up(); await p.waitForTimeout(600);
const c2 = await img().boundingBox();
ok(c2.x - c.x > 200 && (await node()).position?.horizontal?.posOffset > 0, "끌어서 자유 위치로 옮김");
// 선 굵기·종류
await pick(); await p.locator(".fxd-extra button", { hasText: "선" }).click(); await p.waitForTimeout(200);
await t.shot("out/docx-linemenu.png");
await p.locator(".fxd-row", { hasText: "3pt" }).click(); await p.waitForTimeout(300);
await pick(); await p.locator(".fxd-extra button", { hasText: "선" }).click(); await p.locator(".fxd-row", { hasText: "긴 파선" }).click(); await p.waitForTimeout(300);
const a = await node(); ok(Math.abs(a.outlineWidth - 4) < 0.01 && a.outlineStyle === "lgDash", "선 3pt · 긴 파선");
ok(/stroke-dasharray/.test(decodeURIComponent(await img().getAttribute("src"))), "화면에 파선으로 그림");
await t.shot("out/docx-shape.png");
const b = await t.save("out/docx-shape.docx"); await t.close();
const x = await (await JSZip.loadAsync(b)).file("word/document.xml").async("string");
const i = x.indexOf('prst="rightArrow"'), d = x.slice(x.lastIndexOf("<w:drawing>", i), x.indexOf("</w:drawing>", i));
ok(/<wp:anchor/.test(d) && /wp:wrapNone/.test(d) && /behindDoc="0"/.test(d), "저장: 텍스트 앞 anchor");
ok(/rot="10800000"/.test(d) && /flipH="1"/.test(d), "저장: 회전·대칭");
ok(/<a:ln w="38100"/.test(d) && /prstDash val="lgDash"/.test(d), "저장: 선 굵기·종류");
// 다시 열고 손대지 않은 채 저장해도 유지되는지(점선이 실선으로 바뀌던 결함)
fs.copyFileSync(new URL("out/docx-shape.docx", import.meta.url), new URL("samples/shape-rt.docx", import.meta.url));
const t2 = await open("shape-rt.docx"); await t2.page.waitForTimeout(1500);
const n2 = await t2.page.evaluate(() => { let o; window.__fxDocx.view.state.doc.descendants((x) => { if (x.type.name === "shape") o = x.attrs; }); return o; });
ok(n2 && n2.wrapType === "inFront" && /rotate\(180deg\)/.test(n2.transform) && n2.outlineStyle, "다시 열어도 배치·회전·선 종류 유지 (" + (n2 && n2.outlineStyle) + ")");
{ const q = t2.page, b = await q.locator('img[alt="rightArrow"]').first().boundingBox(); ok(!!b, "다시 연 도형이 그려짐");
  await q.mouse.click(b.x + b.width / 2, b.y + b.height / 2); await q.waitForTimeout(400);
  await q.locator(".fxd-extra button", { hasText: "채우기" }).click(); await q.locator('.fxd-sw span[title="#FF0000"]').click(); await q.waitForTimeout(400); }
const b2 = await t2.save("out/docx-shape2.docx"); await t2.close(); fs.unlinkSync(new URL("samples/shape-rt.docx", import.meta.url));
const x2 = await (await JSZip.loadAsync(b2)).file("word/document.xml").async("string");
ok(/prstDash val="lgDash"/.test(x2) && /rot="10800000"/.test(x2) && /wp:wrapNone/.test(x2) && /srgbClr val="FF0000"/i.test(x2), "다시 연 도형 색을 바꿔 저장해도 선 종류·회전·배치 유지");
ok(t.errors.length === 0 && t.external.length === 0, "오류·바깥 요청 0");
stop();
