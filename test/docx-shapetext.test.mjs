// docx 도형 안 글자: 타원을 넣고 「글 넣기」 → 글 입력 → 화면(타원 모양 글상자) → 저장(wps:txbx + prst=ellipse) → 다시 열어도 타원 안 글자 · 두 번 누르기로도
import { open, stop } from "./lib.mjs";
import JSZip from "../build/node_modules/jszip/lib/index.js";
import fs from "node:fs";
process.chdir(new URL(".", import.meta.url).pathname);   // 어디서 실행해도 test/ 기준 경로로
const ok = (c, m) => { console.log((c ? "통과 " : "실패 ") + m); if (!c) process.exitCode = 1; };
const t = await open("t.docx"); const p = t.page; await p.waitForTimeout(1200);
await p.getByText("솔숲 도서관 운영 보고서").first().click(); await p.keyboard.press("End"); await p.keyboard.press("Enter");
const add = async (title, alt) => {
  await p.locator(".fxd-extra button", { hasText: "도형" }).click(); await p.locator(`.fxd-shape[title="${title}"]`).click(); await p.waitForTimeout(500);
  const b = await p.locator(`img[alt="${alt}"]`).first().boundingBox(); await p.mouse.click(b.x + b.width / 2, b.y + b.height / 2); await p.waitForTimeout(400);
  return b;
};
await add("타원", "ellipse");
await p.locator(".fxd-addtext").click(); await p.waitForTimeout(500);
await p.keyboard.type("타원 속 글자");
await p.waitForTimeout(600);
const tb = await p.evaluate(() => { let o = null; window.__fxDocx.view.state.doc.descendants((x) => { if (!o && x.type.name === "textBox") o = { geom: x.attrs.fxGeom, text: x.textContent, fill: x.attrs.fillColor, w: x.attrs.width }; }); return o; });
ok(tb && tb.geom === "ellipse" && tb.text === "타원 속 글자" && tb.fill, "도형이 타원 모양 글상자로 바뀌고 글이 들어감 " + JSON.stringify(tb));
const box = p.locator('.fx-geombox[data-fx-geom="ellipse"]');
ok(await box.count() === 1 && (await box.textContent()).includes("타원 속 글자"), "화면에 타원 모양으로 그리고 안에 글");
ok(await p.evaluate(() => !document.querySelector('img[alt="ellipse"]')), "원래 도형 그림은 없어짐");
await box.screenshot({ path: "test/out/docx-shapetext.png".replace("test/", "") });
// 두 번 누르기로: 사각형 하나 더
await p.keyboard.press("Control+End"); await p.keyboard.press("Enter");
const b2 = await add("둥근 사각형", "roundRect");
await p.mouse.dblclick(b2.x + b2.width / 2, b2.y + b2.height / 2); await p.waitForTimeout(600);
await p.keyboard.type("둥근 상자");
await p.waitForTimeout(500);
ok(await p.locator('.fx-geombox[data-fx-geom="roundRect"]').count() === 1, "도형을 두 번 누르면 글 넣기");
const b = await t.save("out/docx-shapetext.docx");
const x = await (await JSZip.loadAsync(b)).file("word/document.xml").async("string");
const wsp = [...x.matchAll(/<wps:wsp>[\s\S]*?<\/wps:wsp>/g)].map((m) => m[0]);
const el = wsp.find((w) => w.includes("타원 속 글자")), rr = wsp.find((w) => w.includes("둥근 상자"));
ok(el && /<a:prstGeom prst="ellipse">/.test(el) && /<wps:txbx><w:txbxContent>/.test(el) && /<a:solidFill>/.test(el), "저장: 타원 + wps:txbx + 채우기");
ok(rr && /prst="roundRect"/.test(rr), "저장: 둥근 사각형 + 글");
ok(/<w:color w:val="FFFFFF"\/>/.test(el), "진한 채우기 위 글자는 흰색(Word 와 같음)");
fs.copyFileSync("out/docx-shapetext.docx", "samples/shapetext-rt.docx");
const t2 = await open("shapetext-rt.docx"); await t2.page.waitForTimeout(1500);
const back = await t2.page.evaluate(() => [...document.querySelectorAll(".fx-geombox")].map((e) => e.dataset.fxGeom + ":" + e.textContent.trim()));
ok(back.includes("ellipse:타원 속 글자") && back.includes("roundRect:둥근 상자"), "다시 열어도 도형 모양·글 " + JSON.stringify(back));
await t2.close(); fs.unlinkSync("samples/shapetext-rt.docx");
ok(t.errors.length === 0 && t2.errors.length === 0 && t.external.length === 0, "오류·바깥 요청 0 " + t.errors.concat(t2.errors).join("|").slice(0, 300));
await t.close(); stop();
