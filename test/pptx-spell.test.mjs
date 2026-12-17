// pptx 맞춤법 검사 시험 — node test/pptx-spell.test.mjs
// 영어(nspell + hunspell 사전, 웹 워커) · 한국어(자주 틀리는 말 목록) · 물결 밑줄 · 우클릭 고치기 · F7 검사 창 · 사전에 추가 · 끄기
import { open, stop } from "./lib.mjs";
import fs from "node:fs"; import path from "node:path"; import { execFileSync } from "node:child_process"; import { createRequire } from "node:module"; import { fileURLToPath } from "node:url";
const require = createRequire(import.meta.url);
const JSZip = require("../build/node_modules/jszip");
JSZip.defaults.date = new Date(Date.UTC(2026, 0, 1));   // 견본을 다시 만들어도 바이트가 같게(zip 안 시각 고정)
const HERE = path.dirname(fileURLToPath(import.meta.url)), SAM = path.join(HERE, "samples");
let fails = 0;
const ok = (c, m) => { console.log((c ? "  ✓ " : "  ✗ ") + m); if (!c) fails++; };
execFileSync("node", [path.join(HERE, "gen/make-pptx-features.mjs")]);
{
  const z = await JSZip.loadAsync(fs.readFileSync(path.join(SAM, "pptx-features.pptx")));
  const tb = (id, y, t) => `<p:sp><p:nvSpPr><p:cNvPr id="${id}" name="철자 ${id}"/><p:cNvSpPr txBox="1"/><p:nvPr/></p:nvSpPr><p:spPr><a:xfrm><a:off x="600000" y="${y}"/><a:ext cx="9000000" cy="500000"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom><a:noFill/></p:spPr><p:txBody><a:bodyPr wrap="square"/><a:lstStyle/><a:p><a:r><a:rPr lang="ko-KR" sz="2000"/><a:t>${t}</a:t></a:r></a:p></p:txBody></p:sp>`;
  let s1 = await z.file("ppt/slides/slide1.xml").async("string"); s1 = s1.replace("</p:spTree>", tb(80, 6300000, "This sentense has a mistaek. 내일 할께요. NASA iPhone http://x.io") + "</p:spTree>"); z.file("ppt/slides/slide1.xml", s1);
  let s3 = await z.file("ppt/slides/slide3.xml").async("string"); s3 = s3.replace("</p:spTree>", tb(81, 6000000, "Please recieve the report. 몇일 뒤에 봬요.") + "</p:spTree>"); z.file("ppt/slides/slide3.xml", s3);
  fs.writeFileSync(path.join(SAM, "pptx-spell.pptx"), await z.generateAsync({ type: "nodebuffer", compression: "DEFLATE" }));
}
const t = await open("pptx-spell.pptx", { width: 1600, height: 1000 }); const P = t.page;
const api = (fn, ...a) => P.evaluate(([fn, a]) => { const x = window.__fraxgenState().api; return typeof x[fn] === "function" ? x[fn](...a) : x[fn]; }, [fn, a]);
const xml = (p) => api("xml", p || "ppt/slides/slide1.xml");
const wait = (ms = 300) => P.waitForTimeout(ms);

console.log("입력할 때 맞춤법 표시(물결 밑줄)");
await P.evaluate(() => localStorage.removeItem("fxdocx-spell-personal"));
let errs = await api("spellWait"); await wait();
ok(errs.includes("sentense") && errs.includes("mistaek") && errs.some((w) => /^할께/.test(w)), "틀린 말 찾음 " + errs.join(","));
ok(!errs.some((w) => /NASA|iPhone|x\.io|This|has/.test(w)), "대문자 약어 · 낙타 표기 · 주소 · 맞는 말은 건너뜀");
ok(await P.locator(".px-sperr").count() >= 3, "빨간 물결 밑줄 " + await P.locator(".px-sperr").count());
const under = async (k) => { const i = errs.indexOf(k); const b = await P.locator(`.px-sperr[data-k="${i}"]`).first().boundingBox(); return { x: b.x + b.width / 2, y: b.y + b.height / 2 }; };

console.log("우클릭 → 고칠 말");
let q = await under("mistaek"); await P.mouse.click(q.x, q.y, { button: "right" }); await wait(500);
ok(await P.locator(".px-menu .fx-item", { hasText: /^mistake$/ }).count() === 1, "제안에 mistake");
await P.locator(".px-menu .fx-item", { hasText: /^mistake$/ }).click(); await wait();
ok(/This sentense has a mistake\. 내일/.test(await xml()), "mistaek → mistake (글 서식 그대로)");
errs = await api("spellWait"); await wait();
q = await under(errs.find((w) => /^할께/.test(w))); await P.mouse.click(q.x, q.y, { button: "right" }); await wait(300);
await P.locator(".px-menu .fx-item", { hasText: /^할게(요)?$/ }).click(); await wait();
ok(/내일 할게요/.test(await xml()), "할께 → 할게 (한국어 목록)");
errs = await api("spellWait"); await wait();
q = await under("sentense"); await P.mouse.click(q.x, q.y, { button: "right" }); await wait(300);
await P.locator(".px-menu .fx-item", { hasText: "사전에 추가" }).click(); await wait();
errs = await api("spellWait");
ok(!errs.includes("sentense") && await P.evaluate(() => JSON.parse(localStorage.getItem("fxdocx-spell-personal") || "[]").includes("sentense")), "사전에 추가 → 밑줄 없어짐 · 개인 사전(docx 와 공유)에 저장");
await api("undo"); await wait(); ok(/할께요/.test(await xml()), "실행 취소 한 번 → 되돌림"); await api("redo"); await wait();

console.log("F7 맞춤법 검사 창(문서 전체)");
await P.locator(".px-main").click({ position: { x: 5, y: 5 } });
await P.keyboard.press("F7"); await wait(800);
ok(await P.locator(".px-spdlg").count() === 1, "F7 → 검사 창");
ok((await P.locator(".px-spword").textContent()) === "recieve" && (await api("cur")) === 2, "다음 틀린 말: 3번 슬라이드 recieve");
ok((await P.locator(".px-splist option").first().textContent()) === "receive", "첫 제안 receive");
await P.locator(".px-spdlg button", { hasText: /^바꾸기$/ }).click(); await wait(600);
ok(/Please receive the report/.test(await xml("ppt/slides/slide3.xml")), "바꾸기 → receive");
ok((await P.locator(".px-spword").textContent()) === "몇일", "다음: 몇일");
await P.locator(".px-spdlg button", { hasText: /^바꾸기$/ }).click(); await wait(600);
ok(/며칠 뒤에 봬요/.test(await xml("ppt/slides/slide3.xml")), "몇일 → 며칠");
ok(/마쳤습니다/.test(await P.locator(".px-spword").textContent()), "끝 — 「맞춤법 검사를 마쳤습니다」");
await P.locator(".px-spdlg button", { hasText: "닫기" }).click(); await wait();

console.log("끄기 · 오프라인");
await api("go", 0); await api("spellToggle", false); await wait(300);
ok(await P.locator(".px-sperr").count() === 0, "끄면 밑줄 없음");
ok(t.errors.length === 0 && t.external.length === 0, "오류 0 · 바깥 요청 0 " + t.errors.slice(0, 2).join(" | ") + t.external.join(","));
await t.close(); await stop();
console.log(fails ? `실패 ${fails}개` : "모두 통과");
process.exit(fails ? 1 : 0);
