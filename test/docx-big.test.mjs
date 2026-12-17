// 큰 문서(약 200쪽) 성능: 열기 · 글자 입력(연달아 10자 · 한 자 반영) · 저장 시간 재기 + 저장본이 멀쩡한지
import { open, stop } from "./lib.mjs";
import JSZip from "../build/node_modules/jszip/lib/index.js";
import { execSync } from "node:child_process";
const ok = (c, m) => { console.log((c ? "통과 " : "실패 ") + m); if (!c) process.exitCode = 1; };
execSync("node test/gen/make-big.mjs");
const t0 = Date.now(); const t = await open("big200.docx"); const p = t.page; const tOpen = Date.now() - t0;
const pages = await p.locator(".layout-page").count();
ok(pages >= 180, `쪽 ${pages}개`); ok(tOpen < 20000, `열기 ${tOpen}ms (< 20초)`);
await p.waitForTimeout(1000);
const fst = p.getByText("2026-09-07").first(); const bb = await fst.boundingBox(); await p.mouse.click(bb.x + bb.width - 2, bb.y + bb.height / 2);
// 한 자 반영 시간: 키를 누르고 쪽 화면에 그 글자가 나타날 때까지
const one = [];
for (const ch of "가나다라마") {
  const s = Date.now(); await p.keyboard.insertText(ch);
  await p.waitForFunction((c) => [...document.querySelectorAll(".layout-page:first-child .layout-run-text")].some((e) => e.textContent.includes("2026-09-07") && e.textContent.includes(c)) || document.querySelector(".layout-page").innerText.includes("2026-09-07" ) && document.querySelector(".layout-page").innerText.split("2026-09-07")[1].slice(0, 12).includes(c), ch, { timeout: 15000 });
  one.push(Date.now() - s);
}
const med = one.slice().sort((a, b) => a - b)[2];
ok(med < 1000, `한 자 화면 반영 ${one.join(" ")}ms (가운데값 ${med} < 1초)`);
// 페이지 안에서 잰 한 자 반영 시간(입력 이벤트 → 쪽 화면에 글자가 들어간 순간, 시험 도구 왕복 제외)
await p.evaluate(() => {
  window.__lat = []; let t0 = 0;
  document.addEventListener("beforeinput", () => { t0 = performance.now(); }, true);
  new MutationObserver(() => { if (t0 && document.querySelector(".layout-page").textContent.includes("2026-09-07" + window.__typed)) { window.__lat.push(Math.round(performance.now() - t0)); t0 = 0; } })
    .observe(document.querySelector(".layout-page").parentElement, { subtree: true, childList: true, characterData: true });
});
let typed = "가나다라마";
for (const ch of "바사아자차카타파하거") { typed += ch; await p.evaluate((s) => { window.__typed = s; }, typed); await p.keyboard.insertText(ch); await p.waitForTimeout(400); }
const lat = await p.evaluate(() => window.__lat), latMed = lat.slice().sort((a, b) => a - b)[lat.length >> 1];
ok(lat.length === 10 && latMed < 150, `한 자 반영(페이지 안) ${lat.join(" ")}ms (가운데값 ${latMed} < 150ms, 목표 0.1초)`);
const k0 = Date.now(); await p.keyboard.type("abcdefghij", { delay: 0 });
await p.waitForFunction(() => document.querySelector(".layout-page").innerText.includes("abcdefghij"), null, { timeout: 30000 });
const tType = Date.now() - k0; ok(tType < 4000, `연달아 10자 입력·반영 ${tType}ms (< 4초)`);
// 위치만 밀린 쪽(다시 그리지 않고 위치값만 옮긴 쪽)을 눌러 쳐도 제자리에 들어가는가
const tgt = await p.evaluate(() => { const pg = document.querySelectorAll(".layout-page")[2]; const sp = [...pg.querySelectorAll(".layout-run-text")].find((e) => e.textContent.trim().length >= 6 && !/\d{4}-\d\d/.test(e.textContent));
  sp.scrollIntoView({ block: "center" }); const r = sp.getBoundingClientRect(); return { x: r.right - 1, y: r.top + r.height / 2, text: sp.textContent }; });
await p.waitForTimeout(400);
const tr = await p.evaluate((t) => { const sp = [...document.querySelectorAll(".layout-page")[2].querySelectorAll(".layout-run-text")].find((e) => e.textContent === t); const r = sp.getBoundingClientRect(); return { x: r.right - 1, y: r.top + r.height / 2 }; }, tgt.text);
const sel0 = await p.evaluate(() => window.__fxDocx.view.state.selection.from);
await p.mouse.click(tr.x, tr.y);
// 사람처럼: 누른 자리로 커서가 옮겨진 뒤에 친다(누르자마자 수 ms 안에 치면 라이브러리가 커서를 옮기기 전이라 옛 자리에 들어간다)
await p.waitForFunction((s0) => window.__fxDocx.view.state.selection.from !== s0, sel0, { timeout: 5000 }).catch(() => {});
await p.keyboard.insertText("쪽셋"); await p.waitForTimeout(500);
const pm3 = await p.evaluate(() => window.__fxDocx.view.state.doc.textBetween(Math.max(0, window.__fxDocx.view.state.selection.from - 30), window.__fxDocx.view.state.selection.from));
ok(pm3.endsWith(tgt.text.trimEnd().slice(-6) + "쪽셋") || pm3.endsWith(tgt.text.slice(-6) + "쪽셋"), `밀린 쪽(3쪽) 글 끝을 눌러 친 글자가 제자리에 「…${pm3.slice(-14)}」`);
ok(await p.evaluate(() => document.querySelectorAll(".layout-page")[2].textContent.includes("쪽셋")), "3쪽 화면에도 들어감");
// 번호 목록: 앞에 항목을 끼우면 뒤 항목 번호가 따라 바뀐다(목록 문단도 캐시하므로)
const btn = (label) => p.locator(`.ep-root button[aria-label="${label}"], .ep-root button[title="${label}"]`).first();
await p.keyboard.press("End"); await p.keyboard.press("Enter"); await p.keyboard.type("목록가"); await btn("번호 매기기 목록").click(); await p.waitForTimeout(200);
await p.keyboard.press("Enter"); await p.keyboard.type("목록나"); await p.keyboard.press("Enter"); await p.keyboard.type("목록다"); await p.waitForTimeout(600);
const mk = () => p.evaluate(() => { const o = {}; for (const e of document.querySelectorAll(".layout-paragraph")) { const m = /^\s*(\S+?)\s*(목록[가-힣]+)$/.exec(e.textContent.trim()); if (m) o[m[2]] = m[1]; } return o; });
const m1 = await mk();
await p.getByText("목록가", { exact: true }).first().click(); await p.keyboard.press("End"); await p.keyboard.press("Enter"); await p.keyboard.type("목록끼움"); await p.waitForTimeout(700);
const m2 = await mk();
ok(m1["목록가"] === "1." && m1["목록나"] === "2." && m1["목록다"] === "3." && m2["목록끼움"] === "2." && m2["목록나"] === "3." && m2["목록다"] === "4.", `번호 목록 끼우면 뒤 번호 바뀜 ${JSON.stringify(m1)} → ${JSON.stringify(m2)}`);
const s0 = Date.now(); const b = await t.save("out/docx-big.docx"); const tSave = Date.now() - s0;
ok(tSave < 20000, `저장 ${tSave}ms (< 20초)`);
const x = await (await JSZip.loadAsync(b)).file("word/document.xml").async("string");
ok(x.includes("가나다라마바사아자차카타파하거abcdefghij"), "입력한 글자 저장됨");
ok(x.includes("쪽셋") && /목록가[\s\S]*목록끼움[\s\S]*목록나[\s\S]*목록다/.test(x), "밀린 쪽에 친 글자 · 끼운 목록 항목 저장됨");
ok((x.match(/<w:tbl>/g) || []).length === 8 * 40, "표 320개 그대로");
ok(t.errors.length === 0 && t.external.length === 0, "오류·바깥 요청 0 " + t.errors.slice(0, 2).join("|"));
console.log(`성능 요약: 쪽 ${pages} · 열기 ${tOpen}ms · 한 자(왕복 포함) ${med}ms · 한 자(페이지 안) ${latMed}ms · 10자 ${tType}ms · 저장 ${tSave}ms`);
await t.close(); stop();
