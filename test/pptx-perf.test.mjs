// 큰 파일 성능 시험 — node test/pptx-perf.test.mjs
// 200장 · JPEG 100장(21MB) 덱: 열기 · 축소판(게으른 그리기) · 슬라이드 넘기기 · 고치고 저장 · 메모리를 잰다.
import { open, stop } from "./lib.mjs";
import { validatePptx } from "./pptx-validate.mjs";
import fs from "node:fs"; import path from "node:path"; import { execFileSync } from "node:child_process"; import { fileURLToPath } from "node:url";
const HERE = path.dirname(fileURLToPath(import.meta.url)), OUT = path.join(HERE, "out/pptx-perf");
fs.mkdirSync(OUT, { recursive: true });
let fails = 0;
const ok = (c, m) => { console.log((c ? "  ✓ " : "  ✗ ") + m); if (!c) fails++; };
const BIG = path.join(HERE, "samples/pptx-big.pptx");
if (!fs.existsSync(BIG)) execFileSync("node", [path.join(HERE, "gen/make-pptx-big.mjs")], { stdio: "inherit" });
const MB = (fs.statSync(BIG).size / 1e6).toFixed(1);
const rows = [];
const rec = (k, v, unit = "ms") => { rows.push([k, v, unit]); return v; };

console.log(`열기 (${MB}MB · 200장)`);
let t0 = Date.now();
const t = await open("pptx-big.pptx", { width: 1600, height: 1000 }); const P = t.page;
const tOpen = rec("열기(편집 화면까지)", Date.now() - t0);
const api = (fn, ...a) => P.evaluate(([fn, a]) => { const x = window.__fraxgenState().api; return typeof x[fn] === "function" ? x[fn](...a) : x[fn]; }, [fn, a]);
ok((await api("count")) === 200, "200장");
ok(tOpen < 8000, `열기 ${tOpen}ms (< 8초)`);
await P.waitForTimeout(1500);
const drawn = () => P.evaluate(() => [...document.querySelectorAll(".px-thumb .px-tbox")].filter((b) => b.firstChild).length);
const d0 = rec("처음 그린 축소판", await drawn(), "장");
ok(d0 < 40, `축소판은 보이는 것만 그림 (${d0}장)`);
const imgsAt = () => P.evaluate(() => [...document.querySelectorAll(".px-main-slide image")].filter((i) => /^blob:/.test(i.getAttribute("href") || "")).length);
ok((await imgsAt()) === 2, "첫 슬라이드 그림 2장 표시");

console.log("축소판 끝까지 내리기");
t0 = Date.now();
await P.evaluate(() => { const s = document.querySelector(".px-side"); s.scrollTop = s.scrollHeight; });
await P.waitForFunction(() => { const ts = [...document.querySelectorAll(".px-thumb")]; const last = ts[ts.length - 1]; return last && last.querySelector(".px-tbox").firstChild && last.querySelector("image") && /^blob:/.test(last.querySelector("image").getAttribute("href") || ""); }, null, { timeout: 20000 });
const tScroll = rec("끝까지 내려 마지막 축소판 그림까지", Date.now() - t0);
ok(tScroll < 3000, `끝 축소판 ${tScroll}ms`);
rec("내린 뒤 그린 축소판", await drawn(), "장");

console.log("슬라이드 넘기기");
const times = [];
for (const i of [10, 60, 120, 199, 0]) { t0 = Date.now(); await api("go", i); await P.waitForFunction(() => [...document.querySelectorAll(".px-main-slide image")].filter((q) => /^blob:/.test(q.getAttribute("href") || "")).length === 2, null, { timeout: 10000 }); times.push(Date.now() - t0); }
const tGo = rec("슬라이드 넘기기(그림까지, 최대)", Math.max(...times));
ok(tGo < 1500, `넘기기 ${times.join("/")}ms`);
t0 = Date.now(); for (let i = 0; i < 30; i++) await P.keyboard.press("PageDown"); await P.waitForTimeout(50);
rec("PageDown 30번", Date.now() - t0);
ok((await api("cur")) === 30, "PageDown 30번 → 31번째");

console.log("고치고 저장");
await api("go", 5); await api("selectByName", "TextBox 3"); await api("shapeCmd", "fill", "FFC000");
await api("dupSlide", 5); await api("newSlide");
const heap = await P.evaluate(() => performance.memory ? Math.round(performance.memory.usedJSHeapSize / 1e6) : -1);
rec("JS 힙", heap, "MB");
ok(heap < 600, `메모리 ${heap}MB`);
// 편집기 안 저장 시간만 잰다(실제 확장은 Uint8Array 를 그대로 넘긴다. 시험 도구의 t.save 는 배열 변환에 1분 넘게 걸려 base64 로 가져온다)
const res = await P.evaluate(async () => { const t0 = performance.now(); const b = await window.__fraxgenState().getBytes(); const ms = Math.round(performance.now() - t0); const u = await new Promise((ok) => { const r = new FileReader(); r.onload = () => ok(r.result); r.readAsDataURL(new Blob([b])); }); return { ms, b64: u.slice(u.indexOf(",") + 1) }; });
const bytes = Buffer.from(res.b64, "base64"); fs.writeFileSync(path.join(OUT, "big-edited.pptx"), bytes);
const tSave = rec("저장(바이트 만들기)", res.ms);
rec("저장 크기", +(bytes.length / 1e6).toFixed(1), "MB");
ok(tSave < 8000, `저장 ${tSave}ms`);
ok(Math.abs(bytes.length / 1e6 - +MB) < 3, `크기 그대로 ${MB}MB → ${(bytes.length / 1e6).toFixed(1)}MB (그림 다시 압축 안 함)`);
ok(t.errors.length === 0 && t.external.length === 0, "오류 0 · 바깥 요청 0");
await t.close();
t0 = Date.now();
const v = await validatePptx(bytes, { lo: false });
ok(!v.problems.length && /^202 /.test(v.info.python || ""), "구조 검사 · python-pptx 202장 " + (v.problems[0] || v.info.python));
await stop();
console.log("\n| 항목 | 값 |\n|---|---|\n" + rows.map(([k, v, u]) => `| ${k} | ${v}${u} |`).join("\n"));
fs.writeFileSync(path.join(OUT, "perf.json"), JSON.stringify(rows, null, 1));
console.log(fails ? `실패 ${fails}개` : "모두 통과");
process.exit(fails ? 1 : 0);
