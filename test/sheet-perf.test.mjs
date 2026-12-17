// 큰 표 성능 시험: node test/sheet-perf.test.mjs   (시료가 없으면 test/gen/make-big-sheet.cjs 로 만든다)
// 100,000행 × 30열(수식 10만 개) — 열기 · 맨 끝까지 내리기 · 고치기(다시 계산) · 저장 시간 재기
import { open, stop } from "./lib.mjs";
import { ensureBig } from "./gen/ensure-big.mjs"; ensureBig("big100k");
import fs from "node:fs"; import path from "node:path"; import { execFileSync } from "node:child_process";
import { createRequire } from "node:module"; import { fileURLToPath } from "node:url";
const require = createRequire(import.meta.url);
const HERE = path.dirname(fileURLToPath(import.meta.url)), SAMPLE = path.join(HERE, "samples", "big100k.xlsx");
let fails = 0;
const ok = (c, msg) => { console.log((c ? "  ✓ " : "  ✗ ") + msg); if (!c) fails++; };
const LIM = { open: 30000, scroll: 1500, edit: 1500, save: 15000 };   // 넘으면 실패(ms) — 저장은 큰 시트 직접 쓰기 뒤 약 5~8초(부하 30 안팎), 다시 느려지면 잡도록 15초
if (!fs.existsSync(SAMPLE)) execFileSync("node", [path.join(HERE, "gen", "make-big-sheet.cjs")], { stdio: "inherit" });

const t0 = Date.now();
const t = await open("big100k.xlsx", { query: process.env.PERF_Q || "" }); const P = t.page;
const tOpen = Date.now() - t0;
const S = (fn, ...a) => P.evaluate(fn, ...a);
const text = (a) => S((a) => window.__fxSheet.text(a), a);
ok(tOpen < LIM.open, `열기(첫 화면) ${tOpen}ms`);
// 큰 시트는 첫 화면 뒤 나머지 행을 뒤에서 읽는다 — 다 읽을 때까지 기다려 잰다
await P.waitForFunction(() => window.__msgs.some((m) => /나머지 행 다 읽음/.test(m.msg || "")) || !window.__msgs.some((m) => /나머지 행 뒤에서 읽기 시작/.test(m.msg || "")), null, { timeout: 60000 });
const tFull = Date.now() - t0;
ok(tFull < LIM.open, `열기(다 읽음) ${tFull}ms`);
ok(await S(() => window.__fxSheet.book.sheets[0].cells.size) === 3000030, "칸 3,000,030개 다 들어옴");
ok(await text("AD2") === String(Array.from({ length: 26 }, (_, j) => (31 + j * 17) % 1000).reduce((a, b) => a + b, 0)), "수식 값 " + await text("AD2"));

// 맨 끝(Ctrl+End) · 스크롤 여러 번
let ts = Date.now();
await S(() => window.__fxSheet.select("A2")); await P.keyboard.press("Control+End");
await S(() => new Promise((ok) => requestAnimationFrame(() => requestAnimationFrame(ok))));
const tEnd = Date.now() - ts;
ok(await P.inputValue(".xs-name") === "AD100001", `Ctrl+End → ${await P.inputValue(".xs-name")} ${tEnd}ms`);
ok(tEnd < LIM.scroll, `맨 끝 이동 ${tEnd}ms`);
ts = Date.now();
for (let i = 0; i < 20; i++) { await P.mouse.wheel(0, -3000); await S(() => new Promise((ok) => requestAnimationFrame(ok))); }
const tWheel = (Date.now() - ts) / 20;
ok(tWheel < 200, `휠 한 번 평균 ${tWheel.toFixed(0)}ms`);
ok(await S(() => document.querySelectorAll(".xs-txts .t").length) > 100, "보이는 칸 그려짐");

// 고치기: 숫자 하나 → 그 행 합계 다시 계산
ts = Date.now();
await S(() => window.__fxSheet.select("D50000")); await P.keyboard.type("5000"); await P.keyboard.press("Enter");
const after = await text("AD50000"); const tEdit = Date.now() - ts;
const base = Array.from({ length: 26 }, (_, j) => (49999 * 31 + j * 17) % 1000).reduce((a, b) => a + b, 0) - (49999 * 31) % 1000 + 5000;
ok(after === String(base), `고친 뒤 합계 ${after}`);
ok(tEdit < LIM.edit, `고치기 · 다시 계산 ${tEdit}ms`);
// 여러 칸 지우기(10만 칸)
ts = Date.now();
await S(() => window.__fxSheet.select("E2:H25001")); await P.keyboard.press("Delete"); await text("AD2");
const tDel = Date.now() - ts; ok(tDel < 5000, `10만 칸 지우기 ${tDel}ms`);
await P.keyboard.press("Control+z");

// 저장: 편집기 안에서 걸린 시간만 잰다(하네스가 바이트를 node 로 옮기는 시간은 빼고)
const sv = await S(() => new Promise((ok) => { const t0 = performance.now(), prev = window.__onMsg; window.__onMsg = (m) => { if (m.type === "bytes" && m.id === 77) { window.__onMsg = prev; window.__saved = m.bytes; ok({ ms: Math.round(performance.now() - t0), n: m.bytes.length || m.bytes.byteLength }); } }; window.postMessage({ type: "getBytes", id: 77 }, "*"); }));
const tSave = sv.ms;
const stages = (await t.msgs()).filter((m) => /^저장 단계/.test(m.msg || "")).map((m) => m.msg.replace("저장 단계 ", ""));
console.log("  저장 단계: " + stages.join(" · "));
ok(stages.some((x) => /큰 시트 칸 직접 쓰기/.test(x)), "큰 시트는 칸을 직접 씀(ExcelJS 셀 객체 300만 개를 만들지 않음)");
ok(tSave < LIM.save, `저장 ${tSave}ms (${(sv.n / 1048576).toFixed(1)}MB)`);
ok(await S(async () => { const z = await JSZip.loadAsync(window.__saved); const sx = await z.file("xl/worksheets/sheet1.xml").async("string"); return /<c r="AD100001"[^>]*><f>SUM\(D100001:AC100001\)<\/f>/.test(sx); }), "마지막 행 수식 저장");
ok(t.errors.length === 0 && t.external.length === 0, "오류 · 바깥 요청 0 " + t.errors.join("\n"));
console.log(`\n  결과: 열기 ${tOpen}ms(다 읽음 ${tFull}ms) · 맨 끝 ${tEnd}ms · 휠 ${tWheel.toFixed(0)}ms · 고치기 ${tEdit}ms · 10만 칸 지우기 ${tDel}ms · 저장 ${tSave}ms`);
await t.close(); stop();
console.log(fails ? `\n실패 ${fails}개` : "\n모두 통과");
process.exit(fails ? 1 : 0);
