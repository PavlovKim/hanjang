// 표 편집기 「AI로 만들기…」(공용 FxAI 창, kind "table") 시험: node test/sheet-ai.test.mjs
// 우클릭 메뉴 · Ctrl+Shift+A → 창 → 가짜 aiDelta/aiReply → 「넣기」/「선택 바꾸기」 → 칸 채움(수식 포함) · 한 번에 되돌리기 · 저장 후 다시 열기
import { open, stop } from "./lib.mjs";
import fs from "node:fs"; import path from "node:path";
import { createRequire } from "node:module"; import { fileURLToPath } from "node:url";
const require = createRequire(import.meta.url);
const ExcelJS = require("../build/node_modules/exceljs");
const HERE = path.dirname(fileURLToPath(import.meta.url));
let fails = 0;
const ok = (c, msg) => { console.log((c ? "  ✓ " : "  ✗ ") + msg); if (!c) fails++; };
const eq = (a, b, msg) => ok(JSON.stringify(a) === JSON.stringify(b), `${msg} (${JSON.stringify(a)}${JSON.stringify(a) === JSON.stringify(b) ? "" : " ≠ " + JSON.stringify(b)})`);

const t = await open("blank.xlsx"); const P = t.page;
const S = (fn, ...a) => P.evaluate(fn, ...a);
const text = (a) => S((a) => window.__fxSheet.text(a), a), raw = (a) => S((a) => window.__fxSheet.raw(a), a);
// 가짜 확장: state · models 응답, gen 에는 조각 두 번 + 끝
const fake = (answer) => S((answer) => {
  window.__gen = null;
  window.__onMsg = (m) => {
    if (m.type !== "ai") return;
    const r = (x) => setTimeout(() => window.postMessage({ type: "aiReply", id: m.id, ...x }, "*"), 5);
    if (m.op === "state") r({ current: { provider: "x", model: "" }, providers: [{ id: "x", name: "가짜", ready: true }] });
    else if (m.op === "models") r({ models: [{ id: "", name: "기본" }] });
    else if (m.op === "gen") { window.__gen = m; const h = Math.floor(answer.length / 2); setTimeout(() => window.postMessage({ type: "aiDelta", id: m.id, text: answer.slice(0, h) }, "*"), 5); setTimeout(() => window.postMessage({ type: "aiDelta", id: m.id, text: answer.slice(h) }, "*"), 10); setTimeout(() => window.postMessage({ type: "aiReply", id: m.id }, "*"), 40); }
    else r({});
  };
}, answer);
const run = async (ask, btn) => { await P.fill(".fxai textarea >> nth=0", ask); await P.click('.fxai .fxai-foot button:has-text("만들기")'); await P.waitForFunction(() => /다 만들었습니다/.test(document.querySelector(".fxai-msg")?.textContent || "")); await P.click(`.fxai .fxai-foot button:has-text("${btn}")`); await P.waitForTimeout(50); };

console.log("[1] 우클릭 메뉴 → 창 → 넣기(빈 칸부터, 수식 포함)");
await fake("품목\t수량\t단가\t금액\n사과\t3\t1000\t=B2*C2\n배\t2\t2500\t=B3*C3");
await S(() => window.__fxSheet.select("B2"));
{ const p = await S(() => window.__fxSheet.rect("B2")); await P.mouse.click(p.x, p.y, { button: "right" }); }
ok(await P.isVisible('.fx-menu .fx-item:has-text("AI로 만들기…")'), "우클릭 메뉴에 「AI로 만들기…」");
await P.click('.fx-menu .fx-item:has-text("AI로 만들기…")');
await P.waitForSelector(".fxai"); ok(true, "FxAI 창이 뜸");
ok(/선택한 글 없음/.test(await P.textContent(".fxai-sel")), "빈 칸이면 선택 없음");
await P.waitForFunction(() => document.querySelector(".fxai select")?.options.length > 0);
await run("과일 표", "넣기");
ok(!(await P.$(".fxai")), "넣으면 창 닫힘");
const gen = await S(() => window.__gen);
ok(gen && /\[지시\]\n과일 표/.test(gen.prompt), "확장에 gen 요청(type ai) 보냄");
eq([await text("B2"), await text("E2"), await raw("E3"), await text("E3"), await text("E4")], ["품목", "금액", "=C3*D3", "3000", "5000"], "B2 부터 표 · 수식(표 안 참조를 놓은 자리로 옮김)");
eq(await S(() => window.__fxSheet.sel()).then((s) => [s.r1, s.c1, s.r2, s.c2]), [1, 1, 3, 4], "넣은 범위 고름");
await P.keyboard.press("Control+z");
eq([await text("B2"), await text("E4")], ["", ""], "Ctrl+Z 한 번에 모두 되돌림");
await P.keyboard.press("Control+y");

console.log("[2] VS Code 단축키 흉내(aiOpen → Fx.aiAdapter) · 고른 범위 바꾸기 · 아래에 넣기");
await S(() => window.__fxSheet.select("B3:B4"));
await fake("APPLE\nPEAR");
await S(() => window.postMessage({ type: "aiOpen" }, "*")); await P.waitForSelector(".fxai");
ok(/선택한 글 \d+자.*사과/.test(await P.textContent(".fxai-sel")), "고른 범위가 selection 으로 " + await P.textContent(".fxai-sel"));
await P.waitForFunction(() => document.querySelector(".fxai select")?.options.length > 0);
await run("영어로", "선택 바꾸기");
eq([await text("B3"), await text("B4"), await text("E3")], ["APPLE", "PEAR", "3000"], "선택한 칸만 바꿈");
const sel = await S(() => window.__fxSheet.sel()); eq([sel.r1, sel.r2, sel.c1], [2, 3, 1], "바꾼 범위");
await fake("감\t5\t800\t=C5*D5");
await S(() => window.postMessage({ type: "aiOpen" }, "*")); await P.waitForFunction(() => document.querySelector(".fxai select")?.options.length > 0);
await run("한 줄 더", "커서 뒤에 넣기");
eq([await text("B5"), await text("E5")], ["감", "4000"], "커서 뒤 = 고른 범위 바로 아래 행부터");
await P.keyboard.press("Control+z"); eq(await text("B5"), "", "되돌리기 한 번");
await P.keyboard.press("Control+y");

console.log("[3] 저장 → 다시 열기");
const bytes = await t.save("out/sheet-ai.xlsx");
ok((await t.dirtyCount()) > 0, "dirty 표시");
const wb = new ExcelJS.Workbook(); await wb.xlsx.load(bytes); const ws = wb.getWorksheet(1);
eq([ws.getCell("B3").value, ws.getCell("E5").value && ws.getCell("E5").value.formula, ws.getCell("E5").value && ws.getCell("E5").value.result], ["APPLE", "C5*D5", 4000], "저장된 값 · 수식");
ok(t.errors.length === 0, "페이지 오류 없음 " + t.errors.join("\n")); ok(t.external.length === 0, "바깥 요청 0");
await t.close();
fs.copyFileSync(path.join(HERE, "out", "sheet-ai.xlsx"), path.join(HERE, "samples", "zz-sheet-ai.xlsx"));
const t2 = await open("zz-sheet-ai.xlsx");
eq([await t2.page.evaluate(() => window.__fxSheet.text("B4")), await t2.page.evaluate(() => window.__fxSheet.text("E5"))], ["PEAR", "4000"], "다시 열어도 남음");
await t2.close(); fs.unlinkSync(path.join(HERE, "samples", "zz-sheet-ai.xlsx")); stop();
console.log(fails ? `\n실패 ${fails}개` : "\n모두 통과");
process.exit(fails ? 1 : 0);
