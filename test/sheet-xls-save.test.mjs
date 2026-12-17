// 표 편집기에서 옛 형식(.xls) 고쳐 저장 시험: node test/sheet-xls-save.test.mjs
// styled.xls 열기 → 서식이 보임 → 값 · 수식 · 굵게 · 채우기 · 행 삽입 → xls 로 저장 → LibreOffice 로 xlsx 바꿔 ExcelJS 로 확인
import { open, stop } from "./lib.mjs";
import fs from "node:fs"; import path from "node:path"; import { execFileSync } from "node:child_process";
import { createRequire } from "node:module"; import { fileURLToPath } from "node:url";
const require = createRequire(import.meta.url);
const ExcelJS = require("../build/node_modules/exceljs");
const HERE = path.dirname(fileURLToPath(import.meta.url)), OUT = path.join(HERE, "out", "xls-save");
fs.mkdirSync(OUT, { recursive: true });
let fails = 0;
const ok = (c, msg) => { console.log((c ? "  ✓ " : "  ✗ ") + msg); if (!c) fails++; };
const eq = (a, b, msg) => ok(JSON.stringify(a) === JSON.stringify(b), `${msg} (${JSON.stringify(a)}${JSON.stringify(a) === JSON.stringify(b) ? "" : " ≠ " + JSON.stringify(b)})`);

console.log("[1] 서식 있는 xls 열기");
const t = await open("styled.xls"); const P = t.page;
const S = (fn, ...a) => P.evaluate(fn, ...a);
const text = (a) => S((a) => window.__fxSheet.text(a), a);
eq(await text("A2"), "1,234.50", "숫자 서식 보임");
ok(await S(() => { const c = window.__fxSheet.cur().cells.get(0); return !!(c && c.s && c.s.font && c.s.font.bold); }), "굵은 글꼴 읽음");
ok(await P.isVisible('#tools button[title^="굵게"]'), "서식 도구 줄이 켜짐(xls 도 서식 저장)");
ok(/xls/.test(await S(() => document.getElementById("banner").textContent)), "배너: xls 에 저장 안 되는 것 안내");

console.log("[2] 고치기");
await S(() => window.__fxSheet.select("D2")); await P.keyboard.type("=A2*2"); await P.keyboard.press("Enter");
eq(await text("D2"), "2469", "수식");
await S(() => window.__fxSheet.select("D2")); await P.keyboard.press("Control+b");
await P.click('#tools button[title="채우기 색"]'); await P.click('.fx-swatches span[title="#FFFF00"]');
await S(() => window.__fxSheet.select("A1")); await P.click('#tools button[title="행 삽입(위)"]');
eq(await text("A2"), "제목", "행 삽입으로 밀림");
eq(await S(() => window.__fxSheet.raw("D3")), "=A3*2", "수식도 따라감");

console.log("[3] xls 로 저장 → LibreOffice → ExcelJS");
const bytes = await t.save("out/xls-save/edited.xls");
ok(bytes[0] === 0xd0 && bytes[1] === 0xcf, "OLE(BIFF8) 파일");
execFileSync("soffice", ["-env:UserInstallation=file:///tmp/claude-1000/s/164572206138/scratchpad/lo-xlssave", "--headless", "--convert-to", "xlsx", "--outdir", OUT, path.join(OUT, "edited.xls")], { stdio: "ignore", timeout: 180000 });
const wb = new ExcelJS.Workbook(); await wb.xlsx.readFile(path.join(OUT, "edited.xlsx")); const ws = wb.worksheets[0];
eq(ws.getCell("A2").value, "제목", "값");
ok(ws.getCell("A2").font && ws.getCell("A2").font.bold && ws.getCell("A2").font.size === 14, "원래 글꼴(굵게 14pt) 유지");
eq(ws.getCell("D3").value && ws.getCell("D3").value.formula, "A3*2", "수식 저장");
eq(ws.getCell("D3").value && ws.getCell("D3").value.result, 2469, "수식 값");
ok(ws.getCell("D3").font && ws.getCell("D3").font.bold, "새 굵게");
ok(ws.getCell("D3").fill && /FFFF00/i.test(JSON.stringify(ws.getCell("D3").fill)), "새 채우기 색");
eq(ws.getCell("A3").numFmt, "#,##0.00", "숫자 서식 유지");
ok(ws.getColumn(1).width > 15, "열 너비 유지 " + ws.getColumn(1).width);
ok(Object.keys(ws._merges || {}).length >= 1, "병합 유지");
ok(t.errors.length === 0 && t.external.length === 0, "오류 · 바깥 요청 0 " + t.errors.join("\n"));
await t.close(); stop();
console.log(fails ? `\n실패 ${fails}개` : "\n모두 통과");
process.exit(fails ? 1 : 0);
