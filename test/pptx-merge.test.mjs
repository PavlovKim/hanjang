// pptx 표 칸 합치기 시험 — 끌어 고르기 · Shift+누르기 · 합치기(글 모으기) · 합친 칸 안에 행 넣기 · 나누기 · 저장 · LibreOffice
import { open, stop } from "./lib.mjs";
import fs from "node:fs"; import path from "node:path"; import { execFileSync } from "node:child_process";
import { createRequire } from "node:module"; import { fileURLToPath } from "node:url";
const require = createRequire(import.meta.url);
const JSZip = require("../build/node_modules/jszip");
const HERE = path.dirname(fileURLToPath(import.meta.url)), OUT = path.join(HERE, "out/pptx");
fs.mkdirSync(OUT, { recursive: true });
let fails = 0;
const ok = (c, m) => { console.log((c ? "  ✓ " : "  ✗ ") + m); if (!c) fails++; };
fs.copyFileSync(path.join(HERE, "../ext/media/templates/blank.pptx"), path.join(HERE, "samples/pptx-merge.pptx"));
const t = await open("pptx-merge.pptx", { width: 1600, height: 1000 }); const P = t.page;
const api = (fn, ...a) => P.evaluate(([fn, a]) => { const x = window.__fraxgenState().api; return typeof x[fn] === "function" ? x[fn](...a) : x[fn]; }, [fn, a]);
const cell = (i) => P.locator(".px-stage .px-tbl td").nth(i);
const ctx = async (i, label) => { const b = await cell(i).boundingBox(); await P.mouse.click(b.x + b.width / 2, b.y + b.height / 2, { button: "right" }); await P.waitForTimeout(150); await P.locator(".fx-menu .fx-item", { hasText: label }).first().click(); await P.waitForTimeout(300); };
const type = async (i, s) => { const b = await cell(i).boundingBox(); await P.mouse.dblclick(b.x + b.width / 2, b.y + b.height / 2); await P.waitForTimeout(150); await P.keyboard.insertText(s); await P.keyboard.press("Escape"); await P.waitForTimeout(150); };
const tblXml = async () => { const x = await api("xml", await api("curPath")); return x.slice(x.indexOf("<a:tbl>"), x.indexOf("</a:tbl>") + 8); };

await api("insertTable", 3, 4); await P.waitForTimeout(300);
const TNAME = (await api("sel"))[0];
ok((await P.locator(".px-stage .px-tbl td").count()) === 12, "3×4 표");
await type(0, "가"); await type(5, "나");
// 표를 고른 뒤 (0,0) → (1,1) 끌기
await api("selectByName", TNAME); await P.waitForTimeout(150);
{ const a = await cell(0).boundingBox(), b = await cell(5).boundingBox();
  await P.mouse.move(a.x + 10, a.y + 10); await P.mouse.down(); await P.mouse.move(b.x + 10, b.y + 10, { steps: 6 }); await P.mouse.up(); await P.waitForTimeout(150); }
let cs = await api("cellSel"); ok(cs && cs.r1 === 0 && cs.c1 === 0 && cs.r2 === 1 && cs.c2 === 1, "끌어서 칸 2×2 고름 " + JSON.stringify(cs));
ok((await P.locator(".px-stage .px-tbl td.px-cellsel").count()) === 4, "고른 칸 4개 표시");
await t.shot("out/pptx/merge-1-sel.png");
await ctx(0, "칸 합치기");
let x = await tblXml();
ok(/<a:tc gridSpan="2" rowSpan="2">/.test(x), "왼쪽 위 칸 gridSpan=2 rowSpan=2");
ok((x.match(/hMerge="1"/g) || []).length === 2 && (x.match(/vMerge="1"/g) || []).length === 2, "가려진 칸 hMerge·vMerge");
ok((await P.locator(".px-stage .px-tbl td").count()) === 9, "화면 칸 12→9");
const td0 = await cell(0).evaluate((e) => ({ cs: e.colSpan, rs: e.rowSpan, t: e.innerText.replace(/\s+/g, "") }));
ok(td0.cs === 2 && td0.rs === 2 && td0.t === "가나", "합친 칸 하나에 글 모음: " + JSON.stringify(td0));
await t.shot("out/pptx/merge-2-merged.png");
// Shift+누르기로 오른쪽 두 칸(0,2)-(0,3) 합치기
{ const a = await cell(1).boundingBox(); await P.mouse.click(a.x + 10, a.y + 10); const b = await cell(2).boundingBox(); await P.keyboard.down("Shift"); await P.mouse.click(b.x + 10, b.y + 10); await P.keyboard.up("Shift"); await P.waitForTimeout(150); }
cs = await api("cellSel"); ok(cs && cs.r1 === 0 && cs.c1 === 2 && cs.c2 === 3, "Shift+누르기로 범위 " + JSON.stringify(cs));
await ctx(1, "칸 합치기");
ok((await P.locator(".px-stage .px-tbl td").count()) === 8, "둘째 합치기 → 8칸");
// 합친 칸 안쪽(0번 행 아래)에 행 넣기 → 세로 합친 칸이 늘어남
await ctx(0, "아래에 행 삽입");
x = await tblXml();
ok((x.match(/<a:tr /g) || []).length === 4 && /<a:tc gridSpan="2" rowSpan="3">/.test(x), "합친 칸 안에 행 넣으면 rowSpan 3");
await t.shot("out/pptx/merge-3-row.png");
// 나누기
await ctx(0, "칸 나누기");
x = await tblXml();
ok(!/rowSpan="3"/.test(x) && /<a:tc gridSpan="2">/.test(x), "왼쪽 칸 나눔 · 오른쪽 위 합친 칸은 그대로");
await P.keyboard.press("Control+z"); await P.waitForTimeout(300);
ok(/rowSpan="3"/.test(await tblXml()), "Ctrl+Z 로 나누기 되돌림");
await t.shot("out/pptx/merge-4.png");
const bytes = await t.save("out/pptx/merge.pptx"); await t.close(); fs.unlinkSync(path.join(HERE, "samples/pptx-merge.pptx"));
const zip = await JSZip.loadAsync(bytes); const sx = await zip.file("ppt/slides/slide1.xml").async("string");
ok(/rowSpan="3"/.test(sx) && /hMerge="1"/.test(sx), "저장본에 합친 칸");
ok(t.errors.length === 0 && t.external.length === 0, "오류·바깥 요청 0");
try {
  execFileSync("soffice", ["--headless", "--convert-to", "pdf", "--outdir", OUT, path.join(OUT, "merge.pptx")], { stdio: "pipe", timeout: 180000 });
  execFileSync("pdftoppm", ["-png", "-r", "40", "-f", "1", "-l", "1", path.join(OUT, "merge.pdf"), path.join(OUT, "merge-lo")]);
  ok(fs.readdirSync(OUT).some((f) => f.startsWith("merge-lo")), "LibreOffice 변환");
} catch (e) { ok(false, "LibreOffice 변환 " + e.message); }
stop();
console.log(fails ? `실패 ${fails}` : "모두 통과");
if (fails) process.exitCode = 1;
