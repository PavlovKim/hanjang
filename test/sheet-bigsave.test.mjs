// 큰 시트 직접 쓰기 시험: node test/sheet-bigsave.test.mjs
// 칸이 많은 시트는 sheetData 를 ExcelJS 셀 객체 없이 직접 쓴다. 시료 전부를 작은 문턱(sheetBigSave=0)으로 강제해
// ExcelJS 로 쓴 결과와 칸마다(주소 · 서식 풀어 쓴 것 · 종류 · 수식 · 값 · 행 높이/숨김) 같은지 비교하고 구조 검사를 돌린다.
// 큰 파일(10만 행 × 30열)도 두 길로 저장해 300만 칸을 하나씩 비교하고 시간을 잰다.
import fs from "node:fs"; import path from "node:path"; import { createRequire } from "node:module"; import { fileURLToPath } from "node:url";
import { open, stop } from "./lib.mjs";
import { ensureBig } from "./gen/ensure-big.mjs"; ensureBig("big20k", "big100k");
import { checkOoxml, loRoundtrip, openpyxlCheck } from "./sheet-ooxml.mjs";
const require = createRequire(import.meta.url);
const JSZip = require("../build/node_modules/jszip");
const ROOT = path.join(path.dirname(fileURLToPath(import.meta.url)), "..");
let fails = 0;
const ok = (c, msg) => { console.log((c ? "  ✓ " : "  ✗ ") + msg); if (!c) fails++; };

const unesc = (t) => t.replace(/&(lt|gt|quot|apos|amp);/g, (m, e) => ({ lt: "<", gt: ">", quot: '"', apos: "'", amp: "&" })[e]);
// 저장한 xlsx → 시트마다 [행 목록, 칸 목록](서식은 번호 대신 풀어 쓴 글)
async function cellsOf(buf) {
  const z = await JSZip.loadAsync(buf);
  const sst = []; const sx = z.file("xl/sharedStrings.xml"); if (sx) { const s = await sx.async("string"); for (const m of s.matchAll(/<si>([\s\S]*?)<\/si>/g)) sst.push(unesc([...m[1].matchAll(/<t\b[^>]*>([^<]*)<\/t>/g)].map((x) => x[1]).join(""))); }
  const st = await z.file("xl/styles.xml").async("string");
  const sect = (tag) => { const m = new RegExp(`<${tag}\\b[^>]*>([\\s\\S]*?)</${tag}>`).exec(st); return m ? m[1] : ""; };
  const items = (x, tag) => [...x.matchAll(new RegExp(`<${tag}\\b[^>]*?(?:/>|>[\\s\\S]*?</${tag}>)`, "g"))].map((m) => m[0]);
  const fonts = items(sect("fonts"), "font"), fills = items(sect("fills"), "fill"), borders = items(sect("borders"), "border"), xfs = items(sect("cellXfs"), "xf");
  const nf = new Map([...sect("numFmts").matchAll(/<numFmt numFmtId="(\d+)" formatCode="([^"]*)"/g)].map((m) => [m[1], m[2]]));
  const at = (x, a) => (new RegExp(`\\b${a}="([^"]*)"`).exec(x) || [])[1];
  const sty = (i) => { const x = xfs[i] || ""; const id = at(x, "numFmtId") || "0"; return [nf.get(id) || id, fonts[+at(x, "fontId") || 0], fills[+at(x, "fillId") || 0], borders[+at(x, "borderId") || 0], (/<alignment\b[^>]*\/>/.exec(x) || [""])[0], (/<protection\b[^>]*\/>/.exec(x) || [""])[0]].join("|"); };
  const sheets = Object.keys(z.files).filter((n) => /^xl\/worksheets\/sheet\d+\.xml$/.test(n)).sort();
  const out = {};
  for (const n of sheets) {
    const x = await z.file(n).async("string");
    const rows = [], cells = [];
    for (const m of x.matchAll(/<row\b([^>]*?)(\/>|>)/g)) rows.push([at(m[1], "r"), at(m[1], "ht") || "", at(m[1], "hidden") || "", at(m[1], "outlineLevel") || ""].join(","));
    for (const m of x.matchAll(/<c r="([A-Z]+\d+)"([^>]*?)(?:\/>|>([\s\S]*?)<\/c>)/g)) {
      const t = at(m[2], "t") || "n", s = sty(+at(m[2], "s") || 0), body = m[3] || "";
      const f = (/<f\b[^>]*>([^<]*)<\/f>/.exec(body) || [])[1] ?? (/<f\b[^>]*\/>/.test(body) ? "(공유)" : "");
      let v = (/<v>([^<]*)<\/v>/.exec(body) || [])[1] ?? ""; if (t === "s") v = sst[+v]; else if (t === "inlineStr") v = unesc([...body.matchAll(/<t\b[^>]*>([^<]*)<\/t>/g)].map((y) => y[1]).join("")); else v = unesc(v);
      cells.push([m[1], t === "inlineStr" ? "s" : t, unesc(f), v, s].join("\u0001"));   // 수식 글도 XML 이스케이프(&apos; 등)는 풀어서 비교
    }
    out[n] = { rows, cells, dim: (/<dimension ref="([^"]*)"/.exec(x) || [])[1] };
  }
  return out;
}
function diff(a, b) {
  const d = [];
  for (const n of new Set([...Object.keys(a), ...Object.keys(b)])) {
    const x = a[n], y = b[n]; if (!x || !y) { d.push(`${n} 한쪽에만`); continue; }
    if (x.dim !== y.dim) d.push(`${n} dimension ${x.dim} ≠ ${y.dim}`);
    if (x.rows.join(";") !== y.rows.join(";")) { const i = x.rows.findIndex((r, j) => r !== y.rows[j]); d.push(`${n} 행 ${x.rows[i]} ≠ ${y.rows[i]} (행 수 ${x.rows.length}/${y.rows.length})`); }
    const L = Math.max(x.cells.length, y.cells.length);
    for (let i = 0; i < L && d.length < 8; i++) if (x.cells[i] !== y.cells[i]) d.push(`${n} 칸 ${String(x.cells[i]).replace(/\u0001/g, " | ").slice(0, 160)} ≠ ${String(y.cells[i]).replace(/\u0001/g, " | ").slice(0, 160)}`);
  }
  return d;
}
async function saveBoth(file, edit) {
  const r = {};
  for (const [k, q] of [["exceljs", "&sheetBigSave=999999999999"], ["direct", "&sheetBigSave=0"]]) {
    const t = await open(file, { query: q });
    await t.page.waitForFunction(() => window.__msgs.some((m) => /나머지 행 다 읽음/.test(m.msg || "")) || !window.__msgs.some((m) => /나머지 행 뒤에서 읽기 시작/.test(m.msg || "")), null, { timeout: 60000 });
    if (edit) await edit(t); else { await t.page.evaluate(() => window.__fxSheet.select("Z99")); await t.page.keyboard.type("고침"); await t.page.keyboard.press("Enter"); }
    r[k] = await t.save();
    r[k + "Log"] = (await t.msgs()).filter((m) => /^저장 단계/.test(m.msg || "")).map((m) => m.msg.replace("저장 단계 ", ""));
    r[k + "Err"] = t.errors.concat(t.external); await t.close();
  }
  return r;
}

console.log("[1] 시료 전부: ExcelJS 로 쓴 것 = 직접 쓴 것");
const files = fs.readdirSync(path.join(ROOT, "test/samples")).filter((x) => /\.xlsx?m?$/.test(x) && x.endsWith("x") && x !== "big100k.xlsx").concat(["../out/fast-cases.xlsx", "../out/carry-src.xlsx"].filter((f) => fs.existsSync(path.join(ROOT, "test/samples", f))));
for (const f of files) {
  const r = await saveBoth(f);
  const A = await cellsOf(r.exceljs), d = diff(A, await cellsOf(r.direct));
  ok(r.directLog.some((l) => /직접 쓰기/.test(l)), `${f}: 직접 쓰기 길을 탐`);
  ok(!d.length, `${f}: 칸 · 행 · 서식 같음` + (d.length ? "\n      " + d.join("\n      ") : ""));
  const c = await checkOoxml(r.direct); ok(c.ok, `${f}: 구조 검사 ` + (c.errors || []).slice(0, 3).join(" / "));
  ok(!r.directErr.length, `${f}: 오류 없음 ` + r.directErr.join("\n").slice(0, 300));
  const fo = path.join(ROOT, "test/out/bigsave-" + path.basename(f)); fs.writeFileSync(fo, r.direct);
  const py = openpyxlCheck(fo); ok(py.ok, `${f}: openpyxl 로 열림 ` + (py.error || ""));
  if (f === "../out/fast-cases.xlsx" || f === "formulas.xlsx") { let lo = null; try { lo = loRoundtrip(fo, "xlsx", { profile: "/tmp/claude-1000/s/164572206138/scratchpad/lo-bigsave", outdir: path.join(ROOT, "test/out/lo-bigsave") }); } catch (e) { lo = null; } ok(lo && fs.statSync(lo).size > 0, `${f}: LibreOffice 로 열어 다시 저장됨`); }
}

console.log("[2] 고친 뒤: 행 높이 · 숨김 · 병합 · 링크 · 메모 · 순서가 뒤섞인 칸");
{
  const edit = async (t) => {
    const P = t.page;
    await P.evaluate(() => window.__fxSheet.select("B3")); for (const v of ["가", "=1/0", "TRUE", "  앞뒤 공백  ", "<&>\"'", "3.25", "=B4&\"x\""]) { await P.keyboard.type(v); await P.keyboard.press("Enter"); }
    await P.evaluate(() => { const S = window.__fxSheet, sh = S.cur(), K = window.FxSheetCore.K;
      sh.rowMeta.set(2, { h: 40 }); sh.rowMeta.set(5, { hidden: true }); sh.rowMeta.set(30, { h: 33 });   // 30행: 칸 없이 높이만
      sh.cells.set(K(20, 3), { v: "링크", link: "https://example.com" }); sh.cells.set(K(21, 3), { v: 7, note: "메모" });
      sh.cells.set(K(0, 9), { v: "뒤에 넣은 앞 칸" });   // Map 순서 뒤섞기
      sh.merges.push({ r1: 24, c1: 1, r2: 25, c2: 2 }); sh.cells.set(K(24, 1), { v: "병합" });
      S.render(); });
  };
  const r = await saveBoth("blank.xlsx", edit);
  const d = diff(await cellsOf(r.exceljs), await cellsOf(r.direct));
  ok(!d.length, "칸 · 행 · 서식 같음" + (d.length ? "\n      " + d.join("\n      ") : ""));
  ok((await checkOoxml(r.direct)).ok, "구조 검사");
}

console.log("[3] 큰 파일(10만 행 × 30열 · 300만 칸)");
{
  const r = await saveBoth("big100k.xlsx", async (t) => { await t.page.evaluate(() => window.__fxSheet.select("D5")); await t.page.keyboard.type("7"); await t.page.keyboard.press("Enter"); });
  const a = await cellsOf(r.exceljs), b = await cellsOf(r.direct), d = diff(a, b);
  const n = Object.values(b).reduce((s, x) => s + x.cells.length, 0);
  ok(!d.length && n === 3000030, `300만 칸 하나하나 같음(${n}칸)` + (d.length ? "\n      " + d.join("\n      ") : ""));
  const sum = (L) => L.reduce((s2, l) => s2 + (+(/(\d+)ms$/.exec(l) || [0, 0])[1]), 0);
  ok(sum(r.directLog) < sum(r.exceljsLog), `편집기 안 저장 시간: 직접 쓰기 ${sum(r.directLog)}ms < ExcelJS ${sum(r.exceljsLog)}ms`);
  console.log("    ExcelJS 길: " + r.exceljsLog.join(" · ") + "\n    직접 쓰기 길: " + r.directLog.join(" · "));
  ok((await checkOoxml(r.direct)).ok, "구조 검사");
}
stop();
console.log(fails ? `\n실패 ${fails}개` : "\n모두 통과");
process.exit(fails ? 1 : 0);
