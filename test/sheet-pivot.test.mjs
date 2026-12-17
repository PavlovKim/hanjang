// 표 편집기 피벗 표 · 매크로 보존 시험(편집기 화면에서): node test/sheet-pivot.test.mjs
// 피벗 값이 보이는지 → 원본 데이터 고치고 Alt+F5 새로 고침 → 저장 → 피벗 부품 · refreshOnLoad · openpyxl · LibreOffice
// 매크로(.xlsm) → 고쳐 저장해도 vbaProject.bin 그대로 · 매크로 형식 유지
import { open, stop } from "./lib.mjs";
import fs from "node:fs"; import path from "node:path"; import crypto from "node:crypto"; import { execFileSync } from "node:child_process";
import { createRequire } from "node:module"; import { fileURLToPath } from "node:url";
import { checkOoxml, openpyxlCheck, loRoundtrip } from "./sheet-ooxml.mjs";
const require = createRequire(import.meta.url);
const JSZip = require("../build/node_modules/jszip");
const HERE = path.dirname(fileURLToPath(import.meta.url));
let fails = 0;
const ok = (c, msg) => { console.log((c ? "  ✓ " : "  ✗ ") + msg); if (!c) fails++; };
const eq = (a, b, msg) => ok(JSON.stringify(a) === JSON.stringify(b), `${msg} (${JSON.stringify(a)}${JSON.stringify(a) === JSON.stringify(b) ? "" : " ≠ " + JSON.stringify(b)})`);
const sha = (b) => crypto.createHash("sha1").update(b).digest("hex");

console.log("[1] 피벗 표 열기 · 새로 고침");
const t = await open("pivot.xlsx"); const P = t.page;
const S = (fn, ...a) => P.evaluate(fn, ...a);
const text = (a, s) => S(([a, s]) => window.__fxSheet.text(a, s), [a, s]);
eq([await text("A3", "Pivot"), await text("D7", "Pivot"), await text("G7", "Pivot")], ["합계 : 금액", "170", "8"], "피벗 값이 보임");
ok(/피벗/.test(await S(() => document.getElementById("banner").textContent)), "배너에 피벗 옮겨 싣는다고 안내");
await S(() => window.__fxSheet.select("Data!C2")); await P.keyboard.type("1100"); await P.keyboard.press("Enter");
await P.click('.xs-tab:has-text("Pivot")'); await P.keyboard.press("Alt+F5");
eq([await text("C7", "Pivot"), await text("D7", "Pivot"), await text("D8", "Pivot")], ["1140", "1170", "1380"], "Alt+F5 새로 고침으로 다시 집계");
await P.keyboard.press("Control+z");
eq(await text("D7", "Pivot"), "170", "새로 고침도 되돌리기");
await P.keyboard.press("Control+y");

console.log("[2] 저장 → 피벗 부품 · 검사");
const bytes = await t.save("out/sheet-pivot.xlsx"), f = path.join(HERE, "out", "sheet-pivot.xlsx");
const z = await JSZip.loadAsync(bytes);
eq(Object.keys(z.files).filter((n) => /pivot(Table|Cache)/.test(n) && !/rels/.test(n) && !n.endsWith("/")).sort(), ["xl/pivotCache/pivotCacheDefinition1.xml", "xl/pivotCache/pivotCacheRecords1.xml", "xl/pivotTables/pivotTable1.xml", "xl/pivotTables/pivotTable2.xml"], "피벗 부품 그대로");
ok(/refreshOnLoad="1"/.test(await z.file("xl/pivotCache/pivotCacheDefinition1.xml").async("string")), "엑셀에서 열 때 새로 고침(refreshOnLoad)");
const c = await checkOoxml(bytes); ok(c.ok, "구조 검사 " + c.errors.join(" | "));
const py = openpyxlCheck(f); ok(py.ok && (!py.info || py.info.pivots.Pivot === 2), "openpyxl 피벗 2개 " + JSON.stringify(py.info || py.error));
const lo = loRoundtrip(f, "xlsx", { outdir: path.join(HERE, "out", "lo-pivot"), profile: "/tmp/claude-1000/s/164572206138/scratchpad/lo-pivot" });
ok(Object.keys((await JSZip.loadAsync(fs.readFileSync(lo))).files).some((n) => /pivotTable/.test(n)), "LibreOffice 도 피벗 표로 읽어 다시 씀");
ok(t.errors.length === 0 && t.external.length === 0, "오류 · 바깥 요청 0 " + t.errors.join("\n"));
await t.close();

console.log("[3] 매크로 문서(.xlsm)");
const orig = fs.readFileSync(path.join(HERE, "samples", "macro.xlsm"));
const t2 = await open("macro.xlsm"); const P2 = t2.page;
// 하네스는 확장자로 편집기를 고른다 — xlsm 은 공용 KIND 에 아직 없어서 xlsx 로 다시 연다(이름은 .xlsm 그대로)
await P2.evaluate(() => { window.__msgs.length = 0; window.postMessage({ type: "load", ext: "xlsx", name: "macro.xlsm", src: "/test/samples/macro.xlsm", media: "/ext/media", bytes: null }, "*"); });
await P2.waitForFunction(() => window.__msgs.some((m) => m.type === "log" && /열기 (끝|실패)/.test(m.msg)) && window.__fxSheet);
ok(/매크로/.test(await P2.evaluate(() => document.getElementById("banner").textContent)), "배너에 매크로 옮겨 싣는다고 안내");
await P2.evaluate(() => window.__fxSheet.select("B2")); await P2.keyboard.type("고침"); await P2.keyboard.press("Enter");
const mb = await t2.save("out/sheet-macro.xlsm");
const zo = await JSZip.loadAsync(orig), zm = await JSZip.loadAsync(mb);
eq(sha(await zm.file("xl/vbaProject.bin").async("uint8array")), sha(await zo.file("xl/vbaProject.bin").async("uint8array")), "vbaProject.bin 같은 바이트");
ok(/macroEnabled/.test(await zm.file("[Content_Types].xml").async("string")), "매크로 통합 문서 형식");
const cm = await checkOoxml(mb, { expectMacro: true }); ok(cm.ok, "구조 검사(매크로) " + cm.errors.join(" | "));
const pm = openpyxlCheck(path.join(HERE, "out", "sheet-macro.xlsm"), { keepVba: true }); ok(pm.ok, "openpyxl(keep_vba) 열림 " + JSON.stringify(pm.info || pm.error));
ok(t2.errors.length === 0 && t2.external.length === 0, "오류 · 바깥 요청 0 " + t2.errors.join("\n"));
await t2.close(); stop();
console.log(fails ? `\n실패 ${fails}개` : "\n모두 통과");
process.exit(fails ? 1 : 0);
