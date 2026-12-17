// 피벗 표 · 매크로 보존(ext/media/ed/sheet-keep.js)과 OOXML 검사 도구 시험: node test/sheet-keep.test.mjs
// 원본 → ExcelJS 로 열고 고쳐 저장(편집기와 같은 길) → FxSheetKeep.carry → 구조 검사 · openpyxl · LibreOffice 로 확인
import fs from "node:fs"; import path from "node:path"; import vm from "node:vm"; import crypto from "node:crypto";
import { createRequire } from "node:module"; import { fileURLToPath } from "node:url";
import { checkOoxml, openpyxlCheck, loRoundtrip } from "./sheet-ooxml.mjs";
import { open, stop } from "./lib.mjs";
const require = createRequire(import.meta.url);
const ExcelJS = require("../build/node_modules/exceljs"), JSZip = require("../build/node_modules/jszip");
const { DOMParser, XMLSerializer } = require("../build/node_modules/@xmldom/xmldom");
const HERE = path.dirname(fileURLToPath(import.meta.url)), ROOT = path.resolve(HERE, "..");
let fails = 0;
const ok = (c, msg) => { console.log((c ? "  ✓ " : "  ✗ ") + msg); if (!c) fails++; };
const eq = (a, b, msg) => ok(JSON.stringify(a) === JSON.stringify(b), `${msg} (${JSON.stringify(a)}${JSON.stringify(a) === JSON.stringify(b) ? "" : " ≠ " + JSON.stringify(b)})`);
const OUT = path.join(HERE, "out"); fs.mkdirSync(OUT, { recursive: true });

// node 에서 sheet-keep.js 돌리기
const ctx = { JSZip, DOMParser, XMLSerializer, console }; ctx.globalThis = ctx; vm.createContext(ctx);
vm.runInContext(fs.readFileSync(path.join(ROOT, "ext/media/ed/sheet-keep.js"), "utf8"), ctx);
const K = ctx.FxSheetKeep;
const S = (f) => fs.readFileSync(path.join(HERE, "samples", f));
const plain = (v) => (v && typeof v === "object" ? ("result" in v ? v.result : v.richText ? v.richText.map((x) => x.text).join("") : v.text != null ? v.text : null) : v ?? null);
const getter = (wb) => (sheet, r, c) => { const ws = wb.getWorksheet(sheet); return ws ? plain(ws.getCell(r + 1, c + 1).value) : null; };
async function viaExcelJS(bytes, edit) { const wb = new ExcelJS.Workbook(); await wb.xlsx.load(bytes); if (edit) edit(wb); return { wb, out: new Uint8Array(await wb.xlsx.writeBuffer()) }; }
const csvOf = (file, n) => { const f = loRoundtrip(file, `csv:Text - txt - csv (StarCalc):44,34,76,1,,0,false,true,false,false,false,${n}`); return fs.readFileSync(Array.isArray(f) ? f[0] : f, "utf8"); };

console.log("[1] 검사 도구가 틀린 것을 잡는지");
{
  const good = S("pivot.xlsx");
  eq((await checkOoxml(good)).errors, [], "멀쩡한 피벗 시료");
  const bad = async (fn) => { const z = await JSZip.loadAsync(good); await fn(z); return checkOoxml(await z.generateAsync({ type: "uint8array" })); };
  let r = await bad(async (z) => { let s = await z.file("xl/worksheets/sheet1.xml").async("string"); s = s.replace(/(<sheetViews>[\s\S]*?<\/sheetViews>)([\s\S]*?)(<sheetData)/, "$2$1$3").replace(/<dimension[^>]*\/>/, ""); s = s.replace(/<sheetFormatPr[^>]*\/>/, (m) => m); s = s.replace(/<sheetData>/, "<sheetData>").replace(/(<pageMargins[^>]*\/>)/, ""); s = s.replace("<sheetData>", "<sheetData>"); s = s.replace(/<sheetViews>/, "<sheetViews>"); s = s.replace(/(<sheetData>[\s\S]*<\/sheetData>)/, "$1<sheetPr/>"); z.file("xl/worksheets/sheet1.xml", s); });
  ok(r.errors.some((e) => /순서/.test(e)), "시트 요소 순서 틀림 잡음 " + r.errors[0]);
  r = await bad(async (z) => { let s = await z.file("xl/_rels/workbook.xml.rels").async("string"); s = s.replace('Id="rIdC1"', 'Id="rId1"'); z.file("xl/_rels/workbook.xml.rels", s); });
  ok(r.errors.some((e) => /Id 중복/.test(e)), "관계 Id 중복 잡음");
  r = await bad(async (z) => { z.file("xl/media/x.qqq", "1"); });
  ok(r.errors.some((e) => /Content_Types 없는 파트/.test(e)), "Content_Types 없는 파트 잡음");
  r = await bad(async (z) => { z.remove("xl/pivotCache/pivotCacheRecords1.xml"); });
  ok(r.errors.some((e) => /대상 없음/.test(e)) && r.errors.some((e) => /없는 파트를 가리키는 Override/.test(e)), "없는 관계 대상 · 고아 Override 잡음");
  r = await bad(async (z) => { let s = await z.file("xl/workbook.xml").async("string"); s = s.replace(/<pivotCaches>.*<\/pivotCaches>/, ""); z.file("xl/workbook.xml", s); });
  ok(r.errors.some((e) => /pivotCaches/.test(e)), "피벗 캐시가 워크북에 안 이어짐 잡음");
  r = await bad(async (z) => { let s = await z.file("xl/worksheets/sheet1.xml").async("string"); s = s.replace(/<row r="2"/, '<row r="1"'); z.file("xl/worksheets/sheet1.xml", s); });
  ok(r.errors.some((e) => /행 순서|칸 .* 행/.test(e)), "행 순서 틀림 잡음");
  r = await bad(async (z) => { let s = await z.file("xl/workbook.xml").async("string"); s = s.replace("</sheets>", "</sheets><definedNames><definedName name=\"X\">없는시트!$A$1</definedName></definedNames>"); z.file("xl/workbook.xml", s); });
  ok(r.errors.some((e) => /없는 시트/.test(e)), "정의된 이름이 없는 시트 가리킴 잡음");
  r = await bad(async (z) => { z.file("xl/workbook.xml", (await z.file("xl/workbook.xml").async("string")).replace("</workbook>", "<x>")); });
  ok(r.errors.some((e) => /XML 오류/.test(e)), "XML 깨짐 잡음");
  // 큰 시트용 조각 검사(스트리밍)도 같은 것을 잡는지 — 작은 시료를 bigLimit:0 으로 억지로 조각 검사
  const badS = async (fn) => { const z = await JSZip.loadAsync(good); await fn(z); return checkOoxml(await z.generateAsync({ type: "uint8array" }), { bigLimit: 0 }); };
  eq((await checkOoxml(good, { bigLimit: 0 })).errors, [], "조각 검사: 멀쩡한 시료");
  r = await badS(async (z) => { let s = await z.file("xl/worksheets/sheet1.xml").async("string"); s = s.replace(/<row r="2"/, '<row r="1"'); z.file("xl/worksheets/sheet1.xml", s); });
  ok(r.errors.some((e) => /행 순서|칸 .* 행/.test(e)), "조각 검사: 행 순서 틀림 잡음");
  r = await badS(async (z) => { let s = await z.file("xl/worksheets/sheet1.xml").async("string"); s = s.replace(/(<sheetData>[\s\S]*<\/sheetData>)/, "$1<sheetPr/>"); z.file("xl/worksheets/sheet1.xml", s); });
  ok(r.errors.some((e) => /순서/.test(e)), "조각 검사: 요소 순서 틀림 잡음");
  r = await badS(async (z) => { let s = await z.file("xl/worksheets/sheet1.xml").async("string"); s = s.replace("</sheetData>", "</sheetDat>"); z.file("xl/worksheets/sheet1.xml", s); });
  ok(r.errors.some((e) => /XML 오류/.test(e)), "조각 검사: 태그 짝 깨짐 잡음 " + r.errors[0]);
  r = await badS(async (z) => { let s = await z.file("xl/worksheets/sheet1.xml").async("string"); s = s.replace(/<v>([^<]*)<\/v>/, "<v>A & B</v>"); z.file("xl/worksheets/sheet1.xml", s); });
  ok(r.errors.some((e) => /&/.test(e)), "조각 검사: 잘못된 & 잡음");
  const m = await JSZip.loadAsync(S("macro.xlsm")); let ct = await m.file("[Content_Types].xml").async("string"); m.file("[Content_Types].xml", ct.replace("ms-excel.sheet.macroEnabled.main+xml", "openxmlformats-officedocument.spreadsheetml.sheet.main+xml"));
  r = await checkOoxml(await m.generateAsync({ type: "uint8array" }));
  ok(r.errors.some((e) => /macroEnabled/.test(e)), "매크로 있는데 형식 틀림 잡음");
}

console.log("[2] 훑기 · 다시 집계(시료에 적어 둔 값과 같아야)");
const orig = S("pivot.xlsx");
const sc = await K.scan(orig);
eq([sc.vba, sc.pivots.length, sc.pivots.map((p) => p.name)], [false, 2, ["피벗 표1", "피벗 표2"]], "피벗 2개");
eq([sc.pivots[0].sheet, sc.pivots[0].source, sc.pivots[0].rowFields, sc.pivots[0].colFields, sc.pivots[0].dataFields[0].subtotal, sc.pivots[1].dataFields[0].subtotal], ["Pivot", { sheet: "Data", ref: "A1:C9", name: null }, [0], [1], "sum", "count"], "피벗 정의 읽기");
ok(sc.other.some((p) => /pivotCacheRecords1/.test(p)), "보존 대상 목록");
{
  const wb0 = new ExcelJS.Workbook(); await wb0.xlsx.load(orig); const gv = getter(wb0);
  for (const p of sc.pivots) {
    const res = K.computePivot(p, gv);
    const diff = res.cells.filter((x) => JSON.stringify(x.v) !== JSON.stringify(gv("Pivot", x.r, x.c)));
    ok(!diff.length && res.ref === K.a1(p.location), `${p.name} 다시 집계 = 시료 값 (${res.ref}${diff.length ? " 틀림 " + JSON.stringify(diff.slice(0, 3)) : ""})`);
  }
  // 행 필드 2개 · 값 필드 2개 · 평균/최대
  const p2 = { ...sc.pivots[0], rowFields: [0, 1], colFields: [-2], dataFields: [{ fld: 2, subtotal: "average" }, { fld: 2, subtotal: "max" }], location: { r1: 20, c1: 0, r2: 20, c2: 0 } };
  const r2 = K.computePivot(p2, gv), at = (r, c) => (r2.cells.find((x) => x.r === r && x.c === c) || {}).v;
  eq([at(20, 0), at(20, 1), at(20, 2)], ["행 레이블", "평균 : 금액", "최대 : 금액"], "값 필드 2개 머리글");
  eq([at(21, 0), at(21, 1), at(22, 0), at(22, 1), at(23, 0), at(23, 2)], ["대구", 65, "배", 70, "사과", 60], "행 필드 2개(바깥 소계 · 안쪽 항목)");
  eq([at(r2.location.r2, 0), at(r2.location.r2, 2)], ["총합계", 100], "총합계 행");
}

console.log("[3] 피벗: ExcelJS 저장 → 옮겨 싣기 → 검사 · openpyxl · LibreOffice");
{
  const { out } = await viaExcelJS(orig, (wb) => { wb.getWorksheet("Data").getCell("C2").value = 200; });
  ok(!(await JSZip.loadAsync(out)).file("xl/pivotTables/pivotTable1.xml"), "ExcelJS 만으로는 피벗이 사라짐(보존 필요 확인)");
  const kept = await K.carry(orig, out, { sheets: [{ orig: "Data", name: "Data" }, { orig: "Pivot", name: "Pivot" }] });
  const f = path.join(OUT, "keep-pivot.xlsx"); fs.writeFileSync(f, kept);
  const c = await checkOoxml(kept); ok(c.ok, "구조 검사 " + c.errors.join(" | ")); if (c.warnings.length) console.log("    주의: " + c.warnings.join(" | "));
  const z = await JSZip.loadAsync(kept);
  ok(/refreshOnLoad="1"/.test(await z.file("xl/pivotCache/pivotCacheDefinition1.xml").async("string")), "열 때 새로 고침 표시");
  ok(/<pivotCaches><pivotCache cacheId="1" r:id="rId\d+"\/><\/pivotCaches>/.test(await z.file("xl/workbook.xml").async("string")), "workbook <pivotCaches>");
  const py = openpyxlCheck(f); ok(py.ok, "openpyxl 로 열림 " + (py.skipped ? "(건너뜀)" : JSON.stringify(py.info || py.error)));
  if (py.info) eq(py.info.pivots, { Data: 0, Pivot: 2 }, "openpyxl 피벗 수");
  const lo = loRoundtrip(f, "xlsx"); const lz = await JSZip.loadAsync(fs.readFileSync(lo));
  ok(!!lz.file("xl/pivotTables/pivotTable1.xml") && !!lz.file("xl/pivotTables/pivotTable2.xml"), "LibreOffice 다시 저장해도 피벗 파트 남음");
  const csv = csvOf(f, 2).split(/\r?\n/);
  ok(/^서울,30,240,270/.test(csv[6] || ""), "LibreOffice 가 피벗을 원본으로 다시 집계 (서울 사과 100→200: " + csv[6] + ")");
  // 우리 집계도 같은 값
  const wb1 = new ExcelJS.Workbook(); await wb1.xlsx.load(kept);
  const res = K.computePivot((await K.scan(kept)).pivots[0], getter(wb1));
  eq(res.cells.filter((x) => x.r === 6 && x.c <= 3).map((x) => x.v), ["서울", 30, 240, 270], "computePivot 새로 고침 값");
  // 다시 한 번(저장 두 번) — 중복 안 넣기
  const { out: out2 } = await viaExcelJS(kept);
  const kept2 = await K.carry(kept, out2, {});
  const z2 = await JSZip.loadAsync(kept2); const w2 = await z2.file("xl/workbook.xml").async("string");
  ok((w2.match(/<pivotCache /g) || []).length === 1 && (await checkOoxml(kept2)).ok, "두 번 저장해도 하나(중복 없음)");
  const again = await K.carry(orig, kept, {});   // 이미 다 있는 출력에 또 — 그대로
  const za = await JSZip.loadAsync(again);
  ok(((await za.file("xl/workbook.xml").async("string")).match(/<pivotCache /g) || []).length === 1 && ((await za.file("[Content_Types].xml").async("string")).match(/pivotTable1\.xml/g) || []).length === 1 && (await checkOoxml(again)).ok, "이미 들어 있으면 다시 넣지 않음");
}

console.log("[4] 시트 이름 바꿈 · 원본 범위 바꿈 · 피벗 시트 지움");
{
  const { out } = await viaExcelJS(orig, (wb) => { wb.getWorksheet("Data").name = "원본 데이터"; wb.getWorksheet("Pivot").name = "요약 & 피벗"; const ws = wb.getWorksheet("원본 데이터"); ws.getCell("A10").value = "광주"; ws.getCell("B10").value = "배"; ws.getCell("C10").value = 5; });
  const kept = await K.carry(orig, out, { sheets: [{ orig: "Data", name: "원본 데이터" }, { orig: "Pivot", name: "요약 & 피벗" }], pivotSources: [{ pivot: 0, ref: "A1:C10" }] });
  const f = path.join(OUT, "keep-pivot-renamed.xlsx"); fs.writeFileSync(f, kept);
  const c = await checkOoxml(kept); ok(c.ok, "구조 검사 " + c.errors.join(" | "));
  const def = await (await JSZip.loadAsync(kept)).file("xl/pivotCache/pivotCacheDefinition1.xml").async("string");
  ok(/<worksheetSource ref="A1:C10" sheet="원본 데이터"\/>/.test(def), "캐시 원본 시트 이름 · 범위 반영 " + (def.match(/<worksheetSource[^>]*>/) || [])[0]);
  const py = openpyxlCheck(f); ok(py.ok && (!py.info || py.info.pivots["요약 & 피벗"] === 2), "openpyxl: 이름 바뀐 시트에 피벗 2개 " + JSON.stringify(py.info || py.error));
  const csv = csvOf(f, 2).split(/\r?\n/);
  ok(csv.some((l) => /^광주,5,,5/.test(l)), "LibreOffice: 새 행(광주)까지 집계 " + csv.slice(2, 9).join(" / "));
  const p = (await K.scan(kept)).pivots[0];
  const wb = new ExcelJS.Workbook(); await wb.xlsx.load(kept);
  const res = K.computePivot(p, getter(wb));
  eq([res.ref, res.cells.filter((x) => x.r === 7 && x.c <= 3).map((x) => x.v)], ["A3:D9", ["광주", 5, null, 5]], "computePivot: 범위 늘고 새 항목(광주)은 엑셀처럼 끝에");

  const { out: o2 } = await viaExcelJS(orig, (wb) => { wb.removeWorksheet(wb.getWorksheet("Pivot").id); });
  const k2 = await K.carry(orig, o2, { sheets: [{ orig: "Data", name: "Data" }] });
  const c2 = await checkOoxml(k2); const z2 = await JSZip.loadAsync(k2);
  ok(c2.ok && !z2.file("xl/pivotTables/pivotTable1.xml"), "피벗 시트 지우면 피벗 표는 버림(캐시는 남아도 유효) " + c2.errors.join(" | "));
}

console.log("[5] 매크로(xlsm)");
{
  const origM = S("macro.xlsm");
  const sm = await K.scan(origM); ok(sm.vba && sm.other.includes("xl/vbaProject.bin"), "매크로 찾음");
  const { out } = await viaExcelJS(origM, (wb) => { wb.worksheets[0].getCell("A2").value = 7; });
  ok(!(await JSZip.loadAsync(out)).file("xl/vbaProject.bin"), "ExcelJS 만으로는 매크로가 사라짐");
  const kept = await K.carry(origM, out, {});
  const f = path.join(OUT, "keep-macro.xlsm"); fs.writeFileSync(f, kept);
  const c = await checkOoxml(kept, { expectMacro: true }); ok(c.ok, "구조 검사(매크로 형식) " + c.errors.join(" | "));
  const z = await JSZip.loadAsync(kept), zo = await JSZip.loadAsync(origM);
  const h = async (zz) => crypto.createHash("sha1").update(await zz.file("xl/vbaProject.bin").async("nodebuffer")).digest("hex");
  eq(await h(z), await h(zo), "vbaProject.bin 바이트 그대로");
  ok(/codeName="ThisWorkbook"/.test(await z.file("xl/workbook.xml").async("string")), "workbookPr codeName 유지");
  const py = openpyxlCheck(f, { keepVba: true }); ok(py.ok && (!py.info || py.info.vba === await h(zo)), "openpyxl(keep_vba) 같은 매크로 " + JSON.stringify(py.info || py.error));
  const lo = loRoundtrip(f, "csv"); ok(/매크로 시험/.test(fs.readFileSync(Array.isArray(lo) ? lo[0] : lo, "utf8")), "LibreOffice 가 xlsm 을 엶");
}

console.log("[6] 브라우저에서도(웹뷰와 같은 Chrome)");
{
  const t = await open("pivot.xlsx");
  await t.page.addScriptTag({ url: "/ext/media/ed/sheet-keep.js" });
  const r = await t.page.evaluate(async () => {
    const b = new Uint8Array(await (await fetch("/test/samples/pivot.xlsx")).arrayBuffer());
    const s = await FxSheetKeep.scan(b);
    const out = await FxSheetKeep.carry(b, b, {});
    return { n: s.pivots.length, name: s.pivots[0].name, loc: FxSheetKeep.a1(s.pivots[0].location), out: out.length > 1000 };
  });
  eq(r, { n: 2, name: "피벗 표1", loc: "A3:D8", out: true }, "Chrome 에서 scan · carry");
  ok(t.external.length === 0, "바깥 요청 0건");
  ok(t.errors.length === 0, "페이지 오류 없음 " + t.errors.join(" | "));
  await t.close(); stop();
}

console.log("[7] 기존 시료 · 저장본 구조 검사(참고)");
for (const f of [...fs.readdirSync(path.join(HERE, "samples")).filter((x) => /\.xls[xm]$/.test(x)).map((x) => path.join(HERE, "samples", x)), ...fs.readdirSync(OUT).filter((x) => /\.xls[xm]$/.test(x)).map((x) => path.join(OUT, x))]) {
  const r = await checkOoxml(f);
  ok(r.ok, `${path.relative(HERE, f)}${r.errors.length ? " — " + r.errors.slice(0, 3).join(" | ") : ""}`);
}
console.log(fails ? `\n실패 ${fails}개` : "\n모두 통과"); process.exit(fails ? 1 : 0);
