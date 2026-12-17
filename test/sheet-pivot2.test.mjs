// 피벗 표 필드 배치 편집 · 새 피벗 표 만들기 시험: node test/sheet-pivot2.test.mjs
// 필드 끌어 놓기 · 값 요약 방식 · 보고서 필터 → 값 확인 · 되돌리기 → 저장(pivotTableDefinition · pivotCacheDefinition · 레코드 새로 씀)
// → 구조 검사 · openpyxl · LibreOffice 가 우리 정의로 다시 집계한 값 확인
import fs from "node:fs"; import path from "node:path"; import { createRequire } from "node:module"; import { fileURLToPath } from "node:url";
import { open, stop } from "./lib.mjs";
import { checkOoxml, openpyxlCheck, loRoundtrip } from "./sheet-ooxml.mjs";
const require = createRequire(import.meta.url);
const JSZip = require("../build/node_modules/jszip"), ExcelJS = require("../build/node_modules/exceljs");
const HERE = path.dirname(fileURLToPath(import.meta.url));
let fails = 0;
const ok = (c, msg) => { console.log((c ? "  ✓ " : "  ✗ ") + msg); if (!c) fails++; };
const eq = (a, b, msg) => ok(JSON.stringify(a) === JSON.stringify(b), `${msg} (${JSON.stringify(a)}${JSON.stringify(a) === JSON.stringify(b) ? "" : " ≠ " + JSON.stringify(b)})`);
// LibreOffice 로 열어 다시 저장한 파일에서 시트의 숫자들(LibreOffice 가 우리 피벗 정의로 다시 집계한 결과)
async function loNumbers(file, sheet, tag) {
  const lo = loRoundtrip(file, "xlsx", { outdir: path.join(HERE, "out", "lo-" + tag), profile: "/tmp/claude-1000/s/164572206138/scratchpad/lo-" + tag });
  const f = Array.isArray(lo) ? lo[0] : lo;
  const wb = new ExcelJS.Workbook(); await wb.xlsx.readFile(f);
  const ws = wb.getWorksheet(sheet), nums = [], texts = [];
  ws.eachRow((row) => row.eachCell((c) => { const v = c.value && typeof c.value === "object" ? c.value.result : c.value; if (typeof v === "number") nums.push(Math.round(v * 100) / 100); else if (typeof v === "string") texts.push(v); }));
  const z = await JSZip.loadAsync(fs.readFileSync(f));
  return { nums, texts, pivots: Object.keys(z.files).filter((n) => /pivotTables\/pivotTable\d+\.xml$/.test(n)).length };
}

console.log("[1] 필드 끌어 놓기 · 값 요약 방식");
const t = await open("pivot.xlsx"); const P = t.page;
const S = (fn, ...a) => P.evaluate(fn, ...a);
const text = (a, s) => S(([a, s]) => window.__fxSheet.text(a, s), [a, s]);
const col = async (c, r1, r2, s = "Pivot") => { const o = []; for (let r = r1; r <= r2; r++) o.push(await text(c + r, s)); return o; };
await P.click('.xs-tab:has-text("Pivot")');
await S(() => window.__fxSheet.select("B5"));
const rc = await S(() => window.__fxSheet.rect("B5"));
await P.mouse.click(rc.x, rc.y, { button: "right" });
ok(await P.locator('.fx-menu >> text="피벗 표 필드…"').count() > 0 || await P.locator('text="피벗 표 필드…"').count() > 0, "오른쪽 단추 메뉴에 '피벗 표 필드…'");
await P.locator('text="피벗 표 필드…"').first().click();
await P.waitForSelector(".xs-pvdlg");
eq(await S(() => [...document.querySelectorAll(".xs-pvfield")].map((x) => x.textContent.trim())), ["지역", "제품", "금액"], "필드 목록");
eq(await S(() => ["filters", "cols", "rows", "vals"].map((a) => [...document.querySelectorAll(`.xs-pvarea[data-area="${a}"] .xs-pvname`)].map((x) => x.textContent))), [[], ["제품"], ["지역"], ["합계 : 금액"]], "지금 배치(열 제품 · 행 지역 · 값 합계)");
// 열의 '제품' 을 행 칸으로 끌어 놓기(HTML 끌어 놓기)
await P.dragAndDrop('.xs-pvarea[data-area="cols"] .xs-pvchip', '.xs-pvarea[data-area="rows"] .xs-pvhead');
eq(await S(() => [...document.querySelectorAll('.xs-pvarea[data-area="rows"] .xs-pvname')].map((x) => x.textContent)), ["지역", "제품"], "끌어 놓아 행: 지역 · 제품");
await P.selectOption(".xs-pvsub", "average");
eq(await S(() => document.querySelector('.xs-pvarea[data-area="vals"] .xs-pvname').textContent), "평균 : 금액", "값 요약 기준 → 평균");
await P.click(".xs-pvdlg .fx-primary");
eq(await col("A", 3, 13), ["행 레이블", "대구", "배", "사과", "부산", "배", "사과", "서울", "배", "사과", "총합계"], "행: 지역 안에 제품(압축 형식)");
eq(await col("B", 3, 13), ["평균 : 금액", "65", "70", "60", "26.66666667", "20", "30", "56.66666667", "30", "70", "47.5"].map((x) => x), "값: 평균");
eq([await text("C4", "Pivot"), await text("D8", "Pivot")], ["", ""], "옛 열(C·D)은 비움");
eq(await text("G4", "Pivot"), "2", "같은 캐시를 쓰는 두 번째 피벗은 그대로");
await P.keyboard.press("Control+z");
eq([await text("A3", "Pivot"), await text("D7", "Pivot"), await text("A9", "Pivot")], ["합계 : 금액", "170", ""], "되돌리기 → 원래 배치");
eq(await S(() => window.__fxSheet.fns.pivots()[0].rowFields), [0], "되돌리기 → 피벗 정의도 원래대로");
await P.keyboard.press("Control+y");
eq(await text("B13", "Pivot"), "47.5", "다시 실행");

console.log("[2] 보고서 필터(옮기기 메뉴 · 항목 고르기) — 위 칸이 차 있으면 아래로 비킴");
await S(() => window.__fxSheet.select("A5")); await S(() => window.__fxSheet.fns.pivotFields());
await P.waitForSelector(".xs-pvdlg");
await P.selectOption('.xs-pvarea[data-area="rows"] .xs-pvchip >> nth=0 >> .xs-pvmove', "filters");
await P.selectOption(".xs-pvpage", "서울");
await P.click(".xs-pvdlg .fx-primary");
eq([await text("A1", "Pivot"), await text("A2", "Pivot"), await text("B2", "Pivot")], ["피벗 시험", "지역", "서울"], "필터 칸: 제목(A1)은 두고 A2 에 '지역 | 서울'");
eq(await col("A", 4, 7), ["행 레이블", "배", "사과", "총합계"], "피벗이 한 줄 내려감(A4)");
eq(await col("B", 4, 7), ["평균 : 금액", "30", "70", "56.66666667"], "서울만 집계");

console.log("[3] 저장 → 피벗 정의 · 캐시 새로 씀");
const b1 = await t.save("out/pivot2-edit.xlsx");
const z1 = await JSZip.loadAsync(b1), T1 = async (p) => (z1.file(p) ? z1.file(p).async("string") : "");
const pt1 = await T1("xl/pivotTables/pivotTable1.xml"), pt2 = await T1("xl/pivotTables/pivotTable2.xml"), cd = await T1("xl/pivotCache/pivotCacheDefinition1.xml"), rec = await T1("xl/pivotCache/pivotCacheRecords1.xml");
ok(/<rowFields count="1"><field x="1"\/><\/rowFields>/.test(pt1) && /<pageFields count="1"><pageField fld="0" item="2" hier="-1"\/><\/pageFields>/.test(pt1) && /subtotal="average"/.test(pt1), "피벗1: 행 제품 · 필터 지역(서울=항목 2) · 평균");
ok(/<location ref="A4:B7"[^>]*rowPageCount="1" colPageCount="1"/.test(pt1), "피벗1: 위치 A4:B7 · 필터 칸 수 " + (/<location[^>]*>/.exec(pt1) || [""])[0]);
ok(/name="피벗 표1"/.test(pt1) && /cacheId="1"/.test(pt1) && /pivotTableStyleInfo name="PivotStyleLight16"/.test(pt1), "피벗1: 이름 · 캐시 번호 · 스타일 유지");
ok(/<dataField name="개수 : 금액" fld="2" subtotal="count"/.test(pt2) && /<rowFields count="1"><field x="0"\/>/.test(pt2), "피벗2(같은 캐시): 다시 썼지만 배치 그대로");
const order = ["location", "pivotFields", "rowFields", "pageFields", "dataFields", "pivotTableStyleInfo"].map((n) => pt1.indexOf("<" + n));
ok(order.every((v, i) => v > 0 && (i === 0 || v > order[i - 1])), "피벗1: 스키마 순서 " + order.join(","));
ok(/refreshOnLoad="1"/.test(cd) && /recordCount="8"/.test(cd) && /<cacheField name="지역" numFmtId="0"><sharedItems count="3">/.test(cd), "캐시: refreshOnLoad · 8행 · 공유 항목");
ok(/<pivotCacheRecords[^>]*count="8"/.test(rec) && (rec.match(/<r>/g) || []).length === 8, "레코드 8개");
{ const items = [...pt1.matchAll(/<item x="(\d+)"/g)].map((m) => +m[1]); ok(items.every((x) => x < 3), "항목 번호가 공유 항목 안 " + items); }
const c1 = await checkOoxml(b1); ok(c1.ok, "구조 검사 " + c1.errors.join(" | "));
const f1 = path.join(HERE, "out", "pivot2-edit.xlsx");
const py1 = openpyxlCheck(f1); ok(py1.ok && py1.info && py1.info.pivots.Pivot === 2, "openpyxl 피벗 2개 " + JSON.stringify(py1.info || py1.error));
const lo1 = await loNumbers(f1, "Pivot", "pv2a");
ok(lo1.pivots === 2, "LibreOffice 도 피벗 2개로 읽음");
ok([30, 70, 56.67].every((v) => lo1.nums.includes(v)) && !lo1.nums.includes(65), "LibreOffice 가 우리 정의(필터 서울 · 평균)로 다시 집계 " + JSON.stringify(lo1.nums));

console.log("[4] 새 피벗 테이블 만들기");
await P.click('.xs-tab:has-text("Data")');
await S(() => window.__fxSheet.select("B3")); await S(() => window.__fxSheet.fns.createPivot());
await P.waitForSelector(".fx-dlg-back .xs-pvwhere");
eq(await P.inputValue(".fx-dlg-back .fx-input"), "Data!A1:C9", "원본 범위 자동(현재 영역)");
await P.click(".fx-dlg-back .fx-primary");
await P.waitForSelector(".xs-pvdlg");
eq(await S(() => window.__fxSheet.sheet()), "Sheet3", "새 워크시트(Sheet3)로");
eq(await S(() => [...document.querySelectorAll(".xs-tab")].map((x) => x.textContent.trim()).slice(0, 3)), ["Sheet3", "Data", "Pivot"], "원본 시트 앞에 끼움");
await P.click('.xs-pvfield[data-fld="0"] input'); await P.click('.xs-pvfield[data-fld="2"] input');
eq(await S(() => ["rows", "vals"].map((a) => [...document.querySelectorAll(`.xs-pvarea[data-area="${a}"] .xs-pvname`)].map((x) => x.textContent))), [["지역"], ["합계 : 금액"]], "체크하면 글자는 행 · 숫자는 값");
await P.dragAndDrop('.xs-pvfield[data-fld="1"]', '.xs-pvarea[data-area="cols"] .xs-pvhead');
await P.click(".xs-pvdlg .fx-primary");
eq(await col("A", 3, 8, "Sheet3"), ["합계 : 금액", "행 레이블", "대구", "부산", "서울", "총합계"], "새 피벗: 행");
eq([await text("B3", "Sheet3"), await text("B4", "Sheet3"), await text("C4", "Sheet3"), await text("D4", "Sheet3")], ["열 레이블", "배", "사과", "총합계"], "새 피벗: 열(끌어 놓은 제품)");
eq(await col("D", 5, 8, "Sheet3"), ["130", "80", "170", "380"], "새 피벗: 합계");
const b2 = await t.save("out/pivot2-new.xlsx");
const z2 = await JSZip.loadAsync(b2), T2 = async (p) => (z2.file(p) ? z2.file(p).async("string") : "");
const wb2 = await T2("xl/workbook.xml");
ok((wb2.match(/<pivotCache /g) || []).length === 2 && /<pivotCache cacheId="2"/.test(wb2), "workbook: 피벗 캐시 2개(새 것 cacheId 2)");
const newPt = Object.keys(z2.files).filter((n) => /^xl\/pivotTables\/pivotTable\d+\.xml$/.test(n));
ok(newPt.length === 3, "피벗 표 부품 3개 " + newPt);
const s3rel = await T2("xl/worksheets/_rels/sheet1.xml.rels") + await T2("xl/worksheets/_rels/sheet3.xml.rels") + await T2("xl/worksheets/_rels/sheet2.xml.rels");
ok(/pivotTables\/pivotTable3\.xml/.test(s3rel), "새 시트 → 새 피벗 표 관계");
const npx = await T2("xl/pivotTables/pivotTable3.xml");
ok(/name="피벗 테이블1"/.test(npx) && /cacheId="2"/.test(npx) && /<colFields count="1"><field x="1"\/>/.test(npx) && /<location ref="A3:D8"/.test(npx), "새 피벗 정의(이름 · 캐시 · 열 · 위치)");
const c2 = await checkOoxml(b2); ok(c2.ok, "구조 검사 " + c2.errors.join(" | "));
const f2 = path.join(HERE, "out", "pivot2-new.xlsx");
const py2 = openpyxlCheck(f2); ok(py2.ok && py2.info && py2.info.pivots.Sheet3 === 1, "openpyxl 새 시트 피벗 1개 " + JSON.stringify(py2.info || py2.error));
const lo2 = await loNumbers(f2, "Sheet3", "pv2b");
ok([130, 80, 170, 380, 120, 260].every((v) => lo2.nums.includes(v)), "LibreOffice 가 새 피벗을 다시 집계 " + JSON.stringify(lo2.nums));
await P.keyboard.press("Control+z"); await P.keyboard.press("Control+z");
ok(await S(() => window.__fxSheet.fns.pivots().length) === 2 && !(await S(() => [...document.querySelectorAll(".xs-tab")].map((x) => x.textContent.trim()))).includes("Sheet3"), "되돌리기 두 번 → 새 피벗 · 새 시트 없어짐");
ok(t.errors.length === 0 && t.external.length === 0, "오류 · 바깥 요청 0 " + t.errors.join("\n"));
await t.close();

console.log("[5] 피벗이 없던 문서에 새로 만들기(빈 통합 문서)");
const t3 = await open("blank.xlsx"); const P3 = t3.page;
await P3.evaluate(() => window.__fxSheet.select("A1"));
for (const row of [["이름", "점수"], ["갑", "3"], ["을", "5"], ["갑", "4"]]) { for (const v of row) { await P3.keyboard.type(v); await P3.keyboard.press("Tab"); } await P3.keyboard.press("Enter"); }
await P3.evaluate(() => window.__fxSheet.select("A1")); await P3.evaluate(() => window.__fxSheet.fns.createPivot());
await P3.waitForSelector(".fx-dlg-back .xs-pvwhere");
await P3.selectOption(".xs-pvwhere", "here"); await P3.fill(".xs-pvat", "D2");
await P3.click(".fx-dlg-back .fx-primary"); await P3.waitForSelector(".xs-pvdlg");
await P3.click('.xs-pvfield[data-fld="0"] input'); await P3.click('.xs-pvfield[data-fld="1"] input');
await P3.click(".xs-pvdlg .fx-primary");
const t3x = (a) => P3.evaluate((a) => window.__fxSheet.text(a), a);
eq([await t3x("D2"), await t3x("E2"), await t3x("D3"), await t3x("E3"), await t3x("D4"), await t3x("E4"), await t3x("D5"), await t3x("E5")], ["행 레이블", "합계 : 점수", "갑", "7", "을", "5", "총합계", "12"], "같은 시트 D2 에 피벗");
const b3 = await t3.save("out/pivot2-blank.xlsx");
const c3 = await checkOoxml(b3); ok(c3.ok, "구조 검사 " + c3.errors.join(" | "));
const z3 = await JSZip.loadAsync(b3);
ok(/<pivotCaches><pivotCache cacheId="1" r:id="rId\d+"\/><\/pivotCaches>/.test(await z3.file("xl/workbook.xml").async("string")), "workbook 에 pivotCaches 새로 만듦");
const lo3 = await loNumbers(path.join(HERE, "out", "pivot2-blank.xlsx"), "Sheet1", "pv2c");
ok(lo3.pivots === 1 && [7, 5, 12].every((v) => lo3.nums.includes(v)), "LibreOffice 도 피벗으로 읽고 다시 집계 " + JSON.stringify(lo3.nums));
ok(t3.errors.length === 0 && t3.external.length === 0, "오류 · 바깥 요청 0 " + t3.errors.join("\n"));
await t3.close(); stop();
console.log(fails ? `\n실패 ${fails}개` : "\n모두 통과");
process.exit(fails ? 1 : 0);
