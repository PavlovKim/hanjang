// 표 편집기 엑셀 부가 기능 시험(마우스·키로 눌러 봄): node test/sheet-extras.test.mjs
// 여러 범위 · 조건부 서식 · 유효성 · 메모 · 링크 · 이름 · 표 · 행 삽입 시 따라 움직임 · 보호 · 그룹 · 시트 숨기기 ·
// 선택하여 붙여넣기 · 텍스트 나누기 · 중복 제거 · 자동 채우기 옵션 · 참조 추적 · 빠른 분석 · 수식 보기 → 저장 → ExcelJS · openpyxl · LibreOffice · 구조 검사
import { open, stop } from "./lib.mjs";
import fs from "node:fs"; import path from "node:path"; import { execFileSync } from "node:child_process";
import { createRequire } from "node:module"; import { fileURLToPath } from "node:url";
import { checkOoxml, loRoundtrip } from "./sheet-ooxml.mjs";
const require = createRequire(import.meta.url);
const ExcelJS = require("../build/node_modules/exceljs"), JSZip = require("../build/node_modules/jszip");
const HERE = path.dirname(fileURLToPath(import.meta.url)), PY = path.join(HERE, "..", "build", "pyvenv", "bin", "python");
let fails = 0;
const ok = (c, msg) => { console.log((c ? "  ✓ " : "  ✗ ") + msg); if (!c) fails++; };
const eq = (a, b, msg) => ok(JSON.stringify(a) === JSON.stringify(b), `${msg} (${JSON.stringify(a)}${JSON.stringify(a) === JSON.stringify(b) ? "" : " ≠ " + JSON.stringify(b)})`);

const t = await open("blank.xlsx"); const P = t.page;
const S = (fn, ...a) => P.evaluate(fn, ...a);
const text = (a) => S((a) => window.__fxSheet.text(a), a);
const raw = (a) => S((a) => window.__fxSheet.raw(a), a);
const sel = (a) => S((a) => window.__fxSheet.select(a), a);
const rect = (a) => S((a) => window.__fxSheet.rect(a), a);
const click = async (a, o = {}) => { const p = await rect(a); for (const m of o.modifiers || []) await P.keyboard.down(m); await P.mouse.click(p.x, p.y, { button: o.button }); for (const m of o.modifiers || []) await P.keyboard.up(m); };
const typeRows = async (start, rows) => { await sel(start); for (const r of rows) { for (let i = 0; i < r.length; i++) { if (r[i] !== "") await P.keyboard.type(String(r[i])); await P.keyboard.press(i < r.length - 1 ? "Tab" : "Enter"); } } };
const menuItem = async (title, item) => { await P.click(`#tools button[title^="${title}"]`); await P.click(`.fx-menu .fx-item:has-text("${item}")`); };
const dlg = () => P.$(".fx-dlg-back");
const dlgOk = async () => { await P.click(".fx-dlg-back .fx-dlg-foot .fx-primary"); await P.waitForTimeout(50); };
const dlgText = () => S(() => { const d = document.querySelector(".fx-dlg-back"); return d ? d.innerText : null; });
const cellOf = (a) => S((a) => { const s = window.__fxSheet, t = window.__fxSheet; const m = /^([A-Z]+)(\d+)$/.exec(a); let c = 0; for (const ch of m[1]) c = c * 26 + ch.charCodeAt(0) - 64; const cell = s.cur().cells.get((+m[2] - 1) * 16384 + c - 1); return cell ? JSON.parse(JSON.stringify(cell)) : null; }, a);

console.log("[1] 여러 범위 고르기(Ctrl+누르기)");
await typeRows("A1", [["이름", "점수", "반"], ["가", 10, "A"], ["나", 20, "B"], ["다", 30, "A"], ["라", 40, "B"], ["다", 30, "A"]]);
await click("A2"); await click("C4", { modifiers: ["Control"] });
eq(await S(() => window.__fxSheet.multi()), 1, "Ctrl+누르기로 두 번째 범위");
await click("B5", { modifiers: ["Control"] });
eq(await S(() => window.__fxSheet.allSel().length), 3, "범위 3개");
ok(/개수: 3/.test(await S(() => window.__fxSheet.summary())) && /합계: 40/.test(await S(() => window.__fxSheet.summary())), "상태 표시줄 요약이 모든 범위 " + await S(() => window.__fxSheet.summary()));
await P.keyboard.press("Control+b");
ok((await cellOf("A2")).s.font.bold && (await cellOf("C4")).s.font.bold && (await cellOf("B5")).s.font.bold, "굵게가 세 범위 모두에");
await P.keyboard.press("Control+c"); await P.waitForTimeout(50);
ok(/여러 범위/.test(await dlgText() || ""), "여러 범위 복사는 엑셀처럼 막음");
await dlgOk();
await click("A2"); ok(await S(() => window.__fxSheet.multi()) === 0, "그냥 누르면 여러 범위 풀림");
await P.keyboard.press("Control+z");

console.log("[2] 조건부 서식 · 데이터 막대 · 색조 · 아이콘");
await sel("B2:B6"); await menuItem("조건부 서식", "셀 강조: 보다 큼");
await P.fill(".fx-dlg-back input.fx-input", "25"); await dlgOk();
let deco = Object.fromEntries(await S(() => window.__fxSheet.deco()));
ok(deco.B4 && deco.B4.fill && deco.B5 && deco.B5.fill && !deco.B2 && !deco.B3, "25 보다 큰 칸만 칠함 " + Object.keys(deco).join(","));
await S(() => window.__fxSheet.render());
ok(await S(() => getComputedStyle([...document.querySelectorAll(".xs-bgs .b")].find((n) => n.style.background)).backgroundColor) !== null, "칠한 바탕이 그려짐");
await typeRows("E1", [["값"], [5], [50], [100]]);
await sel("E2:E4"); await menuItem("조건부 서식", "데이터 막대: 파랑");
await S(() => window.__fxSheet.render()); await P.waitForTimeout(30);
eq(await S(() => document.querySelectorAll(".xs-bar").length), 3, "데이터 막대 3개");
await menuItem("조건부 서식", "아이콘: 화살표");
await S(() => window.__fxSheet.render()); await P.waitForTimeout(30);
eq(await S(() => [...document.querySelectorAll(".xs-ic")].map((n) => n.textContent).join("")), "▼▶▲", "아이콘 집합(화살표)");
await sel("F2:F4"); for (const v of [1, 2, 3]) { await P.keyboard.type(String(v)); await P.keyboard.press("Enter"); }
await sel("F2:F4"); await menuItem("조건부 서식", "색조: 녹색-노랑-빨강");
deco = Object.fromEntries(await S(() => window.__fxSheet.deco()));
ok(deco.F2 && deco.F4 && deco.F2.fill !== deco.F4.fill, "색조 " + (deco.F2 && deco.F2.fill) + " → " + (deco.F4 && deco.F4.fill));
await menuItem("조건부 서식", "규칙 관리"); ok(/데이터 막대|색조|보다 큼|cellIs|막대/.test(await dlgText()), "규칙 관리자에 규칙 목록"); await P.keyboard.press("Escape");

console.log("[3] 데이터 유효성(목록 ▾ · 거부)");
await sel("G2:G6"); await menuItem("데이터 도구", "데이터 유효성 검사");
await P.selectOption(".fx-dlg-back select.fx-select >> nth=0", "list");
await P.fill(".fx-dlg-back input.fx-input >> nth=0", "사과,배,감"); await dlgOk();
await click("G3"); await P.waitForTimeout(30);
ok(!!(await P.$(".xs-dvbtn")), "목록 단추 ▾ 보임");
await P.click(".xs-dvbtn"); await P.click('.xs-dvlist .fx-item:has-text("배")');
eq(await text("G3"), "배", "목록에서 골라 넣기");
await click("G4"); await P.keyboard.type("포도"); await P.keyboard.press("Enter");
ok(/유효성|일치/.test(await dlgText() || ""), "목록에 없는 값은 막음(중지)"); await dlgOk();
eq(await text("G4"), "", "막은 값은 안 들어감");
await click("G4"); await P.keyboard.press("Alt+ArrowDown"); ok(!!(await P.$(".xs-dvlist")), "Alt+↓ 로 목록 열기"); await P.keyboard.press("Escape"); await click("H1");

console.log("[4] 메모 · 하이퍼링크");
await click("H2"); await P.keyboard.press("Shift+F2"); await P.fill(".fx-dlg-back textarea", "검토 필요"); await dlgOk();
eq((await cellOf("H2")).note, "검토 필요", "메모 저장");
await S(() => window.__fxSheet.render()); ok(await S(() => document.querySelectorAll(".xs-note").length) >= 1, "빨간 메모 표시");
{ const p = await rect("H2"); await P.mouse.move(p.x, p.y); await P.waitForTimeout(50); ok(await S(() => { const n = document.querySelector(".xs-notetip"); return n && n.style.display !== "none" && /검토 필요/.test(n.textContent); }), "올리면 메모 보임"); }
await click("H3"); await P.keyboard.press("Control+k");
await P.fill(".fx-dlg-back input.fx-input >> nth=0", "예시"); await P.fill(".fx-dlg-back input.fx-input >> nth=1", "https://example.com/"); await dlgOk();
eq([await text("H3"), (await cellOf("H3")).link], ["예시", "https://example.com/"], "하이퍼링크");
await click("H4"); await P.keyboard.press("Control+k");
await P.fill(".fx-dlg-back input.fx-input >> nth=0", "아래로"); await P.fill(".fx-dlg-back input.fx-input >> nth=1", "#Sheet1!A30"); await dlgOk();
await click("A1"); await click("H4"); await P.waitForTimeout(50);
eq(await P.inputValue(".xs-name"), "A30", "문서 안 링크 누르면 이동");
await click("H3"); await P.waitForTimeout(50);
ok((await t.msgs()).some((m) => m.type === "openLink" && m.url === "https://example.com/"), "바깥 링크는 확장에 열기 요청(openLink)");

console.log("[5] 이름 정의 · 이름 관리자");
await sel("B2:B6"); await P.fill(".xs-name", "점수들"); await P.press(".xs-name", "Enter");
await click("I1"); await P.keyboard.type("=SUM(점수들)"); await P.keyboard.press("Enter");
eq(await text("I1"), "130", "이름 상자로 정의한 이름을 수식에서");
await P.keyboard.press("Control+F3"); ok(/점수들/.test(await dlgText()), "이름 관리자에 보임"); await P.keyboard.press("Escape");

console.log("[6] 표 서식(Ctrl+T)");
await sel("A1:C6"); await P.keyboard.press("Control+t"); await P.waitForTimeout(30);
if (await dlg()) await dlgOk();
eq(await S(() => window.__fxSheet.cur().tables.length), 1, "표 하나");
deco = Object.fromEntries(await S(() => window.__fxSheet.deco()));
ok(deco.A1 && deco.A1.thead && deco.A1.tbg, "머리글 줄 색");

console.log("[7] 행 삽입 · 삭제 때 조건부 서식 · 유효성 · 이름 · 표 · 인쇄 영역 · 필터가 따라감");
await sel("A1:C6"); await menuItem("인쇄", "인쇄 영역 설정");
await click("A1"); await click("A1", { button: "right" }); await P.click('.fx-menu .fx-item:has-text("위에 행 1개 삽입")');
const st = await S(() => { const c = window.__fxSheet.cur(); const g = (x) => `${x.r1},${x.c1},${x.r2},${x.c2}`; return { cf: c.cf.map((b) => b.ranges.map(g).join("|")), dv: c.dv.map((d) => d.ranges.map(g).join("|")), tb: c.tables.map((x) => g(x.g)), pa: c.page && c.page.printArea, nm: (() => { const l = window.__fxSheet.book.names.get("점수들"); return l && g(l[0]); })() }; });
ok(st.cf.includes("2,1,6,1"), "조건부 서식 B3:B7 로 " + st.cf.join(" "));
ok(st.dv.includes("2,6,6,6"), "유효성 G3:G7 로 " + st.dv.join(" "));
eq(st.tb, ["1,0,6,2"], "표 A2:C7 로");
ok(/A2:\$?C\$?7|\$A\$2:\$C\$7/.test(st.pa || ""), "인쇄 영역 따라감 " + st.pa);
eq(st.nm, "2,1,6,1", "이름 따라감");
eq(await raw("I2"), "=SUM(점수들)", "수식 그대로"); eq(await text("I2"), "130", "값 그대로");
await P.keyboard.press("Control+z");
eq(await S(() => window.__fxSheet.cur().tables.map((x) => x.g.r1)), [0], "되돌리면 표도 제자리");

console.log("[8] 그룹(윤곽) 접기 · 펼치기");
await click("A3", { button: "left" }); await S(() => window.__fxSheet.select("3:4"));
await P.keyboard.press("Shift+Alt+ArrowRight");
await S(() => window.__fxSheet.render()); await P.waitForTimeout(30);
ok(!!(await P.$(".xs-ogb")), "+/− 단추");
await P.click(".xs-ogb"); await S(() => window.__fxSheet.render());
ok(await S(() => window.__fxSheet.cur().rowMeta.get(2).hidden && window.__fxSheet.cur().rowMeta.get(3).hidden), "접기 → 3·4행 숨김");
await P.click(".xs-ogb"); ok(await S(() => !window.__fxSheet.cur().rowMeta.get(2).hidden), "펼치기");

console.log("[9] 선택하여 붙여넣기(값 · 행/열 바꿈) · 자동 채우기 옵션");
await sel("I1"); await P.keyboard.press("Control+c");
await sel("J1"); await P.keyboard.press("Control+Alt+v");
await P.check('.fx-dlg-back input[name="xs-psw"][value="values"]'); await dlgOk();
eq([await raw("J1"), await text("J1")], ["130", "130"], "값만 붙여넣기");
await sel("B2:C3"); await P.keyboard.press("Control+c"); await sel("K1"); await P.keyboard.press("Control+Alt+v");
await P.click('.fx-dlg-back label:has-text("행/열 바꿈") input'); await dlgOk();
eq([await text("K1"), await text("L1"), await text("K2"), await text("L2")], ["10", "20", "A", "B"], "행/열 바꿈");
await typeRows("M1", [[1], [2]]); await sel("M1:M2");
{ const h = await P.$(".xs-fillh"); const hb = await h.boundingBox(); const e = await rect("M5"); await P.mouse.move(hb.x + 4, hb.y + 4); await P.mouse.down(); await P.mouse.move(e.x, e.y, { steps: 5 }); await P.mouse.up(); }
eq(await text("M5"), "5", "연속 채우기");
ok(!!(await P.$(".xs-afo")), "자동 채우기 옵션 단추");
await P.click(".xs-afo"); await P.click('.fx-menu .fx-item:has-text("셀 복사")');
eq([await text("M3"), await text("M4"), await text("M5")], ["1", "2", "1"], "셀 복사로 바꿈");

console.log("[10] 텍스트 나누기 · 중복 제거");
await typeRows("O1", [["가,1"], ["나,2"], ["가,1"]]);
await sel("O1:O3"); await menuItem("데이터 도구", "텍스트 나누기"); await dlgOk();
eq([await text("O1"), await text("P1"), await text("P2")], ["가", "1", "2"], "쉼표로 나눔");
await sel("O1:P3"); await menuItem("데이터 도구", "중복된 항목 제거");
const hd = await P.$('.fx-dlg-back label:has-text("머리글") input'); if (await hd.isChecked()) await hd.click();
await dlgOk(); await P.waitForTimeout(50);
ok(/1개를 찾아 제거/.test(await dlgText() || ""), "중복 1개 제거 알림"); await dlgOk();
eq([await text("O2"), await text("O3")], ["나", ""], "중복 줄 사라짐");

console.log("[11] 참조 추적 · 수식 보기 · 빠른 분석");
await click("I1"); await menuItem("검토", "참조되는 셀 추적"); await S(() => window.__fxSheet.render());
ok(!!(await P.$(".xs-arrows")), "추적 화살표");
await P.keyboard.press("Control+`"); await S(() => window.__fxSheet.render());
ok(await S(() => [...document.querySelectorAll(".xs-txts .t")].some((n) => n.textContent === "=SUM(점수들)")), "Ctrl+` 수식 보기");
await P.keyboard.press("Control+`");
await sel("B2:B6"); await P.keyboard.press("Control+q");
ok(await S(() => [...document.querySelectorAll(".fx-menu")].some((n) => /데이터 막대/.test(n.textContent))), "빠른 분석 메뉴");
await P.click('.fx-menu .fx-item:has-text("합계: 합계(아래 행)")');
eq(await raw("B7"), "=SUM(B2:B6)", "빠른 분석 합계");

console.log("[12] 시트 숨기기 · 시트 보호");
await P.click(".xs-addtab"); await P.waitForTimeout(50);
eq(await S(() => window.__fxSheet.sheet()), "Sheet2", "새 시트");
await P.click('.xs-tab:has-text("Sheet2")', { button: "right" }); await P.click('.fx-menu .fx-item:has-text("숨기기")');
eq(await S(() => [...document.querySelectorAll(".xs-tab")].map((n) => n.textContent)), ["Sheet1"], "Sheet2 숨김");
await P.click('.xs-tab:has-text("Sheet1")', { button: "right" }); await P.click('.fx-menu .fx-item:has-text("숨기기 취소")'); await dlgOk();
eq(await S(() => window.__fxSheet.sheet()), "Sheet2", "숨기기 취소");
await P.click('.xs-tab:has-text("Sheet2")', { button: "right" }); await P.click('.fx-menu .fx-item:has-text("숨기기")');
await sel("Q1"); await menuItem("검토", "셀 잠금 해제");
await menuItem("검토", "시트 보호"); await P.fill('.fx-dlg-back input[type=password] >> nth=0', "pw"); await P.fill('.fx-dlg-back input[type=password] >> nth=1', "pw"); await dlgOk();
await P.waitForFunction(() => !!window.__fxSheet.cur().protect, null, { timeout: 20000 });
ok(!!(await S(() => window.__fxSheet.cur().protect.hashValue)), "SHA-512 암호 해시");
await click("A2"); await P.keyboard.type("x"); await P.waitForTimeout(50);
ok(/보호/.test(await dlgText() || ""), "잠긴 칸 입력 막음"); await dlgOk();
eq(await text("A2"), "가", "값 그대로");
await click("Q1"); await P.keyboard.type("열림"); await P.keyboard.press("Enter");
eq(await text("Q1"), "열림", "잠금 푼 칸은 입력됨");
await click("A2"); await P.keyboard.press("Delete"); if (await dlg()) await dlgOk();
eq(await text("A2"), "가", "Delete 도 막음");

console.log("[13] 저장 → ExcelJS · 구조 검사 · openpyxl · LibreOffice");
const bytes = await t.save("out/sheet-extras.xlsx");
const f = path.join(HERE, "out", "sheet-extras.xlsx");
const wb = new ExcelJS.Workbook(); await wb.xlsx.load(bytes);
const ws = wb.getWorksheet("Sheet1");
ok(ws.conditionalFormattings && ws.conditionalFormattings.length >= 4, "조건부 서식 저장 " + (ws.conditionalFormattings || []).length);
ok(ws.dataValidations.model["G3"] && ws.dataValidations.model["G3"].type === "list", "유효성 저장");
{ const cm = Object.keys((await JSZip.loadAsync(bytes)).files).find((n) => /xl\/comments\d*\.xml$/.test(n)); ok(cm && /<comment ref="H2"[^>]*>.*검토 필요/.test(await (await JSZip.loadAsync(bytes)).file(cm).async("string")), "메모 저장(빈 칸 메모)"); }
eq(ws.getCell("H3").value && ws.getCell("H3").value.hyperlink, "https://example.com/", "링크 저장");
ok(ws.getRow(3).outlineLevel === 1, "그룹 저장");
ok(wb.getWorksheet("Sheet2").state === "hidden", "숨긴 시트 저장");
ok(ws.sheetProtection && ws.sheetProtection.hashValue, "시트 보호 저장");
ok(ws.getCell("Q1").style.protection && ws.getCell("Q1").style.protection.locked === false, "잠금 해제 칸 저장");
const z = await JSZip.loadAsync(bytes), wbx = await z.file("xl/workbook.xml").async("string");
ok(/<definedName name="점수들">Sheet1!\$B\$2:\$B\$6<\/definedName>/.test(wbx), "이름 저장 " + (wbx.match(/<definedNames>.*<\/definedNames>/) || [""])[0]);
ok(/_xlnm\.Print_Area/.test(wbx), "인쇄 영역 저장");
ok(Object.keys(z.files).some((n) => /xl\/tables\/table\d+\.xml/.test(n)), "표 저장");
const c = await checkOoxml(bytes); ok(c.ok, "구조 검사 " + c.errors.join(" | ")); if (c.warnings.length) console.log("    주의: " + c.warnings.join(" | "));
if (fs.existsSync(PY)) {
  const out = execFileSync(PY, ["-c", `
import openpyxl,json,sys
wb=openpyxl.load_workbook(sys.argv[1]); ws=wb["Sheet1"]
print(json.dumps({"cf":len(ws.conditional_formatting),"dv":len(ws.data_validations.dataValidation),"note":ws["H2"].comment.text if ws["H2"].comment else None,"link":ws["H3"].hyperlink.target if ws["H3"].hyperlink else None,"names":list(wb.defined_names.keys()),"tables":list(ws.tables.keys()),"prot":ws.protection.sheet,"hidden":wb["Sheet2"].sheet_state,"pa":ws.print_area}, ensure_ascii=False))`, f]).toString();
  const o = JSON.parse(out);
  ok(o.cf >= 3 && o.dv >= 1 && o.note === "검토 필요" && o.link === "https://example.com/" && o.names.includes("점수들") && o.tables.length === 1 && o.prot && o.hidden === "hidden" && o.pa, "openpyxl 로 다 읽힘 " + out.trim());
} else console.log("    (openpyxl 없음 — 건너뜀)");
const lo = loRoundtrip(f, "xlsx", "sheet-extras");
{ const w2 = new ExcelJS.Workbook(); await w2.xlsx.load(fs.readFileSync(lo)); const s2 = w2.getWorksheet("Sheet1"); ok(s2.getCell("I1").value && s2.getCell("I1").value.result === 130, "LibreOffice 로 다시 계산 130 " + JSON.stringify(s2.getCell("I1").value)); ok((s2.conditionalFormattings || []).length >= 1, "LibreOffice 도 조건부 서식 읽음"); }
ok(t.errors.length === 0, "페이지 오류 없음 " + t.errors.join("\n"));
ok(t.external.length === 0, "바깥 요청 0");
await t.close(); stop();
console.log(fails ? `\n실패 ${fails}개` : "\n모두 통과");
process.exit(fails ? 1 : 0);
