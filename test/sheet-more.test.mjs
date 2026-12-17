// 표 편집기 엑셀 기능 ⑥ 시험: node test/sheet-more.test.mjs
// 사용자 지정 정렬(여러 기준) · 셀 서식 대화상자 전체(표시 형식·맞춤·글꼴·테두리·채우기·보호) · 숫자/텍스트/상위 10 필터 ·
// 찾기(찾는 위치·선택 영역·모두 찾기 목록) · 오류 검사 · 함수 마법사 · 목표값 찾기 · 시나리오 · 스파크라인 · 차트 서식 · 창 나누기
// → 저장 → ExcelJS · XML · 구조 검사 · openpyxl · LibreOffice → 다시 열기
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
const text = (a, sh) => S(([a, sh]) => window.__fxSheet.text(a, sh), [a, sh]);
const raw = (a) => S((a) => window.__fxSheet.raw(a), a);
const sel = (a) => S((a) => window.__fxSheet.select(a), a);
const rect = (a) => S((a) => window.__fxSheet.rect(a), a);
const click = async (a, o = {}) => { const p = await rect(a); await P.mouse.click(p.x, p.y, { button: o.button }); };
const typeRows = async (start, rows) => { await sel(start); for (const r of rows) { for (let i = 0; i < r.length; i++) { if (r[i] !== "") await P.keyboard.type(String(r[i])); await P.keyboard.press(i < r.length - 1 ? "Tab" : "Enter"); } } };
const menuItem = async (title, item) => { await P.click(`#tools button[title^="${title}"]`); await P.click(`.fx-menu .fx-item:has-text("${item}")`); };
const ctxItem = async (a, item) => { await click(a, { button: "right" }); await P.click(`.fx-menu .fx-item:has-text("${item}")`); };
const dlgOk = async () => { await P.click(".fx-dlg-back >> nth=-1 >> .fx-dlg-foot .fx-primary"); await P.waitForTimeout(60); };
const dlgText = () => S(() => { const d = [...document.querySelectorAll(".fx-dlg-back")].pop(); return d ? d.innerText : null; });
const cellOf = (a) => S((a) => { const m = /^([A-Z]+)(\d+)$/.exec(a); let c = 0; for (const ch of m[1]) c = c * 26 + ch.charCodeAt(0) - 64; const cell = window.__fxSheet.cur().cells.get((+m[2] - 1) * 16384 + c - 1); return cell ? JSON.parse(JSON.stringify(cell)) : null; }, a);
const fn = (name, ...a) => S(([n, a]) => window.__fxSheet.fns[n](...a), [name, a]);

console.log("[1] 사용자 지정 정렬 — 부서 오름차순, 그다음 점수 내림차순");
await typeRows("A1", [["이름", "부서", "점수"], ["가", "영업", 30], ["나", "개발", 50], ["다", "영업", 50], ["라", "개발", 20], ["마", "영업", 40]]);
await sel("B3");
await menuItem("데이터 도구", "사용자 지정 정렬");
ok(/머리글/.test(await dlgText()), "정렬 대화상자");
await P.selectOption(".xs-sortlv .xs-chks >> nth=0 >> select >> nth=0", "1");
await P.click('.fx-dlg-back button:has-text("+ 기준 추가")');
await P.selectOption(".xs-sortlv .xs-chks >> nth=1 >> select >> nth=0", "2");
await P.selectOption(".xs-sortlv .xs-chks >> nth=1 >> select >> nth=2", "desc");
await dlgOk();
eq(await Promise.all(["A2", "A3", "A4", "A5", "A6"].map((a) => text(a))), ["나", "라", "다", "마", "가"], "두 기준 정렬");
await P.keyboard.press("Control+z");
eq(await text("A2"), "가", "정렬 되돌리기");
await P.keyboard.press("Control+y");

console.log("[2] 셀 서식(Ctrl+1) — 여섯 탭");
await sel("D2"); await P.keyboard.type("1234.5"); await P.keyboard.press("Enter");
await sel("D2"); await P.keyboard.press("Control+1");
ok(await P.$(".xs-fmtdlg.xs-fmt2") !== null, "탭 있는 셀 서식 대화상자");
eq(await S(() => [...document.querySelectorAll(".xs-tabsel button")].map((b) => b.textContent)), ["표시 형식", "맞춤", "글꼴", "테두리", "채우기", "보호"], "탭 여섯 개");
await P.selectOption(".xs-fmt2 .xs-fpane >> nth=0 >> select >> nth=0", "currency");
await P.fill('.xs-fmt2 .xs-fpane >> nth=0 >> input[type=number]', "0");
ok(/₩/.test(await P.inputValue(".xs-fmt2 .fx-dlg-col input.fx-input")) && /보기: ₩1,235/.test(await P.textContent(".xs-fmt2 .xs-fprev")), "통화 범주 → 서식 코드 · 보기 " + await P.inputValue(".xs-fmt2 .fx-dlg-col input.fx-input"));
await P.click('.xs-tabsel button[data-t="align"]');
await P.selectOption(".xs-fpane:visible select >> nth=0", "center");
await P.fill(".xs-fpane:visible input[type=number] >> nth=1", "45");
await P.click('.xs-fpane:visible label:has-text("셀에 맞춤")');
await P.click('.xs-tabsel button[data-t="font"]');
await P.selectOption(".xs-fpane:visible select >> nth=2", "double");
await P.click('.xs-fpane:visible label:has-text("위 첨자")');
await P.click('.xs-tabsel button[data-t="border"]');
await P.selectOption(".xs-fpane:visible select >> nth=0", "thick");
await P.click('.xs-fpane:visible button:has-text("윤곽선")');
await P.click('.xs-fpane:visible button:has-text("대각선 ↘")');
ok(await S(() => document.querySelectorAll(".xs-bprev line").length) === 5, "테두리 보기에 선 5개");
await P.click('.xs-tabsel button[data-t="fill"]');
await P.selectOption(".xs-fpane:visible select >> nth=0", "darkGrid");
await P.fill('.xs-fpane:visible input[type=color] >> nth=0', "#ffff00");
await P.click('.xs-tabsel button[data-t="prot"]');
await P.click('.xs-fpane:visible label:has-text("숨김")');
await dlgOk();
{
  const s = (await cellOf("D2")).s;
  ok(/₩/.test(s.numFmt) && !/\.0/.test(s.numFmt), "표시 형식 " + s.numFmt);
  eq([s.alignment.horizontal, s.alignment.textRotation, s.alignment.shrinkToFit], ["center", 45, true], "맞춤 · 각도 · 셀에 맞춤");
  eq([s.font.underline, s.font.vertAlign], ["double", "superscript"], "이중 밑줄 · 위 첨자");
  eq([s.border.top.style, s.border.left.style, s.border.diagonal && s.border.diagonal.down], ["thick", "thick", true], "굵은 윤곽선 · 대각선");
  eq([s.fill.pattern, s.fill.bgColor.argb], ["darkGrid", "FFFFFF00"], "무늬 채우기");
  eq(s.protection, { locked: true, hidden: true }, "보호: 숨김");
}
eq(await text("D2"), "₩1,235", "통화 표시");
await S(() => window.__fxSheet.render()); await P.waitForTimeout(30);
ok(/rotate\(-45deg\)/.test(await S(() => document.querySelector('.xs-txts .t[data-a="D2"] span').getAttribute("style") || "")), "45° 회전해서 그림");
ok(await S(() => document.querySelectorAll(".xs-diag line").length) >= 1, "대각선 테두리 그림");
ok(/repeating/.test(await S(() => [...document.querySelectorAll(".xs-bgs .b")].map((n) => n.getAttribute("style")).join(" "))), "무늬 채우기 그림");
await P.keyboard.press("Control+z");
ok(!(await cellOf("D2")).s, "셀 서식 한 번에 되돌리기");
await P.keyboard.press("Control+y");

console.log("[3] 숫자 · 텍스트 · 상위 10 필터");
await sel("A1"); await P.keyboard.press("Control+Shift+L");
await P.click('.xs-fbtn[data-fc="2"]'); await P.click('.fx-pop .fx-item:has-text("보다 큼…"), .xs-filter .fx-item:has-text("보다 큼…")');
await P.selectOption(".fx-dlg-back select >> nth=0", "greaterThan"); await P.fill(".fx-dlg-back input.fx-input >> nth=0", "35"); await dlgOk();
const hidden = () => S(() => { const s = window.__fxSheet.cur(); return [1, 2, 3, 4, 5].filter((r) => (s.rowMeta.get(r) || {}).fh).map((r) => r + 1); });
eq(await hidden(), [3, 6], "점수 > 35 (라 20 · 가 30 숨김)");
await P.click('.xs-fbtn[data-fc="1"]'); await P.click('.xs-filter .fx-item:has-text("포함…")');
await P.selectOption(".fx-dlg-back select >> nth=0", "contains"); await P.fill(".fx-dlg-back input.fx-input >> nth=0", "영"); await dlgOk();
eq(await hidden(), [2, 3, 6], "부서에 '영' 포함 + 점수 > 35");
await P.click('.xs-fbtn[data-fc="2"]'); await P.click('.xs-filter .fx-item:has-text("상위 10…")');
await P.fill(".fx-dlg-back input.fx-input >> nth=0", "1"); await dlgOk();
eq(await hidden(), [2, 3, 5, 6], "상위 1개(50점들) + 영업 → 다 만");
await P.click('.xs-fbtn[data-fc="2"]'); await P.click('.xs-filter .fx-item:has-text("평균 초과")');
eq(await hidden(), [2, 3, 6], "평균(38) 초과 + 영업 → 다 · 마");
await P.keyboard.press("Control+z");
eq(await S(() => window.__fxSheet.cur().filter.crit.get(2).kind), "top", "필터 되돌리기");

console.log("[4] 찾기 — 찾는 위치 · 선택 영역 · 모두 찾기 목록");
await sel("E2"); await P.keyboard.type("=C2*1"); await P.keyboard.press("Enter");
await sel("A1"); await P.keyboard.press("Control+f");
await P.fill(".xs-ff", "50");
await P.selectOption(".xs-flook", "v"); await P.click('.xs-find button[data-a="all"]');
eq(await S(() => document.querySelectorAll(".xs-fresr").length), 3, "값에서 찾기 — 수식 결과 포함 3곳");
await P.selectOption(".xs-flook", "f"); await P.click('.xs-find button[data-a="all"]');
eq(await S(() => document.querySelectorAll(".xs-fresr").length), 2, "수식에서 찾기 — 수식 칸은 수식 글자로 2곳");
eq(await S(() => window.__fxSheet.allSel().length), 2, "찾은 칸이 모두 골라짐");
await P.click(".xs-fresr >> nth=1");
eq(await P.inputValue(".xs-name"), "C4", "목록 누르면 그 칸으로");
await P.keyboard.press("Escape");
await sel("C2:C3"); await P.keyboard.press("Control+f");
ok(await P.isChecked(".xs-fsel"), "범위를 고르고 열면 '선택 영역에서만' 켜짐");
await P.selectOption(".xs-flook", "v"); await P.click('.xs-find button[data-a="all"]');
eq(await S(() => document.querySelectorAll(".xs-fresr").length), 1, "선택 영역 안에서만 1곳");
await S(() => { const c = window.__fxSheet.cur().cells; c.set(9 * 16384 + 0, { v: null, note: "확인할 것 50" }); });
await P.uncheck(".xs-fsel"); await P.selectOption(".xs-flook", "n"); await P.click('.xs-find button[data-a="all"]');
eq(await S(() => [...document.querySelectorAll(".xs-fresr span:nth-child(2)")].map((n) => n.textContent)), ["$A$10"], "메모에서 찾기");
await P.keyboard.press("Escape");

console.log("[5] 오류 검사 — 텍스트 숫자 · 수식 오류");
await sel("F30"); await P.keyboard.type("'123"); await P.keyboard.press("Enter");
await sel("G30"); await P.keyboard.type("=1/0"); await P.keyboard.press("Enter");
await S(() => window.__fxSheet.render()); await P.waitForTimeout(30);
ok(await S(() => document.querySelectorAll(".xs-errtri").length) >= 2, "초록 삼각형 " + await S(() => document.querySelectorAll(".xs-errtri").length));
await ctxItem("F30", "숫자로 변환");
eq((await cellOf("F30")).v, 123, "숫자로 변환");
await menuItem("검토", "오류 검사");
ok(/#DIV\/0!/.test(await dlgText()), "오류 검사 대화상자가 G30 의 오류를 보여 줌");
await P.click('.fx-dlg-back button:has-text("오류 무시")');
ok(/오류가 없습니다/.test(await dlgText()), "무시하면 남은 오류 없음");
await dlgOk();
await S(() => window.__fxSheet.render()); await P.waitForTimeout(30);
eq(await S(() => document.querySelectorAll(".xs-errtri").length), 0, "삼각형 사라짐");

console.log("[6] 함수 마법사(Shift+F3 · fx 단추)");
await sel("H2"); await P.keyboard.press("Shift+F3");
ok(await P.$(".xs-fnwiz") !== null, "Shift+F3 로 함수 마법사");
await P.fill(".xs-fnwiz .fx-dlg-row input.fx-input >> nth=0", "SUM");
eq(await P.inputValue(".xs-fnlist"), "SUM", "검색 → SUM");
await P.fill(".xs-fnargs input >> nth=0", "C2:C6");
ok(/= 190/.test(await P.textContent(".xs-fnwiz .xs-fprev")), "인수 넣으면 결과 미리 보기 " + await P.textContent(".xs-fnwiz .xs-fprev"));
await dlgOk();
eq(await raw("H2"), "=SUM(C2:C6)", "함수 넣기");
await sel("H2"); await P.click(".xs-fbar .xs-fx");
eq(await P.inputValue(".xs-fnargs input >> nth=0"), "", "fx 단추로도 열림");
await P.keyboard.press("Escape");
await sel("H2"); await P.keyboard.press("Shift+F3");
eq(await P.inputValue(".xs-fnargs input >> nth=0"), "C2:C6", "있는 수식의 인수를 채워서 열림");
await P.keyboard.press("Escape");

console.log("[7] 목표값 찾기");
await sel("A20"); await P.keyboard.type("5"); await P.keyboard.press("Tab"); await P.keyboard.type("=A20*3+1"); await P.keyboard.press("Enter");
await sel("B20"); await menuItem("데이터 도구", "목표값 찾기");
await P.fill(".fx-dlg-back input.fx-input >> nth=1", "31"); await P.fill(".fx-dlg-back input.fx-input >> nth=2", "A20"); await dlgOk();
await P.waitForTimeout(80);
ok(/답을 찾았습니다/.test(await dlgText()), "목표값 찾기 상태");
await dlgOk();
eq([await text("A20"), await text("B20")], ["10", "31"], "A20 = 10 으로 B20 = 31");

console.log("[8] 시나리오 관리자");
await sel("A20"); await menuItem("데이터 도구", "시나리오 관리자");
const addScen = async (name, v) => {
  await P.click('.fx-dlg-back button:has-text("추가…")'); await P.waitForTimeout(30);
  await P.fill(".fx-dlg-back input.fx-input >> nth=0", name); await dlgOk(); await P.waitForTimeout(30);
  await P.fill(".fx-dlg-back input.fx-input >> nth=0", String(v)); await dlgOk(); await P.waitForTimeout(60);
};
await addScen("낮음", 2); await addScen("높음", 7);
eq(await S(() => window.__fxSheet.cur().scen.list.map((s) => s.name + "=" + s.cells[0].v)), ["낮음=2", "높음=7"], "시나리오 둘");
await P.click(".xs-lrow >> nth=0"); await P.click('.fx-dlg-back button:has-text("표시")');
eq([await text("A20"), await text("B20")], ["2", "7"], "시나리오 표시");
await P.click('.fx-dlg-back button:has-text("요약…")'); await P.waitForTimeout(30);
await P.fill(".fx-dlg-back input.fx-input >> nth=0", "B20"); await dlgOk(); await P.waitForTimeout(80);
eq(await S(() => window.__fxSheet.sheet()), "시나리오 요약", "요약 시트");
eq([await text("E7"), await text("F7")], ["7", "22"], "요약: 결과 셀 값(낮음 7 · 높음 22)");
await P.click('.xs-tab:has-text("Sheet1")');

console.log("[9] 스파크라인");
await typeRows("J40", [["1월", "2월", "3월", "4월"], [3, 5, 2, 8], [-1, 4, 6, -2]]);
await sel("J41:M42"); await menuItem("데이터 도구", "스파크라인: 꺾은선형");
eq(await P.inputValue(".fx-dlg-back input.fx-input >> nth=1"), "N41:N42", "위치 범위 기본값");
await P.click('.fx-dlg-back label:has-text("높은 점")');
await dlgOk();
await S(() => window.__fxSheet.render()); await P.waitForTimeout(30);
eq(await S(() => document.querySelectorAll(".xs-spark svg path").length), 2, "꺾은선 스파크라인 2개");
eq(await S(() => document.querySelectorAll(".xs-spark svg circle").length), 2, "높은 점 표식");

console.log("[10] 차트 서식");
await sel("J40:M42"); await P.click('#tools button[title^="차트 넣기"]');
const ci = await S(() => window.__fxSheet.objs().length - 1);
await S((i) => window.__fxSheet.fns.chartFormat(window.__fxSheet.objs()[i]), ci);
await P.fill(".fx-dlg-back input.fx-input >> nth=0", "월별 추이");
await P.selectOption(".fx-dlg-back select.xs-clegend", "b"); await P.selectOption(".fx-dlg-back select.xs-cgroup", "stacked");
await P.fill(".fx-dlg-back input[type=color] >> nth=0", "#c00000");
await dlgOk();
eq(await S((i) => { const s = window.__fxSheet.objs()[i].spec; return [s.title, s.legendPos, s.grouping, s.series[0].color]; }, ci), ["월별 추이", "b", "stacked", "#C00000"], "제목 · 범례 · 누적 · 계열 색");
await S(() => window.__fxSheet.select("A1"));

console.log("[11] 창 나누기 — 끌어서 옮기기 · 아래 창 전체 굴림");
await S(() => { document.querySelector(".xs-scroll").scrollTop = 0; document.querySelector(".xs-scroll").scrollLeft = 0; });
await sel("C8"); await menuItem("틀 고정", "창 나누기");
// 필터로 숨은 행(2·3·5·6행)이 있어 C8 위 가장자리는 보이는 행 3개 높이(60px)
const py0 = await S(() => window.__fxSheet.cur().freeze.py);
eq(await S(() => window.__fxSheet.cur().freeze), { r: 1, c: 1, split: true, py: 60, px: 128 }, "현재 칸 위·왼쪽에서 픽셀 위치로 나눔");
const sb = await S(() => { const r = document.querySelector(".xs-scroll").getBoundingClientRect(); return { x: r.left, y: r.top }; });
const pe = await rect("E1");
const st0 = await S(() => document.querySelector(".xs-scroll").scrollTop);
await P.mouse.move(pe.x, sb.y + 30); await P.mouse.wheel(0, 300); await P.waitForTimeout(80);
eq(await S(() => window.__fxSheet.fns.SP().tr), 3, "위 창만 굴러감(3행)");
eq(await S(() => document.querySelector(".xs-scroll").scrollTop), st0, "아래 창은 그대로");
await P.mouse.click(pe.x, sb.y + 5);
eq(await P.inputValue(".xs-name"), "E4", "위 창을 누르면 굴린 자리 칸");
await S(() => { document.querySelector(".xs-scroll").scrollTop = 0; }); await P.waitForTimeout(80);
await P.mouse.click(pe.x, sb.y + py0 + 5);
eq(await P.inputValue(".xs-name"), "E1", "아래 창도 맨 위(1행)까지 굴러감");
{
  const bh = await S(() => { const r = document.querySelector(".xs-splith").getBoundingClientRect(); return { x: r.left + 300, y: r.top + 2 }; });
  await P.mouse.move(bh.x, bh.y); await P.mouse.down(); await P.mouse.move(bh.x, sb.y + 60, { steps: 4 }); await P.mouse.up(); await P.waitForTimeout(60);
  eq(await S(() => window.__fxSheet.cur().freeze.py), 60, "경계선을 끌어 나누기 위치 바꿈");
  await P.keyboard.press("Control+z"); eq(await S(() => window.__fxSheet.cur().freeze.py), py0, "끌기 되돌리기"); await P.keyboard.press("Control+y");
}

console.log("[12] 저장 → ExcelJS · XML · 구조 검사 · openpyxl · LibreOffice");
const bytes = await t.save("out/sheet-more.xlsx");
const f = path.join(HERE, "out", "sheet-more.xlsx");
const wb = new ExcelJS.Workbook(); await wb.xlsx.load(bytes);
const ws = wb.getWorksheet("Sheet1");
{
  const s = ws.getCell("D2").style;
  ok(/₩/.test(s.numFmt) && s.alignment.textRotation === 45 && s.alignment.shrinkToFit && s.font.underline === "double" && s.font.vertAlign === "superscript" && s.border.diagonal && s.border.diagonal.down && s.fill.pattern === "darkGrid" && s.protection.hidden, "셀 서식 저장 " + JSON.stringify(s).slice(0, 300));
}
eq(ws.getCell("A2").value, "나", "정렬 결과 저장");
eq(ws.views[0] && [ws.views[0].state, ws.views[0].ySplit, ws.views[0].xSplit], ["split", 1200, 2295], "창 나누기 저장(머리 칸 + 실제 픽셀, 1/20pt)");
ok(/<sheetView[^>]*topLeftCell="A4"/.test(await (await JSZip.loadAsync(bytes)).file("xl/worksheets/sheet1.xml").async("string")), "위 창 첫 칸(A4) 저장");
const z = await JSZip.loadAsync(bytes), sx = await z.file("xl/worksheets/sheet1.xml").async("string");
ok((sx.match(/<x14:sparkline>/g) || []).length === 2 && /high="1"/.test(sx), "스파크라인 extLst 저장");
ok(/<scenarios[^>]*>.*<scenario name="낮음".*<inputCells r="A20" val="2"\/>.*<scenario name="높음"/.test(sx), "시나리오 저장");
ok(/<filterColumn colId="1"><customFilters><customFilter val="\*영\*"\/><\/customFilters><\/filterColumn>/.test(sx) && /<filterColumn colId="2"><top10 val="1"\/>/.test(sx), "필터 조건 저장 " + (sx.match(/<autoFilter[\s\S]*?<\/autoFilter>/) || [""])[0]);
ok(sx.indexOf("<scenarios") < sx.indexOf("<autoFilter"), "시나리오가 autoFilter 앞(스키마 순서)");
const c = await checkOoxml(bytes); ok(c.ok, "구조 검사 " + c.errors.join(" | ")); if (c.warnings.length) console.log("    주의: " + c.warnings.join(" | "));
if (fs.existsSync(PY)) {
  const out = execFileSync(PY, ["-c", `
import openpyxl,json,sys
wb=openpyxl.load_workbook(sys.argv[1]); ws=wb["Sheet1"]; d=ws["D2"]
print(json.dumps({"fmt":d.number_format,"rot":d.alignment.textRotation,"u":d.font.u,"va":d.font.vertAlign,"pat":d.fill.patternType,"diag":d.border.diagonalDown,"hid":d.protection.hidden,"pane":ws.sheet_view.pane.state if ws.sheet_view.pane else None,"scen":[s.name for s in ws.scenarios.scenario],"fcols":len(ws.auto_filter.filterColumn)}, ensure_ascii=False))`, f]).toString();
  const o = JSON.parse(out);
  ok(o.rot === 45 && o.u === "double" && o.va === "superscript" && o.pat === "darkGrid" && o.diag && o.hid && o.pane === "split" && o.scen.length === 2 && o.fcols === 2, "openpyxl 로 다 읽힘 " + out.trim());
} else console.log("    (openpyxl 없음 — 건너뜀)");
const lo = loRoundtrip(f, "xlsx", "sheet-more");
{
  const w2 = new ExcelJS.Workbook(); await w2.xlsx.load(fs.readFileSync(lo)); const s2 = w2.getWorksheet("Sheet1");
  eq(s2.getCell("H2").value && s2.getCell("H2").value.result, 190, "LibreOffice 로 다시 계산");
  ok(s2.getCell("D2").style.alignment && s2.getCell("D2").style.alignment.textRotation === 45, "LibreOffice 도 회전 읽음");
  const lx = await (await JSZip.loadAsync(fs.readFileSync(lo))).file("xl/worksheets/sheet1.xml").async("string");
  console.log("    LibreOffice 가 다시 쓴 파일: 스파크라인 " + ((lx.match(/<x14:sparkline>/g) || []).length) + "개 · 시나리오 " + (/<scenarios/.test(lx) ? "있음" : "없음"));
}
ok(t.errors.length === 0, "페이지 오류 없음 " + t.errors.join("\n"));
ok(t.external.length === 0, "바깥 요청 0");
await t.close();

console.log("[13] 저장한 파일 다시 열기");
const t2 = await open("../out/sheet-more.xlsx"); const P2 = t2.page;
const st = await P2.evaluate(() => { const s = window.__fxSheet.cur(); return { sparks: (s.sparks || []).map((g) => g.items.length), high: !!(s.sparks[0] && s.sparks[0].high), scen: s.scen && s.scen.list.map((x) => x.name), crit: s.filter && [...s.filter.crit].map(([c, v]) => c + ":" + (v.kind || "set")), split: s.freeze && [s.freeze.py, s.freeze.px, s.split.tr] }; });
eq(st, { sparks: [2], high: true, scen: ["낮음", "높음"], crit: ["1:custom", "2:top"], split: [60, 128, 3] }, "스파크라인 · 시나리오 · 필터 조건 · 창 나누기 다시 읽음");
await P2.evaluate(() => { window.__fxSheet.select("N41"); window.__fxSheet.render(); }); await P2.waitForTimeout(80);
ok(await P2.evaluate(() => document.querySelectorAll(".xs-spark svg").length) >= 1, "다시 연 스파크라인 그림");
await P2.dblclick(".xs-splitv"); await P2.waitForTimeout(60);
eq(await P2.evaluate(() => window.__fxSheet.cur().freeze.c), 0, "세로 경계선 두 번 누르면 없어짐");
ok(t2.errors.length === 0, "페이지 오류 없음 " + t2.errors.join("\n"));
await t2.close(); stop();
console.log(fails ? `\n실패 ${fails}개` : "\n모두 통과");
process.exit(fails ? 1 : 0);
