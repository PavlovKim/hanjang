// 표 편집기 추가 기능 시험(2): node test/sheet-more2.test.mjs
// 고급 필터(조건 범위 · OR · 계산 조건 · 다른 곳에 복사 · 고유 항목) · 색 기준 필터 · 날짜 필터(오늘 · 이번 달 · 사이)
// 오류 검사 규칙 전부와 고치기 · 함수 마법사(한국어 인수 · 늘어나는 인수) · 셀에 맞춤(실제 글자 폭) · 차트 서식 옵션 · 링크 열기
import fs from "node:fs"; import path from "node:path"; import { createRequire } from "node:module"; import { fileURLToPath } from "node:url";
import { open, stop } from "./lib.mjs";
import { checkOoxml } from "./sheet-ooxml.mjs";
const require = createRequire(import.meta.url);
const JSZip = require("../build/node_modules/jszip");
const HERE = path.dirname(fileURLToPath(import.meta.url));
let fails = 0;
const ok = (c, msg) => { console.log((c ? "  ✓ " : "  ✗ ") + msg); if (!c) fails++; };
const eq = (a, b, msg) => ok(JSON.stringify(a) === JSON.stringify(b), `${msg} (${JSON.stringify(a)}${JSON.stringify(a) === JSON.stringify(b) ? "" : " ≠ " + JSON.stringify(b)})`);

const t = await open("blank.xlsx"); const P = t.page;
const S = (fn, ...a) => P.evaluate(fn, ...a);
const text = (a) => S((a) => window.__fxSheet.text(a), a);
async function typeAt(a, rows) { await S((a) => window.__fxSheet.select(a), a); for (const row of rows) { for (const v of row) { await P.keyboard.type(v); await P.keyboard.press("Tab"); } await P.keyboard.press("Enter"); } }
const hidden = () => S(() => { const sh = window.__fxSheet.cur(), o = []; for (const [r, m] of sh.rowMeta) if (m.fh || m.hidden) o.push(r + 1); return o.sort((a, b) => a - b); });
const R = (a) => S((a) => { const x = window.FxSheetCore.parseRef(a); return { r1: x.r1, c1: x.c1, r2: x.r2, c2: x.c2 }; }, a);
const adv = async (list, crit, unique, to) => S(([l, c, u, t2]) => window.__fxSheet.fns.runAdvanced(l, c, u, t2), [await R(list), crit ? await R(crit) : null, unique, to ? await R(to) : null]);

console.log("[1] 고급 필터");
await typeAt("A1", [["이름", "지역", "금액"], ["갑", "서울", "100"], ["을", "부산", "50"], ["병", "서울", "30"], ["정", "대구", "70"], ["갑", "서울", "100"], ["무", "부산", "20"]]);
await typeAt("E1", [["지역", "금액"], ["서울", ">50"]]);
await typeAt("E4", [["지역"], ["대구"], ["부산"]]);
await typeAt("G1", [["큰값"], ["=C2>60"]]);
await typeAt("I1", [["지역"], ["서울"]]);
await adv("A1:C7", "E1:F2", false, null);
eq(await hidden(), [3, 4, 5, 7], "같은 행 조건은 AND(서울 이면서 >50)");
await adv("A1:C7", "E4:E6", false, null);
eq(await hidden(), [2, 4, 6], "다른 행 조건은 OR(대구 또는 부산)");
await adv("A1:C7", "G1:G2", false, null);
eq(await hidden(), [3, 4, 7], "계산 조건(=C2>60)");
await S(() => window.__fxSheet.fns.clearAdvanced());
eq(await hidden(), [], "고급 필터 지우기 → 모두 보임");
await adv("A1:C7", "I1:I2", true, "K1");
eq([await text("K1"), await text("K2"), await text("M2"), await text("K3"), await text("M3"), await text("K4")], ["이름", "갑", "100", "병", "30", ""], "다른 곳에 복사 + 고유 항목만(갑 서울 100 한 번)");
const b1 = await t.save("out/more2-adv.xlsx"); const wb1 = await (await JSZip.loadAsync(b1)).file("xl/workbook.xml").async("string");
ok(/name="_xlnm\._FilterDatabase" localSheetId="0" hidden="1">Sheet1!\$A\$1:\$C\$7</.test(wb1) && /name="_xlnm\.Criteria" localSheetId="0">Sheet1!\$I\$1:\$I\$2</.test(wb1) && /name="_xlnm\.Extract" localSheetId="0">Sheet1!\$K\$1:\$M\$1</.test(wb1), "저장: _FilterDatabase · Criteria · Extract 이름");
ok((await checkOoxml(b1)).ok, "구조 검사");
{ const t2 = await open("../out/more2-adv.xlsx"); const af = await t2.page.evaluate(() => window.__fxSheet.cur().advFilter); ok(af && af.crit && af.extract && af.extract.r2 === 2, "다시 열면 고급 필터 정보(조건 · 복사 위치) 되살림 " + JSON.stringify(af)); await t2.close(); }

console.log("[2] 색 기준 필터");
await S(() => window.__fxSheet.select("A1")); await P.keyboard.press("Control+Shift+L");
ok(await S(() => !!window.__fxSheet.cur().filter), "자동 필터 켬");
await S(() => { const sh = window.__fxSheet.cur(), K = window.FxSheetCore.K; for (const r of [1, 5]) { const k = K(r, 1); sh.cells.set(k, { ...sh.cells.get(k), s: { fill: { type: "pattern", pattern: "solid", fgColor: { argb: "FFFFFF00" } } } }); } window.__fxSheet.render(); });
await P.click('.xs-fbtn[data-fc="1"]');
ok(await P.locator("text=셀 색: #ffff00").count() > 0, "필터 메뉴에 '셀 색' 항목");
await P.locator("text=셀 색: #ffff00").first().click();
eq(await hidden(), [3, 4, 5, 7], "노란 칸(2·6행)만 보임");
const b2 = await t.save("out/more2-color.xlsx"); const z2 = await JSZip.loadAsync(b2);
const sx2 = await z2.file("xl/worksheets/sheet1.xml").async("string"), st2 = await z2.file("xl/styles.xml").async("string");
const dxf = (/<colorFilter dxfId="(\d+)"/.exec(sx2) || [])[1];
ok(dxf != null && /<dxfs count="\d+">/.test(st2) && /FFFFFF00/i.test(st2.slice(st2.indexOf("<dxfs"))), "저장: colorFilter dxfId=" + dxf + " · styles.xml dxf 노랑");
{ const t2 = await open("../out/more2-color.xlsx"); const cr = await t2.page.evaluate(() => { const f = window.__fxSheet.cur().filter, c = f && f.crit.get(1); return c && { kind: c.kind, cell: c.cell }; }); eq(cr, { kind: "color", cell: true }, "다시 열면 색 필터 되살림"); await t2.close(); }
await S(() => window.__fxSheet.fns.setCrit(1, null));

console.log("[3] 날짜 필터");
const ymd = (d) => `${d.getFullYear()}-${String(d.getMonth() + 1).padStart(2, "0")}-${String(d.getDate()).padStart(2, "0")}`;
const now = new Date(), day = (n) => { const d = new Date(now); d.setDate(d.getDate() + n); return ymd(d); };
const lastYear = ymd(new Date(now.getFullYear() - 1, 5, 15));
await typeAt("O1", [["날짜"], [day(0)], [day(-1)], [lastYear], [day(0)]]);
await S(() => window.__fxSheet.fns.setCrit(1, null)); await S(() => window.__fxSheet.select("A1")); await P.keyboard.press("Control+Shift+L");
await S(() => window.__fxSheet.select("O1")); await P.keyboard.press("Control+Shift+L");
const fr = await S(() => { const f = window.__fxSheet.cur().filter; return [f.r, f.c1, f.c2, f.r2]; }); ok(fr[1] === 14, "날짜 열에 자동 필터 " + JSON.stringify(fr));
await P.click('.xs-fbtn[data-fc="14"]');
ok(await P.locator(".xs-fdate").count() > 0, "날짜 열이면 '날짜 필터' 메뉴");
await P.selectOption(".xs-fdate", "today");
eq(await hidden(), [3, 4], "오늘만");
await S(() => window.__fxSheet.fns.setCrit(14, { kind: "date", op: "thisYear" }));
eq(await hidden(), [4], "올해");
const b3 = await t.save("out/more2-date.xlsx"); const sx3 = await (await JSZip.loadAsync(b3)).file("xl/worksheets/sheet1.xml").async("string");
ok(/<dynamicFilter type="thisYear"/.test(sx3), "저장: dynamicFilter type=thisYear");
{ const t2 = await open("../out/more2-date.xlsx"); const cr = await t2.page.evaluate(() => { const c = window.__fxSheet.cur().filter.crit.get(14); return c && { kind: c.kind, op: c.op }; }); eq(cr, { kind: "date", op: "thisYear" }, "다시 열면 날짜 필터 되살림"); await t2.close(); }
await P.click('.xs-fbtn[data-fc="14"]'); await P.locator("text=해당 범위…").first().click();
const ins = P.locator(".fx-dlg-back .fx-input"); await ins.nth(0).fill(day(-1)); await ins.nth(1).fill(day(-1)); await P.click(".fx-dlg-back .fx-primary");
eq(await hidden(), [2, 4, 5], "해당 범위(어제~어제)");
await S(() => window.__fxSheet.fns.setCrit(14, null)); await P.keyboard.press("Control+Shift+L");

console.log("[4] 오류 검사 규칙 · 고치기");
await typeAt("A20", [["1", "2", "3"], ["=A20*2", "=B20*2", "=C20+5"]]);
await typeAt("A23", [["10"], ["20"], ["30"], ["=SUM(A23:A24)"]]);
await typeAt("C23", [["'123"], ["01/02/25"], ['="1/2/25"']]);
await typeAt("E23", [["=1/0"], ["=Q99"]]);
const kinds = async (list) => { const o = []; for (const a of list) { const e = await S((a) => window.__fxSheet.fns.errAt(a), a); o.push(e && e.kind); } return o; };
eq(await kinds(["C21", "A26", "C23", "C24", "C25", "E23", "E24"]), ["inconsistent", "omit", "numtxt", "year2", "year2", "err", null], "규칙: 인접 수식과 다름 · 영역 밖 참조 · 숫자 텍스트 · 두 자리 연도(값 · 수식) · 오류 값 · (빈 셀 참조는 기본 꺼짐)");
await S(() => { window.__fxSheet.fns.errRules().emptyRef = true; window.__fxSheet.render(); });
eq(await kinds(["E24"]), ["emptyRef"], "빈 셀 참조 규칙 켜면 잡힘");
await S(() => { const sh = window.__fxSheet.cur(), k = window.FxSheetCore.K(20, 0); sh.cells.set(k, { ...sh.cells.get(k), s: { protection: { locked: false } } }); });
eq(await kinds(["A21"]), ["unlocked"], "잠기지 않은 수식");
await S(() => window.__fxSheet.fns.fixErrAt("fix", ["C21"])); eq(await S(() => window.__fxSheet.raw("C21")), "=C20*2", "고치기: 위/왼쪽 수식 복사");
await S(() => window.__fxSheet.fns.fixErrAt("fix", ["A26"])); eq(await S(() => window.__fxSheet.raw("A26")), "=SUM(A23:A25)", "고치기: 범위 넓히기");
await S(() => window.__fxSheet.fns.fixErrAt("num", ["C23"])); eq(await S(() => typeof window.__fxSheet.cur().cells.get(window.FxSheetCore.K(22, 2)).v), "number", "고치기: 숫자로 변환");
await S(() => window.__fxSheet.fns.fixErrAt("y20", ["C24"])); eq(await text("C24"), "01/02/2025", "고치기: XX → 20XX");
await S(() => window.__fxSheet.fns.fixErrAt("fix", ["A21"])); eq(await S(() => window.__fxSheet.fns.errAt("A21")), null, "고치기: 셀 잠금");
await S(() => window.__fxSheet.fns.fixErrAt("ignore", ["E23"])); eq(await S(() => window.__fxSheet.fns.errAt("E23")), null, "오류 무시");
await S(() => { window.__fxSheet.fns.errRules().err = false; });
await S(() => window.__fxSheet.fns.errorCheck()); await P.waitForSelector(".xs-errrules");
ok(await S(() => document.querySelectorAll(".xs-errrules input[data-rule]").length) === 10 && await S(() => !document.querySelector('.xs-errrules input[data-rule="err"]').checked), "오류 검사 창: 규칙 10개 · 끈 규칙은 꺼진 상자");
await P.keyboard.press("Escape");

console.log("[5] 함수 마법사");
await S(() => window.__fxSheet.select("H30")); await S(() => window.__fxSheet.fns.fnWizard({ fn: "VLOOKUP", args: [] }));
await P.waitForSelector(".xs-fndesc");
const lab = await S(() => [...document.querySelectorAll(".xs-fnargs .fx-dlg-row > span")].map((x) => x.textContent.trim()).filter(Boolean));
ok(["찾을 값", "표 범위", "열 번호"].every((x) => lab.some((l) => l.includes(x))) && lab.some((l) => /범위 검색.*선택/.test(l)), "VLOOKUP 인수 이름(한국어 · 선택 표시) " + lab.slice(0, 6).join("|"));
ok(/VLOOKUP\(/.test(await S(() => document.querySelector(".xs-fndesc").textContent)), "설명에 함수 모양");
await P.keyboard.press("Escape");
const allHave = await S(() => { const H = window.FxSheetFnHelp; return Object.keys(H.ALL).length; });
ok(allHave >= 350, "함수 설명 " + allHave + "개");
await S(() => window.__fxSheet.fns.fnWizard({ fn: "SUM", args: [] })); await P.waitForSelector(".xs-fndesc");
const n0 = await S(() => document.querySelectorAll(".xs-fnargs input").length);
await P.locator(".xs-fnargs input").nth(1).fill("1");
const n1 = await S(() => document.querySelectorAll(".xs-fnargs input").length);
ok(n1 > n0, `늘어나는 인수: 칸을 채우면 다음 칸이 생김(${n0}→${n1})`);
await P.keyboard.press("Escape");

console.log("[6] 셀에 맞춤(실제 글자 폭)");
await typeAt("A40", [["아주아주 긴 글자를 칸 하나에 넣었습니다 1234567890"]]);
await S(() => { const sh = window.__fxSheet.cur(), k = window.FxSheetCore.K(39, 0); sh.cells.set(k, { ...sh.cells.get(k), s: { alignment: { shrinkToFit: true } } }); window.__fxSheet.render(); });
await S(() => new Promise((r) => requestAnimationFrame(() => requestAnimationFrame(r))));
const fit = await S(() => { const n = [...document.querySelectorAll(".xs-host *")].find((x) => x.children.length === 0 && /아주아주 긴 글자/.test(x.textContent)); if (!n) return null; const cs = getComputedStyle(n), rr = n.getBoundingClientRect(); return { fs: parseFloat(cs.fontSize), w: rr.width }; });
const cw = await S(() => { const r = window.__fxSheet.rect("A40"); return r.w || 64; });
ok(fit && fit.fs < 12 && fit.w <= 72, "글자를 줄여 칸 폭에 맞춤 " + JSON.stringify(fit) + " 칸폭≈" + cw);

console.log("[7] 링크 열기(확장에 맡김)");
await S(() => window.__fxSheet.fns.followLink("https://example.com/x"));
ok((await t.msgs()).some((m) => m.type === "openLink" && m.url === "https://example.com/x"), "http 링크 → openLink 메시지");
await S(() => window.__fxSheet.fns.followLink("mailto:a@b.c"));
ok((await t.msgs()).some((m) => m.type === "openLink" && m.url === "mailto:a@b.c"), "mailto → openLink");
ok(!(await t.msgs()).some((m) => m.type === "openLink" && /^file:/.test(m.url)), "그 밖의 주소는 열지 않음");
ok(t.errors.length === 0 && t.external.length === 0, "오류 · 바깥 요청 0 " + t.errors.join("\n"));
await t.close();

console.log("[8] 차트 서식: 데이터 레이블 · 축 제목 · 방사형 · 콤보 · 범례 없음");
const t4 = await open("charts.xlsx"); const P4 = t4.page;
const objs = await P4.evaluate(() => window.__fxSheet.objs().map((o, i) => [i, o.kind]).filter((x) => x[1] === "chart").map((x) => x[0]));
ok(objs.length >= 2, "차트 " + objs.length + "개");
const fmt = async (i, fn) => { await P4.evaluate((i) => window.__fxSheet.fns.chartFormat(window.__fxSheet.objs()[i]), i); await P4.waitForSelector(".xs-chartfmt"); await fn(); await P4.click(".xs-chartfmt .fx-primary"); };
await fmt(objs[0], async () => {
  await P4.selectOption(".xs-ctype", "radar"); await P4.selectOption(".xs-clegend", "none");
  await P4.locator('.xs-chartfmt label:has-text("값") input').first().check();
});
await fmt(objs[1], async () => {
  await P4.selectOption(".xs-ctype", "combo");
  await P4.locator('.xs-chartfmt input[placeholder="가로(항목) 축 제목"]').fill("분기"); await P4.locator('.xs-chartfmt input[placeholder="세로(값) 축 제목"]').fill("매출");
  const sel = P4.locator(".xs-chartfmt .xs-chks select"); const n = await sel.count(); if (n) await sel.nth(n - 1).selectOption("line");
});
const sp = await P4.evaluate((ix) => ix.map((i) => { const s = window.__fxSheet.objs()[i].spec; return { type: s.type, radar: s.radarStyle, legend: s.legendPos, dl: s.dataLabels, at: s.axisTitles, combo: s.combo, types: (s.series || []).map((x) => x.type) }; }), objs.slice(0, 2));
ok(sp[0].type === "radar" && sp[0].legend === null && sp[0].dl && sp[0].dl.val, "차트1: 방사형 · 범례 없음 · 값 레이블 " + JSON.stringify(sp[0]));
ok(sp[1].combo && sp[1].at && sp[1].at.cat === "분기" && sp[1].types.includes("line") && sp[1].types.includes("bar"), "차트2: 콤보(막대+꺾은선) · 축 제목 " + JSON.stringify(sp[1]));
const b4 = await t4.save("out/more2-chart.xlsx"); const z4 = await JSZip.loadAsync(b4);
const cx = await Promise.all(Object.keys(z4.files).filter((n) => /^xl\/charts\/chart\d+\.xml$/.test(n)).map((n) => z4.file(n).async("string")));
ok(cx.some((x) => /<c:radarChart>/.test(x) && /<c:showVal val="1"\/>/.test(x) && !/<c:legend>/.test(x)), "저장: radarChart · showVal · 범례 없음");
ok(cx.some((x) => /<c:barChart>/.test(x) && /<c:lineChart>/.test(x) && /분기/.test(x) && /매출/.test(x)), "저장: 막대+꺾은선 한 그림 · 축 제목");
ok((await checkOoxml(b4)).ok, "구조 검사");
ok(t4.errors.length === 0 && t4.external.length === 0, "오류 · 바깥 요청 0 " + t4.errors.join("\n"));
await t4.close(); stop();
console.log(fails ? `\n실패 ${fails}개` : "\n모두 통과");
process.exit(fails ? 1 : 0);
