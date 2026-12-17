// xls(BIFF8) 직접 쓰기·서식 읽기 시험: node test/sheet-xls.test.mjs
// sheet-xls.js 를 node vm 에서 SheetJS 와 함께 읽어 → 쓰기 → SheetJS · LibreOffice(→xlsx → ExcelJS) · 자기 read() 로 확인
import fs from "node:fs"; import path from "node:path"; import vm from "node:vm"; import { execFileSync } from "node:child_process";
import { createRequire } from "node:module"; import { fileURLToPath } from "node:url";
const require = createRequire(import.meta.url);
const ExcelJS = require("../build/node_modules/exceljs");
const HERE = path.dirname(fileURLToPath(import.meta.url)), ROOT = path.resolve(HERE, "..");
const OUT = path.join(HERE, "out", "xls"); fs.mkdirSync(OUT, { recursive: true });
let fails = 0;
const ok = (c, msg) => { console.log((c ? "  ✓ " : "  ✗ ") + msg); if (!c) fails++; };
const eq = (a, b, msg) => ok(a === b, `${msg} (${JSON.stringify(a)}${a === b ? "" : " ≠ " + JSON.stringify(b)})`);

const ctx = vm.createContext({ console });
vm.runInContext(fs.readFileSync(path.join(ROOT, "ext/media/lib/xlsx.full.min.js"), "utf8"), ctx);
vm.runInContext(fs.readFileSync(path.join(ROOT, "ext/media/ed/sheet-xls.js"), "utf8"), ctx);
const { XLSX, FxSheetXls } = ctx;
const LOPROF = "file://" + path.join(process.env.TMPDIR || "/tmp", "fx-lo-xls-" + process.pid);
function lo(file, to) {
  execFileSync("soffice", [`-env:UserInstallation=${LOPROF}`, "--headless", "--convert-to", to, "--outdir", OUT, file], { stdio: "ignore", timeout: 180000 });
  return path.join(OUT, path.basename(file).replace(/\.[^.]+$/, "." + to.split(":")[0]));
}
const bufOf = (u) => Buffer.from(u.buffer ? new Uint8Array(u.buffer, u.byteOffset, u.byteLength) : u);

// ---------------- 1. 모델 → xls ----------------
console.log("[1] 서식 · 수식 · 이름 · 병합 · 틀 고정 쓰기");
const head = { font: { name: "맑은 고딕", size: 12, bold: true, color: { argb: "FFFFFFFF" } }, fill: { type: "pattern", pattern: "solid", fgColor: { argb: "FF1F4E79" } }, alignment: { horizontal: "center", vertical: "middle" }, border: { bottom: { style: "medium", color: { argb: "FF000000" } } } };
const money = { numFmt: "#,##0", border: { top: { style: "thin" }, left: { style: "thin" }, bottom: { style: "thin" }, right: { style: "thin" } } };
const pct = { numFmt: "0.00%", font: { italic: true, color: { argb: "FFC00000" } } };
const odd = { fill: { type: "pattern", pattern: "solid", fgColor: { argb: "FFE2EFDA" } }, numFmt: "0.000" };
const wrap = { alignment: { wrapText: true, vertical: "top", indent: 1 } };
const dateS = { numFmt: "yyyy-mm-dd" };
const cells = [
  { r: 0, c: 0, v: "품목", s: head }, { r: 0, c: 1, v: "수량", s: head }, { r: 0, c: 2, v: "단가", s: head }, { r: 0, c: 3, v: "금액", s: head },
  { r: 1, c: 0, v: "사과" }, { r: 1, c: 1, v: 3 }, { r: 1, c: 2, v: 1200, s: money }, { r: 1, c: 3, v: 3600, f: "B2*C2", s: money },
  { r: 2, c: 0, v: "배" }, { r: 2, c: 1, v: 2 }, { r: 2, c: 2, v: 2500, s: money }, { r: 2, c: 3, v: 5000, f: "B3*C3", s: money },
  { r: 3, c: 0, v: "포도" }, { r: 3, c: 1, v: 5 }, { r: 3, c: 2, v: 800.5, s: money }, { r: 3, c: 3, v: 4002.5, f: "$B4*C$4", s: money },
  { r: 4, c: 0, v: "합계" }, { r: 4, c: 3, v: 12602.5, f: "SUM(D2:D4)", s: money },
  { r: 5, c: 0, v: "비율" }, { r: 5, c: 3, v: 0.2857, f: "D2/D5", s: pct },
  { r: 6, c: 0, v: "판정" }, { r: 6, c: 3, v: "많음", f: 'IF(D5>10000,"많음","적음")' },
  { r: 7, c: 0, v: "찾기" }, { r: 7, c: 3, v: 2500, f: 'VLOOKUP("배",A2:C4,3,FALSE)' },
  { r: 8, c: 0, v: "오류" }, { r: 8, c: 3, v: "없음", f: 'IFERROR(1/0,"없음")' },
  { r: 9, c: 0, v: "이어" }, { r: 9, c: 3, v: "사과-3", f: 'CONCATENATE(A2,"-",B2)&""' },
  { r: 10, c: 0, v: "식" }, { r: 10, c: 3, v: -1.5, f: "-(2^2)/4*1.5+ROUND(10%,1)*0-0", s: odd },
  { r: 11, c: 0, v: "이름" }, { r: 11, c: 3, v: 12602.5, f: "SUM(금액들)" },
  { r: 12, c: 0, v: "날짜" }, { r: 12, c: 3, v: 46371, s: dateS },
  { r: 13, c: 0, v: "줄바꿈 있는 긴 글자\n둘째 줄", s: wrap },
  { r: 14, c: 0, v: true }, { r: 14, c: 1, v: { error: "#N/A" } }, { r: 14, c: 2, v: null, s: odd },
  { r: 15, c: 0, v: "병합된 칸" },
  { r: 16, c: 0, v: 0, f: "NOSUCHFN(1)" },
];
const model = {
  sheets: [
    { name: "데이터", defW: 64, defH: 20, freeze: { r: 1, c: 1 }, tabColor: "#FF0000", cells, cols: [{ c: 0, wpx: 110 }, { c: 3, wpx: 96, s: money }, { c: 5, wpx: 40, hidden: true }], rows: [{ r: 0, hpx: 30 }, { r: 20, hidden: true }], merges: [{ r1: 15, c1: 0, r2: 15, c2: 2 }] },
    { name: "요약 표", cells: [{ r: 0, c: 0, v: "총액" }, { r: 0, c: 1, v: 25205, f: "데이터!D5*2" }, { r: 1, c: 0, v: "수량합" }, { r: 1, c: 1, v: 10, f: "SUM('데이터'!B2:B4)" }, { r: 2, c: 1, v: 1, f: "COUNTIFS(데이터!B2:B4,\">2\")" }], cols: [], rows: [], merges: [] },
    { name: "숨김", hidden: true, cells: [{ r: 0, c: 0, v: "x" }], cols: [], rows: [], merges: [] },
  ],
  names: [{ name: "금액들", sheet: "데이터", r1: 1, c1: 3, r2: 3, c2: 3 }],
};
const u8 = FxSheetXls.write(model);
const file1 = path.join(OUT, "fx-write.xls"); fs.writeFileSync(file1, bufOf(u8));
eq(u8.skipped, 1, "모르는 함수 1개만 값으로");

console.log("[2] SheetJS 로 되읽기");
const xw = XLSX.read(bufOf(u8), { type: "buffer", cellFormula: true, cellStyles: true, cellNF: true });
eq(xw.SheetNames.join(","), "데이터,요약 표,숨김", "시트 이름·순서");
const S1 = xw.Sheets["데이터"];
eq(S1.D2.f, "B2*C2", "수식 B2*C2"); eq(S1.D4.f, "$B4*C$4", "절대·상대 참조");
eq(S1.D5.f, "SUM(D2:D4)", "SUM"); eq(S1.D5.v, 12602.5, "캐시 값");
eq(S1.D7.v, "많음", "문자열 결과 캐시"); eq(S1.A1.v, "품목", "한글 문자열");
eq(S1.D8.f, 'VLOOKUP("배",A2:C4,3,FALSE)', "VLOOKUP 수식");
ok(/^'?데이터'?!D5\*2$/.test(xw.Sheets["요약 표"].B1.f), "다른 시트 참조 " + xw.Sheets["요약 표"].B1.f);
eq(S1.D3.z, "#,##0", "숫자 서식");
eq(S1.A17.v, 0, "못 옮긴 수식은 값");
ok(!!(xw.Workbook && xw.Workbook.Sheets && xw.Workbook.Sheets[2].Hidden), "숨긴 시트");

// ---------------- 3. LibreOffice → xlsx → ExcelJS ----------------
console.log("[3] LibreOffice 로 열어 xlsx 로 → ExcelJS 확인");
const xl1 = lo(file1, "xlsx");
const wb = new ExcelJS.Workbook(); await wb.xlsx.readFile(xl1);
const ws = wb.getWorksheet("데이터"), w2 = wb.getWorksheet("요약 표");
ok(!!ws && !!w2, "한글 시트 이름 " + wb.worksheets.map((w) => w.name).join(","));
const fml = (c) => (c.value && c.value.formula) || (c.value && c.value.sharedFormula) || null;
eq(fml(ws.getCell("D2")), "B2*C2", "LO: 수식");
eq(fml(ws.getCell("D5")), "SUM(D2:D4)", "LO: SUM");
eq(ws.getCell("D5").result, 12602.5, "LO: 계산 값");
eq(fml(ws.getCell("D9")), 'IFERROR(1/0,"없음")', "LO: IFERROR(추가 기능 함수)");
eq(ws.getCell("D9").result, "없음", "LO: IFERROR 값");
eq(fml(ws.getCell("D12")), "SUM(금액들)", "LO: 이름 정의 수식");
eq(ws.getCell("D12").result, 12602.5, "LO: 이름 계산");
eq(ws.getCell("D11").result, -1.5, "LO: 단항·거듭제곱·% 계산");
eq(ws.getCell("D10").result, "사과-3", "LO: 글자 잇기");
eq(fml(w2.getCell("B1")), "데이터!D5*2", "LO: 다른 시트 수식");
eq(w2.getCell("B2").result, 10, "LO: 따옴표 시트 참조 계산");
eq(w2.getCell("B3").result, 2, "LO: COUNTIFS 계산");
const a1 = ws.getCell("A1");
ok(a1.font && a1.font.bold && a1.font.size === 12, "LO: 굵게·크기 " + JSON.stringify(a1.font));
ok(a1.font && a1.font.color && /FFFFFF$/i.test(a1.font.color.argb || ""), "LO: 글자색 흰색");
ok(a1.fill && /1F4E79$/i.test((a1.fill.fgColor || {}).argb || ""), "LO: 채우기 색(사용자 색 판) " + JSON.stringify(a1.fill));
ok(a1.alignment && a1.alignment.horizontal === "center" && a1.alignment.vertical === "middle", "LO: 맞춤");
ok(a1.border && a1.border.bottom && a1.border.bottom.style === "medium", "LO: 테두리 굵게");
ok(ws.getCell("C2").border && ws.getCell("C2").border.left && ws.getCell("C2").border.left.style === "thin", "LO: 얇은 테두리");
eq(ws.getCell("C2").numFmt, "#,##0", "LO: 숫자 서식");
eq(ws.getCell("D6").numFmt, "0.00%", "LO: 백분율");
ok(ws.getCell("D6").font && ws.getCell("D6").font.italic, "LO: 기울임");
eq(ws.getCell("D11").numFmt, "0.000", "LO: 사용자 서식");
ok(/yyyy-mm-dd|YYYY-MM-DD/i.test(ws.getCell("D13").numFmt || ""), "LO: 날짜 서식 " + ws.getCell("D13").numFmt);
ok(ws.getCell("A14").alignment && ws.getCell("A14").alignment.wrapText, "LO: 줄 바꿈");
ok(Object.keys(ws._merges).includes("A16") || ws.model.merges.some((m) => /^A16:C16$/.test(m)), "LO: 병합 " + JSON.stringify(ws.model.merges));
ok(Math.abs(ws.getColumn(1).width - (110 - 5) / 7) < 0.8, "LO: 열 너비 " + ws.getColumn(1).width);
ok(ws.getColumn(6).hidden, "LO: 숨긴 열");
ok(Math.abs(ws.getRow(1).height - 22.5) < 1, "LO: 행 높이 " + ws.getRow(1).height);
ok(ws.getRow(21).hidden, "LO: 숨긴 행");
// 틀 고정은 LibreOffice 헤드리스 변환이 보기 설정을 버려(xlsx→xls 도 마찬가지) 여기서 못 본다 → [4] read() 로 확인
const b15 = ws.getCell("A15").value; ok(b15 === true || (b15 && b15.result === true), "LO: 논리값 " + JSON.stringify(b15));
ok(wb.getWorksheet("숨김").state === "hidden", "LO: 숨긴 시트");

// ---------------- 4. 자기 read() ----------------
console.log("[4] read() 로 서식 되읽기");
const rd = FxSheetXls.read(u8);
const R = rd.sheets[0];
eq(rd.sheets.map((s) => s.name).join(","), "데이터,요약 표,숨김", "시트 이름");
const sA1 = R.cellStyle.get("0:0");
ok(sA1 && sA1.font.bold && sA1.font.size === 12 && sA1.font.name === "맑은 고딕", "굵게·크기·글꼴 " + JSON.stringify(sA1 && sA1.font));
eq(sA1 && sA1.fill.fgColor.argb, "FF1F4E79", "채우기 색");
eq(sA1 && sA1.border.bottom.style, "medium", "테두리");
eq(sA1 && sA1.alignment.vertical, "middle", "세로 맞춤");
ok(R.cellStyle.get("0:0") === R.cellStyle.get("0:3"), "같은 XF → 같은 객체");
eq(R.cellStyle.get("1:2").numFmt, "#,##0", "숫자 서식");
eq(R.cellStyle.get("5:3").numFmt, "0.00%", "백분율");
eq(R.cellStyle.get("10:3").numFmt, "0.000", "사용자 서식");
ok(!R.cellStyle.has("1:0"), "서식 없는 칸은 비움");
eq(R.cols.get(0).wpx, 110, "열 너비"); ok(R.cols.get(5).hidden, "숨긴 열");
eq(R.rows.get(0).hpx, 30, "행 높이"); ok(R.rows.get(20).hidden, "숨긴 행");
eq(R.colStyle.get(3).numFmt, "#,##0", "열 서식");
eq(JSON.stringify(R.freeze), '{"r":1,"c":1}', "틀 고정");
eq(R.merges.length, 1, "병합");

// ---------------- 5. LibreOffice 가 만든 서식 있는 xls 읽기 ----------------
console.log("[5] LibreOffice 로 만든 서식 xls 읽기");
{
  const sw = new ExcelJS.Workbook(), s = sw.addWorksheet("서식");
  s.getColumn(1).width = 20; s.getColumn(2).width = 12;
  s.getCell("A1").value = "제목"; s.getCell("A1").font = { name: "Arial", size: 14, bold: true, underline: true, color: { argb: "FF0070C0" } };
  s.getCell("A2").value = 1234.5; s.getCell("A2").numFmt = "#,##0.00"; s.getCell("A2").fill = { type: "pattern", pattern: "solid", fgColor: { argb: "FFFFFF00" } };
  s.getCell("B2").value = "가운데"; s.getCell("B2").alignment = { horizontal: "center", wrapText: true };
  s.getCell("A3").value = 0.5; s.getCell("A3").numFmt = "0%"; s.getCell("A3").border = { top: { style: "thin", color: { argb: "FFFF0000" } }, bottom: { style: "double" } };
  s.getCell("A4").value = 7; s.getCell("A4").font = { strike: true, italic: true };
  s.getRow(5).height = 40; s.getCell("A5").value = "높은 행";
  s.mergeCells("A6:B7"); s.getCell("A6").value = "병합";
  const x = path.join(OUT, "styled-src.xlsx"); await sw.xlsx.writeFile(x);
  const xls = lo(x, "xls");
  // 견본은 없을 때만 만든다(LibreOffice 가 시각을 넣어 매번 바이트가 달라져 커밋된 견본을 건드리던 문제)
  if (!fs.existsSync(path.join(HERE, "samples", "styled.xls"))) fs.copyFileSync(xls, path.join(HERE, "samples", "styled.xls"));
  const r = FxSheetXls.read(new Uint8Array(fs.readFileSync(xls))), t = r.sheets[0];
  eq(t.name, "서식", "시트 이름");
  const a = t.cellStyle.get("0:0");
  ok(a && a.font && a.font.bold && a.font.size === 14 && a.font.name && a.font.underline, "제목 글꼴 " + JSON.stringify(a && a.font));
  ok(a && a.font.color && /0070C0$/.test(a.font.color.argb), "제목 글자색");
  const b = t.cellStyle.get("1:0");
  ok(b && b.numFmt === "#,##0.00" && b.fill && /FFFF00$/.test(b.fill.fgColor.argb), "숫자 서식·채우기 " + JSON.stringify(b));
  const c = t.cellStyle.get("1:1"); ok(c && c.alignment && c.alignment.horizontal === "center" && c.alignment.wrapText, "맞춤·줄 바꿈");
  const d = t.cellStyle.get("2:0"); ok(d && d.numFmt === "0%" && d.border.top.style === "thin" && /FF0000$/.test(d.border.top.color.argb) && d.border.bottom.style === "double", "테두리 " + JSON.stringify(d && d.border));
  const e = t.cellStyle.get("3:0"); ok(e && e.font.strike && e.font.italic, "취소선·기울임");
  ok(t.cols.get(0) && Math.abs(t.cols.get(0).wpx - (20 * 7 + 5)) <= 8, "열 너비 " + JSON.stringify(t.cols.get(0)));
  ok(t.rows.get(4) && Math.abs(t.rows.get(4).hpx - 53) <= 2, "행 높이 " + JSON.stringify(t.rows.get(4)));
  eq(t.merges.length, 1, "병합");
  // 읽은 서식으로 다시 쓰고 LO 로 다시 열기(왕복)
  const xr = XLSX.read(fs.readFileSync(xls), { type: "buffer" }), ws5 = xr.Sheets[xr.SheetNames[0]];
  const cells5 = Object.keys(ws5).filter((k) => k[0] !== "!").map((k) => { const p = XLSX.utils.decode_cell(k); return { r: p.r, c: p.c, v: ws5[k].v, s: t.cellStyle.get(p.r + ":" + p.c) }; });
  const back = FxSheetXls.write({ sheets: [{ name: t.name, cells: cells5, cols: [...t.cols].map(([c, m]) => ({ c, ...m })), rows: [...t.rows].map(([r2, m]) => ({ r: r2, ...m })), merges: t.merges }] });
  const f2 = path.join(OUT, "styled-back.xls"); fs.writeFileSync(f2, bufOf(back));
  const t2 = FxSheetXls.read(back).sheets[0];
  eq(JSON.stringify(t2.cellStyle.get("0:0")), JSON.stringify(a), "왕복 후 같은 서식(제목)");
  eq(JSON.stringify(t2.cellStyle.get("2:0")), JSON.stringify(d), "왕복 후 같은 서식(테두리)");
  const xl2 = lo(f2, "xlsx"); const wb2 = new ExcelJS.Workbook(); await wb2.xlsx.readFile(xl2);
  ok(wb2.worksheets[0].getCell("A1").font.bold && wb2.worksheets[0].getCell("A2").numFmt === "#,##0.00", "왕복 파일 LO 로 열림");
}

// ---------------- 6. 긴 문자열 표(CONTINUE) · 성능 ----------------
console.log("[6] 문자열 표 나누기 · 10만 행 × 10 열 성능");
{
  const cs = []; for (let i = 0; i < 4000; i++) cs.push({ r: i, c: 0, v: `한글 문자열 ${i} 번째 — 나눔 시험 가나다라마바사` }, { r: i, c: 1, v: `latin text ${i} ` + "x".repeat(i % 50) }, { r: i, c: 2, v: i, f: i ? `C${i}+1` : undefined });
  const b = FxSheetXls.write({ sheets: [{ name: "긴표", cells: cs, cols: [], rows: [], merges: [] }] });
  const f3 = path.join(OUT, "sst-long.xls"); fs.writeFileSync(f3, bufOf(b));
  const x = XLSX.read(bufOf(b), { type: "buffer" }).Sheets["긴표"];
  eq(x.A4000.v, "한글 문자열 3999 번째 — 나눔 시험 가나다라마바사", "SheetJS: 마지막 한글 문자열");
  eq(x.B2501.v, "latin text 2500 " + "x".repeat(0), "SheetJS: 중간 영문");
  const csv = fs.readFileSync(lo(f3, "csv"), "utf8").split(/\r?\n/);
  ok(csv[3999] && csv[3999].startsWith("한글 문자열 3999 번째") && csv[3999].endsWith(",3999"), "LO: 마지막 줄 " + (csv[3999] || "").slice(0, 60));
  ok((csv[1234] || "").includes("latin text 1234 " + "x".repeat(1234 % 50)), "LO: 중간 줄");
}
{
  const cs = []; for (let r = 0; r < 100000; r++) for (let c = 0; c < 10; c++) cs.push(c === 9 ? { r, c, v: (r * 10 + 1) * 10, f: `B${r + 1}*10` } : c % 3 === 0 ? { r, c, v: "s" + ((r * 7 + c) % 5000) } : { r, c, v: r * 10 + c + (c === 4 ? 0.5 : 0), s: c === 1 ? money : undefined });
  const t0 = Date.now(); const b = FxSheetXls.write({ sheets: [{ name: "big", cells: cs, cols: [], rows: [], merges: [] }] }); const dt = Date.now() - t0;
  ok(dt < 8000, `10만×10 쓰기 ${dt}ms, ${(b.length / 1048576).toFixed(1)}MB`);
  const t1 = Date.now(); const r = FxSheetXls.read(b); ok(Date.now() - t1 < 8000 && r.sheets[0].cellStyle.size === 65536, `read ${Date.now() - t1}ms, 서식 칸 ${r.sheets[0].cellStyle.size}`);
  eq(b.dropped, (100000 - 65536) * 10, "xls 한도(65536행) 밖 칸 수를 알려 줌");
  const f4 = path.join(OUT, "big.xls"); fs.writeFileSync(f4, bufOf(b));
  const x = XLSX.read(bufOf(b), { type: "buffer", cellFormula: true }).Sheets.big;
  eq(x.J65536.f, "B65536*10", "SheetJS: 마지막 수식"); eq(x.A65536.v, "s" + ((65535 * 7) % 5000), "SheetJS: 마지막 문자열");
  const csv = fs.readFileSync(lo(f4, "csv"), "utf8").split(/\r?\n/); eq(csv[65535].split(",")[9], "6553510", "LO: 마지막 행 수식 값");
}
console.log(fails ? `\n실패 ${fails}개` : "\n모두 통과"); process.exit(fails ? 1 : 0);
