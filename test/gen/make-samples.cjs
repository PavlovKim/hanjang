// 표 계열 시험 시료 만들기: node test/gen/make-samples.cjs
// 만드는 것(test/samples/): t.xlsx · formulas.xlsx · formulas.xls · styled.xls · charts.xlsx · blank.xlsx · cp949.csv · utf8bom.csv
// 내용은 모두 지어낸 것(과일 가게 · 카페 판매 실적 · 학급 성적). xls 두 개는 LibreOffice(soffice)로 바꿔 만든다.
// 같이 쓰는 생성기: make-pivot.cjs(pivot.xlsx · macro.xlsm) · make-shapes.cjs(shapes.xlsx) · make-big-sheet.cjs(big20k · big100k, 시험 때 없으면 자동)
const path = require("path"), fs = require("fs"), os = require("os");
const { execFileSync } = require("child_process");
const B = path.resolve(__dirname, "../../build/node_modules");
const ExcelJS = require(B + "/exceljs"), JSZip = require(B + "/jszip");
const S = path.resolve(__dirname, "../samples");
fs.mkdirSync(S, { recursive: true });

// LibreOffice 로 형식 바꾸기(따로 쓰는 프로필 — 열려 있는 LibreOffice 와 겹치지 않게)
const TMP = fs.mkdtempSync(path.join(os.tmpdir(), "hanjang-gen-"));
function lo(file, to) {
  execFileSync("soffice", [`-env:UserInstallation=file://${TMP}/profile`, "--headless", "--convert-to", to, "--outdir", TMP, file], { stdio: "ignore", timeout: 180000 });
  const out = path.join(TMP, path.basename(file).replace(/\.[^.]+$/, "." + to.split(":")[0]));
  if (!fs.existsSync(out)) throw new Error("LibreOffice 변환 실패: " + file);
  return out;
}
const meta = (wb) => { wb.creator = "Hanjang test"; wb.lastModifiedBy = "Hanjang test"; wb.created = wb.modified = new Date("2026-01-02T09:00:00Z"); };

// 수식 시료(formulas.xlsx · formulas.xls) — 과일 가게 장부. sheet.test · view-sheet · pptx-full · sheet-bigsave 가 값을 본다.
async function formulas() {
  const wb = new ExcelJS.Workbook(); meta(wb); const ws = wb.addWorksheet("데이터");
  ws.columns = [{ width: 14 }, { width: 12 }, { width: 12 }, { width: 16 }];
  ws.addRow(["품목", "수량", "단가", "금액"]).font = { bold: true };
  const items = [["사과", 3, 1200], ["배", 2, 2500], ["포도", 5, 800], ["귤", 10, 300]];
  items.forEach((it, i) => { const r = ws.addRow([...it]); r.getCell(4).value = { formula: `B${i + 2}*C${i + 2}`, result: it[1] * it[2] }; });
  ws.getCell("A6").value = "합계"; ws.getCell("D6").value = { formula: "SUM(D2:D5)", result: 15600 };
  ws.getCell("A7").value = "최대"; ws.getCell("D7").value = { formula: "MAX(D2:D5)" };
  ws.getCell("F1").value = 1; ws.getCell("F2").value = { formula: "F1+1", shareType: "shared", ref: "F2:F5", result: 2 };
  for (let r = 3; r <= 5; r++) ws.getCell("F" + r).value = { sharedFormula: "F2", result: r };
  ws.getCell("D2").numFmt = "#,##0"; ws.mergeCells("A9:C9"); ws.getCell("A9").value = "병합된 칸";
  const w2 = wb.addWorksheet("요약"); w2.getCell("A1").value = "총액"; w2.getCell("B1").value = { formula: "데이터!D6*2" };
  w2.getCell("A2").value = "다른시트"; w2.getCell("B2").value = { formula: "SUM(데이터!B2:B5)" };
  const f = path.join(S, "formulas.xlsx"); await wb.xlsx.writeFile(f);
  fs.copyFileSync(lo(f, "xls"), path.join(S, "formulas.xls"));
}

// 서식 xls(styled.xls) — sheet-xls.test [5] 와 같은 원본을 LibreOffice 로 xls 로 바꾼 것
async function styled() {
  const wb = new ExcelJS.Workbook(); meta(wb); const s = wb.addWorksheet("서식");
  s.getColumn(1).width = 20; s.getColumn(2).width = 12;
  s.getCell("A1").value = "제목"; s.getCell("A1").font = { name: "Arial", size: 14, bold: true, underline: true, color: { argb: "FF0070C0" } };
  s.getCell("A2").value = 1234.5; s.getCell("A2").numFmt = "#,##0.00"; s.getCell("A2").fill = { type: "pattern", pattern: "solid", fgColor: { argb: "FFFFFF00" } };
  s.getCell("B2").value = "가운데"; s.getCell("B2").alignment = { horizontal: "center", wrapText: true };
  s.getCell("A3").value = 0.5; s.getCell("A3").numFmt = "0%"; s.getCell("A3").border = { top: { style: "thin", color: { argb: "FFFF0000" } }, bottom: { style: "double" } };
  s.getCell("A4").value = 7; s.getCell("A4").font = { strike: true, italic: true };
  s.getRow(5).height = 40; s.getCell("A5").value = "높은 행";
  s.mergeCells("A6:B7"); s.getCell("A6").value = "병합";
  const f = path.join(TMP, "styled.xlsx"); await wb.xlsx.writeFile(f);
  fs.copyFileSync(lo(f, "xls"), path.join(S, "styled.xls"));
}

// 대표 시료(t.xlsx) — 카페 판매 실적표(한글) + 영어 요약 시트 + 학급 성적표. 수식 · 서식 · 병합 · 틀 고정 · 날짜 · 백분율 · 숨긴 열
async function main() {
  const wb = new ExcelJS.Workbook(); meta(wb);
  const ws = wb.addWorksheet("판매 실적", { views: [{ state: "frozen", xSplit: 1, ySplit: 3 }] });
  ws.columns = [{ width: 12 }, { width: 14 }, { width: 10 }, { width: 10 }, { width: 14 }, { width: 10 }, { width: 18 }];
  ws.mergeCells("A1:G1"); ws.getCell("A1").value = "별빛 카페 2026년 1분기 판매 실적";
  ws.getCell("A1").font = { size: 16, bold: true, color: { argb: "FF1F3864" } }; ws.getCell("A1").alignment = { horizontal: "center", vertical: "middle" }; ws.getRow(1).height = 28;
  ws.getCell("A2").value = "단위: 원 · 지어낸 자료(시험용)"; ws.getCell("A2").font = { italic: true, color: { argb: "FF7F7F7F" } };
  const head = ws.getRow(3); ["월", "메뉴", "잔 수", "단가", "매출", "비중", "메모"].forEach((h, i) => { head.getCell(i + 1).value = h; });
  head.font = { bold: true, color: { argb: "FFFFFFFF" } };
  for (let c = 1; c <= 7; c++) { const x = head.getCell(c); x.fill = { type: "pattern", pattern: "solid", fgColor: { argb: "FF2F5597" } }; x.alignment = { horizontal: "center" }; x.border = { bottom: { style: "medium" } }; }
  const menu = [["아메리카노", 3500], ["카페라테", 4200], ["유자차", 4800], ["Croissant", 3900]];
  const notes = { "1월|유자차": "겨울 인기 메뉴", "2월|카페라테": "Valentine 행사", "3월|Croissant": "새 메뉴" };
  let r = 4; const first = r;
  for (const [mi, m] of ["1월", "2월", "3월"].entries()) for (const [ni, [name, price]] of menu.entries()) {
    const cups = 120 + ((mi * 37 + ni * 53) % 90) + (ni === 0 ? 80 : 0);
    const row = ws.getRow(r);
    row.getCell(1).value = m; row.getCell(2).value = name; row.getCell(3).value = cups; row.getCell(4).value = price;
    row.getCell(5).value = { formula: `C${r}*D${r}`, result: cups * price };
    row.getCell(6).value = { formula: `E${r}/$E$${first + 12}` };
    if (notes[m + "|" + name]) row.getCell(7).value = notes[m + "|" + name];
    row.getCell(4).numFmt = row.getCell(5).numFmt = "#,##0"; row.getCell(6).numFmt = "0.0%";
    if (r % 2) for (let c = 1; c <= 7; c++) row.getCell(c).fill = { type: "pattern", pattern: "solid", fgColor: { argb: "FFDEEAF6" } };
    r++;
  }
  const tot = ws.getRow(r); tot.getCell(1).value = "합계"; ws.mergeCells(`A${r}:B${r}`);
  tot.getCell(3).value = { formula: `SUM(C${first}:C${r - 1})` }; tot.getCell(5).value = { formula: `SUM(E${first}:E${r - 1})` }; tot.getCell(6).value = { formula: `SUM(F${first}:F${r - 1})` };
  tot.font = { bold: true }; tot.getCell(5).numFmt = "#,##0"; tot.getCell(6).numFmt = "0.0%";
  for (let c = 1; c <= 7; c++) tot.getCell(c).border = { top: { style: "thin" }, bottom: { style: "double" } };
  ws.getCell(`A${r + 2}`).value = "평균 단가"; ws.getCell(`E${r + 2}`).value = { formula: `ROUND(E${r}/C${r},0)` }; ws.getCell(`E${r + 2}`).numFmt = "#,##0";
  ws.getCell(`A${r + 3}`).value = "최고 매출"; ws.getCell(`E${r + 3}`).value = { formula: `MAX(E${first}:E${r - 1})` }; ws.getCell(`E${r + 3}`).numFmt = "#,##0";
  ws.getCell(`A${r + 4}`).value = "최고 메뉴"; ws.getCell(`E${r + 4}`).value = { formula: `INDEX(B${first}:B${r - 1},MATCH(E${r + 3},E${first}:E${r - 1},0))` };

  const en = wb.addWorksheet("Summary");
  en.columns = [{ width: 16 }, { width: 14 }, { width: 14 }, { width: 12 }];
  en.addRow(["Menu", "Cups", "Revenue", "Share"]).font = { bold: true };
  menu.forEach(([name], i) => {
    const k = i + 2;
    en.addRow([name, { formula: `SUMIF('판매 실적'!B:B,A${k},'판매 실적'!C:C)` }, { formula: `SUMIF('판매 실적'!B:B,A${k},'판매 실적'!E:E)` }, { formula: `C${k}/SUM($C$2:$C$5)` }]);
    en.getCell(`C${k}`).numFmt = "#,##0"; en.getCell(`D${k}`).numFmt = "0.0%";
  });
  en.addRow([]); en.addRow(["Report date", new Date(Date.UTC(2026, 3, 1))]); en.getCell("B7").numFmt = "yyyy-mm-dd";
  en.addRow(["Best seller", { formula: "INDEX(A2:A5,MATCH(MAX(B2:B5),B2:B5,0))" }]);
  en.addRow(["Status", { formula: 'IF(SUM(C2:C5)>10000000,"Goal met","Keep going")' }]);

  const gr = wb.addWorksheet("성적표");
  gr.columns = [{ width: 10 }, { width: 10 }, { width: 10 }, { width: 10 }, { width: 10 }, { width: 10 }, { width: 8, hidden: true }];
  gr.addRow(["이름", "국어", "수학", "영어", "평균", "등급", "비고"]).font = { bold: true };
  const kids = [["하늘", 88, 92, 79], ["바다", 95, 81, 90], ["Mina", 72, 85, 94], ["솔빛", 64, 70, 68], ["Alex", 90, 99, 87]];
  kids.forEach(([n, a, b, c], i) => { const k = i + 2; gr.addRow([n, a, b, c, { formula: `ROUND(AVERAGE(B${k}:D${k}),1)` }, { formula: `IF(E${k}>=90,"A",IF(E${k}>=80,"B",IF(E${k}>=70,"C","D")))` }, "가상"]); });
  gr.addRow(["반 평균", { formula: "AVERAGE(B2:B6)" }, { formula: "AVERAGE(C2:C6)" }, { formula: "AVERAGE(D2:D6)" }, { formula: "AVERAGE(E2:E6)" }]).font = { bold: true };
  for (let k = 2; k <= 7; k++) gr.getCell(`E${k}`).numFmt = "0.0";
  await wb.xlsx.writeFile(path.join(S, "t.xlsx"));
}

// 차트 시료(charts.xlsx) — 확장의 공용 차트(FxChart)로 종류별 차트 XML 을 만들어 한 시트에 늘어놓는다(sheet-more2 · view-sheet)
async function charts() {
  global.window = globalThis; require(path.resolve(__dirname, "../../ext/media/lib/fxchart.js")); const F = window.FxChart;
  const SHEET = "판매";
  const rows = [["", "커피", "녹차", "주스"], ["1분기", 42, 18, 25], ["2분기", 38, 22, 31], ["3분기", 51, 15, 44], ["4분기", 47, 27, 20]];
  const wb = new ExcelJS.Workbook(); meta(wb); const ws = wb.addWorksheet(SHEET); rows.forEach((x) => ws.addRow(x));
  const z = await JSZip.loadAsync(await wb.xlsx.writeBuffer());
  const base = F.fromTable(rows, { title: "" }), q = `${SHEET}!`;
  base.series.forEach((s, j) => { const col = "BCD"[j]; s.nameRef = `${q}$${col}$1`; s.catRef = `${q}$A$2:$A$5`; s.valRef = `${q}$${col}$2:$${col}$5`; });
  let anchors = "", rels = "", ct = await z.file("[Content_Types].xml").async("string");
  F.TYPES.forEach((t, i) => {
    const n = i + 1, col = (i % 2) * 8 + 5, row = Math.floor(i / 2) * 15;
    const spec = { ...base, ...t.spec, title: t.label + " — 계절 음료 판매" };
    if (spec.combo) spec.series = spec.series.map((s, j, a) => (j === a.length - 1 ? { ...s, type: "line" } : s));
    z.file(`xl/charts/chart${n}.xml`, F.toXml(spec));
    anchors += `<xdr:twoCellAnchor><xdr:from><xdr:col>${col}</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>${row}</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:from><xdr:to><xdr:col>${col + 7}</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>${row + 14}</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:to><xdr:graphicFrame macro=""><xdr:nvGraphicFramePr><xdr:cNvPr id="${n + 1}" name="차트 ${n}"/><xdr:cNvGraphicFramePr/></xdr:nvGraphicFramePr><xdr:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/></xdr:xfrm><a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/chart"><c:chart xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" r:id="rId${n}"/></a:graphicData></a:graphic></xdr:graphicFrame><xdr:clientData/></xdr:twoCellAnchor>`;
    rels += `<Relationship Id="rId${n}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/chart" Target="../charts/chart${n}.xml"/>`;
    ct = ct.replace("</Types>", `<Override PartName="/xl/charts/chart${n}.xml" ContentType="application/vnd.openxmlformats-officedocument.drawingml.chart+xml"/></Types>`);
  });
  z.file("xl/drawings/drawing1.xml", `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><xdr:wsDr xmlns:xdr="http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">${anchors}</xdr:wsDr>`);
  z.file("xl/drawings/_rels/drawing1.xml.rels", `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">${rels}</Relationships>`);
  ct = ct.replace("</Types>", '<Override PartName="/xl/drawings/drawing1.xml" ContentType="application/vnd.openxmlformats-officedocument.drawing+xml"/></Types>');
  z.file("[Content_Types].xml", ct);
  z.file("xl/worksheets/_rels/sheet1.xml.rels", '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rIdDr1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/drawing" Target="../drawings/drawing1.xml"/></Relationships>');
  let sx = await z.file("xl/worksheets/sheet1.xml").async("string");
  if (!/xmlns:r=/.test(sx)) sx = sx.replace("<worksheet ", '<worksheet xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" ');
  z.file("xl/worksheets/sheet1.xml", sx.replace("</worksheet>", '<drawing r:id="rIdDr1"/></worksheet>'));
  fs.writeFileSync(path.join(S, "charts.xlsx"), await z.generateAsync({ type: "nodebuffer", compression: "DEFLATE" }));
}

(async () => {
  await formulas(); await styled(); await main(); await charts();
  // 빈 새 파일
  const wb = new ExcelJS.Workbook(); meta(wb); wb.addWorksheet("Sheet1"); await wb.xlsx.writeFile(path.join(S, "blank.xlsx"));
  // CP949 csv(윈도 엑셀이 저장하는 모양: CRLF · 따옴표) · UTF-8 BOM + 세미콜론 csv
  const iconv = require(B + "/iconv-lite");
  const csv = "이름,점수,메모\r\n김철수,90,\"쉼표, 있음\"\r\n이영희,85,\r\n=SUM(B2:B3),,\r\n";
  fs.writeFileSync(path.join(S, "cp949.csv"), iconv.encode(csv, "cp949"));
  fs.writeFileSync(path.join(S, "utf8bom.csv"), Buffer.concat([Buffer.from([0xef, 0xbb, 0xbf]), Buffer.from("a;b;c\n1;2;3\n")]));
  fs.rmSync(TMP, { recursive: true, force: true });
  console.log("만듦: t.xlsx formulas.xlsx formulas.xls styled.xls charts.xlsx blank.xlsx cp949.csv utf8bom.csv");
})().catch((e) => { console.error(e); process.exit(1); });
