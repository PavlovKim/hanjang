// 피벗 표 시료(test/samples/pivot.xlsx)와 매크로 시료(test/samples/macro.xlsm) 만들기: node test/gen/make-pivot.cjs
// 피벗 부품(pivotCacheDefinition · records · pivotTableDefinition)은 손으로 쓴 최소 OOXML. 피벗 칸 값도 시트에 적어 둔다.
const path = require("path"), fs = require("fs");
const B = path.resolve(__dirname, "../../build/node_modules");
const ExcelJS = require(B + "/exceljs"), JSZip = require(B + "/jszip");
const OUT = path.resolve(__dirname, "../samples");

const DATA = [["지역", "제품", "금액"], ["서울", "사과", 100], ["부산", "사과", 50], ["서울", "배", 30], ["대구", "배", 70], ["부산", "배", 20], ["서울", "사과", 40], ["대구", "사과", 60], ["부산", "사과", 10]];
// 피벗 결과(A3:D8) — 지역(행) × 제품(열), 합계 : 금액
const PIV = [["합계 : 금액", "열 레이블", null, null], ["행 레이블", "배", "사과", "총합계"], ["대구", 70, 60, 130], ["부산", 20, 60, 80], ["서울", 30, 140, 170], ["총합계", 120, 260, 380]];
// 두 번째 피벗(F3:G7) — 지역(행)만, 개수 : 금액 — 열 필드 없는 모양 시험
const PIV2 = [["행 레이블", "개수 : 금액"], ["대구", 2], ["부산", 3], ["서울", 3], ["총합계", 8]];

const NS = 'xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"';
const REL = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
const x = (s) => String(s).replace(/&/g, "&amp;").replace(/</g, "&lt;").replace(/"/g, "&quot;");

async function pivot() {
  const wb = new ExcelJS.Workbook();
  const d = wb.addWorksheet("Data"); DATA.forEach((r) => d.addRow(r));
  const p = wb.addWorksheet("Pivot");
  PIV.forEach((r, i) => r.forEach((v, j) => { if (v != null) p.getCell(3 + i, 1 + j).value = v; }));
  PIV2.forEach((r, i) => r.forEach((v, j) => { if (v != null) p.getCell(3 + i, 6 + j).value = v; }));
  p.getCell("A1").value = "피벗 시험";
  const zip = await JSZip.loadAsync(await wb.xlsx.writeBuffer());
  const reg = ["서울", "부산", "대구"], prod = ["사과", "배"];
  zip.file("xl/pivotCache/pivotCacheDefinition1.xml", `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<pivotCacheDefinition ${NS} r:id="rId1" refreshedBy="Hanjang" refreshedDate="46000" createdVersion="6" refreshedVersion="6" minRefreshableVersion="3" recordCount="${DATA.length - 1}"><cacheSource type="worksheet"><worksheetSource ref="A1:C9" sheet="Data"/></cacheSource><cacheFields count="3"><cacheField name="지역" numFmtId="0"><sharedItems count="3">${reg.map((v) => `<s v="${v}"/>`).join("")}</sharedItems></cacheField><cacheField name="제품" numFmtId="0"><sharedItems count="2">${prod.map((v) => `<s v="${v}"/>`).join("")}</sharedItems></cacheField><cacheField name="금액" numFmtId="0"><sharedItems containsSemiMixedTypes="0" containsString="0" containsNumber="1" containsInteger="1" minValue="10" maxValue="100"/></cacheField></cacheFields></pivotCacheDefinition>`);
  zip.file("xl/pivotCache/pivotCacheRecords1.xml", `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<pivotCacheRecords ${NS} count="${DATA.length - 1}">${DATA.slice(1).map((r) => `<r><x v="${reg.indexOf(r[0])}"/><x v="${prod.indexOf(r[1])}"/><n v="${r[2]}"/></r>`).join("")}</pivotCacheRecords>`);
  zip.file("xl/pivotCache/_rels/pivotCacheDefinition1.xml.rels", `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="${REL}/pivotCacheRecords" Target="pivotCacheRecords1.xml"/></Relationships>`);
  const common = 'applyNumberFormats="0" applyBorderFormats="0" applyFontFormats="0" applyPatternFormats="0" applyAlignmentFormats="0" applyWidthHeightFormats="1" dataCaption="값" updatedVersion="6" minRefreshableVersion="3" useAutoFormatting="1" itemPrintTitles="1" createdVersion="6" indent="0" outline="1" outlineData="1" multipleFieldFilters="0"';
  const regItems = `<items count="4"><item x="2"/><item x="1"/><item x="0"/><item t="default"/></items>`;
  zip.file("xl/pivotTables/pivotTable1.xml", `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<pivotTableDefinition xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" name="피벗 표1" cacheId="1" ${common}><location ref="A3:D8" firstHeaderRow="1" firstDataRow="2" firstDataCol="1"/><pivotFields count="3"><pivotField axis="axisRow" showAll="0">${regItems}</pivotField><pivotField axis="axisCol" showAll="0"><items count="3"><item x="1"/><item x="0"/><item t="default"/></items></pivotField><pivotField dataField="1" showAll="0"/></pivotFields><rowFields count="1"><field x="0"/></rowFields><rowItems count="4"><i><x/></i><i><x v="1"/></i><i><x v="2"/></i><i t="grand"><x/></i></rowItems><colFields count="1"><field x="1"/></colFields><colItems count="3"><i><x/></i><i><x v="1"/></i><i t="grand"><x/></i></colItems><dataFields count="1"><dataField name="합계 : 금액" fld="2" baseField="0" baseItem="0"/></dataFields><pivotTableStyleInfo name="PivotStyleLight16" showRowHeaders="1" showColHeaders="1" showRowStripes="0" showColStripes="0" showLastColumn="1"/></pivotTableDefinition>`);
  zip.file("xl/pivotTables/pivotTable2.xml", `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<pivotTableDefinition xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" name="피벗 표2" cacheId="1" ${common}><location ref="F3:G7" firstHeaderRow="1" firstDataRow="1" firstDataCol="1"/><pivotFields count="3"><pivotField axis="axisRow" showAll="0">${regItems}</pivotField><pivotField showAll="0"/><pivotField dataField="1" showAll="0"/></pivotFields><rowFields count="1"><field x="0"/></rowFields><rowItems count="4"><i><x/></i><i><x v="1"/></i><i><x v="2"/></i><i t="grand"><x/></i></rowItems><colItems count="1"><i/></colItems><dataFields count="1"><dataField name="개수 : 금액" fld="2" subtotal="count" baseField="0" baseItem="0"/></dataFields><pivotTableStyleInfo name="PivotStyleLight16" showRowHeaders="1" showColHeaders="1" showRowStripes="0" showColStripes="0" showLastColumn="1"/></pivotTableDefinition>`);
  for (const n of [1, 2]) zip.file(`xl/pivotTables/_rels/pivotTable${n}.xml.rels`, `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="${REL}/pivotCacheDefinition" Target="../pivotCache/pivotCacheDefinition1.xml"/></Relationships>`);
  // 시트2 rels
  const sr = "xl/worksheets/_rels/sheet2.xml.rels";
  let s = zip.file(sr) ? await zip.file(sr).async("string") : `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"></Relationships>`;
  s = s.replace("</Relationships>", `<Relationship Id="rIdP1" Type="${REL}/pivotTable" Target="../pivotTables/pivotTable1.xml"/><Relationship Id="rIdP2" Type="${REL}/pivotTable" Target="../pivotTables/pivotTable2.xml"/></Relationships>`);
  zip.file(sr, s);
  // 워크북
  let wr = await zip.file("xl/_rels/workbook.xml.rels").async("string");
  wr = wr.replace("</Relationships>", `<Relationship Id="rIdC1" Type="${REL}/pivotCacheDefinition" Target="pivotCache/pivotCacheDefinition1.xml"/></Relationships>`);
  zip.file("xl/_rels/workbook.xml.rels", wr);
  let w = await zip.file("xl/workbook.xml").async("string");
  w = w.replace(/(<calcPr\b[^>]*\/>|<\/calcPr>)/, `$1<pivotCaches><pivotCache cacheId="1" r:id="rIdC1"/></pivotCaches>`);
  if (!/pivotCaches/.test(w)) w = w.replace("</workbook>", `<pivotCaches><pivotCache cacheId="1" r:id="rIdC1"/></pivotCaches></workbook>`);
  zip.file("xl/workbook.xml", w);
  let ct = await zip.file("[Content_Types].xml").async("string");
  ct = ct.replace("</Types>", `<Override PartName="/xl/pivotCache/pivotCacheDefinition1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.pivotCacheDefinition+xml"/><Override PartName="/xl/pivotCache/pivotCacheRecords1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.pivotCacheRecords+xml"/><Override PartName="/xl/pivotTables/pivotTable1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.pivotTable+xml"/><Override PartName="/xl/pivotTables/pivotTable2.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.pivotTable+xml"/></Types>`);
  zip.file("[Content_Types].xml", ct);
  fs.writeFileSync(path.join(OUT, "pivot.xlsx"), await zip.generateAsync({ type: "nodebuffer", compression: "DEFLATE" }));
}

async function macro() {
  const wb = new ExcelJS.Workbook();
  const s = wb.addWorksheet("Sheet1"); s.getCell("A1").value = "매크로 시험"; s.getCell("A2").value = 5; s.getCell("A3").value = { formula: "A2*2", result: 10 };
  const zip = await JSZip.loadAsync(await wb.xlsx.writeBuffer());
  // 가짜 vbaProject.bin — 보존 확인용 바이트(실제 VBA 아님)
  const bin = Buffer.alloc(1536); for (let i = 0; i < bin.length; i++) bin[i] = (i * 37 + 11) & 255; bin.write("HanjangFakeVBA", 0);
  zip.file("xl/vbaProject.bin", bin);
  let wr = await zip.file("xl/_rels/workbook.xml.rels").async("string");
  wr = wr.replace("</Relationships>", `<Relationship Id="rIdVba" Type="http://schemas.microsoft.com/office/2006/relationships/vbaProject" Target="vbaProject.bin"/></Relationships>`);
  zip.file("xl/_rels/workbook.xml.rels", wr);
  let ct = await zip.file("[Content_Types].xml").async("string");
  ct = ct.replace("application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml", "application/vnd.ms-excel.sheet.macroEnabled.main+xml");
  ct = ct.replace("</Types>", `<Default Extension="bin" ContentType="application/vnd.ms-office.vbaProject"/></Types>`);
  zip.file("[Content_Types].xml", ct);
  let w = await zip.file("xl/workbook.xml").async("string");
  w = /<workbookPr\b/.test(w) ? w.replace(/<workbookPr\b/, '<workbookPr codeName="ThisWorkbook"') : w;
  zip.file("xl/workbook.xml", w);
  fs.writeFileSync(path.join(OUT, "macro.xlsm"), await zip.generateAsync({ type: "nodebuffer", compression: "DEFLATE" }));
}

(async () => { await pivot(); await macro(); console.log("pivot.xlsx · macro.xlsm 만듦"); })();
