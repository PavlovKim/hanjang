// 슬라이서 · 시간 표시 막대 · ActiveX/양식 컨트롤 · 포함된 개체 · 외부 데이터 연결(쿼리 표) · 외부 통합 문서 링크 보존 시험
//   node test/sheet-carry.test.mjs
// pivot.xlsx 에 그런 부품을 손으로 붙인 파일을 만들고 → 편집기로 열어 고쳐 저장 → 부품 · 관계 · 제자리 · 구조 검사 · openpyxl · LibreOffice
import fs from "node:fs"; import path from "node:path"; import { createRequire } from "node:module"; import { fileURLToPath } from "node:url";
import { open, stop } from "./lib.mjs";
import { checkOoxml, openpyxlCheck, loRoundtrip } from "./sheet-ooxml.mjs";
const require = createRequire(import.meta.url);
const JSZip = require("../build/node_modules/jszip");
const HERE = path.dirname(fileURLToPath(import.meta.url));
let fails = 0;
const ok = (c, msg) => { console.log((c ? "  ✓ " : "  ✗ ") + msg); if (!c) fails++; };

const NS = {
  main: "http://schemas.openxmlformats.org/spreadsheetml/2006/main", r: "http://schemas.openxmlformats.org/officeDocument/2006/relationships",
  mc: "http://schemas.openxmlformats.org/markup-compatibility/2006", x14: "http://schemas.microsoft.com/office/spreadsheetml/2009/9/main",
  xdr: "http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing", a: "http://schemas.openxmlformats.org/drawingml/2006/main",
  rel: "http://schemas.openxmlformats.org/package/2006/relationships", ms06: "http://schemas.microsoft.com/office/2006/relationships", ms07: "http://schemas.microsoft.com/office/2007/relationships",
};
const R = (t) => `http://schemas.openxmlformats.org/officeDocument/2006/relationships/${t}`;
const HEAD = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n';
const rels = (list) => HEAD + `<Relationships xmlns="${NS.rel}">` + list.map(([id, type, target, ext]) => `<Relationship Id="${id}" Type="${type}" Target="${target}"${ext ? ' TargetMode="External"' : ""}/>`).join("") + "</Relationships>";
const anchor = (c1, r1, c2, r2) => `<from><xdr:col>${c1}</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>${r1}</xdr:row><xdr:rowOff>0</xdr:rowOff></from><to><xdr:col>${c2}</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>${r2}</xdr:row><xdr:rowOff>0</xdr:rowOff></to>`;

async function makeSample() {
  const z = await JSZip.loadAsync(fs.readFileSync(path.join(HERE, "samples", "pivot.xlsx")));
  const put = (p, s) => z.file(p, s);
  let ct = await z.file("[Content_Types].xml").async("string");
  const ov = (p, t) => { ct = ct.replace("</Types>", `<Override PartName="/${p}" ContentType="${t}"/></Types>`); };
  const df = (e, t) => { ct = ct.replace("</Types>", `<Default Extension="${e}" ContentType="${t}"/></Types>`); };
  // 통합 문서: 외부 참조 · 슬라이서 이름 · 슬라이서 캐시 ext
  let wb = await z.file("xl/workbook.xml").async("string");
  wb = wb.replace("</sheets>", '</sheets><externalReferences><externalReference r:id="rIdE1"/></externalReferences><definedNames><definedName name="Slicer_지역">#N/A</definedName></definedNames>');
  wb = wb.replace("</workbook>", `<extLst><ext uri="{BBE1A952-AA13-448e-AADC-164F8A28A991}" xmlns:x14="${NS.x14}"><x14:slicerCaches><x14:slicerCache r:id="rIdS1"/></x14:slicerCaches></ext></extLst></workbook>`);
  put("xl/workbook.xml", wb);
  let wr = await z.file("xl/_rels/workbook.xml.rels").async("string");
  wr = wr.replace("</Relationships>", `<Relationship Id="rIdS1" Type="${NS.ms07}/slicerCache" Target="slicerCaches/slicerCache1.xml"/><Relationship Id="rIdE1" Type="${R("externalLink")}" Target="externalLinks/externalLink1.xml"/><Relationship Id="rIdN1" Type="${R("connections")}" Target="connections.xml"/></Relationships>`);
  put("xl/_rels/workbook.xml.rels", wr);
  put("xl/slicerCaches/slicerCache1.xml", HEAD + `<slicerCacheDefinition xmlns="${NS.x14}" xmlns:mc="${NS.mc}" mc:Ignorable="x" xmlns:x="${NS.main}" name="Slicer_지역" sourceName="지역"><pivotTables><pivotTable tabId="2" name="피벗 표1"/></pivotTables><data><tabular pivotCacheId="1"><items count="3"><i x="0" s="1"/><i x="1" s="1"/><i x="2" s="1"/></items></tabular></data></slicerCacheDefinition>`);
  ov("xl/slicerCaches/slicerCache1.xml", "application/vnd.ms-excel.slicerCache+xml");
  put("xl/externalLinks/externalLink1.xml", HEAD + `<externalLink xmlns="${NS.main}"><externalBook xmlns:r="${NS.r}" r:id="rId1"><sheetNames><sheetName val="Sheet1"/></sheetNames><sheetDataSet><sheetData sheetId="0"><row r="1"><cell r="A1"><v>42</v></cell></row></sheetData></sheetDataSet></externalBook></externalLink>`);
  put("xl/externalLinks/_rels/externalLink1.xml.rels", rels([["rId1", R("externalLinkPath"), "other.xlsx", true]]));
  ov("xl/externalLinks/externalLink1.xml", "application/vnd.openxmlformats-officedocument.spreadsheetml.externalLink+xml");
  put("xl/connections.xml", HEAD + `<connections xmlns="${NS.main}"><connection id="1" name="쿼리 - 판매" type="5" refreshedVersion="6" background="1" saveData="1"><dbPr connection="Provider=Microsoft.Mashup.OleDb.1;Data Source=$Workbook$;Location=판매" command="SELECT * FROM [판매]"/></connection></connections>`);
  ov("xl/connections.xml", "application/vnd.openxmlformats-officedocument.spreadsheetml.connections+xml");
  // Data 시트: 쿼리 표 + 외부 링크 수식
  let s1 = await z.file("xl/worksheets/sheet1.xml").async("string");
  s1 = s1.replace('<c r="C1" t="s"><v>2</v></c></row>', '<c r="C1" t="s"><v>2</v></c><c r="E1"><f>[1]Sheet1!$A$1</f><v>42</v></c></row>');
  s1 = s1.replace("</worksheet>", '<tableParts count="1"><tablePart r:id="rIdT1"/></tableParts></worksheet>');
  put("xl/worksheets/sheet1.xml", s1);
  put("xl/worksheets/_rels/sheet1.xml.rels", rels([["rIdT1", R("table"), "../tables/table1.xml"]]));
  put("xl/tables/table1.xml", HEAD + `<table xmlns="${NS.main}" id="1" name="판매" displayName="판매" ref="A1:C9" tableType="queryTable" totalsRowShown="0" connectionId="1"><autoFilter ref="A1:C9"/><tableColumns count="3"><tableColumn id="1" uniqueName="1" name="지역" queryTableFieldId="1"/><tableColumn id="2" uniqueName="2" name="분기" queryTableFieldId="2"/><tableColumn id="3" uniqueName="3" name="금액" queryTableFieldId="3"/></tableColumns><tableStyleInfo name="TableStyleMedium2" showFirstColumn="0" showLastColumn="0" showRowStripes="1" showColumnStripes="0"/></table>`);
  put("xl/tables/_rels/table1.xml.rels", rels([["rId1", R("queryTable"), "../queryTables/queryTable1.xml"]]));
  ov("xl/tables/table1.xml", "application/vnd.openxmlformats-officedocument.spreadsheetml.table+xml");
  put("xl/queryTables/queryTable1.xml", HEAD + `<queryTable xmlns="${NS.main}" name="쿼리" connectionId="1" autoFormatId="16" applyNumberFormats="0" applyBorderFormats="0" applyFontFormats="0" applyPatternFormats="0" applyAlignmentFormats="0" applyWidthHeightFormats="0"><queryTableRefresh nextId="4"><queryTableFields count="3"><queryTableField id="1" name="지역" tableColumnId="1"/><queryTableField id="2" name="분기" tableColumnId="2"/><queryTableField id="3" name="금액" tableColumnId="3"/></queryTableFields></queryTableRefresh></queryTable>`);
  ov("xl/queryTables/queryTable1.xml", "application/vnd.openxmlformats-officedocument.spreadsheetml.queryTable+xml");
  // Pivot 시트: 슬라이서 · ActiveX 단추 · 양식 단추 · 포함된 개체 · 메모
  let s2 = await z.file("xl/worksheets/sheet2.xml").async("string");
  s2 = s2.replace("<worksheet ", `<worksheet xmlns:xdr="${NS.xdr}" xmlns:x14="${NS.x14}" `);
  const ac = (inner) => `<mc:AlternateContent xmlns:mc="${NS.mc}"><mc:Choice Requires="x14">${inner}</mc:Choice></mc:AlternateContent>`;
  const ctl = (id, rid, name, pr) => `<mc:AlternateContent xmlns:mc="${NS.mc}"><mc:Choice Requires="x14"><control shapeId="${id}" r:id="${rid}" name="${name}"><controlPr defaultSize="0" autoLine="0"${pr ? ` r:id="${pr}"` : ""}><anchor moveWithCells="1">${anchor(5, 1, 7, 3)}</anchor></controlPr></control></mc:Choice><mc:Fallback><control shapeId="${id}" r:id="${rid}" name="${name}"/></mc:Fallback></mc:AlternateContent>`;
  const tail = '<drawing r:id="rIdD1"/><legacyDrawing r:id="rIdV1"/>'
    + ac(`<oleObjects><mc:AlternateContent xmlns:mc="${NS.mc}"><mc:Choice Requires="x14"><oleObject progId="Package" shapeId="1027" r:id="rIdO1"><objectPr defaultSize="0" r:id="rIdI1"><anchor moveWithCells="1">${anchor(8, 1, 9, 3)}</anchor></objectPr></oleObject></mc:Choice><mc:Fallback><oleObject progId="Package" shapeId="1027" r:id="rIdO1"/></mc:Fallback></mc:AlternateContent></oleObjects>`)
    + ac(`<controls>${ctl(1025, "rIdX1", "CommandButton1", "rIdI1")}${ctl(1026, "rIdC1", "Button 2")}</controls>`)
    + `<extLst><ext uri="{A8765BA9-456A-4dab-B4F3-ACF838C121DE}" xmlns:x14="${NS.x14}"><x14:slicerList><x14:slicer r:id="rIdL1"/></x14:slicerList></ext></extLst>`;
  s2 = s2.replace("</worksheet>", tail + "</worksheet>");
  put("xl/worksheets/sheet2.xml", s2);
  let r2 = await z.file("xl/worksheets/_rels/sheet2.xml.rels").async("string");
  r2 = r2.replace("</Relationships>", [
    ["rIdD1", R("drawing"), "../drawings/drawing1.xml"], ["rIdV1", R("vmlDrawing"), "../drawings/vmlDrawing1.vml"], ["rIdM1", R("comments"), "../comments1.xml"],
    ["rIdO1", R("oleObject"), "../embeddings/oleObject1.bin"], ["rIdI1", R("image"), "../media/image1.emf"], ["rIdX1", R("control"), "../activeX/activeX1.xml"],
    ["rIdC1", R("ctrlProp"), "../ctrlProps/ctrlProp1.xml"], ["rIdL1", `${NS.ms07}/slicer`, "../slicers/slicer1.xml"],
  ].map(([id, t, g]) => `<Relationship Id="${id}" Type="${t}" Target="${g}"/>`).join("") + "</Relationships>");
  put("xl/worksheets/_rels/sheet2.xml.rels", r2);
  put("xl/slicers/slicer1.xml", HEAD + `<slicers xmlns="${NS.x14}" xmlns:mc="${NS.mc}" mc:Ignorable="x" xmlns:x="${NS.main}"><slicer name="지역" cache="Slicer_지역" caption="지역" rowHeight="241300"/></slicers>`);
  ov("xl/slicers/slicer1.xml", "application/vnd.ms-excel.slicer+xml");
  put("xl/drawings/drawing1.xml", HEAD + `<xdr:wsDr xmlns:xdr="${NS.xdr}" xmlns:a="${NS.a}"><xdr:twoCellAnchor editAs="oneCell">${anchor(10, 1, 13, 12).replace(/<(\/?)(from|to)>/g, "<$1xdr:$2>")}<mc:AlternateContent xmlns:mc="${NS.mc}"><mc:Choice xmlns:sle15="http://schemas.microsoft.com/office/drawing/2012/slicer" Requires="sle15"><xdr:graphicFrame macro=""><xdr:nvGraphicFramePr><xdr:cNvPr id="2" name="지역"/><xdr:cNvGraphicFramePr/></xdr:nvGraphicFramePr><xdr:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/></xdr:xfrm><a:graphic><a:graphicData uri="http://schemas.microsoft.com/office/drawing/2010/slicer"><sle:slicer xmlns:sle="http://schemas.microsoft.com/office/drawing/2010/slicer" name="지역"/></a:graphicData></a:graphic></xdr:graphicFrame></mc:Choice><mc:Fallback><xdr:sp macro="" textlink=""><xdr:nvSpPr><xdr:cNvPr id="0" name=""/><xdr:cNvSpPr><a:spLocks noTextEdit="1"/></xdr:cNvSpPr></xdr:nvSpPr><xdr:spPr><a:xfrm><a:off x="1" y="1"/><a:ext cx="1828800" cy="2524125"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></xdr:spPr><xdr:txBody><a:bodyPr/><a:p><a:r><a:t>슬라이서</a:t></a:r></a:p></xdr:txBody></xdr:sp></mc:Fallback></mc:AlternateContent><xdr:clientData/></xdr:twoCellAnchor></xdr:wsDr>`);
  ov("xl/drawings/drawing1.xml", "application/vnd.openxmlformats-officedocument.drawing+xml");
  const vshape = (id, extra, type, body) => `<v:shape id="${extra}" o:spid="_x0000_s${id}" type="#${type}" style="position:absolute;margin-left:300pt;margin-top:20pt;width:80pt;height:30pt;z-index:${id - 1024}"><x:ClientData ObjectType="${body}"><x:Anchor>5, 0, 1, 0, 7, 0, 3, 0</x:Anchor></x:ClientData></v:shape>`;
  put("xl/drawings/vmlDrawing1.vml", `<xml xmlns:v="urn:schemas-microsoft-com:vml" xmlns:o="urn:schemas-microsoft-com:office:office" xmlns:x="urn:schemas-microsoft-com:office:excel"><o:shapelayout v:ext="edit"><o:idmap v:ext="edit" data="1"/></o:shapelayout><v:shapetype id="_x0000_t201" coordsize="21600,21600" o:spt="201" path="m,l,21600r21600,l21600,xe"><v:path shadowok="f" o:extrusionok="f" strokeok="f" fillok="f" o:connecttype="rect"/></v:shapetype><v:shapetype id="_x0000_t202" coordsize="21600,21600" o:spt="202" path="m,l,21600r21600,l21600,xe"><v:path gradientshapeok="t" o:connecttype="rect"/></v:shapetype>`
    + vshape(1025, "CommandButton1", "_x0000_t201", "Pict").replace("<x:ClientData", '<v:imagedata o:relid="rId1" o:title=""/><x:ClientData')
    + vshape(1026, "_x0000_s1026", "_x0000_t201", "Button") + vshape(1027, "_x0000_s1027", "_x0000_t201", "Pict")
    + `<v:shape id="_x0000_s1028" type="#_x0000_t202" style="position:absolute;visibility:hidden"><v:textbox/><x:ClientData ObjectType="Note"><x:Row>0</x:Row><x:Column>0</x:Column></x:ClientData></v:shape></xml>`);
  put("xl/drawings/_rels/vmlDrawing1.vml.rels", rels([["rId1", R("image"), "../media/image1.emf"]]));
  put("xl/comments1.xml", HEAD + `<comments xmlns="${NS.main}"><authors><author>나</author></authors><commentList><comment ref="A1" authorId="0"><text><t>메모 하나</t></text></comment></commentList></comments>`);
  ov("xl/comments1.xml", "application/vnd.openxmlformats-officedocument.spreadsheetml.comments+xml");
  put("xl/embeddings/oleObject1.bin", Buffer.from("OLE-BIN-1"));
  put("xl/media/image1.emf", Buffer.from("EMF-1")); df("emf", "image/x-emf");
  put("xl/activeX/activeX1.xml", HEAD + `<ax:ocx xmlns:ax="http://schemas.microsoft.com/office/2006/activeX" xmlns:r="${NS.r}" ax:classid="{D7053240-CE69-11CD-A777-00DD01143C57}" ax:persistence="persistStreamInit" r:id="rId1"/>`);
  put("xl/activeX/_rels/activeX1.xml.rels", rels([["rId1", `${NS.ms06}/activeXControlBinary`, "activeX1.bin"]]));
  put("xl/activeX/activeX1.bin", Buffer.from("AX-BIN-1"));
  ov("xl/activeX/activeX1.xml", "application/vnd.ms-office.activeX+xml"); df("bin", "application/vnd.ms-office.activeX");
  ov("xl/embeddings/oleObject1.bin", "application/vnd.openxmlformats-officedocument.oleObject");
  put("xl/ctrlProps/ctrlProp1.xml", HEAD + `<formControlPr xmlns="${NS.x14}" objectType="Button" lockText="1"/>`);
  ov("xl/ctrlProps/ctrlProp1.xml", "application/vnd.ms-excel.controlproperties+xml");
  put("[Content_Types].xml", ct);
  const b = await z.generateAsync({ type: "nodebuffer" });
  fs.mkdirSync(path.join(HERE, "out"), { recursive: true }); fs.writeFileSync(path.join(HERE, "out", "carry-src.xlsx"), b);
  return b;
}

console.log("[0] 시료 만들기 · 시료 자체 검사");
const src = await makeSample();
{ const c = await checkOoxml(src); ok(c.ok, "손으로 만든 시료가 구조 검사 통과 " + c.errors.join(" | ")); }

console.log("[1] 편집기로 열기 · 배너");
const t = await open("../out/carry-src.xlsx"); const P = t.page;
const banner = await P.evaluate(() => document.getElementById("banner").textContent);
ok(/슬라이서/.test(banner) && /컨트롤/.test(banner) && /외부 데이터 연결/.test(banner) && /외부 통합 문서 링크/.test(banner) && /포함된 개체/.test(banner), "배너: 옮겨 싣는 것 안내 — " + banner);
ok(!/사라질/.test(banner), "배너에 '사라질 수 있습니다' 없음");
ok(await P.evaluate(() => window.__fxSheet.cur().name) === "Data" && /\[1\]Sheet1!\$A\$1/.test(await P.evaluate(() => window.__fxSheet.cur().cells.get(4).f || "")), "외부 링크 수식 그대로 읽음");
await P.evaluate(() => window.__fxSheet.select("C2")); await P.keyboard.type("120"); await P.keyboard.press("Enter");

console.log("[2] 저장 → 부품 · 관계 · 제자리");
const out = await t.save("out/carry-saved.xlsx"); await t.close();
const z = await JSZip.loadAsync(out), T = async (p) => (z.file(p) ? z.file(p).async("string") : "");
const so = await JSZip.loadAsync(src);
for (const p of ["xl/slicerCaches/slicerCache1.xml", "xl/slicers/slicer1.xml", "xl/activeX/activeX1.xml", "xl/activeX/activeX1.bin", "xl/ctrlProps/ctrlProp1.xml", "xl/embeddings/oleObject1.bin", "xl/media/image1.emf", "xl/connections.xml", "xl/queryTables/queryTable1.xml", "xl/externalLinks/externalLink1.xml"]) {
  ok(!!z.file(p) && Buffer.compare(Buffer.from(await z.file(p).async("uint8array")), Buffer.from(await so.file(p).async("uint8array"))) === 0, `${p} 같은 바이트로 남음`);
}
const wb = await T("xl/workbook.xml"), wr = await T("xl/_rels/workbook.xml.rels");
const relId = (rx, type) => (new RegExp(`<Relationship\\b[^>]*Id="([^"]+)"[^>]*Type="[^"]*${type}"`).exec(rx) || new RegExp(`<Relationship\\b[^>]*Type="[^"]*${type}"[^>]*Id="([^"]+)"`).exec(rx) || [])[1];
ok(new RegExp(`<externalReference r:id="${relId(wr, "/externalLink")}"`).test(wb), "workbook: externalReferences 가 새 관계 번호로");
ok(new RegExp(`<x14:slicerCache r:id="${relId(wr, "/slicerCache")}"`).test(wb), "workbook: extLst 슬라이서 캐시가 새 관계 번호로");
ok(!!relId(wr, "/connections"), "workbook: connections 관계");
ok(/<definedName name="Slicer_지역">#N\/A<\/definedName>/.test(wb), "슬라이서 이름(Slicer_지역) 남음");
ok(/<externalLinkPath|TargetMode="External"/.test(await T("xl/externalLinks/_rels/externalLink1.xml.rels")), "외부 링크 경로(External) 관계");
const s1 = await T("xl/worksheets/sheet1.xml");
ok(/<c r="E1"[^>]*><f>\[1\]Sheet1!\$A\$1<\/f>/.test(s1), "외부 링크 수식 저장");
// 쿼리 표
const s1r = await T("xl/worksheets/_rels/sheet1.xml.rels"), tp = (/Target="\.\.\/tables\/([^"]+)"/.exec(s1r) || [])[1];
const tx = await T("xl/tables/" + tp), trl = await T(`xl/tables/_rels/${tp}.rels`);
ok(/tableType="queryTable"/.test(tx) && /connectionId="1"/.test(tx) && /queryTableFieldId="3"/.test(tx), "표: 쿼리 표(tableType · connectionId · queryTableFieldId) " + tp);
ok(/queryTables\/queryTable1\.xml/.test(trl), "표 → queryTable 관계");
// Pivot 시트
const s2 = await T("xl/worksheets/sheet2.xml"), s2r = await T("xl/worksheets/_rels/sheet2.xml.rels");
const idOf = (target) => (new RegExp(`<Relationship\\b[^>]*Id="([^"]+)"[^>]*Target="[^"]*${target}"`).exec(s2r) || [])[1];
ok(new RegExp(`<control shapeId="1025" r:id="${idOf("activeX/activeX1.xml")}"`).test(s2), "시트: ActiveX 컨트롤 → 새 관계");
ok(new RegExp(`<control shapeId="1026" r:id="${idOf("ctrlProps/ctrlProp1.xml")}"`).test(s2), "시트: 양식 컨트롤 → 새 관계");
ok(new RegExp(`<oleObject progId="Package" shapeId="1027" r:id="${idOf("embeddings/oleObject1.bin")}"`).test(s2) && new RegExp(`<objectPr defaultSize="0" r:id="${idOf("media/image1.emf")}"`).test(s2), "시트: 포함된 개체 · 그림 → 새 관계");
ok(new RegExp(`<x14:slicer r:id="${idOf("slicers/slicer1.xml")}"`).test(s2), "시트: extLst 슬라이서 목록 → 새 관계");
const order = ["<drawing ", "<legacyDrawing ", "<oleObjects>", "<controls>", "<extLst>"].map((x) => s2.indexOf(x));
ok(order.every((v, i) => v > 0 && (i === 0 || v > order[i - 1])), "시트: drawing · legacyDrawing · oleObjects · controls · extLst 순서 " + order.join(","));
ok(/xmlns:xdr=/.test(s2.slice(0, 1000)), "시트: 조각이 쓰는 xdr 이름공간 선언");
// 그리기: 슬라이서 모양
const dp = (/Target="\.\.\/drawings\/(drawing\d+\.xml)"/.exec(s2r) || [])[1], dx = await T("xl/drawings/" + dp);
ok(/<sle:slicer\b[^>]*name="지역"/.test(dx), "그리기: 슬라이서 모양 남음 " + dp);
// VML: 컨트롤 모양 + 메모(번호 비킴)
const vp = (/Target="\.\.\/drawings\/(vmlDrawing\d+\.vml)"/.exec(s2r) || [])[1], vx = await T("xl/drawings/" + vp);
ok(/o:spid="_x0000_s1025"/.test(vx) && /o:spid="_x0000_s1026"/.test(vx) && /o:spid="_x0000_s1027"/.test(vx), "VML: 컨트롤 · 개체 모양 3개 " + vp);
const noteIds = [...vx.matchAll(/<v:shape\b[^>]*\bid="(_x0000_s\d+)"[^>]*>(?:(?!<\/v:shape>)[\s\S])*ObjectType="Note"/g)].map((m) => m[1]);
ok(noteIds.length === 1 && !["_x0000_s1025", "_x0000_s1026", "_x0000_s1027"].includes(noteIds[0]), "VML: 메모 모양 번호가 컨트롤과 안 겹침 " + noteIds);
const vrl = await T(`xl/drawings/_rels/${vp}.rels`), rid1 = (/<v:imagedata o:relid="([^"]+)"/.exec(vx) || [])[1];
ok(rid1 && new RegExp(`Id="${rid1}"[^>]*Target="\\.\\./media/image1\\.emf"|Target="\\.\\./media/image1\\.emf"[^>]*Id="${rid1}"`).test(vrl), "VML: 단추 그림 관계 " + rid1);
ok(/메모 하나/.test(await T("xl/comments1.xml") + (await Promise.all(Object.keys(z.files).filter((p) => /comments\d*\.xml$/.test(p)).map((p) => T(p)))).join("")), "메모 남음");

console.log("[3] 구조 검사 · openpyxl · LibreOffice");
const c = await checkOoxml(out); ok(c.ok, "구조 검사 " + c.errors.join(" | "));
const f = path.join(HERE, "out", "carry-saved.xlsx");
const py = openpyxlCheck(f); ok(py.ok, "openpyxl 열림 " + JSON.stringify(py.info || py.error).slice(0, 200));
const lo = loRoundtrip(f, "xlsx", { outdir: path.join(HERE, "out", "lo-carry"), profile: "/tmp/claude-1000/s/164572206138/scratchpad/lo-carry" });
ok(!!lo && fs.existsSync(Array.isArray(lo) ? lo[0] : lo), "LibreOffice 로 열어 다시 씀");
ok(t.errors.length === 0 && t.external.length === 0, "오류 · 바깥 요청 0 " + t.errors.join("\n"));
stop();
console.log(fails ? `\n실패 ${fails}개` : "\n모두 통과");
process.exit(fails ? 1 : 0);
