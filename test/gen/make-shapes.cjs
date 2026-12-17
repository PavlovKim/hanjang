// 원래 도형·차트가 든 시료 xlsx 만들기: node test/gen/make-shapes.cjs
// ExcelJS 로 표를 만들고, 그림판(drawing) XML 을 손으로 넣는다(엑셀이 만드는 모양 그대로).
const path = require("path"), fs = require("fs");
const B = path.join(__dirname, "../../build/node_modules/");
const ExcelJS = require(B + "exceljs"), JSZip = require(B + "jszip");
(async () => {
  const wb = new ExcelJS.Workbook(); const ws = wb.addWorksheet("매출");
  ws.addRows([["분기", "매출", "비용"], ["1분기", 120, 80], ["2분기", 150, 90], ["3분기", 90, 70], ["4분기", 180, 100]]);
  ws.getCell("B6").value = { formula: "SUM(B2:B5)", result: 540 };
  const buf = await wb.xlsx.writeBuffer();
  const z = await JSZip.loadAsync(buf);
  const NS = 'xmlns:xdr="http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart"';
  const mk = (c, co, r, ro) => `<xdr:col>${c}</xdr:col><xdr:colOff>${co}</xdr:colOff><xdr:row>${r}</xdr:row><xdr:rowOff>${ro}</xdr:rowOff>`;
  const drawing = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<xdr:wsDr ${NS}>
<xdr:twoCellAnchor editAs="oneCell"><xdr:from>${mk(4, 0, 1, 0)}</xdr:from><xdr:to>${mk(6, 300000, 5, 0)}</xdr:to>
<xdr:sp macro="" textlink=""><xdr:nvSpPr><xdr:cNvPr id="2" name="둥근 사각형 1"/><xdr:cNvSpPr/></xdr:nvSpPr>
<xdr:spPr><a:xfrm rot="1800000"><a:off x="2438400" y="190500"/><a:ext cx="1519200" cy="762000"/></a:xfrm><a:prstGeom prst="roundRect"><a:avLst/></a:prstGeom><a:solidFill><a:srgbClr val="C00000"/></a:solidFill><a:ln w="19050"><a:solidFill><a:srgbClr val="000000"/></a:solidFill></a:ln></xdr:spPr>
<xdr:txBody><a:bodyPr rtlCol="0" anchor="ctr"/><a:lstStyle/><a:p><a:pPr algn="ctr"/><a:r><a:rPr lang="ko-KR" sz="1400" b="1"><a:solidFill><a:srgbClr val="FFFFFF"/></a:solidFill></a:rPr><a:t>원래 도형</a:t></a:r></a:p></xdr:txBody></xdr:sp><xdr:clientData/></xdr:twoCellAnchor>
<xdr:oneCellAnchor><xdr:from>${mk(7, 0, 1, 0)}</xdr:from><xdr:ext cx="1143000" cy="762000"/>
<xdr:sp macro="" textlink=""><xdr:nvSpPr><xdr:cNvPr id="3" name="타원 2"/><xdr:cNvSpPr/></xdr:nvSpPr>
<xdr:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="1143000" cy="762000"/></a:xfrm><a:prstGeom prst="ellipse"><a:avLst/></a:prstGeom><a:noFill/><a:ln w="38100"><a:solidFill><a:srgbClr val="0070C0"/></a:solidFill><a:prstDash val="dash"/></a:ln></xdr:spPr></xdr:sp><xdr:clientData/></xdr:oneCellAnchor>
<xdr:twoCellAnchor><xdr:from>${mk(4, 0, 7, 0)}</xdr:from><xdr:to>${mk(7, 0, 9, 0)}</xdr:to>
<xdr:cxnSp macro=""><xdr:nvCxnSpPr><xdr:cNvPr id="4" name="직선 화살표 3"/><xdr:cNvCxnSpPr/></xdr:nvCxnSpPr>
<xdr:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="1828800" cy="381000"/></a:xfrm><a:prstGeom prst="straightConnector1"><a:avLst/></a:prstGeom><a:ln w="28575"><a:solidFill><a:srgbClr val="00B050"/></a:solidFill><a:tailEnd type="triangle"/></a:ln></xdr:spPr></xdr:cxnSp><xdr:clientData/></xdr:twoCellAnchor>
<xdr:twoCellAnchor><xdr:from>${mk(8, 0, 6, 0)}</xdr:from><xdr:to>${mk(10, 0, 10, 0)}</xdr:to>
<xdr:grpSp><xdr:nvGrpSpPr><xdr:cNvPr id="5" name="그룹 4"/><xdr:cNvGrpSpPr/></xdr:nvGrpSpPr>
<xdr:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="1219200" cy="762000"/><a:chOff x="0" y="0"/><a:chExt cx="1219200" cy="762000"/></a:xfrm></xdr:grpSpPr>
<xdr:sp macro="" textlink=""><xdr:nvSpPr><xdr:cNvPr id="6" name="사각형 5"/><xdr:cNvSpPr/></xdr:nvSpPr><xdr:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="609600" cy="762000"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom><a:solidFill><a:srgbClr val="FFC000"/></a:solidFill></xdr:spPr></xdr:sp>
<xdr:sp macro="" textlink=""><xdr:nvSpPr><xdr:cNvPr id="7" name="삼각형 6"/><xdr:cNvSpPr/></xdr:nvSpPr><xdr:spPr><a:xfrm><a:off x="609600" y="0"/><a:ext cx="609600" cy="762000"/></a:xfrm><a:prstGeom prst="triangle"><a:avLst/></a:prstGeom><a:solidFill><a:srgbClr val="7030A0"/></a:solidFill></xdr:spPr></xdr:sp>
</xdr:grpSp><xdr:clientData/></xdr:twoCellAnchor>
<xdr:twoCellAnchor editAs="oneCell"><xdr:from>${mk(0, 0, 11, 0)}</xdr:from><xdr:to>${mk(6, 0, 26, 0)}</xdr:to>
<xdr:graphicFrame macro=""><xdr:nvGraphicFramePr><xdr:cNvPr id="8" name="차트 7"/><xdr:cNvGraphicFramePr/></xdr:nvGraphicFramePr><xdr:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/></xdr:xfrm>
<a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/chart"><c:chart r:id="rId1"/></a:graphicData></a:graphic></xdr:graphicFrame><xdr:clientData/></xdr:twoCellAnchor>
</xdr:wsDr>`;
  const ser = (i, col, name, color, vals) => `<c:ser><c:idx val="${i}"/><c:order val="${i}"/><c:tx><c:strRef><c:f>매출!$${col}$1</c:f><c:strCache><c:ptCount val="1"/><c:pt idx="0"><c:v>${name}</c:v></c:pt></c:strCache></c:strRef></c:tx><c:spPr><a:solidFill><a:srgbClr val="${color}"/></a:solidFill></c:spPr><c:invertIfNegative val="0"/>
<c:cat><c:strRef><c:f>매출!$A$2:$A$5</c:f><c:strCache><c:ptCount val="4"/>${["1분기", "2분기", "3분기", "4분기"].map((v, j) => `<c:pt idx="${j}"><c:v>${v}</c:v></c:pt>`).join("")}</c:strCache></c:strRef></c:cat>
<c:val><c:numRef><c:f>매출!$${col}$2:$${col}$5</c:f><c:numCache><c:formatCode>General</c:formatCode><c:ptCount val="4"/>${vals.map((v, j) => `<c:pt idx="${j}"><c:v>${v}</c:v></c:pt>`).join("")}</c:numCache></c:numRef></c:val></c:ser>`;
  const chart = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<c:chartSpace xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
<c:roundedCorners val="0"/><c:chart><c:title><c:tx><c:rich><a:bodyPr/><a:p><a:r><a:t>분기별 매출</a:t></a:r></a:p></c:rich></c:tx><c:overlay val="0"/></c:title><c:autoTitleDeleted val="0"/>
<c:plotArea><c:layout/><c:barChart><c:barDir val="col"/><c:grouping val="clustered"/><c:varyColors val="0"/>${ser(0, "B", "매출", "4472C4", [120, 150, 90, 180])}${ser(1, "C", "비용", "ED7D31", [80, 90, 70, 100])}
<c:gapWidth val="150"/><c:axId val="10"/><c:axId val="20"/></c:barChart>
<c:catAx><c:axId val="10"/><c:scaling><c:orientation val="minMax"/></c:scaling><c:delete val="0"/><c:axPos val="b"/><c:crossAx val="20"/></c:catAx>
<c:valAx><c:axId val="20"/><c:scaling><c:orientation val="minMax"/></c:scaling><c:delete val="0"/><c:axPos val="l"/><c:majorGridlines/><c:numFmt formatCode="General" sourceLinked="1"/><c:crossAx val="10"/></c:valAx></c:plotArea>
<c:legend><c:legendPos val="b"/><c:overlay val="0"/></c:legend><c:plotVisOnly val="1"/></c:chart></c:chartSpace>`;
  z.file("xl/drawings/drawing1.xml", drawing);
  z.file("xl/drawings/_rels/drawing1.xml.rels", `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/chart" Target="../charts/chart1.xml"/></Relationships>`);
  z.file("xl/charts/chart1.xml", chart);
  let ct = await z.file("[Content_Types].xml").async("string");
  ct = ct.replace("</Types>", '<Override PartName="/xl/drawings/drawing1.xml" ContentType="application/vnd.openxmlformats-officedocument.drawing+xml"/><Override PartName="/xl/charts/chart1.xml" ContentType="application/vnd.openxmlformats-officedocument.drawingml.chart+xml"/></Types>');
  z.file("[Content_Types].xml", ct);
  const relP = "xl/worksheets/_rels/sheet1.xml.rels";
  let rels = z.file(relP) ? await z.file(relP).async("string") : `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"></Relationships>`;
  rels = rels.replace("</Relationships>", '<Relationship Id="rIdDr1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/drawing" Target="../drawings/drawing1.xml"/></Relationships>');
  z.file(relP, rels);
  let sx = await z.file("xl/worksheets/sheet1.xml").async("string");
  if (!/xmlns:r=/.test(sx)) sx = sx.replace("<worksheet ", '<worksheet xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" ');
  sx = sx.replace("</worksheet>", '<drawing r:id="rIdDr1"/></worksheet>');
  z.file("xl/worksheets/sheet1.xml", sx);
  const out = await z.generateAsync({ type: "nodebuffer", compression: "DEFLATE" });
  fs.writeFileSync(path.join(__dirname, "../samples/shapes.xlsx"), out);
  console.log("shapes.xlsx", out.length);
})();
