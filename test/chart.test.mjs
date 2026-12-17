// 공용 차트 시험: 종류별 toXml → parse → render 화면, 그리고 xlsx 에 넣어 LibreOffice 로 그려지는지
import fs from "node:fs"; import path from "node:path"; import http from "node:http"; import { execSync } from "node:child_process";
import { createRequire } from "node:module"; const require = createRequire(import.meta.url);
const JSZip = require("../build/node_modules/jszip"); const { chromium } = require("../build/node_modules/playwright-core");
const ROOT = path.resolve(path.dirname(new URL(import.meta.url).pathname), "..");
const srv = http.createServer((q, r) => { const p = path.join(ROOT, decodeURIComponent(new URL(q.url, "http://x").pathname)); if (!fs.existsSync(p)) { r.writeHead(404); return r.end(); } r.writeHead(200, { "content-type": p.endsWith(".html") ? "text/html" : "text/javascript" }); fs.createReadStream(p).pipe(r); });
await new Promise((ok) => srv.listen(0, "127.0.0.1", ok));
const b = await chromium.launch({ executablePath: "/usr/bin/google-chrome", headless: true, args: ["--no-sandbox"] });
const pg = await b.newPage({ viewport: { width: 1310, height: 460 } }); const errs = []; pg.on("pageerror", (e) => errs.push(e.message));
await pg.goto(`http://127.0.0.1:${srv.address().port}/test/fixtures/chart.html`); await pg.waitForTimeout(300);
await pg.screenshot({ path: ROOT + "/test/out/charts.png" });
const xmls = await pg.evaluate(() => window.__xml); await b.close(); srv.close();
console.log("오류", errs);
// xlsx 에 차트 8개 넣기(데이터 A1:D5 + 그림판 drawing)
const zip = await JSZip.loadAsync(fs.readFileSync(ROOT + "/ext/media/templates/blank.xlsx"));
const rows = [["", "계열1", "계열2", "계열3"], ["항목 1", 4.3, 2.4, 2], ["항목 2", 2.5, 4.4, 2], ["항목 3", 3.5, 1.8, 3], ["항목 4", 4.5, 2.8, 5]];
const cell = (r, c, v) => typeof v === "number" ? `<c r="${"ABCD"[c]}${r + 1}"><v>${v}</v></c>` : `<c r="${"ABCD"[c]}${r + 1}" t="inlineStr"><is><t>${v}</t></is></c>`;
let sheet = (await zip.file("xl/worksheets/sheet1.xml").async("string")).replace("<sheetData/>", "<sheetData>" + rows.map((row, r) => `<row r="${r + 1}">` + row.map((v, c) => cell(r, c, v)).join("") + "</row>").join("") + "</sheetData>");
sheet = sheet.replace("</worksheet>", '<drawing r:id="rId1"/></worksheet>');
zip.file("xl/worksheets/sheet1.xml", sheet);
zip.file("xl/worksheets/_rels/sheet1.xml.rels", '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/drawing" Target="../drawings/drawing1.xml"/></Relationships>');
let anchors = "", rels = "", ct = await zip.file("[Content_Types].xml").async("string");
Object.entries(xmls).forEach(([id, xml], i) => {
  // 참조를 시트로 연결
  const n = i + 1, col = (i % 2) * 8 + 5, row = Math.floor(i / 2) * 15;
  zip.file(`xl/charts/chart${n}.xml`, xml.replace(/<c:strLit>/, "<c:strLit>"));
  anchors += `<xdr:twoCellAnchor><xdr:from><xdr:col>${col}</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>${row}</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:from><xdr:to><xdr:col>${col + 7}</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>${row + 14}</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:to><xdr:graphicFrame macro=""><xdr:nvGraphicFramePr><xdr:cNvPr id="${n + 1}" name="차트 ${n}"/><xdr:cNvGraphicFramePr/></xdr:nvGraphicFramePr><xdr:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/></xdr:xfrm><a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/chart"><c:chart xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" r:id="rId${n}"/></a:graphicData></a:graphic></xdr:graphicFrame><xdr:clientData/></xdr:twoCellAnchor>`;
  rels += `<Relationship Id="rId${n}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/chart" Target="../charts/chart${n}.xml"/>`;
  ct = ct.replace("</Types>", `<Override PartName="/xl/charts/chart${n}.xml" ContentType="application/vnd.openxmlformats-officedocument.drawingml.chart+xml"/></Types>`);
});
zip.file("xl/drawings/drawing1.xml", `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><xdr:wsDr xmlns:xdr="http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">${anchors}</xdr:wsDr>`);
zip.file("xl/drawings/_rels/drawing1.xml.rels", `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">${rels}</Relationships>`);
ct = ct.replace("</Types>", '<Override PartName="/xl/drawings/drawing1.xml" ContentType="application/vnd.openxmlformats-officedocument.drawing+xml"/></Types>');
zip.file("[Content_Types].xml", ct);
// 시료 test/samples/charts.xlsx 는 test/gen/make-samples.cjs 가 만든다 — 여기서는 test/out 에만 쓴다
fs.writeFileSync(ROOT + "/test/out/charts.xlsx", await zip.generateAsync({ type: "nodebuffer" }));
execSync(`cd ${ROOT}/test/out && rm -rf lo && mkdir lo && soffice --headless --convert-to pdf --outdir lo charts.xlsx >/dev/null 2>&1 && pdftoppm -png -r 45 lo/charts.pdf lo/charts`);
console.log(fs.readdirSync(ROOT + "/test/out/lo"));
