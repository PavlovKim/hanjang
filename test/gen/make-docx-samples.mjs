// Word(docx) 시험 견본을 처음부터 만든다: node test/gen/make-docx-samples.mjs
//   samples/t.docx     — 지어낸 「솔숲 도서관 운영 보고서」(Letter 약 5쪽 · 표 8개 · 글머리/번호 목록 · 그림 1개 · 꼬리말 · 각주/미주 구분선)
//   samples/chart.docx — 차트 하나(막대형, 데이터는 c:numLit)
//   그 뒤 t.docx 에서 파생하는 견본(math·notes·spell)도 다시 만든다. big200.docx 는 docx-big 시험이 그때그때 만든다(make-big.mjs).
// 모든 글·숫자·그림은 이 파일에서 지어낸 것이다(실제 기관·사람·회사와 관계없음).
import JSZip from "../../build/node_modules/jszip/lib/index.js";
import fs from "node:fs"; import zlib from "node:zlib"; import { execFileSync } from "node:child_process";
import { fileURLToPath } from "node:url";

const S = (f) => new URL("../samples/" + f, import.meta.url);
fs.mkdirSync(new URL("../samples/", import.meta.url), { recursive: true });

// ───────── 공통 ─────────
const NS = {
  w: "http://schemas.openxmlformats.org/wordprocessingml/2006/main",
  r: "http://schemas.openxmlformats.org/officeDocument/2006/relationships",
  wp: "http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing",
  a: "http://schemas.openxmlformats.org/drawingml/2006/main",
  pic: "http://schemas.openxmlformats.org/drawingml/2006/picture",
  m: "http://schemas.openxmlformats.org/officeDocument/2006/math",
  mc: "http://schemas.openxmlformats.org/markup-compatibility/2006",
  w14: "http://schemas.microsoft.com/office/word/2010/wordml",
  wp14: "http://schemas.microsoft.com/office/word/2010/wordprocessingDrawing",
};
const XMLH = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>';
const RT = (t) => "http://schemas.openxmlformats.org/officeDocument/2006/relationships/" + t;
const CT = (t) => "application/vnd.openxmlformats-officedocument." + t;
const esc = (s) => String(s).replace(/&/g, "&amp;").replace(/</g, "&lt;").replace(/>/g, "&gt;").replace(/"/g, "&quot;");
const xmlns = (...ks) => ks.map((k) => ` xmlns:${k}="${NS[k]}"`).join("");

// 글자 서식(rPr 자식 순서는 ECMA-376 대로)
function rPr(o = {}) {
  let s = "";
  if (o.en) s += '<w:rFonts w:ascii="Calibri" w:hAnsi="Calibri"/>';
  if (o.b) s += "<w:b/><w:bCs/>";
  if (o.i) s += "<w:i/><w:iCs/>";
  if (o.color) s += `<w:color w:val="${o.color}"/>`;
  if (o.sz) s += `<w:sz w:val="${o.sz}"/><w:szCs w:val="${o.sz}"/>`;
  if (o.u) s += '<w:u w:val="single"/>';
  if (o.en) s += '<w:lang w:val="en-US"/>';
  return s ? `<w:rPr>${s}</w:rPr>` : "";
}
const run = (t, o) => `<w:r>${rPr(o)}<w:t xml:space="preserve">${esc(t)}</w:t></w:r>`;
// 문단: 글은 문자열 또는 [글, 서식] 조각 배열. 영어로 시작하는 조각은 en 서식(rFonts+lang)을 붙인다.
function para(content, o = {}) {
  let pp = "";
  if (o.style) pp += `<w:pStyle w:val="${o.style}"/>`;
  if (o.keepNext) pp += "<w:keepNext/>";
  if (o.num) pp += `<w:numPr><w:ilvl w:val="${o.lvl || 0}"/><w:numId w:val="${o.num}"/></w:numPr>`;
  if (o.spacing) pp += o.spacing;
  if (o.jc) pp += `<w:jc w:val="${o.jc}"/>`;
  const parts = typeof content === "string" ? [[content]] : content;
  const runs = parts.map((x) => (typeof x === "string" ? x.startsWith("<") ? x : run(x, /^[A-Za-z]/.test(x) ? { en: 1 } : undefined) : run(x[0], x[1] ?? (/^[A-Za-z]/.test(x[0]) ? { en: 1 } : undefined)))).join("");
  return `<w:p>${pp ? `<w:pPr>${pp}</w:pPr>` : ""}${runs}</w:p>`;
}

// 표: rows = [[칸, …], …], 칸은 문자열 또는 { t, span, vm: "restart"|"continue", b }
function table(widths, rows, { header = true, total = false } = {}) {
  const B = (n) => `<w:${n} w:val="single" w:sz="4" w:space="0" w:color="A6A6A6"/>`;
  let x = `<w:tbl><w:tblPr><w:tblW w:w="5000" w:type="pct"/><w:tblBorders>${["top", "left", "bottom", "right", "insideH", "insideV"].map(B).join("")}</w:tblBorders><w:tblLayout w:type="fixed"/><w:tblCellMar><w:left w:w="100" w:type="dxa"/><w:right w:w="100" w:type="dxa"/></w:tblCellMar><w:tblLook w:val="04A0" w:firstRow="1" w:lastRow="0" w:firstColumn="1" w:lastColumn="0" w:noHBand="0" w:noVBand="1"/></w:tblPr>`;
  x += `<w:tblGrid>${widths.map((w) => `<w:gridCol w:w="${w}"/>`).join("")}</w:tblGrid>`;
  rows.forEach((row, ri) => {
    const head = header && ri === 0, last = total && ri === rows.length - 1;
    x += `<w:tr>${head ? "<w:trPr><w:tblHeader/></w:trPr>" : ""}`;
    let col = 0;
    for (const c0 of row) {
      const c = typeof c0 === "string" ? { t: c0 } : c0, span = c.span || 1;
      const w = widths.slice(col, col + span).reduce((a, b) => a + b, 0); col += span;
      let tcPr = `<w:tcW w:w="${w}" w:type="dxa"/>`;
      if (span > 1) tcPr += `<w:gridSpan w:val="${span}"/>`;
      if (c.vm) tcPr += c.vm === "restart" ? '<w:vMerge w:val="restart"/>' : "<w:vMerge/>";
      if (head) tcPr += '<w:shd w:val="clear" w:color="auto" w:fill="DCE6F0"/>';
      else if (last) tcPr += '<w:shd w:val="clear" w:color="auto" w:fill="F2F2F2"/>';
      tcPr += '<w:vAlign w:val="center"/>';
      const num = /^[\d,.%–:— -]+$/.test(c.t || "") && ri > 0;
      x += `<w:tc><w:tcPr>${tcPr}</w:tcPr>${para([[c.t || "", { b: head || last || c.b, en: /^[A-Za-z]/.test(c.t || "") }]], { spacing: '<w:spacing w:before="40" w:after="40" w:line="240" w:lineRule="auto"/>', jc: head ? "center" : num ? "right" : undefined })}</w:tc>`;
    }
    x += "</w:tr>";
  });
  return x + "</w:tbl>";
}

// PNG 그리기(RGB, 필터 0) — 외부 라이브러리 없이
function png(w, h, px) {
  const raw = Buffer.alloc((w * 3 + 1) * h);
  for (let y = 0; y < h; y++) { raw[y * (w * 3 + 1)] = 0; for (let x = 0; x < w; x++) { const [r, g, b] = px(x, y); const o = y * (w * 3 + 1) + 1 + x * 3; raw[o] = r; raw[o + 1] = g; raw[o + 2] = b; } }
  const crcT = Array.from({ length: 256 }, (_, n) => { let c = n; for (let k = 0; k < 8; k++) c = c & 1 ? 0xedb88320 ^ (c >>> 1) : c >>> 1; return c >>> 0; });
  const crc = (b) => { let c = 0xffffffff; for (const v of b) c = crcT[(c ^ v) & 255] ^ (c >>> 8); return (c ^ 0xffffffff) >>> 0; };
  const chunk = (type, data) => { const len = Buffer.alloc(4); len.writeUInt32BE(data.length); const td = Buffer.concat([Buffer.from(type), data]); const c = Buffer.alloc(4); c.writeUInt32BE(crc(td)); return Buffer.concat([len, td, c]); };
  const ihdr = Buffer.alloc(13); ihdr.writeUInt32BE(w, 0); ihdr.writeUInt32BE(h, 4); ihdr[8] = 8; ihdr[9] = 2;
  return Buffer.concat([Buffer.from([137, 80, 78, 71, 13, 10, 26, 10]), chunk("IHDR", ihdr), chunk("IDAT", zlib.deflateSync(raw)), chunk("IEND", Buffer.alloc(0))]);
}
// 서가 개념도: 선반 세 줄에 높이·색이 다른 책등
function shelfPicture() {
  const W = 480, H = 200, hex = (h) => [parseInt(h.slice(0, 2), 16), parseInt(h.slice(2, 4), 16), parseInt(h.slice(4, 6), 16)];
  const cols = ["4472C4", "ED7D31", "70AD47", "FFC000", "5B9BD5", "A5A5A5", "9E480E", "264478"].map(hex);
  const books = [];
  for (let s = 0; s < 3; s++) { let x = 24 + s * 6; let k = s * 3; while (x < W - 40) { const bw = 10 + ((k * 7) % 9), bh = 34 + ((k * 13) % 18); books.push({ x, y1: 58 + s * 62 - bh, y2: 58 + s * 62, w: bw, c: cols[k % cols.length] }); x += bw + 2 + (k % 5 === 0 ? 10 : 0); k++; } }
  return png(W, H, (x, y) => {
    if (x < 8 || x >= W - 8) return [140, 98, 57];
    for (let s = 0; s < 3; s++) if (y >= 58 + s * 62 && y < 64 + s * 62) return [140, 98, 57];
    for (const b of books) if (x >= b.x && x < b.x + b.w && y >= b.y1 && y < b.y2) return (x === b.x || y === b.y1) ? b.c.map((v) => v * 0.7 | 0) : b.c;
    return [246, 242, 234];
  });
}
const inlinePic = (rid, id, cx, cy, name, descr) => `<w:r><w:drawing><wp:inline distT="0" distB="0" distL="0" distR="0"><wp:extent cx="${cx}" cy="${cy}"/><wp:effectExtent l="0" t="0" r="0" b="0"/><wp:docPr id="${id}" name="${esc(name)}" descr="${esc(descr)}"/><wp:cNvGraphicFramePr><a:graphicFrameLocks${xmlns("a")} noChangeAspect="1"/></wp:cNvGraphicFramePr><a:graphic${xmlns("a")}><a:graphicData uri="${NS.pic}"><pic:pic${xmlns("pic")}><pic:nvPicPr><pic:cNvPr id="${id}" name="${esc(name)}.png"/><pic:cNvPicPr/></pic:nvPicPr><pic:blipFill><a:blip r:embed="${rid}"/><a:stretch><a:fillRect/></a:stretch></pic:blipFill><pic:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="${cx}" cy="${cy}"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></pic:spPr></pic:pic></a:graphicData></a:graphic></wp:inline></w:drawing></w:r>`;

const core = (title) => `${XMLH}<cp:coreProperties xmlns:cp="http://schemas.openxmlformats.org/package/2006/metadata/core-properties" xmlns:dc="http://purl.org/dc/elements/1.1/" xmlns:dcterms="http://purl.org/dc/terms/" xmlns:xsi="http://www.w3.org/2001/XMLSchema-instance"><dc:title>${esc(title)}</dc:title><dc:creator>Hanjang sample</dc:creator><dcterms:created xsi:type="dcterms:W3CDTF">2026-09-07T00:00:00Z</dcterms:created><dcterms:modified xsi:type="dcterms:W3CDTF">2026-09-07T00:00:00Z</dcterms:modified></cp:coreProperties>`;
const app = `${XMLH}<Properties xmlns="http://schemas.openxmlformats.org/officeDocument/2006/extended-properties"><Application>Hanjang sample generator</Application></Properties>`;
const rootRels = `${XMLH}<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="${RT("officeDocument")}" Target="word/document.xml"/><Relationship Id="rId2" Type="http://schemas.openxmlformats.org/package/2006/relationships/metadata/core-properties" Target="docProps/core.xml"/><Relationship Id="rId3" Type="${RT("extended-properties")}" Target="docProps/app.xml"/></Relationships>`;
const rels = (list) => `${XMLH}<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">${list.map(([id, t, tg]) => `<Relationship Id="${id}" Type="${RT(t)}" Target="${tg}"/>`).join("")}</Relationships>`;
const types = (defaults, overrides) => `${XMLH}<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/>${defaults.map(([e, c]) => `<Default Extension="${e}" ContentType="${c}"/>`).join("")}${overrides.map(([p, c]) => `<Override PartName="${p}" ContentType="${c}"/>`).join("")}<Override PartName="/docProps/core.xml" ContentType="application/vnd.openxmlformats-package.core-properties+xml"/><Override PartName="/docProps/app.xml" ContentType="${CT("extended-properties+xml")}"/></Types>`;
const settings = (notes) => `${XMLH}<w:settings${xmlns("w", "r", "m")}><w:zoom w:percent="100"/><w:defaultTabStop w:val="800"/><w:characterSpacingControl w:val="doNotCompress"/>${notes ? '<w:footnotePr><w:footnote w:id="-1"/><w:footnote w:id="0"/></w:footnotePr><w:endnotePr><w:endnote w:id="-1"/><w:endnote w:id="0"/></w:endnotePr>' : ""}<w:compat><w:compatSetting w:name="compatibilityMode" w:uri="http://schemas.microsoft.com/office/word" w:val="15"/></w:compat><m:mathPr><m:mathFont m:val="Cambria Math"/></m:mathPr><w:themeFontLang w:val="en-US" w:eastAsia="ko-KR"/><w:decimalSymbol w:val="."/><w:listSeparator w:val=","/></w:settings>`;

// 스타일: 한국어 Word 처럼 스타일 ID 가 a(표준)·1(제목 1)… — 본문 장 제목은 제목 스타일이 아닌 사용자 스타일(SectionHead)
const styles = `${XMLH}<w:styles${xmlns("w", "r")}><w:docDefaults><w:rPrDefault><w:rPr><w:rFonts w:ascii="Calibri" w:eastAsia="맑은 고딕" w:hAnsi="Calibri" w:cs="Times New Roman"/><w:kern w:val="2"/><w:sz w:val="22"/><w:szCs w:val="22"/><w:lang w:val="en-US" w:eastAsia="ko-KR" w:bidi="ar-SA"/></w:rPr></w:rPrDefault><w:pPrDefault><w:pPr><w:spacing w:after="160" w:line="259" w:lineRule="auto"/></w:pPr></w:pPrDefault></w:docDefaults>`
  + '<w:style w:type="paragraph" w:default="1" w:styleId="a"><w:name w:val="Normal"/><w:qFormat/><w:pPr><w:widowControl w:val="0"/><w:wordWrap w:val="0"/><w:jc w:val="both"/></w:pPr></w:style>'
  + '<w:style w:type="paragraph" w:styleId="1"><w:name w:val="heading 1"/><w:basedOn w:val="a"/><w:next w:val="a"/><w:uiPriority w:val="9"/><w:qFormat/><w:pPr><w:keepNext/><w:spacing w:before="240" w:after="120"/><w:outlineLvl w:val="0"/></w:pPr><w:rPr><w:b/><w:color w:val="1F3864"/><w:sz w:val="32"/><w:szCs w:val="32"/></w:rPr></w:style>'
  + '<w:style w:type="paragraph" w:styleId="2"><w:name w:val="heading 2"/><w:basedOn w:val="a"/><w:next w:val="a"/><w:uiPriority w:val="9"/><w:unhideWhenUsed/><w:qFormat/><w:pPr><w:keepNext/><w:spacing w:before="200" w:after="80"/><w:outlineLvl w:val="1"/></w:pPr><w:rPr><w:b/><w:sz w:val="26"/><w:szCs w:val="26"/></w:rPr></w:style>'
  + '<w:style w:type="character" w:default="1" w:styleId="a0"><w:name w:val="Default Paragraph Font"/><w:uiPriority w:val="1"/><w:semiHidden/><w:unhideWhenUsed/></w:style>'
  + '<w:style w:type="table" w:default="1" w:styleId="a1"><w:name w:val="Normal Table"/><w:uiPriority w:val="99"/><w:semiHidden/><w:unhideWhenUsed/><w:tblPr><w:tblInd w:w="0" w:type="dxa"/><w:tblCellMar><w:top w:w="0" w:type="dxa"/><w:left w:w="108" w:type="dxa"/><w:bottom w:w="0" w:type="dxa"/><w:right w:w="108" w:type="dxa"/></w:tblCellMar></w:tblPr></w:style>'
  + '<w:style w:type="numbering" w:default="1" w:styleId="a2"><w:name w:val="No List"/><w:uiPriority w:val="99"/><w:semiHidden/><w:unhideWhenUsed/></w:style>'
  + '<w:style w:type="paragraph" w:customStyle="1" w:styleId="ReportTitle"><w:name w:val="Report Title"/><w:basedOn w:val="a"/><w:next w:val="a"/><w:qFormat/><w:pPr><w:spacing w:before="240" w:after="120"/><w:jc w:val="center"/></w:pPr><w:rPr><w:b/><w:color w:val="1F3864"/><w:sz w:val="44"/><w:szCs w:val="44"/></w:rPr></w:style>'
  + '<w:style w:type="paragraph" w:customStyle="1" w:styleId="ReportSubtitle"><w:name w:val="Report Subtitle"/><w:basedOn w:val="a"/><w:next w:val="a"/><w:pPr><w:spacing w:after="60"/><w:jc w:val="center"/></w:pPr><w:rPr><w:color w:val="595959"/><w:sz w:val="24"/><w:szCs w:val="24"/></w:rPr></w:style>'
  + '<w:style w:type="paragraph" w:customStyle="1" w:styleId="Lead"><w:name w:val="Lead"/><w:basedOn w:val="a"/><w:pPr><w:pBdr><w:left w:val="single" w:sz="18" w:space="8" w:color="8EAADB"/></w:pBdr><w:spacing w:before="120" w:after="240"/><w:ind w:left="240"/></w:pPr><w:rPr><w:i/><w:color w:val="404040"/></w:rPr></w:style>'
  + '<w:style w:type="paragraph" w:customStyle="1" w:styleId="SectionHead"><w:name w:val="Section Head"/><w:basedOn w:val="a"/><w:next w:val="a"/><w:qFormat/><w:pPr><w:keepNext/><w:pBdr><w:bottom w:val="single" w:sz="6" w:space="2" w:color="2F5496"/></w:pBdr><w:spacing w:before="360" w:after="120"/><w:jc w:val="left"/></w:pPr><w:rPr><w:b/><w:color w:val="2F5496"/><w:sz w:val="28"/><w:szCs w:val="28"/></w:rPr></w:style>'
  + '<w:style w:type="paragraph" w:customStyle="1" w:styleId="SubHead"><w:name w:val="Sub Head"/><w:basedOn w:val="a"/><w:next w:val="a"/><w:pPr><w:keepNext/><w:spacing w:before="200" w:after="80"/><w:jc w:val="left"/></w:pPr><w:rPr><w:b/><w:sz w:val="24"/><w:szCs w:val="24"/></w:rPr></w:style>'
  + '<w:style w:type="paragraph" w:styleId="a3"><w:name w:val="List Paragraph"/><w:basedOn w:val="a"/><w:uiPriority w:val="34"/><w:qFormat/><w:pPr><w:spacing w:after="60"/><w:ind w:left="800"/></w:pPr></w:style>'
  + '<w:style w:type="paragraph" w:styleId="a4"><w:name w:val="caption"/><w:basedOn w:val="a"/><w:next w:val="a"/><w:uiPriority w:val="35"/><w:unhideWhenUsed/><w:qFormat/><w:pPr><w:jc w:val="center"/></w:pPr><w:rPr><w:color w:val="595959"/><w:sz w:val="18"/><w:szCs w:val="18"/></w:rPr></w:style>'
  + '<w:style w:type="paragraph" w:styleId="a5"><w:name w:val="footer"/><w:basedOn w:val="a"/><w:uiPriority w:val="99"/><w:unhideWhenUsed/><w:pPr><w:tabs><w:tab w:val="center" w:pos="4513"/><w:tab w:val="right" w:pos="9026"/></w:tabs><w:snapToGrid w:val="0"/><w:spacing w:after="0"/><w:jc w:val="center"/></w:pPr><w:rPr><w:color w:val="7F7F7F"/><w:sz w:val="18"/><w:szCs w:val="18"/></w:rPr></w:style>'
  + "</w:styles>";

// 번호 매기기: num 1 = 글머리표, num 2 = 1. 2. 3.
const lvl = (i, fmt, text, ind) => `<w:lvl w:ilvl="${i}"><w:start w:val="1"/><w:numFmt w:val="${fmt}"/><w:lvlText w:val="${text}"/><w:lvlJc w:val="left"/><w:pPr><w:ind w:left="${ind}" w:hanging="400"/></w:pPr></w:lvl>`;
const numbering = `${XMLH}<w:numbering${xmlns("w")}>`
  + `<w:abstractNum w:abstractNumId="0"><w:multiLevelType w:val="hybridMultilevel"/>${lvl(0, "bullet", "•", 800)}${lvl(1, "bullet", "◦", 1200)}${lvl(2, "bullet", "▪", 1600)}</w:abstractNum>`
  + `<w:abstractNum w:abstractNumId="1"><w:multiLevelType w:val="hybridMultilevel"/>${lvl(0, "decimal", "%1.", 800)}${lvl(1, "ganada", "%2.", 1200)}${lvl(2, "lowerRoman", "%3.", 1600)}</w:abstractNum>`
  + '<w:num w:numId="1"><w:abstractNumId w:val="0"/></w:num><w:num w:numId="2"><w:abstractNumId w:val="1"/></w:num></w:numbering>';
const notesXml = (kind) => `${XMLH}<w:${kind}s${xmlns("w", "r")}><w:${kind} w:type="separator" w:id="-1"><w:p><w:pPr><w:spacing w:after="0" w:line="240" w:lineRule="auto"/></w:pPr><w:r><w:separator/></w:r></w:p></w:${kind}><w:${kind} w:type="continuationSeparator" w:id="0"><w:p><w:pPr><w:spacing w:after="0" w:line="240" w:lineRule="auto"/></w:pPr><w:r><w:continuationSeparator/></w:r></w:p></w:${kind}></w:${kind}s>`;
const footer = `${XMLH}<w:ftr${xmlns("w", "r")}><w:p><w:pPr><w:pStyle w:val="a5"/></w:pPr><w:r><w:t xml:space="preserve">한장 견본 문서 · 솔숲 도서관</w:t></w:r></w:p></w:ftr>`;

// ───────── t.docx 본문 ─────────
const B = (t) => [t, { b: 1 }];
const bullet = (c) => para(c, { style: "a3", num: 1 });
const numbered = (c) => para(c, { style: "a3", num: 2 });
const sec = (t) => para(t, { style: "SectionHead" });
const sub = (t) => para(t, { style: "SubHead" });
const W4 = [2700, 2500, 2400, 2486], W3 = [3400, 3300, 3386];
const body = [
  para("솔숲 도서관 운영 보고서", { style: "ReportTitle" }),
  para([["한장 견본 문서 · "], ["Hanjang Sample Document", { en: 1, color: "595959", sz: 24 }]], { style: "ReportSubtitle" }),
  para("작성일 2026-09-07", { style: "ReportSubtitle" }),
  para([["이 문서는 문서 편집기를 시험하려고 지어낸 견본이다. 도서관 이름, 사람, 숫자는 모두 가상이며 실제와 관계가 없다. "], ["This is a fictional sample document made for testing; every name and number in it is invented.", { en: 1, i: 1 }]], { style: "Lead" }),
  table(W3, [["항목", "내용", "비고"], ["문서 종류", "분기 운영 보고서", "견본"], ["대상 기간", "2026년 3분기", "7월–9월"], ["작성", "견본 편집부", "가상 부서"], ["공개 범위", "누구나", "자유 이용"]]),
  sec("1. 대출 흐름"),
  para("솔숲 도서관의 하루는 반납함을 비우는 일로 시작한다. 밤사이 들어온 책은 사서가 상태를 살핀 뒤 서가로 돌려보내고, 예약이 걸린 책은 예약 선반으로 옮긴다. 찢어지거나 젖은 책은 따로 모아 수선 상자에 넣는다."),
  para("세 서비스는 서로 다른 시간에 열린다."),
  para("종합 자료실은 아침 9시, 어린이 자료실은 오전 10시, 디지털 열람실은 정오에 문을 연다. 이용자는 회원증 하나로 세 곳을 모두 쓸 수 있으며, 닫는 시각은 자료실마다 다르다."),
  sub("1.1 대출과 반납"),
  bullet("검색과 대출은 안내 데스크 옆 무인 단말에서 한다."),
  bullet("반납은 24시간 반납함이나 안내 데스크에서 받는다."),
  bullet([["연체된 책이 있으면 "], B("새로 빌릴 수 없다"), ["."]]),
  para([["Loans can be renewed online once, as long as nobody else has reserved the item. Overdue items block new loans until they are returned.", { en: 1 }]]),
  table(W4, [["서비스", "평일", "주말", "비고"], ["종합 자료실", "09:00–21:00", "09:00–18:00", "월요일 휴관"], ["어린이 자료실", "10:00–18:00", "10:00–17:00", "방학 중 연장"], ["디지털 열람실", "12:00–21:00", "12:00–18:00", "좌석 예약제"]]),
  sub("1.2 회원별 대출 규칙"),
  para("회원은 일반, 어린이, 가족 회원 세 가지로 나뉜다. 가족 회원은 한 회원증에 가족 네 명까지 묶어 쓰며, 빌린 책은 가족 누구나 반납할 수 있다."),
  table(W4, [["회원 종류", "대출 권수", "대출 기간", "연장"], ["일반", "7권", "14일", "1회"], ["어린이", "5권", "14일", "1회"], ["가족 회원", "20권", "21일", "2회"]]),
  para("무인 단말로 빌리는 순서는 다음과 같다."),
  numbered("회원증을 단말에 댄다."),
  numbered("빌릴 책을 받침대에 올린다."),
  numbered("화면에서 권수와 반납일을 확인하고 영수증을 받는다."),
  para(inlinePic("rIdImg1", 1, 4572000, 1905000, "서가 개념도", "선반 세 줄에 책이 꽂힌 개념도(프로그램으로 그린 그림)"), { jc: "center", spacing: '<w:spacing w:before="120" w:after="60"/>' }),
  para("그림 1. 서가 배치 개념도(프로그램으로 그린 그림)", { style: "a4" }),
  sub("1.3 장비"),
  para("대출용 단말과 검색용 키오스크는 매일 문을 열기 전에 켜서 점검한다. 고장이 나면 안내 데스크에 알리고, 고칠 때까지 해당 장비에 안내문을 붙인다."),
  table(W4, [["장비", "저장 용량", "수량", "비고"], ["전자책 단말 E-7", "3.5GB", "12대", "대출용"], ["검색용 키오스크", "64GB", "4대", "1층 입구"], ["자동 반납기", "—", "1대", "정문 앞"], ["책 소독기", "—", "2대", "층마다 하나"]]),
  para("전자책 단말은 2주 동안 빌릴 수 있고, 반납하면 담긴 책과 읽은 기록을 모두 지운다. 다음 사람이 빌리기 전에 충전과 소독을 마친다."),
  sec("2. 자료 목록"),
  para([["3분기 말 기준 소장 자료는 모두 "], B("48,300점"), ["이다. 새로 들인 자료의 절반 이상이 어린이책과 그림책이었고, 오디오북도 꾸준히 늘었다. 자료 수는 분기마다 같은 방법으로 센다."]]),
  para([["The catalogue is checked twice a year. Items that have not been borrowed for five years are reviewed, and worn copies are replaced when a newer edition exists.", { en: 1 }]]),
  sub("2.1 새로 들인 자료"),
  bullet("그림책 320권 — 계절 그림책 서가에 따로 꽂았다."),
  bullet("과학 잡지 6종 — 정기 구독을 새로 시작했다."),
  bullet("오디오북 140종 — 디지털 열람실 단말에서 들을 수 있다."),
  para("자료를 고를 때는 이용자 희망 도서 신청을 먼저 살핀다. 이번 분기에는 신청 412건 가운데 368건을 들였고, 절판되었거나 이미 있는 책은 들이지 않았다."),
  para("표 1. 분류별 소장 자료(2026년 9월 말)", { style: "a4", keepNext: true, spacing: '<w:spacing w:after="60"/>' }),
  table([2400, 2800, 2400, 2486], [
    ["분류", "세부", "권수", "비율"],
    [{ t: "일반", vm: "restart" }, "문학", "12,400", "25.7%"], [{ vm: "continue" }, "인문·사회", "9,800", "20.3%"], [{ vm: "continue" }, "과학·기술", "6,100", "12.6%"],
    [{ t: "어린이", vm: "restart" }, "그림책", "8,900", "18.4%"], [{ vm: "continue" }, "읽기책", "5,600", "11.6%"],
    ["디지털", "전자책·오디오북", "5,500", "11.4%"], [{ t: "합계", span: 2 }, "48,300", "100%"]], { total: true }),
  sub("2.2 자료 정리"),
  para("서가 정리는 매주 목요일 오후에 한다. 잘못 꽂힌 책을 바로잡고, 너무 빽빽한 칸은 옆 칸으로 나누어 꽂는다. 자주 빌려 가는 책은 눈높이 칸으로 옮겨 찾기 쉽게 한다."),
  para("오래된 자료는 해마다 한 번 상태를 살펴 보존 서고로 옮기거나 폐기한다. 폐기한 책 가운데 아직 읽을 만한 것은 책 바꾸기 장터에 내놓아 이웃이 가져가게 한다. 지역 역사 자료는 폐기하지 않고 모두 보존 서고에 둔다."),
  sec("3. 열람실 운영"),
  para("열람실은 조용한 열람실과 대화 열람실로 나뉜다. 조용한 열람실에서는 자판 소리도 줄여 달라고 안내하고, 대화 열람실에서는 작은 목소리로 모둠 공부를 할 수 있다."),
  table(W4, [["열람실", "좌석", "평균 이용률", "콘센트"], ["조용한 열람실", "60", "72%", "좌석마다"], ["대화 열람실", "40", "55%", "탁자마다"], ["디지털 열람실", "24", "81%", "좌석마다"]]),
  para([["Seat use peaks on weekday evenings and during exam weeks. A simple booking screen near the entrance shows free seats in real time.", { en: 1 }]]),
  para("좌석 예약은 한 번에 세 시간까지 할 수 있고, 30분 넘게 자리를 비우면 예약이 풀린다. 시험 기간에는 예약 길이를 두 시간으로 줄여 더 많은 사람이 쓰게 한다."),
  sub("3.1 이용자 의견"),
  bullet("조용한 열람실의 조명이 더 밝았으면 좋겠다는 의견이 많았다."),
  bullet("디지털 열람실 좌석을 늘려 달라는 요청이 있었다."),
  bullet("대화 열람실의 탁자를 옮길 수 있게 해 달라는 의견이 있었다."),
  para("의견은 분기마다 모아 다음 분기 계획에 반영한다. 조명은 10월 안에 바꾸기로 했고, 좌석과 탁자는 예산을 살펴 정한다."),
  sec("4. 행사 일정"),
  para("4분기에는 어린이와 청소년 행사를 늘린다. 모든 행사는 무료이며, 준비물이 필요한 행사는 신청할 때 따로 안내한다."),
  table([2200, 3300, 2000, 2586], [["날짜", "행사", "대상", "장소"], ["2026-10-03", "그림책 읽어 주기", "어린이", "어린이 자료실"], ["2026-10-17", "동네 사진 전시", "누구나", "1층 로비"], ["2026-11-07", "오디오북 만들기 교실", "청소년", "디지털 열람실"], ["2026-11-21", "겨울 책 바꾸기 장터", "누구나", "앞마당"]]),
  para("행사 참가 신청은 행사 2주 전부터 누리집과 안내 데스크에서 받는다. 자리가 남으면 당일 현장에서도 받는다. 비가 오면 앞마당 행사는 1층 로비로 옮긴다."),
  para([["Most events are free and open to everyone. Workshops for teenagers need a short sign-up form so that the library can prepare enough materials.", { en: 1 }]]),
  para("행사가 끝나면 참가자에게 짧은 설문을 받는다. 지난 분기 설문에서는 행사 시각을 토요일 오전으로 옮겨 달라는 의견이 가장 많았고, 이번 일정은 그 의견을 반영해 짰다."),
  sec("5. 예산"),
  para("3분기 예산은 계획대로 집행했다. 자료 구입비가 가장 많았고, 행사비는 야외 행사 하나가 날씨 때문에 줄어 조금 남았다."),
  table(W4, [["항목", "3분기 예산", "집행액", "집행률"], ["자료 구입", "42,000,000", "39,800,000", "94.8%"], ["장비 유지", "8,500,000", "7,900,000", "92.9%"], ["행사", "6,000,000", "5,100,000", "85.0%"], ["합계", "56,500,000", "52,800,000", "93.5%"]], { total: true }),
  para([["금액 단위는 원이며, 모든 숫자는 견본을 위해 지어낸 값이다. 남은 돈은 "], ["다음 분기 자료 구입", { u: 1 }], ["에 보탠다."]]),
  sec("6. 다음 분기 계획"),
  bullet("금요일 저녁 운영 시간을 한 시간 늘려 본다."),
  bullet("2층 한쪽에 작은 만들기 공간을 연다."),
  bullet("어린이 자료실 서가 높이를 낮춘다."),
  para([["Next quarter the library will test longer evening hours on Fridays and open a small maker space. ", { en: 1 }], ["결과는 다음 보고서에서 다룬다."]]),
  para("만들기 공간에는 재봉틀 두 대, 작은 3D 프린터 한 대, 공구 상자를 둔다. 처음 한 달은 사서가 함께 있는 시각에만 열고, 이용 안내 교육을 받은 사람은 그 뒤 혼자서도 쓸 수 있게 한다."),
  sec("7. 자주 묻는 질문"),
  sub("회원증을 잃어버렸어요."),
  para("안내 데스크에서 신분을 확인한 뒤 새 회원증을 바로 만들어 준다. 잃어버린 회원증은 그 자리에서 쓸 수 없게 막으므로, 다른 사람이 주워도 책을 빌릴 수 없다. 다시 만드는 데 드는 비용은 없다."),
  sub("다른 도서관 책도 빌릴 수 있나요?"),
  para("상호 대차 서비스를 신청하면 이웃 도서관의 책을 솔숲 도서관에서 받을 수 있다. 신청부터 받기까지 보통 사흘에서 닷새가 걸리고, 반납도 솔숲 도서관에 하면 된다."),
  para([["Inter-library loans usually arrive within three to five days. You will get a text message when the book is ready at the front desk.", { en: 1 }]]),
  sub("책을 망가뜨렸어요."),
  para("조금 찢어진 정도라면 반납할 때 알려 주기만 하면 된다. 사서가 수선 상자에 넣어 고친다. 고칠 수 없을 만큼 망가졌다면 같은 책으로 바꾸어 주거나 정해진 값을 내야 한다."),
  sub("주차할 곳이 있나요?"),
  para("도서관 뒤편에 작은 주차장이 있으며, 도서관을 이용하면 두 시간까지 무료다. 자리가 적으므로 가까운 곳에 사는 이용자는 걷거나 자전거를 타고 오기를 권한다. 자전거 거치대는 정문 옆에 있다."),
  sub("단체로 견학할 수 있나요?"),
  para("학교나 동아리 같은 단체는 일주일 전에 신청하면 사서가 도서관 곳곳을 안내한다. 한 번에 서른 명까지 받으며, 어린이 단체에는 그림책 읽어 주기를 덧붙일 수 있다."),
  sub("반납일을 잊어버렸어요."),
  para("누리집의 내 서재 화면이나 무인 단말에서 회원증을 대면 빌린 책과 반납일을 볼 수 있다. 반납일 사흘 전에는 문자로 알림을 보내며, 알림을 받지 않으려면 안내 데스크에서 설정을 바꾸면 된다."),
  sub("기증을 받나요?"),
  para("깨끗한 상태의 책은 기증을 받는다. 다만 출판한 지 오래되어 정보가 낡은 책, 이미 여러 권 있는 책, 낙서가 많은 책은 받지 않거나 책 바꾸기 장터로 보낸다. 기증한 책이 서가에 꽂히기까지는 한 달쯤 걸린다."),
  para("이 밖에 궁금한 점은 안내 데스크나 누리집 묻고 답하기 게시판에 남기면 사흘 안에 답한다. 자주 들어오는 질문은 다음 보고서에 덧붙인다."),
  para([["Group tours are available on weekday mornings. Please book at least one week ahead and tell us the age of the visitors so that we can prepare a suitable programme.", { en: 1 }]]),
  para("— 끝 —", { jc: "center", spacing: '<w:spacing w:before="240"/>' }),
].join("");
const sectPr = '<w:sectPr><w:footerReference w:type="default" r:id="rIdFtr1"/><w:pgSz w:w="12240" w:h="15840"/><w:pgMar w:top="1020" w:right="1077" w:bottom="1020" w:left="1077" w:header="720" w:footer="720" w:gutter="0"/><w:cols w:space="720"/><w:docGrid w:linePitch="360"/></w:sectPr>';
const documentXml = `${XMLH}<w:document${xmlns("w", "r", "wp", "a", "pic", "m", "mc", "w14", "wp14")} mc:Ignorable="w14 wp14"><w:body>${body}${sectPr}</w:body></w:document>`;

async function writeZip(file, parts) {
  const z = new JSZip();
  for (const [n, v] of Object.entries(parts)) z.file(n, v);
  const buf = await z.generateAsync({ type: "nodebuffer", compression: "DEFLATE" });
  fs.writeFileSync(S(file), buf); console.log(`samples/${file} ${(buf.length / 1024).toFixed(1)}KB`);
}

await writeZip("t.docx", {
  "[Content_Types].xml": types([["png", "image/png"]], [["/word/document.xml", CT("wordprocessingml.document.main+xml")], ["/word/styles.xml", CT("wordprocessingml.styles+xml")], ["/word/settings.xml", CT("wordprocessingml.settings+xml")], ["/word/numbering.xml", CT("wordprocessingml.numbering+xml")], ["/word/footnotes.xml", CT("wordprocessingml.footnotes+xml")], ["/word/endnotes.xml", CT("wordprocessingml.endnotes+xml")], ["/word/footer1.xml", CT("wordprocessingml.footer+xml")]]),
  "_rels/.rels": rootRels,
  "docProps/core.xml": core("솔숲 도서관 운영 보고서(견본)"), "docProps/app.xml": app,
  "word/document.xml": documentXml,
  "word/_rels/document.xml.rels": rels([["rId1", "styles", "styles.xml"], ["rId2", "settings", "settings.xml"], ["rId3", "numbering", "numbering.xml"], ["rId4", "footnotes", "footnotes.xml"], ["rId5", "endnotes", "endnotes.xml"], ["rIdFtr1", "footer", "footer1.xml"], ["rIdImg1", "image", "media/image1.png"]]),
  "word/styles.xml": styles, "word/settings.xml": settings(true), "word/numbering.xml": numbering,
  "word/footnotes.xml": notesXml("footnote"), "word/endnotes.xml": notesXml("endnote"), "word/footer1.xml": footer,
  "word/media/image1.png": shelfPicture(),
});

// ───────── chart.docx ─────────
const cats = ["1분기", "2분기", "3분기", "4분기"];
const ser = (i, name, color, vals) => `<c:ser><c:idx val="${i}"/><c:order val="${i}"/><c:tx><c:v>${name}</c:v></c:tx><c:spPr><a:solidFill><a:srgbClr val="${color}"/></a:solidFill><a:ln><a:noFill/></a:ln></c:spPr><c:invertIfNegative val="0"/><c:cat><c:strLit><c:ptCount val="${cats.length}"/>${cats.map((c, k) => `<c:pt idx="${k}"><c:v>${c}</c:v></c:pt>`).join("")}</c:strLit></c:cat><c:val><c:numLit><c:formatCode>General</c:formatCode><c:ptCount val="${vals.length}"/>${vals.map((v, k) => `<c:pt idx="${k}"><c:v>${v}</c:v></c:pt>`).join("")}</c:numLit></c:val></c:ser>`;
const txPr = '<c:txPr><a:bodyPr/><a:lstStyle/><a:p><a:pPr><a:defRPr sz="900"><a:solidFill><a:srgbClr val="595959"/></a:solidFill></a:defRPr></a:pPr><a:endParaRPr lang="ko-KR"/></a:p></c:txPr>';
const grid = '<c:spPr><a:ln w="9525"><a:solidFill><a:srgbClr val="D9D9D9"/></a:solidFill></a:ln></c:spPr>';
const chartXml = `${XMLH}<c:chartSpace xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart"${xmlns("a", "r")}><c:date1904 val="0"/><c:lang val="ko-KR"/><c:roundedCorners val="0"/><c:chart><c:title><c:tx><c:rich><a:bodyPr/><a:lstStyle/><a:p><a:pPr><a:defRPr sz="1400" b="0"/></a:pPr><a:r><a:rPr lang="ko-KR" sz="1400" b="0"/><a:t>분기별 대출 권수(천 권)</a:t></a:r></a:p></c:rich></c:tx><c:overlay val="0"/></c:title><c:autoTitleDeleted val="0"/><c:plotArea><c:layout/><c:barChart><c:barDir val="col"/><c:grouping val="clustered"/><c:varyColors val="0"/>`
  + ser(0, "종합 자료실", "4472C4", [3.2, 2.8, 4.1, 3.6]) + ser(1, "어린이 자료실", "ED7D31", [1.9, 2.4, 3.0, 2.2]) + ser(2, "디지털 열람실", "A5A5A5", [0.8, 1.1, 1.5, 1.7])
  + `<c:gapWidth val="150"/><c:axId val="111111111"/><c:axId val="222222222"/></c:barChart><c:catAx><c:axId val="111111111"/><c:scaling><c:orientation val="minMax"/></c:scaling><c:delete val="0"/><c:axPos val="b"/><c:numFmt formatCode="General" sourceLinked="1"/><c:majorTickMark val="none"/><c:minorTickMark val="none"/><c:tickLblPos val="nextTo"/>${grid}${txPr}<c:crossAx val="222222222"/><c:crosses val="autoZero"/><c:auto val="1"/><c:lblAlgn val="ctr"/><c:lblOffset val="100"/><c:noMultiLvlLbl val="0"/></c:catAx><c:valAx><c:axId val="222222222"/><c:scaling><c:orientation val="minMax"/></c:scaling><c:delete val="0"/><c:axPos val="l"/><c:majorGridlines>${grid}</c:majorGridlines><c:numFmt formatCode="General" sourceLinked="1"/><c:majorTickMark val="none"/><c:minorTickMark val="none"/><c:tickLblPos val="nextTo"/><c:spPr><a:ln><a:noFill/></a:ln></c:spPr>${txPr}<c:crossAx val="111111111"/><c:crosses val="autoZero"/><c:crossBetween val="between"/></c:valAx><c:spPr><a:noFill/><a:ln><a:noFill/></a:ln></c:spPr></c:plotArea><c:legend><c:legendPos val="b"/><c:overlay val="0"/>${txPr}</c:legend><c:plotVisOnly val="1"/><c:dispBlanksAs val="gap"/></c:chart><c:spPr><a:solidFill><a:srgbClr val="FFFFFF"/></a:solidFill><a:ln w="9525"><a:solidFill><a:srgbClr val="D9D9D9"/></a:solidFill></a:ln></c:spPr></c:chartSpace>`;
const chartDoc = `${XMLH}<w:document${xmlns("w", "r", "wp", "a", "pic", "mc", "w14")} mc:Ignorable="w14"><w:body>${para("차트 위 문단")}<w:p><w:r><w:drawing><wp:inline distT="0" distB="0" distL="0" distR="0"><wp:extent cx="4572000" cy="2743200"/><wp:effectExtent l="0" t="0" r="0" b="0"/><wp:docPr id="1" name="차트 1"/><wp:cNvGraphicFramePr/><a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/chart"><c:chart xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" r:id="rIdC1"/></a:graphicData></a:graphic></wp:inline></w:drawing></w:r></w:p>${para("차트 아래 문단")}<w:sectPr><w:pgSz w:w="11906" w:h="16838"/><w:pgMar w:top="1701" w:right="1440" w:bottom="1440" w:left="1440" w:header="851" w:footer="992" w:gutter="0"/><w:cols w:space="425"/><w:docGrid w:linePitch="360"/></w:sectPr></w:body></w:document>`;
await writeZip("chart.docx", {
  "[Content_Types].xml": types([], [["/word/document.xml", CT("wordprocessingml.document.main+xml")], ["/word/styles.xml", CT("wordprocessingml.styles+xml")], ["/word/settings.xml", CT("wordprocessingml.settings+xml")], ["/word/charts/chart1.xml", CT("drawingml.chart+xml")]]),
  "_rels/.rels": rootRels, "docProps/core.xml": core("차트 견본"), "docProps/app.xml": app,
  "word/document.xml": chartDoc,
  "word/_rels/document.xml.rels": rels([["rId1", "styles", "styles.xml"], ["rId2", "settings", "settings.xml"], ["rIdC1", "chart", "charts/chart1.xml"]]),
  "word/styles.xml": styles, "word/settings.xml": settings(false), "word/charts/chart1.xml": chartXml,
});

// ───────── t.docx 에서 파생하는 견본 ─────────
if (!process.argv.includes("--base-only")) {
  const here = fileURLToPath(new URL(".", import.meta.url));
  for (const g of ["make-math.mjs", "make-notes.mjs", "make-spell.mjs"]) execFileSync(process.execPath, [here + g], { stdio: "inherit" });
  for (const f of ["math.docx", "notes.docx", "spell.docx"]) console.log(`samples/${f} ${(fs.statSync(S(f)).size / 1024).toFixed(1)}KB`);
}
