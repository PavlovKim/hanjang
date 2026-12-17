// 옛 Word(.doc, Word 97–2003) 시험 견본을 만든다: node test/gen/make-doc-samples.mjs
//   samples/t.doc        — samples/t.docx 를 LibreOffice 로 "MS Word 97" 형식으로 바꾼 것
//   samples/doc-rich.doc — 이 파일에서 지어낸 「바람숲 마을 소식지」(표 합치기·목록·그림(png·jpeg·떠 있는 그림)·글상자·
//                          머리말/꼬리말(쪽 번호)·각주·미주·하이퍼링크·가로 쪽·2단 구역) docx 를 만든 뒤 .doc 로 바꾼 것
// LibreOffice(/usr/bin/soffice)는 시험 도구로만 쓴다. 다른 작업과 겹치지 않게 혼자 쓰는 프로필로 돌린다.
// 모든 글·숫자·그림은 지어낸 것이다(실제 기관·사람·회사와 관계없음).
import JSZip from "../../build/node_modules/jszip/lib/index.js";
import fs from "node:fs"; import path from "node:path"; import zlib from "node:zlib"; import os from "node:os";
import { execFileSync } from "node:child_process"; import { fileURLToPath } from "node:url";

const HERE = path.dirname(fileURLToPath(import.meta.url));
const SAMPLES = path.resolve(HERE, "../samples");
let TMP = null; // 만들 때만 임시 폴더를 연다
export const LO_PROFILE = "file:///tmp/claude-1000/lo-doc";

export function soffice(args, cwd) {
  return execFileSync("/usr/bin/soffice", [`-env:UserInstallation=${LO_PROFILE}`, "--headless", "--norestore", ...args], { cwd, stdio: ["ignore", "pipe", "pipe"], timeout: 180000 }).toString();
}

const esc = (s) => String(s).replace(/&/g, "&amp;").replace(/</g, "&lt;").replace(/>/g, "&gt;").replace(/"/g, "&quot;");
const XMLH = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>';
const RT = (t) => "http://schemas.openxmlformats.org/officeDocument/2006/relationships/" + t;
const CT = (t) => "application/vnd.openxmlformats-officedocument.wordprocessingml." + t;
const NSD = 'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture" xmlns:wps="http://schemas.microsoft.com/office/word/2010/wordprocessingShape" xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006"';

// ───────── 그림 ─────────
function png(w, h, px) {
  const raw = Buffer.alloc((w * 3 + 1) * h);
  for (let y = 0; y < h; y++) for (let x = 0; x < w; x++) { const [r, g, b] = px(x, y); const o = y * (w * 3 + 1) + 1 + x * 3; raw[o] = r; raw[o + 1] = g; raw[o + 2] = b; }
  const crcT = Array.from({ length: 256 }, (_, n) => { let c = n; for (let k = 0; k < 8; k++) c = c & 1 ? 0xedb88320 ^ (c >>> 1) : c >>> 1; return c >>> 0; });
  const crc = (b) => { let c = 0xffffffff; for (const v of b) c = crcT[(c ^ v) & 255] ^ (c >>> 8); return (c ^ 0xffffffff) >>> 0; };
  const chunk = (type, data) => { const len = Buffer.alloc(4); len.writeUInt32BE(data.length); const td = Buffer.concat([Buffer.from(type), data]); const c = Buffer.alloc(4); c.writeUInt32BE(crc(td)); return Buffer.concat([len, td, c]); };
  const ihdr = Buffer.alloc(13); ihdr.writeUInt32BE(w, 0); ihdr.writeUInt32BE(h, 4); ihdr[8] = 8; ihdr[9] = 2;
  return Buffer.concat([Buffer.from([137, 80, 78, 71, 13, 10, 26, 10]), chunk("IHDR", ihdr), chunk("IDAT", zlib.deflateSync(raw)), chunk("IEND", Buffer.alloc(0))]);
}
// 언덕과 해(png)
const hillPng = () => png(240, 120, (x, y) => {
  if ((x - 190) ** 2 + (y - 30) ** 2 < 300) return [250, 190, 40];
  if (y > 80 + 18 * Math.sin(x / 30)) return [70, 150, 80];
  return [170, 210, 240];
});
// 줄무늬(jpeg) — 파이썬 PIL 로 jpeg 로 굳힌다(시험 도구)
function stripeJpeg() {
  const p = path.join(TMP, "stripe.png"), q = path.join(TMP, "stripe.jpg");
  fs.writeFileSync(p, png(160, 100, (x, y) => (((x + y) >> 4) & 1 ? [200, 80, 60] : [250, 235, 200])));
  execFileSync("python3", ["-I", "-c", "import sys;from PIL import Image;Image.open(sys.argv[1]).convert('RGB').save(sys.argv[2],quality=85)", p, q]);
  return fs.readFileSync(q);
}
const dotPng = () => png(90, 90, (x, y) => ((x - 45) ** 2 + (y - 45) ** 2 < 1600 ? [90, 70, 160] : [255, 255, 255]));

// ───────── 문단·글 ─────────
function rPr(o = {}) {
  let s = "";
  if (o.font) s += `<w:rFonts w:ascii="${o.font}" w:hAnsi="${o.font}"${o.ea ? ` w:eastAsia="${o.ea}"` : ""}/>`; else if (o.ea) s += `<w:rFonts w:eastAsia="${o.ea}"/>`;
  if (o.b) s += "<w:b/>"; if (o.i) s += "<w:i/>"; if (o.caps) s += "<w:smallCaps/>";
  if (o.strike) s += "<w:strike/>"; if (o.dstrike) s += "<w:dstrike/>";
  if (o.color) s += `<w:color w:val="${o.color}"/>`;
  if (o.sz) s += `<w:sz w:val="${o.sz}"/><w:szCs w:val="${o.sz}"/>`;
  if (o.hl) s += `<w:highlight w:val="${o.hl}"/>`;
  if (o.u) s += `<w:u w:val="${o.u}"/>`;
  if (o.va) s += `<w:vertAlign w:val="${o.va}"/>`;
  if (o.rs) s = `<w:rStyle w:val="${o.rs}"/>` + s;
  return s ? `<w:rPr>${s}</w:rPr>` : "";
}
const R = (t, o) => `<w:r>${rPr(o)}<w:t xml:space="preserve">${esc(t)}</w:t></w:r>`;
function P(content, o = {}) {
  let pp = "";
  if (o.style) pp += `<w:pStyle w:val="${o.style}"/>`;
  if (o.pageBreakBefore) pp += "<w:pageBreakBefore/>";
  if (o.num) pp += `<w:numPr><w:ilvl w:val="${o.lvl || 0}"/><w:numId w:val="${o.num}"/></w:numPr>`;
  if (o.tabs) pp += `<w:tabs>${o.tabs}</w:tabs>`;
  if (o.spacing) pp += `<w:spacing ${o.spacing}/>`;
  if (o.ind) pp += `<w:ind ${o.ind}/>`;
  if (o.jc) pp += `<w:jc w:val="${o.jc}"/>`;
  if (o.sect) pp += o.sect;
  const runs = (Array.isArray(content) ? content : [content]).map((x) => (typeof x === "string" ? (x.startsWith("<") ? x : R(x)) : R(x[0], x[1]))).join("");
  return `<w:p>${pp ? `<w:pPr>${pp}</w:pPr>` : ""}${runs}</w:p>`;
}
const inline = (rid, id, cx, cy, name) => `<w:r><w:drawing><wp:inline distT="0" distB="0" distL="0" distR="0"><wp:extent cx="${cx}" cy="${cy}"/><wp:docPr id="${id}" name="${name}"/><wp:cNvGraphicFramePr><a:graphicFrameLocks noChangeAspect="1"/></wp:cNvGraphicFramePr><a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture"><pic:pic><pic:nvPicPr><pic:cNvPr id="${id}" name="${name}"/><pic:cNvPicPr/></pic:nvPicPr><pic:blipFill><a:blip r:embed="${rid}"/><a:stretch><a:fillRect/></a:stretch></pic:blipFill><pic:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="${cx}" cy="${cy}"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></pic:spPr></pic:pic></a:graphicData></a:graphic></wp:inline></w:drawing></w:r>`;
const anchorPic = (rid, id, cx, cy, x, y) => `<w:r><w:drawing><wp:anchor distT="0" distB="0" distL="114300" distR="114300" simplePos="0" relativeHeight="3" behindDoc="0" locked="0" layoutInCell="1" allowOverlap="1"><wp:simplePos x="0" y="0"/><wp:positionH relativeFrom="column"><wp:posOffset>${x}</wp:posOffset></wp:positionH><wp:positionV relativeFrom="paragraph"><wp:posOffset>${y}</wp:posOffset></wp:positionV><wp:extent cx="${cx}" cy="${cy}"/><wp:effectExtent l="0" t="0" r="0" b="0"/><wp:wrapSquare wrapText="bothSides"/><wp:docPr id="${id}" name="떠 있는 그림"/><wp:cNvGraphicFramePr/><a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture"><pic:pic><pic:nvPicPr><pic:cNvPr id="${id}" name="dot.png"/><pic:cNvPicPr/></pic:nvPicPr><pic:blipFill><a:blip r:embed="${rid}"/><a:stretch><a:fillRect/></a:stretch></pic:blipFill><pic:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="${cx}" cy="${cy}"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></pic:spPr></pic:pic></a:graphicData></a:graphic></wp:anchor></w:drawing></w:r>`;
const textBox = (id, text) => `<w:r><w:drawing><wp:anchor distT="0" distB="0" distL="114300" distR="114300" simplePos="0" relativeHeight="4" behindDoc="0" locked="0" layoutInCell="1" allowOverlap="1"><wp:simplePos x="0" y="0"/><wp:positionH relativeFrom="column"><wp:posOffset>3600000</wp:posOffset></wp:positionH><wp:positionV relativeFrom="paragraph"><wp:posOffset>0</wp:posOffset></wp:positionV><wp:extent cx="1800000" cy="540000"/><wp:effectExtent l="0" t="0" r="0" b="0"/><wp:wrapSquare wrapText="bothSides"/><wp:docPr id="${id}" name="글상자"/><wp:cNvGraphicFramePr/><a:graphic><a:graphicData uri="http://schemas.microsoft.com/office/word/2010/wordprocessingShape"><wps:wsp><wps:cNvSpPr txBox="1"/><wps:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="1800000" cy="540000"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom><a:solidFill><a:srgbClr val="FFF2CC"/></a:solidFill><a:ln w="12700"><a:solidFill><a:srgbClr val="BF9000"/></a:solidFill></a:ln></wps:spPr><wps:txbx><w:txbxContent>${P(text)}</w:txbxContent></wps:txbx><wps:bodyPr rot="0" vert="horz" wrap="square" lIns="91440" tIns="45720" rIns="91440" bIns="45720" anchor="t"/></wps:wsp></a:graphicData></a:graphic></wp:anchor></w:drawing></w:r>`;
const fld = (instr, result) => `<w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText xml:space="preserve"> ${instr} </w:instrText></w:r><w:r><w:fldChar w:fldCharType="separate"/></w:r>${R(result)}<w:r><w:fldChar w:fldCharType="end"/></w:r>`;

function table() {
  const B = (n, c = "7F7F7F") => `<w:${n} w:val="single" w:sz="6" w:space="0" w:color="${c}"/>`;
  const W = [1800, 2400, 2400, 2400];
  const tc = (w, text, o = {}) => `<w:tc><w:tcPr><w:tcW w:w="${w}" w:type="dxa"/>${o.span ? `<w:gridSpan w:val="${o.span}"/>` : ""}${o.vm ? (o.vm === "r" ? '<w:vMerge w:val="restart"/>' : "<w:vMerge/>") : ""}${o.fill ? `<w:shd w:val="clear" w:color="auto" w:fill="${o.fill}"/>` : ""}</w:tcPr>${P(o.b ? [[text, { b: 1 }]] : text, { jc: o.jc })}</w:tc>`;
  let x = `<w:tbl><w:tblPr><w:tblW w:w="9000" w:type="dxa"/><w:tblBorders>${["top", "left", "bottom", "right", "insideH", "insideV"].map((n) => B(n)).join("")}</w:tblBorders><w:tblLayout w:type="fixed"/></w:tblPr><w:tblGrid>${W.map((w) => `<w:gridCol w:w="${w}"/>`).join("")}</w:tblGrid>`;
  x += `<w:tr><w:trPr><w:tblHeader/></w:trPr>${tc(1800, "구역", { fill: "DCE6F0", b: 1, jc: "center" })}${tc(2400, "봄", { fill: "DCE6F0", b: 1, jc: "center" })}${tc(2400, "여름", { fill: "DCE6F0", b: 1, jc: "center" })}${tc(2400, "가을", { fill: "DCE6F0", b: 1, jc: "center" })}</w:tr>`;
  x += `<w:tr>${tc(1800, "윗마을", { vm: "r", fill: "F2F2F2" })}${tc(2400, "꽃길 걷기", {})}${tc(4800, "물놀이와 수확 잔치(합친 칸)", { span: 2, fill: "FFF2CC" })}</w:tr>`;
  x += `<w:tr>${tc(1800, "", { vm: "c", fill: "F2F2F2" })}${tc(2400, "12", { jc: "right" })}${tc(2400, "34", { jc: "right" })}${tc(2400, "56", { jc: "right" })}</w:tr>`;
  x += `<w:tr>${tc(1800, "아랫마을", {})}${tc(2400, "모내기", {})}${tc(2400, "반딧불 관찰", {})}${tc(2400, "단풍 사진전", {})}</w:tr>`;
  return x + "</w:tbl>";
}

const LOREM = ["바람숲 마을은 언덕 세 개와 개울 하나로 둘러싸여 있습니다.", "올해는 마을 회관 지붕을 새로 고치고 작은 도서 코너를 열었습니다.", "주민 모임은 매달 첫째 토요일 오전 열 시에 열립니다.", "어린이 그림 대회에는 마흔두 점이 들어왔습니다.", "가을에는 개울가 산책길에 나무 의자 여섯 개를 놓을 계획입니다."];
const filler = (n) => Array.from({ length: n }, (_, i) => P(LOREM[i % LOREM.length] + " " + LOREM[(i + 2) % LOREM.length])).join("");

const sect1 = '<w:sectPr><w:headerReference w:type="default" r:id="rIdH1"/><w:footerReference w:type="default" r:id="rIdF1"/><w:pgSz w:w="11906" w:h="16838"/><w:pgMar w:top="1440" w:right="1300" w:bottom="1440" w:left="1300" w:header="720" w:footer="720" w:gutter="0"/><w:cols w:space="720"/></w:sectPr>';
const sect2 = '<w:sectPr><w:type w:val="nextPage"/><w:pgSz w:w="16838" w:h="11906" w:orient="landscape"/><w:pgMar w:top="1200" w:right="1440" w:bottom="1200" w:left="1440" w:header="720" w:footer="720" w:gutter="0"/><w:cols w:num="2" w:space="708"/></w:sectPr>';
const sect3 = '<w:sectPr><w:type w:val="nextPage"/><w:pgSz w:w="11906" w:h="16838"/><w:pgMar w:top="1440" w:right="1300" w:bottom="1440" w:left="1300" w:header="720" w:footer="720" w:gutter="0"/><w:cols w:space="720"/></w:sectPr>';

const body = [
  P("바람숲 마을 소식지", { style: "Title" }),
  P("1. 글자 서식", { style: "Heading1" }),
  P(["보통 글, ", ["굵게", { b: 1 }], ", ", ["기울임", { i: 1 }], ", ", ["밑줄", { u: "single" }], ", ", ["두 줄 밑줄", { u: "double" }], ", ", ["취소선", { strike: 1 }], ", ", ["두 줄 취소선", { dstrike: 1 }], ", ", ["빨간 글", { color: "C00000" }], ", ", ["형광 노랑", { hl: "yellow" }], ", H", ["2", { va: "subscript" }], "O, x", ["2", { va: "superscript" }], ", ", ["Small Caps", { caps: 1 }], ", ", ["큰 글 16pt", { sz: 32 }], ", ", ["Times New Roman", { font: "Times New Roman" }], ", ", ["바탕체 한글", { ea: "Batang" }], "."]),
  P("가운데 맞춘 문단입니다.", { jc: "center" }),
  P("오른쪽 맞춘 문단입니다.", { jc: "right" }),
  P("양쪽 맞춤에 왼쪽 들여쓰기 1인치, 내어쓰기 0.25인치, 앞 12pt 뒤 6pt, 줄 간격 1.5줄인 문단입니다. " + LOREM.join(" "), { jc: "both", ind: 'w:left="1440" w:hanging="360"', spacing: 'w:before="240" w:after="120" w:line="360" w:lineRule="auto"' }),
  P("줄 간격 고정 18pt 인 문단입니다. " + LOREM.slice(0, 3).join(" "), { spacing: 'w:line="360" w:lineRule="exact"' }),
  P(["차례 항목\t12"], { tabs: '<w:tab w:val="right" w:leader="dot" w:pos="9000"/>' }),
  P("2. 목록", { style: "Heading1" }),
  P("글머리 첫째", { num: 1 }), P("글머리 둘째", { num: 1 }), P("안쪽 글머리", { num: 1, lvl: 1 }),
  P("번호 첫째", { num: 2 }), P("번호 둘째", { num: 2 }), P("하위 번호", { num: 2, lvl: 1 }), P("번호 셋째", { num: 2 }),
  P("3. 링크·주석", { style: "Heading1" }),
  P(["자세한 내용은 ", `<w:hyperlink r:id="rIdL1">${R("예시 누리집", { rs: "Hyperlink" })}</w:hyperlink>`, "을 보세요. 회관 공사", `<w:r><w:rPr><w:rStyle w:val="FootnoteReference"/></w:rPr><w:footnoteReference w:id="1"/></w:r>`, "는 끝났고 도서 코너", `<w:r><w:rPr><w:rStyle w:val="EndnoteReference"/></w:rPr><w:endnoteReference w:id="1"/></w:r>`, "도 열었습니다."]),
  P("4. 표", { style: "Heading1" }),
  table(),
  P("표 아래 문단."),
  P("5. 그림", { style: "Heading1" }),
  P(["언덕 그림(png): ", inline("rIdI1", 10, 1828800, 914400, "hill.png"), " 줄무늬(jpeg): ", inline("rIdI2", 11, 1219200, 762000, "stripe.jpg")]),
  P([anchorPic("rIdI3", 12, 720000, 720000, 0, 0), textBox(13, "글상자 안의 글"), "떠 있는 그림과 글상자가 이 문단에 붙어 있습니다. " + LOREM.join(" ")]),
  P(LOREM.join(" ")),
  P(["쪽 나눔 앞", '<w:r><w:br w:type="page"/></w:r>', "쪽 나눔 뒤"]),
  P("첫 구역 끝.", { sect: sect1 }),
  P("6. 가로 쪽, 2단", { style: "Heading1" }),
  filler(14),
  P(["단 나눔 앞", '<w:r><w:br w:type="column"/></w:r>', "단 나눔 뒤"]),
  filler(6),
  P("둘째 구역 끝.", { sect: sect2 }),
  P("7. 맺음", { style: "Heading1" }),
  P("셋째 구역은 다시 세로 쪽입니다."),
].join("");

const styles = `${XMLH}<w:styles ${NSD}><w:docDefaults><w:rPrDefault><w:rPr><w:rFonts w:ascii="Liberation Sans" w:hAnsi="Liberation Sans" w:eastAsia="Noto Sans CJK KR" w:cs="Liberation Sans"/><w:sz w:val="21"/><w:szCs w:val="21"/><w:lang w:val="ko-KR" w:eastAsia="ko-KR"/></w:rPr></w:rPrDefault><w:pPrDefault><w:pPr><w:spacing w:after="120" w:line="264" w:lineRule="auto"/></w:pPr></w:pPrDefault></w:docDefaults>`
  + '<w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/></w:style>'
  + '<w:style w:type="paragraph" w:styleId="Title"><w:name w:val="Title"/><w:basedOn w:val="Normal"/><w:pPr><w:jc w:val="center"/><w:spacing w:after="240"/></w:pPr><w:rPr><w:b/><w:color w:val="1F3864"/><w:sz w:val="44"/></w:rPr></w:style>'
  + '<w:style w:type="paragraph" w:styleId="Heading1"><w:name w:val="heading 1"/><w:basedOn w:val="Normal"/><w:next w:val="Normal"/><w:pPr><w:keepNext/><w:spacing w:before="240" w:after="120"/><w:outlineLvl w:val="0"/></w:pPr><w:rPr><w:b/><w:color w:val="2F5496"/><w:sz w:val="30"/></w:rPr></w:style>'
  + '<w:style w:type="paragraph" w:styleId="Header"><w:name w:val="header"/><w:basedOn w:val="Normal"/><w:pPr><w:jc w:val="right"/></w:pPr><w:rPr><w:color w:val="7F7F7F"/><w:sz w:val="18"/></w:rPr></w:style>'
  + '<w:style w:type="paragraph" w:styleId="Footer"><w:name w:val="footer"/><w:basedOn w:val="Normal"/><w:pPr><w:jc w:val="center"/></w:pPr><w:rPr><w:sz w:val="18"/></w:rPr></w:style>'
  + '<w:style w:type="paragraph" w:styleId="FootnoteText"><w:name w:val="footnote text"/><w:basedOn w:val="Normal"/><w:rPr><w:sz w:val="18"/></w:rPr></w:style>'
  + '<w:style w:type="paragraph" w:styleId="EndnoteText"><w:name w:val="endnote text"/><w:basedOn w:val="Normal"/><w:rPr><w:sz w:val="18"/></w:rPr></w:style>'
  + '<w:style w:type="character" w:styleId="FootnoteReference"><w:name w:val="footnote reference"/><w:rPr><w:vertAlign w:val="superscript"/></w:rPr></w:style>'
  + '<w:style w:type="character" w:styleId="EndnoteReference"><w:name w:val="endnote reference"/><w:rPr><w:vertAlign w:val="superscript"/></w:rPr></w:style>'
  + '<w:style w:type="character" w:styleId="Hyperlink"><w:name w:val="Hyperlink"/><w:rPr><w:color w:val="0563C1"/><w:u w:val="single"/></w:rPr></w:style>'
  + "</w:styles>";
const lvl = (i, fmt, text, ind) => `<w:lvl w:ilvl="${i}"><w:start w:val="1"/><w:numFmt w:val="${fmt}"/><w:lvlText w:val="${text}"/><w:lvlJc w:val="left"/><w:pPr><w:ind w:left="${ind}" w:hanging="360"/></w:pPr>${fmt === "bullet" ? '<w:rPr><w:rFonts w:ascii="Liberation Sans" w:hAnsi="Liberation Sans"/></w:rPr>' : ""}</w:lvl>`;
const numbering = `${XMLH}<w:numbering ${NSD}><w:abstractNum w:abstractNumId="0">${lvl(0, "bullet", "•", 720)}${lvl(1, "bullet", "◦", 1440)}</w:abstractNum><w:abstractNum w:abstractNumId="1">${lvl(0, "decimal", "%1.", 720)}${lvl(1, "ganada", "%2)", 1440)}</w:abstractNum><w:num w:numId="1"><w:abstractNumId w:val="0"/></w:num><w:num w:numId="2"><w:abstractNumId w:val="1"/></w:num></w:numbering>`;
const notes = (k) => `${XMLH}<w:${k}s ${NSD}><w:${k} w:type="separator" w:id="-1"><w:p><w:r><w:separator/></w:r></w:p></w:${k}><w:${k} w:type="continuationSeparator" w:id="0"><w:p><w:r><w:continuationSeparator/></w:r></w:p></w:${k}><w:${k} w:id="1"><w:p><w:pPr><w:pStyle w:val="${k === "footnote" ? "FootnoteText" : "EndnoteText"}"/></w:pPr><w:r><w:rPr><w:rStyle w:val="${k === "footnote" ? "FootnoteReference" : "EndnoteReference"}"/></w:rPr><w:${k}Ref/></w:r>${R(k === "footnote" ? " 지붕 공사는 9월에 끝났습니다(각주)." : " 도서 코너에는 책 삼백 권이 있습니다(미주).")}</w:p></w:${k}></w:${k}s>`;
const header = `${XMLH}<w:hdr ${NSD}>${P("바람숲 마을 소식지 · 머리말", { style: "Header" })}</w:hdr>`;
const footer = `${XMLH}<w:ftr ${NSD}>${P(["쪽 ", fld("PAGE", "1"), " / ", fld("NUMPAGES", "3")], { style: "Footer" })}</w:ftr>`;

async function makeRich(file) {
  const z = new JSZip();
  z.file("[Content_Types].xml", `${XMLH}<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Default Extension="png" ContentType="image/png"/><Default Extension="jpg" ContentType="image/jpeg"/>`
    + [["document.xml", "document.main+xml"], ["styles.xml", "styles+xml"], ["numbering.xml", "numbering+xml"], ["footnotes.xml", "footnotes+xml"], ["endnotes.xml", "endnotes+xml"], ["header1.xml", "header+xml"], ["footer1.xml", "footer+xml"]].map(([p, t]) => `<Override PartName="/word/${p}" ContentType="${CT(t)}"/>`).join("") + "</Types>");
  z.file("_rels/.rels", `${XMLH}<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="${RT("officeDocument")}" Target="word/document.xml"/></Relationships>`);
  const rels = [["rId1", "styles", "styles.xml"], ["rId2", "numbering", "numbering.xml"], ["rId3", "footnotes", "footnotes.xml"], ["rId4", "endnotes", "endnotes.xml"], ["rIdH1", "header", "header1.xml"], ["rIdF1", "footer", "footer1.xml"], ["rIdI1", "image", "media/hill.png"], ["rIdI2", "image", "media/stripe.jpg"], ["rIdI3", "image", "media/dot.png"]];
  z.file("word/_rels/document.xml.rels", `${XMLH}<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">${rels.map(([i, t, p]) => `<Relationship Id="${i}" Type="${RT(t)}" Target="${p}"/>`).join("")}<Relationship Id="rIdL1" Type="${RT("hyperlink")}" Target="https://example.com/news" TargetMode="External"/></Relationships>`);
  z.file("word/document.xml", `${XMLH}<w:document ${NSD}><w:body>${body}${sect3}</w:body></w:document>`);
  z.file("word/styles.xml", styles); z.file("word/numbering.xml", numbering);
  z.file("word/footnotes.xml", notes("footnote")); z.file("word/endnotes.xml", notes("endnote"));
  z.file("word/header1.xml", header); z.file("word/footer1.xml", footer);
  z.file("word/media/hill.png", hillPng()); z.file("word/media/stripe.jpg", stripeJpeg()); z.file("word/media/dot.png", dotPng());
  fs.writeFileSync(file, await z.generateAsync({ type: "nodebuffer", compression: "DEFLATE" }));
}

// docx → doc (LibreOffice)
function toDoc(srcDocx, outName) {
  const dir = fs.mkdtempSync(path.join(TMP, "c-"));
  const src = path.join(dir, outName.replace(/\.doc$/, ".docx"));
  fs.copyFileSync(srcDocx, src);
  soffice(["--convert-to", "doc:MS Word 97", "--outdir", dir, src], dir);
  const out = path.join(dir, outName);
  if (!fs.existsSync(out)) throw new Error("LibreOffice 변환 실패: " + outName);
  fs.copyFileSync(out, path.join(SAMPLES, outName));
  const kb = fs.statSync(out).size / 1024; console.log(`samples/${outName} ${kb.toFixed(1)}KB`);
  if (kb > 1024) throw new Error(outName + " 가 1MB 를 넘음");
}

if (process.argv[1] === fileURLToPath(import.meta.url)) {
  fs.mkdirSync("/tmp/claude-1000", { recursive: true }); TMP = fs.mkdtempSync(path.join(os.tmpdir() === "/tmp" ? "/tmp/claude-1000" : os.tmpdir(), "mkdoc-"));
  toDoc(path.join(SAMPLES, "t.docx"), "t.doc");
  const rich = path.join(TMP, "doc-rich.docx"); await makeRich(rich);
  toDoc(rich, "doc-rich.doc");
  fs.rmSync(TMP, { recursive: true, force: true });
}
