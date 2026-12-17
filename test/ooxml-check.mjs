// docx 의 Word 호환성 기계 검사 — 실제 Word 없이 "읽을 수 없는 내용" 을 부르는 흔한 원인을 잡는다.
//   라이브러리: import { checkDocx } from "./ooxml-check.mjs";  const { errors, warnings, info } = await checkDocx(bufOrPath, { xsd: true, lo: false, pydocx: false });
//   CLI:        node test/ooxml-check.mjs a.docx [b.docx …] [--lo] [--pydocx] [--no-xsd]   (오류가 있으면 종료 코드 1)
// 검사: 패키지(콘텐츠 형식·.rels), 관계(Target·Id·r:* 참조·관계 형식), XML 잘 짜임(자체 파서), id 중복·짝,
//       요소 순서·필수 요소(pPr·rPr·sectPr·tbl·tc·drawing·wps·pic·a:ln·OMML …), 그 밖의 값 범위,
//       ECMA-376 Transitional XSD(파이썬 lxml, test/ooxml-tools), python-docx 열기, LibreOffice PDF 변환.
import JSZip from "../build/node_modules/jszip/lib/index.js";
import fs from "node:fs"; import path from "node:path"; import os from "node:os";
import { spawn } from "node:child_process"; import { fileURLToPath } from "node:url";

const HERE = path.dirname(fileURLToPath(import.meta.url));
const TOOLS = path.join(HERE, "ooxml-tools");
const PY = path.join(TOOLS, ".venv", "bin", "python");

// ───────────────────────── 네임스페이스 ─────────────────────────
export const NS = {
  w: "http://schemas.openxmlformats.org/wordprocessingml/2006/main",
  r: "http://schemas.openxmlformats.org/officeDocument/2006/relationships",
  rS: "http://purl.oclc.org/ooxml/officeDocument/relationships",
  wp: "http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing",
  a: "http://schemas.openxmlformats.org/drawingml/2006/main",
  pic: "http://schemas.openxmlformats.org/drawingml/2006/picture",
  c: "http://schemas.openxmlformats.org/drawingml/2006/chart",
  m: "http://schemas.openxmlformats.org/officeDocument/2006/math",
  mc: "http://schemas.openxmlformats.org/markup-compatibility/2006",
  wps: "http://schemas.microsoft.com/office/word/2010/wordprocessingShape",
  wpg: "http://schemas.microsoft.com/office/word/2010/wordprocessingGroup",
  w14: "http://schemas.microsoft.com/office/word/2010/wordml",
  ct: "http://schemas.openxmlformats.org/package/2006/content-types",
  rel: "http://schemas.openxmlformats.org/package/2006/relationships",
  xml: "http://www.w3.org/XML/1998/namespace",
  xmlns: "http://www.w3.org/2000/xmlns/",
};
// Word 2010~ 가 아는 확장 네임스페이스(XSD 에는 없다). mc:Ignorable 에 없으면 Word 2007 은 못 읽는다.
const WORD_EXT = new Set([
  "http://schemas.microsoft.com/office/word/2010/wordml", "http://schemas.microsoft.com/office/word/2012/wordml",
  "http://schemas.microsoft.com/office/word/2015/wordml/symex", "http://schemas.microsoft.com/office/word/2016/wordml/cid",
  "http://schemas.microsoft.com/office/word/2018/wordml", "http://schemas.microsoft.com/office/word/2018/wordml/cex",
  "http://schemas.microsoft.com/office/word/2020/wordml/sdtdatahash", "http://schemas.microsoft.com/office/word/2024/wordml/sdtformatlock",
  "http://schemas.microsoft.com/office/word/2023/wordml/word16du", "http://schemas.microsoft.com/office/word/2010/wordprocessingDrawing",
  "http://schemas.microsoft.com/office/word/2006/wordml",
]);
const PFX = Object.fromEntries(Object.entries(NS).map(([k, v]) => [v, k]));

// ───────────────────────── 작은 XML 파서(잘 짜임 검사 겸) ─────────────────────────
const NAME = /[A-Za-z_À-￿][\w.\-·À-￿]*(?::[A-Za-z_À-￿][\w.\-·À-￿]*)?/y;
const BADCHAR = /[\u0000-\u0008\u000B\u000C\u000E-\u001F￾￿]/;
const PREDEF = { amp: "&", lt: "<", gt: ">", quot: '"', apos: "'" };

export class XmlError extends Error { constructor(msg, line) { super(msg); this.line = line; } }

function decodeEntities(s, lineAt) {
  if (s.indexOf("&") < 0) return s;
  return s.replace(/&([^;&<]*)(;?)/g, (all, body, semi) => {
    if (!semi) throw new XmlError(`'&' 뒤에 ';' 로 끝나는 엔터티가 없음: "${all.slice(0, 20)}" (& 는 &amp; 로 써야 함)`, lineAt());
    if (body[0] === "#") {
      const cp = body[1] === "x" ? parseInt(body.slice(2), 16) : parseInt(body.slice(1), 10);
      if (!/^#(x[0-9A-Fa-f]+|[0-9]+)$/.test(body) || isNaN(cp) || cp > 0x10ffff) throw new XmlError(`잘못된 문자 참조 &${body};`, lineAt());
      if ((cp < 0x20 && ![9, 10, 13].includes(cp)) || cp === 0xfffe || cp === 0xffff || (cp >= 0xd800 && cp <= 0xdfff)) throw new XmlError(`XML 에 허용되지 않는 문자 참조 &${body};`, lineAt());
      return String.fromCodePoint(cp);
    }
    if (!(body in PREDEF)) throw new XmlError(`정의되지 않은 엔터티 &${body};`, lineAt());
    return PREDEF[body];
  });
}

export function parseXml(src) {
  if (src.charCodeAt(0) === 0xfeff) src = src.slice(1);
  const nl = []; for (let i = src.indexOf("\n"); i >= 0; i = src.indexOf("\n", i + 1)) nl.push(i);
  let pos = 0;
  const lineOf = (p) => { let lo = 0, hi = nl.length; while (lo < hi) { const mid = (lo + hi) >> 1; if (nl[mid] < p) lo = mid + 1; else hi = mid; } return lo + 1; };
  const lineAt = () => lineOf(pos);
  const fail = (m) => { throw new XmlError(m, lineAt()); };
  { const bad = BADCHAR.exec(src); if (bad) { pos = bad.index; fail(`XML 에 허용되지 않는 제어 문자 U+${bad[0].charCodeAt(0).toString(16).padStart(4, "0").toUpperCase()}`); } }
  const ws = () => { while (pos < src.length && " \t\r\n".includes(src[pos])) pos++; };
  const name = () => { NAME.lastIndex = pos; const m = NAME.exec(src); if (!m) fail(`이름이 와야 할 자리: "${src.slice(pos, pos + 15)}"`); pos += m[0].length; return m[0]; };
  const stack = []; let root = null; let first = true;
  const root0 = { ns: { xml: NS.xml, xmlns: NS.xmlns, "": "" } };
  while (pos < src.length) {
    const lt = src.indexOf("<", pos);
    if (lt < 0 || lt > pos) {
      const end = lt < 0 ? src.length : lt; const raw = src.slice(pos, end);
      if (!stack.length) { if (raw.trim()) fail("루트 요소 밖에 글자가 있음"); }
      else { if (raw.includes("]]>")) fail("글자 안에 ']]>' 가 있음"); const t = decodeEntities(raw, lineAt); const top = stack[stack.length - 1]; top.text += t; if (t.trim()) top.hasText = true; }
      pos = end; if (lt < 0) break;
    }
    if (src.startsWith("<?", pos)) {
      const e = src.indexOf("?>", pos); if (e < 0) fail("처리 명령(<? … ?>)이 닫히지 않음");
      const target = src.slice(pos + 2, e).split(/\s/)[0];
      if (target.toLowerCase() === "xml" && !first) fail("XML 선언(<?xml …?>)이 파일 맨 앞이 아님");
      if (target === "xml") { const enc = /encoding\s*=\s*["']([^"']+)/.exec(src.slice(pos, e)); if (enc && !/^utf-?8$/i.test(enc[1]) && !/^utf-?16/i.test(enc[1])) fail(`지원하지 않는 인코딩 ${enc[1]}`); }
      pos = e + 2; first = false; continue;
    }
    first = false;
    if (src.startsWith("<!--", pos)) { const e = src.indexOf("-->", pos + 4); if (e < 0) fail("주석이 닫히지 않음"); if (src.slice(pos + 4, e).includes("--")) fail("주석 안에 '--' 가 있음"); pos = e + 3; continue; }
    if (src.startsWith("<![CDATA[", pos)) { if (!stack.length) fail("루트 밖 CDATA"); const e = src.indexOf("]]>", pos); if (e < 0) fail("CDATA 가 닫히지 않음"); const top = stack[stack.length - 1]; const t = src.slice(pos + 9, e); top.text += t; if (t.trim()) top.hasText = true; pos = e + 3; continue; }
    if (src.startsWith("<!", pos)) fail("DOCTYPE/DTD 는 OOXML 에서 금지(Word 가 거부)");
    if (src.startsWith("</", pos)) {
      pos += 2; const n = name(); ws(); if (src[pos] !== ">") fail(`닫는 태그 </${n} 뒤에 '>' 가 없음`); pos++;
      const top = stack.pop(); if (!top) fail(`여는 태그 없이 </${n}>`);
      if (top.name !== n) fail(`태그 짝이 안 맞음: <${top.name}> (줄 ${top.line}) 를 </${n}> 로 닫음`);
      continue;
    }
    // 여는 태그
    const line = lineAt(); pos++; const n = name();
    const rawAttrs = []; const seen = new Set();
    for (;;) {
      const before = pos; ws();
      if (src[pos] === ">" || src.startsWith("/>", pos)) break;
      if (pos === before) fail(`<${n}> 속성 사이에 공백이 없거나 잘못된 글자: "${src.slice(pos, pos + 15)}"`);
      const an = name(); ws(); if (src[pos] !== "=") fail(`속성 ${an} 에 '=' 가 없음`); pos++; ws();
      const q = src[pos]; if (q !== '"' && q !== "'") fail(`속성 ${an} 값이 따옴표로 싸이지 않음`);
      const e = src.indexOf(q, pos + 1); if (e < 0) fail(`속성 ${an} 값이 닫히지 않음`);
      const rawv = src.slice(pos + 1, e); if (rawv.includes("<")) fail(`속성 ${an} 값에 '<' 가 있음`);
      if (seen.has(an)) fail(`<${n}> 에 같은 속성 ${an} 이 두 번`); seen.add(an);
      rawAttrs.push([an, decodeEntities(rawv, lineAt).replace(/[\t\n\r]/g, " ")]); pos = e + 1;
    }
    const selfClose = src[pos] === "/"; pos += selfClose ? 2 : 1;
    const parent = stack[stack.length - 1] || null;
    if (!parent && root) fail(`루트 요소가 둘 이상(<${n}>)`);
    const nsmap = Object.create(parent ? parent.nsmap : root0.ns);
    for (const [an, v] of rawAttrs) {
      if (an === "xmlns") nsmap[""] = v;
      else if (an.startsWith("xmlns:")) { const p = an.slice(6); if (!v) fail(`접두사 ${p} 를 빈 네임스페이스로 선언`); nsmap[p] = v; }
    }
    const [pf, loc] = n.includes(":") ? n.split(":") : ["", n];
    if (pf && !(pf in nsmap)) fail(`선언되지 않은 접두사 '${pf}:' (<${n}>)`);
    const node = { name: n, prefix: pf, local: loc, ns: nsmap[pf] || "", attrs: [], children: [], parent, line, nsmap, text: "", hasText: false };
    const exp = new Set();
    for (const [an, v] of rawAttrs) {
      if (an === "xmlns" || an.startsWith("xmlns:")) continue;
      const [ap, al] = an.includes(":") ? an.split(":") : ["", an];
      if (ap && !(ap in nsmap)) fail(`선언되지 않은 접두사 '${ap}:' (속성 ${an}, <${n}>)`);
      const ans = ap ? nsmap[ap] : "";
      const key = ans + "|" + al; if (exp.has(key)) fail(`<${n}> 에 같은 속성(네임스페이스 풀면) ${an} 이 두 번`); exp.add(key);
      node.attrs.push({ name: an, prefix: ap, local: al, ns: ans, value: v });
    }
    if (parent) parent.children.push(node); else root = node;
    if (!selfClose) stack.push(node);
  }
  if (stack.length) throw new XmlError(`닫히지 않은 요소 <${stack[stack.length - 1].name}> (줄 ${stack[stack.length - 1].line})`, lineOf(src.length));
  if (!root) throw new XmlError("루트 요소가 없음", 1);
  return root;
}

// ───────────────────────── 트리 도우미 ─────────────────────────
const q = (s) => { const i = s.indexOf(":"); return [NS[s.slice(0, i)], s.slice(i + 1)]; };
const is = (n, s) => { if (!n) return false; const [ns, l] = q(s); return n.local === l && n.ns === ns; };
const at = (n, s) => { if (!s.includes(":")) { const a = n.attrs.find((x) => !x.ns && x.local === s); return a ? a.value : undefined; } const [ns, l] = q(s); const a = n.attrs.find((x) => x.local === l && x.ns === ns); return a ? a.value : undefined; };
const kids = (n, s) => (s ? n.children.filter((c) => is(c, s)) : n.children);
const kid = (n, s) => n.children.find((c) => is(c, s));
function* walk(n) { yield n; for (const c of n.children) yield* walk(c); }
const qn = (n) => (PFX[n.ns] ? PFX[n.ns] + ":" : n.prefix ? n.prefix + ":" : "") + n.local;
function where(part, n) {
  const segs = []; let x = n;
  while (x && segs.length < 6) {
    const p = x.parent; let s = qn(x);
    if (p) { const same = p.children.filter((c) => c.ns === x.ns && c.local === x.local); if (same.length > 1) s += `[${same.indexOf(x) + 1}]`; }
    segs.unshift(s); x = p;
  }
  return `${part}:${n.line} ${x ? "…/" : "/"}${segs.join("/")}`;
}
const insideMcChoice = (n) => { for (let x = n.parent; x; x = x.parent) if (x.ns === NS.mc && x.local === "Choice") return true; return false; };

// ───────────────────────── 순서 표(ECMA-376 Part 1, Transitional) ─────────────────────────
const RPR = ["rStyle", "rFonts", "b", "bCs", "i", "iCs", "caps", "smallCaps", "strike", "dstrike", "outline", "shadow", "emboss", "imprint", "noProof", "snapToGrid", "vanish", "webHidden", "color", "spacing", "w", "kern", "position", "sz", "szCs", "highlight", "u", "effect", "bdr", "shd", "fitText", "vertAlign", "rtl", "cs", "em", "lang", "eastAsianLayout", "specVanish", "oMath"];
const ORDER = {
  pPr: ["pStyle", "keepNext", "keepLines", "pageBreakBefore", "framePr", "widowControl", "numPr", "suppressLineNumbers", "pBdr", "shd", "tabs", "suppressAutoHyphens", "kinsoku", "wordWrap", "overflowPunct", "topLinePunct", "autoSpaceDE", "autoSpaceDN", "bidi", "adjustRightInd", "snapToGrid", "spacing", "ind", "contextualSpacing", "mirrorIndents", "suppressOverlap", "jc", "textDirection", "textAlignment", "textboxTightWrap", "outlineLvl", "divId", "cnfStyle", "rPr", "sectPr", "pPrChange"],
  rPr: RPR.concat(["rPrChange"]),
  paraRPr: ["ins", "del", "moveFrom", "moveTo"].concat(RPR, ["rPrChange"]),
  sectPr: [["headerReference", "footerReference"], "footnotePr", "endnotePr", "type", "pgSz", "pgMar", "paperSrc", "pgBorders", "lnNumType", "pgNumType", "cols", "formProt", "vAlign", "noEndnote", "titlePg", "textDirection", "bidi", "rtlGutter", "docGrid", "printerSettings", "sectPrChange"],
  tblPr: ["tblStyle", "tblpPr", "tblOverlap", "bidiVisual", "tblStyleRowBandSize", "tblStyleColBandSize", "tblW", "jc", "tblCellSpacing", "tblInd", "tblBorders", "shd", "tblLayout", "tblCellMar", "tblLook", "tblCaption", "tblDescription", "tblPrChange"],
  tblPrEx: ["tblW", "jc", "tblCellSpacing", "tblInd", "tblBorders", "shd", "tblLayout", "tblCellMar", "tblLook", "tblPrExChange"],
  tcPr: ["cnfStyle", "tcW", "gridSpan", "hMerge", "vMerge", "tcBorders", "shd", "noWrap", "tcMar", "textDirection", "tcFitText", "vAlign", "hideMark", "headers", ["cellIns", "cellDel", "cellMerge"], "tcPrChange"],
  trPr: [["cnfStyle", "divId", "gridBefore", "gridAfter", "wBefore", "wAfter", "cantSplit", "trHeight", "tblHeader", "tblCellSpacing", "jc", "hidden"], "ins", "del", "trPrChange"],
  tblBorders: ["top", "start", "left", "bottom", "end", "right", "insideH", "insideV"],
  tcBorders: ["top", "start", "left", "bottom", "end", "right", "insideH", "insideV", "tl2br", "tr2bl"],
  pBdr: ["top", "left", "bottom", "right", "between", "bar"],
  tblCellMar: ["top", "start", "left", "bottom", "end", "right"], tcMar: ["top", "start", "left", "bottom", "end", "right"],
  numPr: ["ilvl", "numberingChange", "numId", "ins"],
  lvl: ["start", "numFmt", "lvlRestart", "pStyle", "isLgl", "suff", "lvlText", "lvlPicBulletId", "legacy", "lvlJc", "pPr", "rPr"],
  style: ["name", "aliases", "basedOn", "next", "link", "autoRedefine", "hidden", "uiPriority", "semiHidden", "unhideWhenUsed", "qFormat", "locked", "personal", "personalCompose", "personalReply", "rsid", "pPr", "rPr", "tblPr", "trPr", "tcPr", "tblStylePr"],
};
// DrawingML(필수 표시 * 는 아래 REQUIRED 에서 따로)
const DORDER = {
  "wp:inline": ["extent", "effectExtent", "docPr", "cNvGraphicFramePr", "graphic"],
  "wp:anchor": ["simplePos", "positionH", "positionV", "extent", "effectExtent", ["wrapNone", "wrapSquare", "wrapTight", "wrapThrough", "wrapTopAndBottom"], "docPr", "cNvGraphicFramePr", "graphic"],
  "wps:wsp": ["cNvPr", ["cNvSpPr", "cNvCnPr"], "spPr", "style", "extLst", ["txbx", "linkedTxbx"], "bodyPr"],
  "pic:pic": ["nvPicPr", "blipFill", "spPr"],
  "pic:nvPicPr": ["cNvPr", "cNvPicPr"],
  "pic:blipFill": ["blip", "srcRect", ["tile", "stretch"]],
  "a:ln": [["noFill", "solidFill", "gradFill", "pattFill"], ["prstDash", "custDash"], ["round", "bevel", "miter"], "headEnd", "tailEnd", "extLst"],
  "a:xfrm": ["off", "ext"],
  "spPr": ["xfrm", ["custGeom", "prstGeom"], ["noFill", "solidFill", "gradFill", "blipFill", "pattFill", "grpFill"], "ln", ["effectLst", "effectDag"], "scene3d", "sp3d", "extLst"],
  "a:bodyPr": ["prstTxWarp", ["noAutofit", "normAutofit", "spAutoFit"], "scene3d", ["sp3d", "flatTx"], "extLst"],
};
const DREQ = {
  "wp:inline": ["extent", "docPr", "graphic"],
  "wp:anchor": ["simplePos", "positionH", "positionV", "extent", "docPr", "graphic"],
  "wps:wsp": ["spPr", "bodyPr"],
  "pic:pic": ["nvPicPr", "blipFill", "spPr"],
  "pic:nvPicPr": ["cNvPr", "cNvPicPr"],
  "a:xfrm": [],
};
// OMML 필수 자식(순서대로). "e+" 는 하나 이상.
const MREQ = {
  f: ["num", "den"], nary: ["sub", "sup", "e"], sSup: ["e", "sup"], sSub: ["e", "sub"], sSubSup: ["e", "sub", "sup"], sPre: ["sub", "sup", "e"],
  rad: ["deg", "e"], func: ["fName", "e"], limLow: ["e", "lim"], limUpp: ["e", "lim"], acc: ["e"], bar: ["e"], box: ["e"], borderBox: ["e"],
  groupChr: ["e"], phant: ["e"], d: ["e+"], eqArr: ["e+"], m: ["mr+"], mr: ["e+"],
};
const MPR = { f: "fPr", nary: "naryPr", sSup: "sSupPr", sSub: "sSubPr", sSubSup: "sSubSupPr", sPre: "sPrePr", rad: "radPr", func: "funcPr", limLow: "limLowPr", limUpp: "limUppPr", acc: "accPr", bar: "barPr", box: "boxPr", borderBox: "borderBoxPr", groupChr: "groupChrPr", phant: "phantPr", d: "dPr", eqArr: "eqArrPr", m: "mPr" };

function orderIndex(list) { const m = new Map(); list.forEach((x, i) => (Array.isArray(x) ? x : [x]).forEach((y) => m.set(y, i))); return m; }
const OIDX = Object.fromEntries(Object.entries(ORDER).map(([k, v]) => [k, orderIndex(v)]));
const DIDX = Object.fromEntries(Object.entries(DORDER).map(([k, v]) => [k, orderIndex(v)]));
const REPEAT_OK = new Set(["headerReference", "footerReference", "tblStylePr", "lvlOverride"]); // rPr/sectPr 는 pPr 안에서 하나지만 다른 줄에서 걸러짐

// 자식 순서 검사: ns 가 같은 자식만 보고, 목록에 없는 같은-ns 자식은 알 수 없는 요소로 본다.
function checkOrder(R, part, n, label, idx, ns, opts = {}) {
  let last = -1, lastName = ""; const count = new Map();
  for (const c of n.children) {
    if (c.ns !== ns) { if (c.ns === NS.mc || WORD_EXT.has(c.ns) || opts.foreignOk) continue; R.err(`${label} 안에 다른 네임스페이스 요소 <${c.name}> — Word 가 모르는 자리`, where(part, c)); continue; }
    const i = idx.get(c.local);
    if (i === undefined) { R.err(`${label} 안에 들어갈 수 없는 요소 <${c.name}>`, where(part, c)); continue; }
    if (i < last) R.err(`${label} 자식 순서 틀림: <${c.name}> 가 <${lastName}> 보다 뒤에 있음(스키마 순서상 앞이어야 함)`, where(part, c));
    else { last = i; lastName = c.name; }
    const k = Array.isArray(opts.list?.[i]) && opts.groupOnce ? "#" + i : c.local; // 선택 묶음
    count.set(k, (count.get(k) || 0) + 1);
    if (count.get(k) === 2 && !(opts.repeat || REPEAT_OK).has(c.local)) R.err(`${label} 안에 <${c.name}> 가 두 번 이상`, where(part, c));
  }
}

// ───────────────────────── 콘텐츠 형식·관계 형식 ─────────────────────────
const CT = {
  main: /^application\/vnd\.(openxmlformats-officedocument\.wordprocessingml\.(document|template)\.main|ms-word\.(document|template)\.macroEnabled(Template)?\.main)\+xml$/,
};
const WML = "application/vnd.openxmlformats-officedocument.wordprocessingml.";
const RELCT = { // 관계 형식 끝 이름 → 기대 콘텐츠 형식
  header: WML + "header+xml", footer: WML + "footer+xml", styles: WML + "styles+xml", numbering: WML + "numbering+xml",
  footnotes: WML + "footnotes+xml", endnotes: WML + "endnotes+xml", comments: WML + "comments+xml", settings: WML + "settings+xml",
  fontTable: WML + "fontTable+xml", webSettings: WML + "webSettings+xml", theme: "application/vnd.openxmlformats-officedocument.theme+xml",
  chart: "application/vnd.openxmlformats-officedocument.drawingml.chart+xml",
  "extended-properties": "application/vnd.openxmlformats-officedocument.extended-properties+xml",
  "core-properties": "application/vnd.openxmlformats-package.core-properties+xml",
};
const relKind = (t) => (t || "").split("/").pop();

// ───────────────────────── 본 검사 ─────────────────────────
export async function checkDocx(input, opts = {}) {
  const o = { xsd: true, lo: false, pydocx: false, ...opts };
  const errors = [], warnings = [], info = { parts: 0, name: typeof input === "string" ? input : "(메모리)" };
  // 같은 문구는 한 번만 적고 횟수를 붙인다(첫 위치만 보임)
  const seen = new Map();
  const add = (list, m, w) => { const k = list === errors ? "E" + m : "W" + m; const s = seen.get(k); if (s) { s.n++; return; } const rec = { list, i: list.length, n: 1, text: w ? `${m} — ${w}` : m }; seen.set(k, rec); list.push(rec.text); };
  const R = { err: (m, w) => add(errors, m, w), warn: (m, w) => add(warnings, m, w) };
  let buf;
  try { buf = typeof input === "string" ? fs.readFileSync(input) : Buffer.from(input); } catch (e) { R.err(`파일을 읽을 수 없음: ${e.message}`); return { errors, warnings, info }; }
  let zip;
  try { zip = await JSZip.loadAsync(buf, { checkCRC32: true }); } catch (e) { R.err(`zip(패키지)으로 열 수 없음: ${e.message}`); return { errors, warnings, info }; }

  // 1. 패키지
  const all = Object.keys(zip.files); const dirs = all.filter((k) => zip.files[k].dir); const names = all.filter((k) => !zip.files[k].dir);
  info.parts = names.length; if (dirs.length) info.dirEntries = dirs.length;
  const lower = new Map();
  for (const nm of names) {
    const l = nm.toLowerCase(); if (lower.has(l)) R.err(`파트 이름이 대소문자만 다르게 겹침: ${lower.get(l)} / ${nm}`); lower.set(l, nm);
    if (nm.startsWith("/") || nm.includes("\\") || nm.includes("//")) R.err(`잘못된 파트 이름(OPC): ${nm}`);
  }
  const has = (p) => lower.has(p.toLowerCase());
  const real = (p) => lower.get(p.toLowerCase());
  const xml = new Map(); // part → root
  const parse = async (nm) => {
    if (xml.has(nm)) return xml.get(nm);
    let root = null;
    try {
      const bytes = await zip.file(nm).async("uint8array");
      let s;
      if (bytes[0] === 0xff && bytes[1] === 0xfe) s = new TextDecoder("utf-16le").decode(bytes);
      else if (bytes[0] === 0xfe && bytes[1] === 0xff) s = new TextDecoder("utf-16be").decode(bytes);
      else { try { s = new TextDecoder("utf-8", { fatal: true }).decode(bytes); } catch { R.err(`UTF-8 로 읽히지 않는 바이트가 있음`, nm); s = new TextDecoder("utf-8").decode(bytes); } }
      root = parseXml(s);
    } catch (e) { R.err(`XML 이 잘 짜이지 않음: ${e.message}`, `${nm}:${e.line ?? "?"}`); }
    xml.set(nm, root); return root;
  };

  if (!has("[Content_Types].xml")) { R.err("[Content_Types].xml 이 없음 — Word 가 파일을 열지 못함"); return { errors, warnings, info }; }
  const ctRoot = await parse(real("[Content_Types].xml"));
  const dflt = new Map(), ovr = new Map();
  if (ctRoot) {
    if (!(ctRoot.local === "Types" && ctRoot.ns === NS.ct)) R.err(`[Content_Types].xml 루트가 Types(${NS.ct}) 가 아님: <${ctRoot.name}>`);
    for (const c of ctRoot.children) {
      if (c.local === "Default") {
        const e = (at(c, "Extension") || "").toLowerCase(); if (!e || !at(c, "ContentType")) R.err("[Content_Types].xml Default 에 Extension/ContentType 빠짐");
        if (dflt.has(e)) R.err(`[Content_Types].xml Default 확장자 ${e} 가 두 번`); dflt.set(e, at(c, "ContentType"));
      } else if (c.local === "Override") {
        const pn = at(c, "PartName") || ""; if (!pn.startsWith("/")) R.err(`[Content_Types].xml Override PartName 이 '/' 로 시작하지 않음: ${pn}`);
        const k = pn.replace(/^\//, "").toLowerCase(); if (ovr.has(k)) R.err(`[Content_Types].xml Override 가 같은 파트를 두 번 가리킴: ${pn}`);
        ovr.set(k, at(c, "ContentType"));
        if (!has(pn.replace(/^\//, ""))) R.err(`[Content_Types].xml Override 가 없는 파트를 가리킴: ${pn}`);
      } else R.err(`[Content_Types].xml 에 알 수 없는 요소 <${c.name}>`);
    }
  }
  const ctOf = (nm) => ovr.get(nm.toLowerCase()) ?? (nm.includes(".") ? dflt.get(nm.split(".").pop().toLowerCase()) : undefined);
  for (const nm of names) if (nm !== real("[Content_Types].xml") && !ctOf(nm)) R.err(`콘텐츠 형식이 없는 파트(Default 확장자·Override 둘 다 없음): ${nm}`);
  if (!dflt.has("rels") && names.some((n) => n.endsWith(".rels") && !ovr.has(n.toLowerCase()))) R.err("[Content_Types].xml 에 rels 확장자 Default 가 없음");

  // XML 파트 모두 파싱(3)
  const isXmlCt = (ct) => /[+/]xml$/.test(ct || "");
  for (const nm of names) if (nm.endsWith(".xml") || nm.endsWith(".rels") || isXmlCt(ctOf(nm))) await parse(nm);

  // 2. 관계
  const rels = new Map(); // source part ("" = 패키지) → Map(id → {type, target(resolved|url), external, raw})
  const relsPartOf = (src) => { const d = path.posix.dirname(src), b = path.posix.basename(src); return (src === "" ? "_rels/.rels" : (d === "." ? "" : d + "/") + "_rels/" + b + ".rels"); };
  for (const nm of names.filter((n) => /(^|\/)_rels\/[^/]*\.rels$/i.test(n))) {
    const m = /^(.*?)_rels\/([^/]*)\.rels$/i.exec(nm); const src = m[2] === "" ? "" : m[1] + m[2];
    if (src && !has(src)) R.warn(`주인 파트가 없는 관계 파일: ${nm}`);
    const root = xml.get(nm); const map = new Map(); rels.set(src, map);
    if (!root) continue;
    if (!(root.local === "Relationships" && root.ns === NS.rel)) { R.err(`관계 파일 루트가 Relationships(${NS.rel}) 가 아님`, nm); continue; }
    for (const r of root.children) {
      if (r.local !== "Relationship") { R.err(`관계 파일에 알 수 없는 요소 <${r.name}>`, nm); continue; }
      const id = at(r, "Id"), type = at(r, "Type"), tgt = at(r, "Target"), mode = at(r, "TargetMode");
      if (!id || !type || tgt === undefined) { R.err(`Relationship 에 Id/Type/Target 빠짐 (Id=${id})`, nm); continue; }
      if (!/^[A-Za-z_][\w.\-]*$/.test(id)) R.err(`Relationship Id 가 XML ID 형식이 아님: ${id}`, nm);
      if (map.has(id)) R.err(`Relationship Id 중복: ${id}`, nm);
      const external = mode === "External";
      if (mode && mode !== "External" && mode !== "Internal") R.err(`TargetMode 값이 이상함: ${mode}`, nm);
      let resolved = null;
      if (!external) {
        if (/^[a-z][a-z0-9+.-]*:/i.test(tgt)) R.err(`내부 관계 Target 이 절대 URL: ${tgt} (Id=${id}) — TargetMode="External" 필요`, nm);
        else {
          let t = tgt.split("#")[0]; try { t = decodeURIComponent(t); } catch { /* 그대로 */ }
          resolved = t.startsWith("/") ? path.posix.normalize(t).slice(1) : path.posix.normalize(path.posix.join(src ? path.posix.dirname(src) : "", t));
          if (resolved.startsWith("..")) R.err(`관계 Target 이 패키지 밖을 가리킴: ${tgt} (Id=${id})`, nm);
          else if (!has(resolved)) R.err(`관계 Target 파트가 없음: ${tgt} → ${resolved} (Id=${id}, ${relKind(type)})`, nm);
          else {
            resolved = real(resolved); const want = RELCT[relKind(type)]; const got = ctOf(resolved);
            if (want && got && got !== want && !(relKind(type) === "theme" && /theme/.test(got))) R.err(`관계 형식(${relKind(type)})과 대상 콘텐츠 형식이 안 맞음: ${resolved} 은 ${got}`, nm);
            if (relKind(type) === "image" && got && !/^image\//.test(got)) R.warn(`그림 관계 대상의 콘텐츠 형식이 image/* 가 아님: ${resolved} (${got})`, nm);
          }
        }
      }
      map.set(id, { type, kind: relKind(type), target: external ? tgt : resolved, external });
    }
  }
  const pkgRels = rels.get("");
  let main = null;
  if (!pkgRels) R.err("_rels/.rels 가 없음 — Word 가 본문을 찾지 못함");
  else {
    const od = [...pkgRels.values()].filter((r) => r.kind === "officeDocument" && !r.external);
    if (!od.length) R.err("_rels/.rels 에 officeDocument 관계가 없음");
    else if (od.length > 1) R.err("_rels/.rels 에 officeDocument 관계가 둘 이상");
    else if (od[0].target) { main = od[0].target; if (!CT.main.test(ctOf(main) || "")) R.err(`본문 파트 ${main} 의 콘텐츠 형식이 Word 본문이 아님: ${ctOf(main)}`); }
  }
  info.main = main;
  if (!main) return finish();
  const mainRels = rels.get(main) || new Map();
  const relOf = (part, id) => (rels.get(part) || new Map()).get(id);

  // 이야기(story) 파트: 본문·머리말·꼬리말·각주·미주·메모
  const storyKinds = ["header", "footer", "footnotes", "endnotes", "comments"];
  const stories = [main, ...[...mainRels.values()].filter((r) => storyKinds.includes(r.kind) && !r.external && r.target && xml.get(r.target)).map((r) => r.target)];
  const byKind = (k) => [...mainRels.values()].filter((r) => r.kind === k && !r.external && r.target).map((r) => r.target);
  info.stories = stories;

  // r:* 참조는 모든 XML 파트에서(차트 c:externalData 등 포함)
  const R_EXPECT = { "w:hyperlink": ["hyperlink"], "a:blip": ["image"], "w:headerReference": ["header"], "w:footerReference": ["footer"], "c:chart": ["chart"], "a:hlinkClick": ["hyperlink", "slide"], "v:imagedata": ["image"], "w:altChunk": ["aFChunk"], "c:externalData": ["package", "oleObject"] };
  for (const [nm, root] of xml) {
    if (!root || nm.endsWith(".rels") || /\[Content_Types\]\.xml$/.test(nm)) continue;
    for (const n of walk(root)) for (const a of n.attrs) {
      if (a.ns !== NS.r && a.ns !== NS.rS) continue;
      if (!a.value) { R.err(`빈 관계 참조 ${a.name}=""`, where(nm, n)); continue; }
      const rr = relOf(nm, a.value);
      if (!rr) { R.err(`${a.name}="${a.value}" 가 ${relsPartOf(nm)} 에 없음`, where(nm, n)); continue; }
      const exp = Object.entries(R_EXPECT).find(([k]) => is(n, k));
      if (exp && (a.local === "id" || a.local === "embed") && !exp[1].includes(rr.kind)) R.err(`<${n.name} ${a.name}="${a.value}"> 이 ${exp[1].join("/")} 가 아닌 ${rr.kind} 관계를 가리킴`, where(nm, n));
      if (is(n, "w:hyperlink") && rr.kind === "hyperlink" && !rr.external) R.warn(`하이퍼링크 관계가 TargetMode="External" 이 아님(${rr.target})`, where(nm, n));
    }
  }

  // 6·5. 각 파트 구조 검사
  const mainRoot = xml.get(main);
  if (mainRoot) {
    if (!is(mainRoot, "w:document")) R.err(`본문 루트가 w:document 가 아님: <${mainRoot.name}>`, main);
    const body = kid(mainRoot, "w:body");
    if (!body) R.err("w:body 가 없음", main);
    else {
      const bs = kids(body, "w:sectPr");
      if (bs.length > 1) R.err("w:body 바로 아래 w:sectPr 가 둘 이상", main);
      if (bs.length && body.children[body.children.length - 1] !== bs[0]) R.err("w:body 의 w:sectPr 가 마지막 자식이 아님", where(main, bs[0]));
      if (!bs.length) R.warn("w:body 끝에 w:sectPr 가 없음(쪽 설정 없음)", main);
      const firstOther = mainRoot.children.find((c) => !is(c, "w:background"));
      if (firstOther && firstOther !== body) R.err(`w:document 의 첫 자식(배경 제외)이 w:body 가 아님: <${firstOther.name}>`, main);
    }
  }

  // 참조 대상 모음
  const fnIds = new Set(), enIds = new Set(), cmIds = new Set();
  for (const p of byKind("footnotes")) { const r = xml.get(p); if (r) for (const f of kids(r, "w:footnote")) fnIds.add(at(f, "w:id")); }
  for (const p of byKind("endnotes")) { const r = xml.get(p); if (r) for (const f of kids(r, "w:endnote")) enIds.add(at(f, "w:id")); }
  const hasComments = byKind("comments").length > 0;
  for (const p of byKind("comments")) { const r = xml.get(p); if (r) for (const f of kids(r, "w:comment")) { const id = at(f, "w:id"); if (cmIds.has(id)) R.err(`w:comment id 중복: ${id}`, where(p, f)); cmIds.add(id); } }
  const styleIds = new Map(); // id → type
  for (const p of byKind("styles")) { const r = xml.get(p); if (r) for (const s of kids(r, "w:style")) { const id = at(s, "w:styleId"); if (id && styleIds.has(id)) R.warn(`스타일 id 중복: ${id}`, where(p, s)); styleIds.set(id, at(s, "w:type") || "paragraph"); } }
  const numIds = new Set(), absIds = new Set();
  for (const p of byKind("numbering")) {
    const r = xml.get(p); if (!r) continue;
    for (const a of kids(r, "w:abstractNum")) absIds.add(at(a, "w:abstractNumId"));
    let seenNum = false;
    for (const c of r.children) {
      if (is(c, "w:num")) { seenNum = true; numIds.add(at(c, "w:numId")); const an = kid(c, "w:abstractNumId"); if (!an) R.err("w:num 에 w:abstractNumId 가 없음", where(p, c)); else if (!absIds.has(at(an, "w:val"))) R.err(`w:num 이 없는 abstractNum ${at(an, "w:val")} 을 가리킴`, where(p, c)); }
      else if (is(c, "w:abstractNum") && seenNum) R.err("numbering.xml 에서 w:abstractNum 은 모든 w:num 보다 앞에 있어야 함", where(p, c));
      if (is(c, "w:abstractNum")) for (const l of kids(c, "w:lvl")) checkOrder(R, p, l, "w:lvl", OIDX.lvl, NS.w);
    }
  }
  for (const p of byKind("styles")) { const r = xml.get(p); if (r) for (const s of kids(r, "w:style")) checkOrder(R, p, s, "w:style", OIDX.style, NS.w); }
  // settings.xml 의 각주 구분선 id
  for (const p of byKind("settings")) {
    const r = xml.get(p); if (!r) continue;
    for (const fp of kids(r, "w:footnotePr")) for (const f of kids(fp, "w:footnote")) if (!fnIds.has(at(f, "w:id"))) R.err(`settings 의 footnotePr 가 footnotes.xml 에 없는 각주 ${at(f, "w:id")} 를 가리킴`, where(p, f));
    for (const fp of kids(r, "w:endnotePr")) for (const f of kids(fp, "w:endnote")) if (!enIds.has(at(f, "w:id"))) R.err(`settings 의 endnotePr 가 endnotes.xml 에 없는 미주 ${at(f, "w:id")} 를 가리킴`, where(p, f));
  }

  // 문서 전체 id 모음
  const docPr = new Map(), bmIds = new Map(), bmNames = new Set(), bmEnds = new Set(), paraIds = new Map(), revIds = new Map();
  const cmStart = new Set(), cmEnd = new Set(), cmRef = new Set();
  let fldBegin = 0, fldEnd = 0;
  const hyperAnchors = [];

  for (const part of [...new Set(stories)]) {
    const root = xml.get(part); if (!root) continue;
    // mc:Ignorable 접두사 선언·확장 네임스페이스
    const ignAt = new Map();
    for (const n of walk(root)) {
      const ig = at(n, "mc:Ignorable");
      if (ig !== undefined) for (const p of ig.split(/\s+/).filter(Boolean)) if (!(p in n.nsmap) || !n.nsmap[p]) R.err(`mc:Ignorable 에 적힌 접두사 ${p} 가 선언되지 않음 — Word 가 "읽을 수 없는 내용" 으로 거부`, where(part, n));
    }
    const extUsed = new Set();
    const ignorableIn = (n) => { const s = new Set(); for (let x = n; x; x = x.parent) { const ig = at(x, "mc:Ignorable"); if (ig) for (const p of ig.split(/\s+/)) if (x.nsmap[p]) s.add(x.nsmap[p]); } return s; };
    for (const n of walk(root)) {
      if (insideMcChoice(n)) continue;
      const cands = [n.ns, ...n.attrs.map((a) => a.ns)].filter((x) => WORD_EXT.has(x));
      for (const u of cands) if (!extUsed.has(u) && !ignorableIn(n).has(u)) { extUsed.add(u); R.warn(`Word 확장 네임스페이스 ${u} 를 mc:Ignorable 에 넣지 않고 씀(<${n.name}>) — Word 2010 이상은 읽지만 Word 2007·다른 프로그램은 거부할 수 있음`, where(part, n)); }
      void ignAt;
    }

    for (const n of walk(root)) {
      // ── WordprocessingML
      if (n.ns === NS.w) switch (n.local) {
        case "p": {
          if (n.parent && (is(n.parent, "w:p") || is(n.parent, "w:r"))) R.err(`w:p 가 <${n.parent.name}> 안에 들어 있음`, where(part, n));
          const ppr = kids(n, "w:pPr"); if (ppr.length > 1) R.err("w:p 에 w:pPr 가 둘 이상", where(part, n));
          if (ppr.length && n.children.filter((c) => c.ns === NS.w)[0] !== ppr[0]) R.err("w:pPr 가 w:p 의 첫 자식이 아님", where(part, ppr[0]));
          const pid = at(n, "w14:paraId");
          if (pid !== undefined) {
            if (!/^[0-9A-Fa-f]{1,8}$/.test(pid)) R.err(`w14:paraId 가 16진 8자리 이내가 아님: ${pid}`, where(part, n));
            else if (parseInt(pid, 16) >= 0x80000000) R.err(`w14:paraId 는 0x80000000 보다 작아야 함(MS-DOCX): ${pid}`, where(part, n));
            if (paraIds.has(pid)) R.warn(`w14:paraId 중복: ${pid}`, where(part, n)); else paraIds.set(pid, part);
          }
          const tid = at(n, "w14:textId"); if (tid !== undefined && (!/^[0-9A-Fa-f]{1,8}$/.test(tid) || parseInt(tid, 16) >= 0x80000000)) R.err(`w14:textId 값이 범위 밖: ${tid}`, where(part, n));
          break;
        }
        case "pPr": checkOrder(R, part, n, "w:pPr", OIDX.pPr, NS.w); break;
        case "rPr": {
          const inPPr = is(n.parent, "w:pPr");
          const inStyleLike = is(n.parent, "w:rPrDefault") || is(n.parent, "w:style") || is(n.parent, "w:lvl") || is(n.parent, "w:tblStylePr");
          checkOrder(R, part, n, inPPr ? "w:pPr/w:rPr" : "w:rPr", inPPr ? OIDX.paraRPr : OIDX.rPr, NS.w);
          if (!inPPr && !inStyleLike && !is(n.parent, "w:rPrChange") && is(n.parent, "w:r") && n.parent.children.filter((c) => c.ns === NS.w)[0] !== n) R.err("w:rPr 가 w:r 의 첫 자식이 아님(앞에 다른 요소가 있음)", where(part, n));
          break;
        }
        case "r": {
          if (n.parent && (is(n.parent, "w:body") || is(n.parent, "w:tc") || is(n.parent, "w:r") || is(n.parent, "w:tbl"))) R.err(`w:r 이 <${n.parent.name}> 바로 아래에 있음(w:p 안이어야 함)`, where(part, n));
          if (kids(n, "w:rPr").length > 1) R.err("w:r 에 w:rPr 가 둘 이상", where(part, n));
          break;
        }
        case "t": case "delText": case "instrText": {
          if (n.children.length) R.err(`<${n.name}> 안에 자식 요소가 있음`, where(part, n));
          if (!is(n.parent, "w:r")) R.err(`<${n.name}> 이 w:r 밖에 있음(<${n.parent?.name}>)`, where(part, n));
          if (n.text && /^\s|\s$/.test(n.text) && at(n, "xml:space") !== "preserve") R.warn(`앞뒤 공백이 있는 <${n.name}> 에 xml:space="preserve" 가 없음 — Word 가 공백을 버림: "${n.text.slice(0, 20)}"`, where(part, n));
          if (n.local === "t" && insideTag(n, "w:del")) R.err("w:del 안의 글자를 w:t 로 씀(w:delText 여야 함)", where(part, n));
          break;
        }
        case "sectPr": {
          checkOrder(R, part, n, "w:sectPr", OIDX.sectPr, NS.w);
          const seen = new Set();
          for (const hr of n.children.filter((c) => is(c, "w:headerReference") || is(c, "w:footerReference"))) {
            const k = hr.local + ":" + (at(hr, "w:type") || "?"); if (!at(hr, "w:type")) R.err(`<${hr.name}> 에 w:type 이 없음`, where(part, hr));
            if (seen.has(k)) R.err(`w:sectPr 에 같은 종류(${k})의 머리말/꼬리말 참조가 두 번`, where(part, hr)); seen.add(k);
          }
          const pgSz = kid(n, "w:pgSz");
          if (pgSz) for (const a of ["w:w", "w:h"]) { const v = at(pgSz, a); if (v === undefined || !/^\d+$/.test(v) || +v <= 0) R.err(`w:pgSz ${a} 가 양의 정수가 아님: ${v}`, where(part, pgSz)); }
          const pgMar = kid(n, "w:pgMar");
          if (pgMar) {
            for (const a of ["w:top", "w:bottom"]) { const v = at(pgMar, a); if (v === undefined || !/^-?\d+$/.test(v)) R.err(`w:pgMar ${a} 가 정수가 아님(필수): ${v}`, where(part, pgMar)); }
            for (const a of ["w:left", "w:right", "w:header", "w:footer", "w:gutter"]) { const v = at(pgMar, a); if (v === undefined || !/^\d+$/.test(v)) R.err(`w:pgMar ${a} 가 0 이상 정수가 아님(필수): ${v}`, where(part, pgMar)); }
          }
          const cols = kid(n, "w:cols"); if (cols) { const num = at(cols, "w:num"); if (num !== undefined && !(/^\d+$/.test(num) && +num >= 1 && +num <= 45)) R.err(`w:cols w:num 범위 밖: ${num}`, where(part, cols)); }
          break;
        }
        case "tblPr": if (!is(n.parent, "w:style")) checkOrder(R, part, n, "w:tblPr", OIDX.tblPr, NS.w); break;
        case "tblPrEx": checkOrder(R, part, n, "w:tblPrEx", OIDX.tblPrEx, NS.w); break;
        case "tcPr": checkOrder(R, part, n, "w:tcPr", OIDX.tcPr, NS.w); break;
        case "trPr": checkOrder(R, part, n, "w:trPr", OIDX.trPr, NS.w, { repeat: new Set(["cnfStyle", "divId", "gridBefore", "gridAfter", "wBefore", "wAfter", "cantSplit", "trHeight", "tblHeader", "tblCellSpacing", "jc", "hidden"]) }); break;
        case "tblBorders": checkOrder(R, part, n, "w:tblBorders", OIDX.tblBorders, NS.w); break;
        case "tcBorders": checkOrder(R, part, n, "w:tcBorders", OIDX.tcBorders, NS.w); break;
        case "pBdr": checkOrder(R, part, n, "w:pBdr", OIDX.pBdr, NS.w); break;
        case "tblCellMar": checkOrder(R, part, n, "w:tblCellMar", OIDX.tblCellMar, NS.w); break;
        case "tcMar": checkOrder(R, part, n, "w:tcMar", OIDX.tcMar, NS.w); break;
        case "numPr": checkOrder(R, part, n, "w:numPr", OIDX.numPr, NS.w); {
          const ni = kid(n, "w:numId"); const v = ni && at(ni, "w:val");
          if (v && v !== "0" && !numIds.has(v)) R.warn(`w:numId ${v} 가 numbering.xml 에 없음 — 번호가 안 보임`, where(part, n)); }
          break;
        case "tbl": {
          const ws = n.children.filter((c) => c.ns === NS.w && !RANGE_MARK.has(c.local));
          if (!is(ws[0], "w:tblPr")) R.err("w:tbl 의 첫 요소가 w:tblPr 가 아님(필수)", where(part, n));
          if (!is(ws[1], "w:tblGrid")) R.err("w:tbl 의 둘째 요소가 w:tblGrid 가 아님(필수)", where(part, n));
          const rows = kids(n, "w:tr");
          if (!rows.length && !n.children.some((c) => is(c, "w:sdt") || is(c, "w:customXml"))) R.err("w:tbl 에 w:tr 가 하나도 없음", where(part, n));
          for (const c of ws.slice(2)) if (is(c, "w:tblPr") || is(c, "w:tblGrid")) R.err(`w:tbl 에 <${c.name}> 가 다시 나옴`, where(part, c));
          const grid = kid(n, "w:tblGrid"); const ncol = grid ? kids(grid, "w:gridCol").length : 0;
          for (const tr of rows) {
            let span = 0; const trPr = kid(tr, "w:trPr");
            const gb = trPr && kid(trPr, "w:gridBefore"), ga = trPr && kid(trPr, "w:gridAfter");
            span += gb ? +at(gb, "w:val") || 0 : 0; span += ga ? +at(ga, "w:val") || 0 : 0;
            for (const tc of cellsOf(tr)) { const tp = kid(tc, "w:tcPr"); const gs = tp && kid(tp, "w:gridSpan"); span += gs ? +at(gs, "w:val") || 1 : 1; }
            if (grid && span !== ncol) { R.warn(`표 행의 칸 수(gridSpan 합 ${span})가 w:tblGrid 열 수(${ncol})와 다름 — Word 가 표를 다시 그림`, where(part, tr)); break; }
          }
          break;
        }
        case "tblGrid": for (const c of n.children) if (c.ns === NS.w && !["gridCol", "tblGridChange"].includes(c.local)) R.err(`w:tblGrid 안에 <${c.name}>`, where(part, c)); break;
        case "tr": {
          if (!is(n.parent, "w:tbl") && !is(n.parent, "w:sdtContent") && !is(n.parent, "w:customXml") && !insideMcChoice(n)) R.err(`w:tr 의 부모가 w:tbl 이 아님(<${n.parent?.name}>)`, where(part, n));
          const ws = n.children.filter((c) => c.ns === NS.w && !RANGE_MARK.has(c.local));
          let seenTc = false;
          for (const c of ws) { if (is(c, "w:tblPrEx") || is(c, "w:trPr")) { if (seenTc) R.err(`w:tr 에서 <${c.name}> 가 w:tc 뒤에 있음`, where(part, c)); } else seenTc = true; }
          const ip = ws.findIndex((c) => is(c, "w:trPr")), ie = ws.findIndex((c) => is(c, "w:tblPrEx")); if (ip >= 0 && ie > ip) R.err("w:tr 에서 w:tblPrEx 는 w:trPr 앞이어야 함", where(part, n));
          if (!cellsOf(n).length) R.err("w:tr 에 w:tc 가 하나도 없음", where(part, n));
          break;
        }
        case "tc": {
          const ws = n.children.filter((c) => c.ns === NS.w && !RANGE_MARK.has(c.local));
          const blocks = ws.filter((c) => !is(c, "w:tcPr"));
          if (kids(n, "w:tcPr").length && !is(ws[0], "w:tcPr")) R.err("w:tcPr 가 w:tc 의 첫 요소가 아님", where(part, n));
          if (!blocks.some((c) => is(c, "w:p") || is(c, "w:tbl") || is(c, "w:sdt") || is(c, "w:customXml"))) R.err("w:tc 에 문단(w:p)이 하나도 없음 — Word 가 \"읽을 수 없는 내용\" 으로 거부", where(part, n));
          else if (!is(blocks[blocks.length - 1], "w:p") && !is(blocks[blocks.length - 1], "w:sdt") && !is(blocks[blocks.length - 1], "w:customXml")) R.err(`w:tc 의 마지막 요소가 w:p 가 아님(<${blocks[blocks.length - 1].name}>) — 표 안 표 뒤에는 빈 문단이 있어야 함`, where(part, n));
          break;
        }
        case "drawing": {
          const g = n.children.filter((c) => is(c, "wp:inline") || is(c, "wp:anchor"));
          if (g.length !== 1) R.err(`w:drawing 안에 wp:inline/wp:anchor 가 ${g.length}개(정확히 하나여야 함)`, where(part, n));
          if (!is(n.parent, "w:r")) R.err("w:drawing 이 w:r 밖에 있음", where(part, n));
          break;
        }
        case "sz": case "szCs": case "kern": {
          const v = at(n, "w:val"); if (is(n.parent, "w:rPr") || is(n.parent, "w:rPrDefault")) { if (v === undefined || !/^\d+$/.test(v) || (n.local !== "kern" && (+v < 1 || +v > 3276))) R.err(`<${n.name} w:val="${v}"> — 반 포인트 단위 정수(1~3276)여야 함`, where(part, n)); }
          break;
        }
        case "rFonts": {
          for (const a of n.attrs) if (a.ns === NS.w && !RFONTS_ATTR.has(a.local)) R.err(`w:rFonts 에 스키마에 없는 속성 ${a.name}${a.local === "csTheme" ? " (올바른 이름은 w:cstheme — 소문자 t)" : ""}`, where(part, n));
          break;
        }
        case "color": { const v = at(n, "w:val"); if (is(n.parent, "w:rPr") && (v === undefined || !/^([0-9A-Fa-f]{6}|auto)$/.test(v))) R.err(`w:color w:val 이 RRGGBB/auto 가 아님: ${v}`, where(part, n)); break; }
        case "ind": case "spacing": {
          if (is(n.parent, "w:pPr")) for (const a of n.attrs) if (a.ns === NS.w && !/Rule$|Autospacing$|Lines$|Chars$/.test(a.local) && !/^-?\d+$/.test(a.value)) R.err(`<${n.name} ${a.name}="${a.value}"> 가 정수가 아님`, where(part, n));
          if (is(n.parent, "w:pPr")) for (const a of n.attrs) if (a.ns === NS.w && /Lines$|Chars$/.test(a.local) && !/^-?\d+$/.test(a.value)) R.err(`<${n.name} ${a.name}="${a.value}"> 가 정수가 아님`, where(part, n));
          break;
        }
        case "jc": { const v = at(n, "w:val"); if (!["left", "right", "center", "both", "distribute", "start", "end", "mediumKashida", "highKashida", "lowKashida", "thaiDistribute", "numTab"].includes(v)) R.err(`w:jc 값이 이상함: ${v}`, where(part, n)); break; }
        case "bookmarkStart": {
          const id = at(n, "w:id"), nm = at(n, "w:name");
          if (id === undefined || !/^-?\d+$/.test(id)) R.err(`w:bookmarkStart w:id 가 정수가 아님: ${id}`, where(part, n));
          if (bmIds.has(id)) R.err(`w:bookmarkStart w:id 중복: ${id}`, where(part, n)); bmIds.set(id, nm);
          if (nm === undefined) R.err("w:bookmarkStart 에 w:name 이 없음", where(part, n));
          else { if (bmNames.has(nm) && nm !== "_GoBack") R.warn(`책갈피 이름 중복: ${nm}`, where(part, n)); bmNames.add(nm); if (nm.length > 40) R.warn(`책갈피 이름이 40자 넘음(Word 제한): ${nm}`, where(part, n)); }
          break;
        }
        case "bookmarkEnd": bmEnds.add(at(n, "w:id")); break;
        case "ins": case "del": case "moveFrom": case "moveTo": {
          if (is(n.parent, "w:rPr") || is(n.parent, "w:trPr") || is(n.parent, "w:numPr")) break;
          const id = at(n, "w:id"); if (id === undefined) R.err(`<${n.name}> 에 w:id 가 없음`, where(part, n));
          else { if (revIds.has(id)) R.warn(`변경 추적 w:id 중복: ${id}`, where(part, n)); revIds.set(id, 1); }
          if (!at(n, "w:author")) R.err(`<${n.name}> 에 w:author 가 없음(필수)`, where(part, n));
          break;
        }
        case "commentRangeStart": cmStart.add(at(n, "w:id")); if (!cmIds.has(at(n, "w:id"))) R.err(`w:commentRangeStart id ${at(n, "w:id")} 가 comments.xml 에 없음${hasComments ? "" : "(comments 파트 없음)"}`, where(part, n)); break;
        case "commentRangeEnd": cmEnd.add(at(n, "w:id")); if (!cmIds.has(at(n, "w:id"))) R.err(`w:commentRangeEnd id ${at(n, "w:id")} 가 comments.xml 에 없음`, where(part, n)); break;
        case "commentReference": cmRef.add(at(n, "w:id")); if (!cmIds.has(at(n, "w:id"))) R.err(`w:commentReference id ${at(n, "w:id")} 가 comments.xml 에 없음`, where(part, n)); break;
        case "footnoteReference": if (!fnIds.has(at(n, "w:id"))) R.err(`w:footnoteReference id ${at(n, "w:id")} 가 footnotes.xml 에 없음`, where(part, n)); break;
        case "endnoteReference": if (!enIds.has(at(n, "w:id"))) R.err(`w:endnoteReference id ${at(n, "w:id")} 가 endnotes.xml 에 없음`, where(part, n)); break;
        case "fldChar": { const t = at(n, "w:fldCharType"); if (t === "begin") fldBegin++; else if (t === "end") fldEnd++; else if (t !== "separate") R.err(`w:fldChar 형식이 이상함: ${t}`, where(part, n)); break; }
        case "pStyle": case "rStyle": case "tblStyle": {
          const v = at(n, "w:val"); if (styleIds.size && v && !styleIds.has(v)) R.warn(`<${n.name}> 가 없는 스타일 ${v} 를 가리킴`, where(part, n));
          break;
        }
        case "hyperlink": { const a = at(n, "w:anchor"); if (a) hyperAnchors.push([a, part, n]); if (!a && !at(n, "r:id")) R.warn("w:hyperlink 에 r:id 도 w:anchor 도 없음", where(part, n)); break; }
        case "footnote": case "endnote": case "comment": case "hdr": case "ftr": case "txbxContent": {
          if ((n.local === "footnote" || n.local === "endnote") && !(is(n.parent, "w:footnotes") || is(n.parent, "w:endnotes"))) break; // settings 의 footnotePr 등
          if (n.local === "comment" && !is(n.parent, "w:comments")) break;
          const blocks = n.children.filter((c) => c.ns === NS.w && !RANGE_MARK.has(c.local));
          if (!blocks.some((c) => is(c, "w:p") || is(c, "w:tbl") || is(c, "w:sdt"))) R.err(`<${n.name}> 에 문단이 없음`, where(part, n));
          break;
        }
      }
      // ── DrawingML · wp
      else if (n.ns === NS.wp) {
        if (n.local === "inline" || n.local === "anchor") {
          const key = "wp:" + n.local; checkOrder(R, part, n, key, DIDX[key], NS.wp, { foreignOk: true, list: DORDER[key] });
          for (const req of DREQ[key]) if (!kid(n, "wp:" + req) && !(req === "graphic" && kid(n, "a:graphic"))) R.err(`${key} 에 필수 wp:${req} 가 없음`, where(part, n));
          if (!kid(n, "a:graphic")) R.err(`${key} 에 a:graphic 이 없음`, where(part, n));
          else { const gi = n.children.indexOf(kid(n, "a:graphic")), di = n.children.indexOf(kid(n, "wp:docPr")); if (di > gi) R.err(`${key} 에서 wp:docPr 가 a:graphic 뒤에 있음`, where(part, n)); }
          if (n.local === "anchor") {
            for (const a of ["behindDoc", "locked", "layoutInCell", "allowOverlap", "relativeHeight"]) if (at(n, a) === undefined) R.err(`wp:anchor 에 필수 속성 ${a} 가 없음`, where(part, n));
            if (at(n, "simplePos") === undefined) R.warn("wp:anchor 에 simplePos 속성이 없음(Word 는 항상 씀)", where(part, n));
            const rh = at(n, "relativeHeight"); if (rh !== undefined && !/^\d+$/.test(rh)) R.err(`wp:anchor relativeHeight 가 0 이상 정수가 아님: ${rh}`, where(part, n));
            const wraps = n.children.filter((c) => c.ns === NS.wp && c.local.startsWith("wrap")); if (wraps.length !== 1) R.err(`wp:anchor 의 감싸기(wp:wrap*) 요소가 ${wraps.length}개(정확히 하나여야 함)`, where(part, n));
            for (const k of ["positionH", "positionV"]) { const p = kid(n, "wp:" + k); if (p) { if (!at(p, "relativeFrom")) R.err(`wp:${k} 에 relativeFrom 이 없음`, where(part, p)); const ch = p.children.filter((c) => c.ns === NS.wp); if (ch.length !== 1 || !["align", "posOffset", "pctPosHOffset", "pctPosVOffset"].includes(ch[0].local)) R.err(`wp:${k} 안에는 wp:align 또는 wp:posOffset 하나만 있어야 함`, where(part, p)); else if (ch[0].local === "posOffset" && !/^-?\d+$/.test(ch[0].text.trim())) R.err(`wp:posOffset 값이 정수가 아님: "${ch[0].text}"`, where(part, ch[0])); } }
          }
        } else if (n.local === "extent" || n.local === "effectExtent") {
          for (const a of n.local === "extent" ? ["cx", "cy"] : ["l", "t", "r", "b"]) { const v = at(n, a); if (v === undefined || !/^-?\d+$/.test(v) || (n.local === "extent" && (+v < 0 || +v > 27273042316900))) R.err(`wp:${n.local} ${a} 가 올바른 EMU 정수가 아님: ${v}`, where(part, n)); }
        } else if (n.local === "docPr") {
          const id = at(n, "id");
          if (id === undefined || !/^\d+$/.test(id)) R.err(`wp:docPr id 가 없거나 0 이상 정수가 아님: ${id}`, where(part, n));
          else if (docPr.has(id)) R.err(`wp:docPr id 중복: ${id} (${docPr.get(id)} 에도 있음) — 문서 전체에서 유일해야 함`, where(part, n));
          else docPr.set(id, part);
          if (at(n, "name") === undefined) R.err("wp:docPr 에 필수 속성 name 이 없음", where(part, n));
        }
      } else if (n.ns === NS.a) {
        if (n.local === "graphic") { const gd = kid(n, "a:graphicData"); if (!gd) R.err("a:graphic 에 a:graphicData 가 없음", where(part, n)); else { if (!at(gd, "uri")) R.err("a:graphicData 에 uri 가 없음", where(part, gd)); if (!gd.children.length) R.err("a:graphicData 가 비어 있음", where(part, gd)); } }
        else if (n.local === "ln") checkOrder(R, part, n, "a:ln", DIDX["a:ln"], NS.a, { list: DORDER["a:ln"], groupOnce: true });
        else if (n.local === "xfrm") { checkOrder(R, part, n, "a:xfrm", DIDX["a:xfrm"], NS.a); }
        else if (n.local === "bodyPr") checkOrder(R, part, n, "a:bodyPr", DIDX["a:bodyPr"], NS.a, { list: DORDER["a:bodyPr"], groupOnce: true });
        else if (n.local === "off" || n.local === "ext") { if (is(n.parent, "a:xfrm")) for (const a of n.local === "off" ? ["x", "y"] : ["cx", "cy"]) { const v = at(n, a); if (v === undefined || !/^-?\d+$/.test(v) || (n.local === "ext" && +v < 0)) R.err(`a:${n.local} ${a} 가 올바른 EMU 정수가 아님: ${v}`, where(part, n)); } }
        else if (n.local === "srgbClr") { const v = at(n, "val"); if (!/^[0-9A-Fa-f]{6}$/.test(v || "")) R.err(`a:srgbClr val 이 RRGGBB 가 아님: ${v}`, where(part, n)); }
        else if (n.local === "prstGeom") { if (!at(n, "prst")) R.err("a:prstGeom 에 prst 가 없음", where(part, n)); }
        else if (n.local === "blip") { const e = at(n, "r:embed"), l = at(n, "r:link"); if (!e && !l) R.warn("a:blip 에 r:embed 도 r:link 도 없음(빈 그림)", where(part, n)); }
        if (n.local === "spPr") {} // a: 네임스페이스엔 spPr 없음
      } else if (n.ns === NS.wps && n.local === "wsp") {
        checkOrder(R, part, n, "wps:wsp", DIDX["wps:wsp"], NS.wps, { list: DORDER["wps:wsp"], groupOnce: true });
        for (const req of DREQ["wps:wsp"]) if (!kid(n, "wps:" + req)) R.err(`wps:wsp 에 필수 wps:${req} 가 없음`, where(part, n));
        if (!kid(n, "wps:cNvSpPr") && !kid(n, "wps:cNvCnPr")) R.err("wps:wsp 에 wps:cNvSpPr(또는 cNvCnPr) 가 없음", where(part, n));
        const tb = kid(n, "wps:txbx"); if (tb && !kid(tb, "w:txbxContent")) R.err("wps:txbx 에 w:txbxContent 가 없음", where(part, tb));
      } else if ((n.ns === NS.wps || n.ns === NS.pic || n.ns === NS.wpg) && n.local === "spPr") {
        checkOrder(R, part, n, `${qn(n)}`, DIDX.spPr, NS.a, { list: DORDER.spPr, groupOnce: true });
      } else if (n.ns === NS.pic && ["pic", "nvPicPr", "blipFill"].includes(n.local)) {
        const key = "pic:" + n.local; checkOrder(R, part, n, key, DIDX[key], n.local === "blipFill" ? NS.a : NS.pic, { list: DORDER[key], groupOnce: true });
        if (n.local === "blipFill") { if (!kid(n, "a:blip")) R.warn("pic:blipFill 에 a:blip 이 없음", where(part, n)); }
        else for (const req of DREQ[key]) if (!kid(n, "pic:" + req)) R.err(`${key} 에 필수 pic:${req} 가 없음`, where(part, n));
      } else if (n.ns === NS.m) {
        const req = MREQ[n.local];
        if (req && !(n.local === "m" && !is(n.parent, "m:oMath") && false)) {
          if (n.local === "m" && !(n.parent && n.parent.ns === NS.m)) {} // m:m 은 수식 안에서만
          const ch = n.children.filter((c) => c.ns === NS.m && c.local !== MPR[n.local] && c.local !== "ctrlPr");
          const prIdx = n.children.findIndex((c) => is(c, "m:" + MPR[n.local]));
          if (prIdx > 0 && n.children.slice(0, prIdx).some((c) => c.ns === NS.m)) R.err(`m:${n.local} 에서 m:${MPR[n.local]} 가 첫 자식이 아님`, where(part, n));
          if (req[0].endsWith("+")) { const want = req[0].slice(0, -1); if (!ch.length || ch.some((c) => c.local !== want)) R.err(`m:${n.local} 에는 m:${want} 가 하나 이상(만) 있어야 함: [${ch.map((c) => c.local).join(",")}]`, where(part, n)); }
          else if (ch.map((c) => c.local).join(",") !== req.join(",")) R.err(`m:${n.local} 의 자식이 [${req.join(", ")}] 순서여야 함: 지금 [${ch.map((c) => c.local).join(", ")}]`, where(part, n));
        }
        if (n.local === "r" && !n.children.some((c) => is(c, "m:t") || c.ns === NS.w)) R.warn("m:r 에 m:t 가 없음", where(part, n));
      }
    }
  }
  // 이야기 사이 짝
  for (const [id] of bmIds) if (!bmEnds.has(id)) R.warn(`w:bookmarkStart id ${id} 에 짝 bookmarkEnd 가 없음`);
  for (const id of bmEnds) if (!bmIds.has(id)) R.warn(`w:bookmarkEnd id ${id} 에 짝 bookmarkStart 가 없음`);
  for (const id of cmStart) if (!cmEnd.has(id)) R.warn(`메모 ${id}: commentRangeStart 만 있고 End 없음`);
  for (const id of cmIds) if (!cmRef.has(id)) R.warn(`메모 ${id} 가 본문에서 commentReference 로 쓰이지 않음`);
  if (fldBegin !== fldEnd) R.warn(`필드 시작(begin ${fldBegin})과 끝(end ${fldEnd}) 개수가 다름`);
  for (const [a, part, n] of hyperAnchors) if (!bmNames.has(a) && !["_top"].includes(a)) R.warn(`w:hyperlink w:anchor="${a}" 책갈피가 없음`, where(part, n));
  info.docPrIds = docPr.size; info.paragraphs = 0;
  if (mainRoot) for (const n of walk(mainRoot)) if (is(n, "w:p")) info.paragraphs++;
  // 차트 파트
  for (const p of names.filter((n) => ctOf(n) === RELCT.chart)) { const r = xml.get(p); if (r && !is(r, "c:chartSpace")) R.err(`차트 파트 루트가 c:chartSpace 가 아님: <${r.name}>`, p); if (r && !kid(r, "c:chart")) R.err("c:chartSpace 에 c:chart 가 없음", p); }

  // 외부 도구
  let tmpDir = null;
  const fileOf = () => { if (typeof input === "string") return path.resolve(input); if (!tmpDir) tmpDir = fs.mkdtempSync(path.join(os.tmpdir(), "ooxml-check-")); const f = path.join(tmpDir, "in.docx"); if (!fs.existsSync(f)) fs.writeFileSync(f, buf); return f; };
  try {
    if (o.xsd) await xsdCheck(fileOf(), R, info);
    if (o.pydocx) await pydocxCheck(fileOf(), R, info);
    if (o.lo) await loCheck(fileOf(), R, info, o);
  } finally { if (tmpDir) fs.rmSync(tmpDir, { recursive: true, force: true }); }
  return finish();

  function finish() { for (const r of seen.values()) if (r.n > 1) r.list[r.i] = `${r.text} (같은 문제 ${r.n}번)`; return { errors, warnings, info }; }
}
const RFONTS_ATTR = new Set(["hint", "ascii", "hAnsi", "eastAsia", "cs", "asciiTheme", "hAnsiTheme", "eastAsiaTheme", "cstheme"]);
const RANGE_MARK = new Set(["bookmarkStart", "bookmarkEnd", "commentRangeStart", "commentRangeEnd", "moveFromRangeStart", "moveFromRangeEnd", "moveToRangeStart", "moveToRangeEnd", "permStart", "permEnd", "proofErr", "customXmlInsRangeStart", "customXmlInsRangeEnd", "customXmlDelRangeStart", "customXmlDelRangeEnd"]);
function insideTag(n, s) { for (let x = n.parent; x; x = x.parent) if (is(x, s)) return true; return false; }
function cellsOf(tr) { const out = []; for (const c of tr.children) { if (is(c, "w:tc")) out.push(c); else if (is(c, "w:sdt") || is(c, "w:customXml")) { const sc = kid(c, "w:sdtContent") || c; out.push(...kids(sc, "w:tc")); } } return out; }

// ───────────────────────── 외부 도구 ─────────────────────────
function run(cmd, args, { timeout = 120000, env } = {}) {
  return new Promise((ok) => {
    let out = "", err = "", done = false;
    let ch;
    try { ch = spawn(cmd, args, { env: env || process.env, stdio: ["ignore", "pipe", "pipe"], detached: false }); } catch (e) { return ok({ code: -1, out, err: String(e) }); }
    const t = setTimeout(() => { if (!done) { try { ch.kill("SIGKILL"); } catch { /* 이미 끝 */ } } }, timeout); // 내가 띄운 pid 만 끈다
    ch.stdout.on("data", (d) => (out += d)); ch.stderr.on("data", (d) => (err += d));
    ch.on("error", (e) => { done = true; clearTimeout(t); ok({ code: -1, out, err: String(e) }); });
    ch.on("close", (code, sig) => { done = true; clearTimeout(t); ok({ code: sig ? -1 : code, sig, out, err }); });
  });
}
export const toolsReady = () => fs.existsSync(PY) && fs.existsSync(path.join(TOOLS, "xsd", "all.xsd"));

async function xsdCheck(file, R, info) {
  if (!toolsReady()) { R.warn(`XSD 검증 건너뜀: ${PY} 또는 xsd/all.xsd 가 없음(test/ooxml-tools 준비 필요)`); return; }
  const r = await run(PY, ["-I", path.join(TOOLS, "xsd_validate.py"), file], { timeout: 180000 });
  let j; try { j = JSON.parse(r.out); } catch { R.warn(`XSD 검증 도구 실패(code ${r.code}): ${r.err.slice(-300)}`); return; }
  if (j.fatal) { R.err(`XSD: ${j.fatal}`); return; }
  info.xsd = { validated: Object.keys(j.parts).length, skipped: Object.keys(j.skipped) };
  for (const [part, v] of Object.entries(j.parts)) {
    for (const e of v.errors) R.err(`XSD(${v.schema}): ${e.msg}${e.count > 1 ? ` (같은 오류 ${e.count}번)` : ""}`, `${part}:${e.line} ${e.path || ""}`.trim());
    if (v.stripped.length) R.warn(`XSD: a:graphicData 안 스키마 없는 확장 요소는 검증 생략: ${v.stripped.slice(0, 3).join(", ")}${v.stripped.length > 3 ? " …" : ""}`, part);
  }
}
async function pydocxCheck(file, R, info) {
  if (!fs.existsSync(PY)) { R.warn("python-docx 검사 건너뜀: venv 없음"); return; }
  const r = await run(PY, ["-I", path.join(TOOLS, "pydocx_open.py"), file], { timeout: 120000 });
  let j; try { j = JSON.parse(r.out); } catch { R.err(`python-docx 도구 실패: ${r.err.slice(-300)}`); return; }
  info.pydocx = j; if (!j.ok) R.err(`python-docx 로 열리지 않음: ${j.error}`);
}
async function loCheck(file, R, info, o) {
  const soffice = o.soffice || "soffice";
  const dir = fs.mkdtempSync(path.join(os.tmpdir(), "ooxml-lo-"));
  try {
    const prof = path.join(dir, "profile");
    const src = path.join(dir, "in.docx"); fs.copyFileSync(file, src);
    const r = await run(soffice, [`-env:UserInstallation=file://${prof}`, "--headless", "--norestore", "--convert-to", "pdf", "--outdir", dir, src], { timeout: o.loTimeout || 180000 });
    const pdf = path.join(dir, "in.pdf");
    if (!fs.existsSync(pdf)) { R.err(`LibreOffice PDF 변환 실패(code ${r.code}${r.sig ? ", " + r.sig : ""}): ${(r.err || r.out).trim().slice(-300)}`); return; }
    const pi = await run("pdfinfo", [pdf], { timeout: 30000 }); const pages = +((/Pages:\s+(\d+)/.exec(pi.out) || [])[1] || 0);
    const pt = await run("pdftotext", ["-layout", pdf, "-"], { timeout: 30000 }); const chars = pt.out.replace(/\s+/g, "").length;
    info.lo = { pages, chars, text: pt.out.replace(/\s+/g, " ").trim().slice(0, 120) };
    if (!pages) R.err("LibreOffice PDF 쪽 수가 0");
    if (!chars) R.warn("LibreOffice PDF 에서 글자가 하나도 안 나옴");
  } finally { fs.rmSync(dir, { recursive: true, force: true }); }
}

// ───────────────────────── CLI ─────────────────────────
if (process.argv[1] && path.resolve(process.argv[1]) === fileURLToPath(import.meta.url)) {
  const args = process.argv.slice(2); const files = args.filter((a) => !a.startsWith("--"));
  const opts = { lo: args.includes("--lo"), pydocx: args.includes("--pydocx"), xsd: !args.includes("--no-xsd") };
  if (!files.length) { console.log("쓰기: node test/ooxml-check.mjs a.docx [b.docx …] [--lo] [--pydocx] [--no-xsd]"); process.exit(2); }
  let bad = 0;
  for (const f of files) {
    const { errors, warnings, info } = await checkDocx(f, opts);
    console.log(`\n■ ${f} — 오류 ${errors.length} · 경고 ${warnings.length} (파트 ${info.parts}, 문단 ${info.paragraphs ?? "?"}${info.xsd ? `, XSD 검증 ${info.xsd.validated}개` : ""}${info.lo ? `, LO ${info.lo.pages}쪽 ${info.lo.chars}자` : ""}${info.pydocx ? `, python-docx ${info.pydocx.ok ? `문단 ${info.pydocx.paragraphs} 표 ${info.pydocx.tables}` : "실패"}` : ""})`);
    for (const e of errors) console.log("  오류: " + e);
    for (const w of warnings) console.log("  경고: " + w);
    if (errors.length) bad++;
  }
  process.exitCode = bad ? 1 : 0;
}
