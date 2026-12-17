// docx 편집기(@eigenpal/docx-editor, Apache-2.0)를 웹뷰용 한 파일로 묶는 진입점 → window.FraxDocx
import React from "react";
import { createRoot } from "react-dom/client";
import { DocxEditor } from "@eigenpal/docx-editor-react";
import { setGoogleFontsEnabled } from "@eigenpal/docx-editor-core";
import "@eigenpal/docx-editor-react/styles.css";
import KO from "./docx-ko.json";
import { en as EN } from "@eigenpal/docx-editor-i18n";
// 라이브러리 일부(우클릭 메뉴 등)는 번역 대신 영어 기본값(en)을 바로 쓴다 → 영어 기본값 자체를 한국어로 덮는다
(function merge(dst, src) { for (const [k, v] of Object.entries(src || {})) { if (v && typeof v === "object" && dst[k] && typeof dst[k] === "object") merge(dst[k], v); else if (typeof v === "string" && k !== "_lang") dst[k] = v; } })(EN, KO);
import { NodeType } from "prosemirror-model";
import { TextSelection, NodeSelection } from "prosemirror-state";
import { parseShapeFromDrawing, isShapeDrawing } from "@eigenpal/docx-editor-core/docx";
// 읽기: 라이브러리는 w:drawing 을 모두 그림으로 읽어 도형(wps:wsp)이 빈 그림이 됐다 → 글상자가 아닌 도형은 도형으로 읽는다
const hasTag = (e, n) => e && (e.name === n || (e.elements || []).some((c) => hasTag(c, n)));
globalThis.__fxParseShape = (e) => {
  try {
    if (!isShapeDrawing(e) || hasTag(e, "wps:txbx")) return null; const sh = parseShapeFromDrawing(e); if (!sh) return null;
    // 선 끝 모양(화살촉): 라이브러리는 a:ln 의 headEnd/tailEnd 를 읽지 않는다 → 직접 읽어 outline 에 넣는다
    const ln = findTag(findTag(e, "wps:spPr"), "a:ln");
    for (const k of ["headEnd", "tailEnd"]) {
      const x = ln && (ln.elements || []).find((c) => c.name === "a:" + k), at = x && x.attributes || {};
      if (at.type && at.type !== "none") { sh.outline = sh.outline || {}; sh.outline[k] = { type: at.type, width: at.w, length: at.len }; }
    }
    return { type: "shape", shape: sh };
  } catch { return null; }
};
// 도형 안 글자: wps:txbx 도형의 모양을 읽고(rect 는 null) · 글상자를 그 모양으로 그린다
globalThis.__fxGeomOf = (spPr) => { const g = findTag(spPr, "a:prstGeom"), v = g && g.attributes && g.attributes.prst; return v && v !== "rect" ? v : null; };
globalThis.__fxTbGeom = (el, blk, frag) => {
  const g = blk.fxGeom; if (!g || g === "rect" || g === "textBox") return;
  const w = Math.max(1, frag.width || blk.width || 100), h = Math.max(1, frag.height || blk.height || 60);
  const sw = blk.outlineWidth > 0 ? blk.outlineWidth : 0, col = blk.outlineColor || "#000000";
  const dash = sw && blk.outlineStyle && blk.outlineStyle !== "solid" ? ` stroke-dasharray="${FS().dashArray(blk.outlineStyle, sw) || ""}"` : "";
  const d = FS().path(g, Math.max(1, w - sw), Math.max(1, h - sw));
  const svg = `<svg xmlns="http://www.w3.org/2000/svg" width="${w}" height="${h}" viewBox="0 0 ${w} ${h}"><path transform="translate(${sw / 2} ${sw / 2})" d="${d}" fill="${blk.fillColor || "none"}"${sw ? ` stroke="${col}" stroke-width="${sw}"${dash}` : ""}/></svg>`;
  el.style.border = "none"; el.style.backgroundColor = "transparent";
  el.style.backgroundImage = `url("data:image/svg+xml;charset=utf-8,${encodeURIComponent(svg)}")`;
  el.style.backgroundSize = "100% 100%"; el.style.backgroundRepeat = "no-repeat";
  el.classList.add("fx-geombox"); el.dataset.fxGeom = g;
};
// 고른 도형(shape) → 같은 모양·크기·색·배치의 글상자로 바꾸고 커서를 안에 둔다(Word 의 「텍스트 추가」)
const TEXT_INSET = { ellipse: 0.15, flowChartConnector: 0.15, diamond: 0.25, triangle: 0.2, star5: 0.3, hexagon: 0.12, octagon: 0.1, heart: 0.2 };
globalThis.__fxShapeAddText = (view, text = "") => {
  const { state } = view, sel = state.selection, node = sel.node;
  if (!node || node.type.name !== "shape" || FS().isLine(node.attrs.shapeType)) return false;
  const S = state.schema, a = node.attrs, tbSpec = S.nodes.textBox.spec.attrs, attrs = {};
  for (const k of Object.keys(tbSpec)) if (k in a && a[k] != null) attrs[k] = a[k];
  const k = TEXT_INSET[a.shapeType] || 0, w = a.width || 140, h = a.height || 90;
  Object.assign(attrs, { width: w, height: h, fxGeom: a.shapeType === "rect" ? null : a.shapeType, fillColor: a.fillType === "none" ? null : a.fillColor,
    outlineWidth: a.outlineColor ? (a.outlineWidth || 1) : 0, outlineColor: a.outlineColor, marginLeft: 7 + w * k, marginRight: 7 + w * k, marginTop: 4 + h * k, marginBottom: 4 + h * k, verticalAlign: "center" });
  const pa = "alignment" in S.nodes.paragraph.spec.attrs ? { alignment: "center" } : null;
  // Word 처럼 진한 채우기 위 글자는 흰색
  const hex = (attrs.fillColor || "").replace("#", ""), lum = hex.length === 6 ? (0.299 * parseInt(hex.slice(0, 2), 16) + 0.587 * parseInt(hex.slice(2, 4), 16) + 0.114 * parseInt(hex.slice(4), 16)) / 255 : 1;
  const tmarks = lum < 0.6 && S.marks.textColor ? [S.marks.textColor.create({ rgb: "FFFFFF" })] : [];
  const tb = S.nodes.textBox.create(attrs, S.nodes.paragraph.create(pa, text ? S.text(text, tmarks) : null));
  const $p = sel.$from, para = $p.parent, ppos = $p.before();
  let tr = state.tr;
  if (para.childCount === 1) tr = tr.replaceWith(ppos, ppos + para.nodeSize, tb);
  else { tr = tr.delete(sel.from, sel.to); const after = tr.mapping.map(ppos + para.nodeSize); tr = tr.insert(after, tb); }
  const at = tr.doc.resolve(Math.min(tr.doc.content.size, (para.childCount === 1 ? ppos : tr.mapping.map(ppos + para.nodeSize) - tb.nodeSize) + 2));
  try { tr = tr.setSelection(TextSelection.near(at)); } catch {}
  if (tmarks.length) tr = tr.setStoredMarks(tmarks);
  view.dispatch(tr.scrollIntoView()); view.focus();
  // 편집기가 초점을 옮기며 저장된 서식을 지우므로 한 번 더 건다
  if (tmarks.length) setTimeout(() => { if (view.state.selection.empty && view.state.selection.$from.parent.content.size === 0) view.dispatch(view.state.tr.setStoredMarks(tmarks)); }, 30);
  return true;
};
// 그림 밝기·대비: a:blip 안 a:lum(bright/contrast, 1/1000%) 또는 Word 2010 의 a14:imgEffect/a14:brightnessContrast 를 읽고, 저장은 a:lum 으로
globalThis.__fxLumOf = (blip) => {
  if (!blip) return null;
  const lum = findTag(blip, "a:lum") || findTag(blip, "a14:brightnessContrast"), at = lum && lum.attributes || {};
  const b = Math.round((+at.bright || 0) / 1000), c = Math.round((+at.contrast || 0) / 1000);
  return b || c ? { bright: b, contrast: c } : null;
};
globalThis.__fxLumXml = (l) => (l && (l.bright || l.contrast) ? `<a:lum${l.bright ? ` bright="${Math.round(l.bright * 1000)}"` : ""}${l.contrast ? ` contrast="${Math.round(l.contrast * 1000)}"` : ""}/>` : "");
// 화면: Word(DrawingML a:lum)와 같은 계산 — 색 값 c(0~1)마다 c' = (c − 0.5)·k + 0.5 + bright, k = contrast ≥ 0 ? 1/(1 − contrast) : 1 + contrast (값은 0~1 로 자름).
// LibreOffice 의 OOXML 그림 밝기·대비(BitmapEx::Adjust)도 같은 식이다. SVG feComponentTransfer(linear) 로 그린다(CSS brightness/contrast 근사 대신)
const lumParams = (l) => {
  const b = Math.max(-100, Math.min(100, (l && l.bright) || 0)) / 100, c = Math.max(-100, Math.min(100, (l && l.contrast) || 0)) / 100;
  const k = c >= 0 ? 1 / Math.max(1 / 128, 1 - c) : 1 + c;
  return { slope: +k.toFixed(6), intercept: +(0.5 - 0.5 * k + b).toFixed(6) };
};
const lumId = (l) => `fxlum_${Math.round(((l && l.bright) || 0) * 10)}_${Math.round(((l && l.contrast) || 0) * 10)}`.replace(/-/g, "m");
globalThis.__fxLumParams = lumParams;
globalThis.__fxLumFilter = (l) => {
  const { slope, intercept } = lumParams(l), f = (c) => `<feFunc${c} type="linear" slope="${slope}" intercept="${intercept}"/>`;
  return `<filter id="${lumId(l)}" color-interpolation-filters="sRGB" x="0" y="0" width="100%" height="100%"><feComponentTransfer>${f("R")}${f("G")}${f("B")}</feComponentTransfer></filter>`;
};
globalThis.__fxLumCss = (l) => {
  if (!l || !(l.bright || l.contrast)) return "";
  const id = lumId(l);
  if (!document.getElementById(id)) {
    let box = document.getElementById("fxlum-defs");
    if (!box) { box = document.createElementNS("http://www.w3.org/2000/svg", "svg"); box.id = "fxlum-defs"; box.setAttribute("aria-hidden", "true"); box.style.cssText = "position:absolute;width:0;height:0;overflow:hidden"; box.innerHTML = "<defs></defs>"; document.body.append(box); }
    box.firstChild.insertAdjacentHTML("beforeend", globalThis.__fxLumFilter(l));
  }
  // 종이 어둡게: 쪽이 뒤집히므로 그림은 밝기·대비를 건 뒤 한 번 더 뒤집는다(--fxd-inv, docx.css). 그 밖에는 빈 값
  return `url(#${id}) var(--fxd-inv, )`;
};
// 스타일 이름 한국어(한국어 Word 의 표시 이름). 모르는 이름은 그대로
const STYLE_KO = { "normal": "표준", "normal text": "표준", "no spacing": "간격 없음", "title": "제목", "subtitle": "부제", "quote": "인용", "intense quote": "강한 인용",
  "list paragraph": "목록 단락", "caption": "캡션", "toc heading": "목차 제목", "header": "머리글", "footer": "바닥글", "body text": "본문", "list": "목록",
  "list bullet": "글머리 기호", "list number": "번호 매기기", "list continue": "목록 계속", "macro": "매크로 텍스트", "footnote text": "각주 텍스트", "endnote text": "미주 텍스트",
  "table of figures": "그림 목차", "bibliography": "참고 문헌", "intense emphasis": "강한 강조", "emphasis": "강조", "strong": "굵게", "subtle emphasis": "약한 강조",
  "book title": "책 제목", "plain text": "일반 텍스트", "balloon text": "풍선 도움말 텍스트", "annotation text": "메모 텍스트", "hyperlink": "하이퍼링크", "index heading": "색인 제목" };
globalThis.__fxStyleName = (name, shown) => {
  const n = String(name || "").trim().toLowerCase();
  let m = /^(heading|toc|list bullet|list number|list continue|list|body text|index) ?(\d)$/.exec(n);
  if (m) return ({ heading: "제목", toc: "목차", index: "색인" }[m[1]] || STYLE_KO[m[1]]) + " " + m[2];
  return STYLE_KO[n] || shown || name;
};
// 저장 직전: 편집기 상태 문서(__fxPS.doc)의 머리말·꼬리말·관계·머리말 참조를 저장할 문서에 옮긴다. 처음과 달라졌으면 전체 저장
const hfJson = (pk) => { try { return JSON.stringify([...(pk.headers || new Map()).entries(), ...(pk.footers || new Map()).entries()].map(([k, v]) => [k, v.content])); } catch { return ""; } };
globalThis.__fxHfSnapOf = hfJson;
globalThis.__fxSyncPkg = (v) => {
  const d = globalThis.__fxPS && globalThis.__fxPS.doc; if (!d || !d.package || !v || !v.package) return;
  const src = d.package, dst = v.package;
  if (globalThis.__fxHfSnap != null && hfJson(src) !== globalThis.__fxHfSnap) globalThis.__fxFullSave = true;
  dst.headers = src.headers; dst.footers = src.footers;
  if (src.relationships) dst.relationships = src.relationships;
  const sf = src.document && src.document.finalSectionProperties, df = dst.document && dst.document.finalSectionProperties;
  if (sf && df) { df.headerReferences = sf.headerReferences; df.footerReferences = sf.footerReferences; if (sf.titlePg != null) df.titlePg = sf.titlePg; }
};
// 문단 스타일의 개요 수준(목차용): basedOn 을 따라 올라가며 pPr.outlineLevel 을 찾는다. 없으면 null
globalThis.__fxOutlineOf = (id) => {
  const st = globalThis.__fxPS && globalThis.__fxPS.doc && globalThis.__fxPS.doc.package.styles; if (!st) return null;
  const list = Array.isArray(st.styles) ? st.styles : Object.values(st.styles || {});
  for (let k = 0, cur = id; cur && k < 10; k++) {
    const s = list.find((x) => x.styleId === cur); if (!s) return null;
    const o = s.pPr && s.pPr.outlineLevel; if (o != null && o >= 0 && o <= 8) return o;
    cur = s.basedOn;
  }
  return null;
};
function findTag(e, n) { if (!e) return null; if (e.name === n) return e; for (const c of e.elements || []) { const r = findTag(c, n); if (r) return r; } return null; }
// 도형도 그림처럼 고르고 크기를 바꾼다(묶을 때 편집기 코드의 image 조건을 __fxImg 로 바꿈)
Object.defineProperty(NodeType.prototype, "__fxImg", { get() { return this.name === "image" || this.name === "shape"; } });
import { pageSetupDialog, cropDialog, uncrop } from "./docx-dialogs.mjs";
import { startCrop, stopCrop } from "./docx-crop.mjs";
import * as PERF from "./docx-perf.mjs";
import "./docx-cols.mjs";
import { mathRun, mathDialog, latexOf, mathSz, mathMarks } from "./docx-math.mjs";
import { startSpell } from "./docx-spell.mjs";
import * as TOOLS from "./docx-tools.mjs";
import { aiAdapter, tableSel, tableRows } from "./docx-ai.mjs";
globalThis.__fxMathRun = mathRun;
// 수식 넣기(도구 줄 「수식」) · 고치기(수식을 두 번 누르기)
globalThis.__fxMathSz = mathSz; globalThis.__fxMathMarks = mathMarks;
globalThis.__fxMath = {
  async insert(view) {
    const r = await mathDialog({ title: "수식 넣기" }); if (!r || !view) return;
    const n = view.state.schema.nodes.math.create({ display: r.display ? "block" : "inline", ommlXml: r.omml, plainText: r.plainText });
    view.dispatch(view.state.tr.replaceSelectionWith(n).scrollIntoView()); view.focus();
  },
  async edit(view, pos) {
    const node = view.state.doc.nodeAt(pos); if (!node || node.type.name !== "math") return false;
    const r = await mathDialog({ title: "수식 고치기", latex: latexOf(node.attrs.ommlXml) || node.attrs.plainText || "", display: node.attrs.display === "block" });
    if (!r) return true;
    const cur = view.state.doc.nodeAt(pos); if (!cur || cur.type.name !== "math") return true;
    view.dispatch(view.state.tr.setNodeMarkup(pos, undefined, { ...cur.attrs, display: r.display ? "block" : "inline", ommlXml: r.omml, plainText: r.plainText })); view.focus();
    return true;
  },
};
// 쪽 설정(파일 ▸ 페이지 설정): 우리 대화 상자 → 마지막 구역(finalSectionProperties) + 문서 전체면 중간 구역들(문단의 _sectionProperties)도
globalThis.__fxOpenPageSetup = async () => {
  globalThis.__fxFlushDoc(); await new Promise((r) => setTimeout(r, 0));
  const ps = globalThis.__fxPS; if (!ps || !ps.doc || ps.readOnly) return;
  const fin = ps.doc.package.document.finalSectionProperties || {};
  const r = await pageSetupDialog(fin); if (!r) return;
  const view = globalThis.__fxDocxView;
  if (r.scope === "all" && view) {
    const tr = view.state.tr; let n = 0;
    view.state.doc.descendants((node, pos) => { if (node.attrs && node.attrs._sectionProperties) { tr.setNodeMarkup(pos, undefined, { ...node.attrs, _sectionProperties: { ...node.attrs._sectionProperties, ...r.props } }); n++; } });
    if (n) view.dispatch(tr);
  }
  globalThis.__fxPS.apply(r.props);
  globalThis.__fxSectEdit = r;   // 저장 때 sectPr XML 에 직접 반영(라이브러리 선택 저장은 구역 속성 바뀜을 못 본다)
};
// 세로 눈금자(공용 lib/fxruler.js)로 위·아래 여백을 끌었을 때: 마지막 구역의 그 값만 바꾼다(dpx = 96dpi px, 1px = 15 twips)
globalThis.__fxSetPageMargin = (which, dpx) => {
  globalThis.__fxFlushDoc();
  const ps = globalThis.__fxPS; if (!ps || !ps.doc || ps.readOnly) return null;
  const fin = ps.doc.package.document.finalSectionProperties || {}, key = which === "top" ? "marginTop" : "marginBottom";
  const h = fin.pageHeight || 16838, other = which === "top" ? (fin.marginBottom ?? 1440) : (fin.marginTop ?? 1440);
  const v = Math.max(0, Math.min(h - other - 720, Math.round((fin[key] ?? 1440) + dpx * 15)));
  ps.apply({ [key]: v });
  // 저장용 구역 고침: 앞서 쪽 설정 창으로 고친 것이 있으면 거기에 더하고, 없으면 그 값만(marginsOnly)
  const prev = globalThis.__fxSectEdit;
  globalThis.__fxSectEdit = prev ? { ...prev, props: { ...prev.props, [key]: v } } : { scope: "last", props: { marginsOnly: true, [key]: v } };
  return v;
};
// 문서 모델 되돌리기를 타자가 멈춘 뒤로 미룬다(build-docx.mjs 패치). flush 는 저장·쪽 설정 직전에
let docTimer = 0, docJob = null;
// 쪽 배치 뒤 굴림 되돌리기 전에: 찍어 둔 뒤 굴림 자리가 바뀌었으면(사용자가 굴림 · 커서 따라 굴림) 그대로 둔다. 쪽이 줄어 아래 끝에 잘린 것은 되돌린다
globalThis.__fxUserScrolled = (snap, el) => {
  const pre = snap.fxPre; if (pre == null || !el) return false;
  const cur = el.scrollTop, max = el.scrollHeight - el.clientHeight;
  if (Math.abs(cur - pre) <= 1) return false;
  if (cur < pre && cur >= max - 1) return false;
  return true;
};
globalThis.__fxDebDoc = (fn) => { docJob = fn; clearTimeout(docTimer); docTimer = setTimeout(() => { globalThis.__fxDocMemoOn = true; try { globalThis.__fxFlushDoc(); } finally { globalThis.__fxDocMemoOn = false; } }, 250); };
globalThis.__fxFlushDoc = () => { clearTimeout(docTimer); const f = docJob; docJob = null; if (f) f(); };
// 인터넷 없이: 구글 글꼴 받기를 끈다(문서 글꼴은 PC 에 있는 것으로 그림)
setGoogleFontsEnabled(false);

// ---- 도형 → SVG 그림 (쪽 화면에 그릴 때만; 저장은 원래 도형 XML). 모양·색 견본·선 목록은 공용(lib/fxshape.js, app 이 먼저 읽음)
const FS = () => globalThis.FxShape;
const esc = (s) => String(s).replace(/[<>&"]/g, (c) => ({ "<": "&lt;", ">": "&gt;", "&": "&amp;", '"': "&quot;" })[c]);
// 도형 배치 값: 파일 모델(EMU) ↔ 편집 노드(px)
const EMU = 9525;
globalThis.__fxShapeWrapIn = (e) => {
  const w = e.wrap || {}, t = w.type || "inline", o = {};
  o.wrapType = t;
  o.displayMode = t === "inline" ? "inline" : t === "topAndBottom" ? "block" : "float";
  for (const [k, m] of [["distT", "distTop"], ["distB", "distBottom"], ["distL", "distLeft"], ["distR", "distRight"]]) if (w[k] != null) o[m] = w[k] / EMU;
  if (w.wrapText) o.wrapText = w.wrapText;
  if (e.outline && e.outline.headEnd) o.headEnd = e.outline.headEnd;
  if (e.outline && e.outline.tailEnd) o.tailEnd = e.outline.tailEnd;
  const p = e.position;
  if (p && p.horizontal && p.vertical) o.position = {
    horizontal: { relativeTo: p.horizontal.relativeTo, align: p.horizontal.alignment, posOffset: p.horizontal.posOffset },
    vertical: { relativeTo: p.vertical.relativeTo, align: p.vertical.alignment, posOffset: p.vertical.posOffset },
  };
  return o;
};
globalThis.__fxShapeWrapOut = (e, n) => {
  const w = { type: e.wrapType || "inline" };
  for (const [k, m] of [["distT", "distTop"], ["distB", "distBottom"], ["distL", "distLeft"], ["distR", "distRight"]]) if (e[m] != null) w[k] = Math.round(e[m] * EMU);
  if (e.wrapText) w.wrapText = e.wrapText;
  n.wrap = w;
  for (const k of ["headEnd", "tailEnd"]) if (e[k] && e[k].type && e[k].type !== "none") { n.outline = n.outline || { width: 12700, color: { rgb: "000000" } }; n.outline[k] = e[k]; }
  if (e.transform) {
    const u = {}, m = String(e.transform).match(/rotate\(([-\d.]+)deg\)/);
    if (m) u.rotation = parseFloat(m[1]);
    if (String(e.transform).includes("scaleX(-1)")) u.flipH = true;
    if (String(e.transform).includes("scaleY(-1)")) u.flipV = true;
    if (u.rotation || u.flipH || u.flipV) n.transform = u;
  }
  const p = e.position;
  if (p && p.horizontal && p.vertical) n.position = {
    horizontal: { relativeTo: p.horizontal.relativeTo || "column", alignment: p.horizontal.align, posOffset: p.horizontal.posOffset },
    vertical: { relativeTo: p.vertical.relativeTo || "paragraph", alignment: p.vertical.align, posOffset: p.vertical.posOffset },
  };
};
globalThis.__fxShapeAsImage = (a) => {
  const w = Math.max(1, a.width || 100), h = Math.max(1, a.height || 80);
  const t = a.shapeType && a.shapeType !== "textBox" ? a.shapeType : "rect", isLine = FS().isLine(t);
  const sw = a.outlineColor ? Math.max(0, a.outlineWidth == null ? 1 : a.outlineWidth) : 0;
  let fill = isLine ? "none" : (a.fillColor || (a.fillType === "none" ? "none" : "#4472C4")), defs = "";
  if (!isLine && a.fillType === "gradient" && Array.isArray(a.gradientStops) && a.gradientStops.length) {
    defs = `<defs><linearGradient id="g" gradientTransform="rotate(${a.gradientAngle || 0} .5 .5)">${a.gradientStops.map((s) => `<stop offset="${Math.round((s.position || 0) / 1000)}%" stop-color="${esc(s.color)}"/>`).join("")}</linearGradient></defs>`;
    fill = "url(#g)";
  }
  const dash = a.outlineStyle && FS().dashArray(a.outlineStyle, sw);
  if (isLine) {
    const w = a.width == null ? 100 : Math.max(0, a.width), h = a.height == null ? 0 : a.height < 1 ? 0 : a.height;
    // 선: 굵기·화살촉만큼 둘레를 넓혀 그린다(높이 0 인 가로선도 보이게). 화살촉은 선 방향으로 직접 그린다
    const marks = [arrowHead(a.headEnd, 0, 0, w, h, sw), arrowHead(a.tailEnd, w, h, 0, 0, sw)];
    const pad = Math.max(sw / 2 + 1, ...marks.map((m) => m.r + 1)), W = w + 2 * pad, H = h + 2 * pad;
    const stroke = esc(a.outlineColor || "#000000");
    const cut = (m, x, y, x2, y2) => { if (!m.back) return [x, y]; const L = Math.hypot(x2 - x, y2 - y) || 1; return [x + (x2 - x) / L * m.back, y + (y2 - y) / L * m.back]; };
    const p0 = cut(marks[0], 0, 0, w, h), p1 = cut(marks[1], w, h, 0, 0);
    const d = t === "line" || t === "straightConnector1" || t === "arrowLine" ? `M${p0[0]} ${p0[1]}L${p1[0]} ${p1[1]}` : FS().path(t, w, h);
    const svg = `<svg xmlns="http://www.w3.org/2000/svg" width="${W}" height="${H}" viewBox="${-pad} ${-pad} ${W} ${H}"><path d="${d}" fill="none" stroke="${stroke}" stroke-width="${Math.max(sw, 0.75)}" ${dash ? `stroke-dasharray="${dash}"` : ""}/>${marks.map((m) => m.svg(stroke)).join("")}</svg>`;
    return { ...a, width: W, height: H, src: "data:image/svg+xml;charset=utf-8," + encodeURIComponent(svg), alt: a.shapeType };
  }
  const pad = sw / 2 + 0.5;
  const svg = `<svg xmlns="http://www.w3.org/2000/svg" width="${w}" height="${h}" viewBox="${-pad} ${-pad} ${w + 2 * pad} ${h + 2 * pad}" preserveAspectRatio="none">${defs}<path d="${FS().path(t, w, h)}" fill="${esc(fill)}" stroke="${sw ? esc(a.outlineColor) : "none"}" stroke-width="${sw}" ${dash ? `stroke-dasharray="${dash}"` : ""}/></svg>`;
  return { ...a, src: "data:image/svg+xml;charset=utf-8," + encodeURIComponent(svg), alt: a.shapeType };
};
// 화살촉 하나: 끝점 (x,y), 선은 (x2,y2) 쪽으로 간다. 크기는 Word 처럼 선 굵기 배수(sm 2 · med 3 · lg 5)
const ARROW_SZ = { sm: 2, med: 3, lg: 5 };
function arrowHead(end, x, y, x2, y2, sw) {
  const none = { r: 0, back: 0, svg: () => "" };
  if (!end || !end.type || end.type === "none") return none;
  const lw = Math.max(sw, 0.75), L = Math.max(ARROW_SZ[end.length] || 3, 2) * lw + 3, W2 = (Math.max(ARROW_SZ[end.width] || 3, 2) * lw + 3) / 2;
  const ang = Math.atan2(y2 - y, x2 - x), ux = Math.cos(ang), uy = Math.sin(ang), px = -uy, py = ux;
  const pt = (a, b) => `${(x + ux * a + px * b).toFixed(2)} ${(y + uy * a + py * b).toFixed(2)}`;
  const r = Math.max(L, W2);
  switch (end.type) {
    case "triangle": return { r, back: L * 0.8, svg: (c) => `<path d="M${pt(0, 0)}L${pt(L, W2)}L${pt(L, -W2)}Z" fill="${c}"/>` };
    case "stealth": return { r, back: L * 0.5, svg: (c) => `<path d="M${pt(0, 0)}L${pt(L, W2)}L${pt(L * 0.6, 0)}L${pt(L, -W2)}Z" fill="${c}"/>` };
    case "arrow": return { r, back: 0, svg: (c) => `<path d="M${pt(L, W2)}L${pt(0, 0)}L${pt(L, -W2)}" fill="none" stroke="${c}" stroke-width="${lw}" stroke-linejoin="miter"/>` };
    case "diamond": return { r, back: L / 2, svg: (c) => `<path d="M${pt(-L / 2, 0)}L${pt(0, W2)}L${pt(L / 2, 0)}L${pt(0, -W2)}Z" fill="${c}"/>` };
    case "oval": return { r, back: 0, svg: (c) => `<ellipse cx="${x}" cy="${y}" rx="${L / 2}" ry="${W2}" transform="rotate(${ang * 180 / Math.PI} ${x} ${y})" fill="${c}"/>` };
    default: return none;
  }
}
const arrowIcon = (v, head) => { const m = arrowHead(v === "none" ? null : { type: v }, head ? 4 : 32, 8, head ? 32 : 4, 8, 1.5); return `<svg width="36" height="16" viewBox="0 0 36 16" style="color:var(--fx-text,#202124)"><path d="M4 8H32" stroke="currentColor" stroke-width="1.5"/>${m.svg("currentColor")}</svg>`; };
const ARROWS = [["none", "없음"], ["triangle", "삼각형"], ["stealth", "날렵한 화살촉"], ["arrow", "열린 화살촉"], ["oval", "원"], ["diamond", "마름모"]];
// ---- 도구 줄에 덧붙이는 「도형」 「글상자」 「차트」 단추와, 도형을 골랐을 때 채우기·선 (목록은 공용 FxShape) ----
const SHAPES = () => FS().MENU;   // 「화살표 선」은 선(line) + 끝 화살촉(tailEnd)으로 넣는다
const icon = (t) => React.createElement("span", { dangerouslySetInnerHTML: { __html: FS().icon(t, 20) } });
function Pop({ label, title, children, width }) {
  const [open, setOpen] = React.useState(false);
  const ref = React.useRef(null);
  React.useEffect(() => { if (!open) return; const f = (e) => { if (ref.current && !ref.current.contains(e.target)) setOpen(false); }; document.addEventListener("mousedown", f, true); return () => document.removeEventListener("mousedown", f, true); }, [open]);
  return React.createElement("span", { ref, className: "fxd-pop" },
    React.createElement("button", { type: "button", className: "fxd-btn" + (open ? " on" : ""), title, onMouseDown: (e) => e.preventDefault(), onClick: () => setOpen(!open) }, label, " ▾"),
    open && React.createElement("div", { className: "fxd-menu", style: width ? { width } : null, onClick: () => setOpen(false) }, children));
}
function Extra({ getView }) {
  const [, tick] = React.useState(0);
  React.useEffect(() => { const t = setInterval(() => tick((x) => x + 1), 400); return () => clearInterval(t); }, []);
  const v = getView();
  const sel = v && v.state.selection, node = sel && sel.node && sel.node.type.name === "shape" ? sel.node : null;
  const insertShape = (t) => {
    const view = getView(); if (!view) return;
    const isLine = t === "line" || t === "arrowLine";
    const n = view.state.schema.nodes.shape.create({ shapeType: isLine ? "line" : t, width: isLine ? 160 : 140, height: isLine ? 0.01 : 90, fillColor: isLine ? null : "#4472C4", fillType: isLine ? "none" : "solid", outlineColor: isLine ? "#000000" : "#2F528F", outlineWidth: isLine ? 1.5 : 1,
      tailEnd: t === "arrowLine" ? { type: "triangle", width: "med", length: "med" } : null });
    view.dispatch(view.state.tr.replaceSelectionWith(n).scrollIntoView()); view.focus();
  };
  const insertTextBox = () => {
    const view = getView(); if (!view) return;
    const s = view.state.schema, tb = s.nodes.textBox;
    if (!tb) return;
    const n = tb.create({ width: 220, height: 80, outlineColor: "#000000", outlineWidth: 1 }, s.nodes.paragraph.create(null, s.text("글상자")));
    view.dispatch(view.state.tr.replaceSelectionWith(n).scrollIntoView()); view.focus();
  };
  const img = sel && sel.node && sel.node.type.name === "image" ? sel.node : null;
  const setImg = (patch) => { const view = getView(); if (!view || !img) return; const pos = view.state.selection.from; const tr = view.state.tr.setNodeMarkup(pos, undefined, { ...img.attrs, ...patch }); tr.setSelection(NodeSelection.create(tr.doc, pos)); view.dispatch(tr); };
  const setAttr = (patch) => {
    const view = getView(); if (!view || !node) return;
    const pos = view.state.selection.from;
    view.dispatch(view.state.tr.setNodeMarkup(pos, undefined, { ...node.attrs, ...patch }));
  };
  const swatches = (fn, none) => React.createElement("div", { className: "fxd-sw" },
    none && React.createElement("span", { className: "fxd-none", title: "없음", onClick: () => fn(null) }, "없음"),
    FS().COLORS.map((c) => React.createElement("span", { key: c, title: c, style: { background: c }, onClick: () => fn(c) })));
  return React.createElement("span", { className: "fxd-extra" },
    React.createElement(Pop, { label: "도형", title: "도형 넣기", width: 236 },
      React.createElement("div", { className: "fxd-grid" }, SHAPES().map(([t, n]) => React.createElement("button", { key: t, type: "button", className: "fxd-shape", title: n, onMouseDown: (e) => e.preventDefault(), onClick: () => insertShape(t) }, icon(t))))),
    React.createElement("button", { type: "button", className: "fxd-btn", title: "글상자 넣기", onMouseDown: (e) => e.preventDefault(), onClick: insertTextBox }, "글상자"),
    React.createElement("button", { type: "button", className: "fxd-btn fxd-spellbtn" + (globalThis.__fxSpell && globalThis.__fxSpell.on ? " on" : ""), title: globalThis.__fxSpell && globalThis.__fxSpell.on ? `맞춤법 검사 켜짐 — 틀린 곳 ${globalThis.__fxSpell.errors.length}개 (우클릭으로 고치기). 누르면 끔` : "맞춤법 검사 꺼짐 — 누르면 켬", onMouseDown: (e) => e.preventDefault(), onClick: () => { globalThis.__fxSpell && globalThis.__fxSpell.toggle(); tick((x) => x + 1); } }, "맞춤법"),
    React.createElement("button", { type: "button", className: "fxd-btn fxd-painter" + (globalThis.__fxPainter && globalThis.__fxPainter.on ? " on" : ""), title: "서식 복사 — 누르고 칠할 곳을 고른다. 두 번 누르면 계속 칠하기(Esc 로 끝)",
      onMouseDown: (e) => e.preventDefault(), onClick: (e) => { const p = globalThis.__fxPainter, v = getView(); if (!p || !v) return; if (e.detail >= 2) p.dbl(v); else p.click(v); tick((x) => x + 1); } }, "서식 복사"),
    React.createElement(Pop, { label: "도구", title: "각주·미주, 책갈피, 쪽 번호, 기호, 날짜, 단어 수", width: 170 },
      React.createElement("button", { type: "button", className: "fxd-item fxd-note", onMouseDown: (e) => e.preventDefault(), onClick: () => TOOLS.insertNote(getView()) }, "각주 · 미주 넣기…"),
      React.createElement("button", { type: "button", className: "fxd-item fxd-bookmark", onMouseDown: (e) => e.preventDefault(), onClick: () => getView() && TOOLS.bookmarkDialog(getView()) }, "책갈피…"),
      React.createElement("button", { type: "button", className: "fxd-item fxd-pagenum", onMouseDown: (e) => e.preventDefault(), onClick: () => TOOLS.insertPageNumber(() => globalThis.__fxDocxHandle && globalThis.__fxDocxHandle.ref.current && globalThis.__fxDocxHandle.ref.current.getEditorRef()) }, "쪽 번호…"),
      React.createElement("button", { type: "button", className: "fxd-item fxd-symbol", onMouseDown: (e) => e.preventDefault(), onClick: () => getView() && TOOLS.symbolDialog(getView()) }, "기호…"),
      React.createElement("button", { type: "button", className: "fxd-item fxd-datetime", onMouseDown: (e) => e.preventDefault(), onClick: () => getView() && TOOLS.dateDialog(getView()) }, "날짜와 시간…"),
      React.createElement("button", { type: "button", className: "fxd-item fxd-tocupdate", title: "목차의 제목·쪽 번호를 지금 쪽 배치대로 다시 매깁니다 (F9)", onMouseDown: (e) => e.preventDefault(), onClick: () => getView() && TOOLS.updateToc(getView()) }, "목차 업데이트"),
      React.createElement("button", { type: "button", className: "fxd-item fxd-wordcount", onMouseDown: (e) => e.preventDefault(), onClick: () => getView() && TOOLS.wordCount(getView(), document.querySelectorAll(".layout-page").length) }, "단어 수…")),
    React.createElement("button", { type: "button", className: "fxd-btn", title: "수식 넣기 (LaTeX 입력, 수식을 두 번 누르면 고치기)", onMouseDown: (e) => e.preventDefault(), onClick: () => globalThis.__fxMath.insert(getView()) }, "수식"),
    React.createElement("button", { type: "button", className: "fxd-btn", title: "차트 넣기 (차트를 두 번 누르면 데이터 고치기)", onMouseDown: (e) => e.preventDefault(), onClick: () => globalThis.__fxDocxActions && globalThis.__fxDocxActions.insertChart() }, "차트"),
    // 어두운 화면에서만: 「종이 밝게/어둡게」(공통 도구 줄 #top 을 워드는 안 써서 여기에 둔다)
    globalThis.Fx && Fx.theme.dark && React.createElement("button", { type: "button", className: "fxd-btn fxd-paperbtn", "data-paper": Fx.theme.paper ? "1" : "0", title: Fx.theme.paper ? "화이트 테마 — 문서를 흰 바탕으로 봅니다(저장·인쇄는 늘 흰 바탕)" : "다크 테마 — 문서도 어둡게 봅니다(그림은 원래 색)",
      onMouseDown: (e) => e.preventDefault(), onClick: () => { Fx.paperToggle(); tick((x) => x + 1); } }, Fx.theme.paper ? "☀ 화이트 테마" : "☾ 다크 테마"),
    img && React.createElement("button", { type: "button", className: "fxd-btn fxd-cropbtn", title: "자르기 — 검은 손잡이를 끌어 자릅니다(Enter·Esc 로 끝)", onMouseDown: (e) => e.preventDefault(), onClick: () => startCrop(getView, (m) => globalThis.__fxLog && globalThis.__fxLog(m)) }, "자르기"),
    img && React.createElement(Pop, { label: "그림", title: "그림 밝기·대비·자르기", width: 250 },
      ["bright", "contrast"].map((k) => React.createElement(React.Fragment, { key: k },
        React.createElement("div", { className: "fxd-sub" }, k === "bright" ? "밝기" : "대비"),
        React.createElement("div", { className: "fxd-lum" }, [-40, -20, 0, 20, 40].map((v) => React.createElement("button", { key: v, type: "button", "data-lum": k + ":" + v,
          className: "fxd-lumbtn" + ((((img.attrs.fxLum || {})[k]) || 0) === v ? " on" : ""), onMouseDown: (e) => e.preventDefault(),
          onClick: () => { const l = { bright: 0, contrast: 0, ...(img.attrs.fxLum || {}), [k]: v }; setImg({ fxLum: l.bright || l.contrast ? l : null }); } }, (v > 0 ? "+" : "") + v + "%"))))),
      React.createElement("div", { className: "fxd-sub" }, "자르기"),
      React.createElement("button", { type: "button", className: "fxd-item fxd-crop", onMouseDown: (e) => e.preventDefault(), onClick: () => { stopCrop(); cropDialog(img.attrs).then((r) => r && setImg(r)); } }, "자르기 (숫자)…"),
      React.createElement("button", { type: "button", className: "fxd-item fxd-imgreset", onMouseDown: (e) => e.preventDefault(), onClick: () => setImg({ fxLum: null, ...uncrop(img.attrs) }) }, "원래대로(밝기·대비·자르기)")),
    node && !FS().isLine(node.attrs.shapeType) && React.createElement("button", { type: "button", className: "fxd-btn fxd-addtext", title: "도형에 글 넣기(도형을 두 번 눌러도 됨)", onMouseDown: (e) => e.preventDefault(), onClick: () => globalThis.__fxShapeAddText(getView()) }, "글 넣기"),
    node && React.createElement(Pop, { label: "채우기", title: "도형 채우기 색" }, swatches((c) => setAttr(c ? { fillColor: c, fillType: "solid" } : { fillColor: null, fillType: "none" }), true)),
    node && React.createElement(Pop, { label: "선", title: "도형 선 색·굵기·종류", width: 236 },
      swatches((c) => setAttr(c ? { outlineColor: c, outlineWidth: node.attrs.outlineWidth || 1 } : { outlineColor: null, outlineWidth: 0 }), true),
      React.createElement("div", { className: "fxd-sub" }, "굵기"),
      React.createElement("div", { className: "fxd-rows" }, FS().WIDTHS.map((pt) => React.createElement("button", { key: pt, type: "button", className: "fxd-row" + (Math.abs((node.attrs.outlineWidth || 0) - pt * 4 / 3) < 0.05 ? " on" : ""), onMouseDown: (e) => e.preventDefault(), onClick: () => setAttr({ outlineWidth: pt * 4 / 3, outlineColor: node.attrs.outlineColor || "#000000" }) },
        React.createElement("span", null, pt + "pt"), React.createElement("i", { style: { borderTopWidth: Math.max(1, pt * 4 / 3) } })))),
      React.createElement("div", { className: "fxd-sub" }, "종류"),
      React.createElement("div", { className: "fxd-rows" }, FS().DASHES.map(([v, n]) => React.createElement("button", { key: v, type: "button", className: "fxd-row" + ((node.attrs.outlineStyle || "solid") === v ? " on" : ""), onMouseDown: (e) => e.preventDefault(), onClick: () => setAttr({ outlineStyle: v, outlineColor: node.attrs.outlineColor || "#000000", outlineWidth: node.attrs.outlineWidth || 1 }) },
        React.createElement("span", null, n), React.createElement("i", { style: { borderTopStyle: v === "solid" ? "solid" : v === "sysDot" ? "dotted" : "dashed", borderTopWidth: 2 } })))),
      FS().isLine(node.attrs.shapeType) && ["headEnd", "tailEnd"].map((k) => React.createElement(React.Fragment, { key: k },
        React.createElement("div", { className: "fxd-sub" }, k === "headEnd" ? "시작 화살촉" : "끝 화살촉"),
        React.createElement("div", { className: "fxd-arrows" }, ARROWS.map(([v, n]) => React.createElement("button", { key: v, type: "button", title: n, "data-arrow": k + ":" + v,
          className: "fxd-arrow" + (((node.attrs[k] && node.attrs[k].type) || "none") === v ? " on" : ""), onMouseDown: (e) => e.preventDefault(),
          onClick: () => setAttr({ [k]: v === "none" ? null : { type: v, width: "med", length: "med" }, outlineColor: node.attrs.outlineColor || "#000000", outlineWidth: node.attrs.outlineWidth || 1 }) },
          React.createElement("span", { dangerouslySetInnerHTML: { __html: arrowIcon(v, k === "headEnd") } }))))))),
  );
}

window.FraxDocx = { perf: PERF.stats, startCrop, stopCrop,
  startSpell, aiAdapter, tools: TOOLS,
  // 표 안 커서·칸 선택 → 칸 글자 2차원 배열(칸 범위를 골랐으면 그 범위, 아니면 표 전체)과 표 끝 위치(차트 넣기용)
  tableAt(state) { const t = tableSel(state); if (!t) return null; return { rows: tableRows(t.table, t.caret ? null : t.rect), end: t.tablePos + t.table.nodeSize }; },
  // 편집 화면이 준비되면 { save(): ArrayBuffer, destroy(), ref } 로 끝난다
  create(container, bytes, { onChange, onError, onSave, colorMode, readOnly } = {}) {
    const buf = bytes.buffer.slice(bytes.byteOffset, bytes.byteOffset + bytes.byteLength);
    globalThis.__fxHfSnap = null;
    return new Promise((ok, no) => {
      const ref = React.createRef();
      const root = createRoot(container);
      let done = false;
      const handle = {
        ref,
        save: async () => { handle.view && TOOLS.tidyNotes(handle.view); globalThis.__fxFlushDoc(); await new Promise((r) => setTimeout(r, 0)); const a = await ref.current?.save(); return a instanceof Blob ? await a.arrayBuffer() : a; },
        destroy: () => root.unmount(),
        view: null,
        // 어두운 화면 켜고 끄기(VS Code 테마가 바뀔 때): 같은 편집기에 colorMode 만 바꿔 다시 그린다(문서·되돌리기 기록 그대로)
        // 라이브러리 고르기 상자 포털(body 아래 .ep-root)은 그릴 때 「문서에 .ep-root.dark 가 있나」로 dark 를 정한다 → 남은 포털이 서로를 어둡게 붙잡으므로 같이 맞춘다
        setColorMode: (m) => { if (m === mode) return; mode = m; draw();
          const sync = () => { for (const e of document.querySelectorAll(".ep-root")) if (!container.contains(e)) e.classList.toggle("dark", m === "dark"); };
          sync(); setTimeout(sync, 0); setTimeout(sync, 100); },
      };
      let mode = colorMode || "light";
      const draw = () => root.render(React.createElement(DocxEditor, {
        ref, documentBuffer: buf,   // mode 는 넘기지 않는다(넘기면 편집·제안·보기 전환이 막힌다)
        showFileOpen: false, showHelpMenu: false, showZoomControl: true, showRuler: true, rulerUnit: "cm",
        ...(readOnly ? { readOnly: true, showRuler: false } : { renderTitleBarRight: () => React.createElement(Extra, { getView: () => handle.view }) }),
        colorMode: mode, i18n: KO && KO._lang ? KO : undefined, author: "Hanjang",
        onChange: (d) => onChange && onChange(d),
        onSave: () => onSave && onSave(),
        // 파일 ▸ 인쇄(Ctrl+P): 웹뷰는 인쇄 창을 못 띄운다 → 쪽 모양 그대로 PDF 로 내보낸다(그 PDF 를 열어 인쇄)
        onPrint: () => globalThis.__fxDocxActions && globalThis.__fxDocxActions.exportPdf(),
        onError: (e) => { onError && onError(e); if (!done) { done = true; no(e); } },
        onEditorViewReady: (v) => { handle.view = v; globalThis.__fxDocxHandle = handle; globalThis.__fxDocxView = v;  if (!globalThis.__fxPainter) globalThis.__fxPainter = TOOLS.formatPainter(() => handle.view, container); if (!done) { done = true; ok(handle); } },
      }));
      draw();
      setTimeout(() => { if (!done) { done = true; no(new Error("docx 편집기가 30초 안에 준비되지 않았습니다")); } }, 30000);
    });
  },
};
