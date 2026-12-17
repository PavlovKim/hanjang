// pptx 호환성 검사 — 실제 PowerPoint 가 없으므로 구조 검사 + python-pptx 열기 + LibreOffice 변환으로 대신한다.
//   import { validatePptx } from "./pptx-validate.mjs";  const r = await validatePptx(bytes, { python: true, lo: true });  r.problems = [...]
//   단독: node test/pptx-validate.mjs 파일.pptx
import fs from "node:fs"; import path from "node:path"; import os from "node:os"; import { execFileSync } from "node:child_process";
import { createRequire } from "node:module"; import { fileURLToPath } from "node:url";
const require = createRequire(import.meta.url);
const JSZip = require("../build/node_modules/jszip");
const { DOMParser } = require("../build/node_modules/@xmldom/xmldom");
const HERE = path.dirname(fileURLToPath(import.meta.url));
const NSP = "http://schemas.openxmlformats.org/presentationml/2006/main", NSA = "http://schemas.openxmlformats.org/drawingml/2006/main", NSR = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
const els = (d, ln, ns) => Array.from(d.getElementsByTagName("*")).filter((e) => e.localName === ln && (!ns || e.namespaceURI === ns));
const kids = (e) => (e ? Array.from(e.childNodes).filter((c) => c.nodeType === 1) : []);
// 스키마 순서(ECMA-376) — 자주 고치는 요소만
const ORDER = {
  "p:sld": ["cSld", "clrMapOvr", "transition", "AlternateContent", "timing", "extLst"],
  "p:spPr": ["xfrm", "custGeom", "prstGeom", "noFill", "solidFill", "gradFill", "blipFill", "pattFill", "grpFill", "ln", "effectLst", "effectDag", "scene3d", "sp3d", "extLst"],
  "a:ln": ["noFill", "solidFill", "gradFill", "pattFill", "prstDash", "custDash", "round", "bevel", "miter", "headEnd", "tailEnd", "extLst"],
  "a:rPr": ["ln", "noFill", "solidFill", "gradFill", "blipFill", "pattFill", "grpFill", "effectLst", "effectDag", "highlight", "uLnTx", "uLn", "uFillTx", "uFill", "latin", "ea", "cs", "sym", "hlinkClick", "hlinkMouseOver", "rtl", "extLst"],
  "a:pPr": ["lnSpc", "spcBef", "spcAft", "buClrTx", "buClr", "buSzTx", "buSzPct", "buSzPts", "buFontTx", "buFont", "buNone", "buAutoNum", "buChar", "buBlip", "tabLst", "defRPr", "extLst"],
  "p:sp": ["nvSpPr", "spPr", "style", "txBody", "extLst"],
  "p:pic": ["nvPicPr", "blipFill", "spPr", "style", "extLst"],
  "p:cTn": ["stCondLst", "endCondLst", "endSync", "iterate", "childTnLst", "subTnLst"],
  "p:timing": ["tnLst", "bldLst", "extLst"],
  "a:tcPr": ["lnL", "lnR", "lnT", "lnB", "lnTlToBr", "lnBlToTr", "cell3D", "noFill", "solidFill", "gradFill", "blipFill", "pattFill", "grpFill", "headers", "extLst"],
  "p:bg": ["bgPr", "bgRef"], "p:cSld": ["bg", "spTree", "custDataLst", "controls", "extLst"],
  "a:bodyPr": ["prstTxWarp", "noAutofit", "normAutofit", "spAutoFit", "scene3d", "sp3d", "flatTx", "extLst"],
  "p:presentation": ["sldMasterIdLst", "notesMasterIdLst", "handoutMasterIdLst", "sldIdLst", "sldSz", "notesSz", "smartTags", "embeddedFontLst", "custShowLst", "photoAlbum", "custDataLst", "kinsoku", "defaultTextStyle", "modifyVerifier", "extLst"],
};
const PFX = { [NSP]: "p", [NSA]: "a" };
const resolve = (base, t) => { if (t.startsWith("/")) return t.slice(1); const d = base.split("/").slice(0, -1); for (const s of t.split("/")) { if (s === "..") d.pop(); else if (s && s !== ".") d.push(s); } return d.join("/"); };
const relsPathOf = (p) => { const i = p.lastIndexOf("/"); return p.slice(0, i + 1) + "_rels/" + p.slice(i + 1) + ".rels"; };

export async function validatePptx(bytes, opt = {}) {
  const problems = [], info = {};
  const zip = await JSZip.loadAsync(bytes);
  const names = Object.keys(zip.files).filter((n) => !zip.files[n].dir);
  const P = (m) => problems.push(m);
  const docs = {};
  for (const n of names.filter((n) => /\.(xml|rels)$/i.test(n))) {
    const s = await zip.file(n).async("string");
    let bad = null; const d = new DOMParser({ onError: (lv, msg) => { if (lv !== "warning") bad = msg; } }).parseFromString(s, "application/xml");
    if (bad || !d.documentElement) P(`XML 깨짐 ${n}: ${bad}`); else docs[n] = d;
  }
  // Content_Types
  const ct = docs["[Content_Types].xml"]; if (!ct) { P("[Content_Types].xml 없음"); return { problems, info }; }
  const defaults = new Set(els(ct, "Default").map((e) => e.getAttribute("Extension").toLowerCase()));
  const overrides = new Map(els(ct, "Override").map((e) => [e.getAttribute("PartName").replace(/^\//, ""), e.getAttribute("ContentType")]));
  for (const [p] of overrides) if (!zip.file(p)) P(`Content_Types 에만 있는 파트 ${p}`);
  for (const n of names) if (n !== "[Content_Types].xml" && !overrides.has(n) && !defaults.has(n.split(".").pop().toLowerCase())) P(`형식(Content Type) 없는 파트 ${n}`);
  // 관계
  const relsOf = {};
  for (const n of names.filter((n) => n.endsWith(".rels"))) {
    const owner = n === "_rels/.rels" ? "" : n.replace(/_rels\/([^/]+)\.rels$/, "$1"), seen = new Set();
    relsOf[owner] = new Map();
    for (const r of els(docs[n] || { getElementsByTagName: () => [] }, "Relationship")) {
      const id = r.getAttribute("Id"); if (seen.has(id)) P(`${n} 관계 id 중복 ${id}`); seen.add(id);
      const ext = r.getAttribute("TargetMode") === "External", tgt = ext ? r.getAttribute("Target") : resolve(owner, r.getAttribute("Target"));
      relsOf[owner].set(id, { type: r.getAttribute("Type"), tgt, ext });
      if (!ext && !zip.file(tgt) && !/\/(hyperlink)$/.test(r.getAttribute("Type"))) P(`${n} → 없는 파트 ${tgt}`);
    }
  }
  // presentation
  const presRel = [...(relsOf[""] || new Map()).values()].find((r) => /officeDocument$/.test(r.type));
  const PRES = presRel ? presRel.tgt : "ppt/presentation.xml", pres = docs[PRES];
  if (!pres) { P("presentation.xml 없음"); return { problems, info }; }
  const sldIds = els(pres, "sldId", NSP), idSet = new Set();
  for (const s of sldIds) {
    const id = +s.getAttribute("id"), rid = s.getAttributeNS(NSR, "id");
    if (idSet.has(id)) P(`sldId 중복 ${id}`); idSet.add(id); if (!(id >= 256 && id < 2147483648)) P(`sldId 범위 밖 ${id}`);
    const r = relsOf[PRES] && relsOf[PRES].get(rid); if (!r || !/\/slide$/.test(r.type)) P(`sldId ${id} 의 r:id ${rid} 가 슬라이드를 가리키지 않음`);
  }
  info.slides = sldIds.length;
  // 파트별 r:* 참조
  for (const n of Object.keys(docs).filter((n) => !n.endsWith(".rels") && n !== "[Content_Types].xml")) {
    const rl = relsOf[n] || new Map();
    for (const e of els(docs[n], "*")) for (const a of Array.from(e.attributes || [])) if (a.namespaceURI === NSR && a.value && !rl.has(a.value)) P(`${n}: r:${a.localName}="${a.value}" 관계 없음`);
  }
  // 순서 검사
  const orderCheck = (n, d) => {
    for (const e of els(d, "*")) {
      const key = (PFX[e.namespaceURI] || "?") + ":" + e.localName, ord = ORDER[key]; if (!ord) continue;
      let last = -1;
      for (const c of kids(e)) { const i = ord.indexOf(c.localName); if (i < 0) continue; if (i < last) { P(`${n}: <${key}> 안 순서 틀림 (${c.localName})`); break; } last = i; }
    }
  };
  for (const n of Object.keys(docs).filter((n) => /^ppt\/(slides|slideLayouts|slideMasters)\/[^/]+\.xml$|presentation\.xml$/.test(n))) orderCheck(n, docs[n]);
  // 슬라이드: cNvPr id 중복 · timing 대상 · cTn id 중복
  for (const n of Object.keys(docs).filter((n) => /^ppt\/slides\/slide\d+\.xml$/.test(n))) {
    const d = docs[n], tree = els(d, "spTree", NSP)[0], ids = new Set();
    // OLE 개체 안 미리보기 그림(p:oleObj/p:pic)은 PowerPoint 도 id="0" 으로 쓴다 — 셈에서 뺀다
    for (const c of els(tree || d, "cNvPr")) { let q = c.parentNode, inOle = false; while (q && q.nodeType === 1) { if (q.localName === "oleObj") { inOle = true; break; } q = q.parentNode; } if (inOle) continue; const id = c.getAttribute("id"); if (ids.has(id)) P(`${n}: cNvPr id 중복 ${id}`); ids.add(id); }
    const tm = els(d, "timing", NSP)[0];
    if (tm) {
      for (const t of els(tm, "spTgt")) if (!ids.has(t.getAttribute("spid"))) P(`${n}: timing 대상 spid ${t.getAttribute("spid")} 도형 없음`);
      for (const b of els(tm, "bldP").concat(els(tm, "bldGraphic"), els(tm, "bldDgm"))) if (!ids.has(b.getAttribute("spid"))) P(`${n}: bldLst spid ${b.getAttribute("spid")} 도형 없음`);
      const cids = new Set(); for (const c of els(tm, "cTn")) { const id = c.getAttribute("id"); if (cids.has(id)) P(`${n}: cTn id 중복 ${id}`); cids.add(id); }
      for (const c of els(tm, "cTn")) if (c.getAttribute("presetClass") && !["entr", "exit", "emph", "path", "verb", "mediacall"].includes(c.getAttribute("presetClass"))) P(`${n}: presetClass 값 틀림`);
      info.timings = (info.timings || 0) + 1;
    }
    for (const t of els(d, "transition", NSP)) { const ef = kids(t).filter((c) => !["sndAc", "extLst"].includes(c.localName)); if (ef.length > 1) P(`${n}: 전환 효과가 둘 이상`); if (t.getAttribute("spd") && !["slow", "med", "fast"].includes(t.getAttribute("spd"))) P(`${n}: spd 값 틀림`); }
  }
  // SmartArt: 연결이 있는 점을 가리키는지
  for (const n of Object.keys(docs).filter((n) => /^ppt\/diagrams\/data\d*\.xml$/.test(n))) {
    const d = docs[n], pts = new Set(els(d, "pt").map((p) => p.getAttribute("modelId")));
    for (const c of els(d, "cxn")) for (const k of ["srcId", "destId"]) if (!pts.has(c.getAttribute(k))) P(`${n}: cxn ${k} ${c.getAttribute(k)} 점 없음`);
    const ids = new Set(); for (const p of els(d, "pt")) { const id = p.getAttribute("modelId"); if (ids.has(id)) P(`${n}: modelId 중복 ${id}`); ids.add(id); }
  }
  // 차트: 계열 idx 중복 · ptCount
  for (const n of Object.keys(docs).filter((n) => /^ppt\/charts\/chart\d*\.xml$/.test(n))) {
    const d = docs[n], seen = new Set();
    for (const s of els(d, "ser")) { const ix = els(s, "idx")[0]; const v = ix && ix.getAttribute("val"); if (seen.has(v)) P(`${n}: 계열 idx 중복 ${v}`); seen.add(v); }
    for (const c of els(d, "numCache").concat(els(d, "strCache"))) { const cnt = +(els(c, "ptCount")[0] || { getAttribute: () => 0 }).getAttribute("val"); for (const p of els(c, "pt")) if (+p.getAttribute("idx") >= cnt) P(`${n}: pt idx ${p.getAttribute("idx")} ≥ ptCount ${cnt}`); }
  }
  // python-pptx 로 열기
  if (opt.python !== false) {
    const py = [process.env.PPTX_PY, path.join(HERE, "../build/pyvenv-pptx/bin/python"), "python3"].find((q) => q && (q === "python3" || fs.existsSync(q)));
    const tmp = path.join(os.tmpdir(), `pxv-${process.pid}-${Date.now()}.pptx`); fs.writeFileSync(tmp, bytes);
    try {
      const out = execFileSync(py, ["-c", "import sys\nfrom pptx import Presentation\np=Presentation(sys.argv[1])\nn=0\nfor s in p.slides:\n  for sh in s.shapes:\n    n+=1\n    if sh.has_text_frame: sh.text_frame.text\n    if getattr(sh,'has_chart',False) and sh.has_chart: [list(pl.categories) for pl in sh.chart.plots]\nprint(len(p.slides), n)", tmp], { stdio: "pipe", timeout: 60000 }).toString().trim();
      info.python = out;
    } catch (e) { const m = String(e.stderr || e.message); if (/No module named 'pptx'/.test(m)) info.python = "건너뜀(python-pptx 없음)"; else P("python-pptx 열기 실패: " + m.split("\n").slice(-3).join(" ")); }
    finally { fs.unlinkSync(tmp); }
  }
  // LibreOffice 변환
  if (opt.lo) {
    const dir = fs.mkdtempSync(path.join(os.tmpdir(), "pxlo-")), f = path.join(dir, "v.pptx"); fs.writeFileSync(f, bytes);
    try {
      execFileSync("soffice", [`-env:UserInstallation=file://${dir}/prof`, "--headless", "--convert-to", "pdf", "--outdir", dir, f], { stdio: "pipe", timeout: 180000 });
      const pi = execFileSync("pdfinfo", [path.join(dir, "v.pdf")]).toString(); info.loPages = +(/Pages:\s+(\d+)/.exec(pi) || [])[1];
      if (opt.png) { execFileSync("pdftoppm", ["-png", "-r", "40", path.join(dir, "v.pdf"), opt.png]); }
    } catch (e) { P("LibreOffice 변환 실패: " + e.message); }
    finally { fs.rmSync(dir, { recursive: true, force: true }); }
  }
  return { problems, info };
}

if (process.argv[1] && fileURLToPath(import.meta.url) === path.resolve(process.argv[1])) {
  const f = process.argv[2]; if (!f) { console.error("쓰기: node test/pptx-validate.mjs 파일.pptx"); process.exit(2); }
  const r = await validatePptx(fs.readFileSync(f), { lo: true });
  console.log(JSON.stringify(r.info)); for (const p of r.problems) console.log("  ✗ " + p);
  console.log(r.problems.length ? `문제 ${r.problems.length}개` : "문제 없음"); process.exit(r.problems.length ? 1 : 0);
}
