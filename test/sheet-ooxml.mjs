// OOXML(xlsx · xlsm) 구조 검사 — 실제 엑셀이 없어서, 엑셀이 "복구" 창을 띄우는 흔한 원인을 미리 잡는다.
//   import { checkOoxml, openpyxlCheck, loRoundtrip } from "./sheet-ooxml.mjs";
//   const r = await checkOoxml(bytesOrPath);  r.ok · r.errors · r.warnings
//   node test/sheet-ooxml.mjs 파일…   → 검사 결과 출력
import fs from "node:fs"; import path from "node:path"; import { execFileSync, spawnSync } from "node:child_process";
import { createRequire } from "node:module"; import { fileURLToPath } from "node:url";
const require = createRequire(import.meta.url);
const JSZip = require("../build/node_modules/jszip");
const { DOMParser } = require("../build/node_modules/@xmldom/xmldom");
const HERE = path.dirname(fileURLToPath(import.meta.url)), ROOT = path.resolve(HERE, "..");

const WS_ORDER = "sheetPr dimension sheetViews sheetFormatPr cols sheetData sheetCalcPr sheetProtection protectedRanges scenarios autoFilter sortState dataConsolidate customSheetViews mergeCells phoneticPr conditionalFormatting dataValidations hyperlinks printOptions pageMargins pageSetup headerFooter rowBreaks colBreaks customProperties cellWatches ignoredErrors smartTags drawing legacyDrawing legacyDrawingHF picture oleObjects controls webPublishItems tableParts extLst".split(" ");
const WB_ORDER = "fileVersion fileSharing workbookPr workbookProtection bookViews sheets functionGroups externalReferences definedNames calcPr oleSize customWorkbookViews pivotCaches smartTagPr smartTagTypes webPublishing fileRecoveryPr webPublishObjects extLst".split(" ");
const REPEATABLE = new Set(["conditionalFormatting"]);
const lname = (n) => n.localName || String(n.nodeName).split(":").pop();
const childEls = (n) => { const o = []; for (let c = n && n.firstChild; c; c = c.nextSibling) if (c.nodeType === 1) o.push(c); return o; };
function all(n, name, out = []) { for (let c = n.firstChild; c; c = c.nextSibling) if (c.nodeType === 1) { if (lname(c) === name) out.push(c); all(c, name, out); } return out; }
const relsPath = (p) => { const i = p.lastIndexOf("/"); return (i < 0 ? "" : p.slice(0, i + 1)) + "_rels/" + p.slice(i + 1) + ".rels"; };
const ownerOfRels = (rp) => rp.replace(/(^|\/)_rels\/([^/]+)\.rels$/, "$1$2");
function resolve(base, target) {
  if (target.startsWith("/")) return target.slice(1);
  const parts = base.split("/"); parts.pop();
  for (const p of target.split("/")) { if (p === "..") parts.pop(); else if (p !== "." && p !== "") parts.push(p); }
  return parts.join("/");
}
const colIdx = (s) => { let n = 0; for (const ch of s) n = n * 26 + ch.charCodeAt(0) - 64; return n; };
const rid = (e) => { for (const a of [...e.attributes]) if ((lname(a) === "id" && /relationships$/.test(a.namespaceURI || "")) || a.name === "r:id") return a.value; return null; };

// 큰 시트 XML(예: 10만 행)은 DOM 으로 읽으면 node 메모리(4GB)를 넘긴다 → 조각씩 읽으며 같은 것을 검사한다.
// 잘 짜인 XML(여닫는 태그 짝 · 글자 안 < · 잘못된 &), 최상위 요소 순서, 행·칸 순서, 병합 주소, r:id 를 본다.
const BIG = 4e6;
async function streamWorksheet(file, label) {
  const errs = [], top = [], relTags = [], merges = [];
  const stack = []; let buf = "", lastR = 0, curR = 0, lastC = 0, n = 0;
  const TOK = /<(\/?)([A-Za-z_][\w.:-]*)((?:\s+[^\s=>/]+\s*=\s*(?:"[^"]*"|'[^']*'))*)\s*(\/?)>|<\?[\s\S]*?\?>|<!--[\s\S]*?-->|<!\[CDATA\[[\s\S]*?\]\]>/g;
  const attr = (a, k) => { const m = new RegExp(`(?:^|\\s)${k}\\s*=\\s*"([^"]*)"`).exec(a); return m ? m[1] : null; };
  const text = (t) => { if (errs.length > 20) return; if (t.includes("<")) errs.push(`${label}: XML 오류 — 잘못된 '<'`); else if (/&(?!(amp|lt|gt|quot|apos|#\d+|#x[0-9a-fA-F]+);)/.test(t)) errs.push(`${label}: XML 오류 — 잘못된 '&'`); };
  const eat = (final) => {
    TOK.lastIndex = 0; let p = 0, m;
    const lim = final ? buf.length : buf.lastIndexOf(">") + 1;
    while ((m = TOK.exec(buf)) && m.index < lim) {
      if (m.index > p) text(buf.slice(p, m.index));
      p = TOK.lastIndex;
      if (m[2] == null) continue;   // 선언 · 주석 · CDATA
      const name = m[2], local = name.split(":").pop();
      if (m[1]) { const o = stack.pop(); if (o !== name) { errs.push(`${label}: XML 오류 — 닫는 태그 </${name}> 가 <${o}> 와 짝이 안 맞음`); return false; } continue; }
      const depth = stack.length;
      if (depth === 1) top.push(local);
      if (local === "row" && depth === 2) { curR = +attr(m[3], "r") || 0; if (curR) { if (curR <= lastR) errs.push(`${label}: 행 순서 틀림 ${curR} (앞 ${lastR})`); lastR = curR; } lastC = 0; }
      else if (local === "c" && depth === 3) {
        const ref = attr(m[3], "r");
        if (ref) { const mm = /^([A-Z]{1,3})(\d+)$/.exec(ref); if (!mm) errs.push(`${label}: 칸 주소 이상 ${ref}`); else { if (curR && +mm[2] !== curR) errs.push(`${label}: 칸 ${ref} 가 행 ${curR} 안에 있음`); const ci = colIdx(mm[1]); if (ci <= lastC) errs.push(`${label}: 행 ${curR} 칸 순서 틀림 ${ref}`); lastC = ci; } }
        n++;
      } else if (local === "mergeCell") merges.push(attr(m[3], "ref") || "");
      else if (["drawing", "legacyDrawing", "legacyDrawingHF", "tablePart", "hyperlink", "picture", "oleObject", "control"].includes(local)) { const id = attr(m[3], "r:id"); if (id) relTags.push({ tag: local, id }); }
      if (!m[4]) stack.push(name);
    }
    buf = buf.slice(p);
    return true;
  };
  await new Promise((ok, bad) => {
    const st = file.internalStream("string");
    st.on("data", (d) => { buf += d; if (buf.length > 1 << 20) { if (!eat(false)) { st.pause(); ok(); } } });
    st.on("end", () => { eat(true); if (buf.trim()) text(buf); if (stack.length) errs.push(`${label}: XML 오류 — 닫히지 않은 <${stack[stack.length - 1]}>`); ok(); });
    st.on("error", bad); st.resume();
  });
  return { errs, top, relTags, merges, cells: n };
}

export async function checkOoxml(input, opts = {}) {
  const errors = [], warnings = [];
  const E = (m) => errors.push(m), W = (m) => warnings.push(m);
  const bytes = typeof input === "string" ? fs.readFileSync(input) : input;
  let zip; try { zip = await JSZip.loadAsync(bytes); } catch (e) { return { ok: false, errors: ["zip 못 엶: " + e.message], warnings }; }
  const files = Object.keys(zip.files).filter((p) => !zip.files[p].dir);
  const has = (p) => !!zip.file(p);
  const docs = new Map();
  const parseX = async (p) => {
    if (docs.has(p)) return docs.get(p);
    let d = null; const txt = await zip.file(p).async("string");
    try {
      const errs = [];
      d = new DOMParser({ onError: (lvl, msg) => { if (lvl !== "warning") errs.push(msg); } }).parseFromString(txt, "application/xml");
      if (errs.length) { E(`${p}: XML 오류 ${errs[0]}`); }
    } catch (e) { E(`${p}: XML 오류 ${String(e.message || e).split("\n")[0]}`); d = null; }
    docs.set(p, d); return d;
  };
  // 1. Content_Types
  if (!has("[Content_Types].xml")) { E("[Content_Types].xml 없음"); return { ok: false, errors, warnings }; }
  const ctd = await parseX("[Content_Types].xml");
  const def = new Map(), ovr = new Map();
  if (ctd) {
    for (const e of all(ctd, "Default")) { const x = String(e.getAttribute("Extension")).toLowerCase(); if (def.has(x)) E(`Content_Types: Default 확장자 중복 ${x}`); def.set(x, e.getAttribute("ContentType")); }
    for (const e of all(ctd, "Override")) { const p = e.getAttribute("PartName"); if (ovr.has(p)) E(`Content_Types: Override 중복 ${p}`); ovr.set(p, e.getAttribute("ContentType")); if (!has(p.replace(/^\//, ""))) E(`Content_Types: 없는 파트를 가리키는 Override ${p}`); }
  }
  for (const p of files) {
    if (p === "[Content_Types].xml") continue;
    const ext = (p.split(".").pop() || "").toLowerCase();
    if (!ovr.has("/" + p) && !def.has(ext)) E(`Content_Types 없는 파트: ${p}`);
  }
  // 2. XML 잘 짜였는지 · rels
  const streamed = new Map();
  for (const p of files) if (/\.(xml|rels|vml)$/i.test(p)) {
    const size = zip.files[p]._data && zip.files[p]._data.uncompressedSize || 0;
    if (size > (opts.bigLimit ?? BIG) && /^xl\/worksheets\/[^/]+\.xml$/.test(p)) { const r = await streamWorksheet(zip.file(p), p); streamed.set(p, r); for (const e of r.errs) E(e); }
    else await parseX(p);
  }
  const relsOf = new Map();
  for (const p of files.filter((f) => /\.rels$/.test(f))) {
    const d = docs.get(p); if (!d) continue;
    const owner = ownerOfRels(p), ids = new Set(), list = [];
    if (owner && !/^_rels\/\.rels$/.test(p) && !has(owner)) W(`${p}: 주인 파트 ${owner} 없음`);
    for (const r of all(d, "Relationship")) {
      const id = r.getAttribute("Id"), t = r.getAttribute("Target"), mode = r.getAttribute("TargetMode");
      if (ids.has(id)) E(`${p}: 관계 Id 중복 ${id}`); ids.add(id);
      const rec = { id, type: r.getAttribute("Type"), target: t, external: mode === "External" };
      if (!rec.external) { rec.path = resolve(p === "_rels/.rels" ? "" : owner, t); if (!has(rec.path)) E(`${p}: ${id} 대상 없음 ${t}`); }
      list.push(rec);
    }
    relsOf.set(p === "_rels/.rels" ? "" : owner, list);
  }
  const relsFor = (part) => relsOf.get(part) || [];
  // 3. 워크북
  const main = (relsFor("").find((r) => /\/officeDocument$/.test(r.type)) || {}).path || "xl/workbook.xml";
  const wb = has(main) ? docs.get(main) || await parseX(main) : null;
  if (!wb) { E("workbook 없음"); return { ok: !errors.length, errors, warnings }; }
  const order = (root, ORDER, label) => {
    let last = -1, lastName = "";
    const seen = new Set();
    for (const c of childEls(root)) {
      const n = lname(c), i = ORDER.indexOf(n);
      if (i < 0) continue;
      if (i < last) E(`${label}: 요소 순서 틀림 <${n}> 가 <${lastName}> 뒤에`);
      if (seen.has(n) && !REPEATABLE.has(n)) E(`${label}: <${n}> 가 두 번`);
      seen.add(n); if (i >= last) { last = i; lastName = n; }
    }
  };
  order(wb.documentElement, WB_ORDER, main);
  const sheetEls = all(wb, "sheet");
  const names = new Set(), sids = new Set(), sheets = [];
  for (const s of sheetEls) {
    const n = s.getAttribute("name"), id = s.getAttribute("sheetId");
    if (names.has(n.toLowerCase())) E(`시트 이름 중복 ${n}`); names.add(n.toLowerCase());
    if (sids.has(id)) E(`sheetId 중복 ${id}`); sids.add(id);
    if (n.length > 31 || /[\\/?*[\]:]/.test(n)) E(`시트 이름이 규칙에 어긋남 ${n}`);
    const r = relsFor(main).find((x) => x.id === rid(s));
    if (!r) E(`시트 ${n}: 관계 ${rid(s)} 없음`); else sheets.push({ name: n, path: r.path });
  }
  for (const dn of all(wb, "definedName")) {
    const f = dn.textContent || "";
    for (const m of f.matchAll(/(?:'((?:[^']|'')+)'|([^\s'!,()=+\-*/&^<>;:"[\]{}]+))!/g)) {
      const sn = (m[1] != null ? m[1].replace(/''/g, "'") : m[2]);
      if (/^\[\d+\]/.test(sn) || m[0].startsWith("[")) continue;
      if (!names.has(sn.toLowerCase())) E(`정의된 이름 ${dn.getAttribute("name")}: 없는 시트 ${sn} (${f})`);
    }
    const ls = dn.getAttribute("localSheetId"); if (ls != null && +ls >= sheetEls.length) E(`정의된 이름 ${dn.getAttribute("name")}: localSheetId ${ls} 범위 밖`);
  }
  // 매크로
  const wbType = ovr.get("/" + main) || "";
  const vbaRel = relsFor(main).find((r) => /\/vbaProject$/.test(r.type));
  if (vbaRel && !/macroEnabled/i.test(wbType)) E(`vbaProject 가 있는데 workbook 형식이 macroEnabled 아님 (${wbType})`);
  if (!vbaRel && files.some((f) => /vbaProject\.bin$/i.test(f))) W("vbaProject.bin 파일은 있는데 workbook 관계가 없음(매크로 사라짐)");
  if (/macroEnabled/i.test(wbType) && !vbaRel) W("workbook 형식은 macroEnabled 인데 vbaProject 없음");
  if (opts.expectMacro && !vbaRel) E("매크로(vbaProject) 관계 없음");
  // 피벗 캐시
  const caches = new Map();   // 경로 → cacheId
  for (const pc of all(wb, "pivotCache")) {
    const r = relsFor(main).find((x) => x.id === rid(pc));
    if (!r) E(`pivotCache cacheId=${pc.getAttribute("cacheId")}: 관계 ${rid(pc)} 없음`); else caches.set(r.path, pc.getAttribute("cacheId"));
  }
  for (const f of files.filter((p) => /pivotCacheDefinition\d*\.xml$/.test(p))) if (!caches.has(f)) E(`${f}: workbook <pivotCaches> 에 이어지지 않음`);
  const tablesUsed = new Set();
  // 4. 시트
  for (const s of sheets) {
    if (!has(s.path)) continue;
    const sr = streamed.get(s.path);
    if (sr) {   // 큰 시트: 조각 검사 결과로 순서 · 병합 · r:id 확인
      let last = -1, lastName = ""; const seen = new Set();
      for (const n of sr.top) { const i = WS_ORDER.indexOf(n); if (i < 0) continue; if (i < last) E(`${s.name}(${s.path}): 요소 순서 틀림 <${n}> 가 <${lastName}> 뒤에`); if (seen.has(n) && !REPEATABLE.has(n)) E(`${s.name}(${s.path}): <${n}> 가 두 번`); seen.add(n); if (i >= last) { last = i; lastName = n; } }
      for (const ref of sr.merges) if (!/^[A-Z]{1,3}\d+:[A-Z]{1,3}\d+$/.test(ref)) E(`${s.name}: 병합 주소 이상 ${ref}`);
      const rl = relsFor(s.path); for (const x of sr.relTags) if (!rl.some((r) => r.id === x.id)) E(`${s.name}: <${x.tag}> 관계 ${x.id} 없음`);
      if (opts.info) opts.info.push(`${s.path}: 큰 시트(${sr.cells}칸)를 조각씩 검사`);
      continue;
    }
    const d = docs.get(s.path); if (!d) continue;
    const root = d.documentElement;
    if (lname(root) === "worksheet") order(root, WS_ORDER, `${s.name}(${s.path})`);
    // 셀 순서
    const sd = childEls(root).find((c) => lname(c) === "sheetData");
    if (sd) {
      let lastR = 0;
      for (const row of childEls(sd)) {
        const rr = +row.getAttribute("r");
        if (rr) { if (rr <= lastR) E(`${s.name}: 행 순서 틀림 ${rr} (앞 ${lastR})`); lastR = rr; }
        let lastC = 0;
        for (const c of childEls(row)) {
          const ref = c.getAttribute("r"); if (!ref) continue;
          const m = /^([A-Z]{1,3})(\d+)$/.exec(ref); if (!m) { E(`${s.name}: 칸 주소 이상 ${ref}`); continue; }
          if (rr && +m[2] !== rr) E(`${s.name}: 칸 ${ref} 가 행 ${rr} 안에 있음`);
          const ci = colIdx(m[1]); if (ci <= lastC) E(`${s.name}: 행 ${rr} 칸 순서 틀림 ${ref}`); lastC = ci;
        }
      }
    }
    for (const mc of all(root, "mergeCell")) if (!/^[A-Z]{1,3}\d+:[A-Z]{1,3}\d+$/.test(mc.getAttribute("ref") || "")) E(`${s.name}: 병합 주소 이상 ${mc.getAttribute("ref")}`);
    // 시트 안 r:id 가 rels 에 있는지
    const rl = relsFor(s.path);
    for (const tag of ["drawing", "legacyDrawing", "legacyDrawingHF", "tablePart", "hyperlink", "picture", "oleObject", "control"]) for (const e of all(root, tag)) { const id = rid(e); if (id && !rl.some((r) => r.id === id)) E(`${s.name}: <${tag}> 관계 ${id} 없음`); }
    for (const r of rl) if (/\/pivotTable$/.test(r.type)) {
      tablesUsed.add(r.path);
      const pr = relsFor(r.path).find((x) => /\/pivotCacheDefinition$/.test(x.type));
      if (!pr) { E(`${r.path}: 피벗 캐시 관계 없음`); continue; }
      if (!caches.has(pr.path)) E(`${r.path}: 캐시 ${pr.path} 가 workbook <pivotCaches> 에 없음`);
      const pd = docs.get(r.path); const cid = pd && pd.documentElement.getAttribute("cacheId");
      if (pd && caches.has(pr.path) && cid !== caches.get(pr.path)) E(`${r.path}: cacheId ${cid} ≠ workbook ${caches.get(pr.path)}`);
    }
  }
  for (const f of files.filter((p) => /^xl\/pivotTables\/[^/]+\.xml$/.test(p))) if (!tablesUsed.has(f)) W(`${f}: 어느 시트에도 이어지지 않은 피벗 표`);
  // 5. 그리기 cNvPr id 중복
  for (const f of files.filter((p) => /^xl\/drawings\/[^/]+\.xml$/.test(p))) {
    const d = docs.get(f); if (!d) continue;
    const ids = new Map();
    for (const e of all(d, "cNvPr")) { const id = e.getAttribute("id"); ids.set(id, (ids.get(id) || 0) + 1); }
    for (const [id, n] of ids) if (n > 1) E(`${f}: cNvPr id ${id} 가 ${n}번`);
  }
  // 6. 표(ListObject) id 중복 · 이름 중복
  const tids = new Map(), tnames = new Map();
  for (const f of files.filter((p) => /^xl\/tables\/[^/]+\.xml$/.test(p))) {
    const d = docs.get(f); if (!d) continue; const r = d.documentElement;
    const id = r.getAttribute("id"), nm = (r.getAttribute("name") || "").toLowerCase();
    if (tids.has(id)) E(`표 id 중복 ${id} (${f}, ${tids.get(id)})`); tids.set(id, f);
    if (tnames.has(nm)) E(`표 이름 중복 ${nm}`); tnames.set(nm, f);
  }
  // 7. 모든 XML · VML 부품: 관계 이름공간 속성(r:id · r:embed · r:pict · o:relid 등)이 그 부품 rels 에 있는지
  const RNS = /officeDocument\/2006\/relationships$/;
  for (const [p, d] of docs) {
    if (!d || /(^|\/)_rels\//.test(p) || p === "[Content_Types].xml") continue;
    const rl = relsFor(p);
    const walk = (n) => { for (let c = n.firstChild; c; c = c.nextSibling) if (c.nodeType === 1) {
      for (const a of [...c.attributes]) if ((RNS.test(a.namespaceURI || "") || (a.name === "o:relid")) && a.value && !rl.some((r) => r.id === a.value)) E(`${p}: <${lname(c)} ${a.name}="${a.value}"> 관계 없음`);
      walk(c);
    } };
    walk(d);
  }
  // 8. VML 모양 번호(o:spid · id=_x0000_sN) 중복
  for (const f of files.filter((p) => /\.vml$/i.test(p))) {
    const d = docs.get(f); if (!d) continue; const ids = new Map();
    for (const e of all(d, "shape")) { const id = e.getAttribute("o:spid") || e.getAttribute("id"); if (id) ids.set(id, (ids.get(id) || 0) + 1); }
    for (const [id, n] of ids) if (n > 1) E(`${f}: 모양 번호 ${id} 가 ${n}번`);
  }
  return { ok: !errors.length, errors, warnings };
}

// openpyxl 로 열어 보기 — { ok, skipped, info | error }
export function openpyxlCheck(file, { keepVba = false } = {}) {
  const py = path.join(ROOT, "build/pyvenv/bin/python");
  if (!fs.existsSync(py)) return { ok: true, skipped: true, error: "openpyxl 없음(build/pyvenv) — 건너뜀" };
  const code = `
import sys, json, hashlib, openpyxl
wb = openpyxl.load_workbook(sys.argv[1], keep_vba=${keepVba ? "True" : "False"})
out = {"sheets": [ws.title for ws in wb.worksheets], "pivots": {ws.title: len(getattr(ws, "_pivots", [])) for ws in wb.worksheets},
       "names": list(wb.defined_names.keys()) if hasattr(wb.defined_names, "keys") else [],
       "vba": None}
if getattr(wb, "vba_archive", None):
    try:
        out["vba"] = hashlib.sha1(wb.vba_archive.read("xl/vbaProject.bin")).hexdigest()
    except KeyError:
        out["vba"] = "missing"
print(json.dumps(out, ensure_ascii=False))`;
  const r = spawnSync(py, ["-I", "-c", code, path.resolve(file)], { encoding: "utf8", timeout: 300000 });
  if (r.status !== 0) return { ok: false, error: (r.stderr || "").trim().split("\n").slice(-3).join(" | ") };
  try { return { ok: true, info: JSON.parse(r.stdout.trim().split("\n").pop()) }; } catch (e) { return { ok: false, error: "출력 못 읽음 " + r.stdout }; }
}

// LibreOffice 로 변환 — 다른 작업자와 겹치지 않게 따로 프로필. 출력 파일 경로를 돌려준다.
export function loRoundtrip(file, to = "xlsx", { profile = "/tmp/claude-1000/s/164572206138/scratchpad/lo-keep", outdir = path.join(HERE, "out", "lo-keep") } = {}) {
  fs.mkdirSync(outdir, { recursive: true });
  const ext = to.split(":")[0], base = path.basename(file).replace(/\.[^.]+$/, "");
  const out = path.join(outdir, base + "." + ext);
  if (path.resolve(out) === path.resolve(file)) throw new Error("변환 결과가 원본을 덮어씀: outdir 를 바꾸세요");
  const mine = () => fs.readdirSync(outdir).filter((f) => f.endsWith("." + ext) && (f === base + "." + ext || f.startsWith(base + "-")));
  for (const f of mine()) try { fs.unlinkSync(path.join(outdir, f)); } catch {}
  execFileSync("soffice", [`-env:UserInstallation=file://${profile}`, "--headless", "--convert-to", to, "--outdir", outdir, file], { stdio: "ignore", timeout: 180000 });
  if (fs.existsSync(out)) return out;
  const got = mine();   // csv 를 시트 하나씩 뽑으면 이름-시트.csv
  if (!got.length) throw new Error("LibreOffice 변환 실패: " + file);
  return got.length === 1 ? path.join(outdir, got[0]) : got.map((f) => path.join(outdir, f));
}

// 명령줄: node test/sheet-ooxml.mjs 파일…
if (process.argv[1] && path.resolve(process.argv[1]) === fileURLToPath(import.meta.url)) {
  let bad = 0;
  for (const f of process.argv.slice(2)) {
    const r = await checkOoxml(f);
    console.log(`${r.ok ? "✓" : "✗"} ${f}`); for (const e of r.errors) console.log("    오류: " + e); for (const w of r.warnings) console.log("    주의: " + w);
    if (!r.ok) bad++;
  }
  process.exit(bad ? 1 : 0);
}
