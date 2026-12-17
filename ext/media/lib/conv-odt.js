// OpenDocument 텍스트(.odt · 평문 .fodt) → Word(.docx) 변환기 — 한장(Hanjang) 확장 웹뷰용
//   (globalThis.FxConv ||= {}).odt2docx(u8) → Promise<{ bytes: Uint8Array(docx), warnings: string[] }>
// 형식은 OASIS ODF 1.2/1.3 명세와 ECMA-376(Transitional) 명세를 보고 직접 옮겼다(다른 변환기 코드를 쓰지 않음).
// 기대는 전역: JSZip(필수). 인터넷 요청 없음. 브라우저와 node(globalThis.JSZip 를 넣고) 모두에서 돈다.
(function () {
  "use strict";
  const FX = (globalThis.FxConv ||= {});

  // ───────────────────────── 이름공간 ─────────────────────────
  const NSU = {
    "urn:oasis:names:tc:opendocument:xmlns:office:1.0": "office", "urn:oasis:names:tc:opendocument:xmlns:style:1.0": "style",
    "urn:oasis:names:tc:opendocument:xmlns:text:1.0": "text", "urn:oasis:names:tc:opendocument:xmlns:table:1.0": "table",
    "urn:oasis:names:tc:opendocument:xmlns:drawing:1.0": "draw", "urn:oasis:names:tc:opendocument:xmlns:xsl-fo-compatible:1.0": "fo",
    "http://www.w3.org/1999/xlink": "xlink", "http://purl.org/dc/elements/1.1/": "dc", "urn:oasis:names:tc:opendocument:xmlns:meta:1.0": "meta",
    "urn:oasis:names:tc:opendocument:xmlns:datastyle:1.0": "number", "urn:oasis:names:tc:opendocument:xmlns:svg-compatible:1.0": "svg",
    "urn:oasis:names:tc:opendocument:xmlns:chart:1.0": "chart", "urn:oasis:names:tc:opendocument:xmlns:dr3d:1.0": "dr3d",
    "http://www.w3.org/1998/Math/MathML": "math", "urn:oasis:names:tc:opendocument:xmlns:form:1.0": "form",
    "urn:oasis:names:tc:opendocument:xmlns:script:1.0": "script", "urn:oasis:names:tc:opendocument:xmlns:config:1.0": "config",
    "urn:org:documentfoundation:names:experimental:office:xmlns:loext:1.0": "loext", "http://openoffice.org/2009/office": "officeooo",
    "urn:oasis:names:tc:opendocument:xmlns:presentation:1.0": "presentation", "http://www.w3.org/XML/1998/namespace": "xml",
  };

  // ───────────────────────── 작은 XML 파서 ─────────────────────────
  // 요소: { n: "text:p", a: { "text:style-name": … }, c: [자식(요소 또는 문자열)] }. 접두사는 이름공간 URI 로 표준 접두사에 맞춘다.
  const ENT = { amp: "&", lt: "<", gt: ">", quot: '"', apos: "'" };
  const decode = (s) => (s.indexOf("&") < 0 ? s : s.replace(/&(#x[0-9a-fA-F]+|#[0-9]+|[a-zA-Z]+);/g, (m, b) => {
    if (b[0] === "#") { const cp = b[1] === "x" || b[1] === "X" ? parseInt(b.slice(2), 16) : parseInt(b.slice(1), 10); try { return String.fromCodePoint(cp); } catch { return ""; } }
    return ENT[b] ?? m;
  }));
  function parseXml(src) {
    if (src.charCodeAt(0) === 0xfeff) src = src.slice(1);
    const root = { n: "#root", a: {}, c: [] };
    const stack = [root]; const nsStack = [{ xml: "xml" }];
    let pos = 0; const L = src.length;
    const fix = (q, map) => { const i = q.indexOf(":"); if (i < 0) return q; const p = q.slice(0, i); const c = map[p]; return c && c !== p ? c + q.slice(i) : q; };
    while (pos < L) {
      const lt = src.indexOf("<", pos);
      if (lt < 0) { const t = src.slice(pos); if (t) stack[stack.length - 1].c.push(decode(t)); break; }
      if (lt > pos) stack[stack.length - 1].c.push(decode(src.slice(pos, lt)));
      const ch = src[lt + 1];
      if (ch === "?") { const e = src.indexOf("?>", lt); pos = e < 0 ? L : e + 2; continue; }
      if (ch === "!") {
        if (src.startsWith("<!--", lt)) { const e = src.indexOf("-->", lt); pos = e < 0 ? L : e + 3; continue; }
        if (src.startsWith("<![CDATA[", lt)) { const e = src.indexOf("]]>", lt); stack[stack.length - 1].c.push(src.slice(lt + 9, e < 0 ? L : e)); pos = e < 0 ? L : e + 3; continue; }
        // DOCTYPE 등
        let d = 0, i = lt; for (; i < L; i++) { if (src[i] === "[") d++; else if (src[i] === "]") d--; else if (src[i] === ">" && d <= 0) break; } pos = i + 1; continue;
      }
      if (ch === "/") {
        const e = src.indexOf(">", lt); pos = e < 0 ? L : e + 1;
        if (stack.length > 1) { stack.pop(); nsStack.pop(); }
        continue;
      }
      // 여는 꼬리표: 이름, 속성(따옴표 안의 > 도 견딤)
      let i = lt + 1; while (i < L && !" \t\r\n/>".includes(src[i])) i++;
      const qn = src.slice(lt + 1, i);
      const raw = []; let selfClose = false;
      for (;;) {
        while (i < L && " \t\r\n".includes(src[i])) i++;
        if (i >= L) break;
        if (src[i] === "/") { selfClose = true; i++; continue; }
        if (src[i] === ">") { i++; break; }
        let j = i; while (j < L && !" \t\r\n=/>".includes(src[j])) j++;
        const an = src.slice(i, j); i = j; while (i < L && " \t\r\n".includes(src[i])) i++;
        if (src[i] !== "=") { raw.push([an, ""]); continue; }
        i++; while (i < L && " \t\r\n".includes(src[i])) i++;
        const q = src[i]; if (q !== '"' && q !== "'") { raw.push([an, ""]); continue; }
        const e = src.indexOf(q, i + 1); raw.push([an, decode(src.slice(i + 1, e < 0 ? L : e))]); i = e < 0 ? L : e + 1;
      }
      pos = i;
      let map = nsStack[nsStack.length - 1];
      for (const [an, v] of raw) if (an.startsWith("xmlns:")) { if (map === nsStack[nsStack.length - 1]) map = Object.assign({}, map); map[an.slice(6)] = NSU[v] || an.slice(6); }
      const a = {};
      for (const [an, v] of raw) if (!an.startsWith("xmlns")) a[fix(an, map)] = v;
      const el = { n: fix(qn, map), a, c: [] };
      stack[stack.length - 1].c.push(el);
      if (!selfClose) { stack.push(el); nsStack.push(map); }
    }
    return root.c.find((x) => typeof x === "object") || null;
  }
  const kids = (el, n) => (el ? el.c.filter((x) => typeof x === "object" && (!n || x.n === n)) : []);
  const kid = (el, n) => (el ? el.c.find((x) => typeof x === "object" && x.n === n) : undefined);
  const textOf = (el) => { if (typeof el === "string") return el; let s = ""; for (const x of el.c) s += typeof x === "string" ? x : x.n === "text:s" ? " ".repeat(+x.a["text:c"] || 1) : x.n === "text:tab" ? "\t" : x.n === "text:line-break" ? "\n" : (x.n === "text:note" || x.n === "office:annotation") ? "" : textOf(x); return s; };

  // ───────────────────────── 단위·값 ─────────────────────────
  const UNIT_TW = { cm: 1440 / 2.54, mm: 144 / 2.54, in: 1440, inch: 1440, pt: 20, pc: 240, px: 15 };
  function tw(v) { if (v == null) return null; const m = /^\s*(-?[0-9.]+(?:e-?\d+)?)\s*([a-z]*)\s*$/i.exec(String(v)); if (!m) return null; const k = UNIT_TW[(m[2] || "pt").toLowerCase()]; return k ? Number(m[1]) * k : null; }
  const twi = (v) => { const x = tw(v); return x == null ? null : Math.round(x); };
  const emu = (v) => { const x = tw(v); return x == null ? null : Math.round(x * 635); };
  const ptOf = (v) => { const x = tw(v); return x == null ? null : x / 20; };
  const pct = (v) => { const m = /^\s*(-?[0-9.]+)%\s*$/.exec(String(v || "")); return m ? Number(m[1]) : null; };
  const esc = (s) => String(s).replace(/&/g, "&amp;").replace(/</g, "&lt;").replace(/>/g, "&gt;").replace(/"/g, "&quot;");
  const clean = (s) => String(s).replace(/[\u0000-\u0008\u000B\u000C\u000E-\u001F\uFFFE\uFFFF]/g, "").replace(/[\uD800-\uDBFF](?![\uDC00-\uDFFF])|(?<![\uD800-\uDBFF])[\uDC00-\uDFFF]/g, "");
  const tx = (s) => esc(clean(s));
  const color = (v) => { if (!v) return null; v = String(v).trim(); if (v === "transparent" || v === "none") return null; let m = /^#([0-9a-f]{6})$/i.exec(v); if (m) return m[1].toUpperCase(); m = /^#([0-9a-f]{3})$/i.exec(v); if (m) return m[1].split("").map((c) => c + c).join("").toUpperCase(); return null; };
  const HL = { FFFF00: "yellow", "00FF00": "green", "00FFFF": "cyan", FF00FF: "magenta", "0000FF": "blue", FF0000: "red", "000080": "darkBlue", "008080": "darkCyan", "008000": "darkGreen", "800080": "darkMagenta", "800000": "darkRed", "808000": "darkYellow", "808080": "darkGray", C0C0C0: "lightGray", "000000": "black" };
  const NUMFMT = (f) => {
    f = (f || "").trim();
    if (f === "") return "none"; if (f === "1") return "decimal"; if (f === "a") return "lowerLetter"; if (f === "A") return "upperLetter";
    if (f === "i") return "lowerRoman"; if (f === "I") return "upperRoman";
    if (f.startsWith("가")) return "ganada"; if (f.startsWith("ㄱ")) return "chosung"; if (f.startsWith("일")) return "koreanDigital";
    if (f.startsWith("①")) return "decimalEnclosedCircle"; if (f.startsWith("一")) return "chineseCounting"; if (f.startsWith("壹")) return "chineseLegalSimplified";
    if (f.startsWith("ア")) return "aiueoFullWidth"; if (f.startsWith("イ")) return "irohaFullWidth"; if (f.startsWith("1st")) return "ordinal"; if (/^One/i.test(f)) return "cardinalText";
    return "decimal";
  };
  const odfName = (s) => String(s || "").replace(/_([0-9a-fA-F]{2,4})_/g, (m, h) => String.fromCharCode(parseInt(h, 16)));

  // 테두리 "0.5pt solid #000000"
  function border(v, lw) {
    if (!v) return undefined; const s = String(v).trim();
    if (!s || /^(none|hidden)\b/.test(s)) return { val: "nil" };
    let w = null, st = "solid", c = "000000";
    for (const t of s.split(/\s+/)) {
      if (/^#/.test(t)) c = color(t) || c;
      else if (/^(solid|double|dotted|dashed|groove|ridge|inset|outset|dash-dot|dash-dot-dot|fine-dashed|double-thin|none|hidden)$/.test(t)) st = t;
      else if (t === "thin") w = 0.75; else if (t === "medium") w = 1.5; else if (t === "thick") w = 2.25;
      else { const p = ptOf(t); if (p != null) w = p; }
    }
    if (st === "none" || st === "hidden") return { val: "nil" };
    if (w == null) w = 0.75;
    const VAL = { solid: "single", double: "double", "double-thin": "double", dotted: "dotted", dashed: "dashed", "fine-dashed": "dashed", groove: "threeDEngrave", ridge: "threeDEmboss", inset: "inset", outset: "outset", "dash-dot": "dotDash", "dash-dot-dot": "dotDotDash" };
    let one = w;
    if (st === "double" || st === "double-thin") { const parts = (lw || "").split(/\s+/).map(ptOf).filter((x) => x != null); one = parts.length === 3 ? Math.max(parts[0], parts[2]) : w / 3; }
    return { val: VAL[st] || "single", sz: Math.max(2, Math.min(96, Math.round(one * 8))), color: c };
  }
  const bdrXml = (tag, b, space) => (b ? b.val === "nil" ? `<w:${tag} w:val="nil"/>` : `<w:${tag} w:val="${b.val}" w:sz="${b.sz}" w:space="${space || 0}" w:color="${b.color}"/>` : "");
  function boxBorders(p) {
    const all = p["fo:border"]; const res = {};
    for (const side of ["top", "left", "bottom", "right"]) {
      const v = p["fo:border-" + side] ?? all; const lw = p["style:border-line-width-" + side] ?? p["style:border-line-width"];
      const b = border(v, lw); if (b) { const pad = p["fo:padding-" + side] ?? p["fo:padding"]; b.space = Math.max(0, Math.min(31, Math.round(ptOf(pad) || 0))); res[side] = b; }
    }
    return res;
  }

  // ───────────────────────── 그림 크기 읽기 ─────────────────────────
  function imgSize(b) {
    try {
      if (b[0] === 0x89 && b[1] === 0x50) return { w: (b[16] << 24 | b[17] << 16 | b[18] << 8 | b[19]) >>> 0, h: (b[20] << 24 | b[21] << 16 | b[22] << 8 | b[23]) >>> 0 };
      if (b[0] === 0x47 && b[1] === 0x49) return { w: b[6] | b[7] << 8, h: b[8] | b[9] << 8 };
      if (b[0] === 0x42 && b[1] === 0x4d) return { w: b[18] | b[19] << 8 | b[20] << 16, h: Math.abs((b[22] | b[23] << 8 | b[24] << 16 | b[25] << 24)) };
      if (b[0] === 0xff && b[1] === 0xd8) {
        let i = 2; while (i < b.length) { if (b[i] !== 0xff) { i++; continue; } const m = b[i + 1]; const len = b[i + 2] << 8 | b[i + 3]; if (m >= 0xc0 && m <= 0xcf && m !== 0xc4 && m !== 0xc8 && m !== 0xcc) return { h: b[i + 5] << 8 | b[i + 6], w: b[i + 7] << 8 | b[i + 8] }; i += 2 + len; }
      }
    } catch { /* 모름 */ }
    return null;
  }
  const extOf = (p, b) => {
    const e = (/\.([a-z0-9]+)$/i.exec(p || "") || [])[1]?.toLowerCase();
    if (b) { if (b[0] === 0x89 && b[1] === 0x50) return "png"; if (b[0] === 0xff && b[1] === 0xd8) return "jpeg"; if (b[0] === 0x47 && b[1] === 0x49) return "gif"; if (b[0] === 0x42 && b[1] === 0x4d) return "bmp"; if (b[0] === 0xd7 && b[1] === 0xcd) return "wmf"; if (b[0] === 1 && b[40] === 0x20 && b[41] === 0x45) return "emf"; }
    return e === "jpg" ? "jpeg" : e === "tif" ? "tiff" : e;
  };
  const CT_IMG = { png: "image/png", jpeg: "image/jpeg", gif: "image/gif", bmp: "image/bmp", svg: "image/svg+xml", tiff: "image/tiff", wmf: "image/x-wmf", emf: "image/x-emf", webp: "image/webp" };

  function b64dec(s) {
    s = s.replace(/[^A-Za-z0-9+/]/g, "");
    if (typeof atob === "function") { const bin = atob(s); const u = new Uint8Array(bin.length); for (let i = 0; i < bin.length; i++) u[i] = bin.charCodeAt(i); return u; }
    return new Uint8Array(Buffer.from(s, "base64"));
  }

  // SVG 만 있는 그림: 브라우저면 PNG 대체 그림을 그려 둔다(Word 2016 은 svgBlip + PNG)
  async function rasterSvg(bytes, wPx, hPx) {
    try {
      if (typeof document === "undefined" || typeof Image === "undefined") return null;
      const url = URL.createObjectURL(new Blob([bytes], { type: "image/svg+xml" }));
      const img = new Image(); await new Promise((ok, no) => { img.onload = ok; img.onerror = no; img.src = url; });
      const c = document.createElement("canvas"); c.width = Math.max(1, Math.min(4000, Math.round(wPx || img.width || 300))); c.height = Math.max(1, Math.min(4000, Math.round(hPx || img.height || 150)));
      c.getContext("2d").drawImage(img, 0, 0, c.width, c.height); URL.revokeObjectURL(url);
      const blob = await new Promise((ok) => c.toBlob(ok, "image/png")); return blob ? new Uint8Array(await blob.arrayBuffer()) : null;
    } catch { return null; }
  }

  // ───────────────────────── 본 변환 ─────────────────────────
  FX.odt2docx = async function odt2docx(u8) {
    const JSZip = globalThis.JSZip; if (!JSZip) throw new Error("JSZip 이 없습니다");
    u8 = u8 instanceof Uint8Array ? u8 : new Uint8Array(u8);
    const warnCount = new Map(); const warn = (m) => warnCount.set(m, (warnCount.get(m) || 0) + 1);
    const td = new TextDecoder("utf-8");

    // ── 읽기: .odt(zip) 또는 평문 .fodt
    let zip = null, content, stylesDoc, metaDoc, settingsDoc;
    const head = td.decode(u8.subarray(0, 200)).replace(/^\uFEFF/, "").trimStart();
    if (head.startsWith("<")) {
      const doc = parseXml(td.decode(u8)); if (!doc || doc.n !== "office:document") throw new Error("OpenDocument 문서가 아닙니다");
      content = doc; stylesDoc = doc; metaDoc = doc; settingsDoc = kid(doc, "office:settings") ? doc : null;
    } else {
      zip = await JSZip.loadAsync(u8);
      const rd = async (n) => { const f = zip.file(n); return f ? parseXml(await f.async("string")) : null; };
      const man = zip.file("META-INF/manifest.xml") ? await zip.file("META-INF/manifest.xml").async("string") : "";
      if (/encryption-data/.test(man)) throw new Error("암호가 걸린 ODF 문서는 열 수 없습니다");
      const mt = zip.file("mimetype") ? (await zip.file("mimetype").async("string")).trim() : "";
      if (mt && !/opendocument\.text/.test(mt)) warn(`문서 종류가 텍스트(odt)가 아님(${mt}) — 글 부분만 옮김`);
      content = await rd("content.xml"); stylesDoc = await rd("styles.xml");
      if (!content && !stylesDoc) throw new Error("content.xml 이 없습니다 — ODF 문서가 아닙니다");
      if (!content) { warn("본문(content.xml)이 없는 문서 — 스타일만 옮김"); content = { n: "office:document-content", a: {}, c: [{ n: "office:body", a: {}, c: [{ n: "office:text", a: {}, c: [] }] }] }; } metaDoc = await rd("meta.xml"); settingsDoc = await rd("settings.xml");
    }
    const getBin = async (href) => {
      if (!zip || !href) return null; href = decodeURIComponent(href.replace(/^\.\//, ""));
      const f = zip.file(href); return f ? new Uint8Array(await f.async("uint8array")) : null;
    };

    // ── 글꼴
    const fontFace = new Map();
    for (const d of [stylesDoc, content]) for (const decl of kids(kid(d, "office:font-face-decls"), "style:font-face")) {
      const fam = (decl.a["svg:font-family"] || decl.a["style:name"]).replace(/^['"]|['"]$/g, "");
      fontFace.set(decl.a["style:name"], { fam, generic: decl.a["style:font-family-generic"], pitch: decl.a["style:font-pitch"] });
    }
    const fontName = (n, direct) => (direct ? direct.split(",")[0].trim().replace(/^['"]|['"]$/g, "") : n ? (fontFace.get(n)?.fam || n) : null);

    // ── 스타일 저장소: 이름 있는 것 + 범위별 자동(content / styles)
    const named = new Map(); const auto = { content: new Map(), styles: new Map() };
    const defaults = {}; const listStyles = { named: new Map(), content: new Map(), styles: new Map() };
    const pageLayouts = new Map(); const masters = new Map(); let outline = null; const notesCfg = {};
    function readStyle(el) {
      const s = { name: el.a["style:name"], family: el.a["style:family"], parent: el.a["style:parent-style-name"], display: el.a["style:display-name"], next: el.a["style:next-style-name"],
        list: el.a["style:list-style-name"], master: el.a["style:master-page-name"], outlineLvl: el.a["style:default-outline-level"], cls: el.a["style:class"], p: {}, t: {}, tbl: {}, col: {}, row: {}, cell: {}, g: {}, sect: null, tabs: null, cols: null };
      for (const c of kids(el)) {
        if (c.n === "style:paragraph-properties") { Object.assign(s.p, c.a); const ts = kid(c, "style:tab-stops"); if (ts) s.tabs = kids(ts, "style:tab-stop").map((t) => t.a); }
        else if (c.n === "style:text-properties") Object.assign(s.t, c.a);
        else if (c.n === "style:table-properties") Object.assign(s.tbl, c.a);
        else if (c.n === "style:table-column-properties") Object.assign(s.col, c.a);
        else if (c.n === "style:table-row-properties") Object.assign(s.row, c.a);
        else if (c.n === "style:table-cell-properties") Object.assign(s.cell, c.a);
        else if (c.n === "style:graphic-properties") { Object.assign(s.g, c.a); }
        else if (c.n === "style:section-properties") { s.sect = c.a; const cl = kid(c, "style:columns"); if (cl) s.cols = readCols(cl); if (c.a["text:display"] === "none") s.hidden = true; }
      }
      return s;
    }
    function readCols(cl) {
      const n = +cl.a["fo:column-count"] || 1; const sep = kid(cl, "style:column-sep");
      const cols = kids(cl, "style:column");
      return { n, gap: twi(cl.a["fo:column-gap"]) ?? (cols.length > 1 ? (twi(cols[0].a["fo:end-indent"]) || 0) + (twi(cols[1].a["fo:start-indent"]) || 0) : 720), sep: !!sep && sep.a["style:style"] !== "none" && (ptOf(sep.a["style:width"]) || 0) > 0 };
    }
    function readList(el) {
      const lv = [];
      for (const c of kids(el)) {
        if (!/^text:(list-level-style-(bullet|number|image)|outline-level-style)$/.test(c.n)) continue;
        const L = +c.a["text:level"] || 1; if (L > 9) continue;
        const pp = kid(c, "style:list-level-properties"); const la = pp && kid(pp, "style:list-level-label-alignment");
        const tp = kid(c, "style:text-properties");
        lv[L - 1] = { kind: c.n.includes("bullet") ? "bullet" : c.n.includes("image") ? "image" : "number", a: c.a, pp: pp?.a || {}, la: la?.a || null, tp: tp?.a || null };
      }
      return { name: el.a["style:name"], display: el.a["style:display-name"], lv };
    }
    function loadStyles(doc, scope) {
      if (!doc) return;
      const os = kid(doc, "office:styles");
      for (const el of kids(os)) {
        if (el.n === "style:style") { const s = readStyle(el); s.isNamed = true; named.set(s.family + "|" + s.name, s); }
        else if (el.n === "style:default-style") defaults[el.a["style:family"]] = readStyle(el);
        else if (el.n === "text:list-style") listStyles.named.set(el.a["style:name"], readList(el));
        else if (el.n === "text:outline-style") outline = readList(el);
        else if (el.n === "text:notes-configuration") notesCfg[el.a["text:note-class"] || "footnote"] = el.a;
      }
      for (const el of kids(kid(doc, "office:automatic-styles"))) {
        if (el.n === "style:style") { const s = readStyle(el); auto[scope].set(s.family + "|" + s.name, s); }
        else if (el.n === "text:list-style") listStyles[scope].set(el.a["style:name"], readList(el));
        else if (el.n === "style:page-layout") {
          const pl = { name: el.a["style:name"], p: kid(el, "style:page-layout-properties")?.a || {}, cols: null, hdr: kid(kid(el, "style:header-style"), "style:header-footer-properties")?.a || null, ftr: kid(kid(el, "style:footer-style"), "style:header-footer-properties")?.a || null };
          const cl = kid(kid(el, "style:page-layout-properties"), "style:columns"); if (cl) pl.cols = readCols(cl);
          pageLayouts.set(pl.name, pl);
        }
      }
      for (const el of kids(kid(doc, "office:master-styles"), "style:master-page")) masters.set(el.a["style:name"], el);
    }
    loadStyles(stylesDoc, "styles"); if (content !== stylesDoc) loadStyles(content, "content");
    const getStyle = (fam, name, scope) => (name ? auto[scope]?.get(fam + "|" + name) || named.get(fam + "|" + name) || (scope === "content" ? auto.styles.get(fam + "|" + name) : null) : null);
    const getList = (name, scope) => (name ? listStyles[scope]?.get(name) || listStyles.named.get(name) || listStyles.content.get(name) || listStyles.styles.get(name) : null);
    // 상속을 따라 합친 속성(기본 스타일 포함)
    const effCache = new Map();
    function eff(fam, name, scope) {
      const k = fam + "|" + name + "|" + scope; if (effCache.has(k)) return effCache.get(k);
      const chain = []; let s = getStyle(fam, name, scope); const seen = new Set();
      while (s && !seen.has(s)) { seen.add(s); chain.unshift(s); s = s.parent ? named.get(fam + "|" + s.parent) : null; }
      const d = defaults[fam]; const r = { p: Object.assign({}, d?.p), t: Object.assign({}, d?.t), tabs: d?.tabs || null, list: null, outlineLvl: null };
      for (const c of chain) { Object.assign(r.p, c.p); Object.assign(r.t, c.t); if (c.tabs) r.tabs = c.tabs; if (c.list != null) r.list = c.list; if (c.outlineLvl != null) r.outlineLvl = c.outlineLvl; }
      effCache.set(k, r); return r;
    }

    // 탭 위치가 들여쓰기 기준인지(LibreOffice 설정 TabsRelativeToIndent, 기본 참)
    let tabsRelIndent = true;
    if (settingsDoc) {
      const walk = (el) => { for (const c of kids(el)) { if (c.n === "config:config-item" && c.a["config:name"] === "TabsRelativeToIndent") tabsRelIndent = textOf(c).trim() !== "false"; else walk(c); } };
      walk(kid(settingsDoc, "office:settings") || settingsDoc);
    }

    // ── 스타일 아이디(docx)
    const WELL = { Standard: ["Normal", "Normal"], Text_20_body: ["BodyText", "Body Text"], Title: ["Title", "Title"], Subtitle: ["Subtitle", "Subtitle"], Footnote: ["FootnoteText", "footnote text"], Endnote: ["EndnoteText", "endnote text"],
      Header: ["Header", "header"], Footer: ["Footer", "footer"], Caption: ["Caption", "caption"], List_20_Paragraph: ["ListParagraph", "List Paragraph"], Quotations: ["Quote", "Quote"], Internet_20_link: ["Hyperlink", "Hyperlink"],
      Footnote_20_anchor: ["FootnoteReference", "footnote reference"], Endnote_20_anchor: ["EndnoteReference", "endnote reference"], Contents_20_Heading: ["TOCHeading", "TOC Heading"], Emphasis: ["Emphasis", "Emphasis"], Strong_20_Emphasis: ["Strong", "Strong"] };
    const ids = new Map(); const usedIds = new Set(["DefaultParagraphFont", "TableNormal", "NoList", "CommentReference", "CommentText"]);
    function styleId(fam, name) {
      const k = fam + "|" + name; if (ids.has(k)) return ids.get(k);
      let id, nm; const m = /^Heading_20_(\d)$/.exec(name); const t = /^Contents_20_(\d+)$/.exec(name);
      if (fam === "paragraph" && m) { id = "Heading" + m[1]; nm = "heading " + m[1]; }
      else if (fam === "paragraph" && t && +t[1] <= 9) { id = "TOC" + t[1]; nm = "toc " + t[1]; }
      else if (WELL[name] && ((fam === "text") === /anchor|link|Emphasis/.test(name))) { [id, nm] = WELL[name]; }
      else { nm = named.get(k)?.display || odfName(name); id = nm.replace(/[^\p{L}\p{N}]/gu, "") || "S"; }
      let base = id, i = 1; while (usedIds.has(id)) id = base + ++i;
      usedIds.add(id); const r = { id, name: nm }; ids.set(k, r); return r;
    }

    // ── 글자 속성 → rPr 조각 { 요소이름: xml }
    function sizeOf(t, base) {
      const v = t["fo:font-size"] ?? t["style:font-size-asian"]; if (v == null) return null;
      const p = pct(v); if (p != null) return base ? base * p / 100 : null; return ptOf(v);
    }
    function rObj(t, baseSize) {
      const o = {};
      if (!t) return o;
      const asc = fontName(t["style:font-name"], t["fo:font-family"]), ea = fontName(t["style:font-name-asian"], t["style:font-family-asian"]), cs = fontName(t["style:font-name-complex"], t["style:font-family-complex"]);
      if (asc || ea || cs) o.rFonts = `<w:rFonts${asc ? ` w:ascii="${esc(asc)}" w:hAnsi="${esc(asc)}"` : ""}${ea ? ` w:eastAsia="${esc(ea)}"` : ""}${cs ? ` w:cs="${esc(cs)}"` : ""}/>`;
      const bw = t["fo:font-weight"] ?? t["style:font-weight-asian"]; if (bw != null) o.b = bw === "bold" || +bw >= 600 ? "<w:b/>" : '<w:b w:val="0"/>';
      const bc = t["style:font-weight-complex"]; if (bc != null) o.bCs = bc === "bold" || +bc >= 600 ? "<w:bCs/>" : '<w:bCs w:val="0"/>';
      const it = t["fo:font-style"] ?? t["style:font-style-asian"]; if (it != null) o.i = it === "italic" || it === "oblique" ? "<w:i/>" : '<w:i w:val="0"/>';
      const ic = t["style:font-style-complex"]; if (ic != null) o.iCs = ic === "italic" || ic === "oblique" ? "<w:iCs/>" : '<w:iCs w:val="0"/>';
      if (t["fo:text-transform"] === "uppercase") o.caps = "<w:caps/>";
      if (t["fo:font-variant"] != null) o.smallCaps = t["fo:font-variant"] === "small-caps" ? "<w:smallCaps/>" : '<w:smallCaps w:val="0"/>';
      const ls = t["style:text-line-through-style"]; if (ls != null) { if (ls === "none") o.strike = '<w:strike w:val="0"/>'; else if (t["style:text-line-through-type"] === "double") o.dstrike = "<w:dstrike/>"; else o.strike = "<w:strike/>"; }
      if (t["style:text-outline"] === "true") o.outline = "<w:outline/>";
      if (t["fo:text-shadow"] && t["fo:text-shadow"] !== "none") o.shadow = "<w:shadow/>";
      if (t["style:font-relief"] === "embossed") o.emboss = "<w:emboss/>"; else if (t["style:font-relief"] === "engraved") o.imprint = "<w:imprint/>";
      if (t["text:display"] === "none" || t["style:display"] === "false") o.vanish = "<w:vanish/>";
      if (t["style:use-window-font-color"] === "true") o.color = '<w:color w:val="auto"/>';
      else { const c = color(t["fo:color"]); if (c) o.color = `<w:color w:val="${c}"/>`; }
      if (t["fo:letter-spacing"] != null) { const v = t["fo:letter-spacing"] === "normal" ? 0 : twi(t["fo:letter-spacing"]); if (v != null) o.spacing = `<w:spacing w:val="${v}"/>`; }
      if (t["style:text-scale"] != null) { const p = pct(t["style:text-scale"]); if (p != null && p !== 100) o.w = `<w:w w:val="${Math.max(1, Math.min(600, Math.round(p)))}"/>`; }
      const sz = sizeOf(t, baseSize); if (sz != null) o.sz = `<w:sz w:val="${Math.max(2, Math.round(sz * 2))}"/>`;
      const szc = t["style:font-size-complex"]; if (szc != null) { const v = pct(szc) != null ? (baseSize ? baseSize * pct(szc) / 100 : null) : ptOf(szc); if (v) o.szCs = `<w:szCs w:val="${Math.max(2, Math.round(v * 2))}"/>`; }
      const bg = t["fo:background-color"]; if (bg != null) { const c = color(bg); if (c && HL[c]) o.highlight = `<w:highlight w:val="${HL[c]}"/>`; else if (c) o.shd = `<w:shd w:val="clear" w:color="auto" w:fill="${c}"/>`; }
      const us = t["style:text-underline-style"];
      if (us != null) {
        if (us === "none") o.u = '<w:u w:val="none"/>';
        else {
          const bold = t["style:text-underline-width"] === "bold"; const dbl = t["style:text-underline-type"] === "double";
          const MAP = { solid: bold ? "thick" : dbl ? "double" : "single", dotted: bold ? "dottedHeavy" : "dotted", dash: bold ? "dashedHeavy" : "dash", "long-dash": bold ? "dashLongHeavy" : "dashLong", "dot-dash": bold ? "dashDotHeavy" : "dotDash", "dot-dot-dash": bold ? "dashDotDotHeavy" : "dotDotDash", wave: dbl ? "wavyDouble" : bold ? "wavyHeavy" : "wave" };
          let v = MAP[us] || "single"; if (t["style:text-underline-mode"] === "skip-white-space" && v === "single") v = "words";
          const uc = color(t["style:text-underline-color"]); o.u = `<w:u w:val="${v}"${uc ? ` w:color="${uc}"` : ""}/>`;
        }
      }
      const tp = t["style:text-position"];
      if (tp != null) {
        const [a, b] = tp.trim().split(/\s+/); const sc = b ? pct(b) : null;
        if (a === "super" || (pct(a) > 0 && sc != null && sc < 100)) o.vertAlign = '<w:vertAlign w:val="superscript"/>';
        else if (a === "sub" || (pct(a) < 0 && sc != null && sc < 100)) o.vertAlign = '<w:vertAlign w:val="subscript"/>';
        else if (pct(a) && baseSize) o.position = `<w:position w:val="${Math.round(baseSize * 2 * pct(a) / 100)}"/>`;
        else if (a === "0%" || a === "0") o.vertAlign = '<w:vertAlign w:val="baseline"/>';
      }
      if (t["style:text-emphasize"] && t["style:text-emphasize"] !== "none") o.em = `<w:em w:val="${/circle/.test(t["style:text-emphasize"]) ? "circle" : "dot"}"/>`;
      const lang = (l, c) => (l && l !== "none" && l !== "zxx" ? l + (c && c !== "none" ? "-" + c : "") : null);
      const lv = lang(t["fo:language"], t["fo:country"]), le = lang(t["style:language-asian"], t["style:country-asian"]), lc = lang(t["style:language-complex"], t["style:country-complex"]);
      if (lv || le || lc) o.lang = `<w:lang${lv ? ` w:val="${esc(lv)}"` : ""}${le ? ` w:eastAsia="${esc(le)}"` : ""}${lc ? ` w:bidi="${esc(lc)}"` : ""}/>`;
      return o;
    }
    const R_ORDER = ["rStyle", "rFonts", "b", "bCs", "i", "iCs", "caps", "smallCaps", "strike", "dstrike", "outline", "shadow", "emboss", "imprint", "vanish", "color", "spacing", "w", "position", "sz", "szCs", "highlight", "u", "shd", "vertAlign", "em", "lang"];
    const rXml = (o) => { let s = ""; for (const k of R_ORDER) if (o[k]) s += o[k]; return s; };

    // ── 문단 속성 → pPr 조각
    function pObj(p, tabs, leftForTabs, isStyle) {
      const o = {};
      if (!p) return o;
      if (p["fo:keep-with-next"] === "always") o.keepNext = "<w:keepNext/>";
      if (p["fo:keep-together"] === "always") o.keepLines = "<w:keepLines/>";
      if (p["fo:break-before"] === "page") o.pageBreakBefore = "<w:pageBreakBefore/>";
      if (p["fo:widows"] != null || p["fo:orphans"] != null) o.widowControl = (+p["fo:widows"] || 0) + (+p["fo:orphans"] || 0) > 0 ? "<w:widowControl/>" : '<w:widowControl w:val="0"/>';
      const bd = boxBorders(p); if (Object.keys(bd).length) o.pBdr = `<w:pBdr>${bdrXml("top", bd.top, bd.top?.space)}${bdrXml("left", bd.left, bd.left?.space)}${bdrXml("bottom", bd.bottom, bd.bottom?.space)}${bdrXml("right", bd.right, bd.right?.space)}</w:pBdr>`;
      const bg = color(p["fo:background-color"]); if (bg) o.shd = `<w:shd w:val="clear" w:color="auto" w:fill="${bg}"/>`; else if (p["fo:background-color"] === "transparent" && isStyle === false) o.shd = '<w:shd w:val="clear" w:color="auto" w:fill="auto"/>';
      if (tabs && tabs.length) {
        const off = tabsRelIndent ? leftForTabs || 0 : 0;
        o.tabs = "<w:tabs>" + tabs.map((t) => {
          const pos = Math.round((tw(t["style:position"]) || 0) + off);
          const ty = { right: "right", center: "center", char: "decimal" }[t["style:type"]] || "left";
          const lt = t["style:leader-text"]; const lst = t["style:leader-style"];
          const lead = lt === "." || lst === "dotted" ? "dot" : lt === "-" || lst === "dash" ? "hyphen" : lt === "_" || lst === "solid" ? "underscore" : lt === "·" ? "middleDot" : null;
          return `<w:tab w:val="${ty}"${lead ? ` w:leader="${lead}"` : ""} w:pos="${pos}"/>`;
        }).join("") + "</w:tabs>";
      }
      if (p["style:writing-mode"] && /^rl/.test(p["style:writing-mode"])) o.bidi = "<w:bidi/>";
      const sp = {};
      const mt = twi(p["fo:margin-top"] ?? (p["fo:margin"] != null && pct(p["fo:margin"]) == null ? p["fo:margin"] : null)), mb = twi(p["fo:margin-bottom"] ?? (p["fo:margin"] != null && pct(p["fo:margin"]) == null ? p["fo:margin"] : null));
      if (mt != null) sp.before = Math.max(0, mt); if (mb != null) sp.after = Math.max(0, mb);
      const lh = p["fo:line-height"];
      if (lh != null && lh !== "normal") { const pp = pct(lh); if (pp != null) { sp.line = Math.round(240 * pp / 100); sp.lineRule = "auto"; } else { const v = twi(lh); if (v != null) { sp.line = v; sp.lineRule = "exact"; } } }
      else if (lh === "normal") { sp.line = 240; sp.lineRule = "auto"; }
      if (p["style:line-height-at-least"] != null) { const v = twi(p["style:line-height-at-least"]); if (v != null) { sp.line = v; sp.lineRule = "atLeast"; } }
      if (p["style:line-spacing"] != null) { const v = ptOf(p["style:line-spacing"]); if (v != null) { sp.line = Math.round(240 * (1 + v / 13.8)); sp.lineRule = "auto"; } }
      if (Object.keys(sp).length) o.spacing = `<w:spacing${sp.before != null ? ` w:before="${sp.before}"` : ""}${sp.after != null ? ` w:after="${sp.after}"` : ""}${sp.line != null ? ` w:line="${sp.line}" w:lineRule="${sp.lineRule}"` : ""}/>`;
      const ind = {};
      const ml = p["fo:margin-left"] ?? p["fo:margin"], mr = p["fo:margin-right"] ?? p["fo:margin"];
      if (ml != null && pct(ml) == null) ind.left = twi(ml); if (mr != null && pct(mr) == null) ind.right = twi(mr);
      if (p["fo:text-indent"] != null) { const v = twi(p["fo:text-indent"]); if (v != null) { if (v < 0) ind.hanging = -v; else ind.firstLine = v; } }
      else if (p["style:auto-text-indent"] === "true") ind.firstLine = 480;
      if (Object.keys(ind).length) o.ind = `<w:ind${ind.left != null ? ` w:left="${ind.left}"` : ""}${ind.right != null ? ` w:right="${ind.right}"` : ""}${ind.hanging != null ? ` w:hanging="${ind.hanging}"` : ind.firstLine != null ? ` w:firstLine="${ind.firstLine}"` : ""}/>`;
      if (p["fo:margin-top"] != null && p["style:contextual-spacing"] === "true") o.contextualSpacing = "<w:contextualSpacing/>";
      const ta = p["fo:text-align"];
      if (ta != null) { const v = { start: "left", left: "left", end: "right", right: "right", center: "center", justify: p["fo:text-align-last"] === "justify" ? "distribute" : "both" }[ta]; if (v) o.jc = `<w:jc w:val="${v}"/>`; }
      return o;
    }
    const P_ORDER = ["pStyle", "keepNext", "keepLines", "pageBreakBefore", "widowControl", "numPr", "pBdr", "shd", "tabs", "bidi", "spacing", "ind", "contextualSpacing", "jc", "outlineLvl"];
    const pXml = (o) => { let s = ""; for (const k of P_ORDER) if (o[k]) s += o[k]; return s; };

    // ── 번호 매기기(numbering.xml)
    const abstracts = []; const nums = []; const absOf = new Map(); // 목록 스타일 객체 → abstractNumId
    function lvlXml(i, lv, scope) {
      if (!lv) return `<w:lvl w:ilvl="${i}"><w:start w:val="1"/><w:numFmt w:val="none"/><w:lvlText w:val=""/><w:lvlJc w:val="left"/><w:pPr><w:ind w:left="${720 * (i + 1)}" w:hanging="360"/></w:pPr></w:lvl>`;
      let fmt, text, rpr = "";
      const tpRun = lv.a["text:style-name"] ? eff("text", lv.a["text:style-name"], scope).t : null;
      const tpo = Object.assign({}, tpRun || {}, lv.tp || {});
      if (lv.kind === "bullet" || lv.kind === "image") {
        fmt = "bullet"; text = lv.kind === "image" ? "•" : lv.a["text:bullet-char"] || "•";
        if (lv.kind === "image") warn("그림 글머리표는 • 로 바꿈");
        const f = fontName(tpo["style:font-name"], tpo["fo:font-family"]); if (/opensymbol/i.test(f || "")) { delete tpo["style:font-name"]; delete tpo["fo:font-family"]; }
      } else {
        fmt = NUMFMT(lv.a["style:num-format"]);
        const d = Math.max(1, Math.min(i + 1, +lv.a["text:display-levels"] || 1));
        const parts = []; for (let k = i + 1 - d; k <= i; k++) parts.push("%" + (k + 1));
        text = fmt === "none" ? "" : (lv.a["style:num-prefix"] || "") + parts.join(".") + (lv.a["style:num-suffix"] || "");
      }
      const ro = rObj(tpo, null); delete ro.lang; rpr = rXml(ro);
      let ind = "", suff = "tab", tabs = "";
      if (lv.la) {
        const left = twi(lv.la["fo:margin-left"]) || 0, ti = twi(lv.la["fo:text-indent"]) || 0;
        ind = `<w:ind w:left="${left}"${ti < 0 ? ` w:hanging="${-ti}"` : ti > 0 ? ` w:firstLine="${ti}"` : ""}/>`;
        const fb = lv.la["text:label-followed-by"]; suff = fb === "space" ? "space" : fb === "nothing" ? "nothing" : "tab";
        if (suff === "tab" && lv.la["text:list-tab-stop-position"] != null) tabs = `<w:tabs><w:tab w:val="num" w:pos="${twi(lv.la["text:list-tab-stop-position"])}"/></w:tabs>`;
      } else {
        const sb = twi(lv.pp["text:space-before"]) || 0, mlw = twi(lv.pp["text:min-label-width"]) || 0;
        ind = `<w:ind w:left="${sb + mlw}" w:hanging="${mlw}"/>`;
      }
      const jc = { center: "center", end: "right", right: "right" }[lv.pp["fo:text-align"]] || "left";
      const start = +lv.a["text:start-value"] || 1;
      return `<w:lvl w:ilvl="${i}"><w:start w:val="${start}"/><w:numFmt w:val="${fmt}"/><w:suff w:val="${suff}"/><w:lvlText w:val="${esc(text)}"/><w:lvlJc w:val="${jc}"/><w:pPr>${tabs}${ind}</w:pPr>${rpr ? `<w:rPr>${rpr}</w:rPr>` : ""}</w:lvl>`;
    }
    function abstractFor(ls, scope) {
      if (absOf.has(ls)) return absOf.get(ls);
      const id = abstracts.length; let x = `<w:abstractNum w:abstractNumId="${id}"><w:multiLevelType w:val="hybridMultilevel"/>`;
      for (let i = 0; i < 9; i++) x += lvlXml(i, ls.lv[i], scope);
      abstracts.push(x + "</w:abstractNum>"); absOf.set(ls, id); return id;
    }
    function newNum(absId, restartLevels) {
      const id = nums.length + 1; let x = `<w:num w:numId="${id}"><w:abstractNumId w:val="${absId}"/>`;
      if (restartLevels) for (const [lvl, v] of restartLevels) x += `<w:lvlOverride w:ilvl="${lvl}"><w:startOverride w:val="${v}"/></w:lvlOverride>`;
      nums.push(x + "</w:num>"); return id;
    }
    const outlineHasNum = outline && outline.lv.some((l) => l && NUMFMT(l.a["style:num-format"]) !== "none");
    let outlineNum = 0;
    const getOutlineNum = () => outlineNum || (outlineNum = newNum(abstractFor(outline, "styles")));

    // ── 부품(파트)과 관계
    const media = []; const mediaByKey = new Map();
    let drawId = 0, bmId = 0, cmtId = 0;
    class Part { constructor(name) { this.name = name; this.rels = []; } rel(type, target, ext) { const ex = this.rels.find((r) => r.type === type && r.target === target); if (ex) return ex.id; const id = "rId" + (this.rels.length + 1) + (this.name === "document" ? "" : "x"); this.rels.push({ id, type, target, ext }); return id; } }
    const RT = (t) => "http://schemas.openxmlformats.org/officeDocument/2006/relationships/" + t;
    const docPart = new Part("document");

    async function addMedia(part, key, bytes, ext) {
      let m = mediaByKey.get(key);
      if (!m) { m = { file: `image${media.length + 1}.${ext}`, bytes, ext }; media.push(m); mediaByKey.set(key, m); }
      return part.rel(RT("image"), "media/" + m.file);
    }

    // ── 책갈피 이름
    const bmNames = new Map(); const bmUsed = new Set();
    function bmName(n) {
      if (bmNames.has(n)) return bmNames.get(n);
      let s = clean(n).replace(/[^\p{L}\p{N}_]/gu, "_"); if (!/^[\p{L}_]/u.test(s)) s = "_" + s; s = s.slice(0, 40);
      let r = s, i = 1; while (bmUsed.has(r)) r = s.slice(0, 36) + "_" + ++i;
      bmUsed.add(r); bmNames.set(n, r); return r;
    }
    const bmIds = new Map();

    // 제목 미리 훑기(「…|outline」 링크 대상)
    const headingTargets = new Map(); let hSeq = 0;
    const normH = (s) => s.replace(/\s+/g, " ").trim();

    // ── 각주·미주·메모
    const footnotes = [], endnotes = [], comments = [];
    const annOpen = new Map(); // office:name → comment id

    // ── 쪽 설정·구역
    const textWidthOf = (master) => { const pl = pageLayouts.get(masters.get(master)?.a["style:page-layout-name"]); const p = pl?.p || {}; return Math.round((tw(p["fo:page-width"]) || 11906) - (tw(p["fo:margin-left"]) || 1134) - (tw(p["fo:margin-right"]) || 1134)); };
    const hfParts = new Map(); // 머리말/꼬리말 요소 → rId
    let evenOdd = false;
    for (const m of masters.values()) for (const k of ["style:header-left", "style:footer-left"]) { const e = kid(m, k); if (e && e.a["style:display"] !== "false") evenOdd = true; }
    let hfN = 0;
    const anyHF = { header: false, footer: false }; const EMPTY_HF = { header: { n: "style:header", a: {}, c: [] }, footer: { n: "style:footer", a: {}, c: [] } };
    for (const m of masters.values()) for (const k of ["header", "footer"]) for (const e of kids(m)) if (e.n.startsWith("style:" + k) && e.a["style:display"] !== "false") anyHF[k] = true;
    async function hfRef(el, kind) {
      if (hfParts.has(el)) return hfParts.get(el);
      const part = new Part(`${kind}${++hfN}`);
      const xml = await blocksToXml(el, { scope: "styles", part, inHF: true });
      part.xml = `<w:${kind === "header" ? "hdr" : "ftr"} ${ROOTNS}>${xml || "<w:p/>"}</w:${kind === "header" ? "hdr" : "ftr"}>`;
      const id = docPart.rel(RT(kind), part.name + ".xml"); part.relId = id; hdrFtr.push(part); hfParts.set(el, id); return id;
    }
    const hdrFtr = [];
    async function sectPrXml(sec) {
      const m = masters.get(sec.master) || [...masters.values()][0];
      const next = m && m.a["style:next-style-name"] && m.a["style:next-style-name"] !== sec.master ? masters.get(m.a["style:next-style-name"]) : null;
      const pl = pageLayouts.get(m?.a["style:page-layout-name"]); const p = pl?.p || {};
      let s = "";
      // 머리말·꼬리말
      const shown = (e) => e && e.a["style:display"] !== "false" ? e : null;
      const mm = next || m; // 둘째 쪽부터 쓰는 바탕쪽
      let titlePg = false;
      for (const kind of ["header", "footer"]) {
        const main = shown(kid(mm, "style:" + kind));
        const left = shown(kid(mm, "style:" + kind + "-left")) || main;
        const first = next ? shown(kid(m, "style:" + kind)) : shown(kid(m, "style:" + kind + "-first"));
        // Word 는 머리말 없는 구역에 앞 구역 머리말을 물려준다 → 다른 바탕쪽에 머리말이 있으면 빈 머리말을 걸어 둔다
        const any = anyHF[kind]; const empty = async () => hfRef(EMPTY_HF[kind], kind);
        if (evenOdd && (left || any)) s += `<w:${kind}Reference w:type="even" r:id="${left ? await hfRef(left, kind) : await empty()}"/>`;
        if (main || any) s += `<w:${kind}Reference w:type="default" r:id="${main ? await hfRef(main, kind) : await empty()}"/>`;
        if (first || next || kid(m, "style:" + kind + "-first")) { titlePg = true; if (first || any) s += `<w:${kind}Reference w:type="first" r:id="${first ? await hfRef(first, kind) : await empty()}"/>`; }
      }
      const fn = notesCfg.footnote, en = notesCfg.endnote;
      if (fn) s += `<w:footnotePr>${fn["text:footnotes-position"] === "document" ? '<w:pos w:val="sectEnd"/>' : ""}<w:numFmt w:val="${NUMFMT(fn["style:num-format"] || "1") === "none" ? "decimal" : NUMFMT(fn["style:num-format"] || "1")}"/>${fn["text:start-value"] ? `<w:numStart w:val="${(+fn["text:start-value"] || 0) + 1}"/>` : ""}${fn["text:start-numbering-at"] === "page" ? '<w:numRestart w:val="eachPage"/>' : ""}</w:footnotePr>`;
      if (en) s += `<w:endnotePr><w:numFmt w:val="${NUMFMT(en["style:num-format"] || "i") === "none" ? "lowerRoman" : NUMFMT(en["style:num-format"] || "i")}"/>${en["text:start-value"] ? `<w:numStart w:val="${(+en["text:start-value"] || 0) + 1}"/>` : ""}</w:endnotePr>`;
      if (sec.type) s += `<w:type w:val="${sec.type}"/>`;
      const W = Math.round(tw(p["fo:page-width"]) || 11906), H = Math.round(tw(p["fo:page-height"]) || 16838);
      s += `<w:pgSz w:w="${W}" w:h="${H}"${p["style:print-orientation"] === "landscape" || W > H ? ' w:orient="landscape"' : ""}/>`;
      const mt = twi(p["fo:margin-top"] ?? p["fo:margin"]) ?? 1134, mb = twi(p["fo:margin-bottom"] ?? p["fo:margin"]) ?? 1134;
      const hasH = !!shown(kid(mm, "style:header")) || !!shown(kid(m, "style:header")), hasF = !!shown(kid(mm, "style:footer")) || !!shown(kid(m, "style:footer"));
      const hh = pl?.hdr ? (twi(pl.hdr["svg:height"]) ?? twi(pl.hdr["fo:min-height"]) ?? 0) + (twi(pl.hdr["fo:margin-bottom"]) ?? 0) : 0;
      const fh = pl?.ftr ? (twi(pl.ftr["svg:height"]) ?? twi(pl.ftr["fo:min-height"]) ?? 0) + (twi(pl.ftr["fo:margin-top"]) ?? 0) : 0;
      s += `<w:pgMar w:top="${mt + (hasH ? hh : 0)}" w:right="${twi(p["fo:margin-right"] ?? p["fo:margin"]) ?? 1134}" w:bottom="${mb + (hasF ? fh : 0)}" w:left="${twi(p["fo:margin-left"] ?? p["fo:margin"]) ?? 1134}" w:header="${mt}" w:footer="${mb}" w:gutter="0"/>`;
      const pb = boxBorders(p);
      if (Object.keys(pb).length && Object.values(pb).some((b) => b.val !== "nil")) s += `<w:pgBorders w:offsetFrom="text">${bdrXml("top", pb.top, pb.top?.space)}${bdrXml("left", pb.left, pb.left?.space)}${bdrXml("bottom", pb.bottom, pb.bottom?.space)}${bdrXml("right", pb.right, pb.right?.space)}</w:pgBorders>`;
      const nf = p["style:num-format"]; const fmt = nf != null && nf !== "" ? NUMFMT(nf) : null;
      if ((fmt && fmt !== "decimal") || sec.pageStart) s += `<w:pgNumType${fmt && fmt !== "decimal" ? ` w:fmt="${fmt}"` : ""}${sec.pageStart ? ` w:start="${sec.pageStart}"` : ""}/>`;
      const cols = sec.cols || pl?.cols;
      if (cols && cols.n > 1) s += `<w:cols w:num="${cols.n}" w:space="${Math.max(0, cols.gap)}"${cols.sep ? ' w:sep="1"' : ""}/>`; else s += '<w:cols w:space="720"/>';
      if (titlePg) s += "<w:titlePg/>";
      return `<w:sectPr>${s}</w:sectPr>`;
    }

    // ── 그림·글상자
    async function frameXml(fr, ctx, anchorHint) {
      const anchor = anchorHint || fr.a["text:anchor-type"] || "paragraph";
      const gs = graphicProps(fr.a["draw:style-name"], ctx.scope);
      let wE = emu(fr.a["svg:width"]), hE = emu(fr.a["svg:height"] ?? fr.a["fo:min-height"]);
      const imgs = kids(fr, "draw:image"); const tb = kid(fr, "draw:text-box"); const obj = kid(fr, "draw:object") || kid(fr, "draw:object-ole");
      const name = clean(fr.a["draw:name"] || "그림"); const descr = clean(textOf(kid(fr, "svg:desc") || { c: [] }) || textOf(kid(fr, "svg:title") || { c: [] }) || "");
      if (tb) return textBoxXml(fr, tb, ctx, anchor, gs, wE, hE, name);
      // 그림 고르기: 래스터 우선, SVG 는 svgBlip 으로 곁들임
      const cand = [];
      for (const im of imgs) {
        let b = null; const bd = kid(im, "office:binary-data");
        if (bd) b = b64dec(textOf(bd)); else b = await getBin(im.a["xlink:href"]);
        if (!b || !b.length) continue;
        const ext = extOf(im.a["xlink:href"], b) || (im.a["draw:mime-type"] || "").split("/")[1];
        cand.push({ b, ext, key: im.a["xlink:href"] || "bin" + cand.length + ":" + b.length + ":" + drawId });
      }
      if (obj) { if (!cand.length) warn("포함된 개체(차트·수식 등)는 옮기지 못함 — 대체 그림이 있으면 그림으로 옮김"); }
      let main = cand.find((c) => CT_IMG[c.ext] && c.ext !== "svg"), svg = cand.find((c) => c.ext === "svg");
      if (!main && !svg) { if (cand.length) warn(`지원하지 않는 그림 형식(${cand[0].ext || "알 수 없음"})은 빠짐`); else if (!obj) warn("그림 파일을 찾지 못한 틀은 빠짐"); return ""; }
      const sz = imgSize((main || svg).b);
      if (wE == null || hE == null) { if (sz) { wE = wE ?? Math.round(sz.w * 9525); hE = hE ?? Math.round(sz.h * 9525); } else { wE = wE ?? 1828800; hE = hE ?? 1371600; } }
      if (svg && !main) { const png = await rasterSvg(svg.b, wE / 9525, hE / 9525); if (png) main = { b: png, ext: "png", key: svg.key + "#png" }; }
      let blip;
      if (main) {
        const rid = await addMedia(ctx.part, main.key, main.b, main.ext);
        const ext = svg ? `<a:extLst><a:ext uri="{96DAC541-7B7A-43D3-8B79-37D633B846F1}"><asvg:svgBlip xmlns:asvg="http://schemas.microsoft.com/office/drawing/2016/SVG/main" r:embed="${await addMedia(ctx.part, svg.key, svg.b, "svg")}"/></a:ext></a:extLst>` : "";
        blip = `<a:blip r:embed="${rid}">${ext}</a:blip>`;
      } else { blip = `<a:blip r:embed="${await addMedia(ctx.part, svg.key, svg.b, "svg")}"/>`; warn("SVG 그림은 대체 그림 없이 옮김(일부 Word 에서 안 보일 수 있음)"); }
      const id = ++drawId;
      const graphic = `<a:graphic xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture"><pic:pic xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture"><pic:nvPicPr><pic:cNvPr id="${id}" name="${esc(name)}"/><pic:cNvPicPr/></pic:nvPicPr><pic:blipFill>${blip}<a:stretch><a:fillRect/></a:stretch></pic:blipFill><pic:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="${wE}" cy="${hE}"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></pic:spPr></pic:pic></a:graphicData></a:graphic>`;
      return wrapDrawing(anchor, gs, fr, wE, hE, id, name, descr, graphic, ctx, false);
    }
    // 그래픽 속성: 상속을 따라 합친다. 기본 그래픽 스타일의 채움색은 부모 없는 그리기 개체(gr*)에만 쓴다(LibreOffice 와 같게)
    function graphicProps(name, scope) {
      const chain = []; let s = getStyle("graphic", name, scope); const seen = new Set();
      while (s && !seen.has(s)) { seen.add(s); chain.unshift(s); s = s.parent ? named.get("graphic|" + s.parent) : null; }
      const r = {};
      const d = defaults.graphic?.g;
      if (d && chain.length && !chain[0].parent && !chain[0].isNamed) { if (d["draw:fill-color"]) { r["draw:fill-color"] = d["draw:fill-color"]; r["draw:fill"] = "solid"; } }
      for (const c of chain) Object.assign(r, c.g);
      return r;
    }
    function wrapDrawing(anchor, gs, fr, wE, hE, id, name, descr, graphic, ctx, isShape) {
      const docPr = `<wp:docPr id="${id}" name="${esc(name)}"${descr ? ` descr="${esc(descr)}"` : ""}/>`;
      const dist = (k) => Math.max(0, emu(gs["fo:margin-" + k]) || 0);
      const lock = isShape ? "<wp:cNvGraphicFramePr/>" : '<wp:cNvGraphicFramePr><a:graphicFrameLocks xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" noChangeAspect="1"/></wp:cNvGraphicFramePr>';
      if (anchor === "as-char" || ctx.inTextbox) {
        return `<w:drawing><wp:inline distT="0" distB="0" distL="0" distR="0"><wp:extent cx="${wE}" cy="${hE}"/><wp:effectExtent l="0" t="0" r="0" b="0"/>${docPr}${lock}${graphic}</wp:inline></w:drawing>`;
      }
      const hRelMap = { page: "page", "page-content": "margin", "page-start-margin": "leftMargin", "page-end-margin": "rightMargin", "paragraph-start-margin": "leftMargin", "paragraph-end-margin": "rightMargin", char: "character", frame: "column", paragraph: "column", "paragraph-content": "column" };
      const vRelMap = { page: "page", "page-content": "margin", paragraph: "paragraph", "paragraph-content": "paragraph", char: "line", line: "line", frame: "paragraph", text: "line", baseline: "line" };
      let hRel = hRelMap[gs["style:horizontal-rel"]] || (anchor === "page" ? "page" : anchor === "char" ? "character" : "column");
      let vRel = vRelMap[gs["style:vertical-rel"]] || (anchor === "page" ? "page" : "paragraph");
      if (anchor === "page") { if (!/^(page|margin|leftMargin|rightMargin)$/.test(hRel)) hRel = "page"; if (!/^(page|margin)$/.test(vRel)) vRel = "page"; }
      const hp = gs["style:horizontal-pos"] || "from-left", vp = gs["style:vertical-pos"] || "from-top";
      const hA = { left: "left", right: "right", center: "center", inside: "inside", outside: "outside" }[hp];
      const vA = { top: "top", bottom: "bottom", middle: "center", below: "bottom" }[vp];
      const posH = hA ? `<wp:align>${hA}</wp:align>` : `<wp:posOffset>${emu(fr.a["svg:x"]) || 0}</wp:posOffset>`;
      const posV = vA && vRel !== "line" ? `<wp:align>${vA}</wp:align>` : `<wp:posOffset>${emu(fr.a["svg:y"]) || 0}</wp:posOffset>`;
      const wrap = gs["style:wrap"] || "none";
      const behind = gs["style:run-through"] === "background";
      let wx;
      if (wrap === "run-through") wx = "<wp:wrapNone/>";
      else if (wrap === "none") wx = '<wp:wrapTopAndBottom/>';
      else wx = `<wp:wrapSquare wrapText="${wrap === "left" ? "left" : wrap === "right" ? "right" : wrap === "dynamic" ? "largest" : "bothSides"}"/>`;
      const z = 251658240 + (+fr.a["draw:z-index"] || 0) + id;
      return `<w:drawing><wp:anchor distT="${dist("top")}" distB="${dist("bottom")}" distL="${dist("left")}" distR="${dist("right")}" simplePos="0" relativeHeight="${z}" behindDoc="${behind ? 1 : 0}" locked="0" layoutInCell="1" allowOverlap="1"><wp:simplePos x="0" y="0"/><wp:positionH relativeFrom="${hRel}">${posH}</wp:positionH><wp:positionV relativeFrom="${vRel}">${posV}</wp:positionV><wp:extent cx="${wE}" cy="${hE}"/><wp:effectExtent l="0" t="0" r="0" b="0"/>${wx}${docPr}${lock}${graphic}</wp:anchor></w:drawing>`;
    }
    async function textBoxXml(fr, tb, ctx, anchor, gs, wE, hE, name) {
      if (ctx.inTextbox) { warn("글상자 안의 글상자는 글로 펼침"); return { flat: tb }; }
      wE = wE ?? emu(tb.a["fo:min-width"]) ?? 1828800; hE = hE ?? emu(tb.a["fo:min-height"]) ?? 457200;
      const inner = await blocksToXml(tb, Object.assign({}, ctx, { inTextbox: true }));
      const fill = color(gs["fo:background-color"]) || (gs["draw:fill"] === "solid" ? color(gs["draw:fill-color"]) : null);
      const bd = boxBorders(gs); const b = bd.top && bd.top.val !== "nil" ? bd.top : gs["draw:stroke"] && gs["draw:stroke"] !== "none" ? { sz: 6, color: color(gs["svg:stroke-color"]) || "000000" } : null;
      const ln = b ? `<a:ln w="${Math.round((b.sz / 8) * 12700)}"><a:solidFill><a:srgbClr val="${b.color}"/></a:solidFill></a:ln>` : "<a:ln><a:noFill/></a:ln>";
      const pad = (k) => emu(gs["fo:padding-" + k] ?? gs["fo:padding"]) ?? 45720;
      const va = { middle: "ctr", bottom: "b" }[gs["draw:textarea-vertical-align"]] || "t";
      const id = ++drawId;
      const graphic = `<a:graphic xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><a:graphicData uri="http://schemas.microsoft.com/office/word/2010/wordprocessingShape"><wps:wsp><wps:cNvSpPr txBox="1"/><wps:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="${wE}" cy="${hE}"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom>${fill ? `<a:solidFill><a:srgbClr val="${fill}"/></a:solidFill>` : "<a:noFill/>"}${ln}</wps:spPr><wps:txbx><w:txbxContent>${inner || "<w:p/>"}</w:txbxContent></wps:txbx><wps:bodyPr rot="0" vert="horz" wrap="square" lIns="${pad("left")}" tIns="${pad("top")}" rIns="${pad("right")}" bIns="${pad("bottom")}" anchor="${va}" anchorCtr="0"><a:noAutofit/></wps:bodyPr></wps:wsp></a:graphicData></a:graphic>`;
      // Word 2010 이상·편집기는 w:drawing 안의 wps 도형을 그대로 읽는다(mc:AlternateContent 없이)
      return wrapDrawing(anchor, gs, fr, wE, hE, id, name, "", graphic, ctx, true);
    }

    // ── 문단 짓기
    // ctx: { scope, part, inTextbox, inNote, inHF, list: { numId, ilvl, first } }
    class PB {
      constructor() { this.out = ""; this.cur = null; this.tbuf = ""; this.sp = true; }
      flush() { if (!this.cur) return; if (this.tbuf) { this.cur.c += `<w:t xml:space="preserve">${tx(this.tbuf)}</w:t>`; this.tbuf = ""; } this.out += `<w:r>${this.cur.r ? `<w:rPr>${this.cur.r}</w:rPr>` : ""}${this.cur.c}</w:r>`; this.cur = null; }
      run(r) { if (!this.cur || this.cur.r !== r) { this.flush(); this.cur = { r, c: "" }; } else if (this.tbuf) { this.cur.c += `<w:t xml:space="preserve">${tx(this.tbuf)}</w:t>`; this.tbuf = ""; } }
      text(r, s) { if (!s) return; if (!this.cur || this.cur.r !== r) { this.flush(); this.cur = { r, c: "" }; } this.tbuf += s; }
      item(r, x) { this.run(r); this.cur.c += x; }
      raw(x) { this.flush(); this.out += x; }
      done() { this.flush(); return this.out; }
    }

    // 글자 맥락: { rStyle, t(합친 자동 속성), base(크기 기준) }
    function runProps(rc) {
      const o = rObj(rc.t, rc.base);
      if (rc.rStyle) o.rStyle = `<w:rStyle w:val="${rc.rStyle}"/>`;
      return rXml(o);
    }
    function spanCtx(rc, styleName, scope) {
      const s = getStyle("text", styleName, scope); if (!s) return rc;
      const n = Object.assign({}, rc);
      if (s.isNamed) { n.rStyle = styleId("text", s.name).id; }
      else { if (s.parent && named.get("text|" + s.parent)) n.rStyle = styleId("text", s.parent).id; n.t = Object.assign({}, rc.t, s.t); }
      return n;
    }

    function fieldRuns(pb, r, instr, shown) {
      // 필드 조각은 저마다 따로 된 w:r 에(Word 가 쓰는 모양)
      for (const x of ['<w:fldChar w:fldCharType="begin"/>', `<w:instrText xml:space="preserve"> ${instr} </w:instrText>`, '<w:fldChar w:fldCharType="separate"/>', null, '<w:fldChar w:fldCharType="end"/>']) {
        pb.flush(); if (x) pb.item(r, x); else pb.text(r, shown || "1"); pb.flush();
      }
    }

    async function inline(el, pb, rc, ctx, after) {
      for (const x of el.c) {
        if (typeof x === "string") {
          let s = x.replace(/[ \t\r\n]+/g, " "); if (pb.sp) s = s.replace(/^ /, ""); if (!s) continue;
          pb.text(runProps(rc), s); pb.sp = s.endsWith(" "); continue;
        }
        const n = x.n;
        switch (n) {
          case "text:span": await inline(x, pb, spanCtx(rc, x.a["text:style-name"], ctx.scope), ctx, after); break;
          case "text:s": pb.text(runProps(rc), " ".repeat(Math.max(1, +x.a["text:c"] || 1))); pb.sp = false; break;
          case "text:tab": pb.item(runProps(rc), "<w:tab/>"); pb.sp = false; break;
          case "text:line-break": pb.item(runProps(rc), "<w:br/>"); pb.sp = true; break;
          case "text:soft-page-break": break;
          case "text:a": {
            const href = x.a["xlink:href"] || ""; let open;
            if (href.startsWith("#")) {
              let target = decodeURIComponent(href.slice(1)); let bm = null;
              if (/\|outline$/.test(target)) { const h = normH(target.replace(/\|outline$/, "")); bm = headingTargets.get(h) || headingTargets.get(h.replace(/^[\d.]+\s*/, "")); }
              else if (/\|/.test(target)) { warn("문서 안 개체(표·그림 등)로 가는 링크는 글로만 옮김"); }
              else bm = bmName(target);
              open = bm ? `<w:hyperlink w:anchor="${esc(bm)}" w:history="1">` : null;
            } else if (href && !ctx.inTextboxNoRel) {
              open = `<w:hyperlink r:id="${ctx.part.rel(RT("hyperlink"), href, true)}" w:history="1">`;
            }
            const rcl = x.a["text:style-name"] ? spanCtx(rc, x.a["text:style-name"], ctx.scope) : rc.rStyle ? rc : Object.assign({}, rc, { rStyle: styleId("text", "Internet_20_link").id });
            if (!named.get("text|Internet_20_link")) linkStyleNeeded = true;
            if (open) { pb.raw(open); await inline(x, pb, rcl, ctx, after); pb.raw("</w:hyperlink>"); } else await inline(x, pb, rcl, ctx, after);
            break;
          }
          case "text:bookmark": case "text:bookmark-start": {
            const nm = bmName(x.a["text:name"]); const id = bmId++; if (n === "text:bookmark-start") bmIds.set(x.a["text:name"], id);
            pb.raw(`<w:bookmarkStart w:id="${id}" w:name="${esc(nm)}"/>`); if (n === "text:bookmark") pb.raw(`<w:bookmarkEnd w:id="${id}"/>`); break;
          }
          case "text:bookmark-end": { const id = bmIds.get(x.a["text:name"]); if (id != null) { pb.raw(`<w:bookmarkEnd w:id="${id}"/>`); bmIds.delete(x.a["text:name"]); } break; }
          case "text:note": await noteXml(x, pb, rc, ctx); pb.sp = false; break;
          case "office:annotation": {
            if (ctx.inNote || ctx.inHF || ctx.inTextbox) { warn("각주·머리말·글상자 안의 메모는 빠짐"); break; }
            const id = cmtId++; const body = await blocksToXml({ c: kids(x).filter((k) => /^text:(p|h|list)$|^table:table$/.test(k.n)) }, { scope: ctx.scope, part: cmtPart, inNote: true, isComment: true });
            const who = textOf(kid(x, "dc:creator") || { c: [] }); const when = textOf(kid(x, "dc:date") || { c: [] });
            comments.push(`<w:comment w:id="${id}" w:author="${esc(clean(who || "작성자"))}"${/^\d{4}-\d\d-\d\dT/.test(when) ? ` w:date="${esc(when.replace(/\.\d+$/, "").replace(/(T\d\d:\d\d:\d\d).*$/, "$1") + "Z")}"` : ""} w:initials="${esc(clean((who || "?").slice(0, 2)))}">${body || "<w:p/>"}</w:comment>`);
            const nm = x.a["office:name"];
            pb.raw(`<w:commentRangeStart w:id="${id}"/>`);
            if (nm) annOpen.set(nm, id);
            else { pb.raw(`<w:commentRangeEnd w:id="${id}"/>`); pb.item('<w:rStyle w:val="CommentReference"/>', `<w:commentReference w:id="${id}"/>`); }
            break;
          }
          case "office:annotation-end": { const id = annOpen.get(x.a["office:name"]); if (id != null) { annOpen.delete(x.a["office:name"]); pb.raw(`<w:commentRangeEnd w:id="${id}"/>`); pb.item('<w:rStyle w:val="CommentReference"/>', `<w:commentReference w:id="${id}"/>`); } break; }
          case "draw:frame": {
            const r = await frameXml(x, ctx);
            if (r && r.flat) { after.push(...kids(r.flat)); break; }
            if (r) pb.item(runProps(rc), r);
            break;
          }
          case "draw:a": await inline(x, pb, rc, ctx, after); break;
          case "draw:custom-shape": case "draw:rect": case "draw:ellipse": case "draw:line": case "draw:polyline": case "draw:polygon": case "draw:path": case "draw:connector": case "draw:g": case "draw:measure": case "draw:circle": case "draw:regular-polygon": case "draw:caption":
            warn("도형(그리기 개체)은 옮기지 못함 — 들어 있던 글만 문단으로 남김");
            for (const p of findAll(x, (k) => k.n === "text:p")) after.push(p);
            break;
          case "text:page-number": fieldRuns(pb, runProps(rc), "PAGE", textOf(x).trim()); pb.sp = false; break;
          case "text:page-count": fieldRuns(pb, runProps(rc), "NUMPAGES", textOf(x).trim()); pb.sp = false; break;
          case "text:ruby": { warn("윗주(루비)는 바탕 글만 옮김"); const base = kid(x, "text:ruby-base"); if (base) await inline(base, pb, rc, ctx, after); break; }
          case "text:hidden-text": case "text:hidden-paragraph": case "text:sequence-decls": case "text:variable-decls": case "text:user-field-decls": case "office:change-info":
          case "text:change": case "text:change-start": case "text:change-end": case "text:reference-mark": case "text:reference-mark-start": case "text:reference-mark-end":
          case "text:toc-mark": case "text:toc-mark-start": case "text:toc-mark-end": case "text:alphabetical-index-mark": case "text:alphabetical-index-mark-start": case "text:alphabetical-index-mark-end":
          case "text:user-index-mark": case "text:user-index-mark-start": case "text:user-index-mark-end": case "svg:title": case "svg:desc": break;
          case "text:note-ref": case "text:bookmark-ref": case "text:reference-ref": case "text:sequence-ref":
          default: await inline(x, pb, rc, ctx, after); // 필드 등: 보이는 글 그대로
        }
      }
    }
    function findAll(el, f, out = []) { for (const k of kids(el)) { if (f(k)) out.push(k); else findAll(k, f, out); } return out; }
    let linkStyleNeeded = false;
    const cmtPart = new Part("comments"); const fnPart = new Part("footnotes"); const enPart = new Part("endnotes");

    async function noteXml(x, pb, rc, ctx) {
      if (ctx.inNote || ctx.inHF || ctx.inTextbox) { warn("머리말·글상자·각주 안의 각주는 글로 옮김"); pb.text(runProps(rc), textOf(kid(x, "text:note-citation") || { c: [] })); return; }
      const isEnd = x.a["text:note-class"] === "endnote"; const list = isEnd ? endnotes : footnotes; const id = list.length + 1;
      const refStyle = isEnd ? "EndnoteReference" : "FootnoteReference";
      const label = kid(x, "text:note-citation")?.a["text:label"];
      const r = `<w:rStyle w:val="${refStyle}"/>`;
      if (label) pb.item(r, `<w:${isEnd ? "endnote" : "footnote"}Reference w:customMarkFollows="1" w:id="${id}"/><w:t>${tx(label)}</w:t>`);
      else pb.item(r, `<w:${isEnd ? "endnote" : "footnote"}Reference w:id="${id}"/>`);
      list.push(null);
      const body = await blocksToXml(kid(x, "text:note-body") || { c: [] }, { scope: ctx.scope, part: isEnd ? enPart : fnPart, inNote: isEnd ? "endnote" : "footnote", noteMark: label || null });
      list[id - 1] = `<w:${isEnd ? "endnote" : "footnote"} w:id="${id}">${body || `<w:p><w:r><w:rPr>${r}</w:rPr><w:${isEnd ? "endnote" : "footnote"}Ref/></w:r></w:p>`}</w:${isEnd ? "endnote" : "footnote"}>`;
    }

    // ── 문단 하나
    async function paraXml(el, ctx, out, extra = {}) {
      const scope = ctx.scope;
      const st = getStyle("paragraph", el.a["text:style-name"], scope);
      const namedSt = st ? (st.isNamed ? st : st.parent ? named.get("paragraph|" + st.parent) : null) : null;
      const e = eff("paragraph", el.a["text:style-name"] || (namedSt ? namedSt.name : "Standard"), scope);
      const po = st && !st.isNamed ? pObj(st.p, st.tabs, tw(e.p["fo:margin-left"]) || 0, false) : {};
      if (st && st.isNamed === undefined) { /* 없음 */ }
      let pStyleId = namedSt ? styleId("paragraph", namedSt.name).id : named.get("paragraph|Standard") ? styleId("paragraph", "Standard").id : null;
      if (!st && el.a["text:style-name"]) warn("없는 문단 스타일을 가리키는 문단은 기본 스타일로 옮김");
      if (pStyleId && pStyleId !== "Normal") po.pStyle = `<w:pStyle w:val="${pStyleId}"/>`;
      // 제목 수준
      const isH = el.n === "text:h";
      const hl = isH ? +el.a["text:outline-level"] || +(e.outlineLvl || 1) : 0;
      if (isH && (+e.outlineLvl || 0) !== hl && hl >= 1 && hl <= 9) po.outlineLvl = `<w:outlineLvl w:val="${hl - 1}"/>`;
      // 번호
      if (ctx.list) {
        if (ctx.list.first) po.numPr = `<w:numPr><w:ilvl w:val="${ctx.list.ilvl}"/><w:numId w:val="${ctx.list.numId}"/></w:numPr>`;
        else if (ctx.list.ind != null && !po.ind) po.ind = `<w:ind w:left="${ctx.list.ind}"/>`;
        ctx.list.first = false;
      } else if (isH && outlineHasNum && el.a["text:is-list-header"] !== "true" && hl <= 9) {
        po.numPr = `<w:numPr><w:ilvl w:val="${hl - 1}"/><w:numId w:val="${getOutlineNum()}"/></w:numPr>`;
      }
      if (extra.pageBreak) po.pageBreakBefore = "<w:pageBreakBefore/>";
      if (extra.sectionBreakNoPB) delete po.pageBreakBefore;
      // 글자 맥락: 자동 문단 스타일의 글자 속성은 모든 글자에(Word 의 문단 표시는 자기만 꾸미므로)
      const base = sizeOf(e.t, 12) || 12;
      const rc = { rStyle: null, t: st && !st.isNamed ? Object.assign({}, st.t) : {}, base };
      const pb = new PB();
      const after = [];
      // 제목 책갈피(목차 링크용)
      if (isH) { const h = normH(textOf(el)); const nm = bmName("_odtH" + ++hSeq); if (h && !headingTargets.has(h)) headingTargets.set(h, nm); const id = bmId++; pb.raw(`<w:bookmarkStart w:id="${id}" w:name="${nm}"/><w:bookmarkEnd w:id="${id}"/>`); }
      if (ctx.pendingFront && ctx.pendingFront.length) { for (const f of ctx.pendingFront.splice(0)) pb.item("", f); }
      if (ctx.noteMark !== undefined && !ctx.noteDone) {
        ctx.noteDone = true; const r = `<w:rStyle w:val="${ctx.inNote === "endnote" ? "EndnoteReference" : "FootnoteReference"}"/>`;
        if (ctx.noteMark) pb.item(r, `<w:t>${tx(ctx.noteMark)}</w:t>`); else pb.item(r, `<w:${ctx.inNote}Ref/>`);
        pb.text("", " "); pb.sp = true;
      }
      if (e.p["fo:break-before"] === "column" && st && (st.p["fo:break-before"] === "column")) pb.item("", '<w:br w:type="column"/>');
      await inline(el, pb, rc, ctx, after);
      if (st && st.p["fo:break-after"] === "page") pb.item("", '<w:br w:type="page"/>');
      else if (st && st.p["fo:break-after"] === "column") pb.item("", '<w:br w:type="column"/>');
      const mark = rXml(Object.assign(rObj(rc.t, base)));
      out.push({ t: "p", pPr: pXml(po), mark, body: pb.done() });
      for (const a of after) { if (a.n === "text:p" || a.n === "text:h") await paraXml(a, Object.assign({}, ctx, { list: null }), out); else await block(a, ctx, out); }
    }

    // ── 표
    async function tableXml(el, ctx, out) {
      const scope = ctx.scope;
      const ts = getStyle("table", el.a["table:style-name"], scope)?.tbl || {};
      // 열
      const colW = [];
      const walkCols = (e) => { for (const c of kids(e)) { if (c.n === "table:table-column") { const n = +c.a["table:number-columns-repeated"] || 1; const cs = getStyle("table-column", c.a["table:style-name"], scope)?.col || {}; for (let i = 0; i < n && colW.length < 64; i++) colW.push(cs); } else if (/^table:table-(columns|column-group|header-columns)$/.test(c.n)) walkCols(c); } };
      walkCols(el);
      // 줄
      const rows = [];
      const walkRows = (e, header) => { for (const c of kids(e)) { if (c.n === "table:table-row") { const n = Math.min(+c.a["table:number-rows-repeated"] || 1, 1000); for (let i = 0; i < n; i++) rows.push({ el: c, header }); } else if (c.n === "table:table-header-rows") walkRows(c, true); else if (/^table:table-(rows|row-group)$/.test(c.n)) walkRows(c, header); } };
      walkRows(el, false);
      const grid = rows.map((r) => { const cells = []; for (const c of kids(r.el)) { if (c.n !== "table:table-cell" && c.n !== "table:covered-table-cell") continue; const n = Math.min(+c.a["table:number-columns-repeated"] || 1, 256); for (let i = 0; i < n; i++) cells.push(c); } return cells; });
      let nCols = Math.max(colW.length, ...grid.map((g) => g.length), 1);
      // 너비
      const tableW = tw(ts["style:width"]) || (ctx.textWidth || 9638);
      let widths;
      const abs = colW.map((c) => tw(c["style:column-width"]));
      const rel = colW.map((c) => parseFloat(c["style:rel-column-width"]) || null);
      if (abs.length === nCols && abs.every((x) => x)) widths = abs;
      else if (rel.length === nCols && rel.every((x) => x)) { const s = rel.reduce((a, b) => a + b, 0); widths = rel.map((x) => tableW * x / s); }
      else widths = Array(nCols).fill(tableW / nCols);
      widths = widths.map((x) => Math.max(1, Math.round(x)));
      const totalW = widths.reduce((a, b) => a + b, 0);
      // 칸 바깥 여백(가장 흔한 것)
      const firstCell = grid.flat().find((c) => c.n === "table:table-cell");
      const cp0 = firstCell ? getStyle("table-cell", firstCell.a["table:style-name"], scope)?.cell || {} : {};
      const padOf = (p, k) => twi(p["fo:padding-" + k] ?? p["fo:padding"]);
      const defPad = { top: padOf(cp0, "top") ?? 0, left: padOf(cp0, "left") ?? 0, bottom: padOf(cp0, "bottom") ?? 0, right: padOf(cp0, "right") ?? 0 };
      // tblPr
      let tp = "";
      const align = ts["table:align"];
      tp += `<w:tblW w:w="${totalW}" w:type="dxa"/>`;
      if (align === "center") tp += '<w:jc w:val="center"/>'; else if (align === "right") tp += '<w:jc w:val="right"/>';
      if ((align === "left" || align === "margins" || !align) && ts["fo:margin-left"]) tp += `<w:tblInd w:w="${twi(ts["fo:margin-left"]) || 0}" w:type="dxa"/>`;
      const tbg = color(ts["fo:background-color"]); if (tbg) tp += `<w:shd w:val="clear" w:color="auto" w:fill="${tbg}"/>`;
      tp += '<w:tblLayout w:type="fixed"/>';
      tp += `<w:tblCellMar><w:top w:w="${defPad.top}" w:type="dxa"/><w:left w:w="${defPad.left}" w:type="dxa"/><w:bottom w:w="${defPad.bottom}" w:type="dxa"/><w:right w:w="${defPad.right}" w:type="dxa"/></w:tblCellMar>`;
      tp += '<w:tblLook w:val="0000" w:firstRow="0" w:lastRow="0" w:firstColumn="0" w:lastColumn="0" w:noHBand="1" w:noVBand="1"/>';
      // 합친 칸: 원점 표시
      const span = new Map(); // "r,c" → { rs, cs, origin }
      const occupied = rows.map(() => []);
      const pos = []; // 각 줄의 실제 칸 배치
      for (let r = 0; r < grid.length; r++) {
        let col = 0; pos[r] = [];
        for (const c of grid[r]) {
          if (c.n === "table:covered-table-cell") { col++; continue; }
          const cs = Math.max(1, +c.a["table:number-columns-spanned"] || 1), rs = Math.max(1, +c.a["table:number-rows-spanned"] || 1);
          pos[r].push({ c, col, cs, rs });
          for (let i = 0; i < rs && r + i < grid.length; i++) for (let j = 0; j < cs; j++) occupied[r + i][col + j] = i === 0 ? "o" : { col, cs, cell: c };
          col += 1; // 옆으로 합친 칸 자리는 뒤따르는 covered-table-cell 이 채운다
          if (cs > 1 && !grid[r].slice(grid[r].indexOf(c) + 1, grid[r].indexOf(c) + cs).every((k) => k.n === "table:covered-table-cell")) col += cs - 1;
        }
        nCols = Math.max(nCols, col);
      }
      while (widths.length < nCols) widths.push(Math.round(totalW / nCols));
      let x = `<w:tbl><w:tblPr>${tp}</w:tblPr><w:tblGrid>${widths.map((w) => `<w:gridCol w:w="${w}"/>`).join("")}</w:tblGrid>`;
      for (let r = 0; r < grid.length; r++) {
        const rs = getStyle("table-row", rows[r].el.a["table:style-name"], scope)?.row || {};
        let trPr = "";
        if (rs["fo:keep-together"] === "always" || rs["style:keep-together"] === "always") trPr += "<w:cantSplit/>";
        if (rs["style:row-height"]) trPr += `<w:trHeight w:val="${twi(rs["style:row-height"])}" w:hRule="exact"/>`;
        else if (rs["style:min-row-height"]) trPr += `<w:trHeight w:val="${twi(rs["style:min-row-height"])}"/>`;
        if (rows[r].header) trPr += "<w:tblHeader/>";
        x += `<w:tr>${trPr ? `<w:trPr>${trPr}</w:trPr>` : ""}`;
        // 이 줄의 칸 차례: 원점 칸 + 위에서 내려온 세로 합침(이어짐)
        const items = [];
        for (const p of pos[r]) items.push({ col: p.col, cs: p.cs, c: p.c, vm: p.rs > 1 ? "restart" : null });
        for (let col = 0; col < nCols; col++) { const o = occupied[r][col]; if (o && o !== "o" && o.col === col) items.push({ col, cs: o.cs, c: o.cell, vm: "continue" }); }
        items.sort((a, b) => a.col - b.col);
        let expect = 0;
        for (const it of items) {
          if (it.col > expect) { for (let k = expect; k < it.col; k++) x += `<w:tc><w:tcPr><w:tcW w:w="${widths[k]}" w:type="dxa"/></w:tcPr><w:p/></w:tc>`; }
          const p = getStyle("table-cell", it.c.a["table:style-name"], scope)?.cell || {};
          let w = 0; for (let k = it.col; k < it.col + it.cs && k < widths.length; k++) w += widths[k];
          let tc = `<w:tcW w:w="${w}" w:type="dxa"/>`;
          if (it.cs > 1) tc += `<w:gridSpan w:val="${it.cs}"/>`;
          if (it.vm) tc += it.vm === "restart" ? '<w:vMerge w:val="restart"/>' : "<w:vMerge/>";
          const bd = boxBorders(p);
          if (Object.keys(bd).length) tc += `<w:tcBorders>${bdrXml("top", bd.top)}${bdrXml("left", bd.left)}${bdrXml("bottom", bd.bottom)}${bdrXml("right", bd.right)}</w:tcBorders>`;
          const bg = color(p["fo:background-color"]); if (bg) tc += `<w:shd w:val="clear" w:color="auto" w:fill="${bg}"/>`;
          const pd = { top: padOf(p, "top"), left: padOf(p, "left"), bottom: padOf(p, "bottom"), right: padOf(p, "right") };
          if (["top", "left", "bottom", "right"].some((k) => pd[k] != null && pd[k] !== defPad[k])) tc += `<w:tcMar>${["top", "left", "bottom", "right"].map((k) => `<w:${k} w:w="${pd[k] ?? defPad[k]}" w:type="dxa"/>`).join("")}</w:tcMar>`;
          if (p["style:writing-mode"] === "tb-rl" || p["style:direction"] === "ttb") tc += '<w:textDirection w:val="tbRl"/>';
          const va = { middle: "center", bottom: "bottom", top: "top" }[p["style:vertical-align"]]; if (va) tc += `<w:vAlign w:val="${va}"/>`;
          let inner = "<w:p/>";
          if (it.vm !== "continue") {
            const sub = []; await blocks(it.c, Object.assign({}, ctx, { list: null, textWidth: w, inTable: true }), sub);
            inner = serialize(sub); if (!sub.length || sub[sub.length - 1].t !== "p") inner += "<w:p/>";
          }
          x += `<w:tc><w:tcPr>${tc}</w:tcPr>${inner}</w:tc>`;
          expect = it.col + it.cs;
        }
        for (let k = expect; k < nCols; k++) x += `<w:tc><w:tcPr><w:tcW w:w="${widths[k] || 100}" w:type="dxa"/></w:tcPr><w:p/></w:tc>`;
        x += "</w:tr>";
      }
      if (!grid.length) { warn("빈 표는 빠짐"); return; }
      x += "</w:tbl>";
      const mt = twi(ts["fo:margin-top"]), mb = twi(ts["fo:margin-bottom"]);
      out.push({ t: "tbl", xml: x, before: mt, after: mb, breakBefore: ts["fo:break-before"] === "page", master: getStyle("table", el.a["table:style-name"], scope)?.master });
    }

    // ── 목록
    const listNumById = new Map(); const lastNumByStyle = new Map();
    async function listXml(el, ctx, out, depth, parentList) {
      const scope = ctx.scope;
      let ls = depth === 0 ? getList(el.a["text:style-name"], scope) : parentList.ls;
      if (depth > 0 && el.a["text:style-name"] && getList(el.a["text:style-name"], scope) && getList(el.a["text:style-name"], scope) !== parentList.ls) warn("목록 안에서 바뀐 목록 스타일은 바깥 목록 모양을 따름");
      let numId;
      if (depth === 0) {
        if (!ls) { // 문단 스타일의 목록 스타일
          const p = findAll(el, (k) => k.n === "text:p" || k.n === "text:h")[0];
          const e = p ? eff("paragraph", p.a["text:style-name"], scope) : null; ls = e?.list ? getList(e.list, scope) : null;
        }
        if (ls) {
          const absId = abstractFor(ls, scope);
          const cont = el.a["text:continue-list"] ? listNumById.get(el.a["text:continue-list"]) : el.a["text:continue-numbering"] === "true" ? lastNumByStyle.get(ls) : null;
          numId = cont || newNum(absId, ls.lv.map((l, i) => [i, +(l?.a["text:start-value"]) || 1]).filter(Boolean));
          lastNumByStyle.set(ls, numId); if (el.a["xml:id"]) listNumById.set(el.a["xml:id"], numId);
        }
      } else numId = parentList.numId;
      const me = { ls, numId };
      const ilvl = Math.min(depth, 8);
      const indLeft = ls?.lv[ilvl]?.la ? twi(ls.lv[ilvl].la["fo:margin-left"]) : ls?.lv[ilvl] ? (twi(ls.lv[ilvl].pp["text:space-before"]) || 0) + (twi(ls.lv[ilvl].pp["text:min-label-width"]) || 0) : null;
      for (const it of kids(el)) {
        if (it.n !== "text:list-item" && it.n !== "text:list-header") continue;
        let useNum = numId;
        if (it.a["text:start-value"] && ls) { useNum = newNum(abstractFor(ls, scope), [[ilvl, +it.a["text:start-value"]]]); me.numId = useNum; numId = useNum; lastNumByStyle.set(ls, useNum); }
        const lc = { numId: useNum, ilvl, first: it.n === "text:list-item" && !!useNum, ind: indLeft };
        for (const c of kids(it)) {
          if (c.n === "text:list") await listXml(c, ctx, out, depth + 1, me);
          else if (c.n === "text:p" || c.n === "text:h") await paraXml(c, Object.assign({}, ctx, { list: lc }), out);
          else await block(c, Object.assign({}, ctx, { list: null }), out);
        }
      }
    }

    // ── 구역(쪽 모양·단)
    // 본문 블록에서 바탕쪽 바뀜을 만나면 앞 구역을 닫는다
    let secState = null; // 본문 전용 { master, cols, type, pageStart }
    async function closeSection(out, nextSec) {
      // 마지막 문단에 sectPr 를 붙인다(마지막이 표면 빈 문단을 하나 더)
      let last = out[out.length - 1];
      if (!last || last.t !== "p" || last.sect) { last = { t: "p", pPr: "", mark: "", body: "" }; out.push(last); }
      last.sect = await sectPrXml(secState);
      secState = nextSec;
    }
    function masterOfPara(el, scope) {
      const st = getStyle(el.n === "table:table" ? "table" : "paragraph", el.a["text:style-name"] || el.a["table:style-name"], scope);
      if (!st) return null; let m = st.master;
      if (m == null && !st.isNamed && st.parent) m = named.get("paragraph|" + st.parent)?.master;
      if (m == null) return null;
      return { m, pageStart: st.p["style:page-number"] && st.p["style:page-number"] !== "auto" ? +st.p["style:page-number"] || null : null };
    }

    async function block(el, ctx, out) {
      switch (el.n) {
        case "text:p": case "text:h": {
          if (ctx.body) {
            const ms = masterOfPara(el, ctx.scope);
            if (ms && ms.m !== "" && masters.has(ms.m)) {
              if (!ctx.seenContent) { secState.master = ms.m; secState.pageStart = ms.pageStart; }
              else { await closeSection(out, { master: ms.m, cols: null, type: "nextPage", pageStart: ms.pageStart }); }
              ctx.textWidth = textWidthOf(ms.m);
            }
            ctx.seenContent = true;
          }
          return paraXml(el, ctx, out);
        }
        case "text:numbered-paragraph": {
          const ls = getList(el.a["text:list-id"] ? null : el.a["text:style-name"], ctx.scope);
          const lvl = Math.min(8, (+el.a["text:level"] || 1) - 1);
          const numId = ls ? (listNumById.get(el.a["text:list-id"]) || (() => { const id = newNum(abstractFor(ls, ctx.scope)); if (el.a["text:list-id"]) listNumById.set(el.a["text:list-id"], id); return id; })()) : null;
          for (const c of kids(el)) if (c.n === "text:p" || c.n === "text:h") await paraXml(c, Object.assign({}, ctx, { list: numId ? { numId, ilvl: lvl, first: true } : null }), out);
          return;
        }
        case "text:list": if (ctx.body) ctx.seenContent = true; return listXml(el, ctx, out, 0, null);
        case "table:table": {
          if (ctx.body) {
            const ms = masterOfPara(el, ctx.scope);
            if (ms && ms.m && masters.has(ms.m) && ctx.seenContent) { await closeSection(out, { master: ms.m, cols: null, type: "nextPage", pageStart: ms.pageStart }); ctx.textWidth = textWidthOf(ms.m); }
            ctx.seenContent = true;
          }
          if (ctx.pendingFront && ctx.pendingFront.length) out.push({ t: "p", pPr: "", mark: "", body: ctx.pendingFront.splice(0).map((f) => `<w:r>${f}</w:r>`).join("") });
          return tableXml(el, ctx, out);
        }
        case "text:section": {
          const ss = getStyle("section", el.a["text:style-name"], ctx.scope);
          if (ss?.hidden || el.a["text:display"] === "none") { warn("숨긴 구역은 빠짐"); return; }
          if (ctx.body && ss?.cols && ss.cols.n > 1 && !ctx.inTable && !ctx.inSectionCols) {
            if (ctx.seenContent) await closeSection(out, Object.assign({}, secState, { cols: ss.cols, type: "continuous", pageStart: null }));
            else secState.cols = ss.cols;
            const sub = Object.assign({}, ctx, { inSectionCols: true });
            await blocks(el, sub, out); ctx.seenContent = true; ctx.textWidth = sub.textWidth;
            await closeSection(out, Object.assign({}, secState, { cols: null, type: "continuous", pageStart: null }));
            return;
          }
          if (ss?.cols && ss.cols.n > 1) warn("표·구역 안의 다단 구역은 한 단으로 옮김");
          return blocks(el, ctx, out);
        }
        case "text:table-of-content": case "text:illustration-index": case "text:table-index": case "text:object-index": case "text:user-index": case "text:alphabetical-index": case "text:bibliography": {
          warn("목차·색인은 지금 모양 그대로 글로 옮김(자동 갱신 안 됨)");
          const body = kid(el, "text:index-body"); if (body) return blocks(body, ctx, out); return;
        }
        case "text:index-title": return blocks(el, ctx, out);
        case "draw:frame": case "draw:a": {
          // 쪽에 고정된 틀(본문 바로 아래): 다음 문단에 붙인다
          const fr = el.n === "draw:a" ? kid(el, "draw:frame") : el; if (!fr) return;
          if ((+fr.a["text:anchor-page-number"] || 1) > 1) warn("둘째 쪽 이후에 고정된 그림·틀은 첫 문단 쪽에 놓임");
          const at = fr.a["text:anchor-type"]; const r = await frameXml(fr, ctx, !at || at === "page" ? (fr.a["text:anchor-page-number"] || !at ? "page" : at) : at === "as-char" ? "paragraph" : at);
          if (r && r.flat) return blocks(r.flat, ctx, out);
          if (r) (ctx.pendingFront ||= []).push(r);
          return;
        }
        case "text:soft-page-break": case "text:sequence-decls": case "text:variable-decls": case "text:user-field-decls": case "text:dde-connection-decls": case "text:alphabetical-index-auto-mark-file": case "office:forms": case "table:calculation-settings": case "table:content-validations": case "table:label-ranges": case "text:index-body": return;
        case "text:tracked-changes": if (findAll(el, (k) => k.n === "text:changed-region").length) warn("변경 내용 추적 기록은 빠짐(지금 보이는 글만 옮김)"); return;
        case "office:annotation": case "office:annotation-end": return;
        case "draw:custom-shape": case "draw:rect": case "draw:ellipse": case "draw:line": case "draw:g": case "draw:polygon": case "draw:polyline": case "draw:path": case "draw:connector":
          warn("도형(그리기 개체)은 옮기지 못함 — 들어 있던 글만 문단으로 남김");
          for (const p of findAll(el, (k) => k.n === "text:p")) await paraXml(p, ctx, out);
          return;
        default:
          if (el.c && el.c.some((k) => typeof k === "object")) return blocks(el, ctx, out);
      }
    }
    async function blocks(parent, ctx, out) { for (const c of parent.c) if (typeof c === "object") await block(c, ctx, out); }
    function serialize(list) {
      let s = "";
      for (const b of list) {
        if (b.t === "p") { const inner = b.pPr + (b.mark ? `<w:rPr>${b.mark}</w:rPr>` : "") + (b.sect || ""); s += `<w:p>${inner ? `<w:pPr>${inner}</w:pPr>` : ""}${b.body}</w:p>`; }
        else if (b.t === "tbl") {
          // 표 위·아래 여백: 빈 문단 대신 쪽 나눔만 옮긴다
          if (b.breakBefore) s += '<w:p><w:r><w:br w:type="page"/></w:r></w:p>';
          s += b.xml;
        } else s += b.xml || "";
      }
      return s;
    }
    async function blocksToXml(parent, ctx) { const out = []; await blocks(parent, ctx, out); if (ctx.pendingFront?.length) out.push({ t: "p", pPr: "", mark: "", body: ctx.pendingFront.splice(0).map((f) => `<w:r>${f}</w:r>`).join("") }); let s = serialize(out); if (out.length && out[out.length - 1].t === "tbl") s += "<w:p/>"; return s; }

    // ───────── 본문
    const officeText = kid(kid(content, "office:body"), "office:text");
    if (!officeText) throw new Error("글 문서 본문(office:text)이 없습니다");
    // 미리 훑기: 제목 글 → 책갈피(「…|outline」 링크)
    const firstMaster = (() => { for (const c of kids(officeText)) { if (c.n === "text:p" || c.n === "text:h" || c.n === "table:table") { const m = masterOfPara(c, "content"); return m && masters.has(m.m) ? m.m : null; } if (c.n === "text:list" || c.n === "text:section") return null; } return null; })();
    const startMaster = firstMaster || (masters.has("Standard") ? "Standard" : [...masters.keys()][0]);
    secState = { master: startMaster, cols: null, type: null, pageStart: null };
    const bodyCtx = { scope: "content", part: docPart, body: true, seenContent: false, textWidth: textWidthOf(startMaster), pendingFront: [] };
    const bodyOut = [];
    await blocks(officeText, bodyCtx, bodyOut);
    if (bodyCtx.pendingFront.length) bodyOut.push({ t: "p", pPr: "", mark: "", body: bodyCtx.pendingFront.splice(0).map((f) => `<w:r>${f}</w:r>`).join("") });
    // 끝이 없는 책갈피는 문서 끝에서 닫는다
    for (const [nm, id] of bmIds) { bodyOut.push({ t: "raw", xml: `<w:bookmarkEnd w:id="${id}"/>` }); bmIds.delete(nm); }
    if (annOpen.size) warn("끝이 없는 메모 범위는 문서 끝에서 닫음");
    const finalSect = await sectPrXml(secState);
    let bodyXml = serialize(bodyOut);
    // 열린 채 남은 메모: 마지막 문단에 닫기를 넣는다
    if (annOpen.size) { const tail = [...annOpen.values()].map((id) => `<w:commentRangeEnd w:id="${id}"/><w:r><w:rPr><w:rStyle w:val="CommentReference"/></w:rPr><w:commentReference w:id="${id}"/></w:r>`).join(""); bodyXml += `<w:p>${tail}</w:p>`; }

    // ───────── 스타일 파트
    const ROOT_ATTR = ROOTNS;
    let stylesXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:styles ${ROOT_ATTR}>`;
    { // docDefaults
      const d = defaults.paragraph || { p: {}, t: {} };
      const t = Object.assign({}, d.t); if (t["fo:font-size"] == null && t["style:font-size-asian"] == null) t["fo:font-size"] = "12pt";
      const ro = rObj(t, 12); delete ro.b; delete ro.i; delete ro.color; delete ro.u; delete ro.strike; delete ro.highlight; delete ro.shd;
      const po = pObj(d.p, null, 0, true); delete po.tabs; delete po.shd; delete po.pBdr; delete po.jc;
      stylesXml += `<w:docDefaults><w:rPrDefault><w:rPr>${rXml(ro)}</w:rPr></w:rPrDefault><w:pPrDefault><w:pPr>${pXml(po)}</w:pPr></w:pPrDefault></w:docDefaults>`;
    }
    const styleEls = [];
    const hasStandard = named.has("paragraph|Standard");
    if (!hasStandard) styleEls.push('<w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/><w:qFormat/></w:style>');
    styleEls.push('<w:style w:type="character" w:default="1" w:styleId="DefaultParagraphFont"><w:name w:val="Default Paragraph Font"/><w:uiPriority w:val="1"/><w:semiHidden/><w:unhideWhenUsed/></w:style>');
    styleEls.push('<w:style w:type="table" w:default="1" w:styleId="TableNormal"><w:name w:val="Normal Table"/><w:uiPriority w:val="99"/><w:semiHidden/><w:unhideWhenUsed/><w:tblPr><w:tblInd w:w="0" w:type="dxa"/><w:tblCellMar><w:top w:w="0" w:type="dxa"/><w:left w:w="108" w:type="dxa"/><w:bottom w:w="0" w:type="dxa"/><w:right w:w="108" w:type="dxa"/></w:tblCellMar></w:tblPr></w:style>');
    styleEls.push('<w:style w:type="numbering" w:default="1" w:styleId="NoList"><w:name w:val="No List"/><w:uiPriority w:val="99"/><w:semiHidden/><w:unhideWhenUsed/></w:style>');
    for (const s of named.values()) {
      if (s.family !== "paragraph" && s.family !== "text") continue;
      const { id, name } = styleId(s.family, s.name);
      const parent = s.parent && named.get(s.family + "|" + s.parent) ? styleId(s.family, s.parent).id : null;
      let x = `<w:style w:type="${s.family === "paragraph" ? "paragraph" : "character"}"${id === "Normal" ? ' w:default="1"' : ""} w:styleId="${esc(id)}"><w:name w:val="${esc(name)}"/>`;
      if (parent && parent !== id) x += `<w:basedOn w:val="${esc(parent)}"/>`;
      if (s.family === "paragraph" && s.next && named.get("paragraph|" + s.next)) x += `<w:next w:val="${esc(styleId("paragraph", s.next).id)}"/>`;
      if (/^(Normal|Heading\d|Title|Subtitle|Quote|Caption|ListParagraph|Strong|Emphasis)$/.test(id)) x += "<w:qFormat/>";
      if (s.family === "paragraph") {
        const e = eff("paragraph", s.name, "styles");
        const po = pObj(s.p, s.tabs, tw(e.p["fo:margin-left"]) || 0, true);
        if (s.outlineLvl != null && +s.outlineLvl >= 1 && +s.outlineLvl <= 9) po.outlineLvl = `<w:outlineLvl w:val="${+s.outlineLvl - 1}"/>`;
        const parentEff = s.parent ? eff("paragraph", s.parent, "styles") : { t: defaults.paragraph?.t || {} };
        const ro = rObj(s.t, sizeOf(parentEff.t, 12) || 12);
        const pp = pXml(po), rr = rXml(ro);
        if (pp) x += `<w:pPr>${pp}</w:pPr>`; if (rr) x += `<w:rPr>${rr}</w:rPr>`;
      } else {
        const rr = rXml(rObj(s.t, 12)); if (rr) x += `<w:rPr>${rr}</w:rPr>`;
      }
      styleEls.push(x + "</w:style>");
    }
    const have = (id) => styleEls.some((x) => x.includes(`w:styleId="${id}"`));
    if (!have("FootnoteReference")) styleEls.push('<w:style w:type="character" w:styleId="FootnoteReference"><w:name w:val="footnote reference"/><w:rPr><w:vertAlign w:val="superscript"/></w:rPr></w:style>');
    if (!have("EndnoteReference")) styleEls.push('<w:style w:type="character" w:styleId="EndnoteReference"><w:name w:val="endnote reference"/><w:rPr><w:vertAlign w:val="superscript"/></w:rPr></w:style>');
    if (!have("FootnoteText")) styleEls.push('<w:style w:type="paragraph" w:styleId="FootnoteText"><w:name w:val="footnote text"/><w:rPr><w:sz w:val="20"/></w:rPr></w:style>');
    if (!have("EndnoteText")) styleEls.push('<w:style w:type="paragraph" w:styleId="EndnoteText"><w:name w:val="endnote text"/><w:rPr><w:sz w:val="20"/></w:rPr></w:style>');
    if (!have("Hyperlink")) styleEls.push('<w:style w:type="character" w:styleId="Hyperlink"><w:name w:val="Hyperlink"/><w:rPr><w:color w:val="000080"/><w:u w:val="single"/></w:rPr></w:style>');
    styleEls.push('<w:style w:type="character" w:styleId="CommentReference"><w:name w:val="annotation reference"/><w:rPr><w:sz w:val="16"/></w:rPr></w:style>');
    stylesXml += styleEls.join("") + "</w:styles>";

    // ───────── 각주·미주 문단 스타일: 각주 본문은 이미 ODF 스타일(Footnote→FootnoteText)로 나옴
    const sepNotes = (tag) => `<w:${tag} w:type="separator" w:id="-1"><w:p><w:pPr><w:spacing w:after="0" w:line="240" w:lineRule="auto"/></w:pPr><w:r><w:separator/></w:r></w:p></w:${tag}><w:${tag} w:type="continuationSeparator" w:id="0"><w:p><w:pPr><w:spacing w:after="0" w:line="240" w:lineRule="auto"/></w:pPr><w:r><w:continuationSeparator/></w:r></w:p></w:${tag}>`;

    // ───────── 묶기
    const zout = new JSZip(); const out = { file: (n, d) => zout.file(n, d, { createFolders: false }) }; // 폴더 항목 없이(OPC)
    const XH = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>';
    const ct = [];
    out.file("word/document.xml", `${XH}<w:document ${ROOT_ATTR}><w:body>${bodyXml}${finalSect}</w:body></w:document>`);
    out.file("word/styles.xml", stylesXml); docPart.rel(RT("styles"), "styles.xml");
    // 설정
    const tabDist = twi(defaults.paragraph?.p["style:tab-stop-distance"]) || 709;
    out.file("word/settings.xml", `${XH}<w:settings ${ROOT_ATTR}><w:defaultTabStop w:val="${tabDist}"/>${evenOdd ? "<w:evenAndOddHeaders/>" : ""}<w:characterSpacingControl w:val="doNotCompress"/>${footnotes.length ? '<w:footnotePr><w:footnote w:id="-1"/><w:footnote w:id="0"/></w:footnotePr>' : ""}${endnotes.length ? '<w:endnotePr><w:endnote w:id="-1"/><w:endnote w:id="0"/></w:endnotePr>' : ""}<w:compat><w:compatSetting w:name="compatibilityMode" w:uri="http://schemas.microsoft.com/office/word" w:val="15"/></w:compat></w:settings>`);
    docPart.rel(RT("settings"), "settings.xml");
    // 글꼴 표
    let ft = `${XH}<w:fonts ${ROOT_ATTR}>`; const seenF = new Set();
    for (const f of fontFace.values()) { if (seenF.has(f.fam)) continue; seenF.add(f.fam); ft += `<w:font w:name="${esc(clean(f.fam))}"><w:family w:val="${{ roman: "roman", swiss: "swiss", modern: "modern", script: "script", decorative: "decorative" }[f.generic] || "auto"}"/><w:pitch w:val="${f.pitch === "fixed" ? "fixed" : "variable"}"/></w:font>`; }
    out.file("word/fontTable.xml", ft + "</w:fonts>"); docPart.rel(RT("fontTable"), "fontTable.xml");
    if (abstracts.length) { out.file("word/numbering.xml", `${XH}<w:numbering ${ROOT_ATTR}>${abstracts.join("")}${nums.join("")}</w:numbering>`); docPart.rel(RT("numbering"), "numbering.xml"); ct.push(["/word/numbering.xml", "numbering"]); }
    const relsXml = (part) => `${XH}<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">${part.rels.map((r) => `<Relationship Id="${r.id}" Type="${r.type}" Target="${esc(r.target)}"${r.ext ? ' TargetMode="External"' : ""}/>`).join("")}</Relationships>`;
    if (footnotes.length) { out.file("word/footnotes.xml", `${XH}<w:footnotes ${ROOT_ATTR}>${sepNotes("footnote")}${footnotes.join("")}</w:footnotes>`); docPart.rel(RT("footnotes"), "footnotes.xml"); ct.push(["/word/footnotes.xml", "footnotes"]); if (fnPart.rels.length) out.file("word/_rels/footnotes.xml.rels", relsXml(fnPart)); }
    if (endnotes.length) { out.file("word/endnotes.xml", `${XH}<w:endnotes ${ROOT_ATTR}>${sepNotes("endnote")}${endnotes.join("")}</w:endnotes>`); docPart.rel(RT("endnotes"), "endnotes.xml"); ct.push(["/word/endnotes.xml", "endnotes"]); if (enPart.rels.length) out.file("word/_rels/endnotes.xml.rels", relsXml(enPart)); }
    if (comments.length) { out.file("word/comments.xml", `${XH}<w:comments ${ROOT_ATTR}>${comments.join("")}</w:comments>`); docPart.rel(RT("comments"), "comments.xml"); ct.push(["/word/comments.xml", "comments"]); if (cmtPart.rels.length) out.file("word/_rels/comments.xml.rels", relsXml(cmtPart)); }
    for (const p of hdrFtr) { out.file(`word/${p.name}.xml`, XH + p.xml); ct.push([`/word/${p.name}.xml`, p.name.startsWith("header") ? "header" : "footer"]); if (p.rels.length) out.file(`word/_rels/${p.name}.xml.rels`, relsXml(p)); }
    for (const m of media) out.file("word/media/" + m.file, m.bytes);
    out.file("word/_rels/document.xml.rels", relsXml(docPart));
    // 문서 정보
    const meta = kid(metaDoc, "office:meta");
    const mv = (n) => clean(textOf(kid(meta, n) || { c: [] }).trim());
    const now = new Date().toISOString().replace(/\.\d+Z$/, "Z");
    const dateOk = (s) => (/^\d{4}-\d\d-\d\dT\d\d:\d\d:\d\d/.test(s) ? s.slice(0, 19) + "Z" : now);
    out.file("docProps/core.xml", `${XH}<cp:coreProperties xmlns:cp="http://schemas.openxmlformats.org/package/2006/metadata/core-properties" xmlns:dc="http://purl.org/dc/elements/1.1/" xmlns:dcterms="http://purl.org/dc/terms/" xmlns:dcmitype="http://purl.org/dc/dcmitype/" xmlns:xsi="http://www.w3.org/2001/XMLSchema-instance">${mv("dc:title") ? `<dc:title>${esc(mv("dc:title"))}</dc:title>` : ""}${mv("dc:subject") ? `<dc:subject>${esc(mv("dc:subject"))}</dc:subject>` : ""}${mv("meta:initial-creator") || mv("dc:creator") ? `<dc:creator>${esc(mv("meta:initial-creator") || mv("dc:creator"))}</dc:creator>` : ""}${mv("dc:description") ? `<dc:description>${esc(mv("dc:description"))}</dc:description>` : ""}<dcterms:created xsi:type="dcterms:W3CDTF">${dateOk(mv("meta:creation-date"))}</dcterms:created><dcterms:modified xsi:type="dcterms:W3CDTF">${dateOk(mv("dc:date"))}</dcterms:modified></cp:coreProperties>`);
    out.file("docProps/app.xml", `${XH}<Properties xmlns="http://schemas.openxmlformats.org/officeDocument/2006/extended-properties" xmlns:vt="http://schemas.openxmlformats.org/officeDocument/2006/docPropsVTypes"><Application>Hanjang</Application></Properties>`);
    out.file("_rels/.rels", `${XH}<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/><Relationship Id="rId2" Type="http://schemas.openxmlformats.org/package/2006/relationships/metadata/core-properties" Target="docProps/core.xml"/><Relationship Id="rId3" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/extended-properties" Target="docProps/app.xml"/></Relationships>`);
    const WML = "application/vnd.openxmlformats-officedocument.wordprocessingml.";
    const exts = new Set(media.map((m) => m.ext));
    out.file("[Content_Types].xml", `${XH}<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/>${[...exts].map((e) => `<Default Extension="${e}" ContentType="${CT_IMG[e] || "application/octet-stream"}"/>`).join("")}<Override PartName="/word/document.xml" ContentType="${WML}document.main+xml"/><Override PartName="/word/styles.xml" ContentType="${WML}styles+xml"/><Override PartName="/word/settings.xml" ContentType="${WML}settings+xml"/><Override PartName="/word/fontTable.xml" ContentType="${WML}fontTable+xml"/>${ct.map(([p, k]) => `<Override PartName="${p}" ContentType="${WML}${k}+xml"/>`).join("")}<Override PartName="/docProps/core.xml" ContentType="application/vnd.openxmlformats-package.core-properties+xml"/><Override PartName="/docProps/app.xml" ContentType="application/vnd.openxmlformats-officedocument.extended-properties+xml"/></Types>`);
    const bytes = await zout.generateAsync({ type: "uint8array", compression: "DEFLATE", compressionOptions: { level: 6 } });
    const warnings = [...warnCount].map(([m, n]) => (n > 1 ? `${m} (${n}곳)` : m));
    return { bytes, warnings };
  };

  const ROOTNS = 'xmlns:wpc="http://schemas.microsoft.com/office/word/2010/wordprocessingCanvas" xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:wp14="http://schemas.microsoft.com/office/word/2010/wordprocessingDrawing" xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing" xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:w14="http://schemas.microsoft.com/office/word/2010/wordml" xmlns:wps="http://schemas.microsoft.com/office/word/2010/wordprocessingShape" mc:Ignorable="w14 wp14"';
  FX._parseOdfXml = parseXml; // 시험용
})();
