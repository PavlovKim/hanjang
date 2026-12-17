// OpenDocument 발표(.odp · 평면 .fodp) → PowerPoint(.pptx) 변환기 — 한장(Hanjang)
//   (globalThis.FxConv ||= {}).odp2pptx(u8) → Promise<{ bytes: Uint8Array(pptx), warnings: string[] }>
// 브라우저(웹뷰, 인터넷 없음)와 node 양쪽에서 돈다. 기대는 전역: JSZip(필수) · XLSX(있으면 차트 데이터 통합 문서를 넣는다).
// OASIS ODF 1.2/1.3 명세와 ECMA-376 을 보고 직접 짰다(다른 변환기 코드를 옮기지 않음).
// 옮기는 것: 슬라이드 크기 · 마스터(배경·장식 도형·자리표시자·글 스타일·테마 색) · 슬라이드 배경 · 제목/본문/부제 자리표시자 · 글(문단·글머리·번호·수준·글자 서식·정렬·
//   세로 정렬·자동 맞춤·하이퍼링크·필드) · 도형(흔한 모양은 prstGeom, 나머지는 custGeom 경로 · 채우기·선·화살촉·그림자·회전·뒤집기) · 선·연결선·꺾은선·곡선 ·
//   그림(자르기·뒤집기·투명) · 표(칸 합치기·칸 색·테두리·여백) · 묶음 · 차트(막대·선·영역·원·도넛·분산·방사) · OLE 대체 그림 · 발표자 노트 · 전환 · 숨긴 슬라이드 · 바닥글/쪽 번호
(function () {
  "use strict";
  const G = typeof globalThis !== "undefined" ? globalThis : window;
  if (G.FxConv && G.FxConv.odp2pptx) return;

  // ───────────────────────── XML 읽기(작은 파서, 이름공간을 표준 접두사로 맞춘다) ─────────────────────────
  const URI = {
    "urn:oasis:names:tc:opendocument:xmlns:office:1.0": "office", "urn:oasis:names:tc:opendocument:xmlns:style:1.0": "style",
    "urn:oasis:names:tc:opendocument:xmlns:text:1.0": "text", "urn:oasis:names:tc:opendocument:xmlns:table:1.0": "table",
    "urn:oasis:names:tc:opendocument:xmlns:drawing:1.0": "draw", "urn:oasis:names:tc:opendocument:xmlns:xsl-fo-compatible:1.0": "fo",
    "http://www.w3.org/1999/xlink": "xlink", "http://purl.org/dc/elements/1.1/": "dc", "urn:oasis:names:tc:opendocument:xmlns:meta:1.0": "meta",
    "urn:oasis:names:tc:opendocument:xmlns:datastyle:1.0": "number", "urn:oasis:names:tc:opendocument:xmlns:svg-compatible:1.0": "svg",
    "urn:oasis:names:tc:opendocument:xmlns:chart:1.0": "chart", "urn:oasis:names:tc:opendocument:xmlns:dr3d:1.0": "dr3d",
    "urn:oasis:names:tc:opendocument:xmlns:presentation:1.0": "presentation", "urn:oasis:names:tc:opendocument:xmlns:smil-compatible:1.0": "smil",
    "urn:oasis:names:tc:opendocument:xmlns:animation:1.0": "anim", "urn:oasis:names:tc:opendocument:xmlns:manifest:1.0": "manifest",
    "urn:oasis:names:tc:opendocument:xmlns:form:1.0": "form", "urn:oasis:names:tc:opendocument:xmlns:script:1.0": "script",
    "urn:org:documentfoundation:names:experimental:office:xmlns:loext:1.0": "loext", "http://openoffice.org/2010/draw": "drawooo",
    "http://openoffice.org/2010/chart": "chartooo", "http://openoffice.org/2009/office": "officeooo", "http://www.w3.org/XML/1998/namespace": "xml",
    "urn:org:documentfoundation:names:experimental:presentation:xmlns:pptx:1.0": "pptx",
  };
  const ENT = { lt: "<", gt: ">", amp: "&", quot: '"', apos: "'" };
  const decode = (s) => (s.indexOf("&") < 0 ? s : s.replace(/&(#x[0-9a-fA-F]+|#\d+|\w+);/g, (m, b) => (b[0] === "#" ? String.fromCodePoint(b[1] === "x" ? parseInt(b.slice(2), 16) : +b.slice(1)) : ENT[b] != null ? ENT[b] : m)));
  function parseXml(src) {
    const root = { n: "#doc", a: {}, c: [] }, stack = [root], nsStack = [{ xml: "http://www.w3.org/XML/1998/namespace" }];
    const re = /<!--[\s\S]*?-->|<!\[CDATA\[([\s\S]*?)\]\]>|<\?[\s\S]*?\?>|<!DOCTYPE[^>[]*(\[[\s\S]*?\])?>|<\/([^\s>]+)\s*>|<([^\s/>]+)((?:\s+[^\s=/>]+\s*=\s*(?:"[^"]*"|'[^']*'))*)\s*(\/?)>|([^<]+)/g;
    const ren = (q, ns, isAttr) => { const i = q.indexOf(":"); if (i < 0) return isAttr ? q : (ns[""] && URI[ns[""]] ? URI[ns[""]] + ":" + q : q); const p = q.slice(0, i), u = ns[p]; return (u && URI[u] ? URI[u] : p) + q.slice(i); };
    let m;
    while ((m = re.exec(src))) {
      const top = stack[stack.length - 1];
      if (m[7] != null) { if (top !== root) top.c.push(decode(m[7])); continue; }
      if (m[1] != null) { top.c.push(m[1]); continue; }
      if (m[3] != null) { stack.pop(); nsStack.pop(); continue; }
      if (m[4] == null) continue;
      const raw = {}, ns = Object.assign({}, nsStack[nsStack.length - 1]);
      const ar = /([^\s=]+)\s*=\s*(?:"([^"]*)"|'([^']*)')/g; let a;
      while ((a = ar.exec(m[5] || ""))) { const k = a[1], v = decode(a[2] != null ? a[2] : a[3]); if (k === "xmlns") ns[""] = v; else if (k.startsWith("xmlns:")) ns[k.slice(6)] = v; else raw[k] = v; }
      const el = { n: ren(m[4], ns, false), a: {}, c: [], p: top };
      for (const k in raw) el.a[ren(k, ns, true)] = raw[k];
      top.c.push(el);
      if (!m[6]) { stack.push(el); nsStack.push(ns); }
    }
    return root.c.find((c) => typeof c === "object") || null;
  }
  const els = (e) => (e ? e.c.filter((c) => typeof c === "object") : []);
  const kids = (e, n) => els(e).filter((c) => c.n === n);
  const kid = (e, n) => (e ? e.c.find((c) => typeof c === "object" && c.n === n) || null : null);
  const at = (e, n, d) => (e && e.a[n] != null ? e.a[n] : d);
  const textOf = (e) => (!e ? "" : e.c.map((c) => (typeof c === "string" ? c : c.n === "text:s" ? " ".repeat(+at(c, "text:c", 1)) : c.n === "text:tab" ? "\t" : c.n === "text:line-break" ? "\n" : textOf(c))).join(""));
  function* walk(e) { for (const c of els(e)) { yield c; yield* walk(c); } }

  // ───────────────────────── 작은 도구 ─────────────────────────
  const X = (s) => String(s == null ? "" : s).replace(/[\u0000-\u0008\u000B\u000C\u000E-\u001F\uFFFE\uFFFF]/g, "").replace(/&/g, "&amp;").replace(/</g, "&lt;").replace(/>/g, "&gt;").replace(/"/g, "&quot;");
  const R = Math.round, clamp = (v, a, b) => Math.max(a, Math.min(b, v));
  const UNIT = { cm: 360000, mm: 36000, in: 914400, inch: 914400, pt: 12700, pc: 152400, px: 9525, emu: 1 };
  const len = (s, d = 0) => { if (s == null) return d; const m = /^\s*(-?[\d.]+(?:e-?\d+)?)\s*([a-z]*)/i.exec(String(s)); if (!m) return d; const u = (m[2] || "cm").toLowerCase(); return +m[1] * (UNIT[u] != null ? UNIT[u] : 360000); };
  const pct = (s) => { const m = /(-?[\d.]+)%/.exec(s || ""); return m ? +m[1] : null; };
  const hex = (s) => { const m = /#?([0-9a-f]{6})/i.exec(s || ""); return m ? m[1].toUpperCase() : null; };
  const pts = (emu) => emu / 12700;
  const HANGUL = /[\u1100-\u11FF\u3130-\u318F\uAC00-\uD7AF]/;
  const CJK = /[\u1100-\u11FF\u2E80-\u2FFF\u3040-\u30FF\u3130-\u318F\u3400-\u4DBF\u4E00-\u9FFF\uAC00-\uD7AF\uF900-\uFAFF\uFF00-\uFFEF]/;
  const KO_FONT = /[가-힣]|CJK KR|\bKR\b|Nanum|Malgun|Gulim|Dotum|Batang|Gungsuh|Spoqa|Pretendard|Apple ?SD|UnDotum|UnBatang|Hancom|HY|함초롬|Sandoll|Noto (Sans|Serif) Korean/i;
  const fam = (s) => (s || "").split(",")[0].trim().replace(/^['"]|['"]$/g, "");
  const uuid = (n) => `{${("00000000" + (n * 2654435761 >>> 0).toString(16)).slice(-8).toUpperCase()}-1A2B-4C3D-8E9F-${("000000000000" + n.toString(16)).slice(-12).toUpperCase()}}`;
  const b64 = (s) => { const bin = typeof atob === "function" ? atob(s.replace(/\s+/g, "")) : Buffer.from(s, "base64").toString("binary"); const u = new Uint8Array(bin.length); for (let i = 0; i < bin.length; i++) u[i] = bin.charCodeAt(i); return u; };
  const utf8 = (u8) => (typeof TextDecoder !== "undefined" ? new TextDecoder("utf-8").decode(u8) : Buffer.from(u8).toString("utf8"));

  // 그림 형식 알아보기 · 본디 크기(자르기 계산용)
  function sniff(u) {
    if (!u || u.length < 8) return null;
    const s = (i, n) => String.fromCharCode.apply(null, u.subarray(i, i + n));
    if (u[0] === 0x89 && s(1, 3) === "PNG") return "png";
    if (u[0] === 0xff && u[1] === 0xd8) return "jpeg";
    if (s(0, 3) === "GIF") return "gif";
    if (s(0, 2) === "BM") return "bmp";
    if (s(0, 4) === "II*\0" || s(0, 4) === "MM\0*") return "tiff";
    if (u.length > 44 && s(40, 4) === " EMF") return "emf";
    if ((u[0] === 0xd7 && u[1] === 0xcd && u[2] === 0xc6 && u[3] === 0x9a) || (u[0] === 1 && u[1] === 0 && u[2] === 9 && u[3] === 0)) return "wmf";
    if (s(0, 6) === "VCLMTF") return "svm";
    const head = s(0, Math.min(400, u.length));
    if (/<svg[\s>]/.test(head) || (/^\s*<\?xml/.test(head) && /<svg/.test(s(0, Math.min(4000, u.length))))) return "svg";
    return null;
  }
  const CT = { png: "image/png", jpeg: "image/jpeg", gif: "image/gif", bmp: "image/bmp", tiff: "image/tiff", emf: "image/x-emf", wmf: "image/x-wmf", svg: "image/svg+xml" };
  function natSize(u, t) {   // EMU
    try {
      const be32 = (i) => ((u[i] << 24) | (u[i + 1] << 16) | (u[i + 2] << 8) | u[i + 3]) >>> 0, be16 = (i) => (u[i] << 8) | u[i + 1];
      if (t === "png") {
        const w = be32(16), h = be32(20); let dx = 96, dy = 96;
        for (let i = 8; i < u.length - 12;) { const L = be32(i), ty = String.fromCharCode(u[i + 4], u[i + 5], u[i + 6], u[i + 7]); if (ty === "pHYs" && u[i + 16] === 1) { dx = be32(i + 8) * 0.0254; dy = be32(i + 12) * 0.0254; } if (ty === "IDAT") break; i += L + 12; }
        return { w: (w / dx) * 914400, h: (h / dy) * 914400 };
      }
      if (t === "gif") return { w: ((u[6] | (u[7] << 8)) / 96) * 914400, h: ((u[8] | (u[9] << 8)) / 96) * 914400 };
      if (t === "jpeg") {
        let dx = 96, dy = 96;
        for (let i = 2; i < u.length - 9;) {
          if (u[i] !== 0xff) { i++; continue; }
          const mk = u[i + 1], L = be16(i + 2);
          if (mk === 0xe0 && String.fromCharCode(u[i + 4], u[i + 5], u[i + 6], u[i + 7]) === "JFIF" && u[i + 11] && be16(i + 12) > 1) { const k = u[i + 11] === 2 ? 2.54 : 1; dx = be16(i + 12) * k; dy = be16(i + 14) * k; }
          if (mk >= 0xc0 && mk <= 0xcf && mk !== 0xc4 && mk !== 0xc8 && mk !== 0xcc) return { w: (be16(i + 7) / dx) * 914400, h: (be16(i + 5) / dy) * 914400 };
          i += 2 + L;
        }
      }
    } catch { /* 모름 */ }
    return null;
  }

  // ───────────────────────── 스타일 모음 ─────────────────────────
  // scope: "content"(content.xml 의 자동 스타일 먼저) · "master"(styles.xml 의 자동 스타일 먼저)
  class Styles {
    constructor(stylesDoc, contentDoc) {
      this.common = new Map(); this.autoS = new Map(); this.autoC = new Map(); this.defaults = new Map();
      this.lists = { common: new Map(), S: new Map(), C: new Map() };
      this.named = { gradient: new Map(), hatch: new Map(), image: new Map(), marker: new Map(), dash: new Map(), opacity: new Map() };
      this.pageLayouts = new Map(); this.fonts = new Map(); this.masters = []; this.templates = new Map(); this.handled = new Set();
      const sd = stylesDoc, cd = contentDoc;
      const fill = (container, map, listMap) => {
        for (const s of els(container)) {
          if (s.n === "style:style") map.set(at(s, "style:family") + ":" + at(s, "style:name"), s);
          else if (s.n === "style:default-style") this.defaults.set(at(s, "style:family"), s);
          else if (s.n === "text:list-style") listMap.set(at(s, "style:name"), s);
          else if (s.n === "style:page-layout") this.pageLayouts.set(at(s, "style:name"), s);
          else if (s.n === "draw:gradient") this.named.gradient.set(at(s, "draw:name"), s);
          else if (s.n === "draw:hatch") this.named.hatch.set(at(s, "draw:name"), s);
          else if (s.n === "draw:fill-image") this.named.image.set(at(s, "draw:name"), s);
          else if (s.n === "draw:marker") this.named.marker.set(at(s, "draw:name"), s);
          else if (s.n === "draw:stroke-dash") this.named.dash.set(at(s, "draw:name"), s);
          else if (s.n === "draw:opacity") this.named.opacity.set(at(s, "draw:name"), s);
          else if (s.n === "table:table-template") this.templates.set(at(s, "table:name") || at(s, "text:style-name"), s);
        }
      };
      for (const d of [sd, cd]) {
        if (!d) continue;
        for (const ff of kids(kid(d, "office:font-face-decls"), "style:font-face")) this.fonts.set(at(ff, "style:name"), fam(at(ff, "svg:font-family", at(ff, "style:name"))));
      }
      if (sd) { fill(kid(sd, "office:styles"), this.common, this.lists.common); fill(kid(sd, "office:automatic-styles"), this.autoS, this.lists.S); }
      if (cd) { fill(kid(cd, "office:styles"), this.common, this.lists.common); fill(kid(cd, "office:automatic-styles"), this.autoC, this.lists.C); }
      const ms = sd && kid(sd, "office:master-styles");
      this.masters = ms ? kids(ms, "style:master-page") : [];
    }
    get(fam, name, scope) {
      if (!name) return null;
      const k = fam + ":" + name, first = scope === "master" ? this.autoS : this.autoC, second = scope === "master" ? this.autoC : this.autoS;
      return first.get(k) || this.common.get(k) || second.get(k) || (fam === "presentation" ? this.get("graphic", name, scope) : fam === "graphic" && this.common.get("presentation:" + name)) || null;
    }
    // 뿌리 → 잎 순서의 사슬(기본 스타일 포함)
    chain(fam, name, scope) {
      const out = [], seen = new Set(); let s = this.get(fam, name, scope);
      while (s && !seen.has(s)) { seen.add(s); out.unshift(s); const p = at(s, "style:parent-style-name"); s = p ? this.get(at(s, "style:family") || fam, p, scope) || this.get(fam, p, scope) : null; }
      const df = this.defaults.get(fam === "presentation" ? "graphic" : fam);
      if (df) out.unshift(df);
      return out;
    }
    list(name, scope) { return !name ? null : (scope === "master" ? this.lists.S.get(name) : this.lists.C.get(name)) || this.lists.common.get(name) || this.lists.S.get(name) || this.lists.C.get(name) || null; }
    font(name) { return name ? this.fonts.get(name) || name : null; }
  }
  const PROPTAG = { graphic: ["style:graphic-properties", "loext:graphic-properties"], paragraph: ["style:paragraph-properties"], text: ["style:text-properties"], "drawing-page": ["style:drawing-page-properties"], "table-cell": ["style:table-cell-properties"], "table-column": ["style:table-column-properties"], "table-row": ["style:table-row-properties"], chart: ["style:chart-properties"], table: ["style:table-properties"] };
  // 스타일 요소 목록에서 kind 속성을 합친다(앞 → 뒤로 덮어씀) · 글자 크기 % 는 앞 값에 곱한다
  function props(list, kind) {
    const o = {};
    for (const s of list) {
      if (!s) continue;
      for (const tag of PROPTAG[kind]) {
        const p = s.n === tag ? s : kid(s, tag); if (!p) continue;
        for (const k in p.a) {
          const v = p.a[k];
          if (/font-size/.test(k) && /%$/.test(v)) { const base = len(o[k] || o["fo:font-size"] || "18pt"); o[k] = (base * parseFloat(v) / 100 / 12700) + "pt"; }
          else o[k] = v;
          if (k === "fo:color" && p.a["style:use-window-font-color"] == null) delete o["style:use-window-font-color"];
          // 글꼴 이름(style:font-name*)과 글꼴 가족(fo:font-family · style:font-family-*)은 나중 것이 이긴다
          const FN = { "style:font-name": "fo:font-family", "style:font-name-asian": "style:font-family-asian", "style:font-name-complex": "style:font-family-complex" };
          for (const a in FN) { if (k === a && p.a[FN[a]] == null) delete o[FN[a]]; if (k === FN[a] && p.a[a] == null) delete o[a]; }
        }
        if (kind === "graphic") { const ls = kid(p, "text:list-style"); if (ls) o.__list = ls; }
        if (kind === "paragraph") { const ts = kid(p, "style:tab-stops"); if (ts) o.__tabs = ts; }
      }
      if (kind === "graphic" && at(s, "style:list-style-name")) o.__listName = at(s, "style:list-style-name");
      if (kind === "paragraph" && at(s, "style:list-style-name")) o.__listName = at(s, "style:list-style-name");
    }
    return o;
  }

  // ───────────────────────── 색 · 채우기 · 선 ─────────────────────────
  const clr = (h, alpha) => `<a:srgbClr val="${h}">${alpha != null && alpha < 100000 ? `<a:alpha val="${R(clamp(alpha, 0, 100000))}"/>` : ""}</a:srgbClr>`;
  const intensity = (h, p) => { if (p == null || p >= 100) return h; const n = parseInt(h, 16), k = p / 100; return [16, 8, 0].map((s) => ("0" + R(((n >> s) & 255) * k).toString(16)).slice(-2)).join("").toUpperCase(); };
  function gradXml(g, alpha) {
    const st = at(g, "draw:style", "linear"), border = (pct(at(g, "draw:border")) || 0) / 100;
    const sc = intensity(hex(at(g, "draw:start-color")) || "000000", pct(at(g, "draw:start-intensity"))), ec = intensity(hex(at(g, "draw:end-color")) || "FFFFFF", pct(at(g, "draw:end-intensity")));
    let stops = kids(g, "loext:gradient-stop").map((s) => ({ p: +at(s, "svg:offset", 0), c: hex(at(s, "loext:color-value")) || "000000" }));
    if (stops.length < 2) stops = [{ p: 0, c: sc }, { p: 1, c: ec }];
    stops = stops.map((s) => ({ p: border + s.p * (1 - border), c: s.c }));
    if (border > 0) stops.unshift({ p: 0, c: stops[0].c });
    const angDeg = parseFloat(at(g, "draw:angle", "0")) / (/deg|rad|grad/.test(at(g, "draw:angle", "")) ? 1 : 10) * (/rad/.test(at(g, "draw:angle", "")) ? 180 / Math.PI : 1);
    const gs = (arr) => `<a:gsLst>${arr.map((s) => `<a:gs pos="${R(clamp(s.p, 0, 1) * 100000)}">${clr(s.c, alpha)}</a:gs>`).join("")}</a:gsLst>`;
    if (st === "linear") return `<a:gradFill rotWithShape="1">${gs(stops)}<a:lin ang="${R(((((90 - angDeg) % 360) + 360) % 360) * 60000)}" scaled="0"/></a:gradFill>`;
    if (st === "axial") { const half = stops.map((s) => ({ p: s.p / 2, c: s.c })), back = stops.slice().reverse().map((s) => ({ p: 1 - s.p / 2, c: s.c })); return `<a:gradFill rotWithShape="1">${gs(half.concat(back.slice(1)))}<a:lin ang="${R(((((90 - angDeg) % 360) + 360) % 360) * 60000)}" scaled="0"/></a:gradFill>`; }
    // radial · ellipsoid · square · rectangular: ODF 는 바깥이 시작색, OOXML path 는 0 이 가운데
    const cx = pct(at(g, "draw:cx")) ?? 50, cy = pct(at(g, "draw:cy")) ?? 50, inv = stops.map((s) => ({ p: 1 - s.p, c: s.c })).reverse();
    const path = st === "square" || st === "rectangular" ? "rect" : "circle";
    return `<a:gradFill rotWithShape="1">${gs(inv)}<a:path path="${path}"><a:fillToRect l="${R(cx * 1000)}" t="${R(cy * 1000)}" r="${R((100 - cx) * 1000)}" b="${R((100 - cy) * 1000)}"/></a:path></a:gradFill>`;
  }
  function hatchXml(h, bg) {
    const st = at(h, "draw:style", "single"), rot = ((((+at(h, "draw:rotation", 0)) / 10) % 180) + 180) % 180, wide = len(at(h, "draw:distance", "0.2cm")) >= 0.3 * 360000;
    const dir = rot < 22.5 || rot >= 157.5 ? "h" : rot < 67.5 ? "u" : rot < 112.5 ? "v" : "d";
    let prst = st === "single" ? { h: wide ? "wdHorz" : "horz", v: wide ? "wdVert" : "vert", u: wide ? "wdUpDiag" : "upDiag", d: wide ? "wdDnDiag" : "dnDiag" }[dir] : dir === "h" || dir === "v" ? (wide ? "lgGrid" : "smGrid") : (wide ? "wdDnDiag" : "diagCross");
    if (st !== "single" && (dir === "u" || dir === "d")) prst = "diagCross";
    return `<a:pattFill prst="${prst}"><a:fgClr>${clr(hex(at(h, "draw:color")) || "000000")}</a:fgClr><a:bgClr>${bg ? clr(bg) : clr("FFFFFF", 0)}</a:bgClr></a:pattFill>`;
  }
  const MARK = (name, el) => {
    const n = (name || "").replace(/_20_/g, " ").toLowerCase(), d = at(el, "svg:d", "");
    if (/circle|oval|dimension|point|round/.test(n)) return "oval";
    if (/square|diamond|rhomb/.test(n)) return "diamond";
    if (/line arrow|^arrow line|open|cross|^line/.test(n)) return "arrow";
    if (/concave|stealth|tail/.test(n)) return "stealth";
    if (/arrow|triangle/.test(n) || /^M\s*\d/.test(d)) return "triangle";
    return "triangle";
  };

  // ───────────────────────── 수식 도형(enhanced-geometry) ─────────────────────────
  function geoEngine(eg, wE, hE) {
    const vb = (at(eg, "svg:viewBox", "0 0 21600 21600")).trim().split(/[\s,]+/).map(Number);
    const logW = wE / 360, logH = hE / 360;       // 1/100 mm
    let [vx, vy, vw, vh] = vb.length === 4 ? vb : [0, 0, 21600, 21600];
    if (!vw || !vh) { vx = 0; vy = 0; vw = logW || 1; vh = logH || 1; }
    const mods = (at(eg, "draw:modifiers", "")).trim().split(/\s+/).filter(Boolean).map(Number);
    const eqs = new Map(); for (const q of kids(eg, "draw:equation")) eqs.set(at(q, "draw:name"), at(q, "draw:formula", "0"));
    const cache = new Map(), busy = new Set();
    const CONST = { pi: Math.PI, left: vx, top: vy, right: vx + vw, bottom: vy + vh, width: vw, height: vh, logwidth: logW, logheight: logH, xstretch: 0, ystretch: 0, hasstroke: 1, hasfill: 1 };
    const evalEq = (name) => {
      if (cache.has(name)) return cache.get(name);
      if (busy.has(name) || !eqs.has(name)) return 0;
      busy.add(name); const v = evalExpr(eqs.get(name)); busy.delete(name); cache.set(name, v); return v;
    };
    function evalExpr(src) {
      const t = src.match(/\?[\w]+|\$\d+|\d*\.\d+(?:e-?\d+)?|\d+(?:e-?\d+)?|[a-z]\w*|[-+*/(),]/gi) || []; let i = 0;
      const peek = () => t[i], next = () => t[i++];
      const prim = () => {
        const k = next();
        if (k == null) return 0;
        if (k === "(") { const v = add(); next(); return v; }
        if (k === "-") return -prim();
        if (k === "+") return prim();
        if (k[0] === "?") return evalEq(k.slice(1));
        if (k[0] === "$") { const n = +k.slice(1); return mods[n] != null ? mods[n] : 0; }
        if (/^[\d.]/.test(k)) return +k;
        const lk = k.toLowerCase();
        if (peek() === "(") {
          next(); const args = []; if (peek() !== ")") { args.push(add()); while (peek() === ",") { next(); args.push(add()); } } next();
          const [a, b, c] = args;
          switch (lk) {
            case "abs": return Math.abs(a); case "sqrt": return Math.sqrt(Math.max(0, a)); case "sin": return Math.sin(a); case "cos": return Math.cos(a); case "tan": return Math.tan(a);
            case "atan": return Math.atan(a); case "atan2": return Math.atan2(a, b); case "min": return Math.min(a, b); case "max": return Math.max(a, b); case "if": return a > 0 ? b : c;
            default: return 0;
          }
        }
        return CONST[lk] != null ? CONST[lk] : 0;
      };
      const mul = () => { let v = prim(); while (peek() === "*" || peek() === "/") { const o = next(), r = prim(); v = o === "*" ? v * r : r ? v / r : 0; } return v; };
      const add = () => { let v = mul(); while (peek() === "+" || peek() === "-") { const o = next(), r = mul(); v = o === "+" ? v + r : v - r; } return v; };
      try { const v = add(); return isFinite(v) ? v : 0; } catch { return 0; }
    }
    const val = (tok) => (tok == null ? 0 : tok[0] === "?" ? evalEq(tok.slice(1)) : tok[0] === "$" ? (mods[+tok.slice(1)] || 0) : /^[-\d.]/.test(tok) ? +tok : CONST[tok.toLowerCase()] != null ? CONST[tok.toLowerCase()] : 0);
    const sx = wE / vw, sy = hE / vh;
    const X_ = (x) => (x - vx) * sx, Y_ = (y) => (y - vy) * sy;
    // 경로 → 부분 경로 목록 [{cmds:[...], fill, stroke}] (EMU, 도형 안 좌표)
    function paths(pathStr) {
      const toks = (pathStr || "").match(/[A-Za-z](?![\w])|\?\w+|\$\d+|-?\d*\.?\d+(?:e-?\d+)?|[a-z]\w+/gi) || [];
      const out = []; let cur = { cmds: [], fill: true, stroke: true }, cx = 0, cy = 0, sx0 = 0, sy0 = 0, i = 0;
      const isCmd = (k) => k != null && /^[A-Za-z]$/.test(k);
      const num = () => val(toks[i++]);
      const pt = () => { const x = X_(num()), y = Y_(num()); return [x, y]; };
      const flush = () => { if (cur.cmds.length) out.push(cur); cur = { cmds: [], fill: true, stroke: true }; };
      const arc = (rx, ry, st, sw, line) => {  // 각도: 도(화면 기준 시계 방향)
        const s = st * Math.PI / 180, ox = cx - rx * Math.cos(s), oy = cy - ry * Math.sin(s);
        cur.cmds.push(["arc", rx, ry, st, sw]);
        const e = (st + sw) * Math.PI / 180; cx = ox + rx * Math.cos(e); cy = oy + ry * Math.sin(e);
        return line;
      };
      const ellipseSeg = (ccx, ccy, rx, ry, a0, a1, move) => {  // 화면 각도(시계 방향 양수)
        const p0 = [ccx + rx * Math.cos(a0 * Math.PI / 180), ccy + ry * Math.sin(a0 * Math.PI / 180)];
        if (move || !cur.cmds.length) { cur.cmds.push(["M", p0[0], p0[1]]); sx0 = p0[0]; sy0 = p0[1]; } else cur.cmds.push(["L", p0[0], p0[1]]);
        cx = p0[0]; cy = p0[1];
        if (Math.abs(a1 - a0) > 1e-9) arc(rx, ry, a0, a1 - a0);
      };
      let last = "";
      while (i < toks.length) {
        let c = toks[i];
        if (isCmd(c)) { i++; last = c; } else c = last;
        if (!c) { i++; continue; }
        const more = () => i < toks.length && !isCmd(toks[i]);
        switch (c) {
          case "M": { const [x, y] = pt(); cur.cmds.push(["M", x, y]); cx = sx0 = x; cy = sy0 = y; last = "L"; break; }
          case "L": { do { const [x, y] = pt(); cur.cmds.push(["L", x, y]); cx = x; cy = y; } while (more()); break; }
          case "C": { do { const a = pt(), b = pt(), d = pt(); cur.cmds.push(["C", a[0], a[1], b[0], b[1], d[0], d[1]]); cx = d[0]; cy = d[1]; } while (more()); break; }
          case "Q": { do { const a = pt(), d = pt(); cur.cmds.push(["Q", a[0], a[1], d[0], d[1]]); cx = d[0]; cy = d[1]; } while (more()); break; }
          case "Z": cur.cmds.push(["Z"]); cx = sx0; cy = sy0; break;
          case "N": flush(); break;
          case "F": cur.fill = false; break;
          case "S": cur.stroke = false; break;
          case "T": case "U": {   // angle-ellipse(to): 가운데 x y, 반지름 w h, 각 t0 t1(도, 수학 방향 = 반시계)
            do {
              const ccx = X_(num()), ccy = Y_(num()), rx = val(toks[i++]) * sx, ry = val(toks[i++]) * sy; let t0 = num(), t1 = num();
              if (t1 <= t0) t1 += 360 * Math.ceil((t0 - t1) / 360 || 1);
              ellipseSeg(ccx, ccy, Math.abs(rx), Math.abs(ry), -t0, -t1, c === "U");
            } while (more());
            break;
          }
          case "A": case "B": case "W": case "V": {   // 테두리 사각형 + 시작/끝 방향 점; A·B 반시계, W·V 시계
            do {
              const x1 = X_(num()), y1 = Y_(num()), x2 = X_(num()), y2 = Y_(num()), x3 = X_(num()), y3 = Y_(num()), x4 = X_(num()), y4 = Y_(num());
              const ccx = (x1 + x2) / 2, ccy = (y1 + y2) / 2, rx = Math.abs(x2 - x1) / 2 || 1, ry = Math.abs(y2 - y1) / 2 || 1;
              const a0 = Math.atan2((y3 - ccy) / ry, (x3 - ccx) / rx) * 180 / Math.PI, a1 = Math.atan2((y4 - ccy) / ry, (x4 - ccx) / rx) * 180 / Math.PI;
              let sw;
              if (c === "W" || c === "V") { sw = (((a1 - a0) % 360) + 360) % 360; if (sw < 1e-6) sw = 360; }
              else { sw = -((((a0 - a1) % 360) + 360) % 360); if (sw > -1e-6) sw = -360; }
              ellipseSeg(ccx, ccy, rx, ry, a0, a0 + sw, c === "B" || c === "V");
            } while (more());
            break;
          }
          case "X": case "Y": {   // 사분 타원: X 는 처음 접선이 가로, Y 는 세로 — 번갈아
            let horiz = c === "X";
            do {
              const [x, y] = pt(), k = 0.5522847498;
              const c1 = horiz ? [cx + k * (x - cx), cy] : [cx, cy + k * (y - cy)], c2 = horiz ? [x, y - k * (y - cy)] : [x - k * (x - cx), y];
              cur.cmds.push(["C", c1[0], c1[1], c2[0], c2[1], x, y]); cx = x; cy = y; horiz = !horiz;
            } while (more());
            break;
          }
          case "G": {   // arcangleto: wR hR stAng swAng (도, OOXML arcTo 와 같은 뜻)
            do { const rx = val(toks[i++]) * sx, ry = val(toks[i++]) * sy, st = num(), sw = num(); arc(Math.abs(rx), Math.abs(ry), st, sw); } while (more());
            break;
          }
          case "H": case "I": case "J": case "K": break;   // 어둡게/밝게 — 무시
          default: i++;
        }
      }
      flush();
      return out;
    }
    const textRect = () => {
      const ta = (at(eg, "draw:text-areas", "")).trim().split(/\s+/).filter(Boolean);
      if (ta.length < 4) return null;
      return { l: X_(val(ta[0])), t: Y_(val(ta[1])), r: X_(val(ta[2])), b: Y_(val(ta[3])) };
    };
    return { paths, textRect, mods, eq: evalEq };
  }
  // 부분 경로 → a:custGeom
  function custGeomXml(subs, wE, hE, rect) {
    const P = (x, y) => `<a:pt x="${R(x)}" y="${R(y)}"/>`;
    const body = subs.map((s) => {
      let d = "";
      for (const c of s.cmds) {
        if (c[0] === "M") d += `<a:moveTo>${P(c[1], c[2])}</a:moveTo>`;
        else if (c[0] === "L") d += `<a:lnTo>${P(c[1], c[2])}</a:lnTo>`;
        else if (c[0] === "C") d += `<a:cubicBezTo>${P(c[1], c[2])}${P(c[3], c[4])}${P(c[5], c[6])}</a:cubicBezTo>`;
        else if (c[0] === "Q") d += `<a:quadBezTo>${P(c[1], c[2])}${P(c[3], c[4])}</a:quadBezTo>`;
        else if (c[0] === "arc") d += `<a:arcTo wR="${R(c[1])}" hR="${R(c[2])}" stAng="${R(c[3] * 60000)}" swAng="${R(c[4] * 60000)}"/>`;
        else if (c[0] === "Z") d += "<a:close/>";
      }
      if (!d) return "";
      if (!/^<a:moveTo/.test(d)) d = `<a:moveTo>${P(0, 0)}</a:moveTo>` + d;
      return `<a:path w="${R(wE) || 1}" h="${R(hE) || 1}"${s.fill ? "" : ' fill="none"'}${s.stroke ? "" : ' stroke="0"'}>${d}</a:path>`;
    }).join("");
    const r = rect ? `<a:rect l="${R(rect.l)}" t="${R(rect.t)}" r="${R(rect.r)}" b="${R(rect.b)}"/>` : `<a:rect l="l" t="t" r="r" b="b"/>`;
    return `<a:custGeom><a:avLst/><a:gdLst/><a:ahLst/><a:cxnLst/>${r}<a:pathLst>${body || `<a:path w="1" h="1"/>`}</a:pathLst></a:custGeom>`;
  }
  // SVG 경로(svg:d) → 부분 경로(viewBox 좌표 → EMU)
  function svgPath(d, map) {
    const toks = (d || "").match(/[MmLlHhVvCcSsQqTtAaZz]|-?(?:\d*\.\d+|\d+\.?)(?:e[-+]?\d+)?/g) || [];
    const out = []; let cur = { cmds: [], fill: true, stroke: true }, i = 0, cmd = "", x = 0, y = 0, x0 = 0, y0 = 0, lc = null, lq = null;
    const n = () => +toks[i++];
    const push = (c) => cur.cmds.push(c);
    const isNum = () => i < toks.length && !/^[A-Za-z]$/.test(toks[i]);
    const P = (px, py) => map(px, py);
    while (i < toks.length) {
      if (/^[A-Za-z]$/.test(toks[i])) cmd = toks[i++];
      const rel = cmd === cmd.toLowerCase(), C = cmd.toUpperCase();
      if (C === "Z") { push(["Z"]); x = x0; y = y0; lc = lq = null; if (isNum()) { /* 버림 */ i++; } continue; }
      if (!isNum()) { i++; continue; }
      if (C === "M") { let nx = n(), ny = n(); if (rel) { nx += x; ny += y; } if (cur.cmds.length) { out.push(cur); cur = { cmds: [], fill: true, stroke: true }; } push(["M", ...P(nx, ny)]); x = x0 = nx; y = y0 = ny; cmd = rel ? "l" : "L"; lc = lq = null; continue; }
      if (C === "L") { let nx = n(), ny = n(); if (rel) { nx += x; ny += y; } push(["L", ...P(nx, ny)]); x = nx; y = ny; lc = lq = null; continue; }
      if (C === "H") { let nx = n(); if (rel) nx += x; push(["L", ...P(nx, y)]); x = nx; lc = lq = null; continue; }
      if (C === "V") { let ny = n(); if (rel) ny += y; push(["L", ...P(x, ny)]); y = ny; lc = lq = null; continue; }
      if (C === "C" || C === "S") {
        let x1, y1; if (C === "C") { x1 = n(); y1 = n(); if (rel) { x1 += x; y1 += y; } } else { x1 = lc ? 2 * x - lc[0] : x; y1 = lc ? 2 * y - lc[1] : y; }
        let x2 = n(), y2 = n(), nx = n(), ny = n(); if (rel) { x2 += x; y2 += y; nx += x; ny += y; }
        push(["C", ...P(x1, y1), ...P(x2, y2), ...P(nx, ny)]); lc = [x2, y2]; lq = null; x = nx; y = ny; continue;
      }
      if (C === "Q" || C === "T") {
        let x1, y1; if (C === "Q") { x1 = n(); y1 = n(); if (rel) { x1 += x; y1 += y; } } else { x1 = lq ? 2 * x - lq[0] : x; y1 = lq ? 2 * y - lq[1] : y; }
        let nx = n(), ny = n(); if (rel) { nx += x; ny += y; }
        push(["Q", ...P(x1, y1), ...P(nx, ny)]); lq = [x1, y1]; lc = null; x = nx; y = ny; continue;
      }
      if (C === "A") {   // 타원 호 → 3차 베지어
        let rx = Math.abs(n()), ry = Math.abs(n()); const phi = n() * Math.PI / 180, fa = n(), fs = n(); let nx = n(), ny = n(); if (rel) { nx += x; ny += y; }
        for (const b of arcToBez(x, y, rx, ry, phi, fa, fs, nx, ny)) push(["C", ...P(b[0], b[1]), ...P(b[2], b[3]), ...P(b[4], b[5])]);
        x = nx; y = ny; lc = lq = null; continue;
      }
      i++;
    }
    if (cur.cmds.length) out.push(cur);
    return out;
  }
  function arcToBez(x1, y1, rx, ry, phi, fa, fs, x2, y2) {
    if (!rx || !ry) return [[x1, y1, x2, y2, x2, y2]];
    const cp = Math.cos(phi), sp = Math.sin(phi), dx = (x1 - x2) / 2, dy = (y1 - y2) / 2, x1p = cp * dx + sp * dy, y1p = -sp * dx + cp * dy;
    let L = (x1p * x1p) / (rx * rx) + (y1p * y1p) / (ry * ry); if (L > 1) { rx *= Math.sqrt(L); ry *= Math.sqrt(L); }
    const sgn = fa === fs ? -1 : 1, num = rx * rx * ry * ry - rx * rx * y1p * y1p - ry * ry * x1p * x1p, den = rx * rx * y1p * y1p + ry * ry * x1p * x1p;
    const co = sgn * Math.sqrt(Math.max(0, num / den)), cxp = (co * rx * y1p) / ry, cyp = (-co * ry * x1p) / rx;
    const cx = cp * cxp - sp * cyp + (x1 + x2) / 2, cy = sp * cxp + cp * cyp + (y1 + y2) / 2;
    const ang = (ux, uy, vx, vy) => { const a = Math.atan2(ux * vy - uy * vx, ux * vx + uy * vy); return a; };
    const t1 = ang(1, 0, (x1p - cxp) / rx, (y1p - cyp) / ry); let dt = ang((x1p - cxp) / rx, (y1p - cyp) / ry, (-x1p - cxp) / rx, (-y1p - cyp) / ry);
    if (!fs && dt > 0) dt -= 2 * Math.PI; else if (fs && dt < 0) dt += 2 * Math.PI;
    const segs = Math.ceil(Math.abs(dt) / (Math.PI / 2)), d = dt / segs, k = (4 / 3) * Math.tan(d / 4), out = [];
    const pt = (t) => [cx + rx * Math.cos(t) * cp - ry * Math.sin(t) * sp, cy + rx * Math.cos(t) * sp + ry * Math.sin(t) * cp];
    const dv = (t) => [-rx * Math.sin(t) * cp - ry * Math.cos(t) * sp, -rx * Math.sin(t) * sp + ry * Math.cos(t) * cp];
    for (let s = 0; s < segs; s++) { const a = t1 + s * d, b = a + d, p0 = pt(a), p1 = pt(b), d0 = dv(a), d1 = dv(b); out.push([p0[0] + k * d0[0], p0[1] + k * d0[1], p1[0] - k * d1[0], p1[1] - k * d1[1], p1[0], p1[1]]); }
    return out;
  }

  // 흔한 모양 → prstGeom (편집기가 정확히 그리는 것 위주)
  const PRST_OK = new Set("rect roundRect ellipse triangle rtTriangle diamond parallelogram trapezoid pentagon hexagon octagon star4 star5 star6 star7 star8 star10 star12 star16 star24 star32 rightArrow leftArrow upArrow downArrow leftRightArrow upDownArrow chevron homePlate plus snip1Rect frame donut heart can flowChartTerminator flowChartProcess flowChartDecision flowChartAlternateProcess flowChartConnector flowChartInputOutput flowChartExtract flowChartMerge line straightConnector1 bentConnector2 bentConnector3 curvedConnector3 wedgeRectCallout wedgeRoundRectCallout wedgeEllipseCallout".split(" "));
  const ADJ_NAMES = { star5: ["adj", "hf", "vf"], star6: ["adj", "hf"], star7: ["adj", "hf", "vf"], star10: ["adj", "hf"], hexagon: ["adj", "vf"], frame: ["adj1"] };
  // 본래 Impress 모양: 조절값이 없거나 기본값일 때 그대로 맞는 것 · 조절값을 OOXML adj 로 바꿀 수 있는 것
  const NATIVE = {
    rectangle: "rect", ellipse: "ellipse", circle: "ellipse", diamond: "diamond", "right-triangle": "rtTriangle", pentagon: "pentagon", heart: "heart", star5: "star5",
    "flowchart-process": "flowChartProcess", "flowchart-decision": "flowChartDecision", "flowchart-alternate-process": "flowChartAlternateProcess", "flowchart-terminator": "flowChartTerminator",
    "flowchart-connector": "flowChartConnector", "flowchart-data": "flowChartInputOutput", "flowchart-extract": "flowChartExtract", "flowchart-merge": "flowChartMerge",
    "round-rectangle": (m) => ({ prst: "roundRect", av: { adj: (m[0] ?? 3600) / 21600 * 100000 } }),
    "isosceles-triangle": (m) => ({ prst: "triangle", av: { adj: (m[0] ?? 10800) / 21600 * 100000 } }),
    parallelogram: (m, w, h) => ({ prst: "parallelogram", av: { adj: (m[0] ?? 5400) / 21600 * w / Math.min(w, h) * 100000 } }),
    hexagon: (m, w, h) => ({ prst: "hexagon", av: { adj: (m[0] ?? 5400) / 21600 * w / Math.min(w, h) * 100000, vf: 115470 } }),
    "right-arrow": (m, w, h) => ({ prst: "rightArrow", av: { adj1: (21600 - 2 * (m[1] ?? 5400)) / 21600 * 100000, adj2: (21600 - (m[0] ?? 16200)) / 21600 * w / Math.min(w, h) * 100000 } }),
    "left-arrow": (m, w, h) => ({ prst: "leftArrow", av: { adj1: (21600 - 2 * (m[1] ?? 5400)) / 21600 * 100000, adj2: (m[0] ?? 5400) / 21600 * w / Math.min(w, h) * 100000 } }),
    chevron: (m, w, h) => ({ prst: "chevron", av: { adj: (21600 - (m[0] ?? 16200)) / 21600 * w / Math.min(w, h) * 100000 } }),
    "pentagon-right": (m, w, h) => ({ prst: "homePlate", av: { adj: (21600 - (m[0] ?? 16200)) / 21600 * w / Math.min(w, h) * 100000 } }),
  };
  // 경로를 안 쓰는 본래 모양(LibreOffice 가 이름만 쓰는 것) → 비슷한 프리셋
  const NOPATH = { cloud: "cloud", sun: "sun", moon: "moon", smiley: "smileyFace", lightning: "lightningBolt", "block-arc": "blockArc", "puzzle": "rect", "octagon-bevel": "octagon", "quad-bevel": "bevel", "paper": "foldedCorner", "frame": "frame", "ring": "donut", "can": "can", "cube": "cube", "forbidden": "noSmoking", "flower": "star8", "bang": "irregularSeal1", "vertical-scroll": "verticalScroll", "horizontal-scroll": "horizontalScroll", "mso-spt100": "rect" };
  const avXml = (av) => `<a:avLst>${Object.keys(av || {}).map((k) => `<a:gd name="${k}" fmla="val ${R(av[k])}"/>`).join("")}</a:avLst>`;

  // ───────────────────────── 변환기 본체 ─────────────────────────
  async function odp2pptx(u8) {
    const JSZip = G.JSZip; if (!JSZip) throw new Error("JSZip 이 없습니다");
    u8 = u8 instanceof Uint8Array ? u8 : new Uint8Array(u8);
    const warn = new Map(); const W = (m) => warn.set(m, (warn.get(m) || 0) + 1);
    // ── 읽기: zip(.odp) 또는 평면 XML(.fodp)
    let zin = null, contentDoc, stylesDoc, metaDoc, flat = null;
    const isZip = u8[0] === 0x50 && u8[1] === 0x4b;
    if (isZip) {
      zin = await JSZip.loadAsync(u8);
      const man = zin.file("META-INF/manifest.xml"); if (man && /encryption-data/.test(await man.async("string"))) throw new Error("암호가 걸린 문서는 열 수 없습니다");
      const rd = async (p) => { const f = zin.file(p); return f ? parseXml(await f.async("string")) : null; };
      contentDoc = await rd("content.xml"); stylesDoc = await rd("styles.xml"); metaDoc = await rd("meta.xml");
      if (!contentDoc) throw new Error("content.xml 이 없습니다 — OpenDocument 발표 파일이 아닙니다");
    } else {
      flat = parseXml(utf8(u8));
      if (!flat || flat.n !== "office:document") throw new Error("OpenDocument 발표 파일이 아닙니다");
      contentDoc = flat; stylesDoc = flat; metaDoc = flat;
    }
    const body = kid(kid(contentDoc, "office:body"), "office:presentation");
    if (!body) throw new Error("발표 문서(office:presentation)가 아닙니다");
    const ST = new Styles(stylesDoc, flat ? null : contentDoc);
    // 그림 등 내부 파일 읽기
    const binCache = new Map();
    async function getBin(href, el) {
      if (el) { const bd = kid(el, "office:binary-data"); if (bd) return b64(textOf(bd)); }
      if (!href || !zin) return null;
      let p = href.replace(/^\.\//, "").replace(/^\//, ""); try { p = decodeURIComponent(p); } catch { /* 그대로 */ }
      if (binCache.has(p)) return binCache.get(p);
      const f = zin.file(p); const v = f ? await f.async("uint8array") : null; binCache.set(p, v); return v;
    }

    // ── 출력 상태
    const out = new Map();   // 경로 → 문자열 또는 Uint8Array
    const ctDefaults = new Map([["rels", "application/vnd.openxmlformats-package.relationships+xml"], ["xml", "application/xml"]]), ctOverrides = new Map();
    const media = new Map(); let mediaN = 0, chartN = 0, xlsxN = 0;
    const PNS = `xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"`;
    const HEAD = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n`;
    const RT = (s) => "http://schemas.openxmlformats.org/officeDocument/2006/relationships/" + s;
    const CTP = "application/vnd.openxmlformats-officedocument.presentationml.";
    const relsXml = (list) => `${HEAD}<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">${list.map((r) => `<Relationship Id="${r.id}" Type="${r.type}" Target="${X(r.target)}"${r.ext ? ' TargetMode="External"' : ""}/>`).join("")}</Relationships>`;
    class Part {
      constructor(path) { this.path = path; this.rels = []; this.byKey = new Map(); }
      rel(type, target, ext) { const k = type + "|" + target + "|" + !!ext; if (this.byKey.has(k)) return this.byKey.get(k); const id = "rId" + (this.rels.length + 1); this.rels.push({ id, type, target, ext }); this.byKey.set(k, id); return id; }
      write(xml) { out.set(this.path, xml); if (this.rels.length) { const i = this.path.lastIndexOf("/"); out.set(this.path.slice(0, i) + "/_rels/" + this.path.slice(i + 1) + ".rels", relsXml(this.rels)); } }
    }
    async function addMedia(bytes, key) {
      const t = sniff(bytes); if (!t || t === "svm") return null;
      const k = key || null; if (k && media.has(k)) return media.get(k);
      const ext = t === "jpeg" ? "jpeg" : t, p = `ppt/media/image${++mediaN}.${ext}`;
      out.set(p, bytes); ctDefaults.set(ext, CT[t]);
      const m = { path: p, type: t, nat: natSize(bytes, t) }; if (k) media.set(k, m); return m;
    }

    // ── 슬라이드 크기
    let slideW = 10080625, slideH = 5670550;
    const master0 = ST.masters[0];
    if (master0) { const pl = ST.pageLayouts.get(at(master0, "style:page-layout-name")), pp = pl && kid(pl, "style:page-layout-properties"); if (pp) { slideW = R(len(at(pp, "fo:page-width"), slideW)); slideH = R(len(at(pp, "fo:page-height"), slideH)); } }
    slideW = clamp(slideW, 914400, 51206400); slideH = clamp(slideH, 914400, 51206400);

    // 머리글·바닥글·날짜 선언
    const decls = { footer: new Map(), header: new Map(), dt: new Map() };
    for (const d of els(body)) {
      if (d.n === "presentation:footer-decl") decls.footer.set(at(d, "presentation:name"), textOf(d));
      else if (d.n === "presentation:header-decl") decls.header.set(at(d, "presentation:name"), textOf(d));
      else if (d.n === "presentation:date-time-decl") decls.dt.set(at(d, "presentation:name"), { fixed: at(d, "presentation:source") === "fixed", text: textOf(d) });
    }
    const pages = kids(body, "draw:page");
    const pageIndexByName = new Map(); pages.forEach((p, i) => { pageIndexByName.set(at(p, "draw:name", "page" + (i + 1)), i); pageIndexByName.set("page" + (i + 1), i); });

    // ───────── 글 ─────────
    // 글자 속성 → a:rPr / a:defRPr
    // 동아시아 글자(한글·한자·가나)는 *-asian 속성을 쓴다(ODF) — 크기·굵기·기울임을 바꿔 끼운다
    const ASIAN_KEYS = [["fo:font-size", "style:font-size-asian"], ["fo:font-weight", "style:font-weight-asian"], ["fo:font-style", "style:font-style-asian"]];
    const ASIAN_DEF = { "fo:font-weight": "normal", "fo:font-style": "normal" };
    const asianVal = (tp, w, a) => (tp[a] != null ? tp[a] : ASIAN_DEF[w] != null && tp[w] != null ? ASIAN_DEF[w] : tp[w]);
    const asianOf = (tp) => { const o = Object.assign({}, tp); for (const [w, a] of ASIAN_KEYS) { const v = asianVal(tp, w, a); if (v != null) o[w] = v; } return o; };
    const asianDiffers = (tp) => ASIAN_KEYS.some(([w, a]) => (asianVal(tp, w, a) || "") !== (tp[w] || ""));
    // 글을 글자 갈래로 나눈다: [{ t, asian }] — 공백·문장부호는 앞 조각에 붙인다
    function splitScript(t) {
      const out = [];
      for (const ch of t) {
        const cp = ch.codePointAt(0);
        const kind = CJK.test(ch) ? 1 : /[\s\p{P}\p{S}]/u.test(ch) || (cp >= 0x2000 && cp <= 0x206f) ? 0 : 2;
        const last = out[out.length - 1];
        if (!last) out.push({ t: ch, k: kind });
        else if (kind === 0 || last.k === kind) last.t += ch;
        else if (last.k === 0) { last.t += ch; last.k = kind; }
        else out.push({ t: ch, k: kind });
      }
      return out.map((o) => ({ t: o.t, asian: o.k === 1 }));
    }
    function rPr(tag, tp, txt, extra = "") {
      if (txt && CJK.test(txt) && !/[A-Za-z0-9]/.test(txt.replace(/[^\x00-\x7f]/g, "").replace(/\s/g, "")) ) tp = asianOf(tp);
      const at2 = [];
      const lang = tp["fo:language"] && tp["fo:language"] !== "zxx" ? tp["fo:language"] + (tp["fo:country"] && tp["fo:country"] !== "none" ? "-" + tp["fo:country"] : "") : null;
      if (tag === "a:rPr" || tag === "a:endParaRPr") at2.push(`lang="${X(txt && HANGUL.test(txt) ? "ko-KR" : lang || "ko-KR")}"`);
      const sz = tp["fo:font-size"] && !/%/.test(tp["fo:font-size"]) ? pts(len(tp["fo:font-size"])) : null;
      if (sz) at2.push(`sz="${clamp(R(sz * 100), 100, 400000)}"`);
      const bold = (w) => w && (w === "bold" || +w >= 600);
      if (tp["fo:font-weight"]) at2.push(`b="${bold(tp["fo:font-weight"]) ? 1 : 0}"`);
      if (tp["fo:font-style"]) at2.push(`i="${/italic|oblique/.test(tp["fo:font-style"]) ? 1 : 0}"`);
      const ul = tp["style:text-underline-style"];
      if (ul) {
        const ty = tp["style:text-underline-type"], wd = tp["style:text-underline-width"];
        let u = ul === "none" ? "none" : ty === "double" ? "dbl" : { dotted: "dotted", dash: "dash", "long-dash": "dashLong", "dot-dash": "dotDash", "dot-dot-dash": "dotDotDash", wave: "wavy" }[ul] || "sng";
        if (u !== "none" && wd === "bold") u = { sng: "heavy", dotted: "dottedHeavy", dash: "dashHeavy", wavy: "wavyHeavy" }[u] || u;
        at2.push(`u="${u}"`);
      }
      const lt = tp["style:text-line-through-style"]; if (lt) at2.push(`strike="${lt === "none" ? "noStrike" : tp["style:text-line-through-type"] === "double" ? "dblStrike" : "sngStrike"}"`);
      const ls = tp["fo:letter-spacing"]; if (ls && ls !== "normal") at2.push(`spc="${R(pts(len(ls)) * 100)}"`);
      if (tp["fo:font-variant"] === "small-caps") at2.push('cap="small"'); else if (tp["fo:text-transform"] === "uppercase") at2.push('cap="all"');
      const pos = tp["style:text-position"];
      if (pos) { const m = /^(super|sub|-?[\d.]+%)/.exec(pos.trim()); if (m) { const v = m[1] === "super" ? 33 : m[1] === "sub" ? -33 : parseFloat(m[1]); if (v) at2.push(`baseline="${R(v * 1000)}"`); } }
      if (tp["style:letter-kerning"] === "true" && tag !== "a:endParaRPr") at2.push('kern="1200"');
      let kidsX = "";
      if (tp["style:text-outline"] === "true") kidsX += `<a:ln w="9525">${clr(hex(tp["fo:color"]) || "000000")}</a:ln>`.replace("<a:ln w=\"9525\"><a:srgbClr", "<a:ln w=\"9525\"><a:solidFill><a:srgbClr").replace(/<\/a:srgbClr><\/a:ln>$/, "</a:srgbClr></a:solidFill></a:ln>");
      const c = hex(tp["fo:color"]), op = pct(tp["loext:opacity"]);
      if (tp["style:use-window-font-color"] !== "true" && c) kidsX += `<a:solidFill>${clr(c, op != null ? op * 1000 : null)}</a:solidFill>`;
      if (tp["fo:text-shadow"] && tp["fo:text-shadow"] !== "none") kidsX += `<a:effectLst><a:outerShdw blurRad="38100" dist="38100" dir="2700000" algn="tl"><a:srgbClr val="000000"><a:alpha val="43000"/></a:srgbClr></a:outerShdw></a:effectLst>`;
      const bg = tp["fo:background-color"]; if (bg && bg !== "transparent" && hex(bg)) kidsX += `<a:highlight>${clr(hex(bg))}</a:highlight>`;
      const latin = fam(tp["fo:font-family"]) || ST.font(tp["style:font-name"]);
      let ea = fam(tp["style:font-family-asian"]) || ST.font(tp["style:font-name-asian"]);
      const cs = fam(tp["style:font-family-complex"]) || ST.font(tp["style:font-name-complex"]);
      if (latin && KO_FONT.test(latin) && (!ea || !KO_FONT.test(ea))) ea = latin;   // 한글 글꼴은 ea 로
      if (latin) kidsX += `<a:latin typeface="${X(latin)}"/>`;
      if (ea) kidsX += `<a:ea typeface="${X(ea)}"/>`;
      if (cs) kidsX += `<a:cs typeface="${X(cs)}"/>`;
      kidsX += extra;
      return `<${tag}${at2.length ? " " + at2.join(" ") : ""}${kidsX ? `>${kidsX}</${tag}>` : "/>"}`;
    }
    // 글머리 정보: 목록 스타일 + 수준(1부터)
    function bulletOf(listEl, level, startOverride) {
      if (!listEl) return null;
      const lv = els(listEl).find((c) => +at(c, "text:level") === level) || els(listEl).filter((c) => +at(c, "text:level") <= level).pop();
      if (!lv) return null;
      const lp = kid(lv, "style:list-level-properties") || { a: {}, c: [] }, la = kid(lp, "style:list-level-label-alignment"), tp = kid(lv, "style:text-properties");
      const info = { level };
      if (la) { info.marL = len(at(la, "fo:margin-left", "0cm")); info.indent = len(at(la, "fo:text-indent", "0cm")); }
      else { const sb = len(at(lp, "text:space-before", "0cm")), mw = len(at(lp, "text:min-label-width", "0cm")); info.marL = sb + mw; info.indent = -mw; }
      if (tp) {
        const sz = at(tp, "fo:font-size"); if (sz) { if (/%$/.test(sz)) info.szPct = parseFloat(sz); else info.szPts = pts(len(sz)); }
        if (at(tp, "style:use-window-font-color") !== "true" && hex(at(tp, "fo:color"))) info.color = hex(at(tp, "fo:color"));
        info.font = fam(at(tp, "fo:font-family")) || ST.font(at(tp, "style:font-name"));
      }
      if (lv.n === "text:list-level-style-bullet") {
        let ch = at(lv, "text:bullet-char", "");
        if (!ch) return { none: true, marL: info.marL, indent: info.indent };
        const cp = ch.codePointAt(0);
        if (/OpenSymbol|StarSymbol/i.test(info.font || "") || !info.font) { if (cp >= 0xe000 && cp <= 0xf8ff) ch = "•"; info.font = "Arial"; }
        const rs = pct(at(lv, "text:bullet-relative-size")); if (rs && !info.szPct) info.szPct = rs;
        info.char = ch;
      } else if (lv.n === "text:list-level-style-number") {
        const f = at(lv, "style:num-format", ""), pre = at(lv, "style:num-prefix", ""), suf = at(lv, "style:num-suffix", "");
        if (!f) { if (pre || suf) info.char = (pre + suf).trim() || "•"; else return { none: true, marL: info.marL, indent: info.indent }; }
        else {
          const base = { 1: "arabic", a: "alphaLc", A: "alphaUc", i: "romanLc", I: "romanUc" }[f] || "arabic";
          let tail = pre.includes("(") && suf.includes(")") ? "ParenBoth" : suf.includes(")") ? "ParenR" : suf.includes(".") ? "Period" : base === "arabic" ? "Plain" : "Period";
          if (/^(ea1|circle|hebrew|thai)/.test(f)) tail = "Period";
          info.auto = base + tail; info.start = startOverride || +at(lv, "text:start-value", 1);
          if (/[가-힣]/.test(f)) { info.auto = "arabicPeriod"; W("한글 번호 형식은 숫자 번호로 바꿈"); }
        }
        info.font = info.font && /OpenSymbol|StarSymbol/i.test(info.font) ? null : info.font;
      } else if (lv.n === "text:list-level-style-image") { info.char = "•"; W("그림 글머리표는 • 로 바꿈"); }
      return info;
    }
    function pPr(tag, pp, bu, lvl, rtl, defR) {
      const a = [];
      if (lvl) a.push(`lvl="${clamp(lvl, 0, 8)}"`);
      let marL = pp["fo:margin-left"] != null ? len(pp["fo:margin-left"]) : null, indent = pp["fo:text-indent"] != null ? len(pp["fo:text-indent"]) : null;
      if (bu && !bu.none) {
        if (marL == null || (marL === 0 && (indent == null || indent === 0))) { marL = (marL || 0) + bu.marL; indent = bu.indent; }
        else if (indent == null) indent = bu.indent;
      }
      a.push(`marL="${R(clamp(marL || 0, 0, 51206400))}"`, `indent="${R(clamp(indent || 0, -51206400, 51206400))}"`);
      const al = { start: "l", left: "l", center: "ctr", end: "r", right: "r", justify: "just" }[pp["fo:text-align"]]; if (al) a.push(`algn="${al}"`);
      if (rtl || /^rl/.test(pp["style:writing-mode"] || "")) a.push('rtl="1"');
      let k = "";
      const lh = pp["fo:line-height"];
      if (lh && lh !== "normal") k += /%/.test(lh) ? `<a:lnSpc><a:spcPct val="${R(parseFloat(lh) * 1000)}"/></a:lnSpc>` : `<a:lnSpc><a:spcPts val="${R(pts(len(lh)) * 100)}"/></a:lnSpc>`;
      else if (pp["style:line-height-at-least"]) k += `<a:lnSpc><a:spcPts val="${R(pts(len(pp["style:line-height-at-least"])) * 100)}"/></a:lnSpc>`;
      if (pp["fo:margin-top"]) k += /%/.test(pp["fo:margin-top"]) ? "" : `<a:spcBef><a:spcPts val="${R(clamp(pts(len(pp["fo:margin-top"])) * 100, 0, 158400))}"/></a:spcBef>`;
      if (pp["fo:margin-bottom"]) k += /%/.test(pp["fo:margin-bottom"]) ? "" : `<a:spcAft><a:spcPts val="${R(clamp(pts(len(pp["fo:margin-bottom"])) * 100, 0, 158400))}"/></a:spcAft>`;
      if (bu && !bu.none) {
        if (bu.color) k += `<a:buClr>${clr(bu.color)}</a:buClr>`;
        if (bu.szPct) k += `<a:buSzPct val="${R(clamp(bu.szPct, 25, 400) * 1000)}"/>`; else if (bu.szPts) k += `<a:buSzPts val="${R(clamp(bu.szPts, 1, 4000) * 100)}"/>`;
        if (bu.font) k += `<a:buFont typeface="${X(bu.font)}"/>`;
        k += bu.auto ? `<a:buAutoNum type="${bu.auto}"${bu.start && bu.start !== 1 ? ` startAt="${clamp(bu.start, 1, 32767)}"` : ""}/>` : `<a:buChar char="${X(bu.char)}"/>`;
      } else k += "<a:buNone/>";
      if (pp.__tabs) { const t = kids(pp.__tabs, "style:tab-stop"); if (t.length) k += `<a:tabLst>${t.slice(0, 32).map((s) => `<a:tab pos="${R(clamp(len(at(s, "style:position", "0cm")), 0, 51206400))}" algn="${{ center: "ctr", right: "r", char: "dec" }[at(s, "style:type")] || "l"}"/>`).join("")}</a:tabLst>`; }
      if (defR) k += defR;
      return `<${tag} ${a.join(" ")}${k ? `>${k}</${tag}>` : "/>"}`;
    }
    // 글 묶음(text:p · text:list …) → a:p 목록
    // tx: { scope, base(lvl) → 스타일 요소 목록(글자/문단 바탕), listBase: 목록 스타일 요소, part(Part), field 값 }
    function paragraphs(container, tx) {
      const res = [];
      const visit = (node, depth, listStyle, inList, header, startVal) => {
        for (const c of els(node)) {
          if (c.n === "text:p" || c.n === "text:h") res.push(para(c, inList && !header ? depth : 0, listStyle, inList && !header, startVal, inList ? depth : 0));
          else if (c.n === "text:list") {
            const ls = (at(c, "text:style-name") && ST.list(at(c, "text:style-name"), tx.scope)) || listStyle;
            for (const it of els(c)) {
              if (it.n === "text:list-item" || it.n === "text:list-header") visit(it, depth + 1, ls, true, it.n === "text:list-header", it.n === "text:list-item" && at(it, "text:start-value") ? +at(it, "text:start-value") : null);
            }
          } else if (c.n === "text:section" || c.n === "draw:a") visit(c, depth, listStyle, inList, header, startVal);
        }
      };
      visit(container, 0, null, false, false, null);
      return res;

      function para(p, level, listStyle, bulleted, startVal, depth) {
        const lvl = Math.max(1, depth || 1);
        const baseList = tx.base(lvl);
        const pStyleChain = at(p, "text:style-name") ? ST.chain("paragraph", at(p, "text:style-name"), tx.scope).filter((s) => s.n !== "style:default-style") : [];
        const textStyleChain = tx.textStyle ? ST.chain("paragraph", tx.textStyle, tx.scope).filter((s) => s.n !== "style:default-style") : [];
        const chain = baseList.concat(textStyleChain, pStyleChain);
        const pp = props(chain, "paragraph"), tbase = props(chain, "text");
        let bu = null;
        if (bulleted) {
          let ls = listStyle;
          if (!ls) { const pl = props(pStyleChain, "paragraph").__listName; ls = pl && ST.list(pl, tx.scope); }
          if (!ls) ls = tx.listStyle(lvl);
          bu = bulletOf(ls, level || 1, startVal) || { char: "•", marL: 0, indent: 0 };
        }
        // 줄 단위 run 모으기
        const runs = []; let lastSpace = true;
        const pushText = (s, tp, link) => {
          if (!s) return;
          let t = s.replace(/[\t\n\r ]+/g, " ");
          if (lastSpace && t[0] === " ") t = t.slice(1);
          if (!t) return;
          lastSpace = t[t.length - 1] === " ";
          runs.push({ t, tp, link });
        };
        const walkRun = (node, chainT, link) => {
          for (const c of node.c) {
            if (typeof c === "string") { pushText(c, chainT, link); continue; }
            switch (c.n) {
              case "text:span": walkRun(c, at(c, "text:style-name") ? chainT.concat(ST.chain("text", at(c, "text:style-name"), tx.scope).filter((s) => s.n !== "style:default-style")) : chainT, link); break;
              case "text:a": walkRun(c, at(c, "text:style-name") ? chainT.concat(ST.chain("text", at(c, "text:style-name"), tx.scope).filter((s) => s.n !== "style:default-style")) : chainT, at(c, "xlink:href")); break;
              case "text:s": runs.push({ t: " ".repeat(Math.max(1, +at(c, "text:c", 1))), tp: chainT, link }); lastSpace = true; break;
              case "text:tab": runs.push({ t: "\t", tp: chainT, link }); lastSpace = true; break;
              case "text:line-break": runs.push({ br: true, tp: chainT }); lastSpace = true; break;
              case "text:page-number": runs.push({ fld: "slidenum", t: String(tx.pageNo || textOf(c) || "1"), tp: chainT }); lastSpace = false; break;
              case "text:date": case "text:time": runs.push({ fld: c.n === "text:date" ? "datetime1" : "datetime10", t: textOf(c) || "", tp: chainT }); lastSpace = false; break;
              case "presentation:date-time": runs.push({ fld: "datetime1", t: tx.dateText || "", tp: chainT }); break;
              case "presentation:footer": if (tx.footerText) pushText(tx.footerText, chainT, link); break;
              case "presentation:header": break;
              case "text:note": case "office:annotation": case "office:annotation-end": case "text:bookmark": case "text:bookmark-start": case "text:bookmark-end": case "text:soft-page-break": break;
              default: walkRun(c, chainT, link);
            }
          }
        };
        walkRun(p, [], null);
        // 문단 끝 공백 버리기
        for (let i = runs.length - 1; i >= 0; i--) { const r = runs[i]; if (r.br || r.fld) break; if (r.t === "\t" || /^ +$/.test(r.t) && r.t.length > 1) break; const t = r.t.replace(/ +$/, ""); if (t) { r.t = t; break; } runs.splice(i, 1); }
        let x = "";
        const allTxt = runs.map((r) => r.t || "").join("");
        for (const r of runs) {
          const tp = r.tp.length ? props(chain.concat(r.tp), "text") : tbase;
          if (r.br) { x += `<a:br>${rPr("a:rPr", tp, allTxt)}</a:br>`; continue; }
          let link = "";
          if (r.link) {
            const h = r.link;
            if (/^#/.test(h)) { const nm = decodeURIComponent(h.slice(1)).replace(/^page/, "page"); const idx = pageIndexByName.has(nm) ? pageIndexByName.get(nm) : null; if (idx != null && tx.part) link = `<a:hlinkClick r:id="${tx.part.rel(RT("slide"), `../slides/slide${idx + 1}.xml`)}" action="ppaction://hlinksldjump"/>`; }
            else if (tx.part && /^[a-z][\w+.-]*:/i.test(h)) link = `<a:hlinkClick r:id="${tx.part.rel(RT("hyperlink"), h, true)}"/>`;
          }
          if (r.fld) x += `<a:fld id="${uuid(++tx.fldN.n)}" type="${r.fld}">${rPr("a:rPr", tp, r.t)}<a:t>${X(r.t)}</a:t></a:fld>`;
          else if (asianDiffers(tp) && CJK.test(r.t)) { for (const sg of splitScript(r.t)) x += `<a:r>${rPr("a:rPr", sg.asian ? asianOf(tp) : tp, sg.t, link)}<a:t>${X(sg.t)}</a:t></a:r>`; }
          else x += `<a:r>${rPr("a:rPr", tp, r.t, link)}<a:t>${X(r.t)}</a:t></a:r>`;
        }
        const end = rPr("a:endParaRPr", tbase, allTxt);
        return `<a:p>${pPr("a:pPr", pp, bu, bulleted ? Math.max(0, (level || 1) - 1) : 0)}${x}${end}</a:p>`;
      }
    }
    function bodyPrXml(gp, extraRect, isTextFrame) {
      const a = [];
      a.push(`wrap="${gp["fo:wrap-option"] === "no-wrap" ? "none" : "square"}"`);
      const padAll = gp["fo:padding"];
      const ins = (k, d) => R(clamp(len(gp["fo:padding-" + k] || padAll, d), 0, 51206400));
      a.push(`lIns="${ins("left", isTextFrame ? 90000 : 90000)}" tIns="${ins("top", 45000)}" rIns="${ins("right", 90000)}" bIns="${ins("bottom", 45000)}"`);
      const va = { top: "t", middle: "ctr", bottom: "b", justify: "t" }[gp["draw:textarea-vertical-align"]] || "t";
      a.push(`anchor="${va}"`);
      if (gp["draw:textarea-horizontal-align"] === "center" && gp["fo:wrap-option"] === "no-wrap") a.push('anchorCtr="1"');
      const wm = gp["style:writing-mode"]; if (wm === "tb-rl" || wm === "tb") a.push('vert="eaVert"'); else if (wm === "tb-lr") a.push('vert="vert270"');
      const cols = gp.__cols; if (cols > 1) a.push(`numCol="${clamp(cols, 1, 16)}"`);
      a.push('rtlCol="0"');
      let fit = "";
      if (gp["style:shrink-to-fit"] === "true" || /^(true|shrink-to-fit|all|autofit)$/.test(gp["draw:fit-to-size"] || "")) fit = "<a:normAutofit/>";
      else if (gp["draw:auto-grow-height"] === "true") fit = "<a:spAutoFit/>";
      else fit = "<a:noAutofit/>";
      return `<a:bodyPr ${a.join(" ")}>${fit}</a:bodyPr>`;
    }
    function fillXml(gp, opts = {}) {
      let f = gp["draw:fill"];
      if (f == null) f = opts.defNone ? "none" : "solid";
      const op = pct(gp["draw:opacity"]); let alpha = op != null ? op * 1000 : null;
      if (gp["draw:opacity-name"] && ST.named.opacity.has(gp["draw:opacity-name"])) { const o = ST.named.opacity.get(gp["draw:opacity-name"]); const s = pct(at(o, "draw:start")) ?? 100, e = pct(at(o, "draw:end")) ?? 100; alpha = (s + e) / 2 * 1000; W("투명도 그라데이션은 고른 투명도로 바꿈"); }
      if (gp["draw:transparency"]) alpha = (100 - (pct(gp["draw:transparency"]) || 0)) * 1000;
      if (f === "none") return "<a:noFill/>";
      if (f === "solid") return `<a:solidFill>${clr(hex(gp["draw:fill-color"]) || "729FCF", alpha)}</a:solidFill>`;
      if (f === "gradient") { const g = ST.named.gradient.get(gp["draw:fill-gradient-name"]); return g ? gradXml(g, alpha) : `<a:solidFill>${clr(hex(gp["draw:fill-color"]) || "729FCF", alpha)}</a:solidFill>`; }
      if (f === "hatch") { const h = ST.named.hatch.get(gp["draw:fill-hatch-name"]); return h ? hatchXml(h, gp["draw:fill-hatch-solid"] === "true" ? hex(gp["draw:fill-color"]) || "FFFFFF" : null) : "<a:noFill/>"; }
      if (f === "bitmap") return opts.bitmap ? opts.bitmap(gp, alpha) : "<a:noFill/>";
      return "<a:noFill/>";
    }
    async function bitmapFill(gp, alpha, wrap = "a") {
      const im = ST.named.image.get(gp["draw:fill-image-name"]);
      const bytes = im && (await getBin(at(im, "xlink:href"), im));
      const m = bytes && (await addMedia(bytes, im ? "fill:" + at(im, "draw:name") : null));
      if (!m) { W("그림 채우기를 못 옮김"); return "<a:noFill/>"; }
      return { media: m, xml: (rid) => {
        const rep = gp["style:repeat"] || "repeat";
        const tile = rep === "repeat" ? (() => { const iw = len(gp["draw:fill-image-width"]), ih = len(gp["draw:fill-image-height"]); const n = m.nat; const sx = iw && n ? R(iw / n.w * 100000) : 100000, sy = ih && n ? R(ih / n.h * 100000) : 100000; return `<a:tile tx="0" ty="0" sx="${clamp(sx, 1000, 10000000)}" sy="${clamp(sy, 1000, 10000000)}" flip="none" algn="tl"/>`; })() : `<a:stretch><a:fillRect/></a:stretch>`;
        return `<${wrap}:blipFill dpi="0" rotWithShape="1"><a:blip r:embed="${rid}">${alpha != null && alpha < 100000 ? `<a:alphaModFix amt="${R(alpha)}"/>` : ""}</a:blip>${tile}</${wrap}:blipFill>`;
      } };
    }
    function lineXml(gp, opts = {}) {
      const s = gp["draw:stroke"] || (opts.defNone ? "none" : "solid");
      if (s === "none") return "<a:ln><a:noFill/></a:ln>";
      const wE = len(gp["svg:stroke-width"], 0), w = wE > 0 ? R(clamp(wE, 0, 20116800)) : 0;
      const op = pct(gp["svg:stroke-opacity"]);
      const a = [`w="${w}"`];
      const cap = { round: "rnd", square: "sq", butt: "flat" }[gp["svg:stroke-linecap"]]; if (cap) a.push(`cap="${cap}"`);
      let k = `<a:solidFill>${clr(hex(gp["svg:stroke-color"]) || "3465A4", op != null ? op * 1000 : null)}</a:solidFill>`;
      if (s === "dash") {
        const d = ST.named.dash.get(gp["draw:stroke-dash"]); let prst = "dash";
        if (d) {
          const lw = Math.max(wE, 12700), rel = (v) => (/%/.test(v || "") ? parseFloat(v) / 100 * lw : len(v, lw));
          const d1 = +at(d, "draw:dots1", 0), d2 = +at(d, "draw:dots2", 0), l1 = rel(at(d, "draw:dots1-length")), gap = rel(at(d, "draw:distance"));
          const r1 = l1 / lw;
          if (d1 && d2) prst = d1 + d2 >= 3 ? "sysDashDotDot" : r1 > 6 ? "lgDashDot" : "dashDot";
          else prst = r1 <= 1.5 ? (gap / lw <= 1.5 ? "sysDot" : "dot") : r1 <= 4.5 ? (gap / lw <= 2 ? "sysDash" : "dash") : "lgDash";
          if (at(d, "draw:style") === "round") a.push('cap="rnd"');
        }
        k += `<a:prstDash val="${prst}"/>`;
      }
      const lj = gp["draw:stroke-linejoin"]; if (lj === "round") k += "<a:round/>"; else if (lj === "bevel") k += "<a:bevel/>"; else if (lj === "miter") k += '<a:miter lim="800000"/>';
      const end = (which, tag) => {
        const nm = gp[`draw:marker-${which}`]; if (!nm) return "";
        const el = ST.named.marker.get(nm), mw = len(gp[`draw:marker-${which}-width`], 0), ratio = mw / Math.max(wE, 9525);
        const sz = ratio <= 2.5 ? "sm" : ratio <= 5 ? "med" : "lg";
        return `<a:${tag} type="${MARK(nm, el)}" w="${sz}" len="${sz}"/>`;
      };
      k += end("start", "headEnd") + end("end", "tailEnd");
      return `<a:ln ${a.join(" ")}>${k}</a:ln>`;
    }
    function shadowXml(gp) {
      if (gp["draw:shadow"] !== "visible") return "";
      const dx = len(gp["draw:shadow-offset-x"], 0), dy = len(gp["draw:shadow-offset-y"], 0), dist = Math.hypot(dx, dy), dir = ((Math.atan2(dy, dx) * 180 / Math.PI) + 360) % 360;
      const op = pct(gp["draw:shadow-opacity"]), blur = len(gp["loext:shadow-blur"], 0);
      return `<a:effectLst><a:outerShdw blurRad="${R(blur)}" dist="${R(dist)}" dir="${R(dir * 60000)}" algn="tl" rotWithShape="0">${clr(hex(gp["draw:shadow-color"]) || "808080", op != null ? op * 1000 : null)}</a:outerShdw></a:effectLst>`;
    }

    // ───────── 위치 ─────────
    function parseTransform(s) {
      // 왼쪽 → 오른쪽 차례로 적용. rotate(+a) 는 화면에서 반시계.
      let M = [1, 0, 0, 1, 0, 0];   // x' = a x + c y + e, y' = b x + d y + f
      const mul = (N) => { const [a, b, c, d, e, f] = M, [A, B, C, D, E, F] = N; M = [A * a + C * b, B * a + D * b, A * c + C * d, B * c + D * d, A * e + C * f + E, B * e + D * f + F]; };
      const re = /(\w+)\s*\(([^)]*)\)/g; let m;
      while ((m = re.exec(s || ""))) {
        const args = m[2].trim().split(/[\s,]+/);
        if (m[1] === "rotate") { const t = parseFloat(args[0]) || 0, c = Math.cos(t), si = Math.sin(t); mul([c, -si, si, c, 0, 0]); }
        else if (m[1] === "translate") mul([1, 0, 0, 1, len(args[0], 0), len(args[1] || "0", 0)]);
        else if (m[1] === "scale") { const sx = parseFloat(args[0]) || 1, sy = args[1] != null ? parseFloat(args[1]) : sx; mul([sx, 0, 0, sy, 0, 0]); }
        else if (m[1] === "skewX") { mul([1, 0, Math.tan(parseFloat(args[0]) || 0), 1, 0, 0]); W("기울이기 변형은 무시"); }
        else if (m[1] === "skewY") { mul([1, Math.tan(parseFloat(args[0]) || 0), 0, 1, 0, 0]); W("기울이기 변형은 무시"); }
        else if (m[1] === "matrix") { const v = args.map((q, i) => (i >= 4 ? len(q, 0) : parseFloat(q))); mul(v); }
      }
      return M;
    }
    function boxOf(e) {
      let w = len(at(e, "svg:width"), 0), h = len(at(e, "svg:height"), 0), x = len(at(e, "svg:x"), 0), y = len(at(e, "svg:y"), 0), rot = 0, flipV = false;
      const tf = at(e, "draw:transform");
      if (tf) {
        const M = parseTransform(tf), ap = (px, py) => [M[0] * px + M[2] * py + M[4], M[1] * px + M[3] * py + M[5]];
        const c = ap(x + w / 2, y + h / 2), sx = Math.hypot(M[0], M[1]), sy = Math.hypot(M[2], M[3]), det = M[0] * M[3] - M[1] * M[2];
        w *= sx; h *= sy; rot = Math.atan2(M[1], M[0]) * 180 / Math.PI; if (det < 0) { flipV = true; rot += 180; }
        x = c[0] - w / 2; y = c[1] - h / 2;
      }
      rot = ((rot % 360) + 360) % 360; if (Math.abs(rot - 360) < 1e-3 || Math.abs(rot) < 1e-3) rot = 0;
      return { x, y, w: Math.max(0, w), h: Math.max(0, h), rot, flipH: false, flipV };
    }
    const xfrmXml = (b, tag = "a:xfrm", grp) => `<${tag}${b.rot ? ` rot="${R(b.rot * 60000) % 21600000}"` : ""}${b.flipH ? ' flipH="1"' : ""}${b.flipV ? ' flipV="1"' : ""}><a:off x="${R(b.x)}" y="${R(b.y)}"/><a:ext cx="${R(b.w)}" cy="${R(b.h)}"/>${grp ? `<a:chOff x="${R(b.x)}" y="${R(b.y)}"/><a:chExt cx="${R(b.w)}" cy="${R(b.h)}"/>` : ""}</${tag}>`;

    // ───────── 도형 → p:* ─────────
    // ctx: { part, scope, master(이름), ids:{n}, pageNo, footerText, dateText, fldN, isMaster, layoutPh }
    const PH = { title: "title", outline: "body", subtitle: "subTitle", text: "body", notes: "body" };
    async function shapeList(list, ctx) { let s = ""; for (const e of list) s += await shape(e, ctx); return s; }
    function graphicChain(e, ctx) {
      const pres = at(e, "presentation:style-name"), gr = at(e, "draw:style-name");
      return pres ? ST.chain("presentation", pres, ctx.scope) : ST.chain("graphic", gr, ctx.scope);
    }
    function txCtx(e, ctx, chain, cls) {
      const presName = at(e, "presentation:style-name"), mname = ctx.master;
      const own = presName ? ST.get("presentation", presName, ctx.scope) : null;
      const base = (lvl) => {
        if ((cls === "outline") && lvl > 1 && mname) {
          const lc = ST.chain("presentation", `${mname}-outline${Math.min(lvl, 9)}`, ctx.scope);
          if (lc.length > 1) return lc.concat(own && /^(pr|Mpr)?\d|^pr/.test(presName) && !/-outline\d$/.test(presName) ? [own] : []);
        }
        return chain;
      };
      const gpAll = props(chain, "graphic");
      const listStyle = () => gpAll.__list || (gpAll.__listName && ST.list(gpAll.__listName, ctx.scope)) || (cls === "outline" && mname ? props(ST.chain("presentation", `${mname}-outline1`, ctx.scope), "graphic").__list : null);
      return { scope: ctx.scope, base, listStyle, textStyle: at(e, "draw:text-style-name"), part: ctx.part, pageNo: ctx.pageNo, footerText: ctx.footerText, dateText: ctx.dateText, fldN: ctx.fldN };
    }
    const nvName = (e, def) => X(at(e, "draw:name") || def);
    function descr(e) { const t = kid(e, "svg:title"), d = kid(e, "svg:desc"); const s = [t && textOf(t), d && textOf(d)].filter(Boolean).join(" — "); return s ? ` descr="${X(s)}"` : ""; }
    async function spXml(e, ctx, b, geomXml, { textNode, cls, isTextFrame, phType, phIdx, noFill, noFillForce } = {}) {
      const chain = graphicChain(e, ctx), gp = props(chain, "graphic");
      const cols = kid(kid(chain[chain.length - 1], "style:graphic-properties"), "style:columns"); if (cols) gp.__cols = +at(cols, "fo:column-count", 1);
      const id = ++ctx.ids.n;
      let fill;
      const isPh = !!phType;
      if (noFill || noFillForce) fill = "<a:noFill/>";
      else if ((gp["draw:fill"] || (isTextFrame || isPh ? "none" : "solid")) === "bitmap") { const bf = await bitmapFill(gp, pct(gp["draw:opacity"]) != null ? pct(gp["draw:opacity"]) * 1000 : null); fill = typeof bf === "string" ? bf : bf.xml(ctx.part.rel(RT("image"), "../media/" + bf.media.path.split("/").pop())); }
      else fill = fillXml(gp, { defNone: isTextFrame || isPh });
      const ln = noFill && !noFillForce ? "<a:ln><a:noFill/></a:ln>" : lineXml(gp, { defNone: isTextFrame || isPh });
      const nvPr = isPh ? `<p:nvPr><p:ph${phType === "body" && phIdx ? "" : ` type="${phType}"`}${phIdx ? ` idx="${phIdx}"` : ""}${phType === "sldNum" || phType === "ftr" || phType === "dt" ? ' sz="quarter"' : ""}/></p:nvPr>` : "<p:nvPr/>";
      const tx = txCtx(e, ctx, chain, cls);
      let paras = textNode ? paragraphs(textNode, tx) : [];
      if (!paras.length) paras = [`<a:p>${pPr("a:pPr", props(chain, "paragraph"), null, 0)}${rPr("a:endParaRPr", props(chain, "text"), "")}</a:p>`];
      const txBody = `<p:txBody>${bodyPrXml(gp, null, isTextFrame)}<a:lstStyle/>${paras.join("")}</p:txBody>`;
      return `<p:sp><p:nvSpPr><p:cNvPr id="${id}" name="${nvName(e, (isPh ? "자리표시자 " : "도형 ") + id)}"${descr(e)}/><p:cNvSpPr${isTextFrame && !isPh ? ' txBox="1"' : ""}>${isPh ? '<a:spLocks noGrp="1"/>' : ""}</p:cNvSpPr>${nvPr}</p:nvSpPr><p:spPr>${xfrmXml(b)}${geomXml}${fill}${ln}${shadowXml(gp)}</p:spPr>${txBody}</p:sp>`;
    }
    const prstXml = (prst, av) => `<a:prstGeom prst="${prst}">${avXml(av)}</a:prstGeom>`;
    async function shape(e, ctx) {
      switch (e.n) {
        case "draw:frame": return frame(e, ctx);
        case "draw:custom-shape": return customShape(e, ctx);
        case "draw:rect": { const b = boxOf(e), r = len(at(e, "draw:corner-radius"), 0); return spXml(e, ctx, b, r > 0 ? prstXml("roundRect", { adj: clamp(r / Math.max(1, Math.min(b.w, b.h)) * 100000, 0, 50000) }) : prstXml("rect"), { textNode: e }); }
        case "draw:ellipse": case "draw:circle": {
          const b = boxOf(e), kind = at(e, "draw:kind", "full");
          if (kind === "full") return spXml(e, ctx, b, prstXml("ellipse"), { textNode: e });
          const s = parseFloat(at(e, "draw:start-angle", "0")), en = parseFloat(at(e, "draw:end-angle", "360"));
          const st = ((-en % 360) + 360) % 360, sw = ((((-s) - (-en)) % 360) + 360) % 360;   // ODF 반시계 → OOXML 시계
          const av = { adj1: st * 60000, adj2: (st + sw) % 360 * 60000 };
          return spXml(e, ctx, b, prstXml(kind === "section" ? "pie" : kind === "cut" ? "chord" : "arc", av), { textNode: e });
        }
        case "draw:line": return line(e, ctx);
        case "draw:connector": return connector(e, ctx);
        case "draw:polyline": case "draw:polygon": case "draw:path": return poly(e, ctx);
        case "draw:caption": { W("설명선(draw:caption)은 사각형으로 바꿈"); return spXml(e, ctx, boxOf(e), prstXml("rect"), { textNode: e }); }
        case "draw:g": return group(e, ctx);
        case "draw:a": return shapeList(els(e), ctx);
        case "draw:measure": W("치수선은 옮기지 않음"); return "";
        case "dr3d:scene": W("3D 개체는 옮기지 않음"); return "";
        case "draw:control": W("양식 컨트롤은 옮기지 않음"); return "";
        case "draw:page-thumbnail": return "";
        default: return "";
      }
    }
    async function group(e, ctx) {
      const inner = await shapeList(els(e), ctx); if (!inner) return "";
      // 묶음 범위 = 자식들의 범위(회전 무시한 상자)
      const boxes = []; const rec = (g) => { for (const c of els(g)) { if (c.n === "draw:g" || c.n === "draw:a") rec(c); else if (c.n === "draw:line" || c.n === "draw:connector") { const x1 = len(at(c, "svg:x1"), 0), x2 = len(at(c, "svg:x2"), 0), y1 = len(at(c, "svg:y1"), 0), y2 = len(at(c, "svg:y2"), 0); boxes.push({ x: Math.min(x1, x2), y: Math.min(y1, y2), w: Math.abs(x2 - x1), h: Math.abs(y2 - y1) }); } else if (at(c, "svg:width") || at(c, "draw:transform")) boxes.push(boxOf(c)); } };
      rec(e);
      const b = boxes.length ? (() => { const l = Math.min(...boxes.map((q) => q.x)), t = Math.min(...boxes.map((q) => q.y)), r = Math.max(...boxes.map((q) => q.x + q.w)), bb = Math.max(...boxes.map((q) => q.y + q.h)); return { x: l, y: t, w: r - l, h: bb - t }; })() : { x: 0, y: 0, w: 0, h: 0 };
      const id = ++ctx.ids.n;
      return `<p:grpSp><p:nvGrpSpPr><p:cNvPr id="${id}" name="${nvName(e, "묶음 " + id)}"/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr>${xfrmXml(b, "a:xfrm", true)}</p:grpSpPr>${inner}</p:grpSp>`;
    }
    async function customShape(e, ctx) {
      const b = boxOf(e), eg = kid(e, "draw:enhanced-geometry");
      let geom = prstXml("rect"), textRectNote = null;
      if (eg) {
        const ty = at(eg, "draw:type", "non-primitive");
        if (at(eg, "draw:mirror-horizontal") === "true") b.flipH = !b.flipH;
        if (at(eg, "draw:mirror-vertical") === "true") b.flipV = !b.flipV;
        const mods = (at(eg, "draw:modifiers", "")).trim().split(/\s+/).filter(Boolean).map(Number);
        let pr = null;
        if (/^ooxml-/.test(ty)) {
          const prst = ty.slice(6);
          if (PRST_OK.has(prst)) { const names = ADJ_NAMES[prst] || (mods.length === 1 ? ["adj"] : mods.map((_, i) => "adj" + (i + 1))); const av = {}; mods.forEach((v, i) => { if (names[i]) av[names[i]] = v; }); pr = { prst, av }; }
        } else if (NATIVE[ty]) {
          const n = NATIVE[ty]; pr = typeof n === "string" ? (mods.length && !["star5", "heart", "pentagon"].includes(ty) ? null : { prst: n, av: {} }) : n(mods, b.w || 1, b.h || 1);
        }
        if (pr) geom = prstXml(pr.prst, pr.av);
        else {
          const eng = geoEngine(eg, b.w, b.h);
          const pathStr = at(eg, "drawooo:enhanced-path") || at(eg, "draw:enhanced-path");
          if (pathStr) geom = custGeomXml(eng.paths(pathStr), b.w, b.h, eng.textRect());
          else if (NOPATH[ty]) geom = prstXml(NOPATH[ty]);
          else { W(`모양 「${ty}」의 경로가 없어 사각형으로 바꿈`); }
          textRectNote = ty;
        }
      }
      return spXml(e, ctx, b, geom, { textNode: e });
    }
    async function line(e, ctx) {
      const x1 = len(at(e, "svg:x1"), 0), y1 = len(at(e, "svg:y1"), 0), x2 = len(at(e, "svg:x2"), 0), y2 = len(at(e, "svg:y2"), 0);
      let b = { x: Math.min(x1, x2), y: Math.min(y1, y2), w: Math.abs(x2 - x1), h: Math.abs(y2 - y1), rot: 0, flipH: x2 < x1, flipV: y2 < y1 };
      if (at(e, "draw:transform")) { const M = parseTransform(at(e, "draw:transform")), ap = (px, py) => [M[0] * px + M[2] * py + M[4], M[1] * px + M[3] * py + M[5]]; const p = ap(x1, y1), q = ap(x2, y2); b = { x: Math.min(p[0], q[0]), y: Math.min(p[1], q[1]), w: Math.abs(q[0] - p[0]), h: Math.abs(q[1] - p[1]), rot: 0, flipH: q[0] < p[0], flipV: q[1] < p[1] }; }
      return cxnXml(e, ctx, b, prstXml("line"));
    }
    async function cxnXml(e, ctx, b, geom, conn) {
      const chain = graphicChain(e, ctx), gp = props(chain, "graphic"), id = ++ctx.ids.n;
      const txt = els(e).some((c) => (c.n === "text:p" && textOf(c).trim()) || c.n === "text:list");
      if (txt) W("선에 붙은 글은 옮기지 않음");
      return `<p:cxnSp><p:nvCxnSpPr><p:cNvPr id="${id}" name="${nvName(e, "선 " + id)}"/><p:cNvCxnSpPr>${conn || ""}</p:cNvCxnSpPr><p:nvPr/></p:nvCxnSpPr><p:spPr>${xfrmXml(b)}${geom}<a:noFill/>${lineXml(gp)}${shadowXml(gp)}</p:spPr></p:cxnSp>`;
    }
    async function connector(e, ctx) {
      const x1 = len(at(e, "svg:x1"), 0), y1 = len(at(e, "svg:y1"), 0), x2 = len(at(e, "svg:x2"), 0), y2 = len(at(e, "svg:y2"), 0), ty = at(e, "draw:type", "standard");
      let points = null;
      const d = at(e, "svg:d");
      if (d && ty !== "curve") {   // LibreOffice 는 연결선 경로를 쪽 절대 좌표(1/100 mm)로 쓴다
        const subs = svgPath(d, (px, py) => [px * 360, py * 360]); const p = []; for (const s of subs) for (const c of s.cmds) if (c[0] === "M" || c[0] === "L") p.push([c[1], c[2]]);
        if (p.length >= 3) points = p;
      }
      if (!points && ty === "standard") {
        const dir = (g) => (g == null ? null : [1, 3].includes(+g % 4) ? "h" : "v");
        const sd = dir(at(e, "draw:start-glue-point")) || "h", ed = dir(at(e, "draw:end-glue-point")) || "h";
        if (Math.abs(x1 - x2) < 1 || Math.abs(y1 - y2) < 1) points = [[x1, y1], [x2, y2]];
        else if (sd === "h" && ed === "v") points = [[x1, y1], [x2, y1], [x2, y2]];
        else if (sd === "v" && ed === "h") points = [[x1, y1], [x1, y2], [x2, y2]];
        else if (sd === "h") { const xm = (x1 + x2) / 2; points = [[x1, y1], [xm, y1], [xm, y2], [x2, y2]]; }
        else { const ym = (y1 + y2) / 2; points = [[x1, y1], [x1, ym], [x2, ym], [x2, y2]]; }
      }
      const conn = await connIds(e, ctx);
      if (ty === "curve") {
        const b = { x: Math.min(x1, x2), y: Math.min(y1, y2), w: Math.abs(x2 - x1), h: Math.abs(y2 - y1), rot: 0, flipH: x2 < x1, flipV: y2 < y1 };
        return cxnXml(e, ctx, b, prstXml("curvedConnector3"), conn);
      }
      if (!points || points.length <= 2) {
        const b = { x: Math.min(x1, x2), y: Math.min(y1, y2), w: Math.abs(x2 - x1), h: Math.abs(y2 - y1), rot: 0, flipH: x2 < x1, flipV: y2 < y1 };
        return cxnXml(e, ctx, b, prstXml("straightConnector1"), conn);
      }
      const l = Math.min(...points.map((p) => p[0])), t = Math.min(...points.map((p) => p[1])), r = Math.max(...points.map((p) => p[0])), bb = Math.max(...points.map((p) => p[1]));
      const b = { x: l, y: t, w: Math.max(1, r - l), h: Math.max(1, bb - t), rot: 0 };
      const sub = [{ cmds: points.map((p, i) => [i ? "L" : "M", p[0] - l, p[1] - t]), fill: false, stroke: true }];
      return cxnXml(e, ctx, b, custGeomXml(sub, b.w, b.h), conn);
    }
    async function connIds(e, ctx) {
      // ODF 기본 붙임점 0 위 · 1 오른쪽 · 2 아래 · 3 왼쪽 → OOXML 사각형 연결점 0 위 · 1 왼쪽 · 2 아래 · 3 오른쪽(사각형 꼴일 때만 잇는다)
      const s = at(e, "draw:start-shape"), en = at(e, "draw:end-shape"), m = ctx.idMap;
      if (!m) return "";
      const one = (k, g, tag) => { const t = k && m.get(k); if (!t || !t.rectish || g == null || +g > 3) return ""; return `<a:${tag} id="${t.id}" idx="${[0, 3, 2, 1][+g]}"/>`; };
      return one(s, at(e, "draw:start-glue-point"), "stCxn") + one(en, at(e, "draw:end-glue-point"), "endCxn");
    }
    async function poly(e, ctx) {
      const b = boxOf(e);
      const vb = (at(e, "svg:viewBox", `0 0 ${b.w / 360} ${b.h / 360}`)).trim().split(/[\s,]+/).map(Number);
      const [vx, vy, vw, vh] = vb.length === 4 ? vb : [0, 0, 1, 1];
      const map = (px, py) => [vw ? (px - vx) / vw * b.w : 0, vh ? (py - vy) / vh * b.h : 0];
      let subs;
      if (e.n === "draw:path") subs = svgPath(at(e, "svg:d", ""), map);
      else {
        const nums = (at(e, "draw:points") || at(e, "svg:points") || "").trim().split(/[\s,]+/).map(Number);
        const cmds = []; for (let i = 0; i + 1 < nums.length; i += 2) cmds.push([i ? "L" : "M", ...map(nums[i], nums[i + 1])]);
        if (e.n === "draw:polygon") cmds.push(["Z"]);
        subs = [{ cmds, fill: true, stroke: true }];
      }
      const closed = subs.some((s) => s.cmds.some((c) => c[0] === "Z"));
      if (e.n === "draw:polyline" || (e.n === "draw:path" && !closed)) subs.forEach((s) => (s.fill = false));
      const geom = custGeomXml(subs, b.w || 1, b.h || 1);
      // 열린 선도 p:sp 로 쓴다(p:cxnSp 이면 LibreOffice 가 연결선으로 다시 그린다)
      return spXml(e, ctx, b, geom, { textNode: e, noFillForce: e.n === "draw:polyline" || (e.n === "draw:path" && !closed) });
    }
    async function picXml(e, ctx, b, m, gp, name) {
      const id = ++ctx.ids.n, rid = ctx.part.rel(RT("image"), "../media/" + m.path.split("/").pop());
      let src = "";
      const clip = /rect\(([^)]*)\)/.exec(gp["fo:clip"] || "");
      if (clip && m.nat) {
        const [t, r, bt, l] = clip[1].split(/[\s,]+/).filter(Boolean).map((v) => (v === "auto" ? 0 : len(v, 0)));
        const P = (v, d) => R(clamp(v / d * 100000, -100000, 100000));
        if (t || r || bt || l) src = `<a:srcRect l="${P(l, m.nat.w)}" t="${P(t, m.nat.h)}" r="${P(r, m.nat.w)}" b="${P(bt, m.nat.h)}"/>`;
      } else if (clip && clip[1].split(/[\s,]+/).some((v) => len(v, 0) > 0)) W("본디 크기를 모르는 그림의 자르기는 무시");
      const mir = gp["style:mirror"] || ""; if (/horizontal/.test(mir)) b.flipH = !b.flipH; if (/vertical/.test(mir)) b.flipV = !b.flipV;
      const op = pct(gp["draw:image-opacity"]);
      const lum = pct(gp["draw:luminance"]), con = pct(gp["draw:contrast"]);
      let fx = ""; if (op != null && op < 100) fx += `<a:alphaModFix amt="${R(op * 1000)}"/>`;
      if (gp["draw:color-mode"] === "greyscale") fx += "<a:grayscl/>"; else if (gp["draw:color-mode"] === "mono") fx += '<a:biLevel thresh="50000"/>';
      if (lum || con) fx += `<a:lum bright="${R((lum || 0) * 1000)}" contrast="${R((con || 0) * 1000)}"/>`;
      const ln = (gp["draw:stroke"] && gp["draw:stroke"] !== "none") ? lineXml(gp) : "";
      return `<p:pic><p:nvPicPr><p:cNvPr id="${id}" name="${X(name || at(e, "draw:name") || "그림 " + id)}"${descr(e)}/><p:cNvPicPr><a:picLocks noChangeAspect="1"/></p:cNvPicPr><p:nvPr/></p:nvPicPr><p:blipFill><a:blip r:embed="${rid}">${fx}</a:blip>${src}<a:stretch><a:fillRect/></a:stretch></p:blipFill><p:spPr>${xfrmXml(b)}<a:prstGeom prst="rect"><a:avLst/></a:prstGeom>${ln}${shadowXml(gp)}</p:spPr></p:pic>`;
    }
    async function imageFrom(imgs) {
      // 여러 개면 SVG 보다 비트맵·메타파일을 먼저
      const cands = [];
      for (const im of imgs) { const bytes = await getBin(at(im, "xlink:href"), im); if (!bytes) continue; const t = sniff(bytes); if (t) cands.push({ im, bytes, t }); }
      const pick = cands.find((c) => c.t !== "svg" && c.t !== "svm") || cands.find((c) => c.t === "svg");
      if (!pick) return cands.length ? { bad: cands[0].t } : null;
      return await addMedia(pick.bytes, at(pick.im, "xlink:href") || null);
    }
    async function frame(e, ctx) {
      const b = boxOf(e), cls = at(e, "presentation:class"), isPhEmpty = at(e, "presentation:placeholder") === "true";
      const first = els(e).find((c) => /^(draw:(text-box|image|object|object-ole|plugin|applet|floating-frame)|table:table)$/.test(c.n));
      if (!first) return "";
      const chain = graphicChain(e, ctx), gp = props(chain, "graphic");
      if (first.n === "draw:text-box") {
        const mh = len(gp["fo:min-height"] || at(first, "fo:min-height"), 0); if (mh > b.h && !b.rot) b.h = mh;   // 글상자 최소 높이
        if (cls === "notes" || cls === "handout" || cls === "page") return "";
        if (["header", "footer", "date-time", "page-number"].includes(cls)) return ctx.isMaster ? footerPh(e, ctx, b, cls, first) : "";
        let phType = PH[cls] || null, phIdx = null;
        if (phType) {
          if (cls === "outline" || cls === "text") { ctx.bodyN = (ctx.bodyN || 0) + 1; phIdx = ctx.bodyN; if (cls === "text") phType = "body"; }
          if (cls === "subtitle") phIdx = 1;
          if (cls === "title" && ctx.hasSubtitle) phType = "ctrTitle";
          if (ctx.isMaster && (cls === "subtitle")) return "";
        } else if (cls && isPhEmpty) return "";
        if (isPhEmpty && !ctx.isMaster && !phType) return "";
        const r = len(at(e, "draw:corner-radius"), 0);
        return spXml(e, ctx, b, r > 0 ? prstXml("roundRect", { adj: clamp(r / Math.max(1, Math.min(b.w, b.h)) * 100000, 0, 50000) }) : prstXml("rect"), { textNode: first, cls, isTextFrame: true, phType, phIdx });
      }
      if (cls && isPhEmpty && !ctx.isMaster) return "";
      if (first.n === "table:table") return table(e, first, ctx, b);
      if (first.n === "draw:image") {
        const m = await imageFrom(kids(e, "draw:image"));
        if (!m || m.bad) { W(m && m.bad === "svm" ? "StarView 메타파일(SVM) 그림은 옮기지 못함" : "읽을 수 없는 그림을 건너뜀"); return ""; }
        return picXml(e, ctx, b, m, gp);
      }
      if (first.n === "draw:object" || first.n === "draw:object-ole") {
        if (first.n === "draw:object") { const c = await chartFrame(e, first, ctx, b); if (c) return c; }
        const m = await imageFrom(kids(e, "draw:image"));
        if (m && !m.bad) { W(first.n === "draw:object-ole" ? "OLE 개체는 미리보기 그림으로 바꿈" : "포함 개체(수식 등)는 미리보기 그림으로 바꿈"); return picXml(e, ctx, b, m, gp, at(e, "draw:name") || "개체"); }
        W("미리보기 그림이 없는(또는 SVM 인) 포함 개체는 옮기지 못함"); return "";
      }
      if (first.n === "draw:plugin") { W("소리·동영상은 옮기지 않음"); const m = await imageFrom(kids(e, "draw:image")); return m && !m.bad ? picXml(e, ctx, b, m, gp) : ""; }
      W("지원하지 않는 틀(" + first.n + ")을 건너뜀"); return "";
    }
    function footerPh(e, ctx, b, cls, tb) {
      const type = { "date-time": "dt", footer: "ftr", "page-number": "sldNum", header: null }[cls]; if (!type) return "";
      const idx = { dt: 10, ftr: 11, sldNum: 12 }[type];
      return spXml(e, ctx, b, prstXml("rect"), { textNode: tb, isTextFrame: true, phType: type, phIdx: idx });
    }

    // ───────── 표 ─────────
    function borderLn(tag, v) {
      if (!v || v === "none" || /^\s*0(\.0+)?\w*\s/.test(v)) return `<a:${tag} w="0"><a:noFill/></a:${tag}>`;
      const w = (/([\d.]+(?:cm|mm|in|pt|px))/.exec(v) || [])[1], c = hex(v) || "000000", st = /double/.test(v) ? "dbl" : "sng";
      const dash = /dotted/.test(v) ? '<a:prstDash val="sysDot"/>' : /dashed/.test(v) ? '<a:prstDash val="dash"/>' : "";
      return `<a:${tag} w="${R(clamp(len(w || "0.75pt"), 0, 20116800))}" cmpd="${st}"><a:solidFill>${clr(c)}</a:solidFill>${dash}</a:${tag}>`;
    }
    async function table(e, t, ctx, b) {
      const cols = [];
      const colEls = []; const collect = (n) => { for (const c of els(n)) { if (c.n === "table:table-column") colEls.push(c); else if (/^table:table-(column-group|columns|header-columns)$/.test(c.n)) collect(c); } };
      collect(t);
      for (const c of colEls) { const n = +at(c, "table:number-columns-repeated", 1); for (let i = 0; i < Math.min(n, 1000); i++) cols.push(c); }
      const rows = []; const rcol = (n) => { for (const c of els(n)) { if (c.n === "table:table-row") { const k = +at(c, "table:number-rows-repeated", 1); for (let i = 0; i < Math.min(k, 1000); i++) rows.push(c); } else if (/^table:table-(row-group|rows|header-rows)$/.test(c.n)) rcol(c); } };
      rcol(t);
      if (!rows.length) return "";
      const grid = rows.map((r) => { const cells = []; for (const c of els(r)) if (c.n === "table:table-cell" || c.n === "table:covered-table-cell") { const k = +at(c, "table:number-columns-repeated", 1); for (let i = 0; i < Math.min(k, 1000); i++) cells.push(c); } return cells; });
      const nC = Math.max(cols.length, ...grid.map((r) => r.length)); while (cols.length < nC) cols.push(null);
      let widths = cols.map((c) => { const st = c && at(c, "table:style-name") && ST.get("table-column", at(c, "table:style-name"), ctx.scope); const cp = st && kid(st, "style:table-column-properties"); return cp ? len(at(cp, "style:column-width"), 0) : 0; });
      if (widths.some((w) => !w)) { const known = widths.reduce((s, w) => s + w, 0), unk = widths.filter((w) => !w).length; widths = widths.map((w) => w || Math.max(91440, (b.w - known) / unk)); }
      const heights = rows.map((r) => { const st = at(r, "table:style-name") && ST.get("table-row", at(r, "table:style-name"), ctx.scope); const rp = st && kid(st, "style:table-row-properties"); return rp ? len(at(rp, "style:row-height") || at(rp, "style:min-row-height"), 0) : 0; });
      const hKnown = heights.reduce((s, h) => s + h, 0), hUnk = heights.filter((h) => !h).length; for (let i = 0; i < heights.length; i++) if (!heights[i]) heights[i] = Math.max(91440, (b.h - hKnown) / Math.max(1, hUnk));
      // 서식 틀(table:template-name)
      const tpl = ST.templates.get(at(t, "table:template-name") || ""), flags = (k) => at(t, "table:use-" + k + "-styles") === "true";
      const tplStyle = (ri, ci) => {
        if (!tpl) return null;
        const pick = (n) => { const el = kid(tpl, "table:" + n); return el ? at(el, "table:style-name") || at(el, "text:style-name") : null; };
        let n = null;
        if (flags("first-row") && ri === 0) n = pick("first-row"); else if (flags("last-row") && ri === rows.length - 1) n = pick("last-row");
        else if (flags("first-column") && ci === 0) n = pick("first-column"); else if (flags("last-column") && ci === nC - 1) n = pick("last-column");
        else if (flags("banding-rows") && ri % 2 === 1) n = pick("odd-rows"); else if (flags("banding-columns") && ci % 2 === 1) n = pick("odd-columns");
        n = n || pick("body"); return n;
      };
      // 덮인 칸 → 합치기
      const span = grid.map((r) => r.map(() => null));
      grid.forEach((r, ri) => r.forEach((c, ci) => { if (c.n === "table:table-cell") { const cs = +at(c, "table:number-columns-spanned", 1), rs = +at(c, "table:number-rows-spanned", 1); for (let y = 0; y < rs; y++) for (let x = 0; x < cs; x++) if (x || y) { if (span[ri + y] && ci + x < nC) span[ri + y][ci + x] = { h: x > 0, v: y > 0 }; } } }));
      const defRowStyle = (r) => at(r, "table:default-cell-style-name"), defColStyle = (ci) => cols[ci] && at(cols[ci], "table:default-cell-style-name");
      let trs = "";
      for (let ri = 0; ri < rows.length; ri++) {
        let tcs = "";
        for (let ci = 0; ci < nC; ci++) {
          const c = grid[ri][ci];
          const own = c && (at(c, "table:style-name") || defRowStyle(rows[ri]) || defColStyle(ci));
          const chain = [].concat(tplStyle(ri, ci) ? ST.chain("table-cell", tplStyle(ri, ci), ctx.scope) : [], own ? ST.chain("table-cell", own, ctx.scope).filter((s) => s.n !== "style:default-style") : []);
          const gp = props(chain, "graphic"), pp = props(chain, "paragraph"), cp = props(chain, "table-cell");
          const sp = span[ri][ci];
          let attrs = "";
          if (c && c.n === "table:table-cell") { const cs = +at(c, "table:number-columns-spanned", 1), rs = +at(c, "table:number-rows-spanned", 1); if (cs > 1) attrs += ` gridSpan="${Math.min(cs, nC - ci)}"`; if (rs > 1) attrs += ` rowSpan="${Math.min(rs, rows.length - ri)}"`; }
          if (sp) attrs += (sp.h ? ' hMerge="1"' : "") + (sp.v ? ' vMerge="1"' : "");
          const tx = { scope: ctx.scope, base: () => [ST.defaults.get("graphic")].concat(chain), listStyle: () => null, textStyle: null, part: ctx.part, pageNo: ctx.pageNo, fldN: ctx.fldN };
          let paras = c && c.n === "table:table-cell" ? paragraphs(c, tx) : [];
          if (!paras.length) paras = [`<a:p>${pPr("a:pPr", pp, null, 0)}${rPr("a:endParaRPr", props(tx.base(1), "text"), "")}</a:p>`];
          const pad = (k) => { const v = pp["fo:padding-" + k] || pp["fo:padding"] || gp["fo:padding-" + k] || gp["fo:padding"] || cp["fo:padding-" + k] || cp["fo:padding"]; return v != null ? R(clamp(len(v), 0, 5000000)) : null; };
          const va = cp["style:vertical-align"] || { top: "top", middle: "middle", bottom: "bottom" }[gp["draw:textarea-vertical-align"]];
          const bd = (k) => pp["fo:border-" + k] || pp["fo:border"] || cp["fo:border-" + k] || cp["fo:border"];
          const tcA = [["marL", pad("left")], ["marR", pad("right")], ["marT", pad("top")], ["marB", pad("bottom")]].filter((q) => q[1] != null).map((q) => ` ${q[0]}="${q[1]}"`).join("") + (va ? ` anchor="${{ top: "t", middle: "ctr", bottom: "b" }[va] || "t"}"` : "");
          const f = gp["draw:fill"] ? fillXml(gp, { defNone: true }) : cp["fo:background-color"] && hex(cp["fo:background-color"]) ? `<a:solidFill>${clr(hex(cp["fo:background-color"]))}</a:solidFill>` : "<a:noFill/>";
          tcs += `<a:tc${attrs}><a:txBody><a:bodyPr/><a:lstStyle/>${paras.join("")}</a:txBody><a:tcPr${tcA}>${borderLn("lnL", bd("left"))}${borderLn("lnR", bd("right"))}${borderLn("lnT", bd("top"))}${borderLn("lnB", bd("bottom"))}${f}</a:tcPr></a:tc>`;
        }
        trs += `<a:tr h="${R(heights[ri])}">${tcs}</a:tr>`;
      }
      const id = ++ctx.ids.n, tw = widths.reduce((s, w) => s + w, 0), th = heights.reduce((s, h) => s + h, 0);
      const bb = { x: b.x, y: b.y, w: tw, h: th, rot: 0 };
      if (b.rot) W("돌린 표는 돌리지 않고 옮김");
      return `<p:graphicFrame><p:nvGraphicFramePr><p:cNvPr id="${id}" name="${nvName(e, "표 " + id)}"/><p:cNvGraphicFramePr><a:graphicFrameLocks noGrp="1"/></p:cNvGraphicFramePr><p:nvPr/></p:nvGraphicFramePr>${xfrmXml(bb, "p:xfrm")}<a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/table"><a:tbl><a:tblPr${flags("first-row") ? ' firstRow="1"' : ""}${flags("banding-rows") ? ' bandRow="1"' : ""}/><a:tblGrid>${widths.map((w) => `<a:gridCol w="${R(w)}"/>`).join("")}</a:tblGrid>${trs}</a:tbl></a:graphicData></a:graphic></p:graphicFrame>`;
    }

    // ───────── 차트 ─────────
    async function chartFrame(e, obj, ctx, b) {
      let doc = null, sdoc = null;
      const inline = kid(obj, "office:document");
      if (inline) { doc = inline; sdoc = inline; }
      else if (zin) {
        const base = (at(obj, "xlink:href", "")).replace(/^\.\//, "").replace(/\/$/, "");
        const f = zin.file(base + "/content.xml"); if (!f) return null;
        doc = parseXml(await f.async("string")); const sf = zin.file(base + "/styles.xml"); sdoc = sf ? parseXml(await sf.async("string")) : null;
      }
      const ch = doc && kid(kid(kid(doc, "office:body"), "office:chart"), "chart:chart");
      if (!ch) return null;
      const CS = new Styles(sdoc && sdoc !== doc ? sdoc : null, doc);
      const cprops = (el, kind) => props(at(el, "chart:style-name") ? CS.chain("chart", at(el, "chart:style-name"), "content") : [], kind);
      // 자료 표
      const tbl = kid(ch, "table:table"), data = [];
      if (tbl) {
        const rowsOf = (n) => { for (const c of els(n)) { if (c.n === "table:table-row") { const k = +at(c, "table:number-rows-repeated", 1); for (let i = 0; i < Math.min(k, 500); i++) { const r = []; for (const cell of els(c)) if (/table-cell$/.test(cell.n)) { const kk = +at(cell, "table:number-columns-repeated", 1); for (let j = 0; j < Math.min(kk, 200); j++) r.push(at(cell, "office:value-type") === "float" || at(cell, "office:value-type") === "percentage" || at(cell, "office:value-type") === "currency" ? +at(cell, "office:value") : textOf(cell)); } data.push(r); } } else if (/^table:table-(rows|header-rows|row-group)$/.test(c.n)) rowsOf(c); } };
        rowsOf(tbl);
      }
      const ref = (s) => { // "local-table.$B$2:.$B$4" → [[r,c]...]
        if (!s) return [];
        const out = [];
        for (const part of s.trim().split(/\s+/)) {
          const m = /\$?([A-Z]+)\$?(\d+)(?::[^.]*\.?\$?([A-Z]+)\$?(\d+))?/.exec(part.replace(/^[^.]*\./, "")); if (!m) continue;
          const col = (a) => a.split("").reduce((v, ch2) => v * 26 + ch2.charCodeAt(0) - 64, 0) - 1;
          const c1 = col(m[1]), r1 = +m[2] - 1, c2 = m[3] ? col(m[3]) : c1, r2 = m[4] ? +m[4] - 1 : r1;
          for (let r = r1; r <= r2; r++) for (let c = c1; c <= c2; c++) out.push([r, c]);
        }
        return out;
      };
      const cellV = ([r, c]) => (data[r] ? data[r][c] : undefined);
      const pa = kid(ch, "chart:plot-area"); if (!pa) return null;
      const paProps = cprops(pa, "chart");
      const cls = (at(ch, "chart:class", "chart:bar")).replace(/^chart:/, "");
      const xAxis = kids(pa, "chart:axis").find((a) => at(a, "chart:dimension") === "x"), catRef = xAxis && kid(xAxis, "chart:categories");
      const seriesEls = kids(pa, "chart:series");
      if (!seriesEls.length) return null;
      let cats = catRef ? ref(at(catRef, "table:cell-range-address")).map((p) => String(cellV(p) ?? "")) : null;
      const ser = seriesEls.map((s, i) => {
        const v = ref(at(s, "chart:values-cell-range-address")).map((p) => { const x = cellV(p); return typeof x === "number" ? x : parseFloat(x); });
        const nm = at(s, "chart:label-cell-address") ? String(cellV(ref(at(s, "chart:label-cell-address"))[0] || [0, 0]) ?? "") : "계열 " + (i + 1);
        const gp = cprops(s, "graphic");
        return { name: nm, vals: v, fill: hex(gp["draw:fill-color"]), stroke: hex(gp["svg:stroke-color"]), cls: (at(s, "chart:class") || "").replace(/^chart:/, "") || cls };
      });
      if (!cats) { const n = Math.max(...ser.map((s) => s.vals.length)); cats = Array.from({ length: n }, (_, i) => String(i + 1)); }
      if (ser.some((s) => s.cls !== cls)) W("섞은 차트는 첫 종류로 옮김");
      const titleEl = kid(ch, "chart:title"), title = titleEl ? textOf(titleEl).trim() : "";
      const leg = kid(ch, "chart:legend"), legPos = leg ? { bottom: "b", top: "t", start: "l", end: "r", "top-start": "tl", "top-end": "tr", "bottom-start": "b", "bottom-end": "b" }[at(leg, "chart:legend-position", "end")] || "r" : null;
      const stacked = paProps["chart:stacked"] === "true", percent = paProps["chart:percentage"] === "true", horiz = paProps["chart:vertical"] === "true";
      if (paProps["chart:three-dimensional"] === "true" || at(pa, "dr3d:projection")) W("3D 차트는 평면 차트로 옮김");
      // c:chartSpace
      const PAL = ["004586", "FF420E", "FFD320", "579D1C", "7E0021", "83CAFF", "314004", "AECF00", "4B1F6F", "FF950E"];
      const colName = (i) => { let s = "", n = i + 1; while (n) { const r = (n - 1) % 26; s = String.fromCharCode(65 + r) + s; n = Math.floor((n - 1) / 26); } return s; };
      const N = cats.length;
      const catXml = `<c:cat><c:strRef><c:f>Sheet1!$A$2:$A$${N + 1}</c:f><c:strCache><c:ptCount val="${N}"/>${cats.map((c, i) => `<c:pt idx="${i}"><c:v>${X(c)}</c:v></c:pt>`).join("")}</c:strCache></c:strRef></c:cat>`;
      const isLine = cls === "line" || cls === "radar", isPie = cls === "circle" || cls === "ring", isScatter = cls === "scatter" || cls === "bubble";
      const serXml = ser.map((s, i) => {
        const col = s.fill || s.stroke || PAL[i % PAL.length], cl = colName(i + 1);
        const fillX = isLine ? `<c:spPr><a:ln w="28575" cap="rnd"><a:solidFill>${clr(s.stroke || col)}</a:solidFill><a:round/></a:ln></c:spPr>` : `<c:spPr><a:solidFill>${clr(col)}</a:solidFill></c:spPr>`;
        const dpts = isPie ? s.vals.map((_, k) => `<c:dPt><c:idx val="${k}"/><c:bubble3D val="0"/><c:spPr><a:solidFill>${clr(PAL[k % PAL.length])}</a:solidFill></c:spPr></c:dPt>`).join("") : "";
        const vals = `<c:numRef><c:f>Sheet1!$${cl}$2:$${cl}$${N + 1}</c:f><c:numCache><c:formatCode>General</c:formatCode><c:ptCount val="${N}"/>${s.vals.map((v, k) => (isFinite(v) ? `<c:pt idx="${k}"><c:v>${v}</c:v></c:pt>` : "")).join("")}</c:numCache></c:numRef>`;
        const tx = `<c:tx><c:strRef><c:f>Sheet1!$${cl}$1</c:f><c:strCache><c:ptCount val="1"/><c:pt idx="0"><c:v>${X(s.name)}</c:v></c:pt></c:strCache></c:strRef></c:tx>`;
        if (isScatter) return `<c:ser><c:idx val="${i}"/><c:order val="${i}"/>${tx}<c:spPr><a:ln w="19050"><a:noFill/></a:ln></c:spPr><c:marker><c:symbol val="circle"/><c:size val="7"/><c:spPr><a:solidFill>${clr(col)}</a:solidFill></c:spPr></c:marker><c:xVal>${catXml.replace(/c:cat>/g, "c:xVal>").replace(/^<c:xVal>|<\/c:xVal>$/g, "")}</c:xVal><c:yVal>${vals}</c:yVal><c:smooth val="0"/></c:ser>`;
        return `<c:ser><c:idx val="${i}"/><c:order val="${i}"/>${tx}${fillX}${isLine ? (cls === "line" ? '<c:marker><c:symbol val="none"/></c:marker>' : "") : isPie ? "" : '<c:invertIfNegative val="0"/>'}${dpts}${catXml}<c:val>${vals}</c:val>${cls === "line" ? '<c:smooth val="0"/>' : ""}</c:ser>`;
      }).join("");
      const grouping = percent ? "percentStacked" : stacked ? "stacked" : cls === "bar" ? "clustered" : "standard";
      const axIds = '<c:axId val="500000001"/><c:axId val="500000002"/>';
      const axes = `<c:catAx><c:axId val="500000001"/><c:scaling><c:orientation val="minMax"/></c:scaling><c:delete val="0"/><c:axPos val="${horiz ? "l" : "b"}"/><c:numFmt formatCode="General" sourceLinked="1"/><c:majorTickMark val="out"/><c:minorTickMark val="none"/><c:tickLblPos val="nextTo"/><c:crossAx val="500000002"/><c:crosses val="autoZero"/><c:auto val="1"/><c:lblAlgn val="ctr"/><c:lblOffset val="100"/><c:noMultiLvlLbl val="0"/></c:catAx><c:valAx><c:axId val="500000002"/><c:scaling><c:orientation val="minMax"/></c:scaling><c:delete val="0"/><c:axPos val="${horiz ? "b" : "l"}"/><c:majorGridlines/><c:numFmt formatCode="General" sourceLinked="1"/><c:majorTickMark val="out"/><c:minorTickMark val="none"/><c:tickLblPos val="nextTo"/><c:crossAx val="500000001"/><c:crosses val="autoZero"/><c:crossBetween val="between"/></c:valAx>`;
      const valAx2 = axes.replace(/<c:catAx>[\s\S]*?<\/c:catAx>/, `<c:valAx><c:axId val="500000001"/><c:scaling><c:orientation val="minMax"/></c:scaling><c:delete val="0"/><c:axPos val="b"/><c:numFmt formatCode="General" sourceLinked="1"/><c:majorTickMark val="out"/><c:minorTickMark val="none"/><c:tickLblPos val="nextTo"/><c:crossAx val="500000002"/><c:crosses val="autoZero"/><c:crossBetween val="midCat"/></c:valAx>`);
      let plot;
      if (cls === "bar") plot = `<c:barChart><c:barDir val="${horiz ? "bar" : "col"}"/><c:grouping val="${grouping}"/><c:varyColors val="0"/>${serXml}<c:gapWidth val="100"/>${stacked || percent ? '<c:overlap val="100"/>' : ""}${axIds}</c:barChart>${axes}`;
      else if (cls === "line") plot = `<c:lineChart><c:grouping val="${grouping}"/><c:varyColors val="0"/>${serXml}<c:marker val="1"/>${axIds}</c:lineChart>${axes}`;
      else if (cls === "area") plot = `<c:areaChart><c:grouping val="${grouping}"/><c:varyColors val="0"/>${serXml}${axIds}</c:areaChart>${axes}`;
      else if (cls === "circle") plot = `<c:pieChart><c:varyColors val="1"/>${serXml}<c:firstSliceAng val="0"/></c:pieChart>`;
      else if (cls === "ring") plot = `<c:doughnutChart><c:varyColors val="1"/>${serXml}<c:firstSliceAng val="0"/><c:holeSize val="50"/></c:doughnutChart>`;
      else if (isScatter) { if (cls === "bubble") W("거품 차트는 분산형으로 옮김"); plot = `<c:scatterChart><c:scatterStyle val="lineMarker"/><c:varyColors val="0"/>${serXml}${axIds}</c:scatterChart>${valAx2}`; }
      else if (cls === "radar" || cls === "filled-radar") plot = `<c:radarChart><c:radarStyle val="${cls === "filled-radar" ? "filled" : "marker"}"/><c:varyColors val="0"/>${serXml}${axIds}</c:radarChart>${axes.replace('<c:majorGridlines/>', "<c:majorGridlines/>")}`;
      else { W(`차트 종류 「${cls}」는 막대 차트로 옮김`); plot = `<c:barChart><c:barDir val="col"/><c:grouping val="clustered"/><c:varyColors val="0"/>${serXml}<c:gapWidth val="100"/>${axIds}</c:barChart>${axes}`; }
      const titleXml = title ? `<c:title><c:tx><c:rich><a:bodyPr/><a:lstStyle/><a:p><a:pPr><a:defRPr sz="1400" b="0"/></a:pPr><a:r><a:rPr lang="ko-KR" sz="1400" b="0"/><a:t>${X(title)}</a:t></a:r></a:p></c:rich></c:tx><c:overlay val="0"/></c:title><c:autoTitleDeleted val="0"/>` : '<c:autoTitleDeleted val="1"/>';
      // 차트 바탕(기본 흰색) · 그림 영역 벽
      const chGp = cprops(ch, "graphic"), wall = kid(pa, "chart:wall"), wGp = wall ? cprops(wall, "graphic") : {};
      const csFill = chGp["draw:fill"] === "none" ? "<a:noFill/>" : `<a:solidFill>${clr(hex(chGp["draw:fill-color"]) || "FFFFFF")}</a:solidFill>`;
      const csLn = chGp["draw:stroke"] && chGp["draw:stroke"] !== "none" ? lineXml(chGp) : "<a:ln><a:noFill/></a:ln>";
      const wallFill = isPie ? "" : `<c:spPr>${wGp["draw:fill"] === "none" || (!wGp["draw:fill"] && !wGp["draw:fill-color"]) ? "<a:noFill/>" : `<a:solidFill>${clr(hex(wGp["draw:fill-color"]) || "FFFFFF")}</a:solidFill>`}</c:spPr>`;
      const cn = ++chartN, cpath = `ppt/charts/chart${cn}.xml`, cpart = new Part(cpath);
      let ext = "";
      if (G.XLSX && G.XLSX.utils) {
        try {
          const aoa = [[""].concat(ser.map((s) => s.name))].concat(cats.map((c, k) => [c].concat(ser.map((s) => (isFinite(s.vals[k]) ? s.vals[k] : null)))));
          const wb = G.XLSX.utils.book_new(); G.XLSX.utils.book_append_sheet(wb, G.XLSX.utils.aoa_to_sheet(aoa), "Sheet1");
          const xb = new Uint8Array(G.XLSX.write(wb, { type: "array", bookType: "xlsx" }));
          const xp = `ppt/embeddings/Microsoft_Excel_Worksheet${++xlsxN}.xlsx`; out.set(xp, xb); ctDefaults.set("xlsx", "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet");
          ext = `<c:externalData r:id="${cpart.rel(RT("package"), "../embeddings/" + xp.split("/").pop())}"><c:autoUpdate val="0"/></c:externalData>`;
        } catch { /* 통합 문서 없이 */ }
      }
      cpart.write(`${HEAD}<c:chartSpace xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><c:date1904 val="0"/><c:lang val="ko-KR"/><c:roundedCorners val="0"/><c:chart>${titleXml}<c:plotArea><c:layout/>${plot}${wallFill}</c:plotArea>${legPos ? `<c:legend><c:legendPos val="${legPos}"/><c:overlay val="0"/></c:legend>` : ""}<c:plotVisOnly val="1"/><c:dispBlanksAs val="gap"/></c:chart><c:spPr>${csFill}${csLn}</c:spPr><c:txPr><a:bodyPr/><a:lstStyle/><a:p><a:pPr><a:defRPr sz="1200"/></a:pPr><a:endParaRPr lang="ko-KR"/></a:p></c:txPr>${ext}</c:chartSpace>`);
      ctOverrides.set("/" + cpath, "application/vnd.openxmlformats-officedocument.drawingml.chart+xml");
      const rid = ctx.part.rel(RT("chart"), `../charts/chart${cn}.xml`), id = ++ctx.ids.n;
      return `<p:graphicFrame><p:nvGraphicFramePr><p:cNvPr id="${id}" name="${nvName(e, "차트 " + id)}"/><p:cNvGraphicFramePr/><p:nvPr/></p:nvGraphicFramePr>${xfrmXml(Object.assign({}, b, { rot: 0 }), "p:xfrm")}<a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/chart"><c:chart xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" r:id="${rid}"/></a:graphicData></a:graphic></p:graphicFrame>`;
    }

    // ───────── 배경 ─────────
    async function bgXml(gp, part) {
      if (!gp || !gp["draw:fill"] || gp["draw:fill"] === "none") return "";
      let f;
      if (gp["draw:fill"] === "bitmap") { const bf = await bitmapFill(gp, null); f = typeof bf === "string" ? bf : bf.xml(part.rel(RT("image"), "../media/" + bf.media.path.split("/").pop())); }
      else f = fillXml(gp);
      return `<p:bg><p:bgPr>${f}<a:effectLst/></p:bgPr></p:bg>`;
    }
    const GRP = `<p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/><a:chOff x="0" y="0"/><a:chExt cx="0" cy="0"/></a:xfrm></p:grpSpPr>`;
    // 쪽 안 xml:id/draw:id → cNvPr id (연결선 이음용) — 미리 번호를 매겨 둔다
    function preId(list, ctx) {
      const m = new Map(); let n = ctx.ids.n;
      const rec = (l) => { for (const e of l) { if (e.n === "draw:g") { n++; rec(els(e)); continue; } if (/^draw:|^dr3d:/.test(e.n) && e.n !== "draw:page-thumbnail" && e.n !== "draw:enhanced-geometry") { n++; const k = at(e, "draw:id") || at(e, "xml:id"); if (k) { const ty = at(kid(e, "draw:enhanced-geometry"), "draw:type", ""); m.set(k, { id: n, rectish: e.n === "draw:rect" || e.n === "draw:frame" || /^(rectangle|ooxml-rect|round-rectangle|ooxml-roundRect|flowchart-process)$/.test(ty) }); } } } };
      rec(list); return m;
    }

    // ───────── 마스터 · 테마 ─────────
    const THEME_KEYS = ["dk1", "lt1", "dk2", "lt2", "accent1", "accent2", "accent3", "accent4", "accent5", "accent6", "hlink", "folHlink"];
    const LO_THEME = { dark1: "dk1", light1: "lt1", dark2: "dk2", light2: "lt2", accent1: "accent1", accent2: "accent2", accent3: "accent3", accent4: "accent4", accent5: "accent5", accent6: "accent6", hyperlink: "hlink", "followed-hyperlink": "folHlink" };
    const DEF_THEME = { dk1: "000000", lt1: "FFFFFF", dk2: "44546A", lt2: "E7E6E6", accent1: "4472C4", accent2: "ED7D31", accent3: "A5A5A5", accent4: "FFC000", accent5: "5B9BD5", accent6: "70AD47", hlink: "0563C1", folHlink: "954F72" };
    function themeXml(name, colors, major, minor, majorEa, minorEa) {
      const c = Object.assign({}, DEF_THEME, colors || {});
      return `${HEAD}<a:theme xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" name="${X(name)}"><a:themeElements><a:clrScheme name="${X(name)}">${THEME_KEYS.map((k) => `<a:${k}><a:srgbClr val="${c[k]}"/></a:${k}>`).join("")}</a:clrScheme><a:fontScheme name="${X(name)}"><a:majorFont><a:latin typeface="${X(major || "Arial")}"/><a:ea typeface="${X(majorEa || "")}"/><a:cs typeface=""/><a:font script="Hang" typeface="${X(majorEa && KO_FONT.test(majorEa) ? majorEa : "맑은 고딕")}"/></a:majorFont><a:minorFont><a:latin typeface="${X(minor || "Arial")}"/><a:ea typeface="${X(minorEa || "")}"/><a:cs typeface=""/><a:font script="Hang" typeface="${X(minorEa && KO_FONT.test(minorEa) ? minorEa : "맑은 고딕")}"/></a:minorFont></a:fontScheme><a:fmtScheme name="Office"><a:fillStyleLst><a:solidFill><a:schemeClr val="phClr"/></a:solidFill><a:solidFill><a:schemeClr val="phClr"/></a:solidFill><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:fillStyleLst><a:lnStyleLst><a:ln w="6350"><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:ln><a:ln w="12700"><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:ln><a:ln w="19050"><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:ln></a:lnStyleLst><a:effectStyleLst><a:effectStyle><a:effectLst/></a:effectStyle><a:effectStyle><a:effectLst/></a:effectStyle><a:effectStyle><a:effectLst/></a:effectStyle></a:effectStyleLst><a:bgFillStyleLst><a:solidFill><a:schemeClr val="phClr"/></a:solidFill><a:solidFill><a:schemeClr val="phClr"/></a:solidFill><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:bgFillStyleLst></a:fmtScheme></a:themeElements><a:objectDefaults/><a:extraClrSchemeLst/></a:theme>`;
    }
    const CLRMAP = `<p:clrMap bg1="lt1" tx1="dk1" bg2="lt2" tx2="dk2" accent1="accent1" accent2="accent2" accent3="accent3" accent4="accent4" accent5="accent5" accent6="accent6" hlink="hlink" folHlink="folHlink"/>`;
    // 마스터 글 스타일: 제목 · 본문(outline1~9) · 기타
    function txStyleLevels(tag, m, kindBase, scope) {
      let s = "";
      for (let l = 1; l <= 9; l++) {
        const name = kindBase === "title" ? `${m}-title` : `${m}-outline${l}`;
        let chain = ST.chain("presentation", name, scope); if (chain.length <= 1 && kindBase !== "title") chain = ST.chain("presentation", `${m}-outline1`, scope);
        const pp = props(chain, "paragraph"), tp = props(chain, "text");
        let bu = null;
        if (kindBase !== "title") { const ls = props(ST.chain("presentation", `${m}-outline1`, scope), "graphic").__list; bu = ls ? bulletOf(ls, l) : null; }
        s += pPr(`a:lvl${l}pPr`, pp, bu, 0, false, rPr("a:defRPr", tp, ""));
        if (kindBase === "title") break;
      }
      return `<p:${tag}>${s}</p:${tag}>`;
    }
    const masterInfo = new Map();   // 이름 → { path, idx, layouts:[path], title/body 위치, footers }
    const OTHER = `<p:otherStyle><a:defPPr><a:defRPr lang="ko-KR"/></a:defPPr>${[1, 2, 3, 4, 5, 6, 7, 8, 9].map((l) => `<a:lvl${l}pPr marL="${(l - 1) * 457200}" algn="l" defTabSz="914400" rtl="0" eaLnBrk="1" latinLnBrk="0" hangingPunct="1"><a:defRPr sz="1800" kern="1200"><a:solidFill><a:schemeClr val="tx1"/></a:solidFill><a:latin typeface="+mn-lt"/><a:ea typeface="+mn-ea"/><a:cs typeface="+mn-cs"/></a:defRPr></a:lvl${l}pPr>`).join("")}</p:otherStyle>`;
    let layoutN = 0, themeN = 0;
    const LAYOUTS = [["title", "제목 슬라이드", ["ctrTitle", "subTitle"]], ["obj", "제목 및 내용", ["title", "body"]], ["titleOnly", "제목만", ["title"]], ["blank", "빈 화면", []]];
    async function buildMaster(mp, k) {
      const name = at(mp, "style:name", "Default"), path = `ppt/slideMasters/slideMaster${k}.xml`, part = new Part(path);
      const ctx = { part, scope: "master", master: name, ids: { n: 1 }, isMaster: true, fldN: { n: 1000 * k }, pageNo: "‹#›", footerText: "", dateText: "" };
      // 배경
      const dps = at(mp, "draw:style-name") && ST.get("drawing-page", at(mp, "draw:style-name"), "master");
      let gp = dps ? props([dps], "drawing-page") : {};
      if (!gp["draw:fill"] || gp["draw:fill"] === "none") { const bgS = ST.chain("presentation", `${name}-background`, "master"); const g2 = props(bgS.slice(1), "graphic"); if (g2["draw:fill"] && g2["draw:fill"] !== "none") gp = g2; }
      let bg = await bgXml(gp, part); if (!bg) bg = `<p:bg><p:bgPr><a:solidFill><a:srgbClr val="FFFFFF"/></a:solidFill><a:effectLst/></p:bgPr></p:bg>`;
      // 자리표시자 위치
      const frames = kids(mp, "draw:frame"), byCls = (c) => frames.find((f) => at(f, "presentation:class") === c);
      const pos = (f) => (f ? boxOf(f) : null);
      const info = { name, path, k, part, title: pos(byCls("title")), body: pos(byCls("outline")), footers: {} };
      for (const c of ["date-time", "footer", "page-number"]) { const f = byCls(c); if (f) info.footers[c] = { box: boxOf(f), el: f }; }
      const shapes = await shapeList(els(mp).filter((e) => e.n !== "presentation:notes" && e.n !== "loext:theme"), ctx);
      // 테마
      const th = kid(mp, "loext:theme"), colors = {};
      if (th) for (const c of walk(th)) if (c.n === "loext:color" && LO_THEME[at(c, "loext:name")] && hex(at(c, "loext:color"))) colors[LO_THEME[at(c, "loext:name")]] = hex(at(c, "loext:color"));
      const ttp = props(ST.chain("presentation", `${name}-title`, "master"), "text"), otp = props(ST.chain("presentation", `${name}-outline1`, "master"), "text");
      const fn = (tp) => fam(tp["fo:font-family"]) || ST.font(tp["style:font-name"]), fe = (tp) => fam(tp["style:font-family-asian"]) || ST.font(tp["style:font-name-asian"]);
      const tn = ++themeN; out.set(`ppt/theme/theme${tn}.xml`, themeXml(at(th, "loext:name") || name.replace(/_20_/g, " "), colors, fn(ttp), fn(otp), fe(ttp), fe(otp)));
      ctOverrides.set(`/ppt/theme/theme${tn}.xml`, "application/vnd.openxmlformats-officedocument.theme+xml");
      // 레이아웃
      info.layouts = [];
      const T = info.title || { x: slideW * 0.05, y: slideH * 0.04, w: slideW * 0.9, h: slideH * 0.17, rot: 0 }, B = info.body || { x: slideW * 0.05, y: slideH * 0.25, w: slideW * 0.9, h: slideH * 0.65, rot: 0 };
      let lids = "";
      for (const [type, lname, phs] of LAYOUTS) {
        const ln = ++layoutN, lp = new Part(`ppt/slideLayouts/slideLayout${ln}.xml`);
        lp.rel(RT("slideMaster"), `../slideMasters/slideMaster${k}.xml`);
        let id = 1;
        const phx = phs.map((p) => {
          const box = p === "ctrTitle" ? { x: T.x, y: slideH * 0.25, w: T.w, h: slideH * 0.25 } : p === "subTitle" ? { x: B.x, y: slideH * 0.55, w: B.w, h: slideH * 0.2 } : p === "title" ? T : B;
          const ph = p === "body" ? '<p:ph idx="1"/>' : p === "subTitle" ? '<p:ph type="subTitle" idx="1"/>' : `<p:ph type="${p}"/>`;
          const lst = p === "subTitle" ? `<a:lstStyle><a:lvl1pPr marL="0" indent="0" algn="ctr"><a:buNone/></a:lvl1pPr></a:lstStyle>` : p === "ctrTitle" ? `<a:lstStyle><a:lvl1pPr algn="ctr"/></a:lstStyle>` : "<a:lstStyle/>";
          return `<p:sp><p:nvSpPr><p:cNvPr id="${++id}" name="${p} ${id - 1}"/><p:cNvSpPr><a:spLocks noGrp="1"/></p:cNvSpPr><p:nvPr>${ph}</p:nvPr></p:nvSpPr><p:spPr>${xfrmXml(Object.assign({ rot: 0 }, box))}</p:spPr><p:txBody><a:bodyPr/>${lst}<a:p><a:endParaRPr lang="ko-KR"/></a:p></p:txBody></p:sp>`;
        }).join("");
        lp.write(`${HEAD}<p:sldLayout ${PNS} type="${type}" preserve="1"><p:cSld name="${X(lname)}"><p:spTree>${GRP}${phx}</p:spTree></p:cSld><p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr></p:sldLayout>`);
        ctOverrides.set(`/ppt/slideLayouts/slideLayout${ln}.xml`, CTP + "slideLayout+xml");
        info.layouts.push(ln);
        lids += `<p:sldLayoutId id="${2147483648 + 1000 * k + info.layouts.length}" r:id="${part.rel(RT("slideLayout"), `../slideLayouts/slideLayout${ln}.xml`)}"/>`;
      }
      part.rel(RT("theme"), `../theme/theme${tn}.xml`);
      // 본문 자리표시자가 없으면 만들어 둔다(PowerPoint 가 기대)
      let phs = shapes;
      if (!info.title) phs += `<p:sp><p:nvSpPr><p:cNvPr id="${++ctx.ids.n}" name="제목 개체 틀"/><p:cNvSpPr><a:spLocks noGrp="1"/></p:cNvSpPr><p:nvPr><p:ph type="title"/></p:nvPr></p:nvSpPr><p:spPr>${xfrmXml(Object.assign({ rot: 0 }, T))}</p:spPr><p:txBody><a:bodyPr/><a:lstStyle/><a:p><a:endParaRPr lang="ko-KR"/></a:p></p:txBody></p:sp>`;
      if (!info.body) phs += `<p:sp><p:nvSpPr><p:cNvPr id="${++ctx.ids.n}" name="텍스트 개체 틀"/><p:cNvSpPr><a:spLocks noGrp="1"/></p:cNvSpPr><p:nvPr><p:ph type="body" idx="1"/></p:nvPr></p:nvSpPr><p:spPr>${xfrmXml(Object.assign({ rot: 0 }, B))}</p:spPr><p:txBody><a:bodyPr/><a:lstStyle/><a:p><a:endParaRPr lang="ko-KR"/></a:p></p:txBody></p:sp>`;
      const txS = `<p:txStyles>${txStyleLevels("titleStyle", name, "title", "master")}${txStyleLevels("bodyStyle", name, "outline", "master")}${OTHER}</p:txStyles>`;
      part.write(`${HEAD}<p:sldMaster ${PNS}><p:cSld>${bg}<p:spTree>${GRP}${phs}</p:spTree></p:cSld>${CLRMAP}<p:sldLayoutIdLst>${lids}</p:sldLayoutIdLst>${txS}</p:sldMaster>`);
      ctOverrides.set("/" + path, CTP + "slideMaster+xml");
      masterInfo.set(name, info);
      return info;
    }

    // ───────── 전환 ─────────
    function transitionXml(page, dp) {
      let ty = dp["smil:type"], sub = dp["smil:subtype"], dirn = dp["smil:direction"], dur = null, fadeColor = dp["smil:fadeColor"];
      const tr = (function find(n) { for (const c of els(n)) { if (c.n === "anim:transitionFilter") return c; const r = find(c); if (r) return r; } return null; })(page);
      if (tr) { ty = at(tr, "smil:type", ty); sub = at(tr, "smil:subtype", sub); dirn = at(tr, "smil:direction", dirn); fadeColor = at(tr, "smil:fadeColor", fadeColor); const d = /([\d.]+)s/.exec(at(tr, "smil:dur", "")); if (d) dur = +d[1]; }
      const old = dp["presentation:transition-style"];
      if (!ty && old && old !== "none") { const m = { "fade-from-left": ["pushWipe", "fromLeft"], "fade-from-top": ["pushWipe", "fromTop"], "fade-from-right": ["pushWipe", "fromRight"], "fade-from-bottom": ["pushWipe", "fromBottom"], "fade-to-center": ["fade", "crossfade"], "fade-from-center": ["fade", "crossfade"], dissolve: ["dissolve"], random: ["random"], "vertical-stripes": ["blindsWipe", "vertical"], "horizontal-stripes": ["blindsWipe", "horizontal"], "uncover-to-left": ["slideWipe", "fromRight"], "move-from-left": ["slideWipe", "fromLeft"] }[old] || ["fade", "crossfade"]; ty = m[0]; sub = m[1]; }
      const auto = dp["presentation:transition-type"] === "automatic" && dp["presentation:duration"];
      if (!ty && !auto) return "";
      const rev = dirn === "reverse";
      const side = (s, def) => { const d = { fromLeft: "r", fromRight: "l", fromTop: "d", fromBottom: "u", leftToRight: "r", rightToLeft: "l", topToBottom: "d", bottomToTop: "u", fromTopLeft: "rd", fromTopRight: "ld", fromBottomLeft: "ru", fromBottomRight: "lu" }[s] || def; return rev ? { l: "r", r: "l", u: "d", d: "u", rd: "lu", lu: "rd", ld: "ru", ru: "ld" }[d] : d; };
      const four = (d) => (d.length > 1 ? d[0] : d);
      let el = "";
      switch (ty) {
        case undefined: case null: break;
        case "fade": el = sub === "fadeOverColor" || sub === "fadeToColor" || sub === "fadeFromColor" ? `<p:fade${!fadeColor || hex(fadeColor) === "000000" ? ' thruBlk="1"' : ""}/>` : "<p:fade/>"; break;
        case "barWipe": el = `<p:wipe dir="${four(side(sub, "r"))}"/>`; break;
        case "pushWipe": el = `<p:push dir="${four(side(sub, "r"))}"/>`; break;
        case "slideWipe": el = rev ? `<p:pull dir="${side(sub, "r")}"/>` : `<p:cover dir="${side(sub, "r")}"/>`; break;
        case "irisWipe": el = sub === "diamond" ? "<p:diamond/>" : `<p:zoom${rev ? ' dir="in"' : ""}/>`; break;
        case "ellipseWipe": el = "<p:circle/>"; break;
        case "barnDoorWipe": el = `<p:split orient="${/horizontal/.test(sub || "") ? "horz" : "vert"}" dir="${rev ? "in" : "out"}"/>`; break;
        case "randomBarWipe": el = `<p:randomBar dir="${sub === "horizontal" ? "horz" : "vert"}"/>`; break;
        case "checkerBoardWipe": el = `<p:checker dir="${sub === "down" ? "vert" : "horz"}"/>`; break;
        case "blindsWipe": el = `<p:blinds dir="${sub === "horizontal" ? "horz" : "vert"}"/>`; break;
        case "dissolve": el = "<p:dissolve/>"; break;
        case "fourBoxWipe": el = "<p:plus/>"; break;
        case "clockWipe": el = '<p:wheel spokes="1"/>'; break;
        case "pinWheelWipe": el = `<p:wheel spokes="${/four/.test(sub || "") ? 4 : 2}"/>`; break;
        case "fanWipe": el = "<p:wedge/>"; break;
        case "waterfallWipe": el = `<p:strips dir="${/Left/.test(sub || "") ? "ld" : "rd"}"/>`; break;
        case "random": el = "<p:random/>"; break;
        case "snakeWipe": case "spiralWipe": case "boxSnakesWipe": el = '<p:strips dir="rd"/>'; break;
        case "zigZagWipe": case "doubleSweepWipe": case "doubleFanWipe": case "veeWipe": case "triangleWipe": case "arrowHeadWipe": case "starWipe": case "miscShapeWipe": case "parallelSnakesWipe":
          W(`전환 「${ty}」는 페이드로 바꿈`); el = "<p:fade/>"; break;
        default: W(`전환 「${ty}」는 페이드로 바꿈`); el = "<p:fade/>";
      }
      const sp = dp["presentation:transition-speed"] || (dur == null ? null : dur <= 0.6 ? "fast" : dur <= 1.2 ? "medium" : "slow");
      const spd = { fast: "fast", medium: "med", slow: "slow" }[sp] || "med";
      let adv = "";
      if (auto) { const m = /PT(?:(\d+)H)?(?:(\d+)M)?(?:([\d.]+)S)?/.exec(dp["presentation:duration"]); if (m) adv = ` advTm="${R(((+m[1] || 0) * 3600 + (+m[2] || 0) * 60 + (+m[3] || 0)) * 1000)}"`; }
      return `<p:transition spd="${spd}"${adv}>${el}</p:transition>`;
    }

    // ───────── 노트 마스터 ─────────
    const notesThemeN = ++themeN;
    out.set(`ppt/theme/theme${notesThemeN}.xml`, themeXml("노트", null, "Arial", "Arial", "", ""));
    ctOverrides.set(`/ppt/theme/theme${notesThemeN}.xml`, "application/vnd.openxmlformats-officedocument.theme+xml");
    const nmPart = new Part("ppt/notesMasters/notesMaster1.xml"); nmPart.rel(RT("theme"), `../theme/theme${notesThemeN}.xml`);
    nmPart.write(`${HEAD}<p:notesMaster ${PNS}><p:cSld><p:bg><p:bgRef idx="1001"><a:schemeClr val="bg1"/></p:bgRef></p:bg><p:spTree>${GRP}<p:sp><p:nvSpPr><p:cNvPr id="2" name="슬라이드 이미지 개체 틀 1"/><p:cNvSpPr><a:spLocks noGrp="1" noRot="1" noChangeAspect="1"/></p:cNvSpPr><p:nvPr><p:ph type="sldImg" idx="2"/></p:nvPr></p:nvSpPr><p:spPr><a:xfrm><a:off x="685800" y="1143000"/><a:ext cx="5486400" cy="3086100"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom><a:noFill/><a:ln w="12700"><a:solidFill><a:prstClr val="black"/></a:solidFill></a:ln></p:spPr></p:sp><p:sp><p:nvSpPr><p:cNvPr id="3" name="슬라이드 노트 개체 틀 2"/><p:cNvSpPr><a:spLocks noGrp="1"/></p:cNvSpPr><p:nvPr><p:ph type="body" sz="quarter" idx="3"/></p:nvPr></p:nvSpPr><p:spPr><a:xfrm><a:off x="685800" y="4400550"/><a:ext cx="5486400" cy="3600450"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr><p:txBody><a:bodyPr/><a:lstStyle/><a:p><a:endParaRPr lang="ko-KR"/></a:p></p:txBody></p:sp></p:spTree></p:cSld>${CLRMAP}<p:notesStyle>${[1, 2, 3, 4, 5, 6, 7, 8, 9].map((l) => `<a:lvl${l}pPr marL="${(l - 1) * 457200}" algn="l" defTabSz="914400" rtl="0" eaLnBrk="1" latinLnBrk="0" hangingPunct="1"><a:defRPr sz="1200" kern="1200"><a:solidFill><a:schemeClr val="tx1"/></a:solidFill><a:latin typeface="+mn-lt"/><a:ea typeface="+mn-ea"/><a:cs typeface="+mn-cs"/></a:defRPr></a:lvl${l}pPr>`).join("")}</p:notesStyle></p:notesMaster>`);
    ctOverrides.set("/ppt/notesMasters/notesMaster1.xml", CTP + "notesMaster+xml");

    // ───────── 마스터 만들기 ─────────
    const mastersSrc = ST.masters.length ? ST.masters : [{ n: "style:master-page", a: { "style:name": "Default" }, c: [] }];
    const masterList = [];
    for (let i = 0; i < mastersSrc.length; i++) masterList.push(await buildMaster(mastersSrc[i], i + 1));

    // ───────── 슬라이드 ─────────
    const slideEntries = [];
    let animCount = 0;
    for (let i = 0; i < pages.length; i++) {
      const pg = pages[i], n = i + 1, part = new Part(`ppt/slides/slide${n}.xml`);
      const mi = masterInfo.get(at(pg, "draw:master-page-name")) || masterList[0];
      const dpS = at(pg, "draw:style-name") ? ST.chain("drawing-page", at(pg, "draw:style-name"), "content") : [];
      const dp = props(dpS, "drawing-page");
      const footerText = dp["presentation:display-footer"] !== "false" ? decls.footer.get(at(pg, "presentation:use-footer-name")) || "" : "";
      const dtD = decls.dt.get(at(pg, "presentation:use-date-time-name"));
      const ctx = { part, scope: "content", master: mi.name, ids: { n: 1 }, pageNo: n, footerText, dateText: dtD ? dtD.text : "", fldN: { n: n * 100 } };
      const list = els(pg).filter((e) => e.n !== "presentation:notes" && !/^anim:/.test(e.n) && e.n !== "office:forms");
      const classes = new Set(list.filter((e) => e.n === "draw:frame").map((e) => at(e, "presentation:class")).filter(Boolean));
      ctx.hasSubtitle = classes.has("subtitle");
      ctx.idMap = preId(list, ctx);
      let shapes = await shapeList(list, ctx);
      // 바닥글 · 쪽 번호 · 날짜
      const addFooter = (cls, type, idx, inner) => {
        const f = mi.footers[cls]; if (!f) return;
        { const mh = len(props(graphicChain(f.el, { scope: "master" }), "graphic")["fo:min-height"], 0); if (mh > f.box.h) f.box = Object.assign({}, f.box, { h: mh }); }
        const tctx = Object.assign({}, ctx, { master: mi.name, scope: "master" });
        const chain = graphicChain(f.el, tctx), tx = txCtx(f.el, tctx, chain, null); tx.part = part; tx.pageNo = n; tx.footerText = footerText; tx.dateText = ctx.dateText; tx.fldN = ctx.fldN;
        const tb = kid(f.el, "draw:text-box"); const paras = tb ? paragraphs(tb, tx) : [];
        const id = ++ctx.ids.n;
        shapes += `<p:sp><p:nvSpPr><p:cNvPr id="${id}" name="${X(inner)} ${id}"/><p:cNvSpPr><a:spLocks noGrp="1"/></p:cNvSpPr><p:nvPr><p:ph type="${type}" sz="quarter" idx="${idx}"/></p:nvPr></p:nvSpPr><p:spPr>${xfrmXml(f.box)}</p:spPr><p:txBody>${bodyPrXml(props(chain, "graphic"), null, true)}<a:lstStyle/>${paras.join("") || "<a:p/>"}</p:txBody></p:sp>`;
      };
      if (footerText && dp["presentation:display-footer"] === "true") addFooter("footer", "ftr", 11, "바닥글");
      if (dp["presentation:display-page-number"] === "true") addFooter("page-number", "sldNum", 12, "슬라이드 번호");
      if (dp["presentation:display-date-time"] === "true" && dtD) addFooter("date-time", "dt", 10, "날짜");
      // 배경
      const bg = dp["presentation:background-visible"] === "false" ? `<p:bg><p:bgPr><a:solidFill><a:srgbClr val="FFFFFF"/></a:solidFill><a:effectLst/></p:bgPr></p:bg>` : await bgXml(dp, part);
      // 레이아웃 고르기
      const li = classes.has("subtitle") ? 0 : classes.has("outline") || classes.has("text") ? 1 : classes.has("title") ? 2 : 3;
      part.rel(RT("slideLayout"), `../slideLayouts/slideLayout${mi.layouts[li]}.xml`);
      const hidden = dp["presentation:visibility"] === "hidden", showMaster = dp["presentation:background-objects-visible"] !== "false";
      const trans = transitionXml(pg, dp);
      // 애니메이션 개수(옮기지 않음)
      for (const c of walk(pg)) if (c.n === "anim:par" && at(c, "presentation:node-type") && /click|with|after/.test(at(c, "presentation:node-type")) && at(c, "presentation:preset-class")) animCount++;
      const nm = at(pg, "draw:name"); const cname = nm && !/^page\d+$/.test(nm) ? ` name="${X(nm)}"` : "";
      part.write(`${HEAD}<p:sld ${PNS}${hidden ? ' show="0"' : ""}${showMaster ? "" : ' showMasterSp="0"'}><p:cSld${cname}>${bg}<p:spTree>${GRP}${shapes}</p:spTree></p:cSld><p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr>${trans}</p:sld>`);
      ctOverrides.set(`/ppt/slides/slide${n}.xml`, CTP + "slide+xml");
      // 노트
      const notes = kid(pg, "presentation:notes");
      const nf = notes && kids(notes, "draw:frame").find((f) => at(f, "presentation:class") === "notes");
      const ntb = nf && kid(nf, "draw:text-box");
      if (ntb && textOf(ntb).trim()) {
        const np = new Part(`ppt/notesSlides/notesSlide${n}.xml`);
        np.rel(RT("notesMaster"), "../notesMasters/notesMaster1.xml"); np.rel(RT("slide"), `../slides/slide${n}.xml`);
        const nctx = { part: np, scope: "content", master: mi.name, ids: { n: 3 }, pageNo: n, fldN: { n: n * 100 + 50 } };
        const chain = graphicChain(nf, nctx), tx = txCtx(nf, nctx, chain, "notes");
        // 노트는 크기·색만 남기고(편집기 기본 글꼴) 글자 서식 유지
        const paras = paragraphs(ntb, tx);
        np.write(`${HEAD}<p:notes ${PNS}><p:cSld><p:spTree>${GRP}<p:sp><p:nvSpPr><p:cNvPr id="2" name="슬라이드 이미지 개체 틀 1"/><p:cNvSpPr><a:spLocks noGrp="1" noRot="1" noChangeAspect="1"/></p:cNvSpPr><p:nvPr><p:ph type="sldImg"/></p:nvPr></p:nvSpPr><p:spPr/></p:sp><p:sp><p:nvSpPr><p:cNvPr id="3" name="슬라이드 노트 개체 틀 2"/><p:cNvSpPr><a:spLocks noGrp="1"/></p:cNvSpPr><p:nvPr><p:ph type="body" idx="1"/></p:nvPr></p:nvSpPr><p:spPr/><p:txBody><a:bodyPr/><a:lstStyle/>${paras.join("")}</p:txBody></p:sp></p:spTree></p:cSld><p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr></p:notes>`);
        ctOverrides.set(`/ppt/notesSlides/notesSlide${n}.xml`, CTP + "notesSlide+xml");
        part.rel(RT("notesSlide"), `../notesSlides/notesSlide${n}.xml`);
        part.write(out.get(part.path));   // 관계 다시 쓰기
      }
      slideEntries.push(n);
    }
    if (animCount) W(`애니메이션 효과 ${animCount}개는 옮기지 않음`);

    // ───────── presentation.xml · 나머지 ─────────
    const pres = new Part("ppt/presentation.xml");
    const mIds = masterList.map((m) => `<p:sldMasterId id="${2147483648 + 1000 * m.k}" r:id="${pres.rel(RT("slideMaster"), `slideMasters/slideMaster${m.k}.xml`)}"/>`).join("");
    const sIds = slideEntries.map((n, i) => `<p:sldId id="${256 + i}" r:id="${pres.rel(RT("slide"), `slides/slide${n}.xml`)}"/>`).join("");
    const nmId = pres.rel(RT("notesMaster"), "notesMasters/notesMaster1.xml");
    pres.rel(RT("presProps"), "presProps.xml"); pres.rel(RT("viewProps"), "viewProps.xml"); pres.rel(RT("theme"), `theme/theme${masterList[0] ? masterList[0].k : 1}.xml`); pres.rel(RT("tableStyles"), "tableStyles.xml");
    const defTS = `<p:defaultTextStyle><a:defPPr><a:defRPr lang="ko-KR"/></a:defPPr>${[1, 2, 3, 4, 5, 6, 7, 8, 9].map((l) => `<a:lvl${l}pPr marL="${(l - 1) * 457200}" algn="l" defTabSz="914400" rtl="0" eaLnBrk="1" latinLnBrk="0" hangingPunct="1"><a:defRPr sz="1800" kern="1200"><a:solidFill><a:schemeClr val="tx1"/></a:solidFill><a:latin typeface="+mn-lt"/><a:ea typeface="+mn-ea"/><a:cs typeface="+mn-cs"/></a:defRPr></a:lvl${l}pPr>`).join("")}</p:defaultTextStyle>`;
    pres.write(`${HEAD}<p:presentation ${PNS} saveSubsetFonts="1"><p:sldMasterIdLst>${mIds}</p:sldMasterIdLst><p:notesMasterIdLst><p:notesMasterId r:id="${nmId}"/></p:notesMasterIdLst>${sIds ? `<p:sldIdLst>${sIds}</p:sldIdLst>` : ""}<p:sldSz cx="${slideW}" cy="${slideH}"/><p:notesSz cx="6858000" cy="9144000"/>${defTS}</p:presentation>`);
    ctOverrides.set("/ppt/presentation.xml", CTP + "presentation.main+xml");
    out.set("ppt/presProps.xml", `${HEAD}<p:presentationPr ${PNS}/>`); ctOverrides.set("/ppt/presProps.xml", CTP + "presProps+xml");
    out.set("ppt/viewProps.xml", `${HEAD}<p:viewPr ${PNS}><p:normalViewPr><p:restoredLeft sz="15620"/><p:restoredTop sz="94660"/></p:normalViewPr><p:gridSpacing cx="72008" cy="72008"/></p:viewPr>`); ctOverrides.set("/ppt/viewProps.xml", CTP + "viewProps+xml");
    out.set("ppt/tableStyles.xml", `${HEAD}<a:tblStyleLst xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" def="{5C22544A-7EE6-4342-B048-85BDC9FD1C3A}"/>`); ctOverrides.set("/ppt/tableStyles.xml", CTP + "tableStyles+xml");
    // 문서 정보
    const meta = metaDoc && kid(metaDoc, "office:meta");
    const title = meta && kid(meta, "dc:title") ? textOf(kid(meta, "dc:title")) : "";
    const creator = meta && (kid(meta, "dc:creator") || kid(meta, "meta:initial-creator")) ? textOf(kid(meta, "dc:creator") || kid(meta, "meta:initial-creator")) : "";
    const iso = (s) => (/^\d{4}-\d\d-\d\dT[\d:]+/.exec(s || "") || [null])[0];
    const created = meta && kid(meta, "meta:creation-date") ? iso(textOf(kid(meta, "meta:creation-date"))) : null, modified = meta && kid(meta, "dc:date") ? iso(textOf(kid(meta, "dc:date"))) : null;
    out.set("docProps/core.xml", `${HEAD}<cp:coreProperties xmlns:cp="http://schemas.openxmlformats.org/package/2006/metadata/core-properties" xmlns:dc="http://purl.org/dc/elements/1.1/" xmlns:dcterms="http://purl.org/dc/terms/" xmlns:xsi="http://www.w3.org/2001/XMLSchema-instance">${title ? `<dc:title>${X(title)}</dc:title>` : ""}${creator ? `<dc:creator>${X(creator)}</dc:creator>` : ""}${created ? `<dcterms:created xsi:type="dcterms:W3CDTF">${created}Z</dcterms:created>` : ""}${modified ? `<dcterms:modified xsi:type="dcterms:W3CDTF">${modified}Z</dcterms:modified>` : ""}</cp:coreProperties>`);
    out.set("docProps/app.xml", `${HEAD}<Properties xmlns="http://schemas.openxmlformats.org/officeDocument/2006/extended-properties"><Application>Hanjang</Application><Slides>${slideEntries.length}</Slides></Properties>`);
    ctOverrides.set("/docProps/core.xml", "application/vnd.openxmlformats-package.core-properties+xml"); ctOverrides.set("/docProps/app.xml", "application/vnd.openxmlformats-officedocument.extended-properties+xml");
    out.set("_rels/.rels", relsXml([{ id: "rId1", type: RT("officeDocument"), target: "ppt/presentation.xml" }, { id: "rId2", type: RT("extended-properties"), target: "docProps/app.xml" }, { id: "rId3", type: "http://schemas.openxmlformats.org/package/2006/relationships/metadata/core-properties", target: "docProps/core.xml" }]));
    out.set("[Content_Types].xml", `${HEAD}<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">${[...ctDefaults].map(([e, t]) => `<Default Extension="${e}" ContentType="${t}"/>`).join("")}${[...ctOverrides].map(([p, t]) => `<Override PartName="${X(p)}" ContentType="${t}"/>`).join("")}</Types>`);

    const zout = new JSZip();
    const order = ["[Content_Types].xml", "_rels/.rels"].concat([...out.keys()].filter((k) => k !== "[Content_Types].xml" && k !== "_rels/.rels"));
    for (const k of order) zout.file(k, out.get(k));
    const bytes = await zout.generateAsync({ type: "uint8array", compression: "DEFLATE", compressionOptions: { level: 6 } });
    const warnings = [...warn].map(([m, c]) => (c > 1 && !/\d+개/.test(m) ? `${m} (${c}곳)` : m));
    return { bytes, warnings };
  }

  (G.FxConv || (G.FxConv = {})).odp2pptx = odp2pptx;
  G.FxConv._odpInternals = { parseXml, geoEngine, svgPath, sniff };
})();
