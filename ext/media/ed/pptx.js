// 한장 에디터 — PowerPoint(.pptx) 편집기
// 원본 OOXML 을 제자리에서 고친다(JSZip + DOMParser). 손대지 않은 파트는 바이트 그대로 남는다.
// 그리기도 같은 XML 에서 직접 한다 → 화면과 XML 이 1:1 로 맞는다.
(function () {
  "use strict";
  const NS = {
    a: "http://schemas.openxmlformats.org/drawingml/2006/main",
    p: "http://schemas.openxmlformats.org/presentationml/2006/main",
    r: "http://schemas.openxmlformats.org/officeDocument/2006/relationships",
    pr: "http://schemas.openxmlformats.org/package/2006/relationships",
    ct: "http://schemas.openxmlformats.org/package/2006/content-types",
    p14: "http://schemas.microsoft.com/office/powerpoint/2010/main",
    mc: "http://schemas.openxmlformats.org/markup-compatibility/2006",
    c: "http://schemas.openxmlformats.org/drawingml/2006/chart",
    dgm: "http://schemas.openxmlformats.org/drawingml/2006/diagram",
    dsp: "http://schemas.microsoft.com/office/drawing/2008/diagram",
  };
  const RT = (s) => "http://schemas.openxmlformats.org/officeDocument/2006/relationships/" + s;
  const K = 96 / 914400;           // EMU → px
  const PT = 96 / 72;              // pt → px
  const FALLBACK = `"Malgun Gothic","맑은 고딕","Noto Sans KR","Noto Sans CJK KR",sans-serif`;
  const XMLDECL = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\r\n';
  const SVGNS = "http://www.w3.org/2000/svg";
  const CT = {
    slide: "application/vnd.openxmlformats-officedocument.presentationml.slide+xml",
    tableStyles: "application/vnd.openxmlformats-officedocument.presentationml.tableStyles+xml",
    rels: "application/vnd.openxmlformats-package.relationships+xml",
  };
  const MIME = { png: "image/png", jpg: "image/jpeg", jpeg: "image/jpeg", jpe: "image/jpeg", gif: "image/gif", bmp: "image/bmp", svg: "image/svg+xml", webp: "image/webp", ico: "image/x-icon" };
  // 브라우저가 바로 못 그리는 그림 — 오프라인 변환기(EMFJS·WMFJS·UTIF)로 SVG/PNG 로 바꿔 그린다
  const AV = { mp3: "audio/mpeg", wav: "audio/wav", m4a: "audio/mp4", aac: "audio/aac", ogg: "audio/ogg", oga: "audio/ogg", flac: "audio/flac", mp4: "video/mp4", m4v: "video/mp4", webm: "video/webm", mov: "video/quicktime", ogv: "video/ogg" };
  const CONV = { emf: "image/x-emf", wmf: "image/x-wmf", tif: "image/tiff", tiff: "image/tiff" };
  const MED2 = "{5C22544A-7EE6-4342-B048-85BDC9FD1C3A}";   // 보통 스타일 2 - 강조 1

  // ---------- XML 도우미 (접두사 대신 localName 으로 찾는다) ----------
  const kids = (e, n) => (e ? Array.from(e.children).filter((c) => !n || c.localName === n) : []);
  const kid = (e, n) => { if (!e) return null; for (const c of e.children) if (c.localName === n) return c; return null; };
  const path = (e, p) => { for (const n of p.split("/")) { e = kid(e, n); if (!e) return null; } return e; };
  const attr = (e, n, d) => (e && e.hasAttribute(n) ? e.getAttribute(n) : d);
  const num = (e, n, d) => { const v = attr(e, n, null); return v == null || v === "" || isNaN(+v) ? d : +v; };
  const ratt = (e, n) => (e ? e.getAttributeNS(NS.r, n) || null : null);
  const bool = (v) => v === "1" || v === "true" || v === "on";
  function mk(doc, qn, attrs, ...ch) {
    const pf = qn.split(":")[0];
    const e = doc.createElementNS(NS[pf], qn);
    for (const k in attrs || {}) if (attrs[k] != null) { if (k.startsWith("r:")) e.setAttributeNS(NS.r, k, String(attrs[k])); else e.setAttribute(k, String(attrs[k])); }
    for (const c of ch) if (c) e.append(c);
    return e;
  }
  const NSDECL = `xmlns:a="${NS.a}" xmlns:p="${NS.p}" xmlns:r="${NS.r}"`;
  function frag(doc, xml) {
    const d = new DOMParser().parseFromString(`<w ${NSDECL}>${xml}</w>`, "application/xml");
    if (d.getElementsByTagName("parsererror").length) throw new Error("XML 만들기 실패");
    return Array.from(d.documentElement.children).map((c) => doc.importNode(c, true));
  }
  function rename(doc, e, qn) { const n = mk(doc, qn); for (const a of Array.from(e.attributes)) n.setAttributeNS(a.namespaceURI, a.name, a.value); for (const c of Array.from(e.childNodes)) n.append(c.cloneNode(true)); return n; }
  const ORDER = {
    spPr: ["xfrm", "custGeom", "prstGeom", "noFill", "solidFill", "gradFill", "blipFill", "pattFill", "grpFill", "ln", "effectLst", "effectDag", "scene3d", "sp3d", "extLst"],
    ln: ["noFill", "solidFill", "gradFill", "pattFill", "prstDash", "custDash", "round", "bevel", "miter", "headEnd", "tailEnd", "extLst"],
    rPr: ["ln", "noFill", "solidFill", "gradFill", "blipFill", "pattFill", "grpFill", "effectLst", "effectDag", "highlight", "uLnTx", "uLn", "uFillTx", "uFill", "latin", "ea", "cs", "sym", "hlinkClick", "hlinkMouseOver", "rtl", "extLst"],
    pPr: ["lnSpc", "spcBef", "spcAft", "buClrTx", "buClr", "buSzTx", "buSzPct", "buSzPts", "buFontTx", "buFont", "buNone", "buAutoNum", "buChar", "buBlip", "tabLst", "defRPr", "extLst"],
    tcPr: ["lnL", "lnR", "lnT", "lnB", "lnTlToBr", "lnBlToTr", "cell3D", "noFill", "solidFill", "gradFill", "blipFill", "pattFill", "grpFill", "headers", "extLst"],
  };
  const FILLS = ["noFill", "solidFill", "gradFill", "blipFill", "pattFill", "grpFill"];
  function place(parent, node, order) {   // 스키마 순서대로 넣기
    const i = order.indexOf(node.localName);
    for (const c of parent.children) { const j = order.indexOf(c.localName); if (j > i) { parent.insertBefore(node, c); return node; } }
    parent.append(node); return node;
  }
  function setFill(parent, order, fillNode) { kids(parent).filter((c) => FILLS.includes(c.localName)).forEach((c) => c.remove()); if (fillNode) place(parent, fillNode, order); }
  function ensure(doc, parent, qn, order) { const ln = qn.split(":")[1]; return kid(parent, ln) || place(parent, mk(doc, qn), order); }
  function parseXml(s) {
    const d = new DOMParser().parseFromString(String(s).replace(/^﻿/, ""), "application/xml");
    if (d.getElementsByTagName("parsererror").length && !d.documentElement) return null;
    return d;
  }
  const ser = (d) => XMLDECL + new XMLSerializer().serializeToString(d).replace(/^<\?xml[^>]*\?>\s*/, "");
  const esc = (s) => String(s).replace(/&/g, "&amp;").replace(/</g, "&lt;").replace(/>/g, "&gt;").replace(/"/g, "&quot;");

  // ---------- 색 ----------
  const PRSTCLR = { black: "000000", white: "FFFFFF", red: "FF0000", green: "008000", blue: "0000FF", yellow: "FFFF00", gray: "808080", grey: "808080", darkGray: "A9A9A9", lightGray: "D3D3D3", orange: "FFA500", purple: "800080", navy: "000080", silver: "C0C0C0", cyan: "00FFFF", magenta: "FF00FF", ltGray: "D3D3D3", dkGray: "A9A9A9", brown: "A52A2A", pink: "FFC0CB", gold: "FFD700", maroon: "800000", olive: "808000", teal: "008080", lime: "00FF00" };
  function hex2rgb(h) { h = String(h || "000000").replace("#", ""); if (h.length === 3) h = h.split("").map((c) => c + c).join(""); const n = parseInt(h.slice(0, 6), 16) || 0; return { r: (n >> 16) & 255, g: (n >> 8) & 255, b: n & 255, a: 1 }; }
  function rgb2hsl(c) { const r = c.r / 255, g = c.g / 255, b = c.b / 255, mx = Math.max(r, g, b), mn = Math.min(r, g, b); let h = 0, s = 0; const l = (mx + mn) / 2; if (mx !== mn) { const d = mx - mn; s = l > 0.5 ? d / (2 - mx - mn) : d / (mx + mn); h = mx === r ? (g - b) / d + (g < b ? 6 : 0) : mx === g ? (b - r) / d + 2 : (r - g) / d + 4; h /= 6; } return { h, s, l }; }
  function hsl2rgb(h, s, l, a) {
    const f = (p, q, t) => { if (t < 0) t += 1; if (t > 1) t -= 1; if (t < 1 / 6) return p + (q - p) * 6 * t; if (t < 1 / 2) return q; if (t < 2 / 3) return p + (q - p) * (2 / 3 - t) * 6; return p; };
    let r, g, b; if (s === 0) r = g = b = l; else { const q = l < 0.5 ? l * (1 + s) : l + s - l * s, p = 2 * l - q; r = f(p, q, h + 1 / 3); g = f(p, q, h); b = f(p, q, h - 1 / 3); }
    return { r: r * 255, g: g * 255, b: b * 255, a };
  }
  const cl = (v, a = 0, b = 1) => Math.max(a, Math.min(b, v));
  const css = (c) => (!c ? "transparent" : c.a >= 1 ? `rgb(${Math.round(c.r)},${Math.round(c.g)},${Math.round(c.b)})` : `rgba(${Math.round(c.r)},${Math.round(c.g)},${Math.round(c.b)},${+c.a.toFixed(3)})`);
  const toHex = (c) => (c ? [c.r, c.g, c.b].map((v) => Math.round(cl(v, 0, 255)).toString(16).padStart(2, "0")).join("").toUpperCase() : null);
  const COLORTAGS = ["srgbClr", "schemeClr", "sysClr", "prstClr", "scrgbClr", "hslClr"];
  const colorChild = (e) => (e ? kids(e).find((c) => COLORTAGS.includes(c.localName)) || null : null);

  // ---------- 도형 기하 ----------
  // 기본 도형 모양은 공용(lib/fxshape.js)
  const { PRST, LINES } = window.FxShape;

  // custGeom 의 수식
  function guides(w, h, gdEls, vars) {
    const v = Object.assign({ w, h, l: 0, t: 0, r: w, b: h, hc: w / 2, vc: h / 2, wd2: w / 2, hd2: h / 2, wd3: w / 3, hd3: h / 3, wd4: w / 4, hd4: h / 4, wd5: w / 5, hd5: h / 5, wd6: w / 6, hd6: h / 6, wd8: w / 8, hd8: h / 8, wd10: w / 10, hd10: h / 10, wd12: w / 12, wd32: w / 32, ss: Math.min(w, h), ls: Math.max(w, h), ssd2: Math.min(w, h) / 2, ssd4: Math.min(w, h) / 4, ssd6: Math.min(w, h) / 6, ssd8: Math.min(w, h) / 8, ssd16: Math.min(w, h) / 16, ssd32: Math.min(w, h) / 32, cd2: 10800000, cd4: 5400000, cd8: 2700000, "3cd4": 16200000, "3cd8": 8100000, "5cd8": 13500000, "7cd8": 18900000 }, vars || {});
    const g = (x) => (x in v ? v[x] : +x || 0);
    const R = Math.PI / 10800000;
    for (const gd of gdEls) {
      const f = (gd.getAttribute("fmla") || "").trim().split(/\s+/), [op, x, y, z] = [f[0], g(f[1]), g(f[2]), g(f[3])];
      let r = 0;
      switch (op) {
        case "*/": r = z ? (x * y) / z : 0; break; case "+-": r = x + y - z; break; case "+/": r = z ? (x + y) / z : 0; break;
        case "?:": r = x > 0 ? y : z; break; case "abs": r = Math.abs(x); break; case "at2": r = Math.atan2(y, x) / R; break;
        case "cat2": r = x * Math.cos(Math.atan2(z, y)); break; case "cos": r = x * Math.cos(y * R); break; case "max": r = Math.max(x, y); break;
        case "min": r = Math.min(x, y); break; case "mod": r = Math.sqrt(x * x + y * y + z * z); break; case "pin": r = y < x ? x : y > z ? z : y; break;
        case "sat2": r = x * Math.sin(Math.atan2(z, y)); break; case "sin": r = x * Math.sin(y * R); break; case "sqrt": r = Math.sqrt(x); break;
        case "tan": r = x * Math.tan(y * R); break; case "val": r = x; break; default: r = 0;
      }
      v[gd.getAttribute("name")] = r;
    }
    return v;
  }
  function custPath(cg, wpx, hpx, wE, hE) {
    const av = guides(wE, hE, kids(kid(cg, "avLst"), "gd"));
    const v = guides(wE, hE, kids(kid(cg, "gdLst"), "gd"), av);
    const g = (x) => (x in v ? v[x] : +x || 0);
    const out = [];
    for (const p of kids(kid(cg, "pathLst"), "path")) {
      const pw = num(p, "w", 0) || wE, ph = num(p, "h", 0) || hE, sx = pw ? wpx / pw : 0, sy = ph ? hpx / ph : 0;
      let d = "", cx = 0, cy = 0, sx0 = 0, sy0 = 0;
      const pt = (e) => [g(e.getAttribute("x")) * sx, g(e.getAttribute("y")) * sy];
      for (const c of p.children) {
        const ps = kids(c, "pt").map(pt);
        if (c.localName === "moveTo" && ps[0]) { [cx, cy] = ps[0]; sx0 = cx; sy0 = cy; d += `M${cx} ${cy}`; }
        else if (c.localName === "lnTo" && ps[0]) { [cx, cy] = ps[0]; d += `L${cx} ${cy}`; }
        else if (c.localName === "cubicBezTo" && ps.length === 3) { d += `C${ps.map((q) => q.join(" ")).join(" ")}`; [cx, cy] = ps[2]; }
        else if (c.localName === "quadBezTo" && ps.length === 2) { d += `Q${ps.map((q) => q.join(" ")).join(" ")}`; [cx, cy] = ps[1]; }
        else if (c.localName === "arcTo") {
          const wr = g(c.getAttribute("wR")) * sx, hr = g(c.getAttribute("hR")) * sy, st = g(c.getAttribute("stAng")) / 60000 * Math.PI / 180, sw = g(c.getAttribute("swAng")) / 60000 * Math.PI / 180;
          const ox = cx - wr * Math.cos(st), oy = cy - hr * Math.sin(st);
          const seg = (a0, a1) => { const ex = ox + wr * Math.cos(a1), ey = oy + hr * Math.sin(a1); d += `A${wr} ${hr} 0 ${Math.abs(a1 - a0) > Math.PI ? 1 : 0} ${a1 > a0 ? 1 : 0} ${ex} ${ey}`; cx = ex; cy = ey; };
          if (Math.abs(sw) >= Math.PI * 1.999) { seg(st, st + sw / 2); seg(st + sw / 2, st + sw); } else if (sw) seg(st, st + sw);
        } else if (c.localName === "close") { d += "Z"; cx = sx0; cy = sy0; }
      }
      out.push({ d, fill: attr(p, "fill", "norm") !== "none", stroke: attr(p, "stroke", "1") !== "0" });
    }
    return out;
  }

  // ---------- 글머리 번호 ----------
  function roman(n) { const m = [[1000, "m"], [900, "cm"], [500, "d"], [400, "cd"], [100, "c"], [90, "xc"], [50, "l"], [40, "xl"], [10, "x"], [9, "ix"], [5, "v"], [4, "iv"], [1, "i"]]; let s = ""; for (const [v, r] of m) while (n >= v) { s += r; n -= v; } return s; }
  function autoNum(type, n) {
    type = type || "arabicPeriod";
    let s = String(n);
    if (type.startsWith("alphaLc")) s = String.fromCharCode(96 + ((n - 1) % 26) + 1);
    else if (type.startsWith("alphaUc")) s = String.fromCharCode(64 + ((n - 1) % 26) + 1);
    else if (type.startsWith("romanLc")) s = roman(n);
    else if (type.startsWith("romanUc")) s = roman(n).toUpperCase();
    else if (type.startsWith("circleNum")) return n <= 20 ? String.fromCharCode(0x2460 + n - 1) : `(${n})`;
    else if (type.startsWith("ea1Chs") || type.startsWith("hebrew")) s = String(n);
    if (/ParenBoth$/.test(type)) return `(${s})`;
    if (/ParenR$/.test(type)) return s + ")";
    if (/Plain$/.test(type)) return s;
    if (/Minus$/.test(type)) return `- ${s} -`;
    return s + ".";
  }
  const WINGDINGS = { "§": "■", "Ø": "➢", "ü": "✔", "q": "❑", "v": "❖", "n": "■", "l": "●", "Ÿ": "•", "à": "➔", "è": "➨", "ª": "◆", "o": "□", "p": "◆", "u": "◆", "w": "⬥", "ð": "➩", "û": "✗", "Ö": "➢" };

  window.FxEd = window.FxEd || {};
  window.FxEd.pptx = async function (input) {
    const Fx = window.Fx;
    // 「한장 뷰어」(보기 전용): 화면에서 발표 자료를 바꾸는 길을 모두 막는다. 보기·이동·확대·쇼·PDF·찾기만 남긴다.
    const VO = !!(input && input.viewOnly);
    await Fx.script("jszip.min.js");
    if (!document.getElementById("px-css")) { const l = document.createElement("link"); l.id = "px-css"; l.rel = "stylesheet"; l.href = Fx.media + "/ed/pptx.css"; document.head.append(l); }
    const zip = await JSZip.loadAsync(input.bytes);
    const texts = new Map(), parts = new Map(), changed = new Set();
    await Promise.all(Object.keys(zip.files).filter((n) => !zip.files[n].dir && /\.(xml|rels)$/i.test(n)).map(async (n) => { texts.set(n, await zip.file(n).async("string")); }));

    // ---------- 파트 저장소 ----------
    function D(p) { if (parts.has(p)) return parts.get(p); const t = texts.get(p); if (t == null) return null; const d = parseXml(t); parts.set(p, d); return d; }
    const exists = (p) => (parts.has(p) ? parts.get(p) != null : texts.has(p) || !!zip.file(p));
    function setDoc(p, d) { parts.set(p, d); changed.add(p); relCache.clear(); }
    function delPart(p) { parts.set(p, null); changed.add(p); relCache.clear(); }
    const touch = (p) => { changed.add(p); relCache.clear(); };
    function partStr(p) { const d = D(p); return d ? ser(d) : null; }
    const allNames = () => new Set([...Object.keys(zip.files), ...parts.keys(), ...texts.keys()]);
    function nextName(prefix, ext) { let m = 0; const re = new RegExp("^" + prefix.replace(/[.*+?^${}()|[\]\\]/g, "\\$&") + "(\\d+)" + ext.replace(".", "\\.") + "$", "i"); for (const n of allNames()) { const x = re.exec(n); if (x) m = Math.max(m, +x[1]); } return prefix + (m + 1) + ext; }

    // ---------- 관계(rels) ----------
    const relCache = new Map();
    const relsPath = (part) => { if (!part) return "_rels/.rels"; const i = part.lastIndexOf("/"); return part.slice(0, i + 1) + "_rels/" + part.slice(i + 1) + ".rels"; };
    function resolve(base, target) { if (target.startsWith("/")) return target.slice(1); const dir = base.split("/").slice(0, -1); for (const seg of target.split("/")) { if (seg === "..") dir.pop(); else if (seg !== "." && seg !== "") dir.push(seg); } return dir.join("/"); }
    function relTarget(from, to) { const a = from.split("/").slice(0, -1), b = to.split("/"); let i = 0; while (i < a.length && i < b.length - 1 && a[i] === b[i]) i++; return "../".repeat(a.length - i) + b.slice(i).join("/"); }
    function rels(part) {
      if (relCache.has(part)) return relCache.get(part);
      const m = new Map(), d = D(relsPath(part));
      if (d) for (const r of kids(d.documentElement, "Relationship")) {
        const ext = r.getAttribute("TargetMode") === "External", t = r.getAttribute("Target") || "";
        m.set(r.getAttribute("Id"), { id: r.getAttribute("Id"), type: r.getAttribute("Type") || "", target: t, ext, path: ext ? null : resolve(part, t), el: r });
      }
      relCache.set(part, m); return m;
    }
    const relOf = (part, type) => { for (const r of rels(part).values()) if (r.type.endsWith("/" + type) && !r.ext) return r.path; return null; };
    function relsDoc(part) {
      const rp = relsPath(part); let d = D(rp);
      if (!d) { d = parseXml(`<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="${NS.pr}"/>`); setDoc(rp, d); }
      return d;
    }
    function addRel(part, type, toPath, external) {
      const target = external ? toPath : relTarget(part, toPath);
      for (const r of rels(part).values()) if (r.type === type && (external ? r.target === toPath : r.path === toPath)) return r.id;
      const d = relsDoc(part); let mx = 0;
      for (const r of kids(d.documentElement, "Relationship")) { const m = /^rId(\d+)$/.exec(r.getAttribute("Id")); if (m) mx = Math.max(mx, +m[1]); }
      const id = "rId" + (mx + 1), e = d.createElementNS(NS.pr, "Relationship");
      e.setAttribute("Id", id); e.setAttribute("Type", type); e.setAttribute("Target", target); if (external) e.setAttribute("TargetMode", "External");
      d.documentElement.append(e); touch(relsPath(part)); return id;
    }
    function delRel(part, id) { const d = D(relsPath(part)); if (!d) return; for (const r of kids(d.documentElement, "Relationship")) if (r.getAttribute("Id") === id) r.remove(); touch(relsPath(part)); }
    // [Content_Types].xml — 없는 항목이 있어도 읽기는 rels 로만 하므로 견딘다
    const CTP = "[Content_Types].xml";
    function ctOf(p) {
      const d = D(CTP); if (!d) return null;
      for (const o of kids(d.documentElement, "Override")) if (o.getAttribute("PartName").replace(/^\//, "").toLowerCase() === p.toLowerCase()) return o.getAttribute("ContentType");
      const ext = p.split(".").pop().toLowerCase();
      for (const o of kids(d.documentElement, "Default")) if (o.getAttribute("Extension").toLowerCase() === ext) return o.getAttribute("ContentType");
      return null;
    }
    function addOverride(p, type) {
      const d = D(CTP); if (!d) return;
      if (kids(d.documentElement, "Override").some((o) => o.getAttribute("PartName").replace(/^\//, "") === p)) return;
      const e = d.createElementNS(NS.ct, "Override"); e.setAttribute("PartName", "/" + p); e.setAttribute("ContentType", type); d.documentElement.append(e); touch(CTP);
    }
    function delOverride(p) { const d = D(CTP); if (!d) return; for (const o of kids(d.documentElement, "Override")) if (o.getAttribute("PartName").replace(/^\//, "") === p) { o.remove(); touch(CTP); } }
    function ensureDefault(ext, type) {
      const d = D(CTP); if (!d) return;
      if (kids(d.documentElement, "Default").some((o) => o.getAttribute("Extension").toLowerCase() === ext)) return;
      const e = d.createElementNS(NS.ct, "Default"); e.setAttribute("Extension", ext); e.setAttribute("ContentType", type);
      const first = kid(d.documentElement, "Override"); d.documentElement.insertBefore(e, first); touch(CTP);
    }

    // ---------- 발표 문서 ----------
    const PRES = (() => { for (const r of rels("").values()) if (r.type.endsWith("/officeDocument")) return r.path; return "ppt/presentation.xml"; })();
    const presDoc = D(PRES);
    if (!presDoc) throw new Error("presentation.xml 이 없습니다");
    const presRoot = () => D(PRES).documentElement;
    const sz = path(presDoc.documentElement, "sldSz");
    let SW = num(sz, "cx", 9144000), SH = num(sz, "cy", 6858000);
    let W = SW * K, H = SH * K;

    function slideList() {
      if (masterMode) return masterList();
      const pr = presRoot(), rl = rels(PRES);
      return kids(kid(pr, "sldIdLst"), "sldId").map((s) => { const r = rl.get(ratt(s, "id")); return { el: s, id: s.getAttribute("id"), rid: ratt(s, "id"), path: r && r.path, hidden: false }; }).filter((s) => s.path && D(s.path));
    }
    let SL = slideList();
    let cur = 0;
    const curPath = () => (SL[cur] ? SL[cur].path : null);

    // ---------- 테마 · 문맥 ----------
    const themeCache = new Map();
    function theme(p) {
      if (themeCache.has(p)) return themeCache.get(p);
      const d = p && D(p), te = d && path(d.documentElement, "themeElements");
      const scheme = { dk1: "000000", lt1: "FFFFFF", dk2: "44546A", lt2: "E7E6E6", accent1: "4472C4", accent2: "ED7D31", accent3: "A5A5A5", accent4: "FFC000", accent5: "5B9BD5", accent6: "70AD47", hlink: "0563C1", folHlink: "954F72" };
      for (const c of kids(kid(te, "clrScheme"))) { const x = c.firstElementChild; if (x) scheme[c.localName] = x.localName === "sysClr" ? attr(x, "lastClr", x.getAttribute("val") === "window" ? "FFFFFF" : "000000") : attr(x, "val", "000000"); }
      const font = (f) => { const ea = attr(kid(f, "ea"), "typeface", "") || attr(kids(f, "font").find((x) => x.getAttribute("script") === "Hang"), "typeface", ""); return { latin: attr(kid(f, "latin"), "typeface", ""), ea }; };
      const fs = kid(te, "fontScheme"), fm = kid(te, "fmtScheme");
      const T = { scheme, major: font(kid(fs, "majorFont")), minor: font(kid(fs, "minorFont")), fills: kids(kid(fm, "fillStyleLst")), lines: kids(kid(fm, "lnStyleLst")), effects: kids(kid(fm, "effectStyleLst")), bgs: kids(kid(fm, "bgFillStyleLst")) };
      themeCache.set(p, T); return T;
    }
    function slideCtx(sp) {
      if (/slide(Layout|Master)s?\//.test(sp || "")) {   // 마스터 보기: 레이아웃·마스터를 슬라이드처럼
        const isM = /slideMaster/.test(sp), mas = isM ? sp : relOf(sp, "slideMaster"), th = mas ? relOf(mas, "theme") : null;
        const sroot = D(sp).documentElement, mroot = mas && D(mas) ? D(mas).documentElement : null;
        const clrMap = { bg1: "lt1", tx1: "dk1", bg2: "lt2", tx2: "dk2" };
        const cm = kid(mroot, "clrMap"); if (cm) for (const a of Array.from(cm.attributes)) clrMap[a.name] = a.value;
        if (!isM) { const o = path(sroot, "clrMapOvr/overrideClrMapping"); if (o) for (const a of Array.from(o.attributes)) clrMap[a.name] = a.value; }
        return { part: sp, slide: sp, layout: null, master: mas, T: theme(th), clrMap, sroot, lroot: null, mroot, layoutTree: null, masterTree: isM ? null : path(mroot, "cSld/spTree"), txStyles: kid(mroot, "txStyles"), slideNo: 0, layer: "slide" };
      }
      const lay = relOf(sp, "slideLayout"), mas = lay ? relOf(lay, "slideMaster") : null, th = mas ? relOf(mas, "theme") : null;
      const sroot = D(sp).documentElement, lroot = lay && D(lay) ? D(lay).documentElement : null, mroot = mas && D(mas) ? D(mas).documentElement : null;
      const clrMap = { bg1: "lt1", tx1: "dk1", bg2: "lt2", tx2: "dk2" };
      const cm = kid(mroot, "clrMap"); if (cm) for (const a of Array.from(cm.attributes)) clrMap[a.name] = a.value;
      for (const r of [lroot, sroot]) { const o = path(r, "clrMapOvr/overrideClrMapping"); if (o) for (const a of Array.from(o.attributes)) clrMap[a.name] = a.value; }
      const idx = SL.findIndex((s) => s.path === sp);
      return { part: sp, slide: sp, layout: lay, master: mas, T: theme(th), clrMap, sroot, lroot, mroot, layoutTree: path(lroot, "cSld/spTree"), masterTree: path(mroot, "cSld/spTree"), txStyles: kid(mroot, "txStyles"), slideNo: idx + 1, layer: "slide" };
    }
    function colorOf(c, x) {
      if (!c) return null;
      if (!COLORTAGS.includes(c.localName)) c = colorChild(c);
      if (!c) return null;
      let col;
      const v = c.getAttribute("val");
      switch (c.localName) {
        case "srgbClr": col = hex2rgb(v); break;
        case "schemeClr": if (v === "phClr") { col = x.ph ? Object.assign({}, x.ph) : hex2rgb("000000"); } else { const m = x.clrMap[v] || v; col = hex2rgb(x.T.scheme[m] || x.T.scheme[v] || "000000"); } break;
        case "sysClr": col = hex2rgb(attr(c, "lastClr", v === "window" ? "FFFFFF" : "000000")); break;
        case "prstClr": col = hex2rgb(PRSTCLR[v] || "000000"); break;
        case "scrgbClr": { const g = (n) => { const l = num(c, n, 0) / 100000; return 255 * (l <= 0.0031308 ? l * 12.92 : 1.055 * Math.pow(l, 1 / 2.4) - 0.055); }; col = { r: g("r"), g: g("g"), b: g("b"), a: 1 }; break; }
        case "hslClr": col = hsl2rgb(num(c, "hue", 0) / 21600000, num(c, "sat", 0) / 100000, num(c, "lum", 0) / 100000, 1); break;
        default: return null;
      }
      for (const m of c.children) {
        const t = num(m, "val", 0) / 100000;
        const hs = () => rgb2hsl(col), back = (h) => { const a = col.a; col = hsl2rgb(h.h, cl(h.s), cl(h.l), a); };
        switch (m.localName) {
          case "alpha": col.a = t; break; case "alphaMod": col.a *= t; break; case "alphaOff": col.a = cl(col.a + t); break;
          case "lumMod": { const h = hs(); h.l *= t; back(h); break; } case "lumOff": { const h = hs(); h.l += t; back(h); break; }
          case "satMod": { const h = hs(); h.s *= t; back(h); break; } case "satOff": { const h = hs(); h.s += t; back(h); break; }
          case "hueOff": { const h = hs(); h.h = (h.h + num(m, "val", 0) / 21600000 + 1) % 1; back(h); break; }
          case "hueMod": { const h = hs(); h.h = (h.h * t) % 1; back(h); break; }
          case "tint": col = { r: col.r + (255 - col.r) * (1 - t), g: col.g + (255 - col.g) * (1 - t), b: col.b + (255 - col.b) * (1 - t), a: col.a }; break;
          case "shade": col = { r: col.r * t, g: col.g * t, b: col.b * t, a: col.a }; break;
          case "comp": { const h = hs(); h.h = (h.h + 0.5) % 1; back(h); break; }
          case "inv": col = { r: 255 - col.r, g: 255 - col.g, b: 255 - col.b, a: col.a }; break;
          case "gray": { const g = 0.3 * col.r + 0.59 * col.g + 0.11 * col.b; col = { r: g, g, b: g, a: col.a }; break; }
        }
      }
      return col;
    }
    // 채우기: {t:'none'|'solid'|'grad'|'img'} 또는 null(지정 없음)
    function fillOf(parent, x) {
      if (!parent) return null;
      const f = kids(parent).find((c) => FILLS.includes(c.localName)) || (FILLS.includes(parent.localName) ? parent : null);
      if (!f) return null;
      switch (f.localName) {
        case "noFill": return { t: "none" };
        case "solidFill": return { t: "solid", c: colorOf(f, x) || hex2rgb("000000") };
        case "gradFill": {
          const stops = kids(kid(f, "gsLst"), "gs").map((g) => ({ pos: num(g, "pos", 0) / 100000, c: colorOf(g, x) || hex2rgb("000000") })).sort((a, b) => a.pos - b.pos);
          const lin = kid(f, "lin"), pth = kid(f, "path");
          return stops.length ? { t: "grad", stops, ang: lin ? num(lin, "ang", 0) / 60000 : 90, radial: !!pth && !lin } : null;
        }
        case "blipFill": { const b = kid(f, "blip"); const id = ratt(b, "embed"); const r = id && rels(x.part).get(id); return { t: "img", path: r ? r.path : null, src: kid(f, "srcRect"), blip: b, alpha: num(path(b || f, "alphaModFix"), "amt", 100000) / 100000 }; }
        case "pattFill": { const fg = colorOf(kid(f, "fgClr"), x) || hex2rgb("000000"), bg = colorOf(kid(f, "bgClr"), x) || hex2rgb("FFFFFF"); return { t: "solid", c: { r: (fg.r + bg.r * 2) / 3, g: (fg.g + bg.g * 2) / 3, b: (fg.b + bg.b * 2) / 3, a: 1 } }; }
        case "grpFill": return x.grpFill || null;
      }
      return null;
    }
    function styleRef(st, name, x) { const r = kid(st, name); if (!r) return null; return { idx: num(r, "idx", 0), c: colorOf(r, x) }; }
    function themeFill(idx, ph, x) {
      if (!idx) return { t: "none" };
      const lst = idx >= 1001 ? x.T.bgs : x.T.fills, e = lst[(idx >= 1001 ? idx - 1001 : idx - 1)];
      if (!e) return ph ? { t: "solid", c: ph } : null;
      return fillOf(e, Object.assign({}, x, { ph, part: relOf(x.master, "theme") || x.part }));
    }
    function lineOf(ln, x, base) {
      const L = Object.assign({ fill: null, w: 9525, dash: "solid", head: null, tail: null }, base || {});
      if (!ln) return base ? L : null;
      if (ln.hasAttribute("w")) L.w = num(ln, "w", 9525);
      const f = fillOf(ln, x); if (f) L.fill = f;
      const pd = kid(ln, "prstDash"); if (pd) L.dash = attr(pd, "val", "solid");
      const he = kid(ln, "headEnd"), te = kid(ln, "tailEnd");
      if (he) L.head = { type: attr(he, "type", "none"), w: attr(he, "w", "med"), len: attr(he, "len", "med") };
      if (te) L.tail = { type: attr(te, "type", "none"), w: attr(te, "w", "med"), len: attr(te, "len", "med") };
      return L;
    }

    // ---------- 자리 표시자 상속 ----------
    const NVS = ["nvSpPr", "nvPicPr", "nvGraphicFramePr", "nvCxnSpPr", "nvGrpSpPr"];
    function nvOf(n) { for (const c of n.children) if (NVS.includes(c.localName)) return c; return null; }
    function phOf(n) { const ph = path(nvOf(n), "nvPr/ph"); return ph ? { type: ph.getAttribute("type") || "body", idx: ph.getAttribute("idx"), el: ph } : null; }
    const normPh = (t) => (t === "ctrTitle" ? "title" : ["subTitle", "obj", "body", "tbl", "chart", "clipArt", "dgm", "media", "pic"].includes(t) ? "body" : t);
    function findPh(tree, ph, master) {
      if (!tree || !ph) return null;
      const all = [];
      for (const n of tree.children) { const q = phOf(n); if (q) all.push({ n, ph: q }); }
      if (!master && ph.idx != null) { const m = all.find((a) => a.ph.idx === ph.idx); if (m) return m.n; }
      let m = all.find((a) => a.ph.type === ph.type); if (m) return m.n;
      m = all.find((a) => normPh(a.ph.type) === normPh(ph.type)); return m ? m.n : null;
    }
    function phChain(n, x) {
      const ph = phOf(n); if (!ph) return null;
      let lsp = null, msp = null;
      if (x.layer === "slide") { lsp = findPh(x.layoutTree, ph, false); msp = findPh(x.masterTree, lsp ? phOf(lsp) : ph, true); }
      else if (x.layer === "layout") msp = findPh(x.masterTree, ph, true);
      return { ph, lsp, msp };
    }
    function xfEl(n, create) {
      const ln = n.localName;
      if (ln === "graphicFrame") { let e = kid(n, "xfrm"); if (!e && create) { e = mk(n.ownerDocument, "p:xfrm"); n.insertBefore(e, kid(n, "graphic")); } return e; }
      const pr = kid(n, ln === "grpSp" ? "grpSpPr" : "spPr"); if (!pr) return null;
      let e = kid(pr, "xfrm"); if (!e && create) { e = mk(n.ownerDocument, "a:xfrm"); pr.insertBefore(e, pr.firstElementChild); } return e;
    }
    function readXf(e) {
      if (!e) return null;
      const o = kid(e, "off"), s = kid(e, "ext"); if (!o && !s) return null;
      return { x: num(o, "x", 0), y: num(o, "y", 0), w: num(s, "cx", 0), h: num(s, "cy", 0), rot: num(e, "rot", 0) / 60000, flipH: bool(attr(e, "flipH", "0")), flipV: bool(attr(e, "flipV", "0")), chX: num(kid(e, "chOff"), "x", 0), chY: num(kid(e, "chOff"), "y", 0), chW: num(kid(e, "chExt"), "cx", 0), chH: num(kid(e, "chExt"), "cy", 0) };
    }
    const inner = (n) => { if (n.localName !== "AlternateContent") return [n]; const out = []; for (const b of n.children) for (const c of b.children) out.push(c); return out; };
    const pickAC = (n) => { const fb = kid(n, "Fallback"), ch = kid(n, "Choice"); const b = (fb && fb.firstElementChild) ? fb : ch; return b ? b.firstElementChild : null; };
    function rectOf(n, x) {
      if (n.localName === "AlternateContent") { const i = pickAC(n); return i ? rectOf(i, x) : null; }
      const r = readXf(xfEl(n, false)); if (r) return r;
      const ch = phChain(n, x); if (!ch) return null;
      for (const s of [ch.lsp, ch.msp]) if (s) { const q = readXf(xfEl(s, false)); if (q) return q; }
      return null;
    }

    // ---------- 글 스타일 ----------
    function mergeR(acc, rPr, x) {
      if (!rPr) return acc;
      for (const k of ["sz", "b", "i", "u", "strike", "baseline", "cap", "spc"]) if (rPr.hasAttribute(k)) acc[k] = rPr.getAttribute(k);
      const f = kids(rPr).find((c) => FILLS.includes(c.localName));
      if (f) { if (f.localName === "noFill") acc.color = { r: 0, g: 0, b: 0, a: 0 }; else if (f.localName === "solidFill") acc.color = colorOf(f, x); else if (f.localName === "gradFill") { const g = path(f, "gsLst/gs"); acc.color = colorOf(g, x); } }
      const lt = kid(rPr, "latin"), ea = kid(rPr, "ea"), hl = kid(rPr, "highlight");
      if (lt && lt.getAttribute("typeface")) acc.latin = lt.getAttribute("typeface");
      if (ea && ea.getAttribute("typeface")) acc.ea = ea.getAttribute("typeface");
      if (hl) acc.hl = colorOf(hl, x);
      return acc;
    }
    function spcOf(e) { if (!e) return null; const p = kid(e, "spcPct"), t = kid(e, "spcPts"); return p ? { pct: num(p, "val", 100000) / 100000 } : t ? { pts: num(t, "val", 0) / 100 } : null; }
    function mergeP(acc, pPr, x) {
      if (!pPr) return acc;
      for (const k of ["marL", "indent", "algn", "rtl"]) if (pPr.hasAttribute(k)) acc[k] = pPr.getAttribute(k);
      const ls = spcOf(kid(pPr, "lnSpc")), sb = spcOf(kid(pPr, "spcBef")), sa = spcOf(kid(pPr, "spcAft"));
      if (ls) acc.lnSpc = ls; if (sb) acc.spcBef = sb; if (sa) acc.spcAft = sa;
      for (const c of pPr.children) {
        switch (c.localName) {
          case "buNone": acc.bu = null; break;
          case "buChar": acc.bu = { ch: c.getAttribute("char") || "•" }; break;
          case "buAutoNum": acc.bu = { auto: c.getAttribute("type"), start: num(c, "startAt", 1) }; break;
          case "buBlip": { const id = ratt(kid(c, "blip"), "embed"); let part = null; for (const [pp2, dd] of parts) if (dd === c.ownerDocument) { part = pp2; break; } const r = id && part ? rels(part).get(id) : null; acc.bu = { ch: "•", img: r && r.path }; break; }
          case "buFont": acc.buFont = c.getAttribute("typeface"); break; case "buFontTx": acc.buFont = null; break;
          case "buClr": acc.buClr = colorOf(c, x); break; case "buClrTx": acc.buClr = null; break;
          case "buSzPct": acc.buSz = num(c, "val", 100000) / 100000; break; case "buSzTx": acc.buSz = 1; break;
          case "defRPr": mergeR(acc.r, c, x); break;
        }
      }
      return acc;
    }
    // 이 도형의 글 상속 사슬
    function textStyle(n, x) {
      const st = { lists: [], fontRef: null, own: null, bodyPrs: [] };
      const ph = x.layer === "slide" || x.layer === "layout" ? phChain(n, x) : phOf(n) ? { ph: phOf(n) } : null;
      const dts = kid(presRoot(), "defaultTextStyle");
      if (ph) {
        const t = normPh(ph.ph.type);
        st.lists.push(dts, kid(x.txStyles, t === "title" ? "titleStyle" : ["dt", "ftr", "sldNum", "hdr"].includes(t) ? "otherStyle" : "bodyStyle"));
        if (ph.msp) { st.lists.push(path(ph.msp, "txBody/lstStyle")); st.bodyPrs.push(path(ph.msp, "txBody/bodyPr")); }
        if (ph.lsp) { st.lists.push(path(ph.lsp, "txBody/lstStyle")); st.bodyPrs.push(path(ph.lsp, "txBody/bodyPr")); }
        st.ph = ph;
      } else st.lists.push(x.layer === "slide" ? dts : kid(x.txStyles, "otherStyle") || dts);
      const fr = path(n, "style/fontRef");
      if (fr) st.fontRef = { c: colorOf(fr, x), font: fr.getAttribute("idx") };
      st.own = path(n, "txBody/lstStyle");
      return st;
    }
    function paraProps(st, lvl, pPr, x) {
      const acc = { r: {} };
      for (const ls of st.lists) if (ls) { mergeP(acc, kid(ls, "defPPr"), x); mergeP(acc, kid(ls, `lvl${lvl}pPr`), x); }
      if (st.fontRef) { if (st.fontRef.c) acc.r.color = st.fontRef.c; if (st.fontRef.font === "major") { acc.r.latin = "+mj-lt"; acc.r.ea = "+mj-ea"; } else if (st.fontRef.font === "minor") { acc.r.latin = "+mn-lt"; acc.r.ea = "+mn-ea"; } }
      if (st.tc) Object.assign(acc.r, st.tc);
      if (st.own) { mergeP(acc, kid(st.own, "defPPr"), x); mergeP(acc, kid(st.own, `lvl${lvl}pPr`), x); }
      mergeP(acc, pPr, x);
      return acc;
    }
    function fontName(n, x) {
      if (!n) return null;
      if (n === "+mj-lt") return x.T.major.latin; if (n === "+mn-lt") return x.T.minor.latin;
      if (n === "+mj-ea") return x.T.major.ea; if (n === "+mn-ea") return x.T.minor.ea;
      if (n.startsWith("+")) return null; return n;
    }
    function family(rp, x) {
      const l = fontName(rp.latin || "+mn-lt", x), e = fontName(rp.ea || "+mn-ea", x);
      const list = []; for (const f of [l, e]) if (f && !list.includes(f)) list.push(f);
      return list.map((f) => `"${f.replace(/"/g, "")}"`).concat([FALLBACK]).join(",");
    }
    function styleRun(span, rp, x, scale) {
      let px = (+(rp.sz || 1800) / 100) * PT * scale;
      const s = span.style;
      if (rp.baseline && +rp.baseline) { s.verticalAlign = +rp.baseline > 0 ? "super" : "sub"; px *= 0.67; }
      s.fontSize = px.toFixed(2) + "px";
      s.fontWeight = bool(rp.b) ? "bold" : "normal";
      s.fontStyle = bool(rp.i) ? "italic" : "normal";
      const deco = []; if (rp.u && rp.u !== "none") deco.push("underline"); if (rp.strike && rp.strike !== "noStrike") deco.push("line-through");
      s.textDecoration = deco.join(" ") || "none";
      s.color = css(rp.color || hex2rgb("000000"));
      s.fontFamily = family(rp, x);
      if (rp.cap === "all") s.textTransform = "uppercase"; else if (rp.cap === "small") s.fontVariant = "small-caps";
      if (rp.spc && +rp.spc) s.letterSpacing = ((+rp.spc / 100) * PT * scale).toFixed(2) + "px";
      if (rp.hl) s.backgroundColor = css(rp.hl);
      return px;
    }
    // 하이퍼링크 → "#슬라이드경로" · "ppaction://…" · 바깥 주소
    function linkOf(h, x) {
      if (!h) return null;
      const act = attr(h, "action", ""), id = ratt(h, "id"), r = id && x && x.part ? rels(x.part).get(id) : null;
      if (/hlinksldjump/.test(act)) return r && r.path ? "#" + r.path : null;
      if (act && /^ppaction:/.test(act)) return act;
      if (r) return r.ext ? r.target : "#" + r.path;
      return null;
    }
    const RUNLIKE = (c) => c.localName === "r" || c.localName === "fld";
    // DOM 문단 → 조각(글·줄바꿈) — 그릴 때와 읽어 들일 때 같은 함수
    function collect(nodes) {
      const segs = [];
      const walk = (n, r, o) => {
        if (n.nodeType === 3) { const t = n.data.replace(/\u00a0/g, " ").replace(/\u200b/g, "").replace(/\r/g, ""); t.split(/\n|\v/).forEach((q, k) => { if (k) segs.push({ br: 1, r, o }); if (q) segs.push({ t: q, r, o }); }); return; }
        if (n.nodeType !== 1) return;
        if (n.classList.contains("px-bu")) return;
        if (n.tagName === "BR") { segs.push({ br: 1, r, o }); return; }
        let r2 = r, o2 = o;
        if (n.dataset.r != null) r2 = n.dataset.r;
        if (n.dataset.o) o2 = Object.assign({}, o || {}, JSON.parse(n.dataset.o));
        for (const ch of n.childNodes) walk(ch, r2, o2);
      };
      nodes.forEach((n) => walk(n, null, null));
      if (segs.length && segs[segs.length - 1].br) segs.pop();
      const out = [];
      for (const s of segs) { const p = out[out.length - 1]; if (p && !p.br && !s.br && p.r === s.r && JSON.stringify(p.o) === JSON.stringify(s.o)) p.t += s.t; else out.push(Object.assign({}, s)); }
      return out;
    }
    // 글 상자 그리기 → { wrap, inner }
    function drawText(txBody, st, x, box, opts) {
      const B = {}; let autofit = null;
      for (const bp of st.bodyPrs.concat([txBody && kid(txBody, "bodyPr")])) {
        if (!bp) continue;
        for (const a of Array.from(bp.attributes)) B[a.name] = a.value;
        const af = kids(bp).find((c) => ["normAutofit", "spAutoFit", "noAutofit"].includes(c.localName)); if (af) autofit = af;
      }
      const ins = (k, d) => num({ hasAttribute: (n) => n in B, getAttribute: (n) => B[n] }, k, d) * K;
      const wrap = document.createElement("div"); wrap.className = "px-tx";
      const s = wrap.style;
      s.left = box.x + "px"; s.top = box.y + "px"; s.width = box.w + "px"; s.height = box.h + "px";
      s.padding = `${ins("tIns", 45720)}px ${ins("rIns", 91440)}px ${ins("bIns", 45720)}px ${ins("lIns", 91440)}px`;
      const anchor = B.anchor || "t";
      s.justifyContent = anchor === "ctr" ? "center" : anchor === "b" ? "flex-end" : "flex-start";
      if (B.vert && B.vert !== "horz") { s.writingMode = "vertical-rl"; s.alignItems = anchor === "ctr" ? "center" : anchor === "b" ? "flex-start" : "flex-end"; s.justifyContent = "flex-start"; }
      let scale = 1, lnRed = 0;
      if (autofit && autofit.localName === "normAutofit") { scale = num(autofit, "fontScale", 100000) / 100000; lnRed = num(autofit, "lnSpcReduction", 0) / 100000; }
      const inn = renderParas(txBody, st, x, scale, lnRed, opts);
      inn.style.whiteSpace = B.wrap === "none" ? "pre" : "pre-wrap";
      if (B.wrap === "none") { inn.style.width = "max-content"; if (anchor !== "t") {} }
      wrap.append(inn);
      wrap.__info = { B, autofit, scale, lnRed };
      return { wrap, inner: inn };
    }
    function hasText(txBody) { if (!txBody) return false; for (const t of txBody.getElementsByTagNameNS(NS.a, "t")) if (t.textContent) return true; return false; }
    function promptFor(st) {
      const t = st.ph ? st.ph.ph.type : "body";
      if (st.ph && st.ph.lsp && attr(phOf(st.ph.lsp).el, "hasCustomPrompt", "0") === "1") { const tx = path(st.ph.lsp, "txBody"); if (hasText(tx)) return tx; }
      return { prompt: t === "title" || t === "ctrTitle" ? "제목을 입력하십시오" : t === "subTitle" ? "부제목을 입력하십시오" : t === "pic" ? "그림" : t === "tbl" ? "표" : t === "chart" ? "차트" : ["dt", "ftr", "sldNum"].includes(t) ? "" : "텍스트를 입력하십시오" };
    }
    function renderParas(txBody, st, x, scale, lnRed, opts) {
      const inn = document.createElement("div"); inn.className = "px-text";
      let ps = txBody ? kids(txBody, "p") : [];
      let prompt = false;
      if (opts && opts.prompt && st.ph && !hasText(txBody)) {
        const pr = promptFor(st);
        if (pr.prompt != null) { if (!pr.prompt) return inn; prompt = pr.prompt; } else ps = kids(pr, "p");
        if (pr.prompt == null) prompt = true;
        inn.classList.add("px-prompt");
      }
      if (!ps.length && !prompt) ps = [];
      const counters = {};
      if (typeof prompt === "string") ps = [null];
      ps.forEach((p, pi) => {
        const pPr = p && kid(p, "pPr"), lvl = Math.min(8, num(pPr, "lvl", 0)) + 1;
        const pp = paraProps(st, lvl, pPr, x);
        const pd = document.createElement("div"); pd.className = "px-p"; if (!prompt) pd.dataset.p = pi;
        const ps2 = pd.style;
        ps2.textAlign = { l: "left", ctr: "center", r: "right", just: "justify", dist: "justify", justLow: "justify", thaiDist: "justify" }[pp.algn] || "left";
        const marL = num({ hasAttribute: (k) => k in pp, getAttribute: (k) => pp[k] }, "marL", 0) * K, ind = +(pp.indent || 0) * K;
        ps2.paddingLeft = marL + "px"; ps2.textIndent = ind + "px";
        const items = p ? kids(p).filter((c) => RUNLIKE(c) || c.localName === "br") : [];
        const runs = p ? kids(p).filter(RUNLIKE) : [];
        const firstR = Object.assign({}, pp.r); mergeR(firstR, items.length ? kid(items.find(RUNLIKE) || items[0], "rPr") : p && kid(p, "endParaRPr"), x);
        const fpx = (+(firstR.sz || 1800) / 100) * PT * scale;
        ps2.fontSize = fpx + "px";
        if (pp.lnSpc && pp.lnSpc.pct != null) ps2.lineHeight = String(Math.max(0.5, pp.lnSpc.pct - lnRed) * 1.2);
        else if (pp.lnSpc && pp.lnSpc.pts != null) ps2.lineHeight = (pp.lnSpc.pts * PT * scale) + "px";
        else ps2.lineHeight = String(1.2 * (1 - lnRed));
        const sp = (v) => (!v ? 0 : v.pts != null ? v.pts * PT * scale : v.pct * fpx * 1.2);
        if (pi > 0) ps2.marginTop = sp(pp.spcBef) + "px";
        ps2.marginBottom = sp(pp.spcAft) + "px";
        const txt = p ? kids(p).some((c) => RUNLIKE(c) && kid(c, "t") && kid(c, "t").textContent) : !!prompt;
        // 글머리
        if (pp.bu && txt) {
          let ch;
          if (pp.bu.auto) { const key = lvl + "|" + pp.bu.auto; Object.keys(counters).forEach((k) => { if (+k.split("|")[0] > lvl) delete counters[k]; }); counters[key] = counters[key] ? counters[key] + 1 : pp.bu.start; Object.keys(counters).forEach((k) => { if (+k.split("|")[0] === lvl && k !== key) delete counters[k]; }); ch = autoNum(pp.bu.auto, counters[key]); }
          else { ch = pp.bu.ch; if (pp.buFont && /wingdings|symbol/i.test(pp.buFont)) ch = WINGDINGS[ch] || (pp.buFont.match(/symbol/i) && ch === "·" ? "•" : "•"); }
          const b = document.createElement("span"); b.className = "px-bu"; b.contentEditable = "false"; b.textContent = ch;
          if (pp.bu.img) { b.textContent = ""; const im = document.createElement("img"); im.className = "px-buimg"; const hh = fpx * (pp.buSz || 1) * 0.8; im.style.width = im.style.height = hh + "px"; setImg(pp.bu.img, (u) => { if (u) im.src = u; else b.textContent = "•"; }); b.append(im); }
          const bs = b.style; bs.fontSize = (fpx * (pp.buSz || 1)) + "px"; bs.color = css(pp.buClr || firstR.color || hex2rgb("000000"));
          bs.fontFamily = pp.buFont && !/wingdings|symbol/i.test(pp.buFont) && !pp.bu.auto ? `"${pp.buFont}",${FALLBACK}` : family(firstR, x);
          if (ind < 0) bs.minWidth = -ind + "px"; else bs.marginRight = "0.4em";
          pd.append(b);
        } else if (!txt) counters.length = 0;
        if (typeof prompt === "string") {
          const sp2 = document.createElement("span"); styleRun(sp2, firstR, x, scale); sp2.textContent = prompt; pd.append(sp2);
        } else if (!items.length) {
          const e = document.createElement("span"); e.dataset.r = "e"; styleRun(e, firstR, x, scale); e.append(document.createElement("br")); pd.append(e);
        } else {
          let lastBr = false;
          for (const it of items) {
            const rp = Object.assign({}, pp.r); mergeR(rp, kid(it, "rPr"), x);
            if (it.localName === "br") { const br = document.createElement("br"); pd.append(br); lastBr = true; continue; }
            lastBr = false;
            const span = document.createElement("span"); span.dataset.r = runs.indexOf(it);
            styleRun(span, rp, x, scale);
            let t = kid(it, "t") ? kid(it, "t").textContent : "";
            if (it.localName === "fld") { span.classList.add("px-fld"); const ty = attr(it, "type", ""); if (ty === "slidenum" && x.slideNo > 0) t = String(x.slideNo); }
            const hl = linkOf(path(it, "rPr/hlinkClick"), x);
            if (hl) { span.dataset.link = hl; span.classList.add("px-link"); span.style.color = css(hex2rgb(x.T.scheme.hlink || "0563C1")); span.style.textDecoration = "underline"; span.title = hl[0] === "#" ? "슬라이드로 이동" : hl; }
            span.textContent = t; span.__rp = rp; span.__run = it;
            pd.append(span);
          }
          if (lastBr) { const e = document.createElement("span"); e.dataset.r = "e"; const rp = Object.assign({}, pp.r); mergeR(rp, kid(p, "endParaRPr"), x); styleRun(e, rp, x, scale); e.append(document.createElement("br")); pd.append(e); }
        }
        if (!prompt) pd.__sig = JSON.stringify(collect(Array.from(pd.childNodes)));
        pd.__fs = fpx;
        inn.append(pd);
      });
      if (prompt) inn.querySelectorAll("span").forEach((s) => (s.style.color = "#8a8a8a"));
      return inn;
    }

    // ---------- 그림(미디어) ----------
    const urlP = new Map(), urlReady = new Map();
    function mediaUrl(p) {
      if (!urlP.has(p)) urlP.set(p, (async () => {
        const f = zip.file(p); if (!f) return null;
        const ext = p.split(".").pop().toLowerCase(), mime = MIME[ext] || AV[ext];
        let blob = null;
        if (mime) blob = new Blob([await f.async("uint8array")], { type: mime });
        else if (CONV[ext]) { try { blob = await convImage(ext, await f.async("uint8array")); } catch (e) { Fx.L(`그림 변환 실패 ${p} ${e.message}`); } }
        if (!blob) return null;
        const u = URL.createObjectURL(blob); urlReady.set(p, u); return u;
      })());
      return urlP.get(p);
    }
    // EMF·WMF → SVG, TIFF → PNG (전부 웹뷰 안에서, 바깥 요청 없음)
    async function convImage(ext, bytes) {
      const buf = bytes.buffer.slice(bytes.byteOffset, bytes.byteOffset + bytes.byteLength);
      if (ext === "tif" || ext === "tiff") {
        if (!window.pako) await Fx.script("pako_inflate.min.js");   // deflate(압축 8 · 32946) TIFF
        await Fx.script("utif.js");
        const ifds = UTIF.decode(buf); if (!ifds.length) throw new Error("TIFF 쪽 없음");
        UTIF.decodeImage(buf, ifds[0]);
        const rgba = UTIF.toRGBA8(ifds[0]), w = ifds[0].width, h = ifds[0].height;
        const c = document.createElement("canvas"); c.width = w; c.height = h;
        c.getContext("2d").putImageData(new ImageData(new Uint8ClampedArray(rgba.buffer, rgba.byteOffset, w * h * 4), w, h), 0, 0);
        return await new Promise((ok) => c.toBlob(ok, "image/png"));
      }
      const dv = new DataView(buf);
      let svg, w, h;
      if (ext === "emf") {
        await Fx.script("emfjs.min.js"); if (window.EMFJS && EMFJS.loggingEnabled) EMFJS.loggingEnabled(false);
        const l = dv.getInt32(8, true), t = dv.getInt32(12, true), r = dv.getInt32(16, true), b = dv.getInt32(20, true);
        w = Math.max(1, r - l + 1); h = Math.max(1, b - t + 1);
        svg = new EMFJS.Renderer(buf).render({ width: w + "px", height: h + "px", wExt: w, hExt: h, xExt: w, yExt: h, mapMode: 8 });
      } else {
        await Fx.script("wmfjs.min.js"); if (window.WMFJS && WMFJS.loggingEnabled) WMFJS.loggingEnabled(false);
        // 놓을 수 있는(placeable) WMF 머리말이면 그 크기, 아니면 1000×1000
        if (dv.getUint32(0, true) === 0x9ac6cdd7) { w = Math.max(1, dv.getInt16(10, true) - dv.getInt16(6, true)); h = Math.max(1, dv.getInt16(12, true) - dv.getInt16(8, true)); } else { w = 1000; h = 1000; }
        svg = new WMFJS.Renderer(buf).render({ width: w + "px", height: h + "px", xExt: w, yExt: h, mapMode: 8 });
      }
      // EMFJS 는 상태마다 작은 안쪽 <svg>(뷰포트 크기)를 만들어 잘라 버린다 → 넘치게 둔다
      for (const q of svg.querySelectorAll("svg")) q.setAttribute("overflow", "visible");
      // 그린 내용이 머리말 경계와 어긋나는 파일이 많아 실제 그린 범위로 viewBox 를 맞춘다
      const host = document.createElement("div"); host.style.cssText = "position:fixed;left:-99999px;top:0;width:10px;height:10px;overflow:hidden"; document.body.append(host); host.append(svg);
      try { const bb = svg.getBBox(); if (bb.width > 0 && bb.height > 0) { const vb = (svg.getAttribute("viewBox") || "").split(/\s+/).map(Number); const out = vb.length === 4 && (bb.x + bb.width < vb[0] || bb.y + bb.height < vb[1] || bb.x > vb[0] + vb[2] || bb.y > vb[1] + vb[3] || bb.width > vb[2] * 1.5 || bb.height > vb[3] * 1.5); if (out) svg.setAttribute("viewBox", `${bb.x} ${bb.y} ${bb.width} ${bb.height}`); } } catch {}
      host.remove();
      svg.setAttribute("xmlns", SVGNS);
      return new Blob([new XMLSerializer().serializeToString(svg)], { type: "image/svg+xml" });
    }
    function setImg(p, cb) { if (!p) return cb(null); if (urlReady.has(p)) return cb(urlReady.get(p)); mediaUrl(p).then(cb, () => cb(null)); }

    // ---------- SVG ----------
    let gid = 0;
    const S = (tag, at) => { const e = document.createElementNS(SVGNS, tag); for (const k in at || {}) if (at[k] != null) e.setAttribute(k, at[k]); return e; };
    function paint(svg, f, w, h) {
      if (!f || f.t === "none") return "none";
      if (f.t === "solid") return css(f.c);
      if (f.t === "grad") {
        const id = "pxg" + ++gid; let g;
        if (f.radial) g = S("radialGradient", { id, cx: "50%", cy: "50%", r: "70%" });
        else { const a = (f.ang * Math.PI) / 180, c = Math.cos(a), s = Math.sin(a); g = S("linearGradient", { id, x1: 0.5 - c / 2, y1: 0.5 - s / 2, x2: 0.5 + c / 2, y2: 0.5 + s / 2 }); }
        for (const st of f.stops) g.append(S("stop", { offset: st.pos, "stop-color": css(Object.assign({}, st.c, { a: 1 })), "stop-opacity": st.c.a }));
        defs(svg).append(g); return `url(#${id})`;
      }
      return "none";
    }
    function defs(svg) { let d = svg.querySelector("defs"); if (!d) { d = S("defs"); svg.prepend(d); } return d; }
    function imgInto(svg, f, w, h, clipD) {
      const id = "pxc" + ++gid;
      const g = S("g");
      if (clipD) { const cp = S("clipPath", { id }); cp.append(S("path", { d: clipD })); defs(svg).append(cp); g.setAttribute("clip-path", `url(#${id})`); }
      let l = 0, t = 0, r = 0, b = 0;
      if (f.src) { l = num(f.src, "l", 0) / 100000; t = num(f.src, "t", 0) / 100000; r = num(f.src, "r", 0) / 100000; b = num(f.src, "b", 0) / 100000; }
      const iw = w / Math.max(0.01, 1 - l - r), ih = h / Math.max(0.01, 1 - t - b);
      const im = S("image", { x: -l * iw, y: -t * ih, width: iw, height: ih, preserveAspectRatio: "none" });
      if (f.alpha < 1) im.setAttribute("opacity", f.alpha);
      { const fc = blipCss(f.blip); if (fc) im.style.filter = fc; }
      g.append(im); svg.append(g);
      const ext = f.path ? f.path.split(".").pop().toLowerCase() : "";
      if (!f.path || !(MIME[ext] || CONV[ext])) { const rr = S("rect", { width: w, height: h, fill: "#e6e6e6", stroke: "#bbb" }); g.prepend(rr); const tx = S("text", { x: w / 2, y: h / 2, "text-anchor": "middle", "dominant-baseline": "middle", "font-size": Math.min(16, h / 3), fill: "#777" }); tx.textContent = "그림 (" + (ext || "없음").toUpperCase() + ")"; g.append(tx); im.remove(); return; }
      setImg(f.path, (u) => { if (u) im.setAttribute("href", u); });
    }
    function marker(svg, end, color, wpx, start) {
      if (!end || end.type === "none") return null;
      const id = "pxm" + ++gid, sc = { sm: 2, med: 3, lg: 5 }, mw = sc[end.w] || 3, ml = sc[end.len] || 3;
      const m = S("marker", { id, viewBox: "0 0 10 10", refX: end.type === "oval" || end.type === "diamond" ? 5 : 9, refY: 5, markerWidth: ml, markerHeight: mw, orient: start ? "auto-start-reverse" : "auto", markerUnits: "strokeWidth" });
      const d = end.type === "oval" ? null : end.type === "diamond" ? "M5 0L10 5L5 10L0 5Z" : end.type === "arrow" ? "M0 0L10 5L0 10" : end.type === "stealth" ? "M0 0L10 5L0 10L3 5Z" : "M0 0L10 5L0 10Z";
      m.append(d ? S("path", { d, fill: end.type === "arrow" ? "none" : color, stroke: end.type === "arrow" ? color : "none", "stroke-width": end.type === "arrow" ? 1.5 : 0 }) : S("circle", { cx: 5, cy: 5, r: 4, fill: color }));
      defs(svg).append(m); return `url(#${id})`;
    }
    const DASH = window.FxShape.DASH;
    function geomOf(n) {
      const pr = kid(n, "spPr"), pg = kid(pr, "prstGeom"), cg = kid(pr, "custGeom");
      if (cg) return { cust: cg };
      const prst = pg ? attr(pg, "prst", "rect") : n.localName === "cxnSp" ? "line" : "rect";
      const av = {}; for (const gd of kids(kid(pg, "avLst"), "gd")) { const m = /val\s+(-?\d+)/.exec(gd.getAttribute("fmla") || ""); if (m) av[gd.getAttribute("name")] = +m[1]; }
      return { prst, av };
    }
    function geomPaths(g, w, h, wE, hE) {
      if (g.cust) return custPath(g.cust, w, h, wE, hE);
      return [{ d: window.FxShape.path(g.prst, w, h, g.av), fill: !LINES.has(g.prst), stroke: true }];
    }

    // ---------- 그리기 ----------
    let runMap = new Map();     // a:r → 실제 글자 속성(도구 줄용)
    function shapeFillLine(n, x, chain) {
      const pr = kid(n, "spPr"), st = kid(n, "style");
      let fill = fillOf(pr, x), line = null;
      if (!fill && chain) for (const s of [chain.lsp, chain.msp]) if (s && !fill) fill = fillOf(kid(s, "spPr"), x);
      if (!fill && st) { const fr = styleRef(st, "fillRef", x); if (fr) fill = themeFill(fr.idx, fr.c, x); }
      let base = null;
      if (st) { const lr = styleRef(st, "lnRef", x); if (lr && lr.idx > 0) base = lineOf(x.T.lines[lr.idx - 1], Object.assign({}, x, { ph: lr.c })) || { fill: lr.c ? { t: "solid", c: lr.c } : null, w: 9525, dash: "solid" }; }
      let ln = kid(pr, "ln");
      if (!ln && chain) for (const s of [chain.lsp, chain.msp]) if (s && !ln) ln = kid(kid(s, "spPr"), "ln");
      line = lineOf(ln, x, base);
      if (line && line.fill && line.fill.t === "none") line = null;
      if (line && !line.fill) line = null;
      return { fill, line };
    }
    function shadowCss(n, x) {
      const sh = path(n, "spPr/effectLst/outerShdw"); if (!sh) return "";
      const d = num(sh, "dist", 0) * K, dir = (num(sh, "dir", 0) / 60000) * Math.PI / 180, bl = num(sh, "blurRad", 0) * K;
      const c = colorOf(sh, x) || { r: 0, g: 0, b: 0, a: 0.35 };
      return `drop-shadow(${(d * Math.cos(dir)).toFixed(1)}px ${(d * Math.sin(dir)).toFixed(1)}px ${(bl / 2).toFixed(1)}px ${css(c)})`;
    }
    function boxDiv(b, r) {
      const d = document.createElement("div"); d.className = "px-sh";
      const s = d.style; s.left = b.x + "px"; s.top = b.y + "px"; s.width = Math.max(0, b.w) + "px"; s.height = Math.max(0, b.h) + "px";
      if (r && r.rot) s.transform = `rotate(${r.rot}deg)`;
      return d;
    }
    function drawGeom(d, n, x, r, b, fl, chain) {
      const g = geomOf(n), paths = geomPaths(g, b.w, b.h, r.w, r.h);
      const svg = S("svg", { width: Math.max(1, b.w), height: Math.max(1, b.h), class: "px-geo" });
      svg.style.overflow = "visible";
      const tf = []; if (r.flipH) tf.push(`translate(${b.w} 0) scale(-1 1)`); if (r.flipV) tf.push(`translate(0 ${b.h}) scale(1 -1)`);
      const grp = S("g", tf.length ? { transform: tf.join(" ") } : {}); svg.append(grp);
      const fill = fl.fill, line = fl.line;
      const lw = line ? Math.max(0.5, line.w * K) : 0, lc = line ? (line.fill.t === "solid" ? css(line.fill.c) : line.fill.t === "grad" ? css(line.fill.stops[0].c) : "#000") : "none";
      let hit = false;
      for (const p of paths) {
        if (p.fill && fill && fill.t === "img") { const sub = S("svg"); imgInto(svg, fill, b.w, b.h, p.d); hit = true; }
        const pe = S("path", { d: p.d, fill: p.fill && fill && fill.t !== "img" ? paint(svg, fill, b.w, b.h) : "none", stroke: p.stroke && line ? lc : "none", "stroke-width": lw, "stroke-linejoin": "round" });
        if (line && DASH[line.dash]) pe.setAttribute("stroke-dasharray", DASH[line.dash].map((v) => v * lw).join(" "));
        if (line && p.stroke && (line.head || line.tail)) { const mh = marker(svg, line.head, lc, lw, true), mt = marker(svg, line.tail, lc, lw, false); if (mh) pe.setAttribute("marker-start", mh); if (mt) pe.setAttribute("marker-end", mt); }
        grp.append(pe);
        if (p.fill && fill && fill.t !== "none") hit = true;
      }
      // 선만 있는 도형은 선 근처를 눌러도 잡히게
      if (x.layer === "slide") for (const p of paths) grp.append(S("path", { d: p.d, fill: "none", stroke: "transparent", "stroke-width": Math.max(10, lw + 8), class: "px-hit" }));
      effectStyle(n, x, svg, d);
      d.append(svg);
      return hit;
    }
    function drawTextOf(d, n, x, r, b, st, opts) {
      const tx = kid(n, "txBody");
      if (!tx && !(opts.prompt && st.ph)) return null;
      let box = { x: 0, y: 0, w: b.w, h: b.h };
      const g = geomOf(n);
      if (g.prst === "ellipse") box = { x: b.w * 0.146, y: b.h * 0.146, w: b.w * 0.708, h: b.h * 0.708 };
      const t = drawText(tx, st, x, box, opts);
      if (r.flipV && !r.flipH) t.wrap.style.transform = "rotate(180deg)";
      d.append(t.wrap);
      t.inner.__tx = tx; t.inner.__node = n; t.inner.__st = st; t.inner.__x = x; t.inner.__wrap = t.wrap;
      d.dataset.tx = "1"; d.__text = t.inner;
      if (x.layer === "slide") t.inner.querySelectorAll("span").forEach((s) => { if (s.__run) runMap.set(s.__run, s.__rp); });
      return t;
    }
    function drawSp(n, x, parent, xf, opts) {
      const chain = phChain(n, x);
      if (x.layer !== "slide" && chain && chain.ph) return null;
      const r = rectOf(n, x); if (!r) return null;
      const b = xf(r), d = boxDiv(b, r);
      const fl = shapeFillLine(n, x, chain);
      const hit = drawGeom(d, n, x, r, b, fl, chain);
      const st = textStyle(n, x);
      const t = drawTextOf(d, n, x, r, b, st, opts);
      if (opts.edit && chain && !hasText(kid(n, "txBody"))) d.classList.add("px-emptyph");
      if (!hit && !t && !d.classList.contains("px-emptyph")) d.classList.add("px-thru");
      parent.append(d); return d;
    }
    function drawPic(n, x, parent, xf, opts) {
      const chain = phChain(n, x);
      const r = rectOf(n, x); if (!r) return null;
      const b = xf(r), d = boxDiv(b, r);
      const bf = kid(n, "blipFill"), f = fillOf(bf, x) || { t: "img", path: null }, g = geomOf(n);
      const svg = S("svg", { width: Math.max(1, b.w), height: Math.max(1, b.h), class: "px-geo" }); svg.style.overflow = "visible";
      const clip = g.cust || (g.prst && g.prst !== "rect") ? geomPaths(g, b.w, b.h, r.w, r.h)[0].d : null;
      const grp = S("g"); const tf = []; if (r.flipH) tf.push(`translate(${b.w} 0) scale(-1 1)`); if (r.flipV) tf.push(`translate(0 ${b.h}) scale(1 -1)`); if (tf.length) grp.setAttribute("transform", tf.join(" "));
      svg.append(grp);
      const tmp = S("svg"); imgInto(tmp, f, b.w, b.h, clip);
      for (const c of Array.from(tmp.childNodes)) (c.localName === "defs" ? svg : grp).append(c);
      const line = shapeFillLine(n, x, chain).line;
      if (line) { const lw = Math.max(0.5, line.w * K); grp.append(S("path", { d: clip || PRST.rect(b.w, b.h), fill: "none", stroke: line.fill.t === "solid" ? css(line.fill.c) : "#000", "stroke-width": lw })); }
      effectStyle(n, x, svg, d);
      d.append(svg); parent.append(d);
      const mi = mediaOf(n, x.part || x.slide || null);
      if (mi) { d.__media = mi; d.classList.add("px-media"); const pb = Fx.el("div", "px-mplay", "▶"); pb.title = mi.video ? "동영상 재생/일시 정지" : "소리 재생/일시 정지"; d.append(pb); }
      return d;
    }
    // 이동 경로 보기·고치기: 애니메이션 창이 열려 있으면 모든 경로, 아니면 고른 개체의 경로. 초록 = 시작, 빨강 = 끝, 흰 점을 끌어 고침
    function motionEffects() {
      const sp = curPath(); if (!sp || masterMode) return [];
      return effectList(D(sp).documentElement).map((e, i) => ({ e, i, mo: Array.from(e.el.getElementsByTagNameNS(NS.p, "animMotion"))[0] })).filter((q) => q.mo && q.e.spid != null);
    }
    function drawMotion() {
      over.querySelectorAll(".px-mpath").forEach((q) => q.remove());
      if (editing) return;
      const x = slideEl && slideEl.__x; if (!x) return;
      const tree = spTreeOf(D(curPath()));
      const byId = {}; for (const c of tree.getElementsByTagNameNS(NS.p, "cNvPr")) byId[c.getAttribute("id")] = c.parentElement.parentElement;
      const selIds = new Set(sel.map((n) => { const c = path(nvOf(n.localName === "AlternateContent" ? pickAC(n) || n : n), "cNvPr"); return c && c.getAttribute("id"); }));
      const sx = SW * K * z, sy = SH * K * z;
      const svg = S("svg", { class: "px-mpath", width: W * z, height: H * z }); let any = false;
      for (const q of motionEffects()) {
        if (paneMode !== "anim" && !selIds.has(q.e.spid)) continue;
        const n = byId[q.e.spid]; if (!n) continue; const r = rectOf(n, x); if (!r) continue;
        const cx = (r.x + r.w / 2) * K * z, cy = (r.y + r.h / 2) * K * z, segs = mpParse(q.mo.getAttribute("path"));
        const P = (pt) => [cx + pt[0] * sx, cy + pt[1] * sy];
        const d = segs.map((s) => (s.c === "Z" ? "Z" : s.c + s.p.map((pt) => P(pt).join(" ")).join(" "))).join(" ");
        const g = S("g", { "data-ei": q.i });
        g.append(S("path", { d, fill: "none", stroke: "#fff", "stroke-width": 4, opacity: 0.7 }), S("path", { d, fill: "none", stroke: "#555", "stroke-width": 1.5, "stroke-dasharray": "5 3" }));
        const pts = mpSample(segs, 8), a = P(pts[0]), b = P(pts[pts.length - 1]);
        g.append(S("path", { d: `M${a[0]} ${a[1] - 6}L${a[0] + 9} ${a[1]}L${a[0]} ${a[1] + 6}Z`, fill: "#2e9d3c", stroke: "#fff" }), S("path", { d: `M${b[0] - 6} ${b[1] - 6}L${b[0] + 3} ${b[1]}L${b[0] - 6} ${b[1] + 6}Z`, fill: "#c62828", stroke: "#fff" }));
        if (selIds.has(q.e.spid)) segs.forEach((s, si) => s.p.forEach((pt, pi) => { const [px, py] = P(pt); const ctl = s.c === "C" && pi < 2; const h = S(ctl ? "circle" : "rect", ctl ? { cx: px, cy: py, r: 3.5 } : { x: px - 4, y: py - 4, width: 8, height: 8 }); h.setAttribute("class", "px-mpt" + (ctl ? " ctl" : "")); h.dataset.ei = q.i; h.dataset.si = si; h.dataset.pi = pi; g.append(h); }));
        svg.append(g); any = true;
      }
      if (any) over.append(svg);
    }
    function startMpt(e, h) {
      const q = motionEffects().find((m) => m.i === +h.dataset.ei); if (!q) return;
      const si = +h.dataset.si, pi = +h.dataset.pi, segs = mpParse(q.mo.getAttribute("path")), before = snap([curPath()]);
      const p0 = stagePt(e), o = segs[si].p[pi].slice(); let moved = false;
      // 끝점을 끌면 그 점에 붙은 조절점도 같이 옮긴다
      const linked = []; if (!(segs[si].c === "C" && pi < 2)) { if (segs[si].c === "C") linked.push([si, 1]); if (segs[si + 1] && segs[si + 1].c === "C") linked.push([si + 1, 0]); }
      const lo = linked.map(([a, b]) => segs[a].p[b].slice());
      drag = {
        move(ev) {
          const p = stagePt(ev), dx = (p.x - p0.x) / SW, dy = (p.y - p0.y) / SH; moved = true;
          segs[si].p[pi] = [o[0] + dx, o[1] + dy]; linked.forEach(([a, b], k) => (segs[a].p[b] = [lo[k][0] + dx, lo[k][1] + dy]));
          q.mo.setAttribute("path", mpSer(segs)); q.mo.removeAttribute("ptsTypes"); drawMotion();
        },
        up() { if (!moved) return; touch(curPath()); record(before); refresh(); Fx.status("이동 경로를 고쳤습니다"); },
      };
    }
    function reverseMotion() {
      const ids = new Set(sel.map((n) => { const c = path(nvOf(n), "cNvPr"); return c && c.getAttribute("id"); }));
      const ms = motionEffects().filter((q) => ids.has(q.e.spid)); if (!ms.length) return Fx.status("이동 경로가 있는 개체를 고르세요");
      change([curPath()], () => { for (const q of ms) { q.mo.setAttribute("path", mpSer(mpReverse(mpParse(q.mo.getAttribute("path"))))); q.mo.removeAttribute("ptsTypes"); } });
    }
    // 소리·동영상 넣기(파일은 ppt/media 에 포함, 아이콘·첫 장면은 웹뷰 안에서 그려 PNG 로)
    async function insertMedia(file) {
      const f = file || (await Fx.pickFile("audio/*,video/*")); if (!f) return;
      const ext = (f.name.split(".").pop() || "").toLowerCase(); if (!AV[ext]) return Fx.status("넣을 수 있는 형식: mp3 · wav · m4a · aac · ogg · flac · mp4 · m4v · webm · mov");
      const video = /^video/.test(AV[ext]);
      const blobU = URL.createObjectURL(new Blob([f.bytes], { type: AV[ext] }));
      let cw = 96, ch = 96, png = null;
      try {
        const c = document.createElement("canvas");
        if (video) {
          const v = document.createElement("video"); v.muted = true; v.src = blobU; v.preload = "auto";
          await new Promise((ok, no) => { v.onloadeddata = ok; v.onerror = () => no(new Error("동영상 못 읽음")); setTimeout(ok, 4000); });
          try { v.currentTime = Math.min(0.5, (v.duration || 1) / 3); await new Promise((ok) => { v.onseeked = ok; setTimeout(ok, 1500); }); } catch {}
          cw = v.videoWidth || 640; ch = v.videoHeight || 360; c.width = cw; c.height = ch; const g = c.getContext("2d"); g.fillStyle = "#000"; g.fillRect(0, 0, cw, ch); try { g.drawImage(v, 0, 0, cw, ch); } catch {}
        } else {
          c.width = c.height = 96; const g = c.getContext("2d");
          g.fillStyle = "#5b6b7a"; g.beginPath(); g.moveTo(18, 38); g.lineTo(34, 38); g.lineTo(56, 18); g.lineTo(56, 78); g.lineTo(34, 58); g.lineTo(18, 58); g.closePath(); g.fill();
          g.strokeStyle = "#5b6b7a"; g.lineWidth = 6; g.lineCap = "round"; for (const rr of [14, 26]) { g.beginPath(); g.arc(56, 48, rr, -0.8, 0.8); g.stroke(); }
        }
        png = await new Promise((ok) => c.toBlob(ok, "image/png"));
      } catch (e) { Fx.L("미디어 미리보기 실패 " + e.message); }
      URL.revokeObjectURL(blobU);
      if (!png) return Fx.status("미디어 미리보기를 만들지 못했습니다");
      const mp = nextName("ppt/media/media", "." + ext), ip = nextName("ppt/media/image", ".png");
      zip.file(mp, f.bytes); zip.file(ip, new Uint8Array(await png.arrayBuffer()));
      let w = video ? cw / K * 0.75 : 812800, h = video ? ch / K * 0.75 : 812800; const s = Math.min(1, (SW * 0.6) / w, (SH * 0.6) / h); w *= s; h *= s;
      const c = center(w, h);
      insertXml((id, p) => {
        ensureDefault(ext, AV[ext]); ensureDefault("png", "image/png");
        const rm = addRel(p, REL_MEDIA, mp), ra = addRel(p, RT(video ? "video" : "audio"), mp), ri = addRel(p, RT("image"), ip);
        return `<p:pic><p:nvPicPr><p:cNvPr id="${id}" name="${esc(f.name)}"><a:hlinkClick r:id="" action="ppaction://media"/></p:cNvPr><p:cNvPicPr><a:picLocks noChangeAspect="1"/></p:cNvPicPr><p:nvPr><a:${video ? "videoFile" : "audioFile"} r:link="${ra}"/><p:extLst><p:ext uri="{DAA4B4D4-6D71-4841-9C94-3DE7FCFB9230}"><p14:media xmlns:p14="http://schemas.microsoft.com/office/powerpoint/2010/main" r:embed="${rm}"/></p:ext></p:extLst></p:nvPr></p:nvPicPr><p:blipFill><a:blip r:embed="${ri}"/><a:stretch><a:fillRect/></a:stretch></p:blipFill><p:spPr>${XF(c.x, c.y, w, h)}<a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr></p:pic>`;
      });
      Fx.status((video ? "동영상" : "소리") + "을 넣었습니다 — ▶ 로 재생, 「애니메이션 ▸ 효과 추가 ▸ 미디어 재생」으로 쇼에서 자동 재생");
    }
    // 소리·동영상 개체: p:pic + nvPr/a:audioFile|videoFile (+ p14:media 포함 파일)
    const REL_MEDIA = "http://schemas.microsoft.com/office/2007/relationships/media";
    function mediaOf(n, sp) {
      const nv = path(n, "nvPicPr/nvPr"); if (!nv) return null;
      const af = kid(nv, "audioFile") || kid(nv, "videoFile"); if (!af) return null;
      sp = sp || curPath(); const rl = rels(sp);
      let m = null; for (const e of nv.getElementsByTagName("*")) if (e.localName === "media" && ratt(e, "embed")) m = rl.get(ratt(e, "embed"));
      if (!m || m.ext) m = rl.get(ratt(af, "link")) || m;
      return m && !m.ext ? { path: m.path, video: af.localName === "videoFile" } : null;
    }
    const players = new Set();
    async function toggleMedia(box, from0) {
      const mi = box && box.__media; if (!mi) return;
      let el = box.__player;
      if (!el) {
        const u = await mediaUrl(mi.path); if (!u) return Fx.status("소리/동영상 파일을 읽지 못했습니다");
        el = document.createElement(mi.video ? "video" : "audio"); el.src = u; el.className = "px-mel"; el.playsInline = true;
        if (mi.video) box.append(el);
        box.__player = el; el.__box = box; players.add(el);
        const pb = box.querySelector(".px-mplay");
        el.onplay = () => { if (pb) pb.textContent = "❚❚"; box.classList.add("px-mplaying"); };
        el.onpause = el.onended = () => { if (pb) pb.textContent = "▶"; box.classList.remove("px-mplaying"); };
      }
      if (from0) { try { el.currentTime = 0; } catch {} }
      if (el.paused || from0) { try { await el.play(); } catch (e) { Fx.status("재생할 수 없습니다: " + e.message); } } else el.pause();
    }
    function stopDetachedMedia(all) { for (const el of Array.from(players)) { const box = el.__box; if (all || !box || !box.isConnected) { try { el.pause(); } catch {} players.delete(el); } } }
    function drawGrp(n, x, parent, xf, opts) {
      const r = readXf(path(n, "grpSpPr/xfrm")); if (!r) return null;
      const b = xf(r), d = boxDiv(b, r); d.classList.add("px-grp");
      const tf = []; if (r.rot) tf.push(`rotate(${r.rot}deg)`); if (r.flipH) tf.push("scaleX(-1)"); if (r.flipV) tf.push("scaleY(-1)"); d.style.transform = tf.join(" ");
      const sx = r.chW ? b.w / r.chW : K, sy = r.chH ? b.h / r.chH : K;
      const xf2 = (q) => ({ x: (q.x - r.chX) * sx, y: (q.y - r.chY) * sy, w: q.w * sx, h: q.h * sy });
      const x2 = Object.assign({}, x, { grpFill: fillOf(kid(n, "grpSpPr"), x) || x.grpFill });
      for (const c of n.children) drawNode(c, x2, d, xf2, opts, false);
      parent.append(d); return d;
    }
    function drawFrame(n, x, parent, xf, opts) {
      const r = rectOf(n, x); if (!r) return null;
      const b = xf(r), d = boxDiv(b, r);
      const gd = path(n, "graphic/graphicData"), uri = attr(gd, "uri", "");
      const tbl = kid(gd, "tbl");
      if (tbl) drawTable(d, tbl, x, b, opts);
      else if (/diagram/.test(uri) && drawDiagram(d, gd, x, r, b, opts)) { d.__dgm = true; d.title = "SmartArt — 두 번 눌러 텍스트 편집"; }
      else if (/chart/.test(uri) && drawChart(d, gd, x, b)) {}
      else {
        const pic = gd && gd.getElementsByTagNameNS(NS.p, "pic")[0];
        if (pic) { const xx = Object.assign({}, x); drawPic(pic, xx, d, () => ({ x: 0, y: 0, w: b.w, h: b.h }), opts); }
        if (/\/ole$/.test(uri)) {
          const oo = gd.getElementsByTagNameNS(NS.p, "oleObj")[0], prog = attr(oo, "progId", "") || "OLE";
          const kind = /Excel/i.test(prog) ? "Excel 워크시트" : /Word/i.test(prog) ? "Word 문서" : /PowerPoint/i.test(prog) ? "PowerPoint 슬라이드" : /Equation/i.test(prog) ? "수식" : /Visio/i.test(prog) ? "Visio 그림" : prog;
          d.__ole = `포함된 개체(${kind}) — 두 번 누르면 한장 편집기로 열어 고칩니다(xlsx · docx · pptx). 우클릭: 내보내기 · 바꿔 넣기`;
          d.title = d.__ole;
          if (x.layer === "slide" && opts.edit) { const tag = document.createElement("div"); tag.className = "px-oletag"; tag.textContent = "OLE · " + kind; d.append(tag); }
        }
        else { const ph = document.createElement("div"); ph.className = "px-objph"; ph.textContent = /chart/.test(uri) ? "차트" : /diagram/.test(uri) ? "SmartArt" : "개체"; d.append(ph); }
      }
      parent.append(d); return d;
    }
    function drawDiagram(d, gd, x, r, b) {
      const dm = kid(gd, "relIds"), dataId = ratt(dm, "dm"), rl = rels(x.part), data = dataId && rl.get(dataId);
      let drawing = null;
      if (data && D(data.path)) { const ext = D(data.path).getElementsByTagName("*"); for (const e of ext) if (e.localName === "dataModelExt" && e.getAttribute("relId")) { const q = rl.get(e.getAttribute("relId")); if (q) drawing = q.path; } }
      const dd = drawing && D(drawing); if (!dd) return false;
      const tree = Array.from(dd.getElementsByTagName("*")).find((e) => e.localName === "spTree"); if (!tree) return false;
      const x2 = Object.assign({}, x, { part: drawing, layer: "diagram" });
      const xf2 = (q) => ({ x: q.x * K, y: q.y * K, w: q.w * K, h: q.h * K });
      for (const c of tree.children) drawNode(c, x2, d, xf2, {}, false);
      return true;
    }
    function drawChart(d, gd, x, b) {
      const id = ratt(kid(gd, "chart"), "id"), r = id && rels(x.part).get(id), cd = r && D(r.path); if (!cd) return false;
      if (window.FxChart) {
        try { const box = document.createElement("div"); box.className = "px-chart"; window.FxChart.render(box, window.FxChart.parse(cd), { width: Math.max(1, b.w), height: Math.max(1, b.h) }); d.append(box); d.__chart = r.path; return true; }
        catch (e) { Fx.L("차트 그리기 실패 " + e.message); }
      }
      const all = (e, n) => Array.from(e.getElementsByTagName("*")).filter((q) => q.localName === n);
      const pa = all(cd, "plotArea")[0]; if (!pa) return false;
      const type = kids(pa).find((c) => /Chart$/.test(c.localName)); if (!type) return false;
      const sers = kids(type, "ser").map((s) => ({ vals: all(kid(s, "val") || s, "pt").map((p) => +((kid(p, "v") || {}).textContent || 0)), color: colorOf(path(s, "spPr/solidFill"), x) }));
      const svg = S("svg", { width: b.w, height: b.h }); d.append(svg);
      svg.append(S("rect", { width: b.w, height: b.h, fill: "transparent" }));
      const pal = ["accent1", "accent2", "accent3", "accent4", "accent5", "accent6"].map((a) => css(hex2rgb(x.T.scheme[a])));
      const max = Math.max(1e-9, ...sers.flatMap((s) => s.vals)), pad = Math.min(b.w, b.h) * 0.1, cw = b.w - pad * 2, ch = b.h - pad * 2;
      const t = type.localName, horiz = t === "barChart" && attr(kid(type, "barDir"), "val", "col") === "bar";
      if (t === "pieChart" || t === "doughnutChart") {
        const v = sers[0] ? sers[0].vals : [], sum = v.reduce((a, c) => a + c, 0) || 1; let a0 = -Math.PI / 2; const R = Math.min(cw, ch) / 2, cx = b.w / 2, cy = b.h / 2;
        v.forEach((val, i) => { const a1 = a0 + (val / sum) * Math.PI * 2; svg.append(S("path", { d: `M${cx} ${cy}L${cx + R * Math.cos(a0)} ${cy + R * Math.sin(a0)}A${R} ${R} 0 ${a1 - a0 > Math.PI ? 1 : 0} 1 ${cx + R * Math.cos(a1)} ${cy + R * Math.sin(a1)}Z`, fill: pal[i % 6], stroke: "#fff" })); a0 = a1; });
      } else {
        svg.append(S("path", { d: `M${pad} ${pad}V${pad + ch}H${pad + cw}`, stroke: "#999", fill: "none" }));
        const n = Math.max(1, ...sers.map((s) => s.vals.length));
        sers.forEach((s, si) => {
          const col = s.color ? css(s.color) : pal[si % 6];
          if (t === "lineChart" || t === "scatterChart" || t === "areaChart") svg.append(S("polyline", { points: s.vals.map((v, i) => `${pad + (cw * (i + 0.5)) / n},${pad + ch - (v / max) * ch}`).join(" "), fill: "none", stroke: col, "stroke-width": 2.5 }));
          else s.vals.forEach((v, i) => { const gw = (horiz ? ch : cw) / n, bw = (gw * 0.7) / sers.length, o = gw * 0.15 + bw * si + gw * i; if (horiz) svg.append(S("rect", { x: pad, y: pad + o, width: (v / max) * cw, height: bw, fill: col })); else svg.append(S("rect", { x: pad + o, y: pad + ch - (v / max) * ch, width: bw, height: (v / max) * ch, fill: col })); });
        });
      }
      return true;
    }
    // 표
    function tableStyleEl(id) {
      const tp = relOf(PRES, "tableStyles"), d = tp && D(tp); if (!d || !id) return null;
      return kids(d.documentElement, "tblStyle").find((s) => s.getAttribute("styleId") === id) || null;
    }
    function drawTable(d, tbl, x, b, opts) {
      const tblPr = kid(tbl, "tblPr"), styl = tableStyleEl((kid(tblPr, "tableStyleId") || {}).textContent);
      const flag = (k) => bool(attr(tblPr, k, "0"));
      const cols = kids(kid(tbl, "tblGrid"), "gridCol").map((c) => num(c, "w", 0) * K), rows = kids(tbl, "tr");
      const t = document.createElement("table"); t.className = "px-tbl"; t.style.width = cols.reduce((a, c) => a + c, 0) + "px";
      const cg = document.createElement("colgroup"); for (const w of cols) { const c = document.createElement("col"); c.style.width = w + "px"; cg.append(c); } t.append(cg);
      const dts = kid(presRoot(), "defaultTextStyle");
      const lnCss = (ln, xx) => { const L = lineOf(ln, xx); if (!L || !L.fill || L.fill.t === "none" || !ln) return null; return `${Math.max(0.5, L.w * K)}px ${L.dash === "solid" ? "solid" : "dashed"} ${L.fill.t === "solid" ? css(L.fill.c) : "#000"}`; };
      const bdrOf = (part, side) => { const e = path(part, "tcStyle/tcBdr/" + side); if (!e) return undefined; const ln = kid(e, "ln"); if (ln) return lnCss(ln, x); const lr = kid(e, "lnRef"); if (lr) { const L = lineOf(x.T.lines[num(lr, "idx", 1) - 1], Object.assign({}, x, { ph: colorOf(lr, x) })); return L && L.fill ? `${L.w * K}px solid ${css(L.fill.c)}` : null; } return null; };
      rows.forEach((tr, ri) => {
        const row = document.createElement("tr"); row.style.height = num(tr, "h", 0) * K + "px";
        let gc = 0;
        kids(tr, "tc").forEach((tc) => {
          const span = num(tc, "gridSpan", 1), my = gc; gc += 1;
          if (bool(attr(tc, "hMerge", "0")) || bool(attr(tc, "vMerge", "0"))) return;
          gc += span - 1;
          const td = document.createElement("td"); if (span > 1) td.colSpan = span; const rs = num(tc, "rowSpan", 1); if (rs > 1) td.rowSpan = rs;
          // 표 스타일 부분
          const sp = [];
          if (styl) {
            sp.push(kid(styl, "wholeTbl"));
            const rr = ri - (flag("firstRow") ? 1 : 0);
            if (flag("bandRow") && rr >= 0 && !(flag("lastRow") && ri === rows.length - 1)) sp.push(kid(styl, rr % 2 ? "band2H" : "band1H"));
            const cc = my - (flag("firstCol") ? 1 : 0);
            if (flag("bandCol") && cc >= 0) sp.push(kid(styl, cc % 2 ? "band2V" : "band1V"));
            if (flag("firstCol") && my === 0) sp.push(kid(styl, "firstCol"));
            if (flag("lastCol") && my + span === cols.length) sp.push(kid(styl, "lastCol"));
            if (flag("firstRow") && ri === 0) sp.push(kid(styl, "firstRow"));
            if (flag("lastRow") && ri === rows.length - 1) sp.push(kid(styl, "lastRow"));
          }
          const parts2 = sp.filter(Boolean);
          const tcPr = kid(tc, "tcPr");
          let fill = fillOf(tcPr, x);
          if (!fill) for (const q of parts2) { const fe = path(q, "tcStyle/fill"); const fr = path(q, "tcStyle/fillRef"); if (fe) fill = fillOf(fe, x) || fill; else if (fr) fill = themeFill(num(fr, "idx", 1), colorOf(fr, x), x); }
          if (fill && fill.t === "solid") td.style.background = css(fill.c); else if (fill && fill.t === "grad") td.style.background = css(fill.stops[0].c);
          const sides = { lnL: ["left", my === 0 ? "left" : "insideV"], lnR: ["right", my + span === cols.length ? "right" : "insideV"], lnT: ["top", ri === 0 ? "top" : "insideH"], lnB: ["bottom", ri + rs >= rows.length ? "bottom" : "insideH"] };
          for (const k in sides) {
            const own = kid(tcPr, k); let v = own ? lnCss(own, x) : undefined;
            if (v === undefined) for (const q of parts2) { const s = bdrOf(q, sides[k][1]); if (s !== undefined) v = s; }
            if (v) td.style["border" + sides[k][0][0].toUpperCase() + sides[k][0].slice(1)] = v;
          }
          const tcx = {}; for (const q of parts2) { const ts = kid(q, "tcTxStyle"); if (!ts) continue; if (ts.hasAttribute("b")) tcx.b = ts.getAttribute("b") === "on" ? "1" : "0"; if (ts.hasAttribute("i")) tcx.i = ts.getAttribute("i") === "on" ? "1" : "0"; const c = colorChild(ts); if (c) tcx.color = colorOf(c, x); }
          td.style.padding = `${num(tcPr, "marT", 45720) * K}px ${num(tcPr, "marR", 91440) * K}px ${num(tcPr, "marB", 45720) * K}px ${num(tcPr, "marL", 91440) * K}px`;
          const an = attr(tcPr, "anchor", "t"); td.style.verticalAlign = an === "ctr" ? "middle" : an === "b" ? "bottom" : "top";
          const txb = kid(tc, "txBody");
          const st = { lists: [dts], tc: tcx, own: path(tc, "txBody/lstStyle"), bodyPrs: [] };
          const inn = renderParas(txb, st, x, 1, 0, {});
          inn.style.whiteSpace = "pre-wrap";
          inn.__tx = txb; inn.__node = tc; inn.__st = st; inn.__x = x; inn.__cell = true;
          if (x.layer === "slide") inn.querySelectorAll("span").forEach((s) => { if (s.__run) runMap.set(s.__run, s.__rp); });
          td.append(inn); td.dataset.tx = "1"; td.__text = inn; td.__tc = tc;
          if (x.layer === "slide" && opts.edit && (cellSel && cellSel.tbl === tbl ? ri >= cellSel.r1 && ri <= cellSel.r2 && my >= cellSel.c1 && my <= cellSel.c2 : tc === lastCell)) td.classList.add("px-cellsel");
          row.append(td);
        });
        t.append(row);
      });
      d.append(t);
    }
    function drawNode(n, x, parent, xf, opts, top) {
      let d = null;
      switch (n.localName) {
        case "sp": d = drawSp(n, x, parent, xf, opts); break;
        case "cxnSp": d = drawSp(n, x, parent, xf, opts); break;
        case "pic": d = drawPic(n, x, parent, xf, opts); break;
        case "grpSp": d = drawGrp(n, x, parent, xf, opts); break;
        case "graphicFrame": d = drawFrame(n, x, parent, xf, opts); break;
        case "AlternateContent": { const i = pickAC(n); if (i) d = drawNode(i, x, parent, xf, opts, false); break; }
      }
      if (d && top) { const cn = path(nvOf(n.localName === "AlternateContent" ? pickAC(n) || n : n), "cNvPr"); if (cn) { d.dataset.spid = cn.getAttribute("id"); const hl = linkOf(kid(cn, "hlinkClick"), x); if (hl) d.dataset.link = hl; } }
      if (d && top) { d.dataset.top = "1"; d.__x = n; d.classList.remove("px-thru"); if (d.classList.contains("px-grp") || n.localName === "graphicFrame" || n.localName === "pic") d.classList.add("px-solid"); }
      return d;
    }
    function bgOf(x) {
      for (const [root, part] of [[x.sroot, x.slide], [x.lroot, x.layout], [x.mroot, x.master]]) {
        const bg = path(root, "cSld/bg"); if (!bg) continue;
        const xx = Object.assign({}, x, { part });
        const pr = kid(bg, "bgPr"); if (pr) return fillOf(pr, xx) || { t: "solid", c: hex2rgb("FFFFFF") };
        const ref = kid(bg, "bgRef"); if (ref) return themeFill(num(ref, "idx", 1001), colorOf(ref, xx), xx) || { t: "solid", c: colorOf(ref, xx) };
      }
      return { t: "solid", c: hex2rgb("FFFFFF") };
    }
    function applyBg(el, f) {
      el.style.background = "#fff";
      if (!f || f.t === "none") return;
      if (f.t === "solid") el.style.background = css(f.c);
      else if (f.t === "grad") { const st = f.stops.map((s) => `${css(s.c)} ${(s.pos * 100).toFixed(1)}%`).join(","); el.style.background = f.radial ? `radial-gradient(circle, ${st})` : `linear-gradient(${f.ang + 90}deg, ${st})`; }
      else if (f.t === "img") { el.style.backgroundSize = "100% 100%"; setImg(f.path, (u) => { if (u) el.style.backgroundImage = `url("${u}")`; }); }
    }
    function renderSlide(sp, mode) {
      const x = slideCtx(sp), edit = mode === "edit";
      const root = document.createElement("div"); root.className = "px-slide"; root.style.width = W + "px"; root.style.height = H + "px";
      applyBg(root, bgOf(x));
      const xf = (r) => ({ x: r.x * K, y: r.y * K, w: r.w * K, h: r.h * K });
      const showS = attr(x.sroot, "showMasterSp", "1") !== "0", showL = attr(x.lroot, "showMasterSp", "1") !== "0";
      const back = document.createElement("div"); back.className = "px-layer px-back"; root.append(back);
      try {
        if (showS && showL && x.masterTree) { const xm = Object.assign({}, x, { part: x.master, layer: "master" }); for (const c of x.masterTree.children) drawNode(c, xm, back, xf, {}, false); }
        if (showS && x.layoutTree) { const xl = Object.assign({}, x, { part: x.layout, layer: "layout" }); for (const c of x.layoutTree.children) drawNode(c, xl, back, xf, {}, false); }
      } catch (e) { Fx.L("pptx 마스터 그리기 실패 " + e.message); }
      const front = document.createElement("div"); front.className = "px-layer px-front"; root.append(front);
      const tree = path(x.sroot, "cSld/spTree");
      if (edit) runMap = new Map();
      for (const c of kids(tree)) { try { drawNode(c, x, front, xf, { edit, prompt: edit }, true); } catch (e) { Fx.L("pptx 도형 그리기 실패 " + (e.stack || e.message)); } }
      root.__x = x;
      return root;
    }

    // ---------- 화면 틀 ----------
    const view = Fx.view; view.innerHTML = "";
    try { await Fx.script("fxchart.js"); } catch (e) { Fx.L("fxchart.js 없음 — 차트는 자리 표시로"); }
    const rootEl = Fx.el("div", "px-root"), side = Fx.el("div", "px-side"), centerCol = Fx.el("div", "px-center"), main = Fx.el("div", "px-main"), stage = Fx.el("div", "px-stage"), over = Fx.el("div", "px-over"), orig = Fx.el("div", "px-orig");
    const notesBox = Fx.el("div", "px-notes"), notesTa = Fx.el("textarea");
    notesTa.placeholder = "슬라이드 노트를 입력하려면 클릭하십시오"; notesTa.spellcheck = false; notesBox.append(notesTa);
    if (VO) { notesTa.readOnly = true; notesTa.placeholder = "노트 없음"; }   // 보기 전용: 노트는 읽기만
    main.append(stage); centerCol.append(main, notesBox); rootEl.append(side, centerCol, orig); view.append(rootEl);
    const paneHost = rootEl;
    view.classList.add("px-view");
    function fitHeight() { const top = view.getBoundingClientRect().top; rootEl.style.height = Math.max(200, window.innerHeight - top) + "px"; }
    fitHeight();
    let zoomLab = null;
    let z = 1, zoomMode = "fit", slideEl = null, editing = null, sel = [], lastCell = null, cellSel = null;   // cellSel: 고른 칸 범위 { tbl, r1, c1, r2, c2 }
    function fitZoom() { if (main.clientWidth < 60) return; const w = main.clientWidth - 48, h = main.clientHeight - 48; z = zoomMode === "fit" ? Math.max(0.05, Math.min(w / W, h / H)) : zoomMode; if (zoomLab) zoomLab.textContent = Math.round(z * 100) + "%"; }
    main.addEventListener("wheel", (e) => {
      if (!(e.ctrlKey || e.metaKey)) return;
      e.preventDefault(); if (editing) endEdit();
      zoomMode = Math.max(0.1, Math.min(4, z * (e.deltaY < 0 ? 1.1 : 1 / 1.1))); renderStage();
    }, { passive: false });
    function setZoom(v) { if (editing) endEdit(); zoomMode = v === "fit" ? "fit" : Math.max(0.1, Math.min(4, v)); renderStage(); }
    const ro = new ResizeObserver(() => requestAnimationFrame(() => { const oz = z; fitZoom(); if (Math.abs(oz - z) > 1e-3 && !editing) renderStage(); else if (slideEl) { placeStage(); drawSel(); } }));
    ro.observe(main);
    const onResize = () => fitHeight();
    const topRo = new ResizeObserver(() => requestAnimationFrame(fitHeight)); topRo.observe(document.getElementById("top") || Fx.bar);
    window.addEventListener("resize", onResize);

    function placeStage() { stage.style.width = W * z + "px"; stage.style.height = H * z + "px"; if (slideEl) slideEl.style.transform = `scale(${z})`; drawGridBg(); }
    function renderStage() {
      if (!SL.length) { stage.innerHTML = ""; stage.append(Fx.el("div", "px-empty", "슬라이드가 없습니다 — 「새 슬라이드」로 추가하세요")); return; }
      cur = Math.max(0, Math.min(cur, SL.length - 1));
      fitZoom();
      slideEl = renderSlide(curPath(), "edit");
      slideEl.classList.add("px-main-slide");
      stage.replaceChildren(slideEl, over);
      placeStage();
      sel = sel.filter((n) => n.isConnected && n.ownerDocument === D(curPath()));
      drawSel(); updateTools();
      Fx.status(`슬라이드 ${cur + 1} / ${SL.length}`);
      if (typeof spSchedule === "function") spSchedule();
    }
    // 축소판
    const thumbIO = new IntersectionObserver((es) => { for (const e of es) if (e.isIntersecting && e.target.__stale) drawThumb(e.target); }, { root: side, rootMargin: "300px" });
    const TW = 168;
    function drawThumb(th) {
      th.__stale = false;
      const box = th.querySelector(".px-tbox"); box.innerHTML = "";
      try { const s = renderSlide(th.__path, "thumb"); s.style.transform = `scale(${TW / W})`; box.append(s); } catch (e) { box.textContent = "!"; Fx.L("축소판 실패 " + e.message); }
    }
    function renderThumbs() {
      side.innerHTML = "";
      SL.forEach((s, i) => {
        const th = Fx.el("div", "px-thumb" + (i === cur ? " on" : "")); th.draggable = !VO; th.dataset.i = i; th.__path = s.path;
        const hidden = attr(D(s.path).documentElement, "show", "1") === "0";
        if (hidden) th.classList.add("px-hidden");
        const box = Fx.el("div", "px-tbox"); box.style.width = TW + "px"; box.style.height = TW * H / W + "px";
        const sr = D(s.path).documentElement, fx2 = (transOf(sr) && transOf(sr).type !== "none") || mainSeqOf(kid(sr, "timing"));
        const nb = Fx.el("div", "px-tnum", s.kind ? (s.kind === "M" ? "마스터" : String(i)) : String(i + 1)); if (s.kind === "L") th.classList.add("px-tlayout"); if (fx2) { const st = Fx.el("div", "px-tstar", "★"); st.title = "전환 · 애니메이션 있음"; nb.append(st); }
        th.append(nb, box);
        th.__stale = true; thumbIO.observe(th);
        side.append(th);
      });
      drawSectionHeads();
    }
    const thumbsEl = () => Array.from(side.querySelectorAll(".px-thumb"));
    function refreshThumb(i) { const th = thumbsEl()[i]; if (th) { th.__path = SL[i].path; th.__stale = true; drawThumb(th); } }
    function markThumbs() { thumbsEl().forEach((t, i) => t.classList.toggle("on", i === cur)); const t = thumbsEl()[cur]; if (t) t.scrollIntoView({ block: "nearest" }); }
    function go(i) { if (editing) endEdit(); saveNotes(); if (i < 0 || i >= SL.length) return; cur = i; sel = []; lastCell = null; renderStage(); markThumbs(); loadNotes(); if (paneMode) renderPane(); }
    function refresh(all) { if (typeof renderPane === "function" && paneMode) setTimeout(renderPane, 0); if (syncSize()) all = true; SL = slideList(); if (cur >= SL.length) cur = SL.length - 1; if (cur < 0) cur = 0; renderStage(); if (all || thumbsEl().length !== SL.length) renderThumbs(); else refreshThumb(cur); markThumbs(); loadNotes(); }

    // ---------- 되돌리기 ----------
    const undoS = [], redoS = [];
    function snap(paths) { return [...new Set(paths)].map((p) => [p, partStr(p)]); }
    function restore(sn) { for (const [p, s] of sn) { if (s == null) parts.set(p, null); else parts.set(p, parseXml(s)); changed.add(p); } relCache.clear(); themeCache.clear(); }
    function record(before, label) {
      if (VO) { restore(before); return false; }   // 보기 전용: 어디서 고쳤든 원래대로
      const after = snap(before.map((b) => b[0]));
      if (after.every((a, i) => a[1] === before[i][1])) return false;
      after.forEach((a, i) => { if (a[1] !== before[i][1]) changed.add(a[0]); });
      undoS.push({ before, after, cur, label }); if (undoS.length > 200) undoS.shift(); redoS.length = 0; Fx.dirty(); return true;
    }
    function change(paths, fn, all) { if (VO) return; if (editing) endEdit(); const before = snap(paths); const r = fn(); record(before); refresh(all); return r; }
    function undo() { if (VO) return; if (editing) endEdit(); const u = undoS.pop(); if (!u) return; restore(u.before); redoS.push(u); cur = u.cur; sel = []; Fx.dirty(); refresh(true); Fx.status("실행 취소"); }
    function redo() { if (VO) return; if (editing) endEdit(); const u = redoS.pop(); if (!u) return; restore(u.after); undoS.push(u); cur = u.cur; sel = []; Fx.dirty(); refresh(true); Fx.status("다시 실행"); }
    const slideParts = (p) => { p = p || curPath(); return [p, relsPath(p), CTP]; };

    // ---------- 선택 표시 ----------
    const divOf = (n) => (slideEl ? Array.from(slideEl.querySelectorAll(".px-front > [data-top]")).find((d) => d.__x === n) : null);
    function drawSel(guides) {
      over.innerHTML = "";
      const x = slideEl && slideEl.__x; if (!x) return;
      for (const n of sel) {
        const r = rectOf(n, x); if (!r) continue;
        const b = Fx.el("div", "px-selbox" + (sel.length > 1 ? " multi" : "") + (editing ? " editing" : ""));
        const s = b.style; s.left = r.x * K * z + "px"; s.top = r.y * K * z + "px"; s.width = r.w * K * z + "px"; s.height = r.h * K * z + "px";
        if (r.rot) s.transform = `rotate(${r.rot}deg)`;
        if (sel.length === 1 && !editing && cropNode === n) {
          // 자르기: 원래 그림 전체(점선) + 검은 자르기 손잡이 8개
          const sr = path(n, "blipFill/srcRect"), fl = num(sr, "l", 0) / 100000, ft = num(sr, "t", 0) / 100000, fr = num(sr, "r", 0) / 100000, fb = num(sr, "b", 0) / 100000;
          const W0 = (r.w * K * z) / Math.max(0.01, 1 - fl - fr), H0 = (r.h * K * z) / Math.max(0.01, 1 - ft - fb);
          const gh = Fx.el("div", "px-cropghost"); Object.assign(gh.style, { left: -fl * W0 + "px", top: -ft * H0 + "px", width: W0 + "px", height: H0 + "px" }); b.append(gh);
          for (const h of ["nw", "n", "ne", "e", "se", "s", "sw", "w"]) { const e = Fx.el("div", "px-crop px-crop-" + h); e.dataset.h = h; b.append(e); }
          b.classList.add("px-cropping");
        } else if (sel.length === 1 && !editing && !VO) {   // 보기 전용: 손잡이 없이 테두리만
          const isLine = n.localName === "cxnSp";
          for (const h of isLine ? ["nw", "se"] : ["nw", "n", "ne", "e", "se", "s", "sw", "w"]) { const e = Fx.el("div", "px-h px-h-" + h); e.dataset.h = h; b.append(e); }
          if (!isLine && n.localName !== "graphicFrame") { const ro2 = Fx.el("div", "px-rot"); ro2.title = "회전"; b.append(ro2); }
          if (n.localName === "sp") adjHandles(b, n, r);
          if (isLine && (r.flipH !== r.flipV)) { b.querySelector(".px-h-nw").className = "px-h px-h-sw"; b.querySelector(".px-h-sw").dataset.h = "sw"; b.querySelector(".px-h-se").className = "px-h px-h-ne"; b.querySelector(".px-h-ne").dataset.h = "ne"; }
        }
        // 표(graphicFrame): 칸을 누르면 칸 고르기라 표를 옮길 곳이 없다 → 테두리 띠 4개 + 왼쪽 위 ✥ 손잡이로 끌어 옮긴다(PowerPoint 처럼). 칸에 글 쓰는 중에도 보인다
        if (sel.length === 1 && !VO && cropNode !== n && n.localName === "graphicFrame") {
          for (const d of ["t", "r", "b", "l"]) { const e = Fx.el("div", "px-edge px-edge-" + d); e.title = "끌어서 표 옮기기"; b.append(e); }
          const g = Fx.el("div", "px-tmove", "✥"); g.title = "끌어서 표 옮기기"; b.append(g);
        }
        over.append(b);
      }
      if (paneMode === "anim" && !editing) {
        let no = 0; const seen = {};
        effectList(x.sroot).forEach((e, i) => {
          if (e.start === "click") no++;
          const n = kids(path(x.sroot, "cSld/spTree")).find((q) => { const c = path(nvOf(q.localName === "AlternateContent" ? pickAC(q) || q : q), "cNvPr"); return c && c.getAttribute("id") === e.spid; });
          const r = n && rectOf(n, x); if (!r) return;
          const k2 = e.spid, j = seen[k2] = (seen[k2] || 0) + 1;
          const tg = Fx.el("div", "px-animtag", String(no)); tg.style.left = (r.x * K * z - 18) + "px"; tg.style.top = (r.y * K * z + (j - 1) * 16) + "px"; over.append(tg);
        });
      }
      drawGuides(); drawMotion();
      for (const g of guides || []) { const e = Fx.el("div", "px-guide " + (g.v ? "v" : "h")); if (g.v) e.style.left = g.p * K * z + "px"; else e.style.top = g.p * K * z + "px"; over.append(e); }
    }

    // ---------- 위치·크기 쓰기 ----------
    function setRect(n, r) {
      const x = slideCtx(curPath());
      for (const t of inner(n)) {
        const old = rectOf(t, x) || r;
        const e = xfEl(t, true), doc = t.ownerDocument;
        let o = kid(e, "off"), ex = kid(e, "ext");
        if (!o) { o = e.localName === "xfrm" && e.namespaceURI === NS.p ? mk(doc, "a:off") : mk(doc, "a:off"); e.insertBefore(o, e.firstChild); }
        if (!ex) { ex = mk(doc, "a:ext"); o.after(ex); }
        if (t.localName === "grpSp" && !kid(e, "chOff")) { e.append(mk(doc, "a:chOff", { x: Math.round(old.x), y: Math.round(old.y) }), mk(doc, "a:chExt", { cx: Math.round(old.w), cy: Math.round(old.h) })); }
        o.setAttribute("x", Math.round(r.x)); o.setAttribute("y", Math.round(r.y));
        ex.setAttribute("cx", Math.max(0, Math.round(r.w))); ex.setAttribute("cy", Math.max(0, Math.round(r.h)));
        if (r.rot != null && t.localName !== "graphicFrame") { const v = Math.round((((r.rot % 360) + 360) % 360) * 60000); if (v) e.setAttribute("rot", v); else e.removeAttribute("rot"); }
        if (t.localName === "graphicFrame" && (Math.abs(old.w - r.w) > 1 || Math.abs(old.h - r.h) > 1)) {
          const tbl = path(t, "graphic/graphicData/tbl");
          if (tbl && old.w && old.h) { const fx = r.w / old.w, fy = r.h / old.h; kids(kid(tbl, "tblGrid"), "gridCol").forEach((c) => c.setAttribute("w", Math.round(num(c, "w", 0) * fx))); kids(tbl, "tr").forEach((tr) => tr.setAttribute("h", Math.round(num(tr, "h", 0) * fy))); }
        }
      }
    }

    // ---------- 마우스 ----------
    let drag = null;
    const toEmu = (px) => px / z / K;
    function stagePt(e) { const b = stage.getBoundingClientRect(); return { x: toEmu(e.clientX - b.left), y: toEmu(e.clientY - b.top) }; }
    function onDown(e) {
      closeMenu();
      if (e.button === 2) return;
      if (e.button !== 0) return;
      const mpb = e.target.closest(".px-mplay");
      if (mpb && e.button === 0) { e.preventDefault(); e.stopPropagation(); toggleMedia(mpb.parentElement); return; }
      if (VO) { if (sel.length) { sel = []; drawSel(); } return; }   // 보기 전용: 고르기·끌기·손잡이 없음(글자는 끌어 골라 복사)
      const mpt = e.target.closest(".px-mpt");
      if (mpt && e.button === 0) { e.preventDefault(); return startMpt(e, mpt); }
      const gdl = e.target.closest(".px-sguide");
      if (gdl && e.button === 0) { e.preventDefault(); return startGuide(e, gdl); }
      const chd = e.target.closest(".px-crop");
      if (chd && cropNode && sel.length === 1) { e.preventDefault(); return startCrop(e, chd); }
      if (cropNode) { cropNode = null; }
      const ah = e.target.closest(".px-adj");
      if (ah && sel.length === 1) { e.preventDefault(); return startAdj(e, ah); }
      const h = e.target.closest(".px-h, .px-rot");
      if (h && sel.length === 1) { e.preventDefault(); return startHandle(e, h); }
      const mv = e.target.closest(".px-edge, .px-tmove");
      if (mv && sel.length === 1) { e.preventDefault(); if (editing) endEdit(); cellSel = null; markCells(); return startMove(e); }
      if (editing) {
        if (editing.inner.contains(e.target)) return;
        const host = editing.host;
        if (host && host.contains(e.target)) { e.preventDefault(); return; }
        endEdit();
      }
      const sd = e.target.closest(".px-front > [data-top]");
      if (sd) {
        const n = sd.__x;
        const td0 = e.target.closest("td[data-tx]");
        if (td0 && td0.__tc && sel.length === 1 && sel[0] === n && !e.ctrlKey && !e.metaKey) { e.preventDefault(); return startCellSel(e, td0, n); }
        if (e.shiftKey || e.ctrlKey || e.metaKey) { sel = sel.includes(n) ? sel.filter((q) => q !== n) : sel.concat([n]); drawSel(); updateTools(); return; }
        if (!sel.includes(n)) { sel = [n]; lastCell = null; cellSel = null; }   // 새로 고른 표 = 표 전체(앞서 누른 칸을 기억하면 AI 가 그 칸 하나만 채웠다)
        drawSel(); updateTools();
        e.preventDefault();
        startMove(e);
      } else {
        sel = []; lastCell = null; cellSel = null; drawSel(); updateTools();
        if (e.target.closest(".px-stage, .px-main")) { e.preventDefault(); startBand(e); }
      }
    }
    function startMove(e) {
      const x = slideCtx(curPath()), before = snap([curPath()]);
      const items = sel.map((n) => ({ n, r: rectOf(n, x) })).filter((q) => q.r);
      if (!items.length) return;
      const p0 = { x: e.clientX, y: e.clientY };
      const bb = bbox(items.map((q) => q.r));
      const others = kids(path(x.sroot, "cSld/spTree")).filter((n) => !sel.includes(n) && rectOf(n, x)).map((n) => rectOf(n, x));
      let moved = false, raf = 0;
      drag = {
        move(ev) {
          let dx = toEmu(ev.clientX - p0.x), dy = toEmu(ev.clientY - p0.y);
          if (!moved && Math.hypot(ev.clientX - p0.x, ev.clientY - p0.y) < 3) return;
          moved = true;
          if (ev.shiftKey) { if (Math.abs(dx) > Math.abs(dy)) dy = 0; else dx = 0; }
          const gs = [];
          if (!ev.altKey) { const s = snapTo(bb, dx, dy, others); dx = s.dx; dy = s.dy; gs.push(...s.g); }
          for (const q of items) setRect(q.n, Object.assign({}, q.r, { x: q.r.x + dx, y: q.r.y + dy, rot: null }));
          cancelAnimationFrame(raf); raf = requestAnimationFrame(() => { renderStage(); drawSel(gs); });
        },
        up() { cancelAnimationFrame(raf); if (moved) { record(before); refresh(); } else drawSel(); },
      };
    }
    function bbox(rs) { const l = Math.min(...rs.map((r) => r.x)), t = Math.min(...rs.map((r) => r.y)), r2 = Math.max(...rs.map((r) => r.x + r.w)), b = Math.max(...rs.map((r) => r.y + r.h)); return { x: l, y: t, w: r2 - l, h: b - t }; }
    function snapTo(bb, dx, dy, others) {
      const th = toEmu(6), xs = [0, SW / 2, SW], ys = [0, SH / 2, SH];
      if (guidesOn) for (const g of readGuides()) (g.v ? xs : ys).push(g.p);
      for (const r of others) { xs.push(r.x, r.x + r.w / 2, r.x + r.w); ys.push(r.y, r.y + r.h / 2, r.y + r.h); }
      const g = [];
      const best = (vals, cands) => { let b = null; for (const v of vals) for (const c of cands) { const d = c - v; if (Math.abs(d) <= th && (!b || Math.abs(d) < Math.abs(b.d))) b = { d, p: c }; } return b; };
      const bx = best([bb.x + dx, bb.x + bb.w / 2 + dx, bb.x + bb.w + dx], xs), by = best([bb.y + dy, bb.y + bb.h / 2 + dy, bb.y + bb.h + dy], ys);
      if (bx) { dx += bx.d; g.push({ v: 1, p: bx.p }); } else if (gridOn) dx = snapGrid(bb.x + dx) - bb.x;
      if (by) { dy += by.d; g.push({ v: 0, p: by.p }); } else if (gridOn) dy = snapGrid(bb.y + dy) - bb.y;
      return { dx, dy, g };
    }
    function startHandle(e, h) {
      const n = sel[0], x = slideCtx(curPath()), r0 = rectOf(n, x); if (!r0) return;
      const before = snap([curPath()]);
      const cx = r0.x + r0.w / 2, cy = r0.y + r0.h / 2, th = (r0.rot * Math.PI) / 180, cos = Math.cos(th), sin = Math.sin(th);
      const p0 = stagePt(e); let moved = false, raf = 0;
      const isLine = n.localName === "cxnSp";
      const rot = h.classList.contains("px-rot");
      const dir = h.dataset.h || "", dxs = dir.includes("e") ? 1 : dir.includes("w") ? -1 : 0, dys = dir.includes("s") ? 1 : dir.includes("n") ? -1 : 0;
      drag = {
        move(ev) {
          moved = true;
          const p = stagePt(ev);
          let nr;
          if (rot) {
            let a = (Math.atan2(p.y - cy, p.x - cx) * 180) / Math.PI + 90; if (ev.shiftKey) a = Math.round(a / 15) * 15; else { const s = Math.round(a / 90) * 90; if (Math.abs(s - a) < 3) a = s; }
            nr = Object.assign({}, r0, { rot: a });
          } else {
            const ddx = p.x - p0.x, ddy = p.y - p0.y, lx = ddx * cos + ddy * sin, ly = -ddx * sin + ddy * cos;
            let w = r0.w + dxs * lx, hh = r0.h + dys * ly;
            const min = isLine ? 0 : 9525 * 4;
            if (ev.shiftKey && r0.w && r0.h) { const s = dxs && dys ? Math.max(w / r0.w, hh / r0.h) : dxs ? w / r0.w : hh / r0.h; w = r0.w * s; hh = r0.h * s; }
            w = Math.max(min, w); hh = Math.max(min, hh);
            const nlx = dxs ? (-dxs * r0.w) / 2 + (dxs * w) / 2 : 0, nly = dys ? (-dys * r0.h) / 2 + (dys * hh) / 2 : 0;
            const ncx = cx + nlx * cos - nly * sin, ncy = cy + nlx * sin + nly * cos;
            nr = Object.assign({}, r0, { x: ncx - w / 2, y: ncy - hh / 2, w, h: hh, rot: null });
          }
          setRect(n, nr);
          cancelAnimationFrame(raf); raf = requestAnimationFrame(renderStage);
        },
        up() { cancelAnimationFrame(raf); if (moved) { record(before); refresh(); } },
      };
    }
    function startBand(e) {
      const p0 = stagePt(e), x = slideCtx(curPath()), band = Fx.el("div", "px-band"); over.append(band);
      drag = {
        move(ev) { const p = stagePt(ev), l = Math.min(p.x, p0.x), t = Math.min(p.y, p0.y); Object.assign(band.style, { left: l * K * z + "px", top: t * K * z + "px", width: Math.abs(p.x - p0.x) * K * z + "px", height: Math.abs(p.y - p0.y) * K * z + "px" }); band.__r = { l, t, r: Math.max(p.x, p0.x), b: Math.max(p.y, p0.y) }; },
        up() {
          const R = band.__r; band.remove(); if (!R || R.r - R.l < toEmu(4)) return;
          sel = kids(path(x.sroot, "cSld/spTree")).filter((n) => { const r = rectOf(n, x); return r && ["sp", "pic", "cxnSp", "grpSp", "graphicFrame", "AlternateContent"].includes(n.localName) && r.x >= R.l && r.y >= R.t && r.x + r.w <= R.r && r.y + r.h <= R.b; });
          drawSel(); updateTools();
        },
      };
    }
    const onMove = (e) => { if (drag) drag.move(e); };
    const onUp = (e) => { if (drag) { const d = drag; drag = null; d.up(e); } };
    stage.addEventListener("pointerdown", onDown);
    main.addEventListener("pointerdown", (e) => { if (e.target === main) onDown(e); });
    window.addEventListener("pointermove", onMove);
    window.addEventListener("pointerup", onUp);
    stage.addEventListener("dblclick", (e) => {
      if (VO) return;   // 보기 전용: 두 번 눌러 고치기 없음
      if (editing && editing.inner.contains(e.target)) return;
      const td = e.target.closest("td[data-tx]");
      const sd = e.target.closest(".px-front [data-tx]") || e.target.closest(".px-front > [data-top]");
      const t = td || sd; if (!t) return;
      const top = e.target.closest(".px-front > [data-top]");
      if (top && top.__chart) { editChart(top.__x, top.__chart); return; }
      if (top && top.__dgm) { sel = [top.__x]; drawSel(); editDiagram(top.__x); return; }
      if (top && top.__ole) { sel = [top.__x]; drawSel(); oleEdit(top.__x); return; }
      if (top && top.__x && top.__x.localName === "pic" && !top.__media) { sel = [top.__x]; cropMode(true); return; }
      if (!t.__text) {
        const n = top && top.__x;
        if (n && n.localName === "sp") { addTxBody(n); const nd = divOf(n); if (nd && nd.__text) startEdit(nd.__text, nd, e); }
        return;
      }
      startEdit(t.__text, top, e);
    });
    stage.addEventListener("contextmenu", (e) => {
      e.preventDefault();
      if (VO) return voMenu(e);
      const gEl = e.target.closest(".px-sguide");
      if (gEl) { const gi = +gEl.dataset.gi; return menu({ x: e.clientX, y: e.clientY }, [["안내선 삭제", () => delGuide(gi)], ["세로 안내선 추가", () => addGuide(true)], ["가로 안내선 추가", () => addGuide(false)], [(guidesOn ? "✓ " : "") + "안내선 보기", () => setGuidesOn(!guidesOn)]]); }
      if (!editing && SP.on) { const er = spHit(e.clientX, e.clientY); if (er) { spMenu(e, er); return; } }
      if (editing) { if (window.FxAI) menu({ x: e.clientX, y: e.clientY }, [aiItem()]); return; }   // 편집 중엔 고른 글을 그대로 둔 채 AI 만 
      const sd = e.target.closest(".px-front > [data-top]");
      if (sd && !sel.includes(sd.__x)) { sel = [sd.__x]; drawSel(); updateTools(); }
      const has = sel.length > 0, td = document.elementsFromPoint(e.clientX, e.clientY).map((q) => q.closest && q.closest("td[data-tx]")).find((q) => q && q.__tc);
      if (td && td.__tc) {
        const tbl = td.__tc.parentElement.parentElement, p = tcPos(tbl, td.__tc);
        const inside = cellSel && cellSel.tbl === tbl && p && p.r >= cellSel.r1 && p.r <= cellSel.r2 && p.c >= cellSel.c1 && p.c <= cellSel.c2;
        if (!inside) { lastCell = td.__tc; cellSel = null; markCells(); }
      }
      const isTbl = has && sel.length === 1 && sel[0].localName === "graphicFrame" && path(sel[0], "graphic/graphicData/tbl");
      const isGrp = has && sel.some((n) => n.localName === "grpSp"), rotOk = has && sel.every((n) => n.localName !== "graphicFrame");
      menu({ x: e.clientX, y: e.clientY }, [
        isOle(sel[0]) && sel.length === 1 && ["개체 편집 (한장 편집기)", () => oleEdit(sel[0])], isOle(sel[0]) && sel.length === 1 && ["개체 내보내기", () => oleExport(sel[0])], isOle(sel[0]) && sel.length === 1 && ["개체 바꿔 넣기…", () => oleReplace(sel[0])], isOle(sel[0]) && "-",
        has && ["잘라내기", cut, "Ctrl+X"], has && ["복사", copy, "Ctrl+C"], ["붙여넣기", () => paste(), "Ctrl+V"], has && ["복제", dup, "Ctrl+D"], has && ["삭제", delSel, "Delete"], "-",
        isTbl && ["칸 합치기", mergeCells, "M"], isTbl && isMergedAt(sel[0]) && ["칸 나누기", splitCells, "S"], "-",
        isTbl && ["위에 행 삽입", () => tableOp("rowAbove")], isTbl && ["아래에 행 삽입", () => tableOp("rowBelow")], isTbl && ["왼쪽에 열 삽입", () => tableOp("colLeft")], isTbl && ["오른쪽에 열 삽입", () => tableOp("colRight")], isTbl && ["행 삭제", () => tableOp("delRow")], isTbl && ["열 삭제", () => tableOp("delCol")], "-",
        sel.length > 1 && ["그룹", groupSel, "Ctrl+G"], isGrp && ["그룹 해제", ungroupSel, "Ctrl+Shift+G"], "-",
        rotOk && ["오른쪽으로 90° 회전", () => rotate90(90)], rotOk && ["왼쪽으로 90° 회전", () => rotate90(-90)], rotOk && ["상하 대칭", () => flip("V")], rotOk && ["좌우 대칭", () => flip("H")], "-",
        has && ["맨 앞으로 가져오기", () => zorder("front")], has && ["앞으로 가져오기", () => zorder("fwd")], has && ["뒤로 보내기", () => zorder("back1")], has && ["맨 뒤로 보내기", () => zorder("back")],
        !has && ["새 슬라이드", () => newSlide()],
        "-", aiItem(),
      ]);
    });

    // 글 없는 도형에 글 상자 붙이기(도형 글은 가운데)
    function addTxBody(n) { change([curPath()], () => { const doc = n.ownerDocument; const tb = frag(doc, `<p:txBody><a:bodyPr rtlCol="0" anchor="ctr"/><a:lstStyle/><a:p><a:pPr algn="ctr"/><a:endParaRPr lang="ko-KR" altLang="en-US"/></a:p></p:txBody>`)[0]; const ext = kid(n, "extLst"); n.insertBefore(tb, ext); }); }
    // ---------- 글 편집 ----------
    function startEdit(inn, host, ev, selectAll) {
      if (VO) return;
      if (editing) endEdit();
      const n = host && host.__x; if (n && !sel.includes(n)) sel = [n];
      if (inn.classList.contains("px-prompt")) {
        const fresh = renderParas(inn.__tx, inn.__st, inn.__x, inn.__wrap && inn.__wrap.__info ? inn.__wrap.__info.scale : 1, 0, {});
        fresh.style.whiteSpace = inn.style.whiteSpace; Object.assign(fresh, { __tx: inn.__tx, __node: inn.__node, __st: inn.__st, __x: inn.__x, __wrap: inn.__wrap });
        if (!kids(inn.__tx || null, "p").length) { const pd = document.createElement("div"); pd.className = "px-p"; pd.dataset.p = "0"; const sp = document.createElement("span"); sp.dataset.r = "e"; sp.append(document.createElement("br")); pd.append(sp); fresh.append(pd); }
        inn.replaceWith(fresh); inn = fresh;
      }
      const before = snap([curPath()]);
      lastCell = inn.__cell ? inn.__node : null;
      editing = { inner: inn, host, before, tx: inn.__tx, node: inn.__node };
      inn.contentEditable = "true"; inn.spellcheck = false;
      if (host) host.classList.add("px-editing");
      inn.focus();
      const s = getSelection(); let rg = null;
      if (ev && ev.clientX != null && document.caretRangeFromPoint) { rg = document.caretRangeFromPoint(ev.clientX, ev.clientY); if (rg && !inn.contains(rg.startContainer)) rg = null; }
      if (!rg && selectAll) { rg = document.createRange(); rg.selectNodeContents(inn); }
      if (!rg) { rg = document.createRange(); rg.selectNodeContents(inn); rg.collapse(false); const last = inn.lastElementChild; if (last) { const sp = last.querySelector("span[data-r]:last-of-type") || last; rg.selectNodeContents(sp); rg.collapse(false); } }
      s.removeAllRanges(); s.addRange(rg);
      drawSel(); updateTools();
    }
    function buildParas(inn, txBody) {
      const doc = txBody.ownerDocument, old = kids(txBody, "p");
      const blocks = []; let loose = null;
      for (const nd of Array.from(inn.childNodes)) {
        if (nd.nodeType === 1 && (nd.classList.contains("px-p") || nd.tagName === "DIV" || nd.tagName === "P")) { loose = null; blocks.push(nd); }
        else { if (!loose) { loose = { loose: [], dataset: {} }; blocks.push(loose); } loose.loose.push(nd); }
      }
      const out = []; let diff = false; const seen = new Set();
      for (const b of blocks) {
        const nodes = b.loose || Array.from(b.childNodes);
        const pi = b.dataset && b.dataset.p != null ? +b.dataset.p : NaN;
        const src = old[pi] || null, segs = collect(nodes);
        if (src && !seen.has(pi) && b.__sig === JSON.stringify(segs) && !(b.dataset && b.dataset.algn)) { out.push(src); seen.add(pi); continue; }
        diff = true; if (!isNaN(pi)) seen.add(pi);
        out.push(buildP(doc, src || old[Math.min(old.length - 1, isNaN(pi) ? 0 : pi)] || null, segs, b.dataset || {}, src && !seen.has(-pi - 1)));
      }
      if (out.length !== old.length || out.some((p, i) => p !== old[i])) diff = true;
      return diff ? out.map((p) => (old.includes(p) ? p : p)) : null;
    }
    function buildP(doc, src, segs, ds) {
      const p = mk(doc, "a:p"), spr = src && kid(src, "pPr");
      if (spr) p.append(spr.cloneNode(true));
      if (ds.algn) { let pp = kid(p, "pPr"); if (!pp) pp = p.insertBefore(mk(doc, "a:pPr"), p.firstChild); pp.setAttribute("algn", ds.algn); }
      const runs = src ? kids(src).filter(RUNLIKE) : [], endR = src && kid(src, "endParaRPr");
      const baseRPr = (r) => {
        const run = r != null && r !== "e" ? runs[+r] : null;
        const e = run ? kid(run, "rPr") : endR || (runs[0] && kid(runs[0], "rPr"));
        const q = e ? rename(doc, e, "a:rPr") : mk(doc, "a:rPr", { lang: "ko-KR", altLang: "en-US" });
        q.removeAttribute("dirty"); return q;
      };
      let last = null;
      for (const s of segs) {
        const rp = baseRPr(s.r); if (s.o) for (const k in s.o) setRunProp(rp, k, s.o[k]);
        last = rp;
        if (s.br) { p.append(mk(doc, "a:br", null, rp)); continue; }
        const run = s.r != null && s.r !== "e" ? runs[+s.r] : null;
        if (run && run.localName === "fld" && !s.o && kid(run, "t") && kid(run, "t").textContent === s.t) { p.append(run.cloneNode(true)); continue; }
        const t = mk(doc, "a:t"); t.textContent = s.t;
        p.append(mk(doc, "a:r", null, rp, t));
      }
      const er = endR ? endR.cloneNode(true) : last ? rename(doc, last, "a:endParaRPr") : mk(doc, "a:endParaRPr", { lang: "ko-KR", altLang: "en-US" });
      if (!segs.length && endR && ds.o) {}
      p.append(er);
      return p;
    }
    function endEdit() {
      if (!editing) return;
      const E = editing; editing = null;
      E.inner.contentEditable = "false";
      if (E.host) E.host.classList.remove("px-editing");
      let tx = E.tx;
      const node = E.node;
      let ps;
      if (!tx) {
        const doc = node.ownerDocument;
        tx = frag(doc, `<p:txBody><a:bodyPr/><a:lstStyle/></p:txBody>`)[0];
        ps = buildParas(E.inner, tx) || [];
        if (ps.length && ps.some((p) => hasText(p))) { ps.forEach((p) => tx.append(p)); node.append(tx); } else ps = null;
      } else {
        ps = buildParas(E.inner, tx);
        if (ps) { kids(tx, "p").forEach((p) => p.remove()); if (!ps.length) ps = [mk(tx.ownerDocument, "a:p", null, mk(tx.ownerDocument, "a:endParaRPr", { lang: "ko-KR", altLang: "en-US" }))]; ps.forEach((p) => tx.append(p)); }
      }
      if (ps) {
        // 글에 맞춰 크기 늘리기(spAutoFit)
        const bp = kid(tx, "bodyPr");
        if (bp && kid(bp, "spAutoFit") && node.localName === "sp" && E.inner.__wrap) {
          const r = rectOf(node, slideCtx(curPath()));
          const cs = getComputedStyle(E.inner.__wrap), hpx = E.inner.offsetHeight + parseFloat(cs.paddingTop) + parseFloat(cs.paddingBottom);
          if (r && Math.abs(hpx - r.h * K) > 1) setRect(node, Object.assign({}, r, { h: hpx / K, rot: null }));
        }
        // 넘치면 글자 줄이기(normAutofit) — 글을 고친 뒤 PowerPoint 처럼 배율을 다시 잡는다
        else if (node.localName === "sp" && effAutofit(node) === "normAutofit") { try { fitShrink(node, true); } catch (e2) { Fx.L("자동 맞춤 실패 " + e2.message); } }
        record(E.before);
      }
      refresh();
    }
    function setRunProp(rPr, k, v) {
      const doc = rPr.ownerDocument;
      switch (k) {
        case "b": rPr.setAttribute("b", v ? "1" : "0"); break;
        case "i": rPr.setAttribute("i", v ? "1" : "0"); break;
        case "u": rPr.setAttribute("u", v ? "sng" : "none"); break;
        case "strike": rPr.setAttribute("strike", v ? "sngStrike" : "noStrike"); break;
        case "sz": rPr.setAttribute("sz", String(Math.round(v))); break;
        case "color": setFill(rPr, ORDER.rPr, mk(doc, "a:solidFill", null, mk(doc, "a:srgbClr", { val: v }))); break;
        case "font": for (const t of ["latin", "ea"]) { const e = ensure(doc, rPr, "a:" + t, ORDER.rPr); e.setAttribute("typeface", v); } break;
        case "hl": kids(rPr, "highlight").forEach((e) => e.remove()); if (v) place(rPr, mk(doc, "a:highlight", null, mk(doc, "a:srgbClr", { val: v })), ORDER.rPr); break;
        case "link": kids(rPr, "hlinkClick").forEach((e) => e.remove()); if (v) place(rPr, hlinkEl(doc, v), ORDER.rPr); break;
      }
    }
    // 편집 중 고른 글자에 서식 → DOM 의 span 에 data-o 로 남겼다가 끝낼 때 XML 로
    function editFormat(k, fn) {
      const inn = editing.inner, s = getSelection();
      if (k === "algn") {
        const ps = Array.from(inn.querySelectorAll(".px-p, :scope > div")).filter((p) => s.rangeCount && s.getRangeAt(0).intersectsNode(p));
        for (const p of ps.length ? ps : Array.from(inn.children)) { p.dataset.algn = fn; p.style.textAlign = { l: "left", ctr: "center", r: "right", just: "justify" }[fn]; }
        return true;
      }
      let rg = s.rangeCount ? s.getRangeAt(0) : null;
      const collapsed = !rg || rg.collapsed || !inn.contains(rg.commonAncestorContainer);
      const saved = rg && rg.cloneRange();
      if (collapsed) { rg = document.createRange(); rg.selectNodeContents(inn); }
      const tw = document.createTreeWalker(inn, NodeFilter.SHOW_TEXT), nodes = [];
      while (tw.nextNode()) { const t = tw.currentNode; if (t.parentElement.closest(".px-bu")) continue; if (rg.intersectsNode(t) && t.data.length) nodes.push(t); }
      const empties = Array.from(inn.querySelectorAll('span[data-r="e"]')).filter((e) => rg.intersectsNode(e));
      const targets = [];
      nodes.forEach((t) => {
        let a = 0, b = t.data.length;
        if (t === rg.startContainer) a = rg.startOffset; if (t === rg.endContainer) b = rg.endOffset;
        if (a >= b) return;
        let mid = t; if (a > 0) mid = t.splitText(a); if (b - a < mid.data.length) mid.splitText(b - a);
        const w = document.createElement("span"); w.dataset.o = "{}"; mid.before(w); w.append(mid); targets.push(w);
      });
      const all = targets.concat(empties);
      if (!all.length) return true;
      const val = fn(all[0]);
      for (const w of all) { const o = JSON.parse(w.dataset.o || "{}"); Object.assign(o, val); w.dataset.o = JSON.stringify(o); cssO(w, val); }
      s.removeAllRanges();
      if (!collapsed && targets.length) { const r2 = document.createRange(); r2.setStartBefore(targets[0]); r2.setEndAfter(targets[targets.length - 1]); s.addRange(r2); } else if (saved) s.addRange(saved);
      return true;
    }
    function cssO(w, o) {
      const s = w.style;
      if ("b" in o) s.fontWeight = o.b ? "bold" : "normal"; if ("i" in o) s.fontStyle = o.i ? "italic" : "normal";
      if ("u" in o || "strike" in o) { const cs = getComputedStyle(w).textDecorationLine; const set = new Set(cs === "none" ? [] : cs.split(" ")); if ("u" in o) o.u ? set.add("underline") : set.delete("underline"); if ("strike" in o) o.strike ? set.add("line-through") : set.delete("line-through"); s.textDecoration = [...set].join(" ") || "none"; }
      if ("color" in o) s.color = "#" + o.color; if ("sz" in o) s.fontSize = (o.sz / 100) * PT + "px"; if ("font" in o) s.fontFamily = `"${o.font}",${FALLBACK}`; if ("hl" in o) s.backgroundColor = o.hl ? "#" + o.hl : "transparent";
      if ("link" in o) { s.textDecoration = o.link ? "underline" : "none"; if (o.link) s.color = "#0563C1"; }
    }

    // ---------- 서식 명령 ----------
    function txBodiesOf(n) { return Array.from(n.getElementsByTagName("*")).filter((e) => e.localName === "txBody"); }
    function eachRPr(n, fn) {
      for (const tx of txBodiesOf(n)) for (const p of kids(tx, "p")) {
        for (const r of kids(p).filter((c) => RUNLIKE(c) || c.localName === "br")) { let rp = kid(r, "rPr"); if (!rp) { rp = mk(r.ownerDocument, "a:rPr", { lang: "ko-KR", altLang: "en-US" }); r.insertBefore(rp, r.firstChild); } fn(rp, r); }
        let er = kid(p, "endParaRPr"); if (!er) { er = mk(p.ownerDocument, "a:endParaRPr", { lang: "ko-KR", altLang: "en-US" }); p.append(er); } fn(er, null, p);
      }
    }
    function firstRp(n) { const d = divOf(n); const sp = d && d.querySelector("span[data-r]"); return sp ? sp.__rp || { sz: Math.round(parseFloat(sp.style.fontSize) / PT * 100), b: sp.style.fontWeight === "bold" ? "1" : "0" } : {}; }
    const SIZES = [8, 9, 10, 10.5, 11, 12, 14, 16, 18, 20, 24, 28, 32, 36, 40, 44, 48, 54, 60, 66, 72, 80, 88, 96];
    function stepSz(sz, dir) { const pt = sz / 100; const n = dir > 0 ? SIZES.find((s) => s > pt + 0.01) || pt + 8 : [...SIZES].reverse().find((s) => s < pt - 0.01) || Math.max(1, pt - 1); return Math.round(n * 100); }
    function textCmd(k, v) {
      if (editing) {
        const fnOf = {
          b: (w) => ({ b: !(+getComputedStyle(w).fontWeight >= 600) }), i: (w) => ({ i: getComputedStyle(w).fontStyle !== "italic" }),
          u: (w) => ({ u: !getComputedStyle(w).textDecorationLine.includes("underline") }), strike: (w) => ({ strike: !getComputedStyle(w).textDecorationLine.includes("line-through") }),
          sz: (w) => ({ sz: typeof v === "number" && Math.abs(v) === 1 ? stepSz(Math.round((parseFloat(getComputedStyle(w).fontSize) / PT) * 100 / ((editing.inner.__wrap && editing.inner.__wrap.__info && editing.inner.__wrap.__info.scale) || 1)), v) : v }),
          color: () => ({ color: v }), font: () => ({ font: v }),
        };
        if (k === "algn") return editFormat("algn", v);
        if (k === "sz" && Math.abs(v) !== 1) { editFormat("sz", () => ({ sz: v })); return; }
        editFormat(k, fnOf[k]); updateTools(); return;
      }
      if (!sel.length) return;
      const first = firstRp(sel[0]);
      change([curPath()], () => {
        for (const n of sel) {
          if (k === "algn") { for (const tx of txBodiesOf(n)) for (const p of kids(tx, "p")) { let pp = kid(p, "pPr"); if (!pp) pp = p.insertBefore(mk(p.ownerDocument, "a:pPr"), p.firstChild); pp.setAttribute("algn", v); } continue; }
          if (k === "anchor") { for (const tx of txBodiesOf(n)) { const bp = kid(tx, "bodyPr") || tx.insertBefore(mk(tx.ownerDocument, "a:bodyPr"), tx.firstChild); bp.setAttribute("anchor", v); } for (const tc of Array.from(n.getElementsByTagName("*")).filter((e) => e.localName === "tc")) { const tp = kid(tc, "tcPr") || tc.appendChild(mk(tc.ownerDocument, "a:tcPr")); tp.setAttribute("anchor", v); } continue; }
          eachRPr(n, (rp, r, p) => {
            if (k === "sz" && Math.abs(v) === 1) { const eff = (r && runMap.get(r)) || first; setRunProp(rp, "sz", stepSz(+(eff.sz || rp.getAttribute("sz") || 1800), v)); }
            else if (["b", "i", "u", "strike"].includes(k)) { const on = k === "u" ? first.u && first.u !== "none" : k === "strike" ? first.strike && first.strike !== "noStrike" : bool(first[k] || "0"); setRunProp(rp, k, !on); }
            else setRunProp(rp, k, v);
          });
        }
      });
    }
    function shapeCmd(k, v) {
      if (editing) endEdit();
      if (!sel.length) return Fx.status("먼저 도형을 고르세요");
      const cellOnly = lastCell && sel.length === 1 && sel[0].contains(lastCell) ? lastCell : null;
      change([curPath()], () => {
        for (const n0 of sel) for (const n of cellOnly ? [cellOnly] : shapesIn(n0)) {
          if (n.localName === "tc") { const tp = kid(n, "tcPr") || n.appendChild(mk(n.ownerDocument, "a:tcPr")); if (k === "fill") setFill(tp, ORDER.tcPr, v ? solid(n.ownerDocument, v) : mk(n.ownerDocument, "a:noFill")); continue; }
          const pr = kid(n, "spPr"); if (!pr) continue;
          const doc = n.ownerDocument;
          if (k === "fill") { if (n.localName === "cxnSp") continue; setFill(pr, ORDER.spPr, v ? solid(doc, v) : mk(doc, "a:noFill")); }
          else {
            const ln = ensure(doc, pr, "a:ln", ORDER.spPr);
            if (k === "line") setFill(ln, ORDER.ln, v ? solid(doc, v) : mk(doc, "a:noFill"));
            else if (k === "lw") { ln.setAttribute("w", Math.round(v * 12700)); if (kid(ln, "noFill")) setFill(ln, ORDER.ln, solid(doc, toHex(shapeFillLine(n, slideCtx(curPath()), null).line?.fill?.c) || "000000")); if (!kids(ln).some((c) => FILLS.includes(c.localName)) && !kid(n, "style")) setFill(ln, ORDER.ln, solid(doc, "000000")); }
            else if (k === "dash") { kids(ln, "prstDash").forEach((e) => e.remove()); place(ln, mk(doc, "a:prstDash", { val: v }), ORDER.ln); }
          }
        }
      });
    }
    const solid = (doc, hex) => mk(doc, "a:solidFill", null, mk(doc, "a:srgbClr", { val: hex.replace("#", "").toUpperCase() }));
    function shapesIn(n) {
      if (n.localName === "grpSp") return Array.from(n.getElementsByTagName("*")).filter((e) => ["sp", "cxnSp", "pic"].includes(e.localName) && e.namespaceURI === NS.p);
      if (n.localName === "graphicFrame") return Array.from(n.getElementsByTagName("*")).filter((e) => e.localName === "tc");
      if (n.localName === "AlternateContent") return inner(n);
      return [n];
    }

    // ---------- 도형 편집(삭제·순서·복사) ----------
    function spTreeOf(doc) { return path(doc.documentElement, "cSld/spTree"); }
    function maxId(doc) { let m = 1; for (const e of doc.getElementsByTagName("*")) if (e.localName === "cNvPr") m = Math.max(m, num(e, "id", 0)); return m; }
    function addShape(doc, nodes) { const tree = spTreeOf(doc), ext = kid(tree, "extLst"); for (const n of nodes) tree.insertBefore(n, ext); }
    function cleanTiming(doc, ids) {
      const root = doc.documentElement, tm = kid(root, "timing"); if (!tm) return;
      const all = (n) => Array.from(tm.getElementsByTagName("*")).filter((e) => e.localName === n);
      for (const t of all("spTgt")) if (ids.has(t.getAttribute("spid"))) {
        let p = t; while (p && p !== tm && !(p.localName === "par" && path(p, "cTn") && path(p, "cTn").hasAttribute("presetClass"))) p = p.parentElement;
        if (p && p !== tm) p.remove(); else { tm.remove(); return; }
      }
      for (const b of all("bldP").concat(all("bldGraphic"), all("bldOleChart"), all("bldDgm"))) if (ids.has(b.getAttribute("spid"))) b.remove();
      let again = true;
      while (again) { again = false; for (const p of all("par")) { const cl2 = path(p, "cTn/childTnLst"); if (cl2 && !cl2.firstElementChild) { p.remove(); again = true; } } }
      if (!all("spTgt").length) tm.remove();
    }
    function delSel() {
      if (!sel.length) return;
      change([curPath()], () => {
        const ids = new Set();
        for (const n of sel) { for (const e of n.getElementsByTagName("*")) if (e.localName === "cNvPr") ids.add(e.getAttribute("id")); n.remove(); }
        cleanTiming(D(curPath()), ids);
        sel = [];
      });
    }
    function zorder(how) {
      if (!sel.length) return;
      change([curPath()], () => {
        const tree = spTreeOf(D(curPath())), shapes = () => kids(tree).filter((c) => !["nvGrpSpPr", "grpSpPr", "extLst"].includes(c.localName));
        const ordered = shapes().filter((n) => sel.includes(n));
        if (how === "front") { const ext = kid(tree, "extLst"); for (const n of ordered) tree.insertBefore(n, ext); }
        else if (how === "back") { const anchor = kid(tree, "grpSpPr"); for (const n of ordered.slice().reverse()) anchor.after(n); }
        else if (how === "fwd") { for (const n of ordered.slice().reverse()) { const s = shapes(), i = s.indexOf(n), nx = s[i + 1]; if (nx && !sel.includes(nx)) nx.after(n); } }
        else if (how === "back1") { for (const n of ordered) { const s = shapes(), i = s.indexOf(n), pv = s[i - 1]; if (pv && !sel.includes(pv)) pv.before(n); } }
      });
    }
    let clip = null, pasteN = 0;
    function copy() {
      if (editing || !sel.length) return;
      const p = curPath(), rl = rels(p), r = {};
      const items = sel.map((n) => { for (const e of n.getElementsByTagName("*")) for (const a of Array.from(e.attributes)) if (a.namespaceURI === NS.r && rl.get(a.value)) { const q = rl.get(a.value); r[a.value] = { type: q.type, path: q.path, target: q.target, ext: q.ext }; } for (const a of Array.from(n.attributes)) if (a.namespaceURI === NS.r && rl.get(a.value)) { const q = rl.get(a.value); r[a.value] = { type: q.type, path: q.path, target: q.target, ext: q.ext }; } return new XMLSerializer().serializeToString(n); });
      clip = { items, rels: r, src: p }; pasteN = 0;
      Fx.status(`도형 ${items.length}개 복사함`);
    }
    function cut() { copy(); delSel(); }
    function clonePart(pth) {
      const m = /^(.*?)(\d*)(\.\w+)$/.exec(pth), np = nextName(m[1], m[3]);
      const s = partStr(pth); if (s == null) return pth;
      setDoc(np, parseXml(s));
      const rs = partStr(relsPath(pth)); if (rs != null) setDoc(relsPath(np), parseXml(rs));
      const ct = ctOf(pth); if (ct) addOverride(np, ct);
      return np;
    }
    const CLONE_T = /\/(chart|diagramData|diagramLayout|diagramQuickStyle|diagramColors|diagramDrawing)$/;
    function paste(intoSame) {
      if (!clip) return;
      const p = curPath(), doc = D(p);
      change(slideParts(p).concat(clip.items.length ? [] : []), () => {
        const map = {}, cloned = {};
        let id = maxId(doc);
        const nodes = clip.items.map((s) => frag(doc, s)[0]);
        const same = clip.src === p;
        pasteN = same ? pasteN + 1 : 0;
        for (const n of nodes) {
          const els = [n, ...n.getElementsByTagName("*")];
          for (const e of els) {
            if (e.localName === "cNvPr") { e.setAttribute("id", ++id); }
            for (const a of Array.from(e.attributes)) if (a.namespaceURI === NS.r && clip.rels[a.value]) {
              const q = clip.rels[a.value];
              if (!map[a.value]) { let tp = q.path; if (!q.ext && CLONE_T.test(q.type)) { tp = cloned[q.path] || (cloned[q.path] = clonePart(q.path)); } map[a.value] = addRel(p, q.type, q.ext ? q.target : tp, q.ext); }
              e.setAttributeNS(NS.r, a.name, map[a.value]);
            }
          }
          // SmartArt: 데이터 파트 안 relId 도 새 이름으로
          for (const k in cloned) if (/diagrams\/data/.test(k)) { const dd = D(cloned[k]); if (dd) for (const e of dd.getElementsByTagName("*")) if (e.localName === "dataModelExt" && map[e.getAttribute("relId")]) { e.setAttribute("relId", map[e.getAttribute("relId")]); touch(cloned[k]); } }
        }
        addShape(doc, nodes);
        if (pasteN) { const x = slideCtx(p); for (const n of nodes) { const r = rectOf(n, x); if (r) setRect(n, Object.assign({}, r, { x: r.x + 228600 * pasteN, y: r.y + 228600 * pasteN, rot: null })); } }
        sel = nodes;
      });
    }
    function dup() { if (!sel.length) return; const c = clip; copy(); paste(); clip = c || clip; }

    // ---------- 회전 · 반전 · 투명도 ----------
    const canXf = (n) => n.localName !== "graphicFrame";
    function rotate90(d) {
      if (!sel.length) return; const x = slideCtx(curPath());
      change([curPath()], () => { for (const n of sel.filter(canXf)) { const r = rectOf(n, x); if (r) setRect(n, Object.assign({}, r, { rot: (r.rot || 0) + d })); } });
    }
    function flip(hv) {
      if (!sel.length) return; const x = slideCtx(curPath());
      change([curPath()], () => {
        for (const n of sel.filter(canXf)) {
          const r = rectOf(n, x); if (!r) continue; setRect(n, Object.assign({}, r, { rot: null }));
          for (const t of inner(n)) { const e = xfEl(t, true); const k = "flip" + hv; if (bool(attr(e, k, "0"))) e.removeAttribute(k); else e.setAttribute(k, "1"); }
        }
      });
    }
    function setAlpha(pct) {
      if (editing) endEdit(); if (!sel.length) return;
      change([curPath()], () => {
        for (const n0 of sel) for (const n of shapesIn(n0)) {
          const pr = n.localName === "tc" ? kid(n, "tcPr") : kid(n, "spPr"); let sf = kid(pr, "solidFill");
          if (!sf && pr && n.localName !== "tc") { const fl = shapeFillLine(n, slideCtx(curPath()), phChain(n, slideCtx(curPath()))).fill; if (fl && fl.t === "solid") { sf = solid(n.ownerDocument, toHex(fl.c)); setFill(pr, ORDER.spPr, sf); } }
          const c = colorChild(sf); if (!c) continue;
          kids(c, "alpha").forEach((a) => a.remove());
          if (pct > 0) c.append(mk(n.ownerDocument, "a:alpha", { val: Math.round((100 - pct) * 1000) }));
        }
      });
    }
    // ---------- 문단 명령(글머리·번호·줄 간격·수준) ----------
    function pPrOf(p) { return kid(p, "pPr") || p.insertBefore(mk(p.ownerDocument, "a:pPr"), p.firstChild); }
    function paraCmd(fn, label) {
      if (editing) {
        const inn = editing.inner, s = getSelection(), rg = s.rangeCount ? s.getRangeAt(0) : null;
        const blocks = Array.from(inn.children); let idx = blocks.map((b, i) => (rg && rg.intersectsNode(b) ? i : -1)).filter((i) => i >= 0); if (!idx.length) idx = blocks.map((_, i) => i);
        const hasBu = buKind(blocks.filter((b, i) => idx.includes(i))[0]);
        const node = editing.node, tx0 = editing.tx;
        endEdit();
        const tx = tx0 || kid(node, "txBody"); if (!tx) return;
        change([curPath()], () => { const ps = kids(tx, "p"); idx.forEach((i) => ps[i] && fn(pPrOf(ps[i]), ps[i], hasBu)); });
        const inn2 = slideEl && Array.from(slideEl.querySelectorAll(".px-text")).find((q) => q.__tx === tx);
        if (inn2) startEdit(inn2, inn2.closest(".px-front > [data-top]"), null);
        return;
      }
      if (!sel.length) return;
      const d0 = divOf(sel[0]), hasBu = buKind(d0 && d0.querySelector(".px-p"));
      change([curPath()], () => { for (const n of sel) for (const tx of txBodiesOf(n)) for (const p of kids(tx, "p")) fn(pPrOf(p), p, hasBu); });
      void label;
    }
    function clearBu(pPr) { kids(pPr).filter((c) => /^bu(None|Char|AutoNum|Blip|Font|FontTx)$/.test(c.localName)).forEach((c) => c.remove()); }
    function buKind(pd) { const b = pd && pd.querySelector(".px-bu"); if (!b) return null; return /^\(?[0-9a-zA-Z\u2460-\u2473]+[.)]?\)?$/.test(b.textContent.trim()) && b.textContent.trim() !== "o" ? "num" : "char"; }
    function bullets(kind) {
      paraCmd((pPr, p, cur) => {
        const doc = pPr.ownerDocument; clearBu(pPr);
        if (cur === kind) { place(pPr, mk(doc, "a:buNone"), ORDER.pPr); return; }
        if (!pPr.hasAttribute("marL")) pPr.setAttribute("marL", 342900); if (!pPr.hasAttribute("indent")) pPr.setAttribute("indent", -342900);
        if (kind === "num") place(pPr, mk(doc, "a:buAutoNum", { type: "arabicPeriod" }), ORDER.pPr);
        else { place(pPr, mk(doc, "a:buFont", { typeface: "Arial", panose: "020B0604020202020204", pitchFamily: "34", charset: "0" }), ORDER.pPr); place(pPr, mk(doc, "a:buChar", { char: "•" }), ORDER.pPr); }
      });
    }
    function lineSpacing(v) { paraCmd((pPr) => { kids(pPr, "lnSpc").forEach((e) => e.remove()); place(pPr, mk(pPr.ownerDocument, "a:lnSpc", null, mk(pPr.ownerDocument, "a:spcPct", { val: Math.round(v * 100000) })), ORDER.pPr); }); }
    function level(d) {
      paraCmd((pPr) => {
        const lv = Math.max(0, Math.min(8, num(pPr, "lvl", 0) + d)); if (lv === num(pPr, "lvl", 0)) return;
        if (lv) pPr.setAttribute("lvl", lv); else pPr.removeAttribute("lvl");
        if (pPr.hasAttribute("marL")) pPr.setAttribute("marL", Math.max(0, num(pPr, "marL", 0) + d * 457200));
      });
    }
    // ---------- 맞춤 · 간격 ----------
    function alignCmd(how) {
      if (!sel.length) return; const x = slideCtx(curPath());
      const items = sel.map((n) => ({ n, r: rectOf(n, x) })).filter((q) => q.r);
      const ref = items.length > 1 ? bbox(items.map((q) => q.r)) : { x: 0, y: 0, w: SW, h: SH };
      change([curPath()], () => {
        if (how === "distH" || how === "distV") {
          if (items.length < 3) return;
          const H2 = how === "distH", key = H2 ? "x" : "y", sz2 = H2 ? "w" : "h";
          items.sort((a, b) => a.r[key] - b.r[key]);
          const total = items.reduce((s, q) => s + q.r[sz2], 0), span = (items[items.length - 1].r[key] + items[items.length - 1].r[sz2]) - items[0].r[key], gap = (span - total) / (items.length - 1);
          let pos = items[0].r[key];
          for (const q of items) { setRect(q.n, Object.assign({}, q.r, { [key]: pos, rot: null })); pos += q.r[sz2] + gap; }
          return;
        }
        for (const q of items) {
          const r = Object.assign({}, q.r, { rot: null });
          if (how === "l") r.x = ref.x; else if (how === "c") r.x = ref.x + (ref.w - r.w) / 2; else if (how === "r") r.x = ref.x + ref.w - r.w;
          else if (how === "t") r.y = ref.y; else if (how === "m") r.y = ref.y + (ref.h - r.h) / 2; else if (how === "b") r.y = ref.y + ref.h - r.h;
          setRect(q.n, r);
        }
      });
    }
    function nextObj(d) {
      const x = slideCtx(curPath()), all = kids(path(x.sroot, "cSld/spTree")).filter((n) => rectOf(n, x));
      if (!all.length) return; const i = sel.length ? all.indexOf(sel[sel.length - 1]) : -1;
      sel = [all[(i + d + all.length) % all.length]]; drawSel(); updateTools();
    }
    // ---------- 그룹 ----------
    function groupSel() {
      if (editing) endEdit();
      if (sel.length < 2) return Fx.status("두 개 이상 고르세요");
      if (sel.some((n) => phOf(n))) return Fx.status("개체 틀(자리 표시자)은 그룹으로 묶을 수 없습니다");
      const x = slideCtx(curPath());
      change([curPath()], () => {
        const doc = D(curPath()), tree = spTreeOf(doc), ordered = kids(tree).filter((n) => sel.includes(n));
        const bb = bbox(ordered.map((n) => rectOf(n, x))), id = maxId(doc) + 1;
        const g = frag(doc, `<p:grpSp><p:nvGrpSpPr><p:cNvPr id="${id}" name="그룹 ${id}"/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr><a:xfrm><a:off x="${Math.round(bb.x)}" y="${Math.round(bb.y)}"/><a:ext cx="${Math.round(bb.w)}" cy="${Math.round(bb.h)}"/><a:chOff x="${Math.round(bb.x)}" y="${Math.round(bb.y)}"/><a:chExt cx="${Math.round(bb.w)}" cy="${Math.round(bb.h)}"/></a:xfrm></p:grpSpPr></p:grpSp>`)[0];
        ordered[ordered.length - 1].after(g);
        for (const n of ordered) g.append(n);
        sel = [g];
      });
    }
    function ungroupSel() {
      if (editing) endEdit();
      const gs = sel.filter((n) => n.localName === "grpSp"); if (!gs.length) return;
      const x = slideCtx(curPath());
      change([curPath()], () => {
        const out = sel.filter((n) => n.localName !== "grpSp");
        for (const g of gs) {
          const r = readXf(path(g, "grpSpPr/xfrm")); if (!r) continue;
          const sx = r.chW ? r.w / r.chW : 1, sy = r.chH ? r.h / r.chH : 1, gcx = r.x + r.w / 2, gcy = r.y + r.h / 2, th = (r.rot * Math.PI) / 180;
          for (const c of kids(g).filter((q) => !["nvGrpSpPr", "grpSpPr"].includes(q.localName))) {
            const cr = rectOf(c, x);
            if (cr) {
              let nx = r.x + (cr.x - r.chX) * sx, ny = r.y + (cr.y - r.chY) * sy; const nw = cr.w * sx, nh = cr.h * sy;
              if (r.rot) { const cx = nx + nw / 2 - gcx, cy = ny + nh / 2 - gcy; const rx = cx * Math.cos(th) - cy * Math.sin(th), ry = cx * Math.sin(th) + cy * Math.cos(th); nx = gcx + rx - nw / 2; ny = gcy + ry - nh / 2; }
              g.before(c); setRect(c, { x: nx, y: ny, w: nw, h: nh, rot: c.localName === "graphicFrame" ? null : (cr.rot || 0) + (r.rot || 0) });
            } else g.before(c);
            out.push(c);
          }
          g.remove();
        }
        sel = out;
      });
    }
    // ---------- 표 행·열 ----------
    function blankTc(src) {
      const doc = src.ownerDocument, n = src.cloneNode(true);
      for (const a of ["gridSpan", "rowSpan", "hMerge", "vMerge"]) n.removeAttribute(a);
      const tx = kid(n, "txBody");
      if (tx) { const ps = kids(tx, "p"), first = ps[0], r0 = first && kids(first).find(RUNLIKE), rp = r0 && kid(r0, "rPr"); ps.forEach((p) => p.remove()); const p = mk(doc, "a:p"); if (first && kid(first, "pPr")) p.append(kid(first, "pPr").cloneNode(true)); p.append(rp ? rename(doc, rp, "a:endParaRPr") : mk(doc, "a:endParaRPr", { lang: "ko-KR", altLang: "en-US" })); tx.append(p); }
      return n;
    }
    function tableOp(op) {
      if (editing) endEdit();
      const frame = sel[0]; const tbl = frame && path(frame, "graphic/graphicData/tbl"); if (!tbl) return;
      let tc = lastCell && tbl.contains(lastCell) ? lastCell : kids(kids(tbl, "tr")[0], "tc")[0];
      cellSel = null;
      // 합친 칸은 행·열을 넣고 지운 뒤 늘이고 줄여서 다시 쓴다
      const merged = blocks(tbl).filter((b) => b.r2 > b.r1 || b.c2 > b.c1).map((b) => ({ r1: b.r1, c1: b.c1, r2: b.r2, c2: b.c2 }));
      const p0 = tcPos(tbl, tc) || { r: 0, c: 0 };
      const shift = (k, d, a1, a2) => { for (const b of merged) { if (d > 0) { if (b[a1] >= k) { b[a1]++; b[a2]++; } else if (b[a2] >= k) b[a2]++; } else { if (b[a1] > k) { b[a1]--; b[a2]--; } else if (b[a2] >= k) b[a2]--; } } };
      if (op === "rowAbove") shift(p0.r, 1, "r1", "r2"); else if (op === "rowBelow") shift(p0.r + 1, 1, "r1", "r2");
      else if (op === "colLeft") shift(p0.c, 1, "c1", "c2"); else if (op === "colRight") shift(p0.c + 1, 1, "c1", "c2");
      else if (op === "delRow" && kids(tbl, "tr").length > 1) shift(p0.r, -1, "r1", "r2"); else if (op === "delCol" && kids(kid(tbl, "tblGrid"), "gridCol").length > 1) shift(p0.c, -1, "c1", "c2");
      change([curPath()], () => {
        tableOpRaw();
        if (merged.length) applyBlocks(tbl, merged);
      });
      function tableOpRaw() {
        const tr = tc.parentElement, rows = kids(tbl, "tr"), ri = rows.indexOf(tr), ci = kids(tr, "tc").indexOf(tc), grid = kid(tbl, "tblGrid"), cols = kids(grid, "gridCol");
        const ext = path(frame, "xfrm/ext"), add = (k, v) => ext && ext.setAttribute(k, Math.max(0, num(ext, k, 0) + Math.round(v)));
        const h = num(tr, "h", 370840), w = num(cols[ci], "w", 914400);
        if (op === "rowAbove" || op === "rowBelow") { const nr = tr.cloneNode(false); for (const c of kids(tr, "tc")) nr.append(blankTc(c)); if (op === "rowAbove") tr.before(nr); else tr.after(nr); add("cy", h); lastCell = kids(nr, "tc")[ci] || null; }
        else if (op === "colLeft" || op === "colRight") {
          const g = mk(tbl.ownerDocument, "a:gridCol", { w }); if (op === "colLeft") cols[ci].before(g); else cols[ci].after(g);
          for (const r of rows) { const cs = kids(r, "tc"), ref = cs[Math.min(ci, cs.length - 1)]; if (!ref) continue; const nc = blankTc(ref); if (op === "colLeft") ref.before(nc); else ref.after(nc); }
          add("cx", w);
        } else if (op === "delRow") { if (rows.length < 2) return; tr.remove(); add("cy", -h); lastCell = null; }
        else if (op === "delCol") { if (cols.length < 2) return; cols[ci].remove(); for (const r of rows) { const c = kids(r, "tc")[ci]; if (c) c.remove(); } add("cx", -w); lastCell = null; }
      }
    }
    // ---------- 표 칸 고르기 · 합치기 · 나누기 ----------
    // pptx 표는 격자 칸마다 a:tc 가 하나씩 있다. 합친 칸 = 왼쪽 위 칸에 gridSpan/rowSpan, 가려진 칸에 hMerge/vMerge.
    const tcGrid = (tbl) => kids(tbl, "tr").map((tr) => kids(tr, "tc"));
    function tcPos(tbl, tc) { const g = tcGrid(tbl); for (let r = 0; r < g.length; r++) { const c = g[r].indexOf(tc); if (c >= 0) return { r, c }; } return null; }
    // 합친 칸 묶음(왼쪽 위 기준)
    function blocks(tbl) {
      const out = [];
      tcGrid(tbl).forEach((row, r) => row.forEach((tc, c) => { if (bool(attr(tc, "hMerge", "0")) || bool(attr(tc, "vMerge", "0"))) return; const w = num(tc, "gridSpan", 1), h = num(tc, "rowSpan", 1); out.push({ r1: r, c1: c, r2: r + h - 1, c2: c + w - 1, tc }); }));
      return out;
    }
    // 합친 칸 목록대로 merge 속성을 다시 쓴다(행·열을 넣고 지운 뒤)
    function applyBlocks(tbl, list) {
      const grid = tcGrid(tbl);
      for (const row of grid) for (const tc of row) for (const a of ["gridSpan", "rowSpan", "hMerge", "vMerge"]) tc.removeAttribute(a);
      for (const b of list) {
        if (b.r2 < b.r1 || b.c2 < b.c1 || (b.r1 === b.r2 && b.c1 === b.c2)) continue;
        const w = b.c2 - b.c1 + 1, h = b.r2 - b.r1 + 1;
        for (let r = b.r1; r <= b.r2; r++) for (let c = b.c1; c <= b.c2; c++) {
          const tc = grid[r] && grid[r][c]; if (!tc) continue;
          if (r === b.r1 && c === b.c1) { if (w > 1) tc.setAttribute("gridSpan", w); if (h > 1) tc.setAttribute("rowSpan", h); continue; }
          if (r === b.r1) { tc.setAttribute("hMerge", "1"); if (h > 1) tc.setAttribute("rowSpan", h); }
          else { if (c === b.c1) { if (w > 1) tc.setAttribute("gridSpan", w); } else tc.setAttribute("hMerge", "1"); tc.setAttribute("vMerge", "1"); }
        }
      }
    }
    // 범위가 합친 칸을 반만 걸치면 그 칸 전체로 넓힌다
    function grow(tbl, g) {
      const bs = blocks(tbl); let ch = true;
      while (ch) { ch = false; for (const b of bs) if (b.r1 <= g.r2 && b.r2 >= g.r1 && b.c1 <= g.c2 && b.c2 >= g.c1 && (b.r1 < g.r1 || b.r2 > g.r2 || b.c1 < g.c1 || b.c2 > g.c2)) { g.r1 = Math.min(g.r1, b.r1); g.r2 = Math.max(g.r2, b.r2); g.c1 = Math.min(g.c1, b.c1); g.c2 = Math.max(g.c2, b.c2); ch = true; } }
      return g;
    }
    function markCells() {
      const fr = slideEl && [...slideEl.querySelectorAll("td[data-tx]")];
      for (const td of fr || []) {
        const tc = td.__tc, tbl = tc && tc.parentElement && tc.parentElement.parentElement;
        let on = false;
        if (cellSel && tbl === cellSel.tbl) { const p = tcPos(tbl, tc); on = p && p.r >= cellSel.r1 && p.r <= cellSel.r2 && p.c >= cellSel.c1 && p.c <= cellSel.c2; }
        else on = tc === lastCell;
        td.classList.toggle("px-cellsel", !!on);
      }
    }
    function setCellRange(tbl, a, b) {
      cellSel = grow(tbl, { tbl, r1: Math.min(a.r, b.r), c1: Math.min(a.c, b.c), r2: Math.max(a.r, b.r), c2: Math.max(a.c, b.c) });
      markCells();
      const n = (cellSel.r2 - cellSel.r1 + 1) * (cellSel.c2 - cellSel.c1 + 1);
      // 칸 하나면 상태를 비우지 않고 슬라이드 번호로 — 비우면 도구 줄 한 줄이 사라졌다 생겨 슬라이드가 바들거렸다
      Fx.status(n > 1 ? `칸 ${cellSel.r2 - cellSel.r1 + 1}×${cellSel.c2 - cellSel.c1 + 1} 고름 — 우클릭 「칸 합치기」` : `슬라이드 ${cur + 1} / ${SL.length}`);
    }
    // 고른 표 안에서 칸 누르기·끌기·Shift+누르기 → 칸 범위
    function startCellSel(e, td, frame) {
      const tbl = path(frame, "graphic/graphicData/tbl"); if (!tbl) return;
      const here = tcPos(tbl, td.__tc); if (!here) return;
      const anchor = e.shiftKey && lastCell && tbl.contains(lastCell) ? tcPos(tbl, lastCell) : here;
      if (!e.shiftKey) lastCell = td.__tc;
      setCellRange(tbl, anchor, here); updateTools();
      drag = { move: (ev) => {
        // 선택 상자 등 덧층이 위에 있어도 그 아래 칸을 찾는다
        const d2 = document.elementsFromPoint(ev.clientX, ev.clientY).map((q) => q.closest && q.closest("td[data-tx]")).find((q) => q && q.__tc);
        if (!d2 || !d2.__tc || !tbl.contains(d2.__tc)) return;
        const p2 = tcPos(tbl, d2.__tc); if (p2) setCellRange(tbl, anchor, p2);
      }, up: () => {} };   // 끌기는 편집기 공통 pointermove/pointerup 이 부른다
    }
    function blankTxBody(tc) { const b = blankTc(tc); return kid(b, "txBody"); }
    function mergeCells() {
      if (editing) endEdit();
      const g = cellSel; if (!g || !sel[0] || !sel[0].contains(g.tbl)) { Fx.status("표에서 합칠 칸을 고르세요 (끌거나 Shift+누르기)"); return; }
      if (g.r1 === g.r2 && g.c1 === g.c2) { Fx.status("합칠 칸을 두 개 이상 고르세요 (끌거나 Shift+누르기)"); return; }
      change([curPath()], () => {
        const grid = tcGrid(g.tbl), top = grid[g.r1][g.c1], w = g.c2 - g.c1 + 1, h = g.r2 - g.r1 + 1;
        let tx = kid(top, "txBody");
        const keepTop = hasText(tx);
        for (let r = g.r1; r <= g.r2; r++) for (let c = g.c1; c <= g.c2; c++) {
          const tc = grid[r][c]; if (!tc) continue;
          for (const a of ["gridSpan", "rowSpan", "hMerge", "vMerge"]) tc.removeAttribute(a);
          if (tc === top) continue;
          // 글이 있는 칸의 문단은 왼쪽 위 칸으로 모은다(PowerPoint 와 같음)
          const t2 = kid(tc, "txBody");
          if (hasText(t2) && tx) {
            if (!keepTop && !hasText(tx)) kids(tx, "p").forEach((p) => p.remove());
            for (const p of kids(t2, "p")) tx.append(p.cloneNode(true));
            const nb = blankTxBody(tc); if (nb) t2.replaceWith(nb);
          }
          if (r === g.r1) tc.setAttribute("hMerge", "1");
          else { if (c === g.c1) { if (w > 1) tc.setAttribute("gridSpan", w); } else tc.setAttribute("hMerge", "1"); tc.setAttribute("vMerge", "1"); }
          if (r === g.r1 && h > 1) tc.setAttribute("rowSpan", h);
        }
        if (w > 1) top.setAttribute("gridSpan", w);
        if (h > 1) top.setAttribute("rowSpan", h);
        lastCell = top;
      });
      cellSel = { ...g }; markCells();
      Fx.status(`칸 ${(g.r2 - g.r1 + 1) * (g.c2 - g.c1 + 1)}개를 합쳤습니다`);
    }
    // 합친 칸 나누기: 고른 범위(없으면 마지막 칸) 안의 합친 칸을 모두 원래 칸으로
    function splitCells() {
      if (editing) endEdit();
      const frame = sel[0], tbl = frame && path(frame, "graphic/graphicData/tbl"); if (!tbl) return;
      let g = cellSel && cellSel.tbl === tbl ? cellSel : null;
      if (!g && lastCell && tbl.contains(lastCell)) { const p = tcPos(tbl, lastCell); g = { r1: p.r, c1: p.c, r2: p.r, c2: p.c }; }
      if (!g) return;
      const hit = blocks(tbl).filter((b) => (b.r2 > b.r1 || b.c2 > b.c1) && b.r1 <= g.r2 && b.r2 >= g.r1 && b.c1 <= g.c2 && b.c2 >= g.c1);
      if (!hit.length) { Fx.status("나눌 합친 칸이 없습니다"); return; }
      change([curPath()], () => {
        const grid = tcGrid(tbl);
        for (const b of hit) for (let r = b.r1; r <= b.r2; r++) for (let c = b.c1; c <= b.c2; c++) { const tc = grid[r] && grid[r][c]; if (tc) for (const a of ["gridSpan", "rowSpan", "hMerge", "vMerge"]) tc.removeAttribute(a); }
      });
      Fx.status(`합친 칸 ${hit.length}개를 나눴습니다`);
    }
    const isMergedAt = (frame) => { const tbl = frame && path(frame, "graphic/graphicData/tbl"); if (!tbl) return false; const g = cellSel && cellSel.tbl === tbl ? cellSel : lastCell && tbl.contains(lastCell) ? (() => { const p = tcPos(tbl, lastCell); return { r1: p.r, c1: p.c, r2: p.r, c2: p.c }; })() : null; return !!g && blocks(tbl).some((b) => (b.r2 > b.r1 || b.c2 > b.c1) && b.r1 <= g.r2 && b.r2 >= g.r1 && b.c1 <= g.c2 && b.c2 >= g.c1); };

    // ---------- 발표자 노트 ----------
    let notesLoaded = null, notesTimer = 0;
    const notesBodyOf = (np) => { const d = D(np); if (!d) return null; const tree = spTreeOf(d); return kids(tree).find((n) => { const ph = phOf(n); return ph && ph.type === "body"; }) || null; };
    function notesMasterPath() { for (const r of rels(PRES).values()) if (r.type.endsWith("/notesMaster")) return r.path; return null; }
    function loadNotes() {
      clearTimeout(notesTimer);
      if (masterMode) { notesLoaded = null; notesTa.value = ""; notesTa.disabled = true; notesTa.placeholder = "마스터 보기에는 노트가 없습니다"; return; }
      const sp = curPath(); notesLoaded = null; notesTa.disabled = false;
      if (!sp) { notesTa.value = ""; notesTa.disabled = true; return; }
      const np = relOf(sp, "notesSlide"), body = np && notesBodyOf(np);
      let t = "";
      if (body) t = kids(kid(body, "txBody"), "p").map((p) => kids(p).map((c) => (c.localName === "br" ? "\n" : RUNLIKE(c) && kid(c, "t") ? kid(c, "t").textContent : "")).join("")).join("\n");
      if (VO) notesTa.placeholder = "노트 없음";
      else if (!np && !notesMasterPath()) { notesTa.disabled = true; notesTa.placeholder = "이 파일에는 노트 마스터가 없어 노트를 추가할 수 없습니다"; }
      else notesTa.placeholder = "슬라이드 노트를 입력하려면 클릭하십시오";
      notesTa.value = t; notesLoaded = { sp, t };
    }
    function saveNotes() {
      if (VO || masterMode) return;
      clearTimeout(notesTimer);
      if (!notesLoaded || notesTa.value === notesLoaded.t) return;
      const sp = notesLoaded.sp; if (!D(sp)) return;
      let np = relOf(sp, "notesSlide");
      const probe = np || nextName("ppt/notesSlides/notesSlide", ".xml");
      const before = snap([probe, relsPath(probe), relsPath(sp), CTP]);
      if (!np) {
        const nm = notesMasterPath(); if (!nm) return;
        np = probe;
        setDoc(np, parseXml(`<?xml version="1.0" encoding="UTF-8" standalone="yes"?><p:notes ${NSDECL}><p:cSld><p:spTree><p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr/><p:sp><p:nvSpPr><p:cNvPr id="2" name="슬라이드 이미지 개체 틀 1"/><p:cNvSpPr><a:spLocks noGrp="1" noRot="1" noChangeAspect="1"/></p:cNvSpPr><p:nvPr><p:ph type="sldImg"/></p:nvPr></p:nvSpPr><p:spPr/></p:sp><p:sp><p:nvSpPr><p:cNvPr id="3" name="슬라이드 노트 개체 틀 2"/><p:cNvSpPr><a:spLocks noGrp="1"/></p:cNvSpPr><p:nvPr><p:ph type="body" idx="1"/></p:nvPr></p:nvSpPr><p:spPr/><p:txBody><a:bodyPr/><a:lstStyle/><a:p><a:endParaRPr lang="ko-KR" altLang="en-US"/></a:p></p:txBody></p:sp></p:spTree></p:cSld><p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr></p:notes>`));
        setDoc(relsPath(np), parseXml(`<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="${NS.pr}"><Relationship Id="rId1" Type="${RT("notesMaster")}" Target="${relTarget(np, nm)}"/><Relationship Id="rId2" Type="${RT("slide")}" Target="${relTarget(np, sp)}"/></Relationships>`));
        addOverride(np, "application/vnd.openxmlformats-officedocument.presentationml.notesSlide+xml");
        addRel(sp, RT("notesSlide"), np);
      }
      const body = notesBodyOf(np); if (!body) return;
      const doc = D(np); let tx = kid(body, "txBody"); if (!tx) { tx = frag(doc, "<p:txBody><a:bodyPr/><a:lstStyle/></p:txBody>")[0]; body.append(tx); }
      kids(tx, "p").forEach((p) => p.remove());
      for (const line of notesTa.value.split("\n")) {
        const p = mk(doc, "a:p"); if (line) { const t = mk(doc, "a:t"); t.textContent = line; p.append(mk(doc, "a:r", null, mk(doc, "a:rPr", { lang: "ko-KR", altLang: "en-US", dirty: "0" }), t)); }
        p.append(mk(doc, "a:endParaRPr", { lang: "ko-KR", altLang: "en-US", dirty: "0" })); tx.append(p);
      }
      touch(np); notesLoaded.t = notesTa.value;
      record(before);
    }
    notesTa.addEventListener("input", () => { clearTimeout(notesTimer); notesTimer = setTimeout(saveNotes, 500); });
    notesTa.addEventListener("blur", saveNotes);
    // ---------- 슬라이드 숨기기 · 쇼 ----------
    function toggleHide(i) {
      if (masterBlock("숨기기를")) return;
      const s = SL[i]; if (!s) return;
      change([s.path], () => { const r = D(s.path).documentElement; if (attr(r, "show", "1") === "0") r.removeAttribute("show"); else r.setAttribute("show", "0"); }, true);
    }
    // ---------- 화면 전환(p:transition) ----------
    // dir 는 OOXML 대로 "움직이는 방향"(push dir="u" = 새 슬라이드가 아래에서 올라옴)
    const TRANS = [["none", "없음"], ["cut", "자르기"], ["fade", "페이드"], ["push", "밀어내기"], ["wipe", "닦아내기"], ["split", "나누기"], ["cover", "덮기"], ["pull", "당기기"], ["zoom", "확대/축소"], ["circle", "원형"], ["diamond", "다이아몬드"], ["plus", "더하기"], ["dissolve", "디졸브"], ["randomBar", "실선 무작위"], ["blinds", "블라인드"], ["checker", "바둑판 무늬"], ["wheel", "시계 방향 회전"], ["wedge", "부채꼴"], ["newsflash", "뉴스 속보"]];
    const D8 = [["l", "오른쪽에서"], ["r", "왼쪽에서"], ["u", "아래에서"], ["d", "위에서"], ["lu", "오른쪽 아래에서"], ["ru", "왼쪽 아래에서"], ["ld", "오른쪽 위에서"], ["rd", "왼쪽 위에서"]];
    const TOPT = {
      push: [["u", "아래에서"], ["d", "위에서"], ["l", "오른쪽에서"], ["r", "왼쪽에서"]], wipe: [["r", "왼쪽에서"], ["l", "오른쪽에서"], ["d", "위에서"], ["u", "아래에서"]],
      cover: D8, pull: D8, split: [["vert-out", "세로 바깥쪽"], ["vert-in", "세로 안쪽"], ["horz-out", "가로 바깥쪽"], ["horz-in", "가로 안쪽"]], zoom: [["in", "확대"], ["out", "축소"]],
      randomBar: [["vert", "세로"], ["horz", "가로"]], blinds: [["horz", "가로"], ["vert", "세로"]], checker: [["horz", "가로"], ["vert", "세로"]], wheel: [["1", "살 1개"], ["2", "살 2개"], ["4", "살 4개"], ["8", "살 8개"]],
    };
    const SPD = { fast: 500, med: 750, slow: 1000 };
    const TKNOWN = new Set(TRANS.map((t) => t[0]));
    // p14 등 새 전환은 비슷한 것으로 보여 준다
    const TLIKE = { reveal: "fade", flash: "fade", vortex: "zoom", ripple: "circle", honeycomb: "dissolve", glitter: "dissolve", shred: "dissolve", switch: "push", flip: "push", gallery: "push", cube: "push", conveyor: "push", pan: "push", ferris: "push", doors: "split", window: "split", box: "zoom", flythrough: "zoom", warp: "zoom", prism: "push", wheelReverse: "wheel", morph: "fade", fall: "fade", drape: "fade", curtains: "split", wind: "push", prestige: "fade", fracture: "dissolve", crush: "zoom", peelOff: "pull", pageCurlDouble: "pull", pageCurlSingle: "pull", airplane: "pull", origami: "pull", strips: "wipe", comb: "blinds", random: "fade", zoomIn: "zoom" };
    function transEl(root) {
      const direct = kid(root, "transition"); if (direct) return { tr: direct, holder: direct };
      for (const ac of kids(root, "AlternateContent")) {
        const ch = kids(ac, "Choice").map((c) => kid(c, "transition")).find(Boolean), fb = kid(kid(ac, "Fallback"), "transition");
        if (ch || fb) return { tr: ch && ch.firstElementChild && (TKNOWN.has(ch.firstElementChild.localName) || TLIKE[ch.firstElementChild.localName]) ? ch : fb || ch, fb, holder: ac };
      }
      return null;
    }
    function transOf(root) {
      const te = transEl(root); if (!te) return null;
      const tr = te.tr, ef = kids(tr).find((c) => !["sndAc", "extLst"].includes(c.localName));
      let type = ef ? ef.localName : "none";
      const dur14 = tr.getAttributeNS(NS.p14, "dur") || attr(tr, "p14:dur", null);
      const spd = attr(tr, "spd", (te.fb && attr(te.fb, "spd", null)) || "fast");
      const t = { type, shown: TKNOWN.has(type) ? type : TLIKE[type] || "fade", dir: attr(ef, "dir", null), orient: attr(ef, "orient", null), thruBlk: bool(attr(ef, "thruBlk", "0")), spokes: attr(ef, "spokes", null), spd, dur: dur14 != null ? +dur14 : SPD[spd] || 500, advClick: attr(tr, "advClick", "1") !== "0", advTm: tr.hasAttribute("advTm") ? num(tr, "advTm", 0) : null };
      if (type === "split") t.opt = (t.orient || "horz") + "-" + attr(ef, "dir", "out");
      else if (type === "wheel") t.opt = t.spokes || "4";
      else if (["randomBar", "blinds", "checker"].includes(type)) t.opt = t.dir || "horz";
      else t.opt = t.dir || (type === "zoom" ? "in" : type === "push" || type === "wipe" || type === "cover" || type === "pull" ? (TOPT[type] || [[null]])[0][0] : null);
      return t;
    }
    // 쓰기: t = { type, opt, dur(ms), advClick, advTm } 또는 null(전환 없음). PowerPoint 와 같은 모양(길이가 속도 셋에 안 맞으면 mc:AlternateContent + p14:dur)
    function writeTrans(sp, t) {
      const root = D(sp).documentElement, doc = root.ownerDocument;
      const te = transEl(root); if (te) te.holder.remove();
      if (!t || (t.type === "none" && t.advTm == null && t.advClick !== false)) return;
      const a = [];
      const spd = t.dur <= 600 ? "fast" : t.dur <= 875 ? "med" : "slow";
      if (t.advClick === false) a.push(`advClick="0"`);
      if (t.advTm != null) a.push(`advTm="${Math.round(t.advTm)}"`);
      let inner = "", o = t.opt;
      switch (t.type) {
        case "push": case "wipe": case "cover": case "pull": inner = `<p:${t.type}${o ? ` dir="${o}"` : ""}/>`; break;
        case "split": { const [or, dr] = String(o || "horz-out").split("-"); inner = `<p:split orient="${or}" dir="${dr || "out"}"/>`; break; }
        case "zoom": inner = `<p:zoom${o === "out" ? ' dir="out"' : ""}/>`; break;
        case "randomBar": case "blinds": case "checker": inner = `<p:${t.type} dir="${o || "horz"}"/>`; break;
        case "wheel": inner = `<p:wheel spokes="${o || 4}"/>`; break;
        case "none": inner = ""; break;
        default: inner = `<p:${t.type}/>`;
      }
      const plain = (extra) => `<p:transition spd="${spd}"${extra || ""}${a.length ? " " + a.join(" ") : ""}${inner ? `>${inner}</p:transition>` : "/>"}`;
      const xml = Math.abs((SPD[spd] || 500) - t.dur) < 1 ? plain() : `<mc:AlternateContent xmlns:mc="${NS.mc}"><mc:Choice xmlns:p14="${NS.p14}" Requires="p14">${plain(` p14:dur="${Math.round(t.dur)}"`)}</mc:Choice><mc:Fallback>${plain()}</mc:Fallback></mc:AlternateContent>`;
      const node = frag(doc, xml)[0];
      const ref = kids(root).find((c) => ["timing", "extLst"].includes(c.localName) || (c.localName === "AlternateContent" && c.getElementsByTagNameNS(NS.p, "timing").length));
      root.insertBefore(node, ref || null);
    }
    // 전환 움직임(Web Animations) — 새 슬라이드 층 newL, 옛 층 oldL
    function transAnims(t, oldL, newL) {
      if (!t || t.shown === "cut" || t.shown === "none" || !oldL) { if (t && t.thruBlk && oldL) {} return []; }
      const o = { duration: Math.max(50, t.dur), easing: "ease-in-out", fill: "both" }, run = [], A = (el, kf) => run.push(el.animate(kf, o));
      const V = { l: [-1, 0], r: [1, 0], u: [0, -1], d: [0, 1], lu: [-1, -1], ru: [1, -1], ld: [-1, 1], rd: [1, 1] };
      const tr = (x, y) => `translate(${x * 100}%, ${y * 100}%)`, opt = t.opt;
      const top = (el) => { el.style.zIndex = 3; };
      switch (t.shown) {
        case "push": { const [x, y] = V[opt || "l"] || V.l; A(newL, [{ transform: tr(-x, -y) }, { transform: tr(0, 0) }]); A(oldL, [{ transform: tr(0, 0) }, { transform: tr(x, y) }]); break; }
        case "cover": { const [x, y] = V[opt || "l"] || V.l; A(newL, [{ transform: tr(-x, -y) }, { transform: tr(0, 0) }]); break; }
        case "pull": { const [x, y] = V[opt || "l"] || V.l; top(oldL); A(oldL, [{ transform: tr(0, 0) }, { transform: tr(x, y) }]); break; }
        case "wipe": { const f = { r: "inset(0 100% 0 0)", l: "inset(0 0 0 100%)", d: "inset(0 0 100% 0)", u: "inset(100% 0 0 0)" }[opt || "l"] || "inset(0 0 0 100%)"; A(newL, [{ clipPath: f }, { clipPath: "inset(0 0 0 0)" }]); break; }
        case "split": { const [or, dr] = String(opt || "horz-out").split("-"), c = or === "vert" ? "inset(0 50% 0 50%)" : "inset(50% 0 50% 0)"; if (dr === "in") { top(oldL); A(oldL, [{ clipPath: "inset(0 0 0 0)" }, { clipPath: c }]); } else A(newL, [{ clipPath: c }, { clipPath: "inset(0 0 0 0)" }]); break; }
        case "zoom": if (opt === "out") { top(oldL); A(oldL, [{ transform: "scale(1)", opacity: 1 }, { transform: "scale(1.6)", opacity: 0 }]); } else A(newL, [{ transform: "scale(0.3)", opacity: 0 }, { transform: "scale(1)", opacity: 1 }]); break;
        case "circle": A(newL, [{ clipPath: "circle(0% at 50% 50%)" }, { clipPath: "circle(75% at 50% 50%)" }]); break;
        case "diamond": A(newL, [{ clipPath: "polygon(50% 50%, 50% 50%, 50% 50%, 50% 50%)" }, { clipPath: "polygon(50% -50%, 150% 50%, 50% 150%, -50% 50%)" }]); break;
        case "plus": A(newL, [{ clipPath: "polygon(50% 50%,50% 50%,50% 50%,50% 50%,50% 50%,50% 50%,50% 50%,50% 50%,50% 50%,50% 50%,50% 50%,50% 50%)" }, { clipPath: "polygon(35% 0,65% 0,65% 35%,100% 35%,100% 65%,65% 65%,65% 100%,35% 100%,35% 65%,0 65%,0 35%,35% 35%)", offset: 0.6 }, { clipPath: "polygon(0 0,100% 0,100% 0,100% 0,100% 100%,100% 100%,100% 100%,0 100%,0 100%,0 100%,0 0,0 0)" }]); break;
        case "newsflash": A(newL, [{ transform: "scale(0) rotate(-720deg)" }, { transform: "scale(1) rotate(0deg)" }]); break;
        case "blinds": case "checker": case "randomBar": { const v = opt === "vert"; const steps = []; for (let i = 0; i <= 10; i++) steps.push({ clipPath: v ? `inset(0 ${100 - i * 10}% 0 0)` : `inset(0 0 ${100 - i * 10}% 0)`, opacity: Math.min(1, i / 5) }); A(newL, steps); break; }
        case "wheel": case "wedge": A(newL, [{ clipPath: "circle(0% at 50% 50%)", opacity: 0 }, { clipPath: "circle(75% at 50% 50%)", opacity: 1 }]); break;
        default:
          if (t.thruBlk) { A(oldL, [{ opacity: 1 }, { opacity: 0, offset: 0.5 }, { opacity: 0 }]); A(newL, [{ opacity: 0 }, { opacity: 0, offset: 0.5 }, { opacity: 1 }]); }
          else A(newL, [{ opacity: 0 }, { opacity: 1 }]);
      }
      return run;
    }

    // ---------- 애니메이션(p:timing) 읽기 ----------
    const condDelay = (cTn) => { const c = path(cTn, "stCondLst/cond"); const v = c && c.getAttribute("delay"); return v && v !== "indefinite" ? +v || 0 : 0; };
    function mainSeqOf(tm) { return tm ? Array.from(tm.getElementsByTagNameNS(NS.p, "cTn")).find((c) => c.getAttribute("nodeType") === "mainSeq") || null : null; }
    // 효과 하나(가장 안쪽 par) → 정보
    function effInfo(ep) {
      const ec = kid(ep, "cTn");
      const tg = ep.getElementsByTagNameNS(NS.p, "spTgt")[0], pr = tg && path(tg, "txEl/pRg");
      const bh = {}; let dur = 0;
      for (const b of kids(kid(ec, "childTnLst"))) {
        const c = path(b, "cBhvr/cTn"); const d = c ? (attr(c, "dur", "0") === "indefinite" ? 0 : num(c, "dur", 0)) : 0;
        const rep = c ? num(c, "repeatCount", 1000) / 1000 : 1, rev = c && bool(attr(c, "autoRev", "0")) ? 2 : 1;
        dur = Math.max(dur, (c ? condDelay(c) : 0) + d * rep * rev);
        const an = path(b, "cBhvr/attrNameLst/attrName"), nm = an ? an.textContent.trim() : null;
        switch (b.localName) {
          case "animEffect": bh.filter = attr(b, "filter", ""); bh.trans = attr(b, "transition", "in"); break;
          case "anim": { const tav = kids(kid(b, "tavLst"), "tav").map((t) => { const v = path(t, "val/strVal") || path(t, "val/fltVal"); return v ? v.getAttribute("val") : null; }); if (nm && tav.length >= 2) (bh.anim = bh.anim || {})[nm] = [tav[0], tav[tav.length - 1]]; break; }
          case "animScale": { const by = kid(b, "by"), fr = kid(b, "from"), to = kid(b, "to"); const xy = (e) => (e ? [num(e, "x", 100000) / 100000, num(e, "y", 100000) / 100000] : null); bh.scale = { by: xy(by), from: xy(fr), to: xy(to), rev: c && bool(attr(c, "autoRev", "0")) }; break; }
          case "animRot": bh.rot = num(b, "by", 0) / 60000; break;
          case "set": { const v = path(b, "to/strVal"); if (nm && v) (bh.set = bh.set || {})[nm] = v.getAttribute("val"); break; }
          case "animClr": bh.clr = true; break;
          case "animMotion": bh.motion = attr(b, "path", ""); bh.motionEl = b; break;
          case "cmd": bh.cmd = attr(b, "cmd", ""); break;
        }
      }
      return { el: ep, cls: attr(ec, "presetClass", "entr"), id: num(ec, "presetID", 0), sub: num(ec, "presetSubtype", 0), node: attr(ec, "nodeType", "clickEffect"), delay: condDelay(ec), spid: tg ? tg.getAttribute("spid") : null, pRg: pr ? [num(pr, "st", 0), num(pr, "end", 0)] : null, dur: Math.max(1, dur), bh };
    }
    // 재생용: 클릭 단계 → [{auto, effects:[{…, start}]}]
    function timingOf(root) {
      const ms = mainSeqOf(kid(root, "timing")); if (!ms) return [];
      const steps = [];
      for (const outer of kids(kid(ms, "childTnLst"), "par")) {
        const oc = kid(outer, "cTn"), conds = kids(kid(oc, "stCondLst"), "cond");
        const st = { auto: conds.some((c) => c.getAttribute("evt") === "onBegin") || (conds.length > 0 && conds.every((c) => c.getAttribute("delay") !== "indefinite")), effects: [] };
        for (const mid of kids(kid(oc, "childTnLst"), "par")) {
          const mc = kid(mid, "cTn"), md = condDelay(mc);
          for (const ep of kids(kid(mc, "childTnLst"), "par")) if (kid(ep, "cTn")) { const ef = effInfo(ep); ef.start = md + ef.delay; st.effects.push(ef); }
        }
        if (st.effects.length) steps.push(st);
      }
      return steps;
    }
    // 편집용: 평평한 목록 [{…, start:'click'|'with'|'after'}]
    function effectList(root) {
      const ms = mainSeqOf(kid(root, "timing")); if (!ms) return [];
      const out = [];
      kids(kid(ms, "childTnLst"), "par").forEach((outer, oi) => {
        let first = true;
        for (const mid of kids(kid(kid(outer, "cTn"), "childTnLst"), "par")) for (const ep of kids(kid(kid(mid, "cTn"), "childTnLst"), "par")) {
          if (!kid(ep, "cTn")) continue;
          const ef = effInfo(ep);
          ef.start = ef.node === "withEffect" ? "with" : ef.node === "afterEffect" ? "after" : "click";
          if (first && oi > 0 && ef.start !== "click") ef.start = "click";   // 클릭 묶음 첫 효과는 클릭
          if (!first && ef.start === "click") ef.start = "with";
          first = false; out.push(ef);
        }
      });
      return out;
    }
    // 아주 작은 수식 계산기(#ppt_x 등) — eval 없이
    function evalF(s, v) {
      s = String(s || "").replace(/#ppt_([xywh])/g, (m, k) => `(${v[k]})`).replace(/\s+/g, "");
      let i = 0;
      const nb = () => { if (s[i] === "(") { i++; const r = ex(); i++; return r; } if (s[i] === "-") { i++; return -nb(); } if (s[i] === "+") { i++; return nb(); } const m = /^(\d*\.?\d+(?:e[-+]?\d+)?)/i.exec(s.slice(i)); if (!m) throw new Error("식"); i += m[1].length; return +m[1]; };
      const te = () => { let r = nb(); while (s[i] === "*" || s[i] === "/") { const o = s[i++], q = nb(); r = o === "*" ? r * q : r / q; } return r; };
      const ex = () => { let r = te(); while (s[i] === "+" || s[i] === "-") { const o = s[i++], q = te(); r = o === "+" ? r + q : r - q; } return r; };
      try { const r = ex(); return i === s.length && isFinite(r) ? r : null; } catch { return null; }
    }
    // 효과 → 시작/끝 틀(Web Animations). translate·scale·rotate 는 개별 속성이라 원래 회전과 겹쳐도 된다
    const WIPE = { up: "inset(100% 0 0 0)", down: "inset(0 0 100% 0)", left: "inset(0 0 0 100%)", right: "inset(0 100% 0 0)" };
    function effFrames(ef, el, slideRect) {
      const b = ef.bh, A = {}, Z = {};
      if (b.motion) {   // 이동 경로: 경로를 잘게 나눠 translate 틀로(끝에서 멈춘 채)
        const pts = mpSample(mpParse(b.motion), 24), sw = slideRect.width, sh = slideRect.height;
        const frames = pts.map((q) => ({ translate: `${q[0] * sw}px ${q[1] * sh}px`, visibility: "visible" }));
        if (frames.length < 2) frames.push(frames[0] || { translate: "0px 0px" });
        return { frames, end: { keep: 1 } };
      }
      const r = el.getBoundingClientRect(), v = { x: (r.left + r.width / 2 - slideRect.left) / slideRect.width, y: (r.top + r.height / 2 - slideRect.top) / slideRect.height, w: r.width / slideRect.width, h: r.height / slideRect.height };
      if (b.anim && (b.anim.ppt_x || b.anim.ppt_y)) {
        const d = (k) => { const q = b.anim["ppt_" + k]; if (!q) return [0, 0]; const f = evalF(q[0], v), t = evalF(q[1], v); return f == null || t == null ? [0, 0] : [f - v[k], t - v[k]]; };
        const [x0, x1] = d("x"), [y0, y1] = d("y"), sw = slideRect.width, sh = slideRect.height;
        A.translate = `${x0 * sw}px ${y0 * sh}px`; Z.translate = `${x1 * sw}px ${y1 * sh}px`;
      }
      if (b.anim && (b.anim.ppt_w || b.anim.ppt_h)) {
        const sc = (k) => { const q = b.anim["ppt_" + k]; if (!q) return [1, 1]; const f = evalF(q[0], v), t = evalF(q[1], v); return v[k] ? [(f ?? v[k]) / v[k], (t ?? v[k]) / v[k]] : [1, 1]; };
        const [wa, wz] = sc("w"), [ha, hz] = sc("h"); A.scale = `${wa} ${ha}`; Z.scale = `${wz} ${hz}`;
      }
      if (b.scale) { const s = b.scale; if (s.from || s.to) { const f = s.from || [1, 1], t = s.to || [1, 1]; A.scale = `${f[0]} ${f[1]}`; Z.scale = `${t[0]} ${t[1]}`; } else if (s.by) { A.scale = "1 1"; Z.scale = `${s.by[0]} ${s.by[1]}`; } }
      if (b.rot) { A.rotate = "0deg"; Z.rotate = `${b.rot}deg`; }
      const f = b.filter || "";
      if (/^fade/.test(f) || /dissolve|randombar|blinds|checkerboard|strips|slide|wedge|plus/.test(f)) { A.opacity = 0; Z.opacity = 1; }
      else if (/^wipe/.test(f)) { const m = /\((\w+)\)/.exec(f); A.clipPath = WIPE[m ? m[1] : "right"] || WIPE.right; Z.clipPath = "inset(0 0 0 0)"; }
      else if (/^barn/.test(f)) { const vert = /Vertical/i.test(f); A.clipPath = vert ? "inset(0 50% 0 50%)" : "inset(50% 0 50% 0)"; Z.clipPath = "inset(0 0 0 0)"; }
      else if (/^box/.test(f)) { A.clipPath = "inset(50% 50% 50% 50%)"; Z.clipPath = "inset(0 0 0 0)"; }
      else if (/^circle/.test(f)) { A.clipPath = "circle(0% at 50% 50%)"; Z.clipPath = "circle(75% at 50% 50%)"; }
      else if (/^diamond/.test(f)) { A.clipPath = "polygon(50% 50%,50% 50%,50% 50%,50% 50%)"; Z.clipPath = "polygon(50% -50%,150% 50%,50% 150%,-50% 50%)"; }
      else if (/^wheel/.test(f)) { A.opacity = 0; Z.opacity = 1; A.clipPath = "circle(0% at 50% 50%)"; Z.clipPath = "circle(75% at 50% 50%)"; }
      if (b.set && b.set["style.opacity"] != null && ef.cls === "emph") { A.opacity = 1; Z.opacity = +b.set["style.opacity"]; }
      const out = ef.cls === "exit";
      if (ef.cls === "emph") {
        if (!Object.keys(Z).length) { return { frames: [{ scale: "1 1" }, { scale: "1.08 1.08" }, { scale: "1 1" }], end: {} }; }   // 색 바꾸기 등은 깜빡 강조로
        if (b.scale && b.scale.rev) return { frames: [A, Z, A], end: {} };
        return { frames: [A, Z], end: Z };
      }
      if (!Object.keys(Z).length && ef.dur > 1) { A.opacity = 0; Z.opacity = 1; }   // 모르는 나타내기 → 페이드
      // 나타내기: A→Z, 끝내기: (Z 와 같은 모양)→A 를 뒤집어서
      if (out) {
        const rev = {}; for (const k in A) rev[k] = A[k];
        // 날아가기는 to 가 바깥이므로 그대로 A→Z(시작 = 제자리)
        if (A.translate && !/^0px 0px$/.test(Z.translate || "0px 0px")) return { frames: [Object.assign({}, A, { visibility: "visible" }), Object.assign({}, Z, { visibility: "visible" })], end: { visibility: "hidden" } };
        return { frames: [Object.assign({}, Z, { visibility: "visible" }), Object.assign({}, rev, { visibility: "visible" })], end: { visibility: "hidden" } };
      }
      return { frames: [Object.assign({}, A, { visibility: "visible" }), Object.assign({}, Z, { visibility: "visible" })], end: { visibility: "visible" } };
    }
    function effTargets(slideNode, ef) {
      const top = ef.spid != null ? slideNode.querySelector(`.px-front [data-spid="${ef.spid}"]`) : null; if (!top) return [];
      if (!ef.pRg) return [top];
      return Array.from(top.querySelectorAll(".px-p[data-p]")).filter((p) => +p.dataset.p >= ef.pRg[0] && +p.dataset.p <= ef.pRg[1]);
    }
    // 처음에 숨길 것: 첫 효과가 나타내기인 대상
    function hideInitial(slideNode, steps) {
      const seen = new Set();
      for (const st of steps) for (const ef of st.effects) {
        const key = ef.spid + (ef.pRg ? ":" + ef.pRg.join("-") : ""); if (seen.has(key)) continue; seen.add(key);
        if (ef.cls === "entr") for (const e of effTargets(slideNode, ef)) e.style.visibility = "hidden";
      }
    }
    function playStep(slideNode, st, instant, running) {
      const sr = slideNode.getBoundingClientRect(); let end = 0;
      for (const ef of st.effects) {
        if (ef.cls === "mediacall" || (ef.bh.cmd && /^play/.test(ef.bh.cmd))) {
          const tg = effTargets(slideNode, ef)[0];
          if (tg && tg.__media) { const go = () => toggleMedia(tg, true); if (instant) {} else if (ef.start) setTimeout(go, ef.start); else go(); }
          continue;
        }
        if (ef.cls === "verb" || (ef.cls === "path" && !ef.bh.motion)) continue;
        for (const e of effTargets(slideNode, ef)) {
          const fr = effFrames(ef, e, sr);
          const easing = ef.cls === "emph" ? "ease-in-out" : "ease-out";
          const a = e.animate(fr.frames, { duration: instant ? 0 : Math.max(1, ef.dur), delay: instant ? 0 : ef.start, fill: "forwards", easing });
          const fin = () => { if (fr.end.visibility) e.style.visibility = fr.end.visibility; if (fr.end.visibility === "hidden" || !Object.keys(fr.end).length || (fr.end.visibility && Object.keys(fr.end).length === 1)) { try { a.cancel(); } catch {} } };
          a.onfinish = fin;
          if (instant) { a.finish(); }
          else { running.push(a); end = Math.max(end, ef.start + ef.dur); }
        }
      }
      return end;
    }

    // ---------- 슬라이드 쇼 (전환·애니메이션·발표자 보기) ----------
    let showing = null;
    function slideShow(from, opts) {
      if (masterBlock("슬라이드 쇼를")) return;
      opts = opts || {};
      if (editing) endEdit(); saveNotes();
      const vis = SL.map((s, i) => i).filter((i) => opts.all || attr(D(SL[i].path).documentElement, "show", "1") !== "0" || i === from);
      if (!vis.length) return;
      const ov = Fx.el("div", "px-show" + (opts.presenter ? " px-presenter" : "")); document.body.append(ov);
      const stageBox = Fx.el("div", "px-show-wrap"); ov.append(stageBox);
      let side = null, nextBox = null, notesP = null, clock = null, countEl = null, t0 = Date.now(), clockT = 0;
      if (opts.presenter) {
        side = Fx.el("div", "px-pv-side"); nextBox = Fx.el("div", "px-pv-next"); notesP = Fx.el("div", "px-pv-notes"); clock = Fx.el("div", "px-pv-clock"); countEl = Fx.el("div", "px-pv-count");
        const bar2 = Fx.el("div", "px-pv-bar"); const b1 = Fx.el("button", "fx-btn", "◀ 이전"), b2 = Fx.el("button", "fx-btn", "다음 ▶"), b3 = Fx.el("button", "fx-btn", "쇼 마치기"), b4 = Fx.el("button", "fx-btn", "시간 다시");
        b1.onclick = (e) => { e.stopPropagation(); prev(); }; b2.onclick = (e) => { e.stopPropagation(); next(); }; b3.onclick = (e) => { e.stopPropagation(); stop(); }; b4.onclick = (e) => { e.stopPropagation(); t0 = Date.now(); };
        bar2.append(b1, b2, b4, b3);
        side.append(Fx.el("div", "px-pv-lab", "다음 슬라이드"), nextBox, Fx.el("div", "px-pv-lab", "발표자 노트"), notesP);
        ov.append(side, Fx.el("div", "px-pv-foot"));
        ov.lastChild.append(clock, countEl, bar2);
        const tick = () => { const s = Math.floor((Date.now() - t0) / 1000); clock.textContent = `${String(Math.floor(s / 3600)).padStart(2, "0")}:${String(Math.floor(s / 60) % 60).padStart(2, "0")}:${String(s % 60).padStart(2, "0")}`; };
        tick(); clockT = setInterval(tick, 500);
      }
      let k = Math.max(0, vis.findIndex((i) => i >= from)), ended = false, layer = null, steps = [], si = 0, running = [], advT = 0, sc = 1, busy = null;
      const layout = () => {
        const aw = opts.presenter ? window.innerWidth * 0.62 : window.innerWidth, ah = opts.presenter ? window.innerHeight * 0.8 : window.innerHeight;
        sc = Math.min(aw / W, ah / H); stageBox.style.width = W * sc + "px"; stageBox.style.height = H * sc + "px";
        for (const l of stageBox.children) { const s = l.firstElementChild; if (s) s.style.transform = `scale(${sc})`; }
      };
      const mkLayer = (i) => {
        const p = SL[vis[i]].path, s = renderSlide(p, "show"), L = Fx.el("div", "px-show-layer");
        s.style.transform = `scale(${sc})`; L.append(s); L.__path = p; return L;
      };
      const finishAll = () => { for (const a of running) { try { a.finish(); } catch {} } running = []; };
      const presenterInfo = () => {
        if (!opts.presenter) return;
        nextBox.innerHTML = "";
        const ni = k + 1 < vis.length ? vis[k + 1] : -1;
        if (ni >= 0) { const tw = Math.min(side.clientWidth - 8, 420), s = renderSlide(SL[ni].path, "thumb"); s.style.transform = `scale(${tw / W})`; const bx = Fx.el("div", "px-pv-nbox"); bx.style.width = tw + "px"; bx.style.height = tw * H / W + "px"; bx.append(s); nextBox.append(bx); }
        else nextBox.append(Fx.el("div", "px-pv-lab", "(마지막 슬라이드)"));
        const np = relOf(SL[vis[k]].path, "notesSlide"), body = np && notesBodyOf(np);
        notesP.textContent = body ? kids(kid(body, "txBody"), "p").map((q) => kids(q).map((c) => (c.localName === "br" ? "\n" : RUNLIKE(c) && kid(c, "t") ? kid(c, "t").textContent : "")).join("")).join("\n") : "";
        countEl.textContent = `슬라이드 ${k + 1} / ${vis.length}` + (steps.length ? ` · 애니메이션 ${si}/${steps.length}` : "");
      };
      const schedAdvance = (after) => {
        clearTimeout(advT);
        const t = transOf(D(SL[vis[k]].path).documentElement);
        if (t && t.advTm != null && si >= steps.length) advT = setTimeout(() => { if (showing && !ended) next(); }, Math.max(0, t.advTm) + (after || 0));
      };
      const runStep = (instant) => {
        const st = steps[si++]; const end = playStep(layer.firstElementChild, st, instant, running);
        // 이어서 자동으로 시작하는 단계는 없다(클릭 묶음 단위) — 다음 클릭을 기다린다
        presenterInfo(); if (!instant) schedAdvance(end); return end;
      };
      // i 번째 슬라이드로(전환 포함) — upto: 이미 재생한 단계 수(뒤로 갈 때)
      const show = (i, withTrans, upto) => {
        finishAll(); clearTimeout(advT); if (busy) { busy.forEach((a) => { try { a.finish(); } catch {} }); busy = null; }
        const old = layer; k = i; ended = false;
        layer = mkLayer(i); stageBox.append(layer);
        steps = timingOf(D(layer.__path).documentElement); si = 0;
        hideInitial(layer.firstElementChild, steps);
        const t = withTrans ? transOf(D(layer.__path).documentElement) : null;
        const go2 = () => {
          if (old && old.parentElement) old.remove();
          for (const l of Array.from(stageBox.children)) if (l !== layer) l.remove();
          stopDetachedMedia();
          layer.style.zIndex = ""; layer.style.transform = ""; layer.style.clipPath = ""; layer.style.opacity = "";
          if (upto != null) { while (si < Math.min(upto, steps.length)) runStep(true); }
          else if (steps.length && steps[0].auto) runStep(false);
          presenterInfo(); schedAdvance();
        };
        const anims = old ? transAnims(t, old, layer) : [];
        if (anims.length) { busy = anims; Promise.all(anims.map((a) => a.finished.catch(() => {}))).then(() => { if (busy === anims) { busy = null; for (const a of anims) { try { a.cancel(); } catch {} } go2(); } }); }
        else go2();
        presenterInfo();
      };
      const drawEnd = () => { finishAll(); clearTimeout(advT); for (const l of Array.from(stageBox.children)) l.remove(); layer = null; ended = true; const e = Fx.el("div", "px-show-end", "슬라이드 쇼 끝 — 클릭하면 나갑니다"); stageBox.append(e); if (countEl) countEl.textContent = "끝"; };
      const next = () => {
        if (ended) return stop();
        if (busy) { busy.forEach((a) => { try { a.finish(); } catch {} }); return; }
        if (running.length && running.some((a) => a.playState === "running" || a.playState === "pending")) { finishAll(); return; }
        running = [];
        if (si < steps.length) { runStep(false); return; }
        if (k + 1 >= vis.length) return drawEnd();
        show(k + 1, true);
      };
      const prev = () => {
        if (ended) { ended = false; for (const l of Array.from(stageBox.children)) l.remove(); show(vis.length - 1, false, Infinity); return; }
        finishAll();
        if (si > 0) { const u = si - 1; show(k, false, u); return; }
        if (k > 0) show(k - 1, false, Infinity);
      };
      const goTo = (i) => { if (i >= 0 && i < vis.length) show(i, true); };
      const follow = (link) => {
        if (link.startsWith("#")) { const p = link.slice(1), j = vis.findIndex((q) => SL[q].path === p); if (j >= 0) goTo(j); return true; }
        if (/nextslide/.test(link)) { next(); return true; } if (/previousslide/.test(link)) { prev(); return true; }
        if (/firstslide/.test(link)) { goTo(0); return true; } if (/lastslide/.test(link)) { goTo(vis.length - 1); return true; } if (/endshow/.test(link)) { stop(); return true; }
        if (/^(https?|mailto):/i.test(link)) { const a = document.createElement("a"); a.href = link; a.target = "_blank"; a.rel = "noopener"; document.body.append(a); a.click(); a.remove(); Fx.status("링크 열기: " + link); return true; }
        return false;
      };
      const key = (e) => {
        if (e.target && e.target.tagName === "BUTTON") return;
        e.preventDefault(); e.stopPropagation();
        const kk = e.key;
        if (kk === "Escape") stop();
        else if (["ArrowRight", "ArrowDown", "PageDown", " ", "Enter", "n", "N"].includes(kk)) next();
        else if (["ArrowLeft", "ArrowUp", "PageUp", "Backspace", "p", "P"].includes(kk)) prev();
        else if (kk === "Home") goTo(0); else if (kk === "End") goTo(vis.length - 1);
        else if (kk === "b" || kk === "B" || kk === ".") ov.classList.toggle("px-black");
        else if (kk === "w" || kk === "W" || kk === ",") ov.classList.toggle("px-white");
      };
      const fsc = () => { if (!document.fullscreenElement && showing && showing.fs) stop(); };
      const onRs = () => layout();
      const stop = () => {
        if (!showing) return; finishAll(); clearTimeout(advT); clearInterval(clockT);
        document.removeEventListener("keydown", key, true); document.removeEventListener("fullscreenchange", fsc); window.removeEventListener("resize", onRs);
        ov.remove(); stopDetachedMedia(); const fs = showing.fs; showing = null; if (fs && document.fullscreenElement) document.exitFullscreen().catch(() => {}); go(vis[Math.min(k, vis.length - 1)]);
      };
      showing = { stop, fs: false, next, prev, get state() { return { k: vis[k], si, steps: steps.length, ended, busy: !!busy }; } };
      ov.addEventListener("click", (e) => { const b = e.target.closest(".px-mplay, .px-media"); if (b) { e.stopPropagation(); toggleMedia(b.closest(".px-media")); } }, true);
      ov.addEventListener("click", (e) => {
        if (e.target.closest(".px-pv-side, .px-pv-foot")) return;
        const ln = e.target.closest("[data-link]"); if (ln && follow(ln.dataset.link)) return;
        if (ov.classList.contains("px-black") || ov.classList.contains("px-white")) { ov.classList.remove("px-black", "px-white"); return; }
        const t = layer && transOf(D(layer.__path).documentElement);
        if (t && !t.advClick && si >= steps.length && !ended) return;   // 클릭으로 넘기지 않음
        next();
      });
      ov.addEventListener("contextmenu", (e) => { e.preventDefault(); prev(); });
      document.addEventListener("keydown", key, true); window.addEventListener("resize", onRs);
      layout(); show(k, from > 0 ? false : true);
      if (!opts.noFullscreen && ov.requestFullscreen) ov.requestFullscreen().then(() => { if (showing) { showing.fs = true; document.addEventListener("fullscreenchange", fsc); } }).catch(() => {});
    }
    // ---------- 애니메이션 쓰기 ----------
    const EFFS = {
      entr: [["appear", 1, 0, "나타내기"], ["fade", 10, 0, "페이드"], ["fly", 2, 4, "날아오기"], ["wipe", 22, 4, "닦아내기"], ["split", 16, 21, "나누기"], ["zoom", 53, 16, "확대/축소"], ["float", 42, 0, "떠오르기"], ["wheel", 21, 1, "바퀴"], ["randomBars", 14, 10, "실선 무작위"]],
      emph: [["spin", 8, 0, "회전"], ["grow", 6, 0, "크게/작게"], ["transp", 9, 0, "투명도"], ["pulse", 26, 0, "펄스"]],
      exit: [["appear", 1, 0, "사라지기"], ["fade", 10, 0, "페이드"], ["fly", 2, 4, "날아가기"], ["wipe", 22, 4, "닦아내기"], ["zoom", 53, 16, "확대/축소"]],
      path: [["down", 0, 0, "선 (아래로)"], ["right", 0, 0, "선 (오른쪽으로)"], ["up", 0, 0, "선 (위로)"], ["left", 0, 0, "선 (왼쪽으로)"], ["arc", 0, 0, "호"], ["circle", 0, 0, "원"], ["zigzag", 0, 0, "지그재그"]],
      mediacall: [["play", 1, 0, "재생"]],
    };
    // 이동 경로(animMotion path): 슬라이드 너비·높이에 대한 비율 좌표, 명령 M L C Z, 끝 E
    const MP_PRESET = {
      down: "M 0 0 L 0 0.25 E", right: "M 0 0 L 0.25 0 E", up: "M 0 0 L 0 -0.25 E", left: "M 0 0 L -0.25 0 E",
      arc: "M 0 0 C 0.05 -0.2 0.25 -0.2 0.3 0 E",
      circle: "M 0 0 C 0 -0.08 0.06 -0.15 0.125 -0.15 C 0.19 -0.15 0.25 -0.08 0.25 0 C 0.25 0.08 0.19 0.15 0.125 0.15 C 0.06 0.15 0 0.08 0 0 Z",
      zigzag: "M 0 0 L 0.06 0.08 L 0.12 0 L 0.18 0.08 L 0.24 0 E",
    };
    function mpParse(s) {
      const tk = String(s || "").replace(/([MLCZEmlcze])/g, " $1 ").trim().split(/[\s,]+/).filter(Boolean), out = [];
      let i = 0, c = null;
      while (i < tk.length) {
        if (/^[MLCZEmlcze]$/.test(tk[i])) { c = tk[i++].toUpperCase(); if (c === "Z") { out.push({ c: "Z", p: [] }); continue; } if (c === "E") break; }
        const n = c === "C" ? 3 : 1, p = [];
        for (let k = 0; k < n && i + 1 < tk.length + 1; k++) { const x = +tk[i], y = +tk[i + 1]; if (!isFinite(x) || !isFinite(y)) { i = tk.length; break; } p.push([x, y]); i += 2; }
        if (p.length === n && c) out.push({ c, p }); else break;
        if (c === "M") c = "L";
      }
      return out;
    }
    const f4 = (v) => String(+(+v).toFixed(5));
    function mpSer(segs, open) { return segs.map((s) => (s.c === "Z" ? "Z" : s.c + " " + s.p.map((q) => f4(q[0]) + " " + f4(q[1])).join(" "))).join(" ") + (segs.length && segs[segs.length - 1].c === "Z" ? "" : " E"); }
    function mpSample(segs, per) {
      const out = []; let cur = [0, 0], start = [0, 0];
      for (const s of segs) {
        if (s.c === "M") { cur = s.p[0]; start = cur; out.push(cur); }
        else if (s.c === "L") { for (let k = 1; k <= 4; k++) out.push([cur[0] + (s.p[0][0] - cur[0]) * k / 4, cur[1] + (s.p[0][1] - cur[1]) * k / 4]); cur = s.p[0]; }
        else if (s.c === "C") { const [a, b2, c2] = s.p; for (let k = 1; k <= per; k++) { const u = k / per, v = 1 - u; out.push([v * v * v * cur[0] + 3 * v * v * u * a[0] + 3 * v * u * u * b2[0] + u * u * u * c2[0], v * v * v * cur[1] + 3 * v * v * u * a[1] + 3 * v * u * u * b2[1] + u * u * u * c2[1]]); } cur = c2; }
        else if (s.c === "Z") { out.push(start); cur = start; }
      }
      if (!out.length) out.push([0, 0]);
      return out;
    }
    function mpReverse(segs) {
      const nodes = []; let cur = [0, 0], start = [0, 0];
      for (const s of segs) { if (s.c === "M") { cur = s.p[0]; start = cur; nodes.push({ to: cur }); } else if (s.c === "L") { nodes.push({ c: "L", from: cur, to: s.p[0] }); cur = s.p[0]; } else if (s.c === "C") { nodes.push({ c: "C", from: cur, a: s.p[0], b: s.p[1], to: s.p[2] }); cur = s.p[2]; } else if (s.c === "Z") { nodes.push({ c: "L", from: cur, to: start }); cur = start; } }
      const out = [{ c: "M", p: [cur] }];
      for (let i = nodes.length - 1; i >= 1; i--) { const q = nodes[i]; out.push(q.c === "C" ? { c: "C", p: [q.b, q.a, q.from] } : { c: "L", p: [q.from] }); }
      // 처음이 0,0 이 되도록 옮긴다(상대 경로)
      const o = out[0].p[0]; for (const s of out) s.p = s.p.map((q) => [q[0] - o[0], q[1] - o[1]]);
      return out;
    }
    const ENAMES = {
      entr: { 1: "나타내기", 2: "날아오기", 3: "블라인드", 4: "상자", 5: "바둑판 무늬", 6: "원형", 7: "살금살금", 8: "다이아몬드", 9: "디졸브", 10: "페이드", 12: "엿보기", 14: "실선 무작위", 16: "나누기", 17: "늘이기", 18: "줄무늬", 21: "바퀴", 22: "닦아내기", 23: "확대/축소", 26: "바운드", 37: "올라오기", 42: "떠오르기", 47: "내려가기", 53: "확대/축소", 55: "펼치기" },
      exit: { 1: "사라지기", 2: "날아가기", 3: "블라인드", 4: "상자", 6: "원형", 9: "디졸브", 10: "페이드", 14: "실선 무작위", 16: "나누기", 21: "바퀴", 22: "닦아내기", 23: "확대/축소", 42: "가라앉기", 53: "확대/축소" },
      emph: { 1: "채우기 색", 3: "글꼴 색", 6: "크게/작게", 8: "회전", 9: "투명도", 26: "펄스", 32: "흔들기", 35: "깜박이기" },
      path: {}, verb: {}, mediacall: {},
    };
    const CLS_KO = { entr: "나타내기", emph: "강조", exit: "끝내기", path: "이동 경로", verb: "개체 동작", mediacall: "미디어" };
    ENAMES.path = { 0: "사용자 지정 경로" }; ENAMES.mediacall = { 1: "재생" };
    const effName = (ef) => (ENAMES[ef.cls] && ENAMES[ef.cls][ef.id]) || `${CLS_KO[ef.cls] || ef.cls} ${ef.id}`;
    function effParXml(cls, kind, spid, dur, grpId) {
      const pr = (EFFS[cls] || []).find((q) => q[0] === kind); if (!pr) throw new Error("모르는 효과 " + kind);
      const T = `<p:tgtEl><p:spTgt spid="${spid}"/></p:tgtEl>`;
      const vis = (d0, v) => `<p:set><p:cBhvr><p:cTn id="0" dur="1" fill="hold"><p:stCondLst><p:cond delay="${d0}"/></p:stCondLst></p:cTn>${T}<p:attrNameLst><p:attrName>style.visibility</p:attrName></p:attrNameLst></p:cBhvr><p:to><p:strVal val="${v}"/></p:to></p:set>`;
      const fx = (f, tr) => `<p:animEffect transition="${tr}" filter="${f}"><p:cBhvr><p:cTn id="0" dur="${dur}"/>${T}</p:cBhvr></p:animEffect>`;
      const an = (n, a, b) => `<p:anim calcmode="lin" valueType="num"><p:cBhvr additive="base"><p:cTn id="0" dur="${dur}" fill="hold"/>${T}<p:attrNameLst><p:attrName>${n}</p:attrName></p:attrNameLst></p:cBhvr><p:tavLst><p:tav tm="0"><p:val><p:strVal val="${a}"/></p:val></p:tav><p:tav tm="100000"><p:val><p:strVal val="${b}"/></p:val></p:tav></p:tavLst></p:anim>`;
      const end = Math.max(0, dur - 1);
      let body = "";
      if (cls === "entr") body = vis(0, "visible") + ({ appear: "", fade: fx("fade", "in"), fly: an("ppt_x", "#ppt_x", "#ppt_x") + an("ppt_y", "1+#ppt_h/2", "#ppt_y"), wipe: fx("wipe(up)", "in"), split: fx("barn(inVertical)", "in"), zoom: an("ppt_w", "0", "#ppt_w") + an("ppt_h", "0", "#ppt_h") + fx("fade", "in"), float: an("ppt_x", "#ppt_x", "#ppt_x") + an("ppt_y", "#ppt_y+.1", "#ppt_y") + fx("fade", "in"), wheel: fx("wheel(1)", "in"), randomBars: fx("randombar(horizontal)", "in") }[kind]);
      else if (cls === "exit") body = ({ appear: "", fade: fx("fade", "out"), fly: an("ppt_x", "#ppt_x", "#ppt_x") + an("ppt_y", "#ppt_y", "1+#ppt_h/2"), wipe: fx("wipe(down)", "out"), zoom: an("ppt_w", "#ppt_w", "0") + an("ppt_h", "#ppt_h", "0") + fx("fade", "out") }[kind]) + vis(kind === "appear" ? 0 : end, "hidden");
      else if (cls === "path") body = `<p:animMotion origin="layout" path="${MP_PRESET[kind] || MP_PRESET.down}" pathEditMode="relative" rAng="0"><p:cBhvr><p:cTn id="0" dur="${dur}" fill="hold"/>${T}<p:attrNameLst><p:attrName>ppt_x</p:attrName><p:attrName>ppt_y</p:attrName></p:attrNameLst></p:cBhvr><p:rCtr x="0" y="0"/></p:animMotion>`;
      else if (cls === "mediacall") body = `<p:cmd type="call" cmd="playFrom(0.0)"><p:cBhvr><p:cTn id="0" dur="1" fill="hold"/>${T}</p:cBhvr></p:cmd>`;
      else body = { spin: `<p:animRot by="21600000"><p:cBhvr><p:cTn id="0" dur="${dur}" fill="hold"/>${T}<p:attrNameLst><p:attrName>r</p:attrName></p:attrNameLst></p:cBhvr></p:animRot>`, grow: `<p:animScale><p:cBhvr><p:cTn id="0" dur="${dur}" fill="hold"/>${T}</p:cBhvr><p:by x="150000" y="150000"/></p:animScale>`, transp: `<p:set><p:cBhvr><p:cTn id="0" dur="${dur}" fill="hold"/>${T}<p:attrNameLst><p:attrName>style.opacity</p:attrName></p:attrNameLst></p:cBhvr><p:to><p:strVal val="0.5"/></p:to></p:set>`, pulse: `<p:animScale><p:cBhvr><p:cTn id="0" dur="${Math.max(1, Math.round(dur / 2))}" autoRev="1" fill="hold"/>${T}</p:cBhvr><p:by x="105000" y="105000"/></p:animScale>` }[kind];
      return `<p:par><p:cTn id="0" presetID="${pr[1]}" presetClass="${cls}" presetSubtype="${pr[2]}" fill="hold"${grpId != null ? ` grpId="${grpId}"` : ""} nodeType="clickEffect"><p:stCondLst><p:cond delay="0"/></p:stCondLst><p:childTnLst>${body}</p:childTnLst></p:cTn></p:par>`;
    }
    // 효과 길이 바꾸기: 안쪽 동작들의 dur·delay 를 같은 비율로
    function setEffDur(ep, ms) {
      const ef = effInfo(ep); if (!ef.dur || ef.dur <= 1) return;
      const f = ms / ef.dur;
      for (const b of kids(kid(kid(ep, "cTn"), "childTnLst"))) { const c = path(b, "cBhvr/cTn"); if (!c) continue; const d = attr(c, "dur", null); if (d && d !== "indefinite" && +d > 1) c.setAttribute("dur", Math.max(1, Math.round(+d * f))); const cd = path(c, "stCondLst/cond"); if (cd && /^\d+$/.test(cd.getAttribute("delay") || "")) cd.setAttribute("delay", Math.round(+cd.getAttribute("delay") * f)); }
    }
    function setEffDelay(ep, ms) { const c = kid(ep, "cTn"); let sc = kid(c, "stCondLst"); if (!sc) { sc = mk(c.ownerDocument, "p:stCondLst"); c.prepend(sc); } let cd = kid(sc, "cond"); if (!cd) { cd = mk(c.ownerDocument, "p:cond"); sc.append(cd); } cd.setAttribute("delay", Math.max(0, Math.round(ms))); }
    // 평평한 목록 → p:timing (PowerPoint 모양: tmRoot > mainSeq > 클릭 묶음 > 함께 묶음 > 효과)
    function writeTiming(sp, list) {
      const root = D(sp).documentElement, doc = root.ownerDocument;
      const old = kid(root, "timing"), oldBld = old ? kids(kid(old, "bldLst")) : [];
      // 다른 순서(트리거 등)는 그대로 옮긴다
      const others = old ? kids(kid(kid(path(old, "tnLst/par"), "cTn"), "childTnLst")).filter((q) => (q.localName === "seq" && attr(kid(q, "cTn"), "nodeType", "") !== "mainSeq") || q.localName === "audio" || q.localName === "video") : [];
      // 재생 효과가 가리키는 소리·동영상에 미디어 노드가 없으면 만든다(PowerPoint 와 같은 모양)
      const hasNode = (spid) => others.some((o) => (o.localName === "audio" || o.localName === "video") && Array.from(o.getElementsByTagNameNS(NS.p, "spTgt")).some((q) => q.getAttribute("spid") === spid));
      for (const e of list) if (e.cls === "mediacall" && !hasNode(e.spid)) {
        const n = Array.from(spTreeOf(doc).getElementsByTagNameNS(NS.p, "cNvPr")).find((q) => q.getAttribute("id") === e.spid), pic = n && n.parentElement.parentElement;
        const isV = !!(pic && path(pic, "nvPicPr/nvPr/videoFile"));
        others.push(frag(doc, isV ? `<p:video><p:cMediaNode vol="80000"><p:cTn id="0" fill="hold" display="0"><p:stCondLst><p:cond delay="indefinite"/></p:stCondLst></p:cTn><p:tgtEl><p:spTgt spid="${e.spid}"/></p:tgtEl></p:cMediaNode></p:video>` : `<p:audio><p:cMediaNode vol="80000"><p:cTn id="0" fill="hold" display="0"><p:stCondLst><p:cond delay="indefinite"/></p:stCondLst><p:endCondLst><p:cond evt="onStopAudio" delay="0"><p:tgtEl><p:sldTgt/></p:tgtEl></p:cond></p:endCondLst></p:cTn><p:tgtEl><p:spTgt spid="${e.spid}"/></p:tgtEl></p:cMediaNode></p:audio>`)[0]);
      }
      // 지운 개체의 미디어 노드는 버린다
      for (let i = others.length - 1; i >= 0; i--) { const o = others[i]; if (o.localName !== "audio" && o.localName !== "video") continue; const sid = (o.getElementsByTagNameNS(NS.p, "spTgt")[0] || { getAttribute: () => null }).getAttribute("spid"); if (!Array.from(spTreeOf(doc).getElementsByTagNameNS(NS.p, "cNvPr")).some((q) => q.getAttribute("id") === sid)) others.splice(i, 1); }
      for (const e of list) if (e.el && e.el.parentElement) e.el.remove();
      if (old) old.remove();
      if (!list.length && !others.length) return;
      const tm = frag(doc, `<p:timing><p:tnLst><p:par><p:cTn id="1" dur="indefinite" restart="never" nodeType="tmRoot"><p:childTnLst><p:seq concurrent="1" nextAc="seek"><p:cTn id="2" dur="indefinite" nodeType="mainSeq"><p:childTnLst/></p:cTn><p:prevCondLst><p:cond evt="onPrev" delay="0"><p:tgtEl><p:sldTgt/></p:tgtEl></p:cond></p:prevCondLst><p:nextCondLst><p:cond evt="onNext" delay="0"><p:tgtEl><p:sldTgt/></p:tgtEl></p:cond></p:nextCondLst></p:seq></p:childTnLst></p:cTn></p:par></p:tnLst></p:timing>`)[0];
      const seqKids = Array.from(tm.getElementsByTagNameNS(NS.p, "childTnLst"))[1], rootKids = Array.from(tm.getElementsByTagNameNS(NS.p, "childTnLst"))[0];
      // 묶기
      const groups = [];
      list.forEach((e, i) => { if (i === 0 || e.start === "click") groups.push({ auto: i === 0 && e.start !== "click", subs: [[e]] }); else if (e.start === "with") groups[groups.length - 1].subs[groups[groups.length - 1].subs.length - 1].push(e); else groups[groups.length - 1].subs.push([e]); });
      for (const g of groups) {
        const outer = frag(doc, `<p:par><p:cTn id="0" fill="hold"><p:stCondLst><p:cond delay="indefinite"/>${g.auto ? '<p:cond evt="onBegin" delay="0"><p:tn val="2"/></p:cond>' : ""}</p:stCondLst><p:childTnLst/></p:cTn></p:par>`)[0];
        const ol = path(outer, "cTn/childTnLst"); let off = 0;
        g.subs.forEach((sub, si) => {
          const mid = frag(doc, `<p:par><p:cTn id="0" fill="hold"><p:stCondLst><p:cond delay="${off}"/></p:stCondLst><p:childTnLst/></p:cTn></p:par>`)[0];
          const ml = path(mid, "cTn/childTnLst"); let span = 0;
          sub.forEach((e, ei) => {
            let ep = e.el;
            if (!ep) ep = frag(doc, effParXml(e.cls, e.kind, e.spid, e.dur, e.grpId))[0];
            const c = kid(ep, "cTn");
            c.setAttribute("nodeType", ei > 0 ? "withEffect" : si > 0 ? "afterEffect" : g.auto ? (e.start === "after" ? "afterEffect" : "withEffect") : "clickEffect");
            ml.append(ep);
            const inf = effInfo(ep); span = Math.max(span, inf.delay + inf.dur);
          });
          ol.append(mid); off += span;
        });
        seqKids.append(outer);
      }
      for (const o of others) rootKids.append(o);
      if (!list.length) rootKids.firstElementChild.remove();
      // cTn id 다시 매기기
      let id = 0; for (const c of tm.getElementsByTagNameNS(NS.p, "cTn")) c.setAttribute("id", ++id);
      // 빌드 목록: 남은 효과가 쓰는 도형(sp)만
      const tree = spTreeOf(doc), spOf = {}; for (const e of tree.getElementsByTagNameNS(NS.p, "cNvPr")) { let n = e.parentElement.parentElement; spOf[e.getAttribute("id")] = n; }
      const used = new Map();
      for (const c of tm.getElementsByTagNameNS(NS.p, "cTn")) if (c.hasAttribute("presetClass")) { const t = c.getElementsByTagNameNS(NS.p, "spTgt")[0]; if (t) used.set(t.getAttribute("spid") + "|" + attr(c, "grpId", "0"), t.getAttribute("spid")); }
      const bl = mk(doc, "p:bldLst");
      for (const [key, spid] of used) {
        const g = key.split("|")[1], n = spOf[spid]; if (!n || n.localName !== "sp") continue;
        const prev = oldBld.find((b) => b.getAttribute("spid") === spid && attr(b, "grpId", "0") === g);
        bl.append(prev || mk(doc, "p:bldP", { spid, grpId: g, animBg: "1" }));
      }
      for (const b of oldBld) if (b.localName !== "bldP" && used.has(b.getAttribute("spid") + "|" + attr(b, "grpId", "0"))) bl.append(b);
      if (bl.firstElementChild) tm.append(bl);
      const ref = kids(root).find((c) => c.localName === "extLst");
      root.insertBefore(tm, ref || null);
    }
    function animEdit(fn) {
      const sp = curPath(); if (!sp) return;
      change([sp], () => { const list = effectList(D(sp).documentElement); const nl = fn(list); writeTiming(sp, nl || list); });
      renderPane();
    }
    function addEffect(cls, kind) {
      const tops = sel.filter((n) => path(nvOf(n.localName === "AlternateContent" ? pickAC(n) || n : n), "cNvPr"));
      if (!tops.length) return Fx.status("애니메이션을 넣을 개체를 먼저 고르세요");
      const keep = sel.slice();
      animEdit((list) => {
        for (const n of tops) {
          const spid = path(nvOf(n.localName === "AlternateContent" ? pickAC(n) || n : n), "cNvPr").getAttribute("id");
          const gs = list.filter((e) => e.spid === spid).map((e) => num(kid(e.el, "cTn"), "grpId", 0));
          list.push({ cls, kind, spid, dur: kind === "appear" || cls === "mediacall" ? 1 : cls === "path" ? 2000 : cls === "emph" ? (kind === "pulse" ? 500 : 2000) : 500, start: list.length && n !== tops[0] ? "with" : "click", grpId: gs.length ? Math.max(...gs) + 1 : 0 });
        }
        return list;
      });
      sel = keep.filter((n) => n.isConnected); drawSel(); updateTools();
      Fx.status(`애니메이션 넣음 — ${CLS_KO[cls]} · ${EFFS[cls].find((q) => q[0] === kind)[3]}`);
    }

    // ---------- 오른쪽 창: 전환 · 애니메이션 ----------
    const pane = Fx.el("div", "px-pane off");
    let paneMode = null, bTrans = null, bAnim = null;
    paneHost.insertBefore(pane, orig);
    function openPane(mode) { if (VO && mode) return; if (mode && masterBlock("전환·애니메이션을")) return; paneMode = paneMode === mode ? null : mode; renderPane(); requestAnimationFrame(() => { fitZoom(); renderStage(); }); }
    function renderPane() {
      pane.classList.toggle("off", !paneMode);
      if (bTrans) bTrans.classList.toggle("on", paneMode === "trans");
      if (bAnim) bAnim.classList.toggle("on", paneMode === "anim");
      if (!paneMode || !curPath()) { pane.innerHTML = ""; return; }
      pane.innerHTML = "";
      const head = Fx.el("div", "px-pane-head", paneMode === "trans" ? "화면 전환" : "애니메이션 창");
      const x = Fx.el("button", "fx-btn px-pane-x", "×"); x.title = "닫기"; x.onclick = () => openPane(paneMode); head.append(x); pane.append(head);
      const row = (label, el) => { const d = Fx.el("label", "px-pane-row"); d.append(Fx.el("span", null, label), el); pane.append(d); return d; };
      const root = D(curPath()).documentElement;
      if (paneMode === "trans") {
        const t = transOf(root) || { type: "none", opt: null, dur: 500, advClick: true, advTm: null };
        const ty = Fx.el("select", "fx-select px-tr-type"); for (const [v, l] of TRANS) { const o = Fx.el("option", null, l); o.value = v; ty.append(o); }
        if (!TKNOWN.has(t.type)) { const o = Fx.el("option", null, `${t.type} (그대로 둠)`); o.value = t.type; ty.append(o); }
        ty.value = t.type; row("종류", ty);
        const op = Fx.el("select", "fx-select px-tr-opt"); const opts = TOPT[t.type] || []; for (const [v, l] of opts) { const o = Fx.el("option", null, l); o.value = v; op.append(o); } if (t.opt) op.value = t.opt;
        const opRow = row("효과 옵션", op); if (!opts.length) opRow.style.display = "none";
        const du = Fx.el("input", "fx-input px-tr-dur"); du.type = "number"; du.step = "0.25"; du.min = "0"; du.value = (t.dur / 1000).toFixed(2); row("기간(초)", du);
        const ck = Fx.el("input"); ck.type = "checkbox"; ck.checked = t.advClick !== false; row("마우스를 클릭할 때", ck);
        const at = Fx.el("input", "fx-input px-tr-adv"); at.type = "number"; at.step = "0.5"; at.min = "0"; at.placeholder = "없음"; at.value = t.advTm != null ? (t.advTm / 1000).toString() : ""; row("다음 시간 후(초)", at);
        const read = (type) => ({ type, opt: TOPT[type] ? (TOPT[type].some((q) => q[0] === op.value) ? op.value : TOPT[type][0][0]) : null, dur: Math.max(1, Math.round((parseFloat(du.value) || 0.5) * 1000)), advClick: ck.checked, advTm: at.value === "" ? null : Math.round(parseFloat(at.value) * 1000) });
        const apply = (paths) => {
          const v = read(ty.value);
          if (!TKNOWN.has(v.type)) return;
          change(paths.length > 1 ? paths : [paths[0]], () => { for (const p of paths) writeTrans(p, v.type === "none" && v.advTm == null && v.advClick ? null : v); }, paths.length > 1);
          renderPane();
          if (paths.length === 1) previewTrans();
        };
        ty.onchange = () => { du.value = ty.value === "none" || ty.value === "cut" ? "0.5" : du.value; apply([curPath()]); };
        op.onchange = du.onchange = ck.onchange = at.onchange = () => apply([curPath()]);
        const bar2 = Fx.el("div", "px-pane-btns");
        const bp = Fx.el("button", "fx-btn", "미리 보기"); bp.onclick = previewTrans;
        const ba = Fx.el("button", "fx-btn", "모든 슬라이드에 적용"); ba.onclick = () => { apply(SL.map((s) => s.path)); Fx.status(`전환을 슬라이드 ${SL.length}장에 적용했습니다`); };
        bar2.append(bp, ba); pane.append(bar2);
        pane.append(Fx.el("div", "px-pane-note", "슬라이드 쇼(F5)에서 전환이 재생됩니다. 「없음」이 아닌 새 PowerPoint 전환(모핑 등)은 비슷한 움직임으로 보여 주고 XML 은 그대로 둡니다."));
        return;
      }
      // 애니메이션 창
      const list = effectList(root);
      const tools = Fx.el("div", "px-pane-btns");
      const bAdd = Fx.el("button", "fx-btn px-menubtn", "효과 추가 ▾");
      bAdd.onclick = () => menu(bAdd, [Fx.el("div", "fx-sub", "나타내기"), ...EFFS.entr.map((q) => [q[3], () => addEffect("entr", q[0])]), Fx.el("div", "fx-sub", "강조"), ...EFFS.emph.map((q) => [q[3], () => addEffect("emph", q[0])]), Fx.el("div", "fx-sub", "끝내기"), ...EFFS.exit.map((q) => [q[3], () => addEffect("exit", q[0])]), Fx.el("div", "fx-sub", "이동 경로 (점을 끌어 고침)"), ...EFFS.path.map((q) => [q[3], () => addEffect("path", q[0])]), ...(sel.some((n) => n.localName === "pic" && mediaOf(n)) ? [Fx.el("div", "fx-sub", "미디어"), ["재생", () => addEffect("mediacall", "play")]] : [])]);
      const bPlay = Fx.el("button", "fx-btn", "▶ 재생"); bPlay.title = "이 슬라이드부터 쇼로 재생"; bPlay.onclick = () => slideShow(cur, { all: true });
      const bClr = Fx.el("button", "fx-btn", "모두 지우기"); bClr.onclick = () => animEdit(() => []);
      tools.append(bAdd, bPlay, bClr); pane.append(tools);
      if (!list.length) pane.append(Fx.el("div", "px-pane-note", "이 슬라이드에는 애니메이션이 없습니다. 개체를 고르고 「효과 추가」를 누르세요."));
      const names = {}; for (const e of path(root, "cSld/spTree").getElementsByTagNameNS(NS.p, "cNvPr")) names[e.getAttribute("id")] = e.getAttribute("name") || "개체 " + e.getAttribute("id");
      let clickNo = 0;
      const ul = Fx.el("div", "px-anim-list");
      list.forEach((e, i) => {
        if (e.start === "click" || i === 0) clickNo += e.start === "click" ? 1 : 0;
        const r = Fx.el("div", "px-anim-row px-cls-" + e.cls);
        r.append(Fx.el("span", "px-anim-no", e.start === "click" ? String(clickNo) : i === 0 ? "0" : ""), Fx.el("span", "px-anim-ic", { entr: "★", emph: "✦", exit: "☆", path: "↝" }[e.cls] || "•"));
        const nm = Fx.el("span", "px-anim-nm", `${names[e.spid] || "(없는 개체 " + e.spid + ")"}${e.pRg ? ` (문단 ${e.pRg[0] + 1})` : ""} — ${effName(e)}`); nm.title = `${CLS_KO[e.cls] || e.cls} · presetID ${e.id}`; r.append(nm);
        const st = Fx.el("select", "fx-select px-anim-start"); for (const [v, l] of [["click", "클릭할 때"], ["with", "이전 효과와 함께"], ["after", "이전 효과 다음에"]]) { const o = Fx.el("option", null, l); o.value = v; st.append(o); } st.value = e.start;
        st.onchange = () => animEdit((L) => { L[i].start = st.value; return L; });
        const du = Fx.el("input", "fx-input px-anim-dur"); du.type = "number"; du.step = "0.25"; du.min = "0.01"; du.value = (e.dur / 1000).toFixed(2); du.title = "기간(초)";
        du.onchange = () => animEdit((L) => { setEffDur(L[i].el, Math.max(10, parseFloat(du.value) * 1000)); return L; });
        const dl = Fx.el("input", "fx-input px-anim-dly"); dl.type = "number"; dl.step = "0.25"; dl.min = "0"; dl.value = (e.delay / 1000).toFixed(2); dl.title = "지연(초)";
        dl.onchange = () => animEdit((L) => { setEffDelay(L[i].el, (parseFloat(dl.value) || 0) * 1000); return L; });
        const mv = (d) => { const b = Fx.el("button", "fx-btn px-anim-mv", d < 0 ? "▲" : "▼"); b.title = d < 0 ? "앞으로" : "뒤로"; b.onclick = (ev) => { ev.stopPropagation(); animEdit((L) => { const j = i + d; if (j < 0 || j >= L.length) return L; [L[i], L[j]] = [L[j], L[i]]; return L; }); }; return b; };
        const del = Fx.el("button", "fx-btn px-anim-del", "✕"); del.title = "효과 지우기"; del.onclick = (ev) => { ev.stopPropagation(); animEdit((L) => L.filter((_, j) => j !== i)); };
        const ctl = Fx.el("div", "px-anim-ctl"); ctl.append(st, Fx.el("span", null, "기간"), du, Fx.el("span", null, "지연"), dl, mv(-1), mv(1), del);
        r.append(ctl);
        r.onclick = (ev) => { if (ev.target.closest("select,input,button")) return; const n = kids(path(root, "cSld/spTree")).find((q) => { const c = path(nvOf(q.localName === "AlternateContent" ? pickAC(q) || q : q), "cNvPr"); return c && c.getAttribute("id") === e.spid; }); if (n) { sel = [n]; drawSel(); updateTools(); } };
        ul.append(r);
      });
      pane.append(ul);
      pane.append(Fx.el("div", "px-pane-note", "번호 = 클릭 순서. 슬라이드 쇼(F5)에서 클릭·함께·다음에 순서대로 재생됩니다."));
    }
    // 편집 화면에서 전환 미리 보기(이전 슬라이드 → 지금 슬라이드)
    function previewTrans() {
      const t = transOf(D(curPath()).documentElement); if (!t || !slideEl) return;
      const box = Fx.el("div", "px-tr-prev"); box.style.width = W * z + "px"; box.style.height = H * z + "px";
      const mkL = (p) => { const L = Fx.el("div", "px-show-layer"); if (p) { const s2 = renderSlide(p, "show"); s2.style.transform = `scale(${z})`; L.append(s2); } else L.style.background = "#000"; return L; };
      const a = mkL(cur > 0 ? SL[cur - 1].path : null), b = mkL(curPath());
      box.append(a, b); stage.append(box);
      const run = transAnims(t, a, b);
      if (!run.length) { setTimeout(() => box.remove(), 300); return; }
      Promise.all(run.map((q) => q.finished.catch(() => {}))).then(() => box.remove());
    }
    // ---------- SmartArt(다이어그램) 편집 ----------
    // 데이터 모델(dgm:dataModel)과 그림 캐시(dsp:drawing)를 함께 고친다. 항목 추가·삭제 뒤에는 상자를 한 줄(가로/세로)로 다시 놓는다.
    function dgmParts(frame, sp) {
      const gd = path(frame, "graphic/graphicData"), ri = kid(gd, "relIds"); if (!ri) return null;
      const rl = rels(sp), data = rl.get(ratt(ri, "dm")); if (!data || !D(data.path)) return null;
      let drawing = null;
      for (const e of D(data.path).getElementsByTagName("*")) if (e.localName === "dataModelExt" && e.getAttribute("relId")) { const q = rl.get(e.getAttribute("relId")); if (q && D(q.path)) drawing = q.path; }
      const lay = rl.get(ratt(ri, "lo"));
      return { data: data.path, drawing, layout: lay && lay.path };
    }
    const gkid = (e, n) => (e ? Array.from(e.children).find((c) => c.localName === n) || null : null);
    function dgmModel(dd) {
      const R = dd.documentElement, pts = kids(gkid(R, "ptLst"), "pt"), cxns = kids(gkid(R, "cxnLst"), "cxn");
      const byId = new Map(pts.map((p) => [p.getAttribute("modelId"), p]));
      const doc = pts.find((p) => p.getAttribute("type") === "doc");
      const par = cxns.filter((c) => !c.getAttribute("type") || c.getAttribute("type") === "parOf");
      const kidsOf = (id) => par.filter((c) => c.getAttribute("srcId") === id).sort((a, b) => num(a, "srcOrd", 0) - num(b, "srcOrd", 0)).map((c) => ({ id: c.getAttribute("destId"), cxn: c })).filter((q) => byId.has(q.id) && !["parTrans", "sibTrans", "pres"].includes(byId.get(q.id).getAttribute("type") || "node"));
      const flat = [];
      const walk = (id, lv) => { for (const k of kidsOf(id)) { flat.push({ id: k.id, level: lv, pt: byId.get(k.id), cxn: k.cxn }); walk(k.id, lv + 1); } };
      if (doc) walk(doc.getAttribute("modelId"), 0);
      const presOf = (id) => pts.filter((p) => p.getAttribute("type") === "pres" && attr(path(p, "prSet"), "presAssocID", "") === id);
      return { R, pts, cxns, byId, doc, flat, kidsOf, presOf };
    }
    const tText = (t) => (t ? kids(t, "p").map((p) => kids(p).map((r) => (r.localName === "br" ? "\n" : RUNLIKE(r) && kid(r, "t") ? kid(r, "t").textContent : "")).join("")).join("\n") : "");
    // 글 상자(dgm:t · dsp:txBody) 의 문단을 lines 로 — 문단 서식·첫 글자 서식은 같은 자리 것을 다시 쓴다
    function setParas(tx, lines) {
      const doc = tx.ownerDocument, ps = kids(tx, "p");
      const tmpl = (i) => ps[Math.min(i, ps.length - 1)] || null;
      ps.forEach((p) => p.remove());
      lines.forEach((line, i) => {
        const src = tmpl(i), p = mk(doc, "a:p");
        if (src && kid(src, "pPr")) p.append(kid(src, "pPr").cloneNode(true));
        const r0 = src && kids(src).find(RUNLIKE), rp = r0 && kid(r0, "rPr"), er = src && kid(src, "endParaRPr");
        if (line) { const t = mk(doc, "a:t"); t.textContent = line; p.append(mk(doc, "a:r", null, rp ? rp.cloneNode(true) : er ? rename(doc, er, "a:rPr") : mk(doc, "a:rPr", { lang: "ko-KR", altLang: "en-US" }), t)); }
        p.append(er ? er.cloneNode(true) : rp ? rename(doc, rp, "a:endParaRPr") : mk(doc, "a:endParaRPr", { lang: "ko-KR", altLang: "en-US" }));
        tx.append(p);
      });
    }
    // 데이터 모델 → 그림 캐시 글 다시 쓰기
    function dgmSyncText(M, dr) {
      if (!dr) return;
      const presById = new Map(M.pts.filter((p) => p.getAttribute("type") === "pres").map((p) => [p.getAttribute("modelId"), p]));
      const allSp = Array.from(dr.getElementsByTagName("*")).filter((e) => e.localName === "sp"), lvOf = new Map(M.flat.map((f) => [f.id, f.level]));
      const treeMode = allSp.some((s) => (lvOf.get(s.getAttribute("modelId")) || 0) > 0);
      for (const sp of allSp) {
        const nid = sp.getAttribute("modelId");
        if (lvOf.has(nid)) {   // 다시 그린 그림 캐시: 도형이 노드를 바로 가리킨다
          const tx = gkid(sp, "txBody"); if (!tx) continue;
          const lines = [{ text: tText(gkid(M.byId.get(nid), "t")), lvl: 0 }];
          if (!treeMode) { const walk = (id) => { for (const k of M.kidsOf(id)) { lines.push({ text: tText(gkid(M.byId.get(k.id), "t")), lvl: lvOf.get(k.id) || 1 }); walk(k.id); } }; walk(nid); }
          dgmBoxText(tx, lines); continue;
        }
        const pr = presById.get(nid); if (!pr) continue;
        const ps = path(pr, "prSet"), assoc = attr(ps, "presAssocID", ""), nm = attr(ps, "presName", ""), node = M.byId.get(assoc);
        const tx = gkid(sp, "txBody"); if (!tx || !node || ["parTrans", "sibTrans"].includes(node.getAttribute("type"))) continue;
        let lines;
        if (/des|child|Child|sub|Sub|Bullet|bullet/.test(nm) && !/Parent|parent|title|Title/.test(nm)) { lines = []; const walk = (id) => { for (const k of M.kidsOf(id)) { lines.push(tText(gkid(M.byId.get(k.id), "t"))); walk(k.id); } }; walk(assoc); }
        else lines = tText(gkid(node, "t")).split("\n");
        setParas(tx, lines.length ? lines : [""]);
      }
    }
    const newGuid = () => "{" + "xxxxxxxx-xxxx-4xxx-yxxx-xxxxxxxxxxxx".replace(/[xy]/g, (c) => { const r = (Math.random() * 16) | 0; return (c === "x" ? r : (r & 3) | 8).toString(16).toUpperCase(); }) + "}";
    // 맨 위 수준 항목 추가(i 뒤에) — 그 항목의 점·연결·표시 점·그림 도형을 복제
    function dgmAddAfter(M, dr, nodeId, text) {
      const R = M.R, pl = gkid(R, "ptLst"), cl = gkid(R, "cxnLst"), src = M.byId.get(nodeId), cx = M.flat.find((f) => f.id === nodeId).cxn;
      const map = new Map(), nid = (old) => { if (!map.has(old)) map.set(old, newGuid()); return map.get(old); };
      const clonePt = (p) => { const c = p.cloneNode(true); c.setAttribute("modelId", nid(p.getAttribute("modelId"))); if (c.hasAttribute("cxnId")) c.setAttribute("cxnId", nid(c.getAttribute("cxnId"))); return c; };
      const nn = clonePt(src); const t = gkid(nn, "t"); if (t) setParas(t, [text]);
      // 자식(아래 수준)은 복제하지 않는다
      src.after(nn); let last = nn;
      for (const k of ["parTransId", "sibTransId"]) { const tp = M.byId.get(cx.getAttribute(k)); if (tp) { const c = clonePt(tp); last.after(c); last = c; } }
      const presList = M.presOf(nodeId).concat(M.presOf(cx.getAttribute("sibTransId")));
      for (const p of presList) { const c = clonePt(p); const ps = path(c, "prSet"); if (ps) ps.setAttribute("presAssocID", nid(attr(ps, "presAssocID", ""))); pl.append(c); }
      // 연결: parOf(새로) + 표시 점에 닿는 presOf/presParOf
      const ord = num(cx, "srcOrd", 0);
      for (const c of kids(cl, "cxn")) if ((!c.getAttribute("type") || c.getAttribute("type") === "parOf") && c.getAttribute("srcId") === cx.getAttribute("srcId") && num(c, "srcOrd", 0) > ord) c.setAttribute("srcOrd", num(c, "srcOrd", 0) + 1);
      const ncx = cx.cloneNode(true); ncx.setAttribute("modelId", nid(cx.getAttribute("modelId"))); ncx.setAttribute("destId", map.get(nodeId)); ncx.setAttribute("srcOrd", ord + 1);
      for (const k of ["parTransId", "sibTransId"]) if (ncx.hasAttribute(k)) ncx.setAttribute(k, nid(ncx.getAttribute(k)));
      cx.after(ncx);
      const presIds = new Set(presList.map((p) => p.getAttribute("modelId")));
      for (const c of kids(cl, "cxn")) { const ty = c.getAttribute("type"); if (ty && ty !== "parOf" && (presIds.has(c.getAttribute("destId")) || (ty === "presOf" && c.getAttribute("srcId") === nodeId))) { const d = c.cloneNode(true); d.setAttribute("modelId", newGuid()); for (const a of ["srcId", "destId"]) if (map.has(d.getAttribute(a))) d.setAttribute(a, map.get(d.getAttribute(a))); cl.append(d); } }
      // 그림 캐시 도형 복제
      if (dr) {
        const shapes = Array.from(dr.getElementsByTagName("*")).filter((e) => e.localName === "sp");
        let anchor = null;
        for (const sp of shapes) if (presIds.has(sp.getAttribute("modelId"))) { const c = sp.cloneNode(true); c.setAttribute("modelId", map.get(sp.getAttribute("modelId"))); (anchor || sp).after(c); anchor = c; }
      }
      return map.get(nodeId);
    }
    function dgmDelete(M, dr, nodeId) {
      const gone = new Set([nodeId]); const walk = (id) => { for (const k of M.kidsOf(id)) { gone.add(k.id); walk(k.id); } }; walk(nodeId);
      const cx = M.flat.find((f) => f.id === nodeId).cxn;
      for (const id of Array.from(gone)) { const f = M.flat.find((q) => q.id === id); if (f) for (const k of ["parTransId", "sibTransId"]) if (f.cxn.getAttribute(k)) gone.add(f.cxn.getAttribute(k)); }
      const pres = M.pts.filter((p) => p.getAttribute("type") === "pres" && gone.has(attr(path(p, "prSet"), "presAssocID", "")));
      pres.forEach((p) => gone.add(p.getAttribute("modelId")));
      for (const p of M.pts) if (gone.has(p.getAttribute("modelId"))) p.remove();
      for (const c of M.cxns) if (gone.has(c.getAttribute("srcId")) || gone.has(c.getAttribute("destId"))) c.remove();
      const ord = num(cx, "srcOrd", 0);
      for (const c of M.cxns) if (c.isConnected && (!c.getAttribute("type") || c.getAttribute("type") === "parOf") && c.getAttribute("srcId") === cx.getAttribute("srcId") && num(c, "srcOrd", 0) > ord) c.setAttribute("srcOrd", num(c, "srcOrd", 0) - 1);
      if (dr) for (const sp of Array.from(dr.getElementsByTagName("*")).filter((e) => e.localName === "sp")) if (gone.has(sp.getAttribute("modelId"))) sp.remove();
    }
    // 맨 위 수준 상자(와 사이 화살표)를 한 줄로 다시 배치 — 처음 두 상자의 방향·간격 비율을 따른다
    function dgmRelayout(M, dr, opt) {
      opt = opt || {};
      if (!dr) return;
      const shapes = Array.from(dr.getElementsByTagName("*")).filter((e) => e.localName === "sp");
      const shapeOf = (pid) => shapes.find((s) => s.getAttribute("modelId") === pid);
      const top = M.flat.filter((f) => f.level === 0);
      const boxes = top.map((f) => { const ps = M.presOf(f.id).map((p) => shapeOf(p.getAttribute("modelId"))).filter(Boolean); return ps; });
      const arrows = top.map((f) => M.presOf(f.cxn.getAttribute("sibTransId")).map((p) => shapeOf(p.getAttribute("modelId"))).filter(Boolean));
      const xfOf = (s) => { const x = path(s, "spPr/xfrm"); return x ? readXf(x) : null; };
      const groupRect = (list) => { const rs = list.map(xfOf).filter(Boolean); return rs.length ? bbox(rs) : null; };
      const rects = boxes.map(groupRect);
      if (rects.filter(Boolean).length < 1) return;
      const all = bbox(rects.filter(Boolean));
      const horiz = rects.length < 2 || !rects[1] ? all.w >= all.h : Math.abs(rects[1].x - rects[0].x) >= Math.abs(rects[1].y - rects[0].y);
      const A = horiz ? "x" : "y", S = horiz ? "w" : "h";
      const r0 = rects[0], srt = rects.filter(Boolean).slice().sort((a, b) => a[A] - b[A]);
      const gaps = srt.slice(1).map((r, i) => r[A] - (srt[i][A] + srt[i][S])).filter((g) => g > 0);
      const gap0 = gaps.length ? Math.min(...gaps) : r0[S] * 0.3;
      const ratio = opt.ratio || Math.max(0.05, gap0 / Math.max(1, r0[S])), n = rects.length;
      if (opt.measure) return ratio;
      const span = Math.max(all[S], r0[S]);
      const size = span / (n + (n - 1) * ratio), gap = size * ratio;
      const moveTo = (s, r, k, base) => {
        for (const x of [path(s, "spPr/xfrm"), gkid(s, "txXfrm")]) { if (!x) continue; const o = kid(x, "off"), e = kid(x, "ext"); const rel = { x: num(o, "x", 0), y: num(o, "y", 0), w: num(e, "cx", 0), h: num(e, "cy", 0) };
          o.setAttribute(A, Math.round(base + (rel[A] - r[A]) * k)); e.setAttribute(horiz ? "cx" : "cy", Math.round(rel[S] * k)); }
      };
      boxes.forEach((list, i) => { const r = rects[i]; if (!r) return; const k = size / Math.max(1, r[S]); for (const s of list) moveTo(s, r, k, all[A] + i * (size + gap)); });
      arrows.forEach((list, i) => {
        for (const s of list) {
          if (i >= n - 1) { s.remove(); continue; }
          const r = xfOf(s); if (!r) continue; const w = Math.min(r[S], gap * 0.7), c = all[A] + i * (size + gap) + size + gap / 2;
          for (const x of [path(s, "spPr/xfrm"), gkid(s, "txXfrm")]) { if (!x) continue; kid(x, "off").setAttribute(A, Math.round(c - w / 2)); kid(x, "ext").setAttribute(horiz ? "cx" : "cy", Math.round(w)); }
        }
      });
      // 마지막 앞 상자에 화살표가 없으면(마지막을 지웠을 때 등) 앞 것을 복제해 채운다
      const proto = arrows.flat()[0];
      if (proto && proto.isConnected) arrows.forEach((list, i) => { if (i < n - 1 && !list.some((s) => s.isConnected)) { let sib = M.presOf(top[i].cxn.getAttribute("sibTransId"))[0];
          if (!sib) { const pp = M.pts.find((q) => q.getAttribute("modelId") === proto.getAttribute("modelId")); if (!pp) return; sib = pp.cloneNode(true); sib.setAttribute("modelId", newGuid()); const ps = path(sib, "prSet"); if (ps) ps.setAttribute("presAssocID", top[i].cxn.getAttribute("sibTransId")); pp.after(sib); const oc = M.cxns.find((c) => c.getAttribute("type") === "presOf" && c.getAttribute("destId") === pp.getAttribute("modelId")); if (oc) { const nc = oc.cloneNode(true); nc.setAttribute("modelId", newGuid()); nc.setAttribute("srcId", top[i].cxn.getAttribute("sibTransId")); nc.setAttribute("destId", sib.getAttribute("modelId")); oc.after(nc); } } const c = proto.cloneNode(true); c.setAttribute("modelId", sib.getAttribute("modelId")); proto.after(c); const r = xfOf(c), w = Math.min(r[S], gap * 0.7), cc = all[A] + i * (size + gap) + size + gap / 2; for (const x of [path(c, "spPr/xfrm"), gkid(c, "txXfrm")]) { if (!x) continue; kid(x, "off").setAttribute(A, Math.round(cc - w / 2)); kid(x, "ext").setAttribute(horiz ? "cx" : "cy", Math.round(w)); } } });
    }
    // SmartArt 텍스트 창: 항목마다 한 줄, 추가·삭제·수준은 맨 위 수준 목록형/프로세스형만
    // ---- 여러 수준 SmartArt: 구조가 바뀌면 데이터 모델의 노드를 다시 만들고 그림 캐시(dsp)를 새로 그린다 ----
    // 표시 점(pres)·presOf/presParOf 는 레이아웃 엔진 상태라 지운다(PowerPoint 는 열 때 레이아웃 정의로 다시 만든다).
    // 그림 캐시: 모든 수준에 상자가 있던 SmartArt(조직도·계층형)는 나무 모양, 그 밖(목록·프로세스)은 맨 위 상자를 한 줄로 두고 아래 수준은 상자 안 글머리로.
    const DSP = "http://schemas.microsoft.com/office/drawing/2008/diagram";
    function dgmRebuild(P, rows) {
      const d2 = D(P.data), dr = P.drawing ? D(P.drawing) : null, M = dgmModel(d2), R = M.R;
      const pl = gkid(R, "ptLst"), cl = gkid(R, "cxnLst"), docId = M.doc.getAttribute("modelId");
      const shapes = dr ? Array.from(dr.getElementsByTagName("*")).filter((e) => e.localName === "sp") : [];
      const presById = new Map(M.pts.filter((q) => q.getAttribute("type") === "pres").map((q) => [q.getAttribute("modelId"), q]));
      const nodeOfShape = (s) => { const id = s.getAttribute("modelId"); if (M.byId.has(id) && M.byId.get(id).getAttribute("type") !== "pres") return id; const pr = presById.get(id); return pr ? attr(path(pr, "prSet"), "presAssocID", "") : ""; };
      const levelOf = new Map(M.flat.map((f) => [f.id, f.level])), transIds = new Set(M.flat.flatMap((f) => [f.cxn.getAttribute("parTransId"), f.cxn.getAttribute("sibTransId")]).filter(Boolean));
      const xfOf = (s) => { const x = path(s, "spPr/xfrm"); return x ? readXf(x) : null; };
      const area = (s) => { const r = xfOf(s); return r ? r.w * r.h : 0; };
      // 수준별 본보기 상자(글이 있는 가장 큰 도형), 이음 도형(sibTrans·parTrans)
      const boxProto = {}, isTree = shapes.some((s) => (levelOf.get(nodeOfShape(s)) || 0) > 0 && gkid(s, "txBody"));
      for (const s of shapes) { const id = nodeOfShape(s); if (!levelOf.has(id) || !gkid(s, "txBody")) continue; const lv = levelOf.get(id); if (!boxProto[lv] || area(s) > area(boxProto[lv])) boxProto[lv] = s; }
      const arrowProto = shapes.find((s) => transIds.has(nodeOfShape(s)) && M.flat.some((f) => f.cxn.getAttribute("sibTransId") === nodeOfShape(s))) || null;
      const linkProto = shapes.find((s) => transIds.has(nodeOfShape(s)) && M.flat.some((f) => f.cxn.getAttribute("parTransId") === nodeOfShape(s))) || null;
      const rs = shapes.map(xfOf).filter(Boolean), all = rs.length ? bbox(rs) : { x: 0, y: 0, w: 6000000, h: 3000000 };
      const horiz = (() => { const tops = M.flat.filter((f) => f.level === 0).map((f) => shapes.find((s) => nodeOfShape(s) === f.id && gkid(s, "txBody"))).filter(Boolean).map(xfOf); return tops.length >= 2 ? Math.abs(tops[1].x - tops[0].x) >= Math.abs(tops[1].y - tops[0].y) : all.w >= all.h; })();
      const nodeProto = M.flat[0] ? M.flat[0].pt.cloneNode(true) : null;
      // 1) 노드·전이 점·표시 점과 그 연결을 모두 지운다(doc 점과 doc 에 딸린 표시 점은 남김)
      const docPres = new Set(M.pts.filter((q) => q.getAttribute("type") === "pres" && attr(path(q, "prSet"), "presAssocID", "") === docId).map((q) => q.getAttribute("modelId")));
      for (const q of M.pts) { const ty = q.getAttribute("type"); if (q === M.doc || (ty === "pres" && docPres.has(q.getAttribute("modelId")))) continue; q.remove(); }
      for (const c of M.cxns) { const ty = c.getAttribute("type"); if (ty === "presParOf" && docPres.has(c.getAttribute("srcId")) && docPres.has(c.getAttribute("destId"))) continue; if (ty === "presOf" && c.getAttribute("srcId") === docId && docPres.has(c.getAttribute("destId"))) continue; c.remove(); }
      // 2) 줄 → 노드 다시 만들기
      const nsd = `xmlns:dgm="${NS.dgm}" xmlns:a="${NS.a}"`;
      const tnode = (txt) => `<dgm:t ${nsd}><a:bodyPr/><a:lstStyle/>${String(txt).split("\n").map((l) => (l ? `<a:p><a:r><a:rPr lang="ko-KR" altLang="en-US"/><a:t>${esc(l)}</a:t></a:r></a:p>` : `<a:p><a:endParaRPr lang="ko-KR" altLang="en-US"/></a:p>`)).join("")}</dgm:t>`;
      const made = [], stack = [{ id: docId, n: 0 }];
      for (const r of rows) {
        while (stack.length > r.level + 1) stack.pop();
        const par = stack[stack.length - 1], id = newGuid(), pt = newGuid(), st = newGuid(), cx = newGuid();
        let node;
        if (nodeProto) { node = d2.importNode(nodeProto, true); node.setAttribute("modelId", id); node.removeAttribute("type"); node.removeAttribute("cxnId"); const old = gkid(node, "t"); if (old) old.remove(); node.append(frag(d2, tnode(r.text))[0]); }
        else node = frag(d2, `<dgm:pt ${nsd} modelId="${id}"><dgm:prSet phldrT="[텍스트]"/><dgm:spPr/>${tnode(r.text)}</dgm:pt>`)[0];
        pl.append(node);
        for (const [tid, ty] of [[pt, "parTrans"], [st, "sibTrans"]]) pl.append(frag(d2, `<dgm:pt ${nsd} modelId="${tid}" type="${ty}" cxnId="${cx}"><dgm:prSet/><dgm:spPr/><dgm:t><a:bodyPr/><a:lstStyle/><a:p><a:endParaRPr lang="ko-KR" altLang="en-US"/></a:p></dgm:t></dgm:pt>`)[0]);
        cl.append(frag(d2, `<dgm:cxn ${nsd} modelId="${cx}" srcId="${par.id}" destId="${id}" srcOrd="${par.n++}" destOrd="0" parTransId="${pt}" sibTransId="${st}"/>`)[0]);
        const m = { id, pt, st, level: r.level, text: r.text, parent: par.m || null, kids: [] }; if (par.m) par.m.kids.push(m); made.push(m); r.newId = id; r.id = id;
        stack.push({ id, n: 0, m });
      }
      // 3) 그림 캐시 새로 그리기
      if (dr) {
        const tree = Array.from(dr.getElementsByTagName("*")).find((e) => e.localName === "spTree");
        shapes.forEach((s) => s.remove());
        const anyProto = boxProto[0] || Object.values(boxProto)[0] || null;
        const mkBox = (m, rc, lines) => {
          const proto = (isTree && (boxProto[m.level] || boxProto[Math.max(...Object.keys(boxProto).map(Number).filter((k) => k <= m.level))])) || anyProto;
          let s;
          if (proto) s = proto.cloneNode(true);
          else s = frag(dr, `<dsp:sp xmlns:dsp="${DSP}" xmlns:a="${NS.a}" modelId=""><dsp:nvSpPr><dsp:cNvPr id="0" name=""/><dsp:cNvSpPr/></dsp:nvSpPr><dsp:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/></a:xfrm><a:prstGeom prst="roundRect"><a:avLst/></a:prstGeom><a:solidFill><a:schemeClr val="accent1"/></a:solidFill></dsp:spPr><dsp:txBody><a:bodyPr anchor="ctr"/><a:lstStyle/><a:p><a:pPr algn="ctr"/><a:r><a:rPr lang="ko-KR" altLang="en-US"><a:solidFill><a:schemeClr val="lt1"/></a:solidFill></a:rPr><a:t>x</a:t></a:r></a:p></dsp:txBody></dsp:sp>`)[0];
          s.setAttribute("modelId", m.id);
          for (const x of [path(s, "spPr/xfrm"), gkid(s, "txXfrm")]) if (x) { const o = kid(x, "off"), e = kid(x, "ext"); o.setAttribute("x", Math.round(rc.x)); o.setAttribute("y", Math.round(rc.y)); e.setAttribute("cx", Math.round(rc.w)); e.setAttribute("cy", Math.round(rc.h)); x.removeAttribute("rot"); }
          const tx = gkid(s, "txBody"); if (tx) dgmBoxText(tx, lines);
          tree.append(s); return s;
        };
        if (isTree) {
          // 나무: 잎 순서대로 가로 자리, 부모는 자식들 가운데, 수준마다 한 줄
          const roots = made.filter((m) => m.level === 0); let leaf = 0;
          const place2 = (m) => { if (!m.kids.length) { m.cx = leaf++; return m.cx; } const xs = m.kids.map(place2); m.cx = (xs[0] + xs[xs.length - 1]) / 2; return m.cx; };
          roots.forEach(place2);
          const depth = Math.max(...made.map((m) => m.level)) + 1, cols = Math.max(1, leaf);
          const cw = all.w / cols, rh = all.h / depth, bw = Math.min(cw * 0.86, (boxProto[0] ? xfOf(boxProto[0]).w : cw) * 1.0), bh = Math.min(rh * 0.6, (anyProto ? xfOf(anyProto).h : rh * 0.6));
          const rect = (m) => ({ x: all.x + (m.cx + 0.5) * cw - bw / 2, y: all.y + m.level * rh + (rh - bh) / 2, w: bw, h: bh });
          // 이음선(먼저 그려 상자 뒤에)
          for (const m of made) if (m.parent) {
            const a = rect(m.parent), b2 = rect(m), x1 = a.x + a.w / 2, y1 = a.y + a.h, x2 = b2.x + b2.w / 2, y2 = b2.y, my = (y1 + y2) / 2;
            const L = Math.min(x1, x2), T = y1, Wd = Math.max(1, Math.abs(x2 - x1)), Hd = Math.max(1, y2 - y1);
            const ln = linkProto ? kid(path(linkProto, "spPr"), "ln") : null;
            const s = frag(dr, `<dsp:sp xmlns:dsp="${DSP}" xmlns:a="${NS.a}" modelId="${m.pt}"><dsp:nvSpPr><dsp:cNvPr id="0" name=""/><dsp:cNvSpPr/></dsp:nvSpPr><dsp:spPr><a:xfrm><a:off x="${Math.round(L)}" y="${Math.round(T)}"/><a:ext cx="${Math.round(Wd)}" cy="${Math.round(Hd)}"/></a:xfrm><a:custGeom><a:avLst/><a:gdLst/><a:ahLst/><a:cxnLst/><a:rect l="0" t="0" r="0" b="0"/><a:pathLst><a:path w="${Math.round(Wd)}" h="${Math.round(Hd)}" fill="none"><a:moveTo><a:pt x="${Math.round(x1 - L)}" y="0"/></a:moveTo><a:lnTo><a:pt x="${Math.round(x1 - L)}" y="${Math.round(my - T)}"/></a:lnTo><a:lnTo><a:pt x="${Math.round(x2 - L)}" y="${Math.round(my - T)}"/></a:lnTo><a:lnTo><a:pt x="${Math.round(x2 - L)}" y="${Math.round(Hd)}"/></a:lnTo></a:path></a:pathLst></a:custGeom><a:noFill/>${ln ? new XMLSerializer().serializeToString(ln) : `<a:ln w="12700"><a:solidFill><a:schemeClr val="accent1"><a:shade val="80000"/></a:schemeClr></a:solidFill></a:ln>`}</dsp:spPr></dsp:sp>`)[0];
            tree.append(s);
          }
          for (const m of made) mkBox(m, rect(m), [{ text: m.text, lvl: 0 }]);
        } else {
          // 목록·프로세스: 맨 위 상자 한 줄 + 사이 화살표, 아래 수준은 상자 안 글머리
          const tops = made.filter((m) => m.level === 0), n = Math.max(1, tops.length);
          const A = horiz ? "x" : "y", S = horiz ? "w" : "h";
          const ratio = arrowProto ? 0.45 : 0.12, size = all[S] / (n + (n - 1) * ratio), gap = size * ratio;
          const desc = (m, out) => { for (const k of m.kids) { out.push({ text: k.text, lvl: k.level }); desc(k, out); } return out; };
          tops.forEach((m, i) => {
            const rc = { x: all.x, y: all.y, w: all.w, h: all.h }; rc[A] = all[A] + i * (size + gap); rc[S] = size;
            mkBox(m, rc, [{ text: m.text, lvl: 0 }].concat(desc(m, [])));
            if (arrowProto && i < n - 1) {
              const s = arrowProto.cloneNode(true), r0 = xfOf(arrowProto), w = Math.min(horiz ? r0.w : r0.h, gap * 0.7), c = all[A] + i * (size + gap) + size + gap / 2;
              s.setAttribute("modelId", m.st);
              for (const x of [path(s, "spPr/xfrm"), gkid(s, "txXfrm")]) if (x) { const o = kid(x, "off"), e = kid(x, "ext"); const oth = horiz ? "y" : "x", othS = horiz ? "cy" : "cx", othLen = num(e, othS, 0); o.setAttribute(A, Math.round(c - w / 2)); e.setAttribute(horiz ? "cx" : "cy", Math.round(w)); o.setAttribute(oth, Math.round(all[oth] + (all[horiz ? "h" : "w"] - othLen) / 2)); }
              const tx = gkid(s, "txBody"); if (tx) setParas(tx, [""]);
              tree.append(s);
            }
          });
        }
        touch(P.drawing);
      }
      touch(P.data);
      return made;
    }
    // 상자 글: 첫 줄은 상자 글 서식, 아래 수준은 글머리·들여쓰기(왼쪽 맞춤)
    function dgmBoxText(tx, lines) {
      const doc = tx.ownerDocument, ps = kids(tx, "p"), src = ps[0] || null;
      const r0 = src && kids(src).find(RUNLIKE), rp = r0 && kid(r0, "rPr"), er = src && kid(src, "endParaRPr");
      ps.forEach((q) => q.remove());
      for (const ln of lines) {
        const p = mk(doc, "a:p");
        if (ln.lvl > 0) { const pp = mk(doc, "a:pPr", { marL: 114300 * (ln.lvl + 1), lvl: Math.min(8, ln.lvl), indent: -114300, algn: "l" }); pp.append(mk(doc, "a:buChar", { char: "•" })); p.append(pp); }
        else if (src && kid(src, "pPr")) p.append(kid(src, "pPr").cloneNode(true));
        const rr = rp ? rp.cloneNode(true) : mk(doc, "a:rPr", { lang: "ko-KR", altLang: "en-US" }); if (ln.lvl > 0 && rr.hasAttribute("sz")) rr.setAttribute("sz", Math.max(800, Math.round(num(rr, "sz", 1800) * 0.78)));
        if (ln.text) { const tt = mk(doc, "a:t"); tt.textContent = ln.text; p.append(mk(doc, "a:r", null, rr, tt)); }
        p.append(er ? er.cloneNode(true) : mk(doc, "a:endParaRPr", { lang: "ko-KR", altLang: "en-US" }));
        tx.append(p);
      }
      if (lines.some((l) => l.lvl > 0)) { const bp = kid(tx, "bodyPr"); if (bp) bp.setAttribute("anchor", "t"); }
    }
    function editDiagram(frame) {
      if (VO) return;
      const sp = curPath(), P = dgmParts(frame, sp);
      if (!P) return Fx.status("이 SmartArt 는 데이터 파트를 찾지 못해 고칠 수 없습니다");
      const dd = D(P.data), M = dgmModel(dd);
      const rows = M.flat.map((f) => ({ id: f.id, level: f.level, text: tText(gkid(f.pt, "t")) }));
      const orig = rows.map((r) => r.id + ":" + r.level).join("|");
      const E = (t, c, x) => { const e = document.createElement(t); if (c) e.className = c; if (x != null) e.textContent = x; return e; };
      const back = E("div", "fx-dlg-back"), dlg = E("div", "fx-dlg px-dgm-dlg"), body = E("div", "fx-dlg-body"), foot = E("div", "fx-dlg-foot");
      const lay = P.layout && D(P.layout) ? attr(D(P.layout).documentElement, "uniqueId", "") : "";
      dlg.append(E("div", "fx-dlg-head", "SmartArt 텍스트 편집"));
      const list = E("div", "px-dgm-list"); body.append(list);
      const live = () => rows.filter((q) => !q.deleted);
      const focusRow = (r) => { const k = live().indexOf(r), ins = list.querySelectorAll("input"); if (ins[k]) ins[k].focus(); };
      const draw = () => {
        list.innerHTML = "";
        live().forEach((r) => {
          const i = rows.indexOf(r);
          const line = E("div", "px-dgm-row"); line.style.paddingLeft = r.level * 22 + "px"; line.dataset.level = r.level;
          const inp = E("input", "fx-input px-dgm-in"); inp.value = r.text; inp.oninput = () => (r.text = inp.value);
          inp.onkeydown = (e) => {
            if (e.key === "Enter") { e.preventDefault(); addAt(i); }
            else if (e.key === "Tab") { e.preventDefault(); e.shiftKey ? outdent(r) : indent(r); focusRow(r); }
            else if (e.key === "Backspace" && !inp.value && live().length > 1) { e.preventDefault(); const k = live().indexOf(r); del(r); const p2 = live()[Math.max(0, k - 1)]; if (p2) focusRow(p2); }
          };
          const mkb = (txt, title, fn) => { const b2 = E("button", "fx-btn px-dgm-op", txt); b2.title = title; b2.type = "button"; b2.onclick = () => { fn(); }; return b2; };
          line.append(E("span", "px-dgm-bu", r.level ? "◦" : "•"), inp, mkb("+", "아래에 항목 추가 (Enter)", () => addAt(i)), mkb("↳", "하위 항목 추가", () => addAt(i, true)), mkb("←", "수준 올리기 (Shift+Tab)", () => outdent(r)), mkb("→", "수준 내리기 (Tab)", () => indent(r)), mkb("✕", "항목 삭제", () => del(r)));
          list.append(line);
        });
      };
      // 추가: 같은 수준(child 면 한 수준 아래)으로 r 의 하위 항목들 뒤에
      const addAt = (i, child) => {
        const r = rows[i], lv = r.level + (child ? 1 : 0); let j = i + 1;
        if (!child) while (j < rows.length && (rows[j].deleted || rows[j].level > r.level)) j++;
        const n = { id: null, level: lv, text: "", after: r }; rows.splice(j, 0, n); draw(); focusRow(n); return n;
      };
      const prevLive = (r) => { const L = live(), k = L.indexOf(r); return k > 0 ? L[k - 1] : null; };
      const subtree = (r) => { const L = live(), k = L.indexOf(r), out = [r]; for (let q = k + 1; q < L.length && L[q].level > r.level; q++) out.push(L[q]); return out; };
      const indent = (r) => { const p2 = prevLive(r); if (!p2 || p2.level < r.level) return false; for (const q of subtree(r)) q.level++; draw(); return true; };
      const outdent = (r) => { if (r.level === 0) return false; for (const q of subtree(r)) q.level--; draw(); return true; };
      const del = (r) => { if (live().length <= 1) return false; const L = live(), k = L.indexOf(r); for (let q = k + 1; q < L.length && L[q].level > r.level; q++) L[q].level--; r.deleted = true; draw(); return true; };
      draw();
      body.append(E("div", "px-pane-note", `Enter 로 항목 추가, Tab/Shift+Tab 로 수준 내리기/올리기, 빈 줄에서 Backspace 로 삭제. 구조가 바뀌면 상자를 다시 배치합니다(레이아웃: ${lay.split("/").pop() || "?"}).`));
      const close = () => { back.remove(); document.removeEventListener("keydown", key, true); };
      const key = (e) => { if (e.key === "Escape") { e.stopPropagation(); close(); } };
      const ok = E("button", "fx-btn fx-primary", "확인"), cancel = E("button", "fx-btn", "취소"); ok.type = cancel.type = "button";
      cancel.onclick = close;
      ok.onclick = () => {
        close();
        const L = live(); if (!L.length) return;
        // 수준 정리: 첫 줄 0, 앞 줄보다 두 수준 이상 깊어지지 않게
        L.forEach((r, k) => { r.level = k === 0 ? 0 : Math.max(0, Math.min(r.level, L[k - 1].level + 1)); });
        const struct = L.map((r) => r.id + ":" + r.level).join("|") !== orig;
        const paths = [P.data].concat(P.drawing ? [P.drawing] : []);
        change(paths, () => {
          const d2 = D(P.data), dr = P.drawing ? D(P.drawing) : null;
          // 한 수준 목록에서 항목만 더하고 뺀 경우: 표시 점까지 복제해 원래 모양을 살린다
          const simple = dr && L.every((r) => r.level === 0) && dgmModel(d2).flat.every((f) => f.level === 0) && L[0].id && dgmModel(d2).flat.some((f) => f.id === L[0].id);
          if (struct && simple) {
            let M2 = dgmModel(d2); const ratio0 = dgmRelayout(M2, dr, { measure: true });
            let prev = null;
            for (const r of L) { if (!r.id) { r.newId = r.id = dgmAddAfter(M2, dr, prev.id, r.text || " "); M2 = dgmModel(d2); } prev = r; }
            const keep = new Set(L.map((r) => r.id));
            for (const f of M2.flat.slice()) if (!keep.has(f.id)) { M2 = dgmModel(d2); if (M2.byId.has(f.id)) dgmDelete(M2, dr, f.id); }
            M2 = dgmModel(d2);
            for (const r of L) { const pt = M2.byId.get(r.id); const tt = pt && gkid(pt, "t"); if (tt && tText(tt) !== r.text) setParas(tt, r.text.split("\n")); }
            dgmRelayout(M2, dr, { ratio: ratio0 }); dgmSyncText(dgmModel(d2), dr);
            touch(P.data); touch(P.drawing); return;
          }
          if (struct) { dgmRebuild(P, L); return; }
          const M2 = dgmModel(d2);
          for (const r of L) { const pt = M2.byId.get(r.id); if (!pt) continue; let t = gkid(pt, "t"); if (!t) { t = frag(d2, `<dgm:t xmlns:dgm="${NS.dgm}"><a:bodyPr/><a:lstStyle/><a:p><a:endParaRPr lang="ko-KR"/></a:p></dgm:t>`)[0]; pt.append(t); } if (tText(t) !== r.text) setParas(t, r.text.split("\n")); }
          dgmSyncText(dgmModel(d2), dr);
          touch(P.data); if (P.drawing) touch(P.drawing);
        });
        Fx.status("SmartArt 를 고쳤습니다");
      };
      foot.append(cancel, ok); dlg.append(body, foot); back.append(dlg); document.body.append(back);
      document.addEventListener("keydown", key, true);
      const first = list.querySelector("input"); if (first) first.focus();
      return { rows, ok, addAt, indent, outdent, del };
    }
    // ---------- PDF 내보내기 · 인쇄(공용 Fx.exportPdf) ----------
    // 슬라이드 DOM → SVG(foreignObject) 문자열. 그림(blob:)은 data: 로 바꿔 넣고 pptx.css 를 함께 싣는다.
    let pxCssText = null;
    async function pxCss() {
      if (pxCssText != null) return pxCssText;
      try { pxCssText = await (await fetch(Fx.media + "/ed/pptx.css")).text(); } catch { pxCssText = ""; }
      return pxCssText;
    }
    const dataUrls = new Map();
    async function toDataUrl(u) {
      if (dataUrls.has(u)) return dataUrls.get(u);
      const b = await (await fetch(u)).blob();
      const d = await new Promise((ok) => { const r = new FileReader(); r.onload = () => ok(r.result); r.readAsDataURL(b); });
      dataUrls.set(u, d); return d;
    }
    async function slideSvg(p, wpx, hpx) {
      const s = renderSlide(p, "show");
      const host = document.createElement("div"); host.style.cssText = `position:fixed;left:-${W + 100}px;top:0;width:${W}px;height:${H}px;overflow:hidden;pointer-events:none`;
      host.append(s); document.body.append(host);
      try {
        await Promise.all([...urlP.values()].map((q) => q.catch(() => null)));
        await new Promise((r) => requestAnimationFrame(() => requestAnimationFrame(r)));
        for (const im of s.querySelectorAll("image")) { const h = im.getAttribute("href"); if (h && h.startsWith("blob:")) im.setAttribute("href", await toDataUrl(h)); }
        for (const e of [s, ...s.querySelectorAll("*")]) { const bg = e.style && e.style.backgroundImage; const m = bg && /url\("?(blob:[^")]+)"?\)/.exec(bg); if (m) e.style.backgroundImage = `url("${await toDataUrl(m[1])}")`; }
        s.style.transform = "none"; s.style.left = "0"; s.style.top = "0";
        const html = new XMLSerializer().serializeToString(s), css = (await pxCss()).replace(/]]>/g, "");
        return `<svg xmlns="http://www.w3.org/2000/svg" width="${wpx}" height="${hpx}" viewBox="0 0 ${W} ${H}"><foreignObject x="0" y="0" width="${W}" height="${H}"><div xmlns="http://www.w3.org/1999/xhtml" style="width:${W}px;height:${H}px;position:relative;overflow:hidden"><style><![CDATA[${css}]]></style>${html}</div></foreignObject></svg>`;
      } finally { host.remove(); }
    }
    async function slideCanvas(p, wpx, hpx) {
      const svg = await slideSvg(p, wpx, hpx);
      // foreignObject 가 든 SVG 는 blob: 주소로 그리면 캔버스가 오염(tainted)돼 PDF 로 못 뽑는다 → data: 주소로 그린다
      const img = new Image(); await new Promise((ok, no) => { img.onload = ok; img.onerror = () => no(new Error("슬라이드 그림 실패")); img.src = "data:image/svg+xml;charset=utf-8," + encodeURIComponent(svg); });
      const c = document.createElement("canvas"); c.width = wpx; c.height = hpx; const g = c.getContext("2d"); g.fillStyle = "#fff"; g.fillRect(0, 0, wpx, hpx); g.drawImage(img, 0, 0, wpx, hpx); return c;
    }
    const notesText = (sp) => { const np = relOf(sp, "notesSlide"), body = np && notesBodyOf(np); return body ? kids(kid(body, "txBody"), "p").map((q) => kids(q).map((c) => (c.localName === "br" ? "\n" : RUNLIKE(c) && kid(c, "t") ? kid(c, "t").textContent : "")).join("")).join("\n") : ""; };
    function wrapText(g, text, maxW) {
      const out = [];
      for (const para of String(text).split("\n")) { let line = ""; for (const ch of para) { if (g.measureText(line + ch).width > maxW && line) { const sp = line.lastIndexOf(" "); if (sp > 0 && /\S/.test(ch)) { out.push(line.slice(0, sp)); line = line.slice(sp + 1) + ch; } else { out.push(line); line = ch; } } else line += ch; } out.push(line); }
      return out;
    }
    // 쪽 목록 만들기: kind = slides | handout | notes, n = 유인물 한 쪽 장수, which = all | cur
    function pdfPages(kind, n, which, hidden) {
      const list = (which === "cur" ? [cur] : SL.map((_, i) => i)).filter((i) => hidden || which === "cur" || attr(D(SL[i].path).documentElement, "show", "1") !== "0").map((i) => SL[i].path);
      const sw = SW / 12700, sh = SH / 12700;
      if (kind === "slides") return list.map((p) => ({ w: sw, h: sh, draw: (o) => slideCanvas(p, (o && o.wpx) || Math.round(W * 2), (o && o.hpx) || Math.round(H * 2)) }));
      const A4 = { w: 595.28, h: 841.89 };
      if (kind === "notes") return list.map((p, i) => ({ w: A4.w, h: A4.h, draw: async (o) => {
        const wpx = (o && o.wpx) || 1240, hpx = (o && o.hpx) || 1754, k = wpx / A4.w;
        const c = document.createElement("canvas"); c.width = wpx; c.height = hpx; const g = c.getContext("2d"); g.fillStyle = "#fff"; g.fillRect(0, 0, wpx, hpx);
        const bw = (A4.w - 120) * k, bh = bw * SH / SW, bx = 60 * k, by = 60 * k;
        const im = await slideCanvas(p, Math.round(bw), Math.round(bh)); g.drawImage(im, bx, by, bw, bh); g.strokeStyle = "#999"; g.lineWidth = Math.max(1, k * 0.5); g.strokeRect(bx, by, bw, bh);
        g.fillStyle = "#222"; const fs = 12 * k; g.font = `${fs}px "Malgun Gothic","맑은 고딕","Noto Sans KR","Noto Sans CJK KR",sans-serif`; g.textBaseline = "top";
        let y = by + bh + 30 * k; for (const ln of wrapText(g, notesText(p), bw)) { if (y > hpx - 50 * k) break; g.fillText(ln, bx, y); y += fs * 1.5; }
        g.fillStyle = "#666"; g.font = `${10 * k}px sans-serif`; g.fillText(String(SL.findIndex((s) => s.path === p) + 1), wpx - 70 * k, hpx - 40 * k);
        return c;
      } }));
      // 유인물: 1·2·3·4·6·9 장 / 쪽
      const grid = { 1: [1, 1], 2: [1, 2], 3: [1, 3], 4: [2, 2], 6: [2, 3], 9: [3, 3] }[n] || [2, 3];
      const per = grid[0] * grid[1], pages = [];
      for (let i = 0; i < list.length; i += per) {
        const chunk = list.slice(i, i + per), base = i;
        pages.push({ w: A4.w, h: A4.h, draw: async (o) => {
          const wpx = (o && o.wpx) || 1240, hpx = (o && o.hpx) || 1754, k = wpx / A4.w;
          const c = document.createElement("canvas"); c.width = wpx; c.height = hpx; const g = c.getContext("2d"); g.fillStyle = "#fff"; g.fillRect(0, 0, wpx, hpx);
          const m = 36 * k, lines = n === 3, cols = grid[0], rows2 = grid[1];
          const cellW = (wpx - m * 2) / cols, cellH = (hpx - m * 2) / rows2, gap = 14 * k;
          const sw2 = lines ? cellW * 0.5 : cellW - gap, sh2 = sw2 * SH / SW, fit = Math.min(1, (cellH - gap) / sh2), dw = sw2 * fit, dh = sh2 * fit;
          for (let j = 0; j < chunk.length; j++) {
            const cx = m + (j % cols) * cellW + (lines ? 0 : (cellW - dw) / 2), cy = m + Math.floor(j / cols) * cellH + (cellH - dh) / 2;
            const im = await slideCanvas(chunk[j], Math.round(dw), Math.round(dh)); g.drawImage(im, cx, cy, dw, dh); g.strokeStyle = "#999"; g.lineWidth = Math.max(1, k * 0.5); g.strokeRect(cx, cy, dw, dh);
            if (lines) { g.strokeStyle = "#bbb"; for (let q = 1; q <= 7; q++) { const yy = cy + (dh / 8) * q; g.beginPath(); g.moveTo(cx + dw + 20 * k, yy); g.lineTo(wpx - m, yy); g.stroke(); } }
          }
          g.fillStyle = "#666"; g.font = `${9 * k}px sans-serif`; g.fillText(String(Math.floor(base / per) + 1), wpx - m, hpx - m / 2);
          return c;
        } });
      }
      return pages;
    }
    async function exportPdf(kind, n, which) {
      if (masterBlock("PDF 내보내기를")) return;
      if (typeof Fx.exportPdf !== "function") return Fx.status("이 판에는 PDF 내보내기가 없습니다");
      if (editing) endEdit(); saveNotes();
      const pages = pdfPages(kind, n, which);
      if (!pages.length) return Fx.status("내보낼 슬라이드가 없습니다");
      const base = (Fx.loadMsg && Fx.loadMsg.name ? Fx.loadMsg.name.replace(/\.[^.]+$/, "") : "발표") + (kind === "handout" ? `-유인물${n}` : kind === "notes" ? "-노트" : "");
      return await Fx.exportPdf(pages, { name: base + ".pdf" });
    }
    // ---------- 차트 ----------
    async function insertChart() {
      const T = curTable();   // 표를 골랐으면 그 값(고른 칸 범위, 칸 하나면 표 전체)으로 미리 채운다: 첫 행=계열 이름, 첫 열=항목
      if (editing) endEdit();
      if (!window.FxChart) return Fx.status("차트 모듈(fxchart.js)을 읽지 못했습니다");
      let base = null;
      if (T) { const rows = tableRows(T, T.single ? { r1: 0, c1: 0, r2: T.nr - 1, c2: T.nc - 1 } : T.g); if (rows.length >= 2 && rows[0].length >= 2) base = window.FxChart.fromTable(rows); }
      const spec = await window.FxChart.editDialog(base, { title: base ? "차트 넣기 — 고른 표 값" : "차트 넣기" }); if (!spec) return;
      const cp = nextName("ppt/charts/chart", ".xml"); let w = Math.round(SW * 0.5), h = Math.round(SH * 0.5); let c = center(w, h);
      if (T) {   // 표와 겹치지 않게: 오른쪽 → 아래(자리가 좁으면 비율 그대로 줄여서, 슬라이드 1/4 이상일 때) → 가운데
        const r = rectOf(T.frame, slideCtx(curPath()));
        if (r) {
          const fit = (aw, ah) => { const k = Math.min(1, aw / w, ah / h); return { w: Math.round(w * k), h: Math.round(h * k) }; };
          const R = fit(SW - (r.x + r.w), SH), B = fit(SW, SH - (r.y + r.h)), big = (q) => q.w * q.h >= SW * SH / 16;
          const pick = R.w * R.h >= B.w * B.h ? "R" : "B", q = pick === "R" ? R : B;
          if (big(q)) { w = q.w; h = q.h; c = pick === "R" ? { x: r.x + r.w, y: Math.max(0, Math.min(SH - h, r.y)) } : { x: Math.max(0, Math.min(SW - w, r.x)), y: r.y + r.h }; }
        }
      }
      insertXml((id, p) => {
        setDoc(cp, parseXml(window.FxChart.toXml(spec))); addOverride(cp, window.FxChart.CONTENT_TYPE);
        const rid = addRel(p, window.FxChart.REL_TYPE, cp);
        return `<p:graphicFrame><p:nvGraphicFramePr><p:cNvPr id="${id}" name="차트 ${id}"/><p:cNvGraphicFramePr/><p:nvPr/></p:nvGraphicFramePr>${XF(c.x, c.y, w, h, "p:xfrm")}<a:graphic><a:graphicData uri="${window.FxChart.URI}"><c:chart xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" r:id="${rid}"/></a:graphicData></a:graphic></p:graphicFrame>`;
      }, null, [cp]);
    }
    async function editChart(n, cp) {
      if (VO) return;
      if (!window.FxChart || !D(cp)) return;
      let spec = null; try { spec = window.FxChart.parse(D(cp)); } catch {}
      const ns = await window.FxChart.editDialog(spec, { title: "차트 데이터 편집" }); if (!ns) return;
      sel = [n];
      const same = spec && ns.type === spec.type && (ns.type !== "bar" || ((ns.barDir || "col") === (spec.barDir || "col") && /stacked/i.test(ns.grouping || "") === /stacked/i.test(spec.grouping || "")));
      change([cp], () => {
        if (same) { chartInPlace(D(cp), ns, spec); touch(cp); }
        else setDoc(cp, parseXml(window.FxChart.toXml(Object.assign({}, spec || {}, ns, { series: ns.series.map((q, i) => Object.assign({}, (spec && spec.series[i]) || {}, q)) }))));
        embedDirty.add(cp);
      });
    }
    // 차트 데이터만 바꾸기 — 원래 chartSpace(색·글꼴·축·레이블 서식)는 두고 계열 수·c:tx/c:cat/c:val 의 참조와 캐시만 고친다
    const embedDirty = new Set();
    const colName = (i) => { let s = ""; i++; while (i > 0) { const m = (i - 1) % 26; s = String.fromCharCode(65 + m) + s; i = Math.floor((i - 1) / 26); } return s; };
    function chartInPlace(doc, ns, old) {
      const C = NS.c, root = doc.documentElement, pf = root.prefix ? root.prefix + ":" : "";
      const ce = (n) => doc.createElementNS(C, pf + n);
      const ck = (e, n) => (e ? Array.from(e.children).find((c) => c.localName === n && c.namespaceURI === C) || null : null);
      const plot = Array.from(doc.getElementsByTagNameNS(C, "plotArea"))[0]; if (!plot) return;
      const groups = Array.from(plot.children).filter((g) => /Chart$/.test(g.localName));
      const sers = groups.flatMap((g) => Array.from(g.children).filter((c) => c.localName === "ser"));
      if (!sers.length) return;
      // 시트 이름: 기존 참조에서
      let sheet = "Sheet1";
      for (const f of doc.getElementsByTagNameNS(C, "f")) { const m = /^(.*)!/.exec(f.textContent); if (m) { sheet = m[1]; break; } }
      const want = ns.series || [], n = Math.max(0, ...want.map((q) => (q.values || []).length), ...want.map((q) => (q.categories || []).length));
      const cats = (want[0] && want[0].categories) || [];
      const anyRef = !!doc.getElementsByTagNameNS(C, "f").length;
      // 계열 수 맞추기: 남는 것은 지우고 모자라면 마지막 계열을 복제(같은 그룹 안)
      let mxIdx = 0; for (const sr of sers) mxIdx = Math.max(mxIdx, num(ck(sr, "idx"), "val", 0), num(ck(sr, "order"), "val", 0));
      while (sers.length > want.length && sers.length > 1) sers.pop().remove();
      while (sers.length < want.length) {
        const last = sers[sers.length - 1], cl2 = last.cloneNode(true); mxIdx++;
        for (const k of ["idx", "order"]) { const e = ck(cl2, k); if (e) e.setAttribute("val", mxIdx); }
        // 복제한 계열 색은 다음 강조색으로(원래 단색이면)
        const sf = ck(cl2, "spPr"); if (sf) { const clr = sf.getElementsByTagNameNS(NS.a, "schemeClr")[0]; if (clr && /^accent\d$/.test(clr.getAttribute("val"))) clr.setAttribute("val", "accent" + ((mxIdx % 6) + 1)); else { const rg = sf.getElementsByTagNameNS(NS.a, "srgbClr")[0]; if (rg) rg.setAttribute("val", window.FxChart.PALETTE[mxIdx % window.FxChart.PALETTE.length].slice(1)); } }
        last.after(cl2); sers.push(cl2);
      }
      const setCache = (holder, isNum, ref, vals) => {
        // holder = c:tx / c:cat / c:val / c:xVal / c:yVal
        let r = ck(holder, isNum ? "numRef" : "strRef") || ck(holder, "numRef") || ck(holder, "strRef") || ck(holder, "multiLvlStrRef");
        const lit = ck(holder, isNum ? "numLit" : "strLit") || ck(holder, "numLit") || ck(holder, "strLit"), v = ck(holder, "v");
        if (v && !r && !lit) { v.textContent = vals[0] == null ? "" : String(vals[0]); return; }
        const numType = r ? r.localName === "numRef" : lit ? lit.localName === "numLit" : isNum;
        if (r && r.localName === "multiLvlStrRef") { const nr = ce("strRef"); r.replaceWith(nr); r = nr; }
        let cache;
        if (r || (!lit && anyRef)) {
          if (!r) { r = ce(numType ? "numRef" : "strRef"); holder.append(r); }
          let f = ck(r, "f"); if (!f) { f = ce("f"); r.prepend(f); } f.textContent = ref;
          cache = ck(r, numType ? "numCache" : "strCache"); if (!cache) { cache = ce(numType ? "numCache" : "strCache"); f.after(cache); }
        } else { cache = lit || ce(numType ? "numLit" : "strLit"); if (!lit) holder.append(cache); }
        Array.from(cache.children).filter((c) => c.localName === "pt" || c.localName === "ptCount").forEach((c) => c.remove());
        const fc = ck(cache, "formatCode"); if (numType && !fc) cache.prepend(Object.assign(ce("formatCode"), { textContent: "General" }));
        const cnt = ce("ptCount"); cnt.setAttribute("val", vals.length);
        const after = ck(cache, "formatCode"); if (after) after.after(cnt); else cache.prepend(cnt);
        let prev = cnt;
        vals.forEach((x, i) => { if (x == null || x === "" || (numType && isNaN(+x))) return; const pt = ce("pt"); pt.setAttribute("idx", i); const vv = ce("v"); vv.textContent = String(x); pt.append(vv); prev.after(pt); prev = pt; });
      };
      const ensure2 = (sr, name, before) => { let e = ck(sr, name); if (!e) { e = ce(name); const ref = before.map((b) => ck(sr, b)).find(Boolean); sr.insertBefore(e, ref || null); } return e; };
      sers.forEach((sr, j) => {
        const q = want[j], col = colName(j + 1), scatter = sr.parentElement.localName === "scatterChart" || sr.parentElement.localName === "bubbleChart";
        const tx = ensure2(sr, "tx", ["spPr", "invertIfNegative", "pictureOptions", "dPt", "dLbls", "trendline", "errBars", "cat", "val", "xVal", "yVal", "smooth", "extLst"]);
        setCache(tx, false, `${sheet}!$${col}$1`, [q.name]);
        const catEl = ck(sr, scatter ? "xVal" : "cat") || (cats.length ? ensure2(sr, scatter ? "xVal" : "cat", scatter ? ["yVal", "smooth", "extLst"] : ["val", "smooth", "extLst"]) : null);
        if (catEl) setCache(catEl, scatter, `${sheet}!$A$2:$A$${n + 1}`, (q.categories || cats).slice(0, n));
        const valEl = ensure2(sr, scatter ? "yVal" : "val", ["shape", "smooth", "bubbleSize", "bubble3D", "extLst"]);
        setCache(valEl, true, `${sheet}!$${col}$2:$${col}$${n + 1}`, (q.values || []).slice(0, n));
        for (const k of ["dPt"]) Array.from(sr.children).filter((c) => c.localName === k && num(ck(c, "idx"), "val", 0) >= n).forEach((c) => c.remove());
        const dl = ck(sr, "dLbls"); if (dl) Array.from(dl.children).filter((c) => c.localName === "dLbl" && num(ck(c, "idx"), "val", 0) >= n).forEach((c) => c.remove());
      });
      // 제목
      if (old && (ns.title || "") !== (old.title || "")) {
        const ch = ck(root, "chart"), t = ck(ch, "title");
        const ts = t ? Array.from(t.getElementsByTagNameNS(NS.a, "t")) : [];
        if (t && ts.length) { ts[0].textContent = ns.title || ""; ts.slice(1).forEach((x) => (x.textContent = "")); }
        else if (ns.title) {
          const nt = frag(doc, `<c:title xmlns:c="${C}"><c:tx><c:rich><a:bodyPr/><a:lstStyle/><a:p><a:r><a:rPr lang="ko-KR"/><a:t>${esc(ns.title)}</a:t></a:r></a:p></c:rich></c:tx><c:overlay val="0"/></c:title>`)[0];
          if (t) t.replaceWith(nt); else ch.prepend(nt);
          const atd = ck(ch, "autoTitleDeleted"); if (atd) atd.setAttribute("val", "0");
        }
        if (!ns.title) { const atd = ck(ch, "autoTitleDeleted"); if (t) t.remove(); if (atd) atd.setAttribute("val", "1"); }
      }
    }
    // 저장 때: 데이터를 고친 차트의 내장 엑셀(embeddings/*.xlsx)을 차트 캐시와 같게
    async function syncEmbeds() {
      for (const cp of embedDirty) {
        const cd = D(cp); if (!cd) continue;
        let pkg = null; for (const r of rels(cp).values()) if (!r.ext && /\/package$/.test(r.type) && /\.xlsx$/i.test(r.path)) pkg = r.path;
        if (!pkg || !zip.file(pkg)) continue;
        try {
          const spec = window.FxChart.parse(cd), table = window.FxChart.toTable(spec);
          let sheet = "Sheet1"; for (const f of cd.getElementsByTagNameNS(NS.c, "f")) { const m = /^'?(.*?)'?!/.exec(f.textContent); if (m) { sheet = m[1]; break; } }
          zip.file(pkg, await writeEmbedXlsx(await zip.file(pkg).async("uint8array"), sheet, table));
        } catch (e) { Fx.L("내장 엑셀 갱신 실패 " + e.message); }
      }
      embedDirty.clear();
    }
    async function writeEmbedXlsx(bytes, sheetName, table) {
      const z = await JSZip.loadAsync(bytes);
      const wb = parseXml(await z.file("xl/workbook.xml").async("string")), wr = parseXml(await z.file("xl/_rels/workbook.xml.rels").async("string"));
      const sh = kids(kid(wb.documentElement, "sheets"), "sheet"), pick = sh.find((q) => q.getAttribute("name") === sheetName) || sh[0];
      const rid = ratt(pick, "id"), rel = kids(wr.documentElement, "Relationship").find((r) => r.getAttribute("Id") === rid);
      const spath = resolve("xl/workbook.xml", rel.getAttribute("Target"));
      const sd = parseXml(await z.file(spath).async("string")), X = sd.documentElement.namespaceURI;
      const se = (n) => sd.createElementNS(X, n);
      const data = kids(sd.documentElement, "sheetData")[0];
      while (data.firstChild) data.firstChild.remove();
      const rowsN = table.length, colsN = Math.max(...table.map((r) => r.length));
      table.forEach((row, i) => {
        const tr = se("row"); tr.setAttribute("r", i + 1);
        row.forEach((v, j) => {
          if (v == null || v === "") return;
          const c = se("c"); c.setAttribute("r", colName(j) + (i + 1));
          if (i > 0 && j > 0 && !isNaN(+v)) { const vv = se("v"); vv.textContent = String(+v); c.append(vv); }
          else { c.setAttribute("t", "inlineStr"); const is = se("is"), t = se("t"); t.textContent = String(v); is.append(t); c.append(is); }
          tr.append(c);
        });
        data.append(tr);
      });
      const ref = `A1:${colName(colsN - 1)}${rowsN}`;
      const dim = kids(sd.documentElement, "dimension")[0]; if (dim) dim.setAttribute("ref", ref);
      z.file(spath, ser(sd));
      // 표(ListObject) 범위·열 이름
      const srels = spath.replace(/([^/]+)$/, "_rels/$1.rels");
      if (z.file(srels)) {
        const rd = parseXml(await z.file(srels).async("string"));
        for (const r of kids(rd.documentElement, "Relationship")) if (/\/table$/.test(r.getAttribute("Type"))) {
          const tp = resolve(spath, r.getAttribute("Target")); if (!z.file(tp)) continue;
          const td = parseXml(await z.file(tp).async("string")), T = td.documentElement;
          T.setAttribute("ref", ref); const af = kids(T, "autoFilter")[0]; if (af) af.setAttribute("ref", ref);
          const tc = kids(T, "tableColumns")[0];
          if (tc) { while (tc.firstChild) tc.firstChild.remove(); tc.setAttribute("count", colsN); for (let j = 0; j < colsN; j++) { const e = td.createElementNS(T.namespaceURI, "tableColumn"); e.setAttribute("id", j + 1); e.setAttribute("name", String(table[0][j] || (j ? "계열" + j : " ")) ); tc.append(e); } }
          z.file(tp, ser(td));
        }
      }
      return await z.generateAsync({ type: "uint8array", compression: "DEFLATE" });
    }

    // ---------- 넣기 ----------
    const SHAPES = window.FxShape.MENU;
    const STYLE = (lnIdx, fillIdx, font) => `<p:style><a:lnRef idx="${lnIdx}"><a:schemeClr val="accent1">${lnIdx === 2 ? '<a:shade val="50000"/>' : ""}</a:schemeClr></a:lnRef><a:fillRef idx="${fillIdx}"><a:schemeClr val="accent1"/></a:fillRef><a:effectRef idx="0"><a:schemeClr val="accent1"/></a:effectRef><a:fontRef idx="minor"><a:schemeClr val="${font}"/></a:fontRef></p:style>`;
    function center(w, h) { return { x: Math.round((SW - w) / 2), y: Math.round((SH - h) / 2) }; }
    const XF = (x, y, w, h, tag = "a:xfrm") => `<${tag}><a:off x="${Math.round(x)}" y="${Math.round(y)}"/><a:ext cx="${Math.round(w)}" cy="${Math.round(h)}"/></${tag}>`;
    function insertXml(xmlFn, after, extraParts) {
      if (!curPath()) return;
      const p = curPath(), doc = D(p);
      change(slideParts(p).concat(extraParts || []), () => { const id = maxId(doc) + 1; const nodes = frag(doc, xmlFn(id, p)); addShape(doc, nodes); sel = nodes; });
      if (after) after(sel[0]);
    }
    function insertShape(prst) {
      const name = (SHAPES.find((s) => s[0] === prst) || [0, "도형"])[1];
      if (prst === "line" || prst === "arrowLine") {
        const w = SW * 0.25, c = center(w, 0);
        return insertXml((id) => `<p:cxnSp><p:nvCxnSpPr><p:cNvPr id="${id}" name="${esc(name)} ${id}"/><p:cNvCxnSpPr/><p:nvPr/></p:nvCxnSpPr><p:spPr>${XF(c.x, c.y, w, 0)}<a:prstGeom prst="line"><a:avLst/></a:prstGeom>${prst === "arrowLine" ? '<a:ln w="19050"><a:tailEnd type="triangle"/></a:ln>' : '<a:ln w="19050"/>'}</p:spPr>${STYLE(1, 0, "tx1")}</p:cxnSp>`);
      }
      const s = Math.round(Math.min(SW, SH) * 0.25), w = /Arrow$|chevron|homePlate/.test(prst) ? s * 1.6 : s, c = center(w, s);
      insertXml((id) => `<p:sp><p:nvSpPr><p:cNvPr id="${id}" name="${esc(name)} ${id}"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr><p:spPr>${XF(c.x, c.y, w, s)}<a:prstGeom prst="${prst}"><a:avLst/></a:prstGeom></p:spPr>${STYLE(2, 1, "lt1")}<p:txBody><a:bodyPr rtlCol="0" anchor="ctr"/><a:lstStyle/><a:p><a:pPr algn="ctr"/><a:endParaRPr lang="ko-KR" altLang="en-US"/></a:p></p:txBody></p:sp>`);
    }
    function insertTextBox() {
      const w = SW * 0.4, h = 369332, c = center(w, h);
      insertXml((id) => `<p:sp><p:nvSpPr><p:cNvPr id="${id}" name="TextBox ${id}"/><p:cNvSpPr txBox="1"/><p:nvPr/></p:nvSpPr><p:spPr>${XF(c.x, c.y, w, h)}<a:prstGeom prst="rect"><a:avLst/></a:prstGeom><a:noFill/></p:spPr><p:txBody><a:bodyPr wrap="square" rtlCol="0"><a:spAutoFit/></a:bodyPr><a:lstStyle/><a:p><a:endParaRPr lang="ko-KR" altLang="en-US" dirty="0"/></a:p></p:txBody></p:sp>`, (n) => { const d = divOf(n); if (d && d.__text) startEdit(d.__text, d, null); });
    }
    async function insertImage(file) {
      if (VO) return;
      const f = file || (await Fx.pickFile("image/*")); if (!f) return;
      let ext = (f.name.split(".").pop() || "").toLowerCase(); if (ext === "jpeg") ext = "jpg";
      if (ext === "tiff") ext = "tif";
      if ((!MIME[ext] && !CONV[ext]) || ext === "ico") { const m = /image\/(\w+)/.exec(f.type || ""); ext = m ? (m[1] === "jpeg" ? "jpg" : m[1]) : "png"; }
      if (!MIME[ext] && !CONV[ext]) return Fx.status("이 그림 형식은 넣을 수 없습니다");
      const mp = nextName("ppt/media/image", "." + ext);
      zip.file(mp, f.bytes);
      let iw = 400, ih = 300;
      try { if (CONV[ext]) { const u = await mediaUrl(mp); const im = new Image(); im.src = u; await im.decode(); iw = im.naturalWidth || 400; ih = im.naturalHeight || 300; } else { const bmp = await createImageBitmap(new Blob([f.bytes], { type: MIME[ext] })); iw = bmp.width; ih = bmp.height; bmp.close && bmp.close(); } } catch {}
      let w = iw / K * 0.75, h = ih / K * 0.75; const s = Math.min(1, (SW * 0.6) / w, (SH * 0.6) / h); w *= s; h *= s;
      const c = center(w, h);
      insertXml((id, p) => { ensureDefault(ext, ext === "jpg" ? "image/jpeg" : MIME[ext] || CONV[ext]); const rid = addRel(p, RT("image"), mp); return `<p:pic><p:nvPicPr><p:cNvPr id="${id}" name="그림 ${id}" descr="${esc(f.name)}"/><p:cNvPicPr><a:picLocks noChangeAspect="1"/></p:cNvPicPr><p:nvPr/></p:nvPicPr><p:blipFill><a:blip r:embed="${rid}"/><a:stretch><a:fillRect/></a:stretch></p:blipFill><p:spPr>${XF(c.x, c.y, w, h)}<a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr></p:pic>`; });
    }
    function ensureTableStyle() {
      let tp = relOf(PRES, "tableStyles");
      if (!tp) { tp = "ppt/tableStyles.xml"; if (!exists(tp)) setDoc(tp, parseXml(`<?xml version="1.0" encoding="UTF-8" standalone="yes"?><a:tblStyleLst xmlns:a="${NS.a}" def="${MED2}"/>`)); addRel(PRES, RT("tableStyles"), tp); addOverride(tp, CT.tableStyles); }
      const d = D(tp); if (kids(d.documentElement, "tblStyle").some((s) => s.getAttribute("styleId") === MED2)) return tp;
      const ln = (w) => `<a:ln w="${w}" cmpd="sng"><a:solidFill><a:schemeClr val="lt1"/></a:solidFill></a:ln>`;
      const tx = (b) => `<a:tcTxStyle${b ? ' b="on"' : ""}><a:fontRef idx="minor"><a:prstClr val="black"/></a:fontRef><a:schemeClr val="${b ? "lt1" : "dk1"}"/></a:tcTxStyle>`;
      const fill = (t) => `<a:fill><a:solidFill><a:schemeClr val="accent1">${t ? `<a:tint val="${t}"/>` : ""}</a:schemeClr></a:solidFill></a:fill>`;
      const xml = `<a:tblStyle styleId="${MED2}" styleName="Medium Style 2 - Accent 1"><a:wholeTbl>${tx(false)}<a:tcStyle><a:tcBdr><a:left>${ln(12700)}</a:left><a:right>${ln(12700)}</a:right><a:top>${ln(12700)}</a:top><a:bottom>${ln(12700)}</a:bottom><a:insideH>${ln(12700)}</a:insideH><a:insideV>${ln(12700)}</a:insideV></a:tcBdr>${fill(20000)}</a:tcStyle></a:wholeTbl><a:band1H><a:tcStyle><a:tcBdr/>${fill(40000)}</a:tcStyle></a:band1H><a:band2H><a:tcStyle><a:tcBdr/></a:tcStyle></a:band2H><a:band1V><a:tcStyle><a:tcBdr/>${fill(40000)}</a:tcStyle></a:band1V><a:band2V><a:tcStyle><a:tcBdr/></a:tcStyle></a:band2V><a:lastCol>${tx(true)}<a:tcStyle><a:tcBdr/>${fill(0)}</a:tcStyle></a:lastCol><a:firstCol>${tx(true)}<a:tcStyle><a:tcBdr/>${fill(0)}</a:tcStyle></a:firstCol><a:lastRow>${tx(true)}<a:tcStyle><a:tcBdr><a:top>${ln(38100)}</a:top></a:tcBdr>${fill(0)}</a:tcStyle></a:lastRow><a:firstRow>${tx(true)}<a:tcStyle><a:tcBdr><a:bottom>${ln(38100)}</a:bottom></a:tcBdr>${fill(0)}</a:tcStyle></a:firstRow></a:tblStyle>`;
      const d2 = parseXml(`<x xmlns:a="${NS.a}">${xml}</x>`);
      d.documentElement.append(d.importNode(d2.documentElement.firstElementChild, true)); touch(tp);
      return tp;
    }
    function insertTable(rows, cols) {
      const w = Math.round(SW * 0.7), rh = 370840, cw = Math.floor(w / cols), c = center(cw * cols, rh * rows);
      const tp = relOf(PRES, "tableStyles") || "ppt/tableStyles.xml";
      insertXml((id) => {
        ensureTableStyle();
        const cell = `<a:tc><a:txBody><a:bodyPr/><a:lstStyle/><a:p><a:endParaRPr lang="ko-KR" altLang="en-US"/></a:p></a:txBody><a:tcPr/></a:tc>`;
        return `<p:graphicFrame><p:nvGraphicFramePr><p:cNvPr id="${id}" name="표 ${id}"/><p:cNvGraphicFramePr><a:graphicFrameLocks noGrp="1"/></p:cNvGraphicFramePr><p:nvPr/></p:nvGraphicFramePr>${XF(c.x, c.y, cw * cols, rh * rows, "p:xfrm")}<a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/table"><a:tbl><a:tblPr firstRow="1" bandRow="1"><a:tableStyleId>${MED2}</a:tableStyleId></a:tblPr><a:tblGrid>${`<a:gridCol w="${cw}"/>`.repeat(cols)}</a:tblGrid>${`<a:tr h="${rh}">${cell.repeat(cols)}</a:tr>`.repeat(rows)}</a:tbl></a:graphicData></a:graphic></p:graphicFrame>`;
      }, null, [PRES, relsPath(PRES), tp]);
    }

    // ---------- 슬라이드 다루기 ----------
    const LAYOUT_KO = { title: "제목 슬라이드", obj: "제목 및 내용", secHead: "구역 머리글", twoObj: "콘텐츠 2개", twoTxTwoObj: "비교", titleOnly: "제목만", blank: "빈 화면", objTx: "캡션 있는 콘텐츠", picTx: "캡션 있는 그림", vertTx: "제목 및 세로 텍스트", vertTitleAndTx: "세로 제목 및 텍스트", tx: "제목 및 텍스트", cust: "사용자 지정" };
    function layouts() {
      const ms = kids(kid(presRoot(), "sldMasterIdLst"), "sldMasterId").map((m) => rels(PRES).get(ratt(m, "id"))).filter(Boolean).map((r) => r.path);
      const out = [];
      for (const m of ms) { if (!D(m)) continue; for (const l of kids(kid(D(m).documentElement, "sldLayoutIdLst"), "sldLayoutId")) { const r = rels(m).get(ratt(l, "id")); if (r && D(r.path)) { const root = D(r.path).documentElement; const ty = attr(root, "type", "cust"); out.push({ path: r.path, name: attr(kid(root, "cSld"), "name", "") || LAYOUT_KO[ty] || ty, type: ty }); } } }
      return out;
    }
    function presParts() { return [PRES, relsPath(PRES), CTP]; }
    function sectionLst() { const ext = kid(presRoot(), "extLst"); if (!ext) return null; return Array.from(ext.getElementsByTagName("*")).find((e) => e.localName === "sectionLst") || null; }
    function sectionAdd(newId, afterId) {
      const sl = sectionLst(); if (!sl) return;
      for (const sec of kids(sl, "section")) { const lst = kid(sec, "sldIdLst"); const ref = kids(lst, "sldId").find((e) => e.getAttribute("id") === afterId); if (ref || (!afterId && sec === kids(sl, "section")[0])) { const e = sl.ownerDocument.createElementNS(lst.namespaceURI, lst.prefix ? lst.prefix + ":sldId" : "sldId"); e.setAttribute("id", newId); if (ref) ref.after(e); else lst.insertBefore(e, lst.firstChild); return; } }
      const last = kids(sl, "section").pop(); if (last) { const lst = kid(last, "sldIdLst"); const e = sl.ownerDocument.createElementNS(lst.namespaceURI, lst.prefix ? lst.prefix + ":sldId" : "sldId"); e.setAttribute("id", newId); lst.append(e); }
    }
    function sectionDel(id) { const sl = sectionLst(); if (!sl) return; for (const e of Array.from(sl.getElementsByTagName("*"))) if (e.localName === "sldId" && e.getAttribute("id") === id) e.remove(); }
    function sectionSync() {   // 순서를 바꾼 뒤 구역 목록을 전체 순서에 맞춘다
      const sl = sectionLst(); if (!sl) return;
      const order = kids(kid(presRoot(), "sldIdLst"), "sldId").map((s) => s.getAttribute("id"));
      const secOf = {}; kids(sl, "section").forEach((s, i) => kids(kid(s, "sldIdLst"), "sldId").forEach((e) => (secOf[e.getAttribute("id")] = i)));
      let curSec = 0; const assign = order.map((id) => { if (secOf[id] != null && secOf[id] >= curSec) curSec = secOf[id]; return curSec; });
      kids(sl, "section").forEach((s, i) => { const lst = kid(s, "sldIdLst"); const proto = kids(lst, "sldId")[0]; kids(lst, "sldId").forEach((e) => e.remove()); order.forEach((id, k) => { if (assign[k] === i) { const e = s.ownerDocument.createElementNS(lst.namespaceURI, (lst.prefix ? lst.prefix + ":" : "") + "sldId"); e.setAttribute("id", id); lst.append(e); } }); void proto; });
    }
    function addSlidePart(xml, relsXml, pos) {
      const np = nextName("ppt/slides/slide", ".xml");
      setDoc(np, parseXml(xml)); setDoc(relsPath(np), parseXml(relsXml));
      addOverride(np, CT.slide);
      const rid = addRel(PRES, RT("slide"), np);
      const lst = kid(presRoot(), "sldIdLst") || place(presRoot(), mk(D(PRES), "p:sldIdLst"), ["sldMasterIdLst", "notesMasterIdLst", "handoutMasterIdLst", "sldIdLst", "sldSz", "notesSz"]);
      let mx = 255; for (const s of kids(lst, "sldId")) mx = Math.max(mx, num(s, "id", 0));
      const e = mk(D(PRES), "p:sldId", { id: mx + 1, "r:id": rid });
      const ref = kids(lst, "sldId")[pos]; lst.insertBefore(e, ref || null);
      sectionAdd(String(mx + 1), pos > 0 ? kids(lst, "sldId")[pos - 1].getAttribute("id") : null);
      touch(PRES);
      return np;
    }
    function newSlide(layoutPath) {
      if (VO) return;
      if (masterMode) return addLayout();
      if (editing) endEdit();
      const lays = layouts(); if (!lays.length) return Fx.status("레이아웃이 없어 슬라이드를 만들 수 없습니다");
      let lp = layoutPath;
      if (!lp) { const cl2 = curPath() && relOf(curPath(), "slideLayout"); const t = cl2 && attr(D(cl2).documentElement, "type", ""); lp = (t === "title" && (lays.find((l) => l.type === "obj") || {}).path) || cl2 || lays[0].path; }
      const ltree = path(D(lp).documentElement, "cSld/spTree");
      let id = 1, sps = "";
      for (const n of kids(ltree)) {
        const ph = phOf(n); if (!ph || ["dt", "ftr", "sldNum", "hdr"].includes(ph.type)) continue;
        const pe = ph.el, at = [];
        for (const a of ["type", "orient", "sz", "idx"]) if (pe.hasAttribute(a)) at.push(`${a}="${esc(pe.getAttribute(a))}"`);
        const nm = attr(path(nvOf(n), "cNvPr"), "name", "개체 틀");
        sps += `<p:sp><p:nvSpPr><p:cNvPr id="${++id}" name="${esc(nm)}"/><p:cNvSpPr><a:spLocks noGrp="1"/></p:cNvSpPr><p:nvPr><p:ph ${at.join(" ")}/></p:nvPr></p:nvSpPr><p:spPr/><p:txBody><a:bodyPr/><a:lstStyle/><a:p><a:endParaRPr lang="ko-KR" altLang="en-US" dirty="0"/></a:p></p:txBody></p:sp>`;
      }
      const xml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><p:sld ${NSDECL}><p:cSld><p:spTree><p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/><a:chOff x="0" y="0"/><a:chExt cx="0" cy="0"/></a:xfrm></p:grpSpPr>${sps}</p:spTree></p:cSld><p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr></p:sld>`;
      const pos = SL.length ? cur + 1 : 0;
      const before = snap(presParts().concat(SL.length ? [] : []));
      let np = null;
      const probe = nextName("ppt/slides/slide", ".xml");
      const before2 = before.concat(snap([probe, relsPath(probe)]));
      np = addSlidePart(xml, `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="${NS.pr}"><Relationship Id="rId1" Type="${RT("slideLayout")}" Target="${relTarget(probe, lp)}"/></Relationships>`, pos);
      void np; cur = pos; sel = [];
      record(before2); refresh(true);
    }
    function dupSlide(i) {
      if (masterMode) return dupLayout(i);
      if (editing) endEdit();
      const s = SL[i]; if (!s) return;
      const probe = nextName("ppt/slides/slide", ".xml");
      const before = snap(presParts().concat([probe, relsPath(probe)]));
      const rd = parseXml(partStr(relsPath(s.path)) || `<Relationships xmlns="${NS.pr}"/>`);
      for (const r of kids(rd.documentElement, "Relationship")) {
        const ty = r.getAttribute("Type") || "";
        if (/\/(notesSlide|comments)$/.test(ty)) r.remove();
        else if (CLONE_T.test(ty) && r.getAttribute("TargetMode") !== "External") { const tp = resolve(s.path, r.getAttribute("Target")); const np = clonePart(tp); r.setAttribute("Target", relTarget(probe, np)); }
      }
      addSlidePart(partStr(s.path), ser(rd), i + 1);
      cur = i + 1; sel = [];
      record(before); refresh(true);
    }
    function delSlide(i) {
      if (masterMode) return delLayout(i);
      if (editing) endEdit();
      const s = SL[i]; if (!s) return;
      const notes = relOf(s.path, "notesSlide");
      const ps = presParts().concat([s.path, relsPath(s.path)], notes ? [notes, relsPath(notes)] : []);
      const before = snap(ps);
      s.el.remove(); delRel(PRES, s.rid); sectionDel(s.id);
      for (const e of Array.from(presRoot().getElementsByTagName("*"))) if (e.localName === "sld" && ratt(e, "id") === s.rid) e.remove();   // 쇼 재구성 목록
      touch(PRES);
      delPart(s.path); delPart(relsPath(s.path)); delOverride(s.path);
      if (notes) { delPart(notes); delPart(relsPath(notes)); delOverride(notes); }
      if (cur >= i && cur > 0) cur--; sel = [];
      record(before); refresh(true);
    }
    function moveSlide(from, to) {
      if (masterBlock("슬라이드 이동을")) return;
      if (from === to || from < 0) return;
      const before = snap(presParts());
      const lst = kid(presRoot(), "sldIdLst"), items = kids(lst, "sldId"), e = items[from];
      const rest = items.filter((q) => q !== e);
      lst.insertBefore(e, rest[to] || null);
      // 옮긴 슬라이드는 놓인 자리 앞 슬라이드(맨 앞이면 뒤 슬라이드)의 구역으로 들어간다
      { const sl = sectionLst(); if (sl) { const all2 = kids(lst, "sldId"), k = all2.indexOf(e), nb = all2[k - 1] || all2[k + 1]; const find = (id) => Array.from(sl.getElementsByTagName("*")).find((q) => q.localName === "sldId" && q.getAttribute("id") === id); const me = find(e.getAttribute("id")), ref = nb && find(nb.getAttribute("id")); if (me && ref) { if (all2[k - 1]) ref.after(me); else ref.before(me); } } }
      sectionSync(); touch(PRES);
      cur = to; record(before); refresh(true);
    }
    // 축소판 끌기 · 우클릭
    let dragFrom = -1;
    side.addEventListener("click", (e) => { const t = e.target.closest(".px-thumb"); focusArea = "panel"; if (t) go(+t.dataset.i); });
    side.addEventListener("dragstart", (e) => { if (VO) { e.preventDefault(); return; } const t = e.target.closest(".px-thumb"); if (!t) return; dragFrom = +t.dataset.i; e.dataTransfer.effectAllowed = "move"; e.dataTransfer.setData("text/plain", String(dragFrom)); });
    side.addEventListener("dragover", (e) => {
      if (dragFrom < 0) return; e.preventDefault();
      side.querySelectorAll(".px-drop-b,.px-drop-a").forEach((q) => q.classList.remove("px-drop-b", "px-drop-a"));
      const t = e.target.closest(".px-thumb"); if (!t) return; const r = t.getBoundingClientRect(); t.classList.add(e.clientY < r.top + r.height / 2 ? "px-drop-b" : "px-drop-a");
    });
    side.addEventListener("drop", (e) => {
      e.preventDefault(); if (VO) return; const t = e.target.closest(".px-thumb"); side.querySelectorAll(".px-drop-b,.px-drop-a").forEach((q) => q.classList.remove("px-drop-b", "px-drop-a"));
      if (!t || dragFrom < 0) return; const r = t.getBoundingClientRect(); let to = +t.dataset.i + (e.clientY < r.top + r.height / 2 ? 0 : 1); if (to > dragFrom) to--; const f = dragFrom; dragFrom = -1; moveSlide(f, to);
    });
    side.addEventListener("dragend", () => { dragFrom = -1; });
    side.addEventListener("contextmenu", (e) => {
      e.preventDefault(); const t = e.target.closest(".px-thumb"); focusArea = "panel";
      if (t && +t.dataset.i !== cur) go(+t.dataset.i);
      if (VO) return voMenu(e);
      if (masterMode) return menu({ x: e.clientX, y: e.clientY }, masterMenuItems());
      menu({ x: e.clientX, y: e.clientY }, [["새 슬라이드", () => newSlide(), "Ctrl+M"], t && ["슬라이드 복제", () => dupSlide(cur)], t && ["슬라이드 삭제", () => delSlide(cur), "Delete"], t && [attr(D(SL[cur].path).documentElement, "show", "1") === "0" ? "슬라이드 숨기기 해제" : "슬라이드 숨기기", () => toggleHide(cur)], "-", t && cur > 0 && ["위로 옮기기", () => moveSlide(cur, cur - 1)], t && cur < SL.length - 1 && ["아래로 옮기기", () => moveSlide(cur, cur + 1)]]);
    });

    // ---------- 메뉴 ----------
    let menuEl = null;
    function closeMenu() { if (menuEl) { menuEl.remove(); menuEl = null; } }
    function menu(at, items, extra) {
      closeMenu();
      const m = Fx.el("div", "fx-menu px-menu");
      for (const it of items) {
        if (!it) continue;
        if (it === "-") { if (m.lastChild && !m.lastChild.classList.contains("fx-hr")) m.append(Fx.el("div", "fx-hr")); continue; }
        if (it instanceof Node) { m.append(it); continue; }
        const e = Fx.el("div", "fx-item"); e.append(Fx.el("span", null, it[0])); if (it[2]) e.append(Fx.el("span", "fx-key", it[2]));
        e.onclick = () => { closeMenu(); it[1](); }; m.append(e);
      }
      if (m.lastChild && m.lastChild.classList && m.lastChild.classList.contains("fx-hr")) m.lastChild.remove();
      if (extra) extra(m);
      document.body.append(m); menuEl = m;
      let x, y; if (at instanceof Element) { const r = at.getBoundingClientRect(); x = r.left; y = r.bottom + 2; } else { x = at.x; y = at.y; }
      const mr = m.getBoundingClientRect(); m.style.left = Math.max(0, Math.min(x, innerWidth - mr.width - 4)) + "px"; m.style.top = Math.max(0, Math.min(y, innerHeight - mr.height - 4)) + "px";
      return m;
    }
    const onDocDown = (e) => { if (menuEl && !menuEl.contains(e.target) && !e.target.closest(".px-menubtn")) closeMenu(); };
    document.addEventListener("pointerdown", onDocDown, true);

    // ---------- 도구 줄 ----------
    const bar = Fx.bar;
    const group = () => { const g = Fx.el("div", "fx-group"); bar.append(g); return g; };
    const btn = (g, label, fn, title, cls) => { const b = Fx.el("button", "fx-btn" + (cls ? " " + cls : ""), label); if (title) b.title = title; b.onmousedown = (e) => e.preventDefault(); b.onclick = fn; g.append(b); return b; };
    const ICON = {
      undo: '<svg width="16" height="16" viewBox="0 0 16 16"><path d="M6 3L2 7l4 4M2 7h8a4 4 0 010 8H8" fill="none" stroke="currentColor" stroke-width="1.5"/></svg>',
      redo: '<svg width="16" height="16" viewBox="0 0 16 16"><path d="M10 3l4 4-4 4M14 7H6a4 4 0 000 8h2" fill="none" stroke="currentColor" stroke-width="1.5"/></svg>',
      l: '<svg width="16" height="16" viewBox="0 0 16 16"><path d="M2 3h12M2 6.5h8M2 10h12M2 13.5h8" stroke="currentColor" stroke-width="1.4"/></svg>',
      ctr: '<svg width="16" height="16" viewBox="0 0 16 16"><path d="M2 3h12M4 6.5h8M2 10h12M4 13.5h8" stroke="currentColor" stroke-width="1.4"/></svg>',
      r: '<svg width="16" height="16" viewBox="0 0 16 16"><path d="M2 3h12M6 6.5h8M2 10h12M6 13.5h8" stroke="currentColor" stroke-width="1.4"/></svg>',
      just: '<svg width="16" height="16" viewBox="0 0 16 16"><path d="M2 3h12M2 6.5h12M2 10h12M2 13.5h12" stroke="currentColor" stroke-width="1.4"/></svg>',
      bu: '<svg width="16" height="16" viewBox="0 0 16 16"><circle cx="3" cy="4" r="1.5" fill="currentColor"/><circle cx="3" cy="12" r="1.5" fill="currentColor"/><path d="M6.5 4h8M6.5 12h8" stroke="currentColor" stroke-width="1.4"/></svg>',
      num: '<svg width="16" height="16" viewBox="0 0 16 16"><text x="0.5" y="6.5" font-size="6" fill="currentColor">1.</text><text x="0.5" y="14.5" font-size="6" fill="currentColor">2.</text><path d="M6.5 4h8M6.5 12h8" stroke="currentColor" stroke-width="1.4"/></svg>',
    };
    const iconBtn = (g, ic, fn, title) => { const b = btn(g, "", fn, title); b.innerHTML = ICON[ic]; return b; };
    const g1 = group();
    const bUndo = iconBtn(g1, "undo", undo, "실행 취소 (Ctrl+Z)"), bRedo = iconBtn(g1, "redo", redo, "다시 실행 (Ctrl+Y)");
    const g2 = group();
    const bNew = btn(g2, "새 슬라이드 ▾", () => menu(bNew, layouts().map((l) => [l.name, () => newSlide(l.path)])), "새 슬라이드 (Ctrl+M) — 레이아웃 고르기", "px-menubtn");
    btn(g2, "텍스트 상자", insertTextBox, "텍스트 상자 넣기");
    const bShape = btn(g2, "도형 ▾", () => menu(bShape, [window.FxShape.grid((k) => { closeMenu(); insertShape(k); })]), "도형 넣기", "px-menubtn");
    btn(g2, "그림", () => insertImage(), "그림 넣기");
    btn(g2, "미디어", () => insertMedia(), "소리·동영상 넣기 (mp3 · wav · m4a · mp4 · webm …)");
    btn(g2, "차트", () => insertChart(), "차트 넣기");
    const bTable = btn(g2, "표 ▾", () => {
      const grid = Fx.el("div", "px-tgrid"), lab = Fx.el("div", "px-tlab", "표 넣기");
      for (let r = 1; r <= 8; r++) for (let c = 1; c <= 10; c++) { const cell = Fx.el("span"); cell.dataset.r = r; cell.dataset.c = c; grid.append(cell); }
      grid.onmouseover = (e) => { const t = e.target.dataset; if (!t.r) return; lab.textContent = `${t.r} × ${t.c} 표`; grid.querySelectorAll("span").forEach((s) => s.classList.toggle("on", +s.dataset.r <= +t.r && +s.dataset.c <= +t.c)); };
      grid.onclick = (e) => { const t = e.target.dataset; if (!t.r) return; closeMenu(); insertTable(+t.r, +t.c); };
      menu(bTable, [lab, grid]);
    }, "표 넣기", "px-menubtn");
    const g3 = group();
    // 색 판: 테마 색 6줄(밝게·어둡게 포함)을 앞에 두고 나머지는 공용 견본
    function colorMenu(anchor, noneLabel, pick) {
      const x = slideEl && slideEl.__x;
      const theme10 = x ? ["lt1", "dk1", "lt2", "dk2", "accent1", "accent2", "accent3", "accent4", "accent5", "accent6"].map((k) => x.T.scheme[k]) : [];
      const lead = [...theme10];
      if (theme10.length) {
        for (const t of [0.8, 0.6, 0.4]) lead.push(...theme10.map((h) => { const c = hex2rgb(h); return toHex({ r: c.r + (255 - c.r) * t, g: c.g + (255 - c.g) * t, b: c.b + (255 - c.b) * t }); }));
        lead.push(...theme10.map((h) => { const c = hex2rgb(h); return toHex({ r: c.r * 0.5, g: c.g * 0.5, b: c.b * 0.5 }); }));
      }
      menu(anchor, [window.FxShape.swatches((h) => { closeMenu(); pick(h ? h.slice(1).toUpperCase() : null); }, { none: noneLabel, lead })]);
    }
    const swatchBtn = (g, label, title, fn) => { const b = btn(g, "", fn, title, "px-menubtn px-colbtn"); b.innerHTML = `<span>${label}</span><i class="px-bar"></i>`; return b; };
    const bFill = swatchBtn(g3, "채우기", "도형 채우기 색", () => colorMenu(bFill, "채우기 없음", (h) => shapeCmd("fill", h)));
    const bLine = swatchBtn(g3, "윤곽선", "도형 윤곽선 색", () => colorMenu(bLine, "윤곽선 없음", (h) => shapeCmd("line", h)));
    const bLw = btn(g3, "두께 ▾", () => menu(bLw, [Fx.el("div", "fx-sub", "굵기"), window.FxShape.widthList((w) => { closeMenu(); shapeCmd("lw", w); }), Fx.el("div", "fx-sub", "종류"), window.FxShape.dashList((d) => { closeMenu(); shapeCmd("dash", d); })]), "윤곽선 두께 · 대시", "px-menubtn");
    const bAlpha = btn(g3, "투명도 ▾", () => menu(bAlpha, [0, 25, 50, 75, 90].map((v) => [`${v}%`, () => setAlpha(v)])), "채우기 투명도", "px-menubtn");
    const g4 = group();
    const FONTS = ["맑은 고딕", "Noto Sans KR", "나눔고딕", "굴림", "돋움", "바탕", "궁서", "Arial", "Calibri", "Segoe UI", "Times New Roman", "Georgia"];
    const fontSel = Fx.el("select", "fx-select px-font"); fontSel.title = "글꼴";
    fontSel.append(Fx.el("option", null, "글꼴")); FONTS.forEach((f) => { const o = Fx.el("option", null, f); o.value = f; fontSel.append(o); });
    fontSel.onchange = () => { if (fontSel.value && fontSel.value !== "글꼴") textCmd("font", fontSel.value); refocusEdit(); };
    fontSel.onmousedown = () => { saveRange(); };
    g4.append(fontSel);
    btn(g4, "가-", () => textCmd("sz", -1), "글꼴 크기 작게", "px-small");
    const sizeIn = Fx.el("input", "fx-input px-size"); sizeIn.title = "글꼴 크기(pt)";
    sizeIn.onmousedown = () => saveRange();
    sizeIn.onkeydown = (e) => { if (e.key === "Enter") { e.preventDefault(); const v = parseFloat(sizeIn.value); if (v > 0) { refocusEdit(); textCmd("sz", Math.round(v * 100)); } } };
    g4.append(sizeIn);
    btn(g4, "가+", () => textCmd("sz", 1), "글꼴 크기 크게", "px-big");
    const bB = btn(g4, "가", () => textCmd("b"), "굵게 (Ctrl+B)", "px-b"), bI = btn(g4, "가", () => textCmd("i"), "기울임꼴 (Ctrl+I)", "px-i"), bU = btn(g4, "가", () => textCmd("u"), "밑줄 (Ctrl+U)", "px-u"), bS = btn(g4, "가", () => textCmd("strike"), "취소선", "px-s");
    const bColor = swatchBtn(g4, "가", "글꼴 색", () => { saveRange(); colorMenu(bColor, null, (h) => { refocusEdit(); textCmd("color", h); }); });
    const bHl = swatchBtn(g4, "강조", "텍스트 강조 색", () => { saveRange(); colorMenu(bHl, "강조 없음", (h) => { refocusEdit(); textCmd("hl", h); }); });
    const g5 = group();
    const bL = iconBtn(g5, "l", () => textCmd("algn", "l"), "왼쪽 맞춤 (Ctrl+L)"), bC = iconBtn(g5, "ctr", () => textCmd("algn", "ctr"), "가운데 맞춤 (Ctrl+E)"), bR = iconBtn(g5, "r", () => textCmd("algn", "r"), "오른쪽 맞춤 (Ctrl+R)"), bJ = iconBtn(g5, "just", () => textCmd("algn", "just"), "양쪽 맞춤 (Ctrl+J)");
    iconBtn(g5, "bu", () => bullets("char"), "글머리 기호");
    iconBtn(g5, "num", () => bullets("num"), "번호 매기기");
    const bLs = btn(g5, "줄 간격 ▾", () => { saveRange(); menu(bLs, [1, 1.15, 1.5, 2, 2.5, 3].map((v) => [v.toFixed(v % 1 ? 2 : 1).replace(/0$/, ""), () => { refocusEdit(); lineSpacing(v); }])); }, "줄 간격", "px-menubtn");
    const bAnc = btn(g5, "세로 맞춤 ▾", () => menu(bAnc, [["위쪽", () => { if (editing) endEdit(); textCmd("anchor", "t"); }], ["중간", () => { if (editing) endEdit(); textCmd("anchor", "ctr"); }], ["아래쪽", () => { if (editing) endEdit(); textCmd("anchor", "b"); }]]), "텍스트 세로 맞춤", "px-menubtn");
    const g6 = group();
    const bOrd = btn(g6, "정렬 ▾", () => menu(bOrd, [["맨 앞으로 가져오기", () => zorder("front")], ["앞으로 가져오기", () => zorder("fwd")], ["뒤로 보내기", () => zorder("back1")], ["맨 뒤로 보내기", () => zorder("back")], "-",
      ["왼쪽 맞춤", () => alignCmd("l")], ["가운데 맞춤", () => alignCmd("c")], ["오른쪽 맞춤", () => alignCmd("r")], ["위쪽 맞춤", () => alignCmd("t")], ["중간 맞춤", () => alignCmd("m")], ["아래쪽 맞춤", () => alignCmd("b")], "-",
      ["가로 간격 동일하게", () => alignCmd("distH")], ["세로 간격 동일하게", () => alignCmd("distV")], "-", ["그룹", groupSel, "Ctrl+G"], ["그룹 해제", ungroupSel, "Ctrl+Shift+G"]]), "순서 · 맞춤 · 그룹", "px-menubtn");
    const bRot = btn(g6, "회전 ▾", () => menu(bRot, [["오른쪽으로 90° 회전", () => rotate90(90)], ["왼쪽으로 90° 회전", () => rotate90(-90)], ["상하 대칭", () => flip("V")], ["좌우 대칭", () => flip("H")]]), "회전 · 대칭", "px-menubtn");
    btn(g6, "삭제", () => delSel(), "고른 도형 삭제 (Delete)");
    const g7 = group();
    btn(g7, "슬라이드 쇼", () => slideShow(0), "처음부터 슬라이드 쇼 (F5, 현재부터 Shift+F5)");
    btn(g7, "발표자 보기", () => slideShow(cur, { presenter: true }), "발표자 보기로 쇼 (Alt+F5) — 다음 슬라이드 · 노트 · 시간");
    if (typeof Fx.exportPdf === "function") {
      const bPdf = btn(g7, "PDF·인쇄 ▾", () => menu(bPdf, [["슬라이드 전체 (PDF)", () => exportPdf("slides")], ["현재 슬라이드만", () => exportPdf("slides", 0, "cur")], "-",
        Fx.el("div", "fx-sub", "유인물 (A4)"), ...[1, 2, 3, 4, 6, 9].map((k) => [`한 쪽에 ${k}장${k === 3 ? " (메모 줄)" : ""}`, () => exportPdf("handout", k)]), "-", ["노트 페이지", () => exportPdf("notes")]]), "PDF 로 내보내기 · 인쇄용 (숨긴 슬라이드 제외)", "px-menubtn");
    }
    bTrans = btn(g7, "전환", () => openPane("trans"), "화면 전환 — 종류 · 효과 옵션 · 기간 · 모든 슬라이드에 적용");
    bAnim = btn(g7, "애니메이션", () => openPane("anim"), "애니메이션 창 — 효과 추가 · 순서 · 시작 조건 · 지우기");
    const bNotes = btn(g7, "노트", () => { notesBox.classList.toggle("off"); bNotes.classList.toggle("on", !notesBox.classList.contains("off")); }, "발표자 노트 보이기/숨기기", "on");
    btn(g7, "−", () => setZoom(z / 1.2), "축소 (Ctrl+휠)");
    zoomLab = Fx.el("span", "px-zoom", "100%"); g7.append(zoomLab);
    btn(g7, "+", () => setZoom(z * 1.2), "확대 (Ctrl+휠)");
    btn(g7, "맞춤", () => setZoom("fit"), "창에 맞춤");
    let savedRange = null;
    function saveRange() { const s = getSelection(); savedRange = editing && s.rangeCount ? s.getRangeAt(0).cloneRange() : null; }
    function refocusEdit() { if (editing && savedRange) { editing.inner.focus(); const s = getSelection(); s.removeAllRanges(); s.addRange(savedRange); savedRange = null; } }
    function updateTools() {
      bUndo.disabled = !undoS.length; bRedo.disabled = !redoS.length;
      const n = sel[0]; let rp = null;
      if (editing) { const s = getSelection(); const nd = s.rangeCount ? s.getRangeAt(0).startContainer : null; const sp = nd && (nd.nodeType === 3 ? nd.parentElement : nd); if (sp && editing.inner.contains(sp)) { const cs = getComputedStyle(sp.closest("span") || sp); rp = { sz: Math.round(parseFloat(cs.fontSize) / PT * 100 / ((editing.inner.__wrap && editing.inner.__wrap.__info && editing.inner.__wrap.__info.scale) || 1)), b: +cs.fontWeight >= 600 ? "1" : "0", i: cs.fontStyle === "italic" ? "1" : "0", u: cs.textDecorationLine.includes("underline") ? "sng" : "none", strike: cs.textDecorationLine.includes("line-through") ? "sngStrike" : "noStrike" }; } }
      else if (n) rp = firstRp(n);
      sizeIn.value = rp && rp.sz ? String(+(rp.sz / 100).toFixed(1)) : "";
      bB.classList.toggle("on", !!rp && bool(rp.b || "0")); bI.classList.toggle("on", !!rp && bool(rp.i || "0"));
      bU.classList.toggle("on", !!rp && !!rp.u && rp.u !== "none"); bS.classList.toggle("on", !!rp && !!rp.strike && rp.strike !== "noStrike");
      const x = slideEl && slideEl.__x;
      const setBar = (b, c) => { b.querySelector(".px-bar").style.background = c || "transparent"; };
      if (n && x && ["sp", "cxnSp"].includes(n.localName)) { const fl = shapeFillLine(n, x, phChain(n, x)); setBar(bFill, fl.fill && fl.fill.t === "solid" ? css(fl.fill.c) : null); setBar(bLine, fl.line && fl.line.fill.t === "solid" ? css(fl.line.fill.c) : null); }
      setBar(bColor, rp && rp.color ? css(rp.color) : null);
    }
    document.addEventListener("selectionchange", onSelChange);
    function onSelChange() { if (editing) updateTools(); }

    // 찾아 바꾸기 — 메모리 모델에서
    Fx.findReplaceBar(async (f, r) => {
      if (VO) return 0;   // 보기 전용: 바꾸기 없음(단추도 숨김)
      if (editing) endEdit();
      const ps = []; for (const s of SL) { ps.push(s.path); const nt = relOf(s.path, "notesSlide"); if (nt && D(nt)) ps.push(nt); }
      const before = snap(ps); let n = 0;
      for (const p of ps) for (const t of Array.from(D(p).getElementsByTagNameNS(NS.a, "t"))) { const v = t.textContent; if (v.includes(f)) { n += v.split(f).length - 1; t.textContent = v.split(f).join(r); } }
      if (n) { record(before); refresh(true); }
      return n;
    });
    const frIn = Array.from(bar.querySelectorAll("input")).filter((i) => i !== sizeIn);
    frIn.forEach((i) => i.classList.add("fx-input")); { const g = Fx.el("div", "fx-group"); const last = bar.lastElementChild; const items = [...frIn, last]; bar.append(g); items.forEach((i) => i && g.append(i)); if (last) last.classList.add("fx-btn"); }

    // ======================================================================
    // 그 밖의 PowerPoint 기능 — 슬라이드 크기 · 배경 · 테마 · 머리글/바닥글 · 구역 · 표 범위 서식 · 그림 서식 · 효과 · 자동 맞춤 · 하이퍼링크 · 눈금 · 마스터 보기 · 찾기
    // ======================================================================
    const DE = (t, c, x) => { const e = document.createElement(t); if (c) e.className = c; if (x != null) e.textContent = x; return e; };
    // 공용 모양의 작은 대화상자 — build(body) 로 내용을 채우고, 단추는 [[이름, fn(닫기 전 값), 주단추?]]
    function dialog(title, build, buttons) {
      const back = DE("div", "fx-dlg-back"), dlg = DE("div", "fx-dlg px-more-dlg"), body = DE("div", "fx-dlg-body"), foot = DE("div", "fx-dlg-foot");
      dlg.append(DE("div", "fx-dlg-head", title), body, foot); back.append(dlg);
      const close = () => { back.remove(); document.removeEventListener("keydown", key, true); };
      const key = (e) => { if (e.key === "Escape") { e.stopPropagation(); e.preventDefault(); close(); } };
      const ctl = build(body, close) || {};
      for (const [name, fn, primary] of buttons) { const b = DE("button", "fx-btn" + (primary ? " fx-primary" : ""), name); b.type = "button"; b.onclick = () => { if (fn && fn(ctl) === false) return; close(); }; foot.append(b); }
      document.body.append(back); document.addEventListener("keydown", key, true);
      const f = body.querySelector("input,select"); if (f) f.focus();
      return { back, close, ctl };
    }
    const row = (label, ...els) => { const r = DE("label", "px-more-row"); r.append(DE("span", null, label), ...els); return r; };
    const inputEl = (type, val, attrs) => { const i = DE("input", "fx-input"); i.type = type; if (val != null) i.value = val; for (const k in attrs || {}) i.setAttribute(k, attrs[k]); return i; };
    const selectEl = (opts, val) => { const s = DE("select", "fx-select"); for (const [v, n] of opts) { const o = DE("option", null, n); o.value = v; s.append(o); } if (val != null) s.value = val; return s; };
    function askText(title, label, val) {
      return new Promise((ok) => {
        let inp, done = false; const fin = (v) => { if (!done) { done = true; ok(v); } };
        const d = dialog(title, (b) => { inp = inputEl("text", val || ""); b.append(row(label, inp)); }, [["취소", () => fin(null)], ["확인", () => fin(inp.value), true]]);
        inp.onkeydown = (e) => { if (e.key === "Enter") { e.preventDefault(); fin(inp.value); d.close(); } };
        new MutationObserver((_, mo) => { if (!d.back.isConnected) { mo.disconnect(); fin(null); } }).observe(document.body, { childList: true });
      });
    }

    // ---------- 마스터 · 레이아웃 ----------
    function masterPaths() { return kids(kid(presRoot(), "sldMasterIdLst"), "sldMasterId").map((m) => rels(PRES).get(ratt(m, "id"))).filter((r) => r && D(r.path)).map((r) => r.path); }
    function lmParts() { const out = []; for (const m of masterPaths()) { out.push(m); for (const l of kids(kid(D(m).documentElement, "sldLayoutIdLst"), "sldLayoutId")) { const r = rels(m).get(ratt(l, "id")); if (r && D(r.path)) out.push(r.path); } } return out; }
    function themePaths() { return [...new Set(masterPaths().map((m) => relOf(m, "theme")).filter((t) => t && D(t)))]; }
    const isLM = (p) => /slideLayout|slideMaster/.test(p || "");

    // ---------- 슬라이드 크기 ----------
    const SIZES_EMU = [["16:9", "와이드스크린 (16:9)", 12192000, 6858000], ["4:3", "표준 (4:3)", 9144000, 6858000], ["16:10", "16:10", 10972800, 6858000], ["A4", "A4 용지 (가로)", 10691813, 7559675]];
    function syncSize() {
      const e = kid(presRoot(), "sldSz"); const cx = num(e, "cx", SW), cy = num(e, "cy", SH);
      if (cx === SW && cy === SH) return false;
      SW = cx; SH = cy; W = SW * K; H = SH * K; return true;
    }
    function scaleTop(n, s, ox, oy) {
      for (const t of inner(n)) {
        const e = xfEl(t, false); if (!e) continue;
        const o = kid(e, "off"), ex = kid(e, "ext");
        if (o) { o.setAttribute("x", Math.round(num(o, "x", 0) * s + ox)); o.setAttribute("y", Math.round(num(o, "y", 0) * s + oy)); }
        if (ex) { ex.setAttribute("cx", Math.round(num(ex, "cx", 0) * s)); ex.setAttribute("cy", Math.round(num(ex, "cy", 0) * s)); }
        const tbl = t.localName === "graphicFrame" && path(t, "graphic/graphicData/tbl");
        if (tbl) { kids(kid(tbl, "tblGrid"), "gridCol").forEach((c) => c.setAttribute("w", Math.round(num(c, "w", 0) * s))); kids(tbl, "tr").forEach((tr) => tr.setAttribute("h", Math.round(num(tr, "h", 0) * s))); }
      }
    }
    function setSlideSize(cx, cy, mode) {
      if (editing) endEdit();
      cx = Math.round(cx); cy = Math.round(cy);
      if (cx === SW && cy === SH) return;
      const ps = [PRES].concat(SL.map((s) => s.path), lmParts());
      // 맞춤 확인(기본): 작은 쪽 비율로 줄이고 가운데에 / 최대화: 큰 쪽 비율(넘칠 수 있음)
      const sx = cx / SW, sy = cy / SH, s = mode === "max" ? Math.max(sx, sy) : Math.min(sx, sy), ox = (cx - SW * s) / 2, oy = (cy - SH * s) / 2;
      change(ps, () => {
        const e = kid(presRoot(), "sldSz"); e.setAttribute("cx", cx); e.setAttribute("cy", cy);
        if (cx === 9144000 && cy === 6858000) e.setAttribute("type", "screen4x3"); else if (cx === 10691813) e.setAttribute("type", "A4"); else e.removeAttribute("type");
        for (const p of ps.slice(1)) {
          const doc = D(p), tree = spTreeOf(doc); if (!tree) continue;
          for (const n of kids(tree)) scaleTop(n, s, ox, oy);
          if (Math.abs(s - 1) > 1e-6) for (const r of Array.from(doc.getElementsByTagNameNS(NS.a, "*"))) if (["rPr", "defRPr", "endParaRPr"].includes(r.localName) && r.hasAttribute("sz")) r.setAttribute("sz", Math.max(100, Math.round(num(r, "sz", 1800) * s)));
          touch(p);
        }
        touch(PRES);
      }, true);
      Fx.status(`슬라이드 크기 ${(cx / 360000).toFixed(2)} × ${(cy / 360000).toFixed(2)} cm`);
    }
    function sizeDialog() {
      let sel2, wIn, hIn, mode;
      dialog("슬라이드 크기", (b) => {
        sel2 = selectEl(SIZES_EMU.map((q) => [q[0], q[1]]).concat([["custom", "사용자 지정"]]), (SIZES_EMU.find((q) => q[2] === SW && q[3] === SH) || ["custom"])[0]);
        wIn = inputEl("number", (SW / 360000).toFixed(2), { step: "0.01", min: "2.54", max: "142.24" }); hIn = inputEl("number", (SH / 360000).toFixed(2), { step: "0.01", min: "2.54", max: "142.24" });
        sel2.onchange = () => { const q = SIZES_EMU.find((z2) => z2[0] === sel2.value); if (q) { wIn.value = (q[2] / 360000).toFixed(2); hIn.value = (q[3] / 360000).toFixed(2); } };
        mode = selectEl([["fit", "맞춤 확인 (내용을 줄여 모두 보이게)"], ["max", "최대화 (내용 크기 유지 · 넘칠 수 있음)"]], "fit");
        b.append(row("크기", sel2), row("너비(cm)", wIn), row("높이(cm)", hIn), row("내용 크기 조정", mode));
      }, [["취소"], ["확인", () => setSlideSize(+wIn.value * 360000, +hIn.value * 360000, mode.value), true]]);
    }

    // ---------- 배경 서식 ----------
    function bgTargets(all) { return all ? SL.map((s) => s.path) : [curPath()]; }
    function setBackground(kind, v, all) {
      if (editing) endEdit();
      const ps = bgTargets(all); if (!ps[0]) return;
      let media = null;
      if (kind === "img") { let ext = (v.name.split(".").pop() || "png").toLowerCase(); if (ext === "jpeg") ext = "jpg"; if (!MIME[ext]) ext = "png"; media = { path: nextName("ppt/media/image", "." + ext), ext }; zip.file(media.path, v.bytes); }
      change(ps.flatMap((p) => [p, relsPath(p)]).concat([CTP]), () => {
        for (const p of ps) {
          const doc = D(p), cSld = kid(doc.documentElement, "cSld");
          kids(cSld, "bg").forEach((e) => e.remove());
          if (kind === "reset") { touch(p); continue; }
          let fill;
          if (kind === "solid") fill = `<a:solidFill><a:srgbClr val="${v}"/></a:solidFill>`;
          else if (kind === "grad") fill = `<a:gradFill flip="none" rotWithShape="1"><a:gsLst><a:gs pos="0"><a:srgbClr val="${v[0]}"/></a:gs><a:gs pos="100000"><a:srgbClr val="${v[1]}"/></a:gs></a:gsLst><a:lin ang="${Math.round((v[2] || 90) * 60000)}" scaled="1"/><a:tileRect/></a:gradFill>`;
          else if (kind === "img") { ensureDefault(media.ext, media.ext === "jpg" ? "image/jpeg" : MIME[media.ext]); const rid = addRel(p, RT("image"), media.path); fill = `<a:blipFill dpi="0" rotWithShape="1"><a:blip r:embed="${rid}"/><a:srcRect/><a:stretch><a:fillRect/></a:stretch></a:blipFill>`; }
          const bg = frag(doc, `<p:bg><p:bgPr>${fill}<a:effectLst/></p:bgPr></p:bg>`)[0];
          cSld.insertBefore(bg, cSld.firstChild); touch(p);
        }
      }, true);
    }
    function bgDialog() {
      let kind, c1, c2, ang, file = null, fileLab;
      const x = slideEl && slideEl.__x, cur0 = x ? bgOf(x) : null;
      const hex = (c) => "#" + (toHex(c) || "FFFFFF").toLowerCase();
      dialog("배경 서식", (b) => {
        kind = selectEl([["solid", "단색 채우기"], ["grad", "그라데이션 채우기"], ["img", "그림 채우기"], ["reset", "배경 원래대로 (레이아웃·마스터 따름)"]], cur0 && cur0.t === "grad" ? "grad" : "solid");
        c1 = inputEl("color", cur0 && cur0.t === "solid" ? hex(cur0.c) : cur0 && cur0.t === "grad" ? hex(cur0.stops[0].c) : "#ffffff");
        c2 = inputEl("color", cur0 && cur0.t === "grad" ? hex(cur0.stops[cur0.stops.length - 1].c) : "#d9e2f3");
        ang = selectEl([["90", "위 → 아래"], ["0", "왼쪽 → 오른쪽"], ["45", "대각선 ↘"], ["135", "대각선 ↙"]], "90");
        const pick = DE("button", "fx-btn", "그림 고르기…"); pick.type = "button"; fileLab = DE("span", "px-more-note", "");
        pick.onclick = async () => { const f = await Fx.pickFile("image/*"); if (f) { file = f; fileLab.textContent = f.name; } };
        const r1 = row("색", c1), r2 = row("둘째 색", c2), r3 = row("방향", ang), r4 = row("그림", pick, fileLab);
        const vis = () => { r1.style.display = ["solid", "grad"].includes(kind.value) ? "" : "none"; r2.style.display = r3.style.display = kind.value === "grad" ? "" : "none"; r4.style.display = kind.value === "img" ? "" : "none"; };
        kind.onchange = vis; vis();
        b.append(row("채우기", kind), r1, r2, r3, r4);
      }, [["닫기"], ["모두 적용", () => apply(true)], ["적용", () => apply(false), true]]);
      function apply(all) {
        const k = kind.value, h = (i) => i.value.slice(1).toUpperCase();
        if (k === "img" && !file) { Fx.status("그림을 먼저 고르세요"); return false; }
        setBackground(k, k === "solid" ? h(c1) : k === "grad" ? [h(c1), h(c2), +ang.value] : k === "img" ? file : null, all);
      }
    }

    // ---------- 테마 색 · 글꼴 ----------
    const THEME_COLORS = [
      ["Office", ["000000", "FFFFFF", "44546A", "E7E6E6", "4472C4", "ED7D31", "A5A5A5", "FFC000", "5B9BD5", "70AD47", "0563C1", "954F72"]],
      ["Office 2023", ["000000", "FFFFFF", "0E2841", "E8E8E8", "156082", "E97132", "196B24", "0F9ED5", "A02B93", "4EA72E", "467886", "96607D"]],
      ["회색조", ["000000", "FFFFFF", "000000", "F8F8F8", "DDDDDD", "B2B2B2", "969696", "808080", "5F5F5F", "4D4D4D", "5F5F5F", "919191"]],
      ["파랑", ["000000", "FFFFFF", "17406D", "DBEFF9", "0F6FC6", "009DD9", "0BD0D9", "10CF9B", "7CCA62", "A5C249", "F49100", "85DFD0"]],
      ["녹색", ["000000", "FFFFFF", "455F51", "E3DED1", "549E39", "8AB833", "C0CF3A", "029676", "4AB5C4", "0989B1", "6B9F25", "BA6906"]],
      ["빨강 주황", ["000000", "FFFFFF", "505046", "EEECE1", "E84C22", "FFBD47", "B64926", "FF8427", "CC9900", "B22600", "CC9900", "666699"]],
      ["보라", ["000000", "FFFFFF", "373545", "DCD8DC", "AD84C6", "8784C7", "5D739A", "6997AF", "84ACB6", "6F8183", "69A020", "8C8C8C"]],
      ["금속(금·은)", ["1C1C1C", "FFFFFF", "3A3A3A", "EEEDE8", "B8962E", "8A8D91", "C9B37E", "5E6368", "D4C28A", "A7ABB0", "8C6D1F", "6E7276"]],
    ];
    const CLR_KEYS = ["dk1", "lt1", "dk2", "lt2", "accent1", "accent2", "accent3", "accent4", "accent5", "accent6", "hlink", "folHlink"];
    function setThemeColors(name, vals) {
      if (editing) endEdit();
      const ts = themePaths(); if (!ts.length) return Fx.status("테마 파트가 없습니다");
      change(ts, () => {
        for (const t of ts) {
          const d = D(t), cs = path(d.documentElement, "themeElements/clrScheme"); if (!cs) continue;
          cs.setAttribute("name", name);
          CLR_KEYS.forEach((k, i) => { let e = kid(cs, k); if (!e) { e = mk(d, "a:" + k); cs.append(e); } while (e.firstChild) e.firstChild.remove(); e.append(mk(d, "a:srgbClr", { val: vals[i] })); });
          touch(t);
        }
        themeCache.clear();
      }, true);
      Fx.status(`테마 색: ${name}`);
    }
    const THEME_FONTS = [
      ["Office (맑은 고딕)", "Calibri Light", "맑은 고딕", "Calibri", "맑은 고딕"],
      ["Arial · 돋움", "Arial", "돋움", "Arial", "돋움"],
      ["나눔고딕", "나눔고딕", "나눔고딕", "나눔고딕", "나눔고딕"],
      ["Noto Sans KR", "Noto Sans KR", "Noto Sans KR", "Noto Sans KR", "Noto Sans KR"],
      ["명조 (바탕)", "Times New Roman", "바탕", "Times New Roman", "바탕"],
      ["Segoe UI · 맑은 고딕", "Segoe UI Semibold", "맑은 고딕", "Segoe UI", "맑은 고딕"],
    ];
    function setThemeFonts(q) {
      if (editing) endEdit();
      const ts = themePaths(); if (!ts.length) return;
      change(ts, () => {
        for (const t of ts) {
          const d = D(t), fs = path(d.documentElement, "themeElements/fontScheme"); if (!fs) continue;
          fs.setAttribute("name", q[0]);
          [["majorFont", q[1], q[2]], ["minorFont", q[3], q[4]]].forEach(([k, lat, ea]) => {
            const f = kid(fs, k); if (!f) return;
            (kid(f, "latin") || f.insertBefore(mk(d, "a:latin"), f.firstChild)).setAttribute("typeface", lat);
            const eaE = kid(f, "ea") || (kid(f, "latin").after(mk(d, "a:ea")), kid(f, "ea")); eaE.setAttribute("typeface", ea);
            let h = kids(f, "font").find((e) => e.getAttribute("script") === "Hang"); if (!h) { h = mk(d, "a:font", { script: "Hang" }); f.append(h); } h.setAttribute("typeface", ea);
          });
          touch(t);
        }
        themeCache.clear();
      }, true);
      Fx.status(`테마 글꼴: ${q[0]}`);
    }

    // ---------- 머리글 · 바닥글 · 슬라이드 번호 ----------
    const HF_NAME = { dt: "Date Placeholder", ftr: "Footer Placeholder", sldNum: "Slide Number Placeholder" };
    function hfState(p) { const tree = spTreeOf(D(p)), has = (t) => kids(tree).find((n) => { const q = phOf(n); return q && q.type === t; }); const f = has("ftr"); return { dt: !!has("dt"), ftr: !!f, sldNum: !!has("sldNum"), ftrText: f ? Array.from(f.getElementsByTagNameNS(NS.a, "t")).map((t) => t.textContent).join("") : "" }; }
    function setHeaderFooter(o, all) {
      if (editing) endEdit();
      const ps = all ? SL.map((s) => s.path) : [curPath()]; if (!ps[0]) return;
      const today = new Date(), dstr = `${today.getFullYear()}-${String(today.getMonth() + 1).padStart(2, "0")}-${String(today.getDate()).padStart(2, "0")}`;
      change(ps, () => {
        for (const p of ps) {
          const doc = D(p), tree = spTreeOf(doc), x = slideCtx(p);
          const isTitle = x.lroot && attr(x.lroot, "type", "") === "title";
          for (const t of ["dt", "ftr", "sldNum"]) {
            const want = o[t] && !(o.notTitle && isTitle);
            const ex = kids(tree).filter((n) => { const q = phOf(n); return q && q.type === t; });
            if (!want) { ex.forEach((n) => n.remove()); continue; }
            const body = t === "sldNum" ? `<a:fld id="${newGuid()}" type="slidenum"><a:rPr lang="ko-KR" altLang="en-US"/><a:t>‹#›</a:t></a:fld>`
              : t === "dt" ? (o.dtFixed ? `<a:r><a:rPr lang="ko-KR" altLang="en-US"/><a:t>${esc(o.dtFixed)}</a:t></a:r>` : `<a:fld id="${newGuid()}" type="datetime1"><a:rPr lang="ko-KR" altLang="en-US"/><a:t>${dstr}</a:t></a:fld>`)
              : `<a:r><a:rPr lang="ko-KR" altLang="en-US"/><a:t>${esc(o.ftrText || "")}</a:t></a:r>`;
            if (ex.length) { const tx = kid(ex[0], "txBody"); if (tx) { kids(tx, "p").forEach((q) => q.remove()); tx.append(frag(doc, `<a:p>${body}</a:p>`)[0]); } continue; }
            const lsp = findPh(x.layoutTree, { type: t, idx: null }, true) || findPh(x.masterTree, { type: t, idx: null }, true);
            const lq = lsp && phOf(lsp);
            const idx = lq && lq.idx != null ? ` idx="${lq.idx}"` : ` idx="${t === "dt" ? 10 : t === "ftr" ? 11 : 12}"`;
            const sz = t === "ftr" ? "" : ` sz="${t === "dt" ? "half" : "quarter"}"`;
            const w = SW, h = SH, bw = t === "ftr" ? w * 0.36 : w * 0.22, bx = t === "dt" ? w * 0.06 : t === "ftr" ? (w - bw) / 2 : w * 0.72;
            const xfrm = lsp && xfEl(lsp, false) ? "" : XF(bx, h * 0.92, bw, h * 0.055);
            const id = maxId(doc) + 1;
            addShape(doc, frag(doc, `<p:sp><p:nvSpPr><p:cNvPr id="${id}" name="${HF_NAME[t]} ${id - 1}"/><p:cNvSpPr><a:spLocks noGrp="1"/></p:cNvSpPr><p:nvPr><p:ph type="${t}"${sz}${idx}/></p:nvPr></p:nvSpPr><p:spPr>${xfrm}</p:spPr><p:txBody><a:bodyPr/><a:lstStyle/><a:p>${body}</a:p></p:txBody></p:sp>`));
          }
          touch(p);
        }
      }, true);
    }
    function hfDialog() {
      if (!curPath()) return;
      const st = hfState(curPath());
      let cDt, cFix, cFtr, tFtr, cNum, cNt;
      const chk = (on) => { const c = inputEl("checkbox"); c.checked = !!on; return c; };
      dialog("머리글/바닥글", (b) => {
        cDt = chk(st.dt); cFix = inputEl("text", "", { placeholder: "비우면 오늘 날짜(자동)" }); cFtr = chk(st.ftr); tFtr = inputEl("text", st.ftrText); cNum = chk(st.sldNum); cNt = chk(false);
        b.append(row("날짜 및 시간", cDt, cFix), row("슬라이드 번호", cNum), row("바닥글", cFtr, tFtr), row("제목 슬라이드에는 표시 안 함", cNt));
        tFtr.oninput = () => { if (tFtr.value) cFtr.checked = true; };
      }, [["취소"], ["모두 적용", () => go2(true)], ["적용", () => go2(false), true]]);
      function go2(all) { setHeaderFooter({ dt: cDt.checked, dtFixed: cFix.value, ftr: cFtr.checked, ftrText: tFtr.value, sldNum: cNum.checked, notTitle: cNt.checked }, all); }
    }

    // ---------- 구역 ----------
    const SEC_URI = "{521415D9-36F7-43E2-AB2F-B90AF26B5E84}", P14 = "http://schemas.microsoft.com/office/powerpoint/2010/main";
    function sections() {
      const sl = sectionLst(); if (!sl) return [];
      return kids(sl, "section").map((s) => ({ el: s, name: s.getAttribute("name") || "", ids: kids(kid(s, "sldIdLst"), "sldId").map((e) => e.getAttribute("id")) }));
    }
    function ensureSectionLst() {
      let sl = sectionLst(); if (sl) return sl;
      const doc = D(PRES), root = presRoot();
      let ext = kid(root, "extLst"); if (!ext) { ext = mk(doc, "p:extLst"); root.append(ext); }
      const e = mk(doc, "p:ext", { uri: SEC_URI });
      sl = doc.createElementNS(P14, "p14:sectionLst"); e.append(sl); ext.insertBefore(e, ext.firstChild);
      const s0 = doc.createElementNS(P14, "p14:section"); s0.setAttribute("name", "기본 구역"); s0.setAttribute("id", newGuid());
      const lst = doc.createElementNS(P14, "p14:sldIdLst"); s0.append(lst); sl.append(s0);
      for (const s of kids(kid(root, "sldIdLst"), "sldId")) { const q = doc.createElementNS(P14, "p14:sldId"); q.setAttribute("id", s.getAttribute("id")); lst.append(q); }
      return sl;
    }
    async function addSection(at) {
      if (!SL[at]) return;
      const name = await askText("구역 추가", "구역 이름", "제목 없는 구역"); if (name == null) return;
      change(presParts(), () => {
        const sl = ensureSectionLst(), doc = D(PRES), id = SL[at].id;
        const secs = kids(sl, "section"), host = secs.find((s) => kids(kid(s, "sldIdLst"), "sldId").some((e) => e.getAttribute("id") === id));
        const ns = doc.createElementNS(P14, "p14:section"); ns.setAttribute("name", name || "제목 없는 구역"); ns.setAttribute("id", newGuid());
        const lst = doc.createElementNS(P14, "p14:sldIdLst"); ns.append(lst);
        if (host) { const items = kids(kid(host, "sldIdLst"), "sldId"), k = items.findIndex((e) => e.getAttribute("id") === id); if (k === 0) { host.before(ns); items.forEach((e) => lst.append(e)); } else { items.slice(k).forEach((e) => lst.append(e)); host.after(ns); } }
        else sl.append(ns);
        // 빈 구역(첫 칸에서 나눈 원래 구역)은 지운다
        kids(sl, "section").forEach((s) => { if (!kids(kid(s, "sldIdLst"), "sldId").length && s !== ns) s.remove(); });
        touch(PRES);
      }, true);
    }
    async function renameSection(i) { const s = sections()[i]; if (!s) return; const name = await askText("구역 이름 바꾸기", "구역 이름", s.name); if (name == null) return; change(presParts(), () => { sections()[i].el.setAttribute("name", name); touch(PRES); }, true); }
    function removeSection(i) {
      change(presParts(), () => {
        const ss = sections(), s = ss[i]; if (!s) return;
        const into = ss[i - 1] || ss[i + 1];
        if (into) { const lst = kid(into.el, "sldIdLst"); const items = kids(kid(s.el, "sldIdLst"), "sldId"); if (ss[i - 1]) items.forEach((e) => lst.append(e)); else items.reverse().forEach((e) => lst.insertBefore(e, lst.firstChild)); }
        s.el.remove();
        const sl = sectionLst(); if (sl && !kids(sl, "section").length) { const ext = sl.parentElement; ext.remove(); const el = kid(presRoot(), "extLst"); if (el && !el.firstElementChild) el.remove(); }
        touch(PRES);
      }, true);
    }
    function sectionMenu(at, i) { menu(at, [["구역 이름 바꾸기", () => renameSection(i)], ["구역 제거(슬라이드는 남김)", () => removeSection(i)], ["모든 구역 제거", () => { while (sections().length) removeSection(0); }]]); }
    // 축소판 사이에 구역 머리를 끼운다
    function drawSectionHeads() {
      side.querySelectorAll(".px-sechead").forEach((e) => e.remove());
      if (masterMode) return;
      const ss = sections(); if (!ss.length) return;
      const firstOf = new Map(); ss.forEach((s, i) => { const k = SL.findIndex((q) => s.ids.includes(q.id)); if (k >= 0 && !firstOf.has(k)) firstOf.set(k, i); });
      const ths = thumbsEl();
      for (const [k, i] of firstOf) {
        const h = Fx.el("div", "px-sechead"); h.dataset.sec = i;
        h.append(Fx.el("span", "px-secname", ss[i].name || "제목 없는 구역"), Fx.el("span", "px-seccount", `(${ss[i].ids.length})`));
        h.oncontextmenu = (e) => { e.preventDefault(); e.stopPropagation(); sectionMenu({ x: e.clientX, y: e.clientY }, i); };
        h.ondblclick = () => renameSection(i);
        side.insertBefore(h, ths[k]);
      }
    }

    // ---------- 표: 고른 칸 범위 서식 · 테두리 ----------
    function rangeCells() {
      if (!cellSel || !sel[0] || !sel[0].contains(cellSel.tbl)) return lastCell && sel[0] && sel[0].contains(lastCell) ? [lastCell] : null;
      const g = tcGrid(cellSel.tbl), out = new Set();
      for (let r = cellSel.r1; r <= cellSel.r2; r++) for (let c = cellSel.c1; c <= cellSel.c2; c++) if (g[r] && g[r][c]) out.add(g[r][c]);
      return [...out];
    }
    function cellFill(hex) {
      const cs = rangeCells(); if (!cs) return shapeCmd("fill", hex);
      const keep2 = cellSel && { ...cellSel };
      change([curPath()], () => { for (const tc of cs) { const tp = kid(tc, "tcPr") || tc.appendChild(mk(tc.ownerDocument, "a:tcPr")); setFill(tp, ORDER.tcPr, hex ? solid(tc.ownerDocument, hex) : mk(tc.ownerDocument, "a:noFill")); } });
      if (keep2) { cellSel = keep2; restoreCellSel(); }
    }
    function restoreCellSel() { const fr = sel[0] && divOf(sel[0]); if (!fr || !cellSel) return; const tbl = path(sel[0], "graphic/graphicData/tbl"); if (tbl) { cellSel.tbl = tbl; markCells(); } }
    // which: all · outer · inner · top · bottom · left · right · none
    function cellBorder(which, hex, wpt) {
      const frame = sel[0]; const tbl = frame && path(frame, "graphic/graphicData/tbl"); if (!tbl) return Fx.status("표를 먼저 고르세요");
      const g = tcGrid(tbl); let R = cellSel && frame.contains(cellSel.tbl) ? { ...cellSel } : null;
      if (!R && lastCell) { const p = tcPos(tbl, lastCell); if (p) R = { r1: p.r, c1: p.c, r2: p.r, c2: p.c }; }
      if (!R) R = { r1: 0, c1: 0, r2: g.length - 1, c2: Math.max(...g.map((q) => q.length)) - 1 };
      const keep2 = cellSel && { ...cellSel };
      change([curPath()], () => {
        const doc = tbl.ownerDocument, w = Math.round((wpt || 1) * 12700);
        const lnXml = (tag, on) => frag(doc, on ? `<a:${tag} w="${w}" cap="flat" cmpd="sng" algn="ctr"><a:solidFill><a:srgbClr val="${hex || "000000"}"/></a:solidFill><a:prstDash val="solid"/><a:round/><a:headEnd type="none" w="med" len="med"/><a:tailEnd type="none" w="med" len="med"/></a:${tag}>` : `<a:${tag} w="${w}" cmpd="sng"><a:noFill/></a:${tag}>`)[0];
        const setLn = (tc, tag, on) => { const tp = kid(tc, "tcPr") || tc.appendChild(mk(doc, "a:tcPr")); kids(tp, tag).forEach((e) => e.remove()); place(tp, lnXml(tag, on), ORDER.tcPr); };
        const done = new Set();
        for (let r = R.r1; r <= R.r2; r++) for (let c = R.c1; c <= R.c2; c++) {
          const tc = g[r] && g[r][c]; if (!tc || done.has(tc)) continue; done.add(tc);
          const p = tcPos(tbl, tc) || { r, c }, rs = +attr(tc, "rowSpan", 1), cs2 = +attr(tc, "gridSpan", 1);
          const top = p.r === R.r1, bot = p.r + rs - 1 >= R.r2, lef = p.c === R.c1, rig = p.c + cs2 - 1 >= R.c2;
          const sides = { lnT: top ? "outer" : "inner", lnB: bot ? "outer" : "inner", lnL: lef ? "outer" : "inner", lnR: rig ? "outer" : "inner" };
          for (const [tag, kind] of Object.entries(sides)) {
            const edge = { lnT: "top", lnB: "bottom", lnL: "left", lnR: "right" }[tag];
            let on = null;
            if (which === "all") on = true; else if (which === "none") on = false;
            else if (which === "outer") { if (kind === "outer") on = true; }
            else if (which === "inner") { if (kind === "inner") on = true; }
            else if (which === edge) { if (kind === "outer") on = true; }
            if (on != null) setLn(tc, tag, on);
          }
        }
      });
      if (keep2) { cellSel = keep2; restoreCellSel(); }
    }
    function borderMenu(anchor) {
      let col = "000000", wpt = 1;
      const items = [["모든 테두리", "all"], ["바깥쪽 테두리", "outer"], ["안쪽 테두리", "inner"], ["위쪽 테두리", "top"], ["아래쪽 테두리", "bottom"], ["왼쪽 테두리", "left"], ["오른쪽 테두리", "right"], ["테두리 없음", "none"]].map(([n, k]) => [n, () => cellBorder(k, col, wpt)]);
      menu(anchor, [Fx.el("div", "fx-sub", "고른 칸(없으면 표 전체)"), ...items], (m) => {
        const c = inputEl("color", "#000000"); c.title = "테두리 색"; c.oninput = () => (col = c.value.slice(1).toUpperCase());
        const w = selectEl([["0.5", "0.5pt"], ["1", "1pt"], ["1.5", "1.5pt"], ["2.25", "2.25pt"], ["3", "3pt"], ["4.5", "4.5pt"]], "1"); w.onchange = () => (wpt = +w.value);
        const r = Fx.el("div", "px-more-inline"); r.append(Fx.el("span", null, "색"), c, Fx.el("span", null, "굵기"), w); m.prepend(r);
      });
    }

    // ---------- 그림 서식(자르기 · 회색조 · 밝기/대비) ----------
    const selPic = () => (sel.length === 1 && sel[0].localName === "pic" ? sel[0] : null);
    function cropDialog() {
      const n = selPic(); if (!n) return Fx.status("그림을 먼저 고르세요");
      const bf = kid(n, "blipFill"), sr = kid(bf, "srcRect"), g = (k) => (num(sr, k, 0) / 1000).toFixed(1);
      let L, T, R, B, keepSize;
      dialog("그림 자르기 (%)", (b) => {
        L = inputEl("number", g("l"), { step: "0.5" }); T = inputEl("number", g("t"), { step: "0.5" }); R = inputEl("number", g("r"), { step: "0.5" }); B = inputEl("number", g("b"), { step: "0.5" });
        keepSize = inputEl("checkbox"); keepSize.checked = false;
        b.append(row("왼쪽", L), row("위쪽", T), row("오른쪽", R), row("아래쪽", B), row("그림 크기 유지(늘려 채움)", keepSize), DE("div", "px-more-note", "음수는 바깥으로 여백을 둡니다. 0 으로 두면 자르기를 지웁니다."));
      }, [["취소"], ["자르기 원래대로", () => crop(n, 0, 0, 0, 0, true)], ["확인", () => crop(n, +L.value, +T.value, +R.value, +B.value, keepSize.checked), true]]);
    }
    function crop(n, l, t, r, b, keepSize) {
      const x = slideCtx(curPath()), r0 = rectOf(n, x);
      const bf = kid(n, "blipFill"), sr0 = kid(bf, "srcRect");
      const o = { l: num(sr0, "l", 0) / 1000, t: num(sr0, "t", 0) / 1000, r: num(sr0, "r", 0) / 1000, b: num(sr0, "b", 0) / 1000 };
      change([curPath()], () => {
        const doc = n.ownerDocument;
        kids(bf, "srcRect").forEach((e) => e.remove());
        const at = {}; if (l) at.l = Math.round(l * 1000); if (t) at.t = Math.round(t * 1000); if (r) at.r = Math.round(r * 1000); if (b) at.b = Math.round(b * 1000);
        const e = mk(doc, "a:srcRect", at); const blip = kid(bf, "blip"); if (blip) blip.after(e); else bf.insertBefore(e, bf.firstChild);
        // PowerPoint 처럼 보이는 그림 크기를 줄인다(원래 그림 배율 유지)
        if (!keepSize && r0) {
          const fw = (1 - o.l / 100 - o.r / 100), fh = (1 - o.t / 100 - o.b / 100), nw = (1 - l / 100 - r / 100), nh = (1 - t / 100 - b / 100);
          const W0 = r0.w / Math.max(0.01, fw), H0 = r0.h / Math.max(0.01, fh);
          const nx = r0.x + (l - o.l) / 100 * W0, ny = r0.y + (t - o.t) / 100 * H0;
          setRect(n, Object.assign({}, r0, { x: nx, y: ny, w: Math.max(9525, W0 * nw), h: Math.max(9525, H0 * nh), rot: null }));
        }
      });
    }
    // 마우스로 끌어 자르기(PowerPoint 「자르기」 단추·그림 더블클릭과 같음): 검은 손잡이를 끌면 srcRect 가 바뀌고, Esc·Enter·다른 곳을 누르면 끝
    let cropNode = null;
    function cropMode(on) {
      if (VO && on) return;
      const n = selPic(); if (on && !n) return Fx.status("그림을 먼저 고르세요");
      cropNode = on ? n : null; drawSel();
      if (on) Fx.status("자르기 — 검은 손잡이를 끄세요 · Shift 는 가로세로 비율 유지 · Enter/Esc 로 끝");
    }
    function startCrop(e, hd) {
      const n = cropNode, h = hd.dataset.h, x = slideCtx(curPath()), r0 = rectOf(n, x); if (!r0) return;
      const sr = path(n, "blipFill/srcRect"), o = { l: num(sr, "l", 0) / 1000, t: num(sr, "t", 0) / 1000, r: num(sr, "r", 0) / 1000, b: num(sr, "b", 0) / 1000 };
      const W0 = r0.w / Math.max(0.01, 1 - (o.l + o.r) / 100), H0 = r0.h / Math.max(0.01, 1 - (o.t + o.b) / 100);
      const ox = r0.x - (o.l / 100) * W0, oy = r0.y - (o.t / 100) * H0;   // 원래 그림의 왼쪽 위
      const p0 = stagePt(e), before = snap([curPath()]); let moved = false, cur2 = o;
      drag = {
        move(ev) {
          const p = stagePt(ev), dx = p.x - p0.x, dy = p.y - p0.y; moved = true;
          const c = Object.assign({}, o), mn = 9525 * 20;
          if (/w/.test(h)) c.l = Math.min(o.l + (dx / W0) * 100, 100 - o.r - (mn / W0) * 100);
          if (/e/.test(h)) c.r = Math.min(o.r - (dx / W0) * 100, 100 - o.l - (mn / W0) * 100);
          if (/^n/.test(h)) c.t = Math.min(o.t + (dy / H0) * 100, 100 - o.b - (mn / H0) * 100);
          if (/^s/.test(h)) c.b = Math.min(o.b - (dy / H0) * 100, 100 - o.t - (mn / H0) * 100);
          cur2 = c;
          const bf = kid(n, "blipFill"); kids(bf, "srcRect").forEach((q) => q.remove());
          const at = {}; for (const k of ["l", "t", "r", "b"]) if (Math.abs(c[k]) > 0.001) at[k] = Math.round(c[k] * 1000);
          const se = mk(n.ownerDocument, "a:srcRect", at), blip = kid(bf, "blip"); if (blip) blip.after(se); else bf.insertBefore(se, bf.firstChild);
          setRect(n, Object.assign({}, r0, { x: ox + (c.l / 100) * W0, y: oy + (c.t / 100) * H0, w: Math.max(9525, W0 * (1 - (c.l + c.r) / 100)), h: Math.max(9525, H0 * (1 - (c.t + c.b) / 100)) }));
          renderStage(); drawSel();
        },
        up() { if (!moved) return; touch(curPath()); record(before); refresh(); void cur2; },
      };
    }
    function picAdjust(k, v) {
      const ns = sel.filter((n) => n.localName === "pic"); if (!ns.length) return Fx.status("그림을 먼저 고르세요");
      change([curPath()], () => {
        for (const n of ns) {
          const blip = path(n, "blipFill/blip"); if (!blip) continue; const doc = n.ownerDocument;
          const BLIP = ["alphaBiLevel", "alphaCeiling", "alphaFloor", "alphaInv", "alphaMod", "alphaModFix", "alphaRepl", "biLevel", "blur", "clrChange", "clrRepl", "duotone", "fillOverlay", "grayscl", "hsl", "lum", "tint", "extLst"];
          if (k === "reset") { kids(blip).filter((e) => ["grayscl", "lum", "biLevel", "duotone"].includes(e.localName)).forEach((e) => e.remove()); continue; }
          if (k === "gray") { const g = kid(blip, "grayscl"); if (g) g.remove(); else place(blip, mk(doc, "a:grayscl"), BLIP); continue; }
          if (k === "lum") { kids(blip, "lum").forEach((e) => e.remove()); if (v.bright || v.contrast) place(blip, mk(doc, "a:lum", { bright: v.bright ? Math.round(v.bright * 1000) : null, contrast: v.contrast ? Math.round(v.contrast * 1000) : null }), BLIP); }
        }
      });
    }
    // 그리기 쪽: 그림 효과(blip) → CSS 필터
    function blipCss(blip) {
      if (!blip) return "";
      const f = [];
      if (kid(blip, "grayscl")) f.push("grayscale(1)");
      const lum = kid(blip, "lum"); if (lum) { const br = num(lum, "bright", 0) / 100000, ct = num(lum, "contrast", 0) / 100000; if (br) f.push(`brightness(${(1 + br).toFixed(3)})`); if (ct) f.push(`contrast(${(1 + ct).toFixed(3)})`); }
      if (kid(blip, "biLevel")) f.push("grayscale(1) contrast(10)");
      return f.join(" ");
    }

    // ---------- 도형 효과(그림자 · 네온 · 반사 · 부드러운 가장자리) ----------
    const EFF_ORDER = ["blur", "fillOverlay", "glow", "innerShdw", "outerShdw", "prstShdw", "reflection", "softEdge"];
    const EFF_PRESETS = {
      shadow: [["바깥쪽 오른쪽 아래", `<a:outerShdw blurRad="50800" dist="38100" dir="2700000" algn="tl" rotWithShape="0"><a:prstClr val="black"><a:alpha val="40000"/></a:prstClr></a:outerShdw>`],
        ["바깥쪽 가운데(번짐)", `<a:outerShdw blurRad="127000" dist="0" dir="0" algn="ctr" rotWithShape="0"><a:prstClr val="black"><a:alpha val="40000"/></a:prstClr></a:outerShdw>`],
        ["원근감 아래", `<a:outerShdw blurRad="152400" dist="317500" dir="5400000" sx="90000" sy="-19000" rotWithShape="0"><a:prstClr val="black"><a:alpha val="15000"/></a:prstClr></a:outerShdw>`]],
      glow: [["강조 1 · 5pt", `<a:glow rad="63500"><a:schemeClr val="accent1"><a:satMod val="175000"/><a:alpha val="40000"/></a:schemeClr></a:glow>`],
        ["강조 2 · 11pt", `<a:glow rad="139700"><a:schemeClr val="accent2"><a:satMod val="175000"/><a:alpha val="40000"/></a:schemeClr></a:glow>`],
        ["금색 · 8pt", `<a:glow rad="101600"><a:srgbClr val="B8962E"><a:alpha val="50000"/></a:srgbClr></a:glow>`]],
      reflection: [["근접 반사 · 터치", `<a:reflection blurRad="6350" stA="50000" endA="300" endPos="55000" dir="5400000" sy="-100000" algn="bl" rotWithShape="0"/>`],
        ["전체 반사 · 4pt 떨어짐", `<a:reflection blurRad="6350" stA="50000" endA="300" endPos="90000" dist="50800" dir="5400000" sy="-100000" algn="bl" rotWithShape="0"/>`]],
      softEdge: [["2.5pt", `<a:softEdge rad="31750"/>`], ["10pt", `<a:softEdge rad="127000"/>`]],
    };
    function setEffect(kind, xml) {
      if (!sel.length) return Fx.status("먼저 도형을 고르세요");
      change([curPath()], () => {
        for (const n0 of sel) for (const n of shapesIn(n0)) {
          const pr = kid(n, "spPr"); if (!pr) continue; const doc = n.ownerDocument;
          let el = kid(pr, "effectLst");
          if (kind === "none") { if (el) el.remove(); place(pr, mk(doc, "a:effectLst"), ORDER.spPr); continue; }
          if (!el) el = place(pr, mk(doc, "a:effectLst"), ORDER.spPr);
          const tags = kind === "shadow" ? ["outerShdw", "innerShdw", "prstShdw"] : [kind];
          kids(el).filter((e) => tags.includes(e.localName)).forEach((e) => e.remove());
          if (xml) place(el, frag(doc, xml)[0], EFF_ORDER);
        }
      });
    }
    function effectMenu(anchor) {
      const sec = (t, k) => [Fx.el("div", "fx-sub", t), ...EFF_PRESETS[k].map(([n, xml]) => [n, () => setEffect(k, xml)]), [`${t} 없음`, () => setEffect(k, null)]];
      menu(anchor, [...sec("그림자", "shadow"), "-", ...sec("네온", "glow"), "-", ...sec("반사", "reflection"), "-", ...sec("부드러운 가장자리", "softEdge"), "-", ["효과 모두 지우기", () => setEffect("none")]]);
    }
    // 그리기 쪽: 효과 → CSS (그림자·네온은 drop-shadow, 반사는 -webkit-box-reflect, 부드러운 가장자리는 mask)
    function effectStyle(n, x, el, box) {
      box = box || el;
      const ef = path(n, "spPr/effectLst"); if (!ef) return;
      const f = [];
      const sh = kid(ef, "outerShdw"); if (sh) { const d = num(sh, "dist", 0) * K, dir = (num(sh, "dir", 0) / 60000) * Math.PI / 180, bl = num(sh, "blurRad", 0) * K; const c = colorOf(sh, x) || { r: 0, g: 0, b: 0, a: 0.35 }; f.push(`drop-shadow(${(d * Math.cos(dir)).toFixed(1)}px ${(d * Math.sin(dir)).toFixed(1)}px ${(bl / 2).toFixed(1)}px ${css(c)})`); }
      const gl = kid(ef, "glow"); if (gl) { const r = Math.max(1, num(gl, "rad", 0) * K); const c = colorOf(gl, x) || { r: 255, g: 215, b: 0, a: 0.5 }; f.push(`drop-shadow(0 0 ${(r / 2).toFixed(1)}px ${css(c)})`, `drop-shadow(0 0 ${(r / 2).toFixed(1)}px ${css(c)})`); }
      if (f.length) el.style.filter = f.join(" ");
      const rf = kid(ef, "reflection");
      if (rf) { const st = num(rf, "stA", 100000) / 100000, ep = num(rf, "endPos", 100000) / 1000, dist = num(rf, "dist", 0) * K; box.style.webkitBoxReflect = `below ${dist.toFixed(1)}px linear-gradient(to bottom, transparent ${Math.max(0, 100 - ep).toFixed(0)}%, rgba(0,0,0,${st.toFixed(2)}))`; }
      const se = kid(ef, "softEdge");
      if (se && el.localName === "svg") {
        // PowerPoint 와 같게 도형 윤곽(타원·둥근 모서리 포함)을 따라 바깥 rad 만큼이 투명 → 불투명으로: 알파를 rad/2 깎고 rad/2.5 흐린 뒤 원본에 씌운다
        const r = num(se, "rad", 0) * K;
        if (r > 0.2) {
          const id = "pxse" + ++gid, f = S("filter", { id, x: "-10%", y: "-10%", width: "120%", height: "120%", "color-interpolation-filters": "sRGB" });
          f.append(S("feMorphology", { in: "SourceAlpha", operator: "erode", radius: (r / 2).toFixed(2), result: "er" }), S("feGaussianBlur", { in: "er", stdDeviation: (r / 2.5).toFixed(2), result: "bl" }), S("feComposite", { in: "SourceGraphic", in2: "bl", operator: "in" }));
          defs(el).append(f);
          const g = Array.from(el.children).find((c) => c.localName === "g"); (g || el).setAttribute("filter", `url(#${id})`);
          if (box && box !== el) box.dataset.softedge = r.toFixed(1);
        }
      }
    }

    // ---------- 자동 맞춤 ----------
    const FIT_STEPS = [[100000, 0], [92500, 0], [85000, 10000], [77500, 10000], [70000, 20000], [62500, 20000], [55000, 20000], [47500, 20000], [40000, 20000], [32500, 20000], [25000, 20000]];
    function overflowOf(n) {
      const d = divOf(n), w = d && d.querySelector(".px-tx"); if (!w || !w.firstChild) return 0;
      const cs = getComputedStyle(w), avail = w.clientHeight - parseFloat(cs.paddingTop) - parseFloat(cs.paddingBottom);
      return Math.max(w.firstChild.offsetHeight, w.firstChild.scrollHeight) - avail;   // 줄어든 flex 항목이라 scrollHeight 로
    }
    // 넘치면 글자 줄이기: 실제로 그려 보며 PowerPoint 와 같은 단계(fontScale · lnSpcReduction)를 고른다
    function fitShrink(n, onlyIfNeeded) {
      const tx = kid(n, "txBody"); if (!tx) return;
      if (onlyIfNeeded) { const af0 = path(tx, "bodyPr/normAutofit"); renderStage(); if (overflowOf(n) <= 1 && !(af0 && af0.hasAttribute("fontScale"))) return; }
      const doc = n.ownerDocument; let bp = kid(tx, "bodyPr"); if (!bp) bp = tx.insertBefore(mk(doc, "a:bodyPr"), tx.firstChild);
      let af = kid(bp, "normAutofit"); if (!af) { kids(bp).filter((e) => ["spAutoFit", "noAutofit"].includes(e.localName)).forEach((e) => e.remove()); af = mk(doc, "a:normAutofit"); const p3 = kid(bp, "scene3d") || kid(bp, "sp3d") || kid(bp, "flatTx") || kid(bp, "extLst"); bp.insertBefore(af, p3 || null); }
      for (const [fs, ls] of FIT_STEPS) {
        if (fs < 100000) af.setAttribute("fontScale", fs); else af.removeAttribute("fontScale");
        if (ls) af.setAttribute("lnSpcReduction", ls); else af.removeAttribute("lnSpcReduction");
        renderStage();
        if (overflowOf(n) <= 1) break;
      }
    }
    function effAutofit(n) {
      const x = slideCtx(curPath()), ch = phChain(n, x); let af = null;
      for (const s of [ch && ch.msp, ch && ch.lsp, n]) { const bp = s && path(s, "txBody/bodyPr"); const a = bp && kids(bp).find((c) => ["normAutofit", "spAutoFit", "noAutofit"].includes(c.localName)); if (a) af = a.localName; }
      return af;
    }
    function setAutofit(kind) {
      const ns = sel.filter((n) => n.localName === "sp"); if (!ns.length) return Fx.status("글이 있는 도형을 고르세요");
      change([curPath()], () => {
        for (const n of ns) {
          let tx = kid(n, "txBody"); if (!tx) continue;
          const doc = n.ownerDocument; let bp = kid(tx, "bodyPr"); if (!bp) bp = tx.insertBefore(mk(doc, "a:bodyPr"), tx.firstChild);
          kids(bp).filter((e) => ["normAutofit", "spAutoFit", "noAutofit"].includes(e.localName)).forEach((e) => e.remove());
          if (kind === "shrink") { fitShrink(n); continue; }
          const p3 = kid(bp, "scene3d") || kid(bp, "sp3d") || kid(bp, "flatTx") || kid(bp, "extLst");
          bp.insertBefore(mk(doc, kind === "grow" ? "a:spAutoFit" : "a:noAutofit"), p3 || null);
          if (kind === "grow") {
            renderStage(); const d = divOf(n), w = d && d.querySelector(".px-tx");
            if (w && w.firstChild) { const cs = getComputedStyle(w), hpx = Math.max(w.firstChild.offsetHeight, w.firstChild.scrollHeight) + parseFloat(cs.paddingTop) + parseFloat(cs.paddingBottom); const r = rectOf(n, slideCtx(curPath())); if (r) setRect(n, Object.assign({}, r, { h: hpx / K, rot: null })); }
          }
        }
      });
    }

    // ---------- 하이퍼링크 (Ctrl+K) ----------
    function linkRel(target) {
      if (target[0] === "#") return { id: addRel(curPath(), RT("slide"), target.slice(1)), action: "ppaction://hlinksldjump" };
      if (/^ppaction:/.test(target)) return { id: "", action: target };
      return { id: addRel(curPath(), RT("hyperlink"), target, true), action: null };
    }
    function hlinkEl(doc, target) { const q = linkRel(target); const e = mk(doc, "a:hlinkClick"); e.setAttributeNS(NS.r, "r:id", q.id); if (q.action) e.setAttribute("action", q.action); return e; }
    function linkDialog() {
      if (VO) return;
      const range = editing && getSelection().rangeCount ? getSelection().getRangeAt(0).cloneRange() : null;
      if (!editing && !sel.length) return Fx.status("링크를 걸 도형이나 글자를 먼저 고르세요");
      let kind, url, sl;
      const cur0 = (() => { const d = sel[0] && divOf(sel[0]); const a = d && (d.querySelector("[data-link]") || (d.dataset.link ? d : null)); return a ? a.dataset.link : ""; })();
      dialog("하이퍼링크", (b) => {
        kind = selectEl([["url", "웹 페이지 · 파일 주소"], ["slide", "현재 문서(슬라이드)"], ["first", "첫째 슬라이드"], ["last", "마지막 슬라이드"], ["next", "다음 슬라이드"], ["prev", "이전 슬라이드"]], cur0 && cur0[0] === "#" ? "slide" : "url");
        url = inputEl("text", cur0 && cur0[0] !== "#" && !/^ppaction/.test(cur0) ? cur0 : "", { placeholder: "https://" });
        sl = selectEl(SL.map((s, i) => ["#" + s.path, `${i + 1}. ${slideTitle(s.path) || "(제목 없음)"}`]), cur0 && cur0[0] === "#" ? cur0 : null);
        const r1 = row("주소", url), r2 = row("슬라이드", sl);
        const vis = () => { r1.style.display = kind.value === "url" ? "" : "none"; r2.style.display = kind.value === "slide" ? "" : "none"; };
        kind.onchange = vis; vis();
        b.append(row("연결 대상", kind), r1, r2);
      }, [["취소"], ["링크 제거", () => applyLink("")], ["확인", () => { const v = kind.value === "url" ? url.value.trim() : kind.value === "slide" ? sl.value : { first: "ppaction://hlinkshowjump?jump=firstslide", last: "ppaction://hlinkshowjump?jump=lastslide", next: "ppaction://hlinkshowjump?jump=nextslide", prev: "ppaction://hlinkshowjump?jump=previousslide" }[kind.value]; if (!v) { Fx.status("주소를 넣으세요"); return false; } applyLink(kind.value === "url" && !/^[a-z]+:/i.test(v) ? "https://" + v : v); }, true]]);
      function applyLink(target) {
        if (editing && range && !range.collapsed) {
          editing.inner.focus(); const s = getSelection(); s.removeAllRanges(); s.addRange(range);
          editFormat("link", () => ({ link: target })); return;
        }
        if (editing) endEdit();
        change([curPath(), relsPath(curPath())], () => {
          for (const n of sel) {
            const hasTx = txBodiesOf(n).some((t) => hasText(t));
            if (hasTx) eachRPr(n, (rp, r) => { if (!r) return; kids(rp, "hlinkClick").forEach((e) => e.remove()); if (target) place(rp, hlinkEl(n.ownerDocument, target), ORDER.rPr); });
            else { const cn = path(nvOf(n), "cNvPr"); if (!cn) continue; kids(cn, "hlinkClick").forEach((e) => e.remove()); if (target) cn.insertBefore(hlinkEl(n.ownerDocument, target), cn.firstChild); }
          }
        });
      }
    }
    function slideTitle(p) { const tree = spTreeOf(D(p)); const t = kids(tree).find((n) => { const q = phOf(n); return q && (q.type === "title" || q.type === "ctrTitle"); }); return t ? Array.from(t.getElementsByTagNameNS(NS.a, "t")).map((e) => e.textContent).join("").slice(0, 40) : ""; }

    // ---------- 눈금 · 안내선 ----------
    var gridOn = false, guidesOn = false;
    const GRID = 360000 / 2;   // 0.5cm
    function drawGridBg() {
      if (!gridOn) { stage.style.backgroundImage = ""; stage.style.backgroundSize = ""; return; }
      const g = GRID * K * z;
      stage.style.backgroundImage = "linear-gradient(to right, rgba(120,120,120,.28) 1px, transparent 1px), linear-gradient(to bottom, rgba(120,120,120,.28) 1px, transparent 1px)";
      stage.style.backgroundSize = `${g}px ${g}px`;
    }
    // 안내선 — ppt/viewProps.xml 의 cSldViewPr/guideLst 에 저장(pos 단위 1/8pt = 1587.5 EMU, orient="horz" 는 가로선)
    const GU = 1587.5, VP_CT = "application/vnd.openxmlformats-officedocument.presentationml.viewProps+xml";
    const VP_ORDER = ["normalViewPr", "slideViewPr", "outlineViewPr", "notesTextViewPr", "sorterViewPr", "notesViewPr", "gridSpacing", "extLst"];
    const vpPath = () => { const q = relOf(PRES, "viewProps"); return q && D(q) ? q : null; };
    function cSldViewPr(create) {
      let vp = vpPath();
      if (!vp) { if (!create) return null; vp = "ppt/viewProps.xml"; setDoc(vp, parseXml(`<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<p:viewPr ${NSDECL}><p:normalViewPr><p:restoredLeft sz="15620"/><p:restoredTop sz="94660"/></p:normalViewPr><p:slideViewPr><p:cSldViewPr snapToGrid="0"><p:cViewPr varScale="1"><p:scale><a:sx n="100" d="100"/><a:sy n="100" d="100"/></p:scale><p:origin x="0" y="0"/></p:cViewPr><p:guideLst/></p:cSldViewPr></p:slideViewPr><p:gridSpacing cx="72008" cy="72008"/></p:viewPr>`)); addRel(PRES, RT("viewProps"), vp); addOverride(vp, VP_CT); }
      const d = D(vp), root = d.documentElement;
      let sv = kid(root, "slideViewPr"); if (!sv) { if (!create) return null; sv = place(root, mk(d, "p:slideViewPr"), VP_ORDER); }
      let cs = kid(sv, "cSldViewPr"); if (!cs) { if (!create) return null; cs = mk(d, "p:cSldViewPr"); cs.append(frag(d, `<p:cViewPr varScale="1"><p:scale><a:sx n="100" d="100"/><a:sy n="100" d="100"/></p:scale><p:origin x="0" y="0"/></p:cViewPr>`)[0]); sv.append(cs); }
      return { cs, vp, d };
    }
    function readGuides() { const q = cSldViewPr(false); return q ? kids(kid(q.cs, "guideLst"), "guide").map((g) => ({ v: attr(g, "orient", "vert") !== "horz", p: num(g, "pos", 0) * GU })) : []; }
    function writeGuides(list) {
      const q = cSldViewPr(true), { cs, d } = q;
      let gl = kid(cs, "guideLst"); if (!gl) { gl = mk(d, "p:guideLst"); const cv = kid(cs, "cViewPr"); if (cv) cv.after(gl); else cs.insertBefore(gl, cs.firstChild); }
      while (gl.firstChild) gl.firstChild.remove();
      for (const g of list) gl.append(mk(d, "p:guide", { orient: g.v ? null : "horz", pos: Math.round(g.p / GU), userDrawn: "1" }));
      cs.setAttribute("showGuides", guidesOn ? "1" : "0"); touch(q.vp);
    }
    const guideParts = () => [PRES, relsPath(PRES), CTP, vpPath() || "ppt/viewProps.xml"];
    function setGuidesOn(v) {
      guidesOn = !!v;
      change(guideParts(), () => { const g = readGuides(); writeGuides(g.length || !guidesOn ? g : [{ v: true, p: SW / 2 }, { v: false, p: SH / 2 }]); }, false);
    }
    guidesOn = (() => { try { const q = cSldViewPr(false); return !!q && attr(q.cs, "showGuides", "0") === "1" && kids(kid(q.cs, "guideLst"), "guide").length > 0; } catch { return false; } })();
    function addGuide(vert) { guidesOn = true; change(guideParts(), () => writeGuides(readGuides().concat([{ v: vert, p: vert ? SW / 2 : SH / 2 }])), false); }
    function delGuide(i) { change(guideParts(), () => { const g = readGuides(); g.splice(i, 1); writeGuides(g); }, false); }
    function drawGuides() {
      over.querySelectorAll(".px-sguide").forEach((e) => e.remove());
      if (!guidesOn) return;
      readGuides().forEach((g, i) => { const e = Fx.el("div", "px-sguide " + (g.v ? "v" : "h")); e.dataset.gi = i; e.title = "안내선 — 끌어 옮기기 · 슬라이드 밖으로 끌면 삭제 · 우클릭 메뉴"; if (g.v) e.style.left = g.p * K * z + "px"; else e.style.top = g.p * K * z + "px"; over.append(e); });
    }
    function startGuide(e, el) {
      const i = +el.dataset.gi, g0 = readGuides()[i]; if (!g0) return;
      const before = snap(guideParts()); let moved = false, pos = g0.p;
      const tip = Fx.el("div", "px-guidetip"); over.append(tip);
      drag = {
        move(ev) {
          moved = true; const p = stagePt(ev); pos = Math.round((g0.v ? p.x : p.y) / GU) * GU;
          if (g0.v) el.style.left = pos * K * z + "px"; else el.style.top = pos * K * z + "px";
          const mid = (g0.v ? SW : SH) / 2; tip.textContent = ((pos - mid) / 360000).toFixed(2) + " cm"; tip.style.left = (g0.v ? pos * K * z + 6 : 6) + "px"; tip.style.top = (g0.v ? 6 : pos * K * z + 6) + "px";
        },
        up() {
          tip.remove(); if (!moved) return;
          const out = pos < 0 || pos > (g0.v ? SW : SH);
          const g = readGuides(); if (out) g.splice(i, 1); else g[i] = { v: g0.v, p: pos };
          writeGuides(g); record(before); refresh();
          if (out) Fx.status("안내선을 지웠습니다");
        },
      };
    }
    function snapGrid(v) { return gridOn ? Math.round(v / GRID) * GRID : v; }

    // ---------- 마스터 보기 ----------
    var masterMode = false;
    function toggleMaster() {
      if (VO && !masterMode) return;
      if (editing) endEdit(); saveNotes();
      masterMode = !masterMode; rootEl.classList.toggle("px-mastermode", masterMode);
      cur = 0; sel = []; if (paneMode) { paneMode = null; renderPane(); }
      SL = slideList(); renderThumbs(); renderStage(); markThumbs(); loadNotes();
      Fx.status(masterMode ? "슬라이드 마스터 보기 — 마스터·레이아웃을 고치면 그 레이아웃을 쓰는 모든 슬라이드에 반영됩니다. 다시 누르면 기본 보기" : "기본 보기");
    }
    function masterList() {
      const out = [];
      for (const m of masterPaths()) {
        out.push({ el: null, id: "m:" + m, rid: null, path: m, hidden: false, kind: "M" });
        for (const l of kids(kid(D(m).documentElement, "sldLayoutIdLst"), "sldLayoutId")) { const r = rels(m).get(ratt(l, "id")); if (r && D(r.path)) out.push({ el: null, id: "l:" + r.path, rid: null, path: r.path, hidden: false, kind: "L" }); }
      }
      return out;
    }
    const masterBlock = (what) => { if (!masterMode) return false; Fx.status(`마스터 보기에서는 ${what} 할 수 없습니다 — 「마스터 보기」를 다시 눌러 기본 보기로`); return true; };
    // 마스터 보기: 레이아웃 삽입 · 복제 · 삭제 · 이름 바꾸기, 개체 틀 삽입
    const CT_LAYOUT = "application/vnd.openxmlformats-officedocument.presentationml.slideLayout+xml";
    const masterOf = (p) => (/slideMaster/.test(p) ? p : relOf(p, "slideMaster"));
    function nextLayoutId() {
      let mx = 2147483647;
      for (const m of kids(kid(presRoot(), "sldMasterIdLst"), "sldMasterId")) mx = Math.max(mx, num(m, "id", 0));
      for (const m of masterPaths()) for (const l of kids(kid(D(m).documentElement, "sldLayoutIdLst"), "sldLayoutId")) mx = Math.max(mx, num(l, "id", 0));
      return mx + 1;
    }
    function layoutUsers(lp) { const out = []; for (const s of kids(kid(presRoot(), "sldIdLst"), "sldId")) { const r = rels(PRES).get(ratt(s, "id")); if (r && D(r.path) && relOf(r.path, "slideLayout") === lp) out.push(r.path); } return out; }
    function addLayoutPart(xml, relsXml, mas, afterLp) {
      const np = nextName("ppt/slideLayouts/slideLayout", ".xml");
      setDoc(np, parseXml(xml)); setDoc(relsPath(np), parseXml(relsXml || `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="${NS.pr}"><Relationship Id="rId1" Type="${RT("slideMaster")}" Target="${relTarget(np, mas)}"/></Relationships>`));
      addOverride(np, CT_LAYOUT);
      const rid = addRel(mas, RT("slideLayout"), np), mr = D(mas).documentElement;
      const lst = kid(mr, "sldLayoutIdLst") || place(mr, mk(D(mas), "p:sldLayoutIdLst"), ["cSld", "clrMap", "sldLayoutIdLst", "transition", "timing", "hf", "txStyles", "extLst"]);
      const e = mk(D(mas), "p:sldLayoutId", { id: nextLayoutId(), "r:id": rid });
      const ref = afterLp && kids(lst, "sldLayoutId").find((q) => (rels(mas).get(ratt(q, "id")) || {}).path === afterLp);
      if (ref) ref.after(e); else lst.append(e);
      touch(mas); return np;
    }
    const layoutParts = (extra) => { const probe = nextName("ppt/slideLayouts/slideLayout", ".xml"); return presParts().concat(masterPaths(), masterPaths().map(relsPath), [probe, relsPath(probe)], extra || []); };
    function addLayout(name) {
      const s = SL[cur]; const mas = s ? masterOf(s.path) : masterPaths()[0]; if (!mas) return;
      const before = snap(layoutParts());
      const mt = spTreeOf(D(mas)); let id = 1, sps = "";
      for (const n of kids(mt)) {
        const ph = phOf(n); if (!ph || !["title", "dt", "ftr", "sldNum"].includes(ph.type)) continue;
        const at = [`type="${ph.type}"`]; if (ph.type !== "title") at.push(`sz="${ph.type === "sldNum" || ph.type === "dt" ? "quarter" : "quarter"}"`, `idx="${{ dt: 10, ftr: 11, sldNum: 12 }[ph.type]}"`);
        const tx = ph.type === "title" ? `<a:p><a:r><a:rPr lang="ko-KR" altLang="en-US"/><a:t>마스터 제목 스타일 편집</a:t></a:r><a:endParaRPr lang="ko-KR" altLang="en-US"/></a:p>` : ph.type === "sldNum" ? `<a:p><a:fld id="${newGuid()}" type="slidenum"><a:rPr lang="ko-KR" altLang="en-US"/><a:t>‹#›</a:t></a:fld><a:endParaRPr lang="ko-KR" altLang="en-US"/></a:p>` : `<a:p><a:endParaRPr lang="ko-KR" altLang="en-US"/></a:p>`;
        sps += `<p:sp><p:nvSpPr><p:cNvPr id="${++id}" name="${esc(attr(path(nvOf(n), "cNvPr"), "name", ph.type))}"/><p:cNvSpPr><a:spLocks noGrp="1"/></p:cNvSpPr><p:nvPr><p:ph ${at.join(" ")}/></p:nvPr></p:nvSpPr><p:spPr/><p:txBody><a:bodyPr/><a:lstStyle/>${tx}</p:txBody></p:sp>`;
      }
      const xml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><p:sldLayout ${NSDECL} preserve="1" userDrawn="1"><p:cSld name="${esc(name || "사용자 지정 레이아웃")}"><p:spTree><p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/><a:chOff x="0" y="0"/><a:chExt cx="0" cy="0"/></a:xfrm></p:grpSpPr>${sps}</p:spTree></p:cSld><p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr></p:sldLayout>`;
      const np = addLayoutPart(xml, null, mas, s && s.kind === "L" ? s.path : null);
      record(before); SL = slideList(); cur = Math.max(0, SL.findIndex((q) => q.path === np)); sel = []; refresh(true);
      Fx.status("레이아웃을 넣었습니다 — 「개체 틀 삽입」으로 자리를 더하세요");
      return np;
    }
    function dupLayout(i) {
      const s = SL[i]; if (!s || s.kind !== "L") return Fx.status("레이아웃을 고르세요(마스터는 복제할 수 없습니다)");
      const mas = masterOf(s.path), before = snap(layoutParts());
      const d = parseXml(partStr(s.path)), root = d.documentElement; root.removeAttribute("type"); root.setAttribute("preserve", "1"); root.setAttribute("userDrawn", "1");
      const cs = kid(root, "cSld"); cs.setAttribute("name", "1_" + (attr(cs, "name", "") || "레이아웃"));
      const rd = parseXml(partStr(relsPath(s.path)) || `<Relationships xmlns="${NS.pr}"/>`), probe = nextName("ppt/slideLayouts/slideLayout", ".xml");
      for (const r of kids(rd.documentElement, "Relationship")) if (r.getAttribute("TargetMode") !== "External") r.setAttribute("Target", relTarget(probe, resolve(s.path, r.getAttribute("Target"))));
      const np = addLayoutPart(ser(d), ser(rd), mas, s.path);
      record(before); SL = slideList(); cur = Math.max(0, SL.findIndex((q) => q.path === np)); sel = []; refresh(true);
      return np;
    }
    function delLayout(i) {
      const s = SL[i]; if (!s || s.kind !== "L") return Fx.status("마스터는 지울 수 없습니다 — 레이아웃을 고르세요");
      const users = layoutUsers(s.path); if (users.length) return Fx.status(`이 레이아웃은 슬라이드 ${users.length}장이 쓰고 있어 지울 수 없습니다`);
      const mas = masterOf(s.path), before = snap(layoutParts([s.path, relsPath(s.path)]));
      const rid = [...rels(mas).values()].find((r) => r.path === s.path);
      if (rid) { for (const l of kids(kid(D(mas).documentElement, "sldLayoutIdLst"), "sldLayoutId")) if (ratt(l, "id") === rid.id) l.remove(); delRel(mas, rid.id); touch(mas); }
      delPart(s.path); delPart(relsPath(s.path)); delOverride(s.path);
      record(before); SL = slideList(); cur = Math.min(i, SL.length - 1); sel = []; refresh(true);
      Fx.status("레이아웃을 지웠습니다");
    }
    async function renameLayout(i) {
      const s = SL[i]; if (!s) return;
      const cs = kid(D(s.path).documentElement, "cSld"); const v = await askText(s.kind === "M" ? "마스터 이름 바꾸기" : "레이아웃 이름 바꾸기", "이름", attr(cs, "name", ""));
      if (v == null) return; change([s.path], () => cs.setAttribute("name", v)); renderThumbs(); markThumbs();
    }
    const PH_KINDS = [["콘텐츠", null, "텍스트를 입력하십시오"], ["텍스트", "body", "텍스트를 입력하십시오"], ["그림", "pic", "그림"], ["차트", "chart", "차트"], ["표", "tbl", "표"], ["SmartArt", "dgm", "SmartArt 그래픽"], ["미디어", "media", "미디어"], ["온라인 그림", "clipArt", "온라인 그림"]];
    function insertPlaceholder(kind) {
      const s = SL[cur]; if (!masterMode || !s || s.kind !== "L") return Fx.status("마스터 보기에서 레이아웃을 고른 뒤 개체 틀을 넣으세요");
      const q = PH_KINDS.find((k) => k[1] === kind || k[0] === kind) || PH_KINDS[0];
      const tree = spTreeOf(D(s.path)); let idx = 12; for (const n of kids(tree)) { const ph = phOf(n); if (ph) idx = Math.max(idx, num(ph.el, "idx", 0)); }
      const w = Math.round(SW * 0.5), h = Math.round(SH * 0.4), x = Math.round((SW - w) / 2), y = Math.round((SH - h) / 2);
      const at = (q[1] ? `type="${q[1]}" ` : "") + `idx="${idx + 1}"` + (q[1] === "body" ? ` sz="quarter"` : "");
      const lvl = q[1] && q[1] !== "body" ? `<a:p><a:r><a:rPr lang="ko-KR" altLang="en-US"/><a:t>${q[2]}</a:t></a:r></a:p>` : `<a:p><a:pPr lvl="0"/><a:r><a:rPr lang="ko-KR" altLang="en-US"/><a:t>마스터 텍스트 스타일을 편집합니다</a:t></a:r></a:p><a:p><a:pPr lvl="1"/><a:r><a:rPr lang="ko-KR" altLang="en-US"/><a:t>둘째 수준</a:t></a:r></a:p>`;
      insertXml((id) => `<p:sp ${NSDECL}><p:nvSpPr><p:cNvPr id="${id}" name="${esc(q[0])} 개체 틀 ${id - 1}"/><p:cNvSpPr><a:spLocks noGrp="1"/></p:cNvSpPr><p:nvPr><p:ph ${at}/></p:nvPr></p:nvSpPr><p:spPr><a:xfrm><a:off x="${x}" y="${y}"/><a:ext cx="${w}" cy="${h}"/></a:xfrm></p:spPr><p:txBody><a:bodyPr/><a:lstStyle/>${lvl}</p:txBody></p:sp>`);
    }
    function masterMenuItems() {
      const s = SL[cur], isL = s && s.kind === "L";
      return [["레이아웃 삽입", () => addLayout()], isL && ["레이아웃 복제", () => dupLayout(cur)], isL && ["레이아웃 삭제", () => delLayout(cur), "Delete"], ["이름 바꾸기…", () => renameLayout(cur)], "-",
        Fx.el("div", "fx-sub", "개체 틀 삽입" + (isL ? "" : " (레이아웃에서)")), ...(isL ? PH_KINDS.map((k) => [k[0], () => insertPlaceholder(k[1] || k[0])]) : []), "-", ["마스터 보기 닫기", toggleMaster]];
    }

    // ---------- 찾기 (다음 찾기 · Ctrl+F) ----------
    let findPos = null;
    function findNext(q) {
      if (!q) return 0;
      if (editing) endEdit();
      const lc = q.toLowerCase(), N = SL.length;
      const order = [];
      for (let k = 0; k <= N; k++) { const i = (cur + k) % N; const tree = spTreeOf(D(SL[i].path)); kids(tree).forEach((n, j) => order.push({ i, j, n })); }
      let start = 0;
      if (findPos && findPos.i === cur) { const at = order.findIndex((o) => o.i === findPos.i && o.j === findPos.j); start = at >= 0 ? at + 1 : 0; }
      for (let k = start; k < order.length; k++) {
        const o = order[k];
        const t = Array.from(o.n.getElementsByTagNameNS(NS.a, "t")).map((e) => e.textContent).join("\n").toLowerCase();
        if (t.includes(lc)) { findPos = { i: o.i, j: o.j }; if (o.i !== cur) go(o.i); sel = [o.n]; drawSel(); updateTools(); Fx.status(`「${q}」 찾음 — 슬라이드 ${o.i + 1}`); return 1; }
      }
      findPos = null; Fx.status(`「${q}」 을(를) 찾지 못했습니다`); return 0;
    }

    // ---------- 그림 글머리 기호 · 맞춤법 ----------
    // 그림 글머리(buBlip)는 renderParas 에서 그림으로 그린다. 맞춤법 검사는 하지 않는다: 오프라인 한국어 사전이 없고, VS Code 웹뷰의 브라우저 맞춤법도 꺼져 있다.

    // ---------- 조절점(노란 손잡이) ----------
    // prst → [[avName, 축, 위치(w,h,m,v)→[x,y], 값(w,h,m,px,py)→v(0~1 단위), 최소, 최대]]
    const ADJ = {
      roundRect: [["adj", (w, h, m, v) => [m * v, 0], (w, h, m, px) => px / m, 0, 0.5]],
      snip1Rect: [["adj", (w, h, m, v) => [w - m * v, 0], (w, h, m, px) => (w - px) / m, 0, 0.5]],
      triangle: [["adj", (w, h, m, v) => [w * v, 0], (w, h, m, px) => px / w, 0, 1]],
      parallelogram: [["adj", (w, h, m, v) => [m * v, 0], (w, h, m, px) => px / m, 0, (w, h, m) => w / m]],
      trapezoid: [["adj", (w, h, m, v) => [m * v, 0], (w, h, m, px) => px / m, 0, (w, h, m) => w / m / 2]],
      hexagon: [["adj", (w, h, m, v) => [m * v, 0], (w, h, m, px) => px / m, 0, (w, h, m) => w / m / 2]],
      octagon: [["adj", (w, h, m, v) => [m * v, 0], (w, h, m, px) => px / m, 0, 0.5]],
      plus: [["adj", (w, h, m, v) => [m * v, 0], (w, h, m, px) => px / m, 0, 0.5]],
      frame: [["adj1", (w, h, m, v) => [m * v, 0], (w, h, m, px) => px / m, 0, 0.5]],
      donut: [["adj", (w, h, m, v) => [m * v, h / 2], (w, h, m, px) => px / m, 0, 0.5]],
      can: [["adj", (w, h, m, v) => [w / 2, m * v], (w, h, m, px, py) => py / m, 0, (w, h, m) => h / m]],
      chevron: [["adj", (w, h, m, v) => [w - m * v, 0], (w, h, m, px) => (w - px) / m, 0, (w, h, m) => w / m]],
      homePlate: [["adj", (w, h, m, v) => [w - m * v, 0], (w, h, m, px) => (w - px) / m, 0, (w, h, m) => w / m]],
      rightArrow: [["adj1", (w, h, m, v) => [0, h / 2 - h * v / 2], (w, h, m, px, py) => (h - 2 * py) / h, 0, 1], ["adj2", (w, h, m, v) => [w - m * v, 0], (w, h, m, px) => (w - px) / m, 0, (w, h, m) => w / m]],
      leftArrow: [["adj1", (w, h, m, v) => [w, h / 2 - h * v / 2], (w, h, m, px, py) => (h - 2 * py) / h, 0, 1], ["adj2", (w, h, m, v) => [m * v, 0], (w, h, m, px) => px / m, 0, (w, h, m) => w / m]],
      upArrow: [["adj1", (w, h, m, v) => [w / 2 - w * v / 2, h], (w, h, m, px) => (w - 2 * px) / w, 0, 1], ["adj2", (w, h, m, v) => [0, m * v], (w, h, m, px, py) => py / m, 0, (w, h, m) => h / m]],
      downArrow: [["adj1", (w, h, m, v) => [w / 2 - w * v / 2, 0], (w, h, m, px) => (w - 2 * px) / w, 0, 1], ["adj2", (w, h, m, v) => [0, h - m * v], (w, h, m, px, py) => (h - py) / m, 0, (w, h, m) => h / m]],
    };
    const ADJ_DEF = { roundRect: { adj: 16667 }, snip1Rect: { adj: 16667 }, triangle: { adj: 50000 }, parallelogram: { adj: 25000 }, trapezoid: { adj: 25000 }, hexagon: { adj: 25000 }, octagon: { adj: 29289 }, plus: { adj: 25000 }, frame: { adj1: 12500 }, donut: { adj: 25000 }, can: { adj: 25000 }, chevron: { adj: 50000 }, homePlate: { adj: 50000 } };
    for (const k of ["rightArrow", "leftArrow", "upArrow", "downArrow"]) ADJ_DEF[k] = { adj1: 50000, adj2: 50000 };
    // 표에 없는 도형은 일반 방법: 조절값을 조금 바꿔 가장 많이 움직이는 꼭짓점을 손잡이로, 끌면 그 꼭짓점이 마우스에 가장 가까운 값을 찾는다
    function pathPts(d) {
      const out = []; let x = 0, y = 0, sx = 0, sy = 0;
      const re = /([MLHVCSQTAZmlhvcsqtaz])([^MLHVCSQTAZmlhvcsqtaz]*)/g; let m;
      while ((m = re.exec(d))) {
        const c = m[1], a = (m[2].match(/-?\d*\.?\d+(?:e-?\d+)?/gi) || []).map(Number), C = c.toUpperCase(), rel = c !== C;
        const step = { M: 2, L: 2, H: 1, V: 1, C: 6, S: 4, Q: 4, T: 2, A: 7, Z: 0 }[C];
        if (C === "Z") { x = sx; y = sy; continue; }
        for (let i = 0; i + step <= a.length; i += step) {
          const q = a.slice(i, i + step);
          if (C === "H") x = (rel ? x : 0) + q[0]; else if (C === "V") y = (rel ? y : 0) + q[0];
          else { const nx = q[step - 2], ny = q[step - 1]; x = (rel ? x : 0) + nx; y = (rel ? y : 0) + ny; }
          if (C === "M" && i === 0) { sx = x; sy = y; }
          out.push([x, y]);
        }
      }
      return out;
    }
    // 첫 조절값 이름이 adj1 인 도형(ECMA-376 presetShapeDefinitions: 조절값이 둘 이상이거나 frame·math* 처럼 adj1 로 시작). 별·round1Rect 등 나머지는 adj
    const ADJ_NAME1 = new Set(["frame", "mathPlus", "mathMinus", "mathMultiply", "mathDivide", "mathEqual", "mathNotEqual", "round2SameRect", "snip2SameRect", "snipRoundRect", "round2DiagRect", "snip2DiagRect", "leftRightArrow", "upDownArrow", "rightArrow", "leftArrow", "upArrow", "downArrow", "notchedRightArrow", "stripedRightArrow", "wedgeRectCallout", "wedgeRoundRectCallout", "wedgeEllipseCallout", "cloudCallout", "callout1", "callout2", "callout3", "borderCallout1", "borderCallout2", "borderCallout3", "accentCallout1", "accentCallout2", "accentCallout3", "accentBorderCallout1", "pie", "arc", "chord", "blockArc", "halfFrame", "corner", "leftBrace", "rightBrace", "ribbon", "ribbon2", "ellipseRibbon", "ellipseRibbon2", "wave", "doubleWave", "gear6", "gear9", "quadArrow", "bentArrow", "uturnArrow", "circularArrow", "leftCircularArrow", "curvedRightArrow", "curvedLeftArrow", "curvedUpArrow", "curvedDownArrow", "leftRightUpArrow", "bentUpArrow", "leftUpArrow", "rightArrowCallout", "leftArrowCallout", "upArrowCallout", "downArrowCallout", "leftRightArrowCallout", "upDownArrowCallout", "quadArrowCallout", "swooshArrow"]);
    function adjSpecs(n, w, h) {
      const g = geomOf(n); if (g.cust || !g.prst) return [];
      const m = Math.min(w, h);
      if (ADJ[g.prst]) {
        const av = Object.assign({}, ADJ_DEF[g.prst]); for (const k in g.av) av[k] = g.av[k];
        if (g.av.adj1 == null && g.av.adj != null && av.adj1 != null && ADJ[g.prst][0][0] === "adj1") av.adj1 = g.av.adj;
        return ADJ[g.prst].map(([name, pos, val, lo, hi]) => ({ name, v: (av[name] != null ? av[name] : 50000) / 100000, pt: (v) => pos(w, h, m, v), solve: (lx, ly) => Math.max(lo, Math.min(typeof hi === "function" ? hi(w, h, m) : hi, val(w, h, m, lx, ly))) }));
      }
      // FxShape 가 그 도형에서 읽는 조절값(번호 · 기본값)을 알아낸다
      const used = new Map(); try { window.FxShape.path(g.prst, 100, 100, (i, d) => { if (!used.has(i)) used.set(i, d); return d / 100000; }); } catch { return []; }
      if (!used.size || !window.FxShape.PRST[g.prst]) return [];
      const keyOf = (i) => (i === 0 ? (g.av.adj != null ? "adj" : g.av.adj1 != null ? "adj1" : used.size === 1 && !ADJ_NAME1.has(g.prst) ? "adj" : "adj1") : "adj" + (i + 1));
      const vals = new Map([...used].map(([i, d]) => [i, (g.av[keyOf(i)] != null ? g.av[keyOf(i)] : i === 0 && g.av.adj != null ? g.av.adj : d) / 100000]));
      const ptsAt = (i, v) => { const vv = new Map(vals); vv.set(i, v); return pathPts(window.FxShape.path(g.prst, w, h, (k, d) => (vv.has(k) ? vv.get(k) : d / 100000))); };
      const out = [];
      for (const [i, d] of used) {
        const v = vals.get(i), p0 = ptsAt(i, v); let p1 = ptsAt(i, v + 0.05); if (p1.length !== p0.length) p1 = ptsAt(i, v - 0.05);
        if (p1.length !== p0.length || !p0.length) continue;
        let k = -1, best = 1e-6; p0.forEach((q, j) => { const dd = Math.hypot(q[0] - p1[j][0], q[1] - p1[j][1]); if (dd > best) { best = dd; k = j; } });
        if (k < 0) continue;
        const lo = d < 0 ? -1.5 : 0, hi = d < 0 ? 1.5 : Math.max(1, (d / 100000) * 2);
        out.push({ name: keyOf(i), v, pt: (vv) => { const q = ptsAt(i, vv); return q[k] || p0[k]; },
          solve(lx, ly) { let bv = v, bd = Infinity; const tryV = (vv) => { const q = ptsAt(i, vv)[k]; if (!q) return; const dd = Math.hypot(q[0] - lx, q[1] - ly); if (dd < bd) { bd = dd; bv = vv; } };
            for (let s = 0; s <= 60; s++) tryV(lo + ((hi - lo) * s) / 60); const st = (hi - lo) / 60; for (let s = -10; s <= 10; s++) tryV(Math.max(lo, Math.min(hi, bv + (st * s) / 10))); return bv; } });
      }
      return out;
    }
    function adjHandles(box, n, r) {
      const w = r.w * K * z, h = r.h * K * z; if (Math.min(w, h) < 4) return;
      adjSpecs(n, w, h).forEach((s, i) => {
        let [px, py] = s.pt(s.v); if (r.flipH) px = w - px; if (r.flipV) py = h - py;   // 선택 상자는 이미 회전돼 있어 반전만 맞춘다
        const e = Fx.el("div", "px-adj"); e.dataset.adj = i; e.title = "모양 조절"; e.style.left = px + "px"; e.style.top = py + "px"; box.append(e);
      });
    }
    function startAdj(e, hd) {
      const n = sel[0], x = slideCtx(curPath()), r0 = rectOf(n, x); if (!r0) return;
      const spec = adjSpecs(n, r0.w, r0.h)[+hd.dataset.adj]; if (!spec) return;
      const before = snap([curPath()]);
      const cx = r0.x + r0.w / 2, cy = r0.y + r0.h / 2, th = (r0.rot * Math.PI) / 180, cos = Math.cos(th), sin = Math.sin(th);
      const w = r0.w, h = r0.h;
      let moved = false, raf = 0;
      drag = {
        move(ev) {
          moved = true;
          const p = stagePt(ev), dx = p.x - cx, dy = p.y - cy;
          let lx = dx * cos + dy * sin + w / 2, ly = -dx * sin + dy * cos + h / 2;
          if (r0.flipH) lx = w - lx; if (r0.flipV) ly = h - ly;
          const v = spec.solve(lx, ly);
          const pg = path(n, "spPr/prstGeom"); if (!pg) return; let al = kid(pg, "avLst"); if (!al) { al = mk(n.ownerDocument, "a:avLst"); pg.append(al); }
          let gd = kids(al, "gd").find((q) => q.getAttribute("name") === spec.name);
          if (!gd) { gd = mk(n.ownerDocument, "a:gd", { name: spec.name, fmla: "" }); al.append(gd); }
          gd.setAttribute("fmla", "val " + Math.round(v * 100000));
          cancelAnimationFrame(raf); raf = requestAnimationFrame(() => { renderStage(); });
        },
        up() { cancelAnimationFrame(raf); if (moved) { record(before); refresh(); } },
      };
    }

    // ---------- 도구 줄(디자인 · 서식 · 보기) ----------
    const gM = Fx.el("div", "fx-group");
    bar.insertBefore(gM, bar.lastElementChild);
    const bDesign = btn(gM, "디자인 ▾", () => menu(bDesign, [
      ["슬라이드 크기…", sizeDialog], ["와이드스크린 (16:9)", () => setSlideSize(12192000, 6858000)], ["표준 (4:3)", () => setSlideSize(9144000, 6858000)], "-",
      ["배경 서식…", bgDialog], ["배경 원래대로 (이 슬라이드)", () => setBackground("reset", null, false)], "-",
      Fx.el("div", "fx-sub", "테마 색"), ...THEME_COLORS.map(([nm, v]) => { const it = [nm, () => setThemeColors(nm, v)]; return it; }), "-",
      Fx.el("div", "fx-sub", "테마 글꼴"), ...THEME_FONTS.map((q) => [q[0], () => setThemeFonts(q)]), "-",
      ["머리글/바닥글…", hfDialog],
    ], (m) => {
      // 테마 색 이름 옆에 견본
      Array.from(m.querySelectorAll(".fx-item")).forEach((it) => { const t = THEME_COLORS.find((q) => q[0] === it.firstChild.textContent); if (!t) return; const sw = Fx.el("span", "px-thsw"); t[1].slice(4, 10).forEach((c) => { const i = Fx.el("i"); i.style.background = "#" + c; sw.append(i); }); it.append(sw); });
    }), "디자인 — 슬라이드 크기 · 배경 · 테마 색/글꼴 · 머리글/바닥글", "px-menubtn");
    const bFmt = btn(gM, "서식 ▾", () => {
      const n = sel[0], pic = selPic(), tbl = n && n.localName === "graphicFrame" && path(n, "graphic/graphicData/tbl"), sp = n && n.localName === "sp";
      menu(bFmt, [
        Fx.el("div", "fx-sub", "도형"), ["효과 (그림자 · 네온 · 반사) ▸", () => effectMenu(bFmt)], ["하이퍼링크…", linkDialog, "Ctrl+K"],
        sp && Fx.el("div", "fx-sub", "자동 맞춤"), sp && ["넘치면 글자 줄이기", () => setAutofit("shrink")], sp && ["도형을 텍스트 크기에 맞추기", () => setAutofit("grow")], sp && ["자동 맞춤 안 함", () => setAutofit("none")],
        pic && Fx.el("div", "fx-sub", "그림"), pic && ["자르기 (마우스로 끌기)", () => cropMode(true)], pic && ["자르기 (숫자)…", cropDialog], pic && ["회색조 켜기/끄기", () => picAdjust("gray")], pic && ["밝게 +20%", () => picAdjust("lum", { bright: 20 })], pic && ["어둡게 −20%", () => picAdjust("lum", { bright: -20 })], pic && ["대비 +20%", () => picAdjust("lum", { contrast: 20 })], pic && ["그림 원래대로", () => picAdjust("reset")],
        tbl && Fx.el("div", "fx-sub", "표 (고른 칸)"), tbl && ["칸 음영 ▸", () => colorMenu(bFmt, "채우기 없음", (h) => cellFill(h))], tbl && ["테두리 ▸", () => borderMenu(bFmt)],
      ]);
    }, "서식 — 효과 · 자동 맞춤 · 그림 자르기/보정 · 표 칸 음영/테두리 · 하이퍼링크", "px-menubtn");
    const bView = btn(gM, "보기 ▾", () => menu(bView, [
      [(masterMode ? "✓ " : "") + "슬라이드 마스터", toggleMaster], ...(masterMode ? [["마스터 · 레이아웃 작업 ▸", () => menu(bView, masterMenuItems())]] : []), "-",
      [(gridOn ? "✓ " : "") + "눈금선 (0.5cm · 맞춰 붙기)", () => { gridOn = !gridOn; drawGridBg(); }],
      [(guidesOn ? "✓ " : "") + "안내선 보기", () => setGuidesOn(!guidesOn)], ["세로 안내선 추가", () => addGuide(true)], ["가로 안내선 추가", () => addGuide(false)],
      "-", ["구역 추가 (이 슬라이드부터)", () => addSection(cur)],
      "-", ["맞춤법 검사… (F7)", () => spellDialog()], [(SP.on ? "✓ " : "") + "입력할 때 맞춤법 표시", () => spellToggle()],
    ]), "보기 — 슬라이드 마스터 · 눈금선 · 안내선 · 구역", "px-menubtn");
    // 찾기 막대에 「다음 찾기」
    const frGroup = bar.lastElementChild, frFind = frIn[0];
    if (frGroup && frFind) { const nb = Fx.el("button", "fx-btn", "다음 찾기"); nb.title = "다음 찾기 (Ctrl+F 로 찾을 글자 칸, Enter 로 다음)"; nb.onclick = () => findNext(frFind.value); frGroup.insertBefore(nb, frGroup.children[1] || null); frFind.addEventListener("keydown", (e) => { if (e.key === "Enter") { e.preventDefault(); findNext(frFind.value); } }); }

    // 「다크 테마/화이트 테마」(pptx 는 종이가 아니라 이 이름) — pptx 는 반전하지 않고 슬라이드만 살짝 어둡게(색·디자인 그대로). 열 때는 늘 밝게, 다른 형식 설정과 따로
    { const topEl = document.getElementById("top");
      if (topEl) { const pb = Fx.el("button", "fx-paperbtn px-paperbtn"); pb.type = "button";
        const setP = (on) => { document.body.classList.toggle("px-dim", on); pb.dataset.paper = on ? "1" : "0"; pb.textContent = on ? "☀ 화이트 테마" : "☾ 다크 테마"; pb.title = on ? "슬라이드를 원래 밝기로 봅니다" : "슬라이드를 살짝 어둡게 봅니다(색·디자인은 그대로, 쇼·저장·인쇄는 원래 색)"; };
        pb.onclick = () => setP(!document.body.classList.contains("px-dim")); setP(false); topEl.append(pb); } }
    // ---------- 보기 전용(한장 뷰어) ----------
    // 도구 줄: 쇼 · 발표자 보기 · PDF·인쇄 · 노트 · 확대/축소/맞춤 · 찾기(다음 찾기)만 남기고 나머지는 숨긴다
    if (VO) {
      const keep = new Set(["슬라이드 쇼", "발표자 보기", "PDF·인쇄 ▾", "노트", "−", "+", "맞춤", "다음 찾기"]);
      for (const g of Array.from(bar.querySelectorAll(".fx-group"))) {
        let any = false;
        for (const c of Array.from(g.children)) {
          const ok = c === zoomLab || c === frFind || (c.tagName === "BUTTON" && keep.has(c.textContent.trim()));
          if (ok) any = true; else c.hidden = true, c.style.display = "none";
        }
        if (!any) g.hidden = true, g.style.display = "none";
      }
      if (frFind) frFind.placeholder = "찾을 글자 (Enter)";
      rootEl.classList.add("px-vo");
    }
    function voCopyText() { const s = getSelection(); return s && s.rangeCount && !s.isCollapsed && (stage.contains(s.anchorNode) || notesBox.contains(s.anchorNode)) ? s.toString() : ""; }
    function voMenu(e) {
      const txt = voCopyText();
      menu({ x: e.clientX, y: e.clientY }, [
        txt && ["복사", () => { try { navigator.clipboard.writeText(txt).catch(() => document.execCommand("copy")); } catch { document.execCommand("copy"); } }, "Ctrl+C"], txt && "-",
        ["슬라이드 쇼 (처음부터)", () => slideShow(0), "F5"], ["현재 슬라이드부터 쇼", () => slideShow(cur), "Shift+F5"], ["발표자 보기", () => slideShow(cur, { presenter: true }), "Alt+F5"],
        typeof Fx.exportPdf === "function" && "-", typeof Fx.exportPdf === "function" && ["PDF 로 내보내기 (슬라이드 전체)", () => exportPdf("slides")],
      ]);
    }
    // 키: 이동(PageUp/Down · 화살표 · Home/End) · 찾기 · 쇼 · 확대만. 복사(Ctrl+C)·모두 고르기(Ctrl+A)는 브라우저 기본.
    function voKey(e, ctrl, k) {
      const lk = k.toLowerCase();
      if (ctrl && (lk === "c" || lk === "a")) return;
      if (ctrl && lk === "f") { e.preventDefault(); if (frFind) { frFind.focus(); frFind.select(); } return; }
      if (k === "F5") { e.preventDefault(); if (e.altKey) slideShow(cur, { presenter: true }); else slideShow(e.shiftKey ? cur : 0); return; }
      if (ctrl && (k === "+" || k === "=")) { e.preventDefault(); setZoom(z * 1.2); return; }
      if (ctrl && k === "-") { e.preventDefault(); setZoom(z / 1.2); return; }
      if (ctrl && k === "0") { e.preventDefault(); setZoom("fit"); return; }
      if (k === "PageDown" || k === "ArrowDown" || k === "ArrowRight" || (k === " " && !ctrl)) { e.preventDefault(); go(cur + 1); return; }
      if (k === "PageUp" || k === "ArrowUp" || k === "ArrowLeft") { e.preventDefault(); go(cur - 1); return; }
      if (k === "Home") { e.preventDefault(); go(0); return; }
      if (k === "End") { e.preventDefault(); go(SL.length - 1); return; }
      if (k === "Escape") { closeMenu(); return; }
      // 그 밖의 키(글자 · Delete · Backspace · Enter · Ctrl+V/X/D/Z/Y/B/I/U …)는 아무 일도 하지 않는다
      if (ctrl || k.length === 1 || k === "Delete" || k === "Backspace" || k === "Enter" || k === "Tab" || k === "Process") e.preventDefault();
    }

    // ---------- AI로 만들기(공용 FxAI 창) ----------
    // kind "slide": selection = 편집 중 고른 글 또는 고른 글상자의 글, context = 모든 슬라이드 글.
    // insert: 편집 중이면 커서 자리(바꾸기면 고른 글)에, 글상자만 골랐으면 그 상자 끝에(바꾸기면 상자 글 전체를), 아무것도 안 골랐으면 새 글상자. 표 모양(모든 줄에 탭)이면 표로.
    function paraTexts(n) { const out = []; for (const tx of txBodiesOf(n)) for (const p of kids(tx, "p")) out.push(kids(p).map((c) => (c.localName === "br" ? "\n" : RUNLIKE(c) && kid(c, "t") ? kid(c, "t").textContent : "")).join("")); return out; }
    function allSlidesText() {
      return SL.map((s, i) => { const tree = spTreeOf(D(s.path)); const lines = []; for (const n of kids(tree)) for (const t of paraTexts(n)) if (t.trim()) lines.push(t); return `[슬라이드 ${i + 1}]\n` + lines.join("\n"); }).join("\n\n");
    }
    const aiLines = (text) => String(text).replace(/\r\n?/g, "\n").split("\n").map((l) => l.replace(/\s+$/, "")).filter((l) => l.trim());
    const isTableText = (text) => { const ls = aiLines(text); return ls.length > 1 && ls.every((l) => l.includes("\t")); };
    // 줄 하나 → a:p (「- 」·「1. 」은 진짜 글머리로). base = 서식을 따를 문단
    function aiPara(doc, line, base) {
      const p = mk(doc, "a:p"), bpr = base && kid(base, "pPr"), brp = base && (kids(base).filter(RUNLIKE).map((r) => kid(r, "rPr")).find(Boolean) || kid(base, "endParaRPr"));
      const pPr = bpr ? bpr.cloneNode(true) : mk(doc, "a:pPr");
      let t = line; const mB = /^\s*[-•*]\s+(.*)$/.exec(line), mN = /^\s*(\d+)[.)]\s+(.*)$/.exec(line);
      if (mB || mN) {
        kids(pPr).filter((e) => /^bu/.test(e.localName)).forEach((e) => e.remove());
        if (!pPr.hasAttribute("marL")) { pPr.setAttribute("marL", "342900"); pPr.setAttribute("indent", "-342900"); }
        if (mB) { t = mB[1]; place(pPr, mk(doc, "a:buFont", { typeface: "Arial" }), ORDER.pPr); place(pPr, mk(doc, "a:buChar", { char: "•" }), ORDER.pPr); }
        else { t = mN[2]; place(pPr, mk(doc, "a:buAutoNum", { type: "arabicPeriod", startAt: +mN[1] > 1 && !base ? mN[1] : null }), ORDER.pPr); }
      }
      if (pPr.attributes.length || pPr.firstElementChild) p.append(pPr);
      const rp = brp ? rename(doc, brp, "a:rPr") : mk(doc, "a:rPr", { lang: "ko-KR", altLang: "en-US" }); rp.removeAttribute("dirty");
      const te = mk(doc, "a:t"); te.textContent = t; p.append(mk(doc, "a:r", null, rp, te));
      p.append(brp ? rename(doc, brp, "a:endParaRPr") : mk(doc, "a:endParaRPr", { lang: "ko-KR", altLang: "en-US" }));
      return p;
    }
    function aiTable(rows) {
      const cols = Math.max(...rows.map((r) => r.length)), w = Math.round(SW * 0.8), rh = 370840, cw = Math.floor(w / cols), c = center(cw * cols, rh * rows.length);
      const tp = relOf(PRES, "tableStyles") || "ppt/tableStyles.xml";
      insertXml((id) => {
        ensureTableStyle();
        const cell = (s) => `<a:tc><a:txBody><a:bodyPr/><a:lstStyle/><a:p><a:r><a:rPr lang="ko-KR" altLang="en-US" sz="1400" dirty="0"/><a:t>${esc(s.trim())}</a:t></a:r></a:p></a:txBody><a:tcPr/></a:tc>`;
        return `<p:graphicFrame><p:nvGraphicFramePr><p:cNvPr id="${id}" name="표 ${id}"/><p:cNvGraphicFramePr><a:graphicFrameLocks noGrp="1"/></p:cNvGraphicFramePr><p:nvPr/></p:nvGraphicFramePr>${XF(c.x, c.y, cw * cols, rh * rows.length, "p:xfrm")}<a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/table"><a:tbl><a:tblPr firstRow="1" bandRow="1"><a:tableStyleId>${MED2}</a:tableStyleId></a:tblPr><a:tblGrid>${`<a:gridCol w="${cw}"/>`.repeat(cols)}</a:tblGrid>${rows.map((r) => `<a:tr h="${rh}">${Array.from({ length: cols }, (_, k) => cell(r[k] || "")).join("")}</a:tr>`).join("")}</a:tbl></a:graphicData></a:graphic></p:graphicFrame>`;
      }, null, [PRES, relsPath(PRES), tp]);
    }
    // ---------- 표를 골랐을 때(AI·차트 공용) ----------
    // 지금 고른 표와 범위: 칸 범위(cellSel) > 글 쓰는/누른 칸(lastCell) > 표 전체
    function curTable() {
      const E = editing, frame = sel.length === 1 && sel[0].localName === "graphicFrame" ? sel[0] : E && E.node && E.node.localName === "graphicFrame" ? E.node : null;
      const tbl = frame && path(frame, "graphic/graphicData/tbl"); if (!tbl) return null;
      const grid = tcGrid(tbl), nr = grid.length, nc = Math.max(0, ...grid.map((r) => r.length));
      let g, whole = false;
      if (cellSel && cellSel.tbl === tbl) g = { r1: cellSel.r1, c1: cellSel.c1, r2: cellSel.r2, c2: cellSel.c2 };
      // 칸 하나는 그 칸에 글을 쓰는 중일 때만 — 그냥 누르거나 우클릭한 칸은 표 전체(AI 가 칸 하나만 채우던 문제, 12-17)
      else { const p = E && E.node === frame && lastCell && tbl.contains(lastCell) && tcPos(tbl, lastCell); if (p) g = { r1: p.r, c1: p.c, r2: p.r, c2: p.c }; else { g = { r1: 0, c1: 0, r2: nr - 1, c2: nc - 1 }; whole = true; } }
      return { frame, tbl, grid, nr, nc, g, whole, single: g.r1 === g.r2 && g.c1 === g.c2 };
    }
    const tcText = (tc) => { const tx = tc && kid(tc, "txBody"); return tx ? kids(tx, "p").map((p) => kids(p).map((c) => (c.localName === "br" ? " " : RUNLIKE(c) && kid(c, "t") ? kid(c, "t").textContent : "")).join("")).join(" ") : ""; };
    const tableRows = (T, g = T.g) => { const out = []; for (let r = g.r1; r <= g.r2; r++) { const row = []; for (let c = g.c1; c <= g.c2; c++) row.push(tcText(T.grid[r] && T.grid[r][c])); out.push(row); } return out; };
    function setTcText(tc, text) {   // 칸 글 바꾸기 — 첫 글자 서식을 따른다
      const doc = tc.ownerDocument; let tx = kid(tc, "txBody");
      if (!tx) { tx = frag(doc, `<a:txBody><a:bodyPr/><a:lstStyle/></a:txBody>`)[0]; tc.insertBefore(tx, tc.firstChild); }
      const old = kids(tx, "p"), base = old.find((p) => kids(p).some(RUNLIKE)) || old[0] || null;
      const ls = String(text).split("\n"); const np = ls.map((l) => aiPara(doc, l, base));
      old.forEach((p) => p.remove()); np.forEach((p) => tx.append(p));
    }
    // 표용 AI: 고른 칸(또는 표 전체)을 탭 구분으로 보내고, 결과를 왼쪽 위 칸부터 채운다(줄이 모자라면 표 아래에 행을 늘림, 열은 있는 만큼)
    function tableAdapter(T, E, range) {
      const selText = T.single ? tcText(T.grid[T.g.r1][T.g.c1]) : window.FxAI.tsv(tableRows(T));
      return {
        kind: "cells", selection: () => selText, context: () => allSlidesText(), canReplace: !!selText.trim(),
        insert(text, { replace } = {}) {
          const cells = window.FxAI.cellsOf(text); if (!cells.length) return;
          // 칸 하나에서 글 쓰는 중 + 탭 없는 결과 → 그 칸 커서 자리에 문단으로
          if (T.single && E && editing === E && range && cells.every((r) => r.length === 1)) {
            E.inner.focus(); const s = getSelection(); s.removeAllRanges(); const r = range.cloneRange(); if (!replace) r.collapse(false); s.addRange(r);
            cells.forEach((row, i) => { if (i) document.execCommand("insertParagraph"); document.execCommand("insertText", false, row[0]); });
            endEdit(); Fx.status("AI 결과를 칸에 넣었습니다"); return;
          }
          if (editing) endEdit();
          const { tbl, frame, g } = T; let added = 0, clipped = false, n = 0;
          change([curPath()], () => {
            const need = g.r1 + cells.length - kids(tbl, "tr").length;
            for (let k = 0; k < need; k++) {   // 행 늘리기: 마지막 행을 본떠 빈 행
              const rows = kids(tbl, "tr"), last = rows[rows.length - 1], nr = last.cloneNode(false); for (const c of kids(last, "tc")) nr.append(blankTc(c)); last.after(nr);
              const ext = path(frame, "xfrm/ext"); if (ext) ext.setAttribute("cy", num(ext, "cy", 0) + num(last, "h", 370840)); added++;
            }
            const grid = tcGrid(tbl);
            cells.forEach((row, i) => row.forEach((v, j) => {
              const tc = grid[g.r1 + i] && grid[g.r1 + i][g.c1 + j]; if (!tc) { clipped = true; return; }
              if (tc.hasAttribute("hMerge") || tc.hasAttribute("vMerge")) return;   // 합친 칸에 가려진 칸
              setTcText(tc, v); n++;
            }));
          });
          cellSel = { tbl, r1: g.r1, c1: g.c1, r2: Math.min(T.grid.length + added, g.r1 + cells.length) - 1, c2: Math.min(T.nc, g.c1 + Math.max(...cells.map((r) => r.length))) - 1 }; markCells();
          Fx.status(`AI 결과를 표 칸 ${n}개에 넣었습니다` + (added ? ` (행 ${added}개 늘림)` : "") + (clipped ? " — 표보다 넓은 열은 뺐습니다(「오른쪽에 열 삽입」 뒤 다시)" : ""));
        },
      };
    }
    function aiAdapter() {
      // 지금 상태를 잡아 둔다(AI 창이 초점을 가져가도 넣을 자리를 잃지 않게)
      const E = editing, s0 = getSelection();
      const range = E && s0.rangeCount && E.inner.contains(s0.getRangeAt(0).commonAncestorContainer) ? s0.getRangeAt(0).cloneRange() : null;
      { const T = curTable(); if (T && window.FxAI && window.FxAI.cellsOf) return tableAdapter(T, E, range); }   // 표를 골랐으면 표 칸에
      const node = E ? E.node : sel.length === 1 && sel[0].localName === "sp" ? sel[0] : null;
      const selText = E ? (range ? range.toString() : "") : node ? paraTexts(node).join("\n") : "";
      return {
        kind: "slide",
        selection: () => selText,
        context: () => allSlidesText(),
        canReplace: !!selText,
        insert(text, { replace } = {}) {
          const lines = aiLines(text); if (!lines.length) return;
          if (isTableText(text) && !(replace && node)) { if (editing) endEdit(); aiTable(window.FxAI ? FxAI.rows(text) : lines.map((l) => l.split("\t"))); Fx.status("AI 결과를 표로 넣었습니다"); return; }
          if (E && editing === E && range) {   // 편집 중: 커서 자리 / 고른 글 바꾸기 — 끝낼 때 한 번에 기록(실행 취소 한 번)
            E.inner.focus(); const s = getSelection(); s.removeAllRanges(); const r = range.cloneRange(); if (!replace) r.collapse(false); s.addRange(r);

            lines.forEach((l, i) => { if (i) document.execCommand("insertParagraph"); document.execCommand("insertText", false, l); });
            endEdit(); Fx.status("AI 결과를 넣었습니다"); return;
          }
          if (editing) endEdit();
          if (node && node.isConnected) {   // 글상자를 골랐음: 끝에 덧붙이기 / 전체 바꾸기
            change([curPath()], () => {
              const doc = node.ownerDocument; let tx = kid(node, "txBody");
              if (!tx) { tx = frag(doc, `<p:txBody><a:bodyPr rtlCol="0"/><a:lstStyle/></p:txBody>`)[0]; node.insertBefore(tx, kid(node, "extLst")); }
              const old = kids(tx, "p"), base = old.find((p) => kids(p).some(RUNLIKE)) || old[0] || null;
              const keepEmpty = !replace && old.length === 1 && !hasText(old[0]);
              if (replace || keepEmpty) old.forEach((p) => p.remove());
              for (const l of lines) tx.append(aiPara(doc, l, base));
            });
            Fx.status(replace ? "고른 글상자의 글을 AI 결과로 바꿨습니다" : "고른 글상자 끝에 AI 결과를 넣었습니다"); return;
          }
          // 아무것도 안 골랐음: 새 글상자
          const w = SW * 0.8, h = Math.min(SH * 0.8, 400000 * lines.length + 200000), c = center(w, h);
          insertXml((id, p) => `<p:sp><p:nvSpPr><p:cNvPr id="${id}" name="TextBox ${id}"/><p:cNvSpPr txBox="1"/><p:nvPr/></p:nvSpPr><p:spPr>${XF(c.x, c.y, w, h)}<a:prstGeom prst="rect"><a:avLst/></a:prstGeom><a:noFill/></p:spPr><p:txBody><a:bodyPr wrap="square" rtlCol="0"><a:spAutoFit/></a:bodyPr><a:lstStyle/></p:txBody></p:sp>`,
            null);
          const n = sel[0];
          if (n) {   // 같은 실행 취소 단위에 글을 채운다
            const u = undoS[undoS.length - 1], doc = n.ownerDocument, tx = kid(n, "txBody");
            for (const l of lines) tx.append(aiPara(doc, l, null));
            renderStage(); const d = divOf(n), wv = d && d.querySelector(".px-tx");
            if (wv && wv.firstChild) { const cs = getComputedStyle(wv), hpx = Math.max(wv.firstChild.offsetHeight, wv.firstChild.scrollHeight) + parseFloat(cs.paddingTop) + parseFloat(cs.paddingBottom); const r = rectOf(n, slideCtx(curPath())); if (r) setRect(n, Object.assign({}, r, { y: Math.max(0, (SH - hpx / K) / 2), h: hpx / K, rot: null })); }
            if (u) u.after = snap(u.before.map((b) => b[0]));
            changed.add(curPath()); refresh();
          }
          Fx.status("새 글상자에 AI 결과를 넣었습니다");
        },
      };
    }
    // 어댑터는 메뉴를 여는 순간(고른 글이 살아 있을 때) 만든다. 웹뷰 Ctrl+Shift+A 와 VS Code 단축키(aiOpen)가 같이 와도 같은 어댑터를 쓰게 1.5초 동안 재사용
    let lastAd = null, lastAdAt = 0;
    function curAdapter() { if (!lastAd || Date.now() - lastAdAt > 1500 || !document.querySelector(".fxai")) { lastAd = aiAdapter(); lastAdAt = Date.now(); } return lastAd; }
    const curAdapterRef = () => curAdapter(); if (!VO) Fx.aiAdapter = curAdapterRef;   // 보기 전용: AI 창 없음
    function openAI(ad) {
      if (VO) return;
      if (!window.FxAI) return Fx.status("AI 창(fxai.js)을 읽지 못했습니다"); if (masterBlock("AI 만들기를")) return;
      if (document.querySelector(".fxai") && Date.now() - lastAdAt < 1500) return;   // 방금 연 창(두 경로로 한 번만)
      FxAI.open(ad || curAdapter());
    }
    const aiItem = () => { if (!window.FxAI) return null; const ad = aiAdapter(); lastAd = ad; lastAdAt = Date.now(); return [FxAI.menuLabel || "AI로 만들기…", () => FxAI.open(ad), "Ctrl+Shift+A"]; };

    // ---------- 맞춤법 검사(인터넷 없이) ----------
    // docx 와 같은 방식: 영어는 nspell(MIT) + 영어 hunspell 사전(SCOWL, MIT/BSD)을 웹 워커(lib/spell/)에서, 한국어는 자유 라이선스 사전이 없어(hunspell-dict-ko 완성본은 GPL-3.0)
    // 공용 규칙(lib/spell/ko-rules.json · ko-spell.js — docx·hwp 와 같은 것)으로 본다. 개인 사전은 docx 와 같은 저장소 키를 써서 함께 쓴다.
    const SP = { on: !VO, eng: null, errs: [], timer: 0, gen: 0 };
    // 공용 엔진(lib/spell/fxspell.js — docx·hwp 와 같은 사전 · 규칙 · 개인 사전)
    const spBoot = async () => { if (!SP.eng) { await Fx.script("spell/fxspell.js"); SP.eng = window.FxSpell.engine({ media: Fx.media, log: Fx.L }); } return SP.eng.boot(); };
    const spWords = (text) => (SP.eng ? SP.eng.words(text) : []);
    const spKnow = async (words) => { await spBoot(); return SP.eng.know(words); };
    const spBad = (x) => SP.eng.isBad(x);
    // 지금 슬라이드: 그려진 글(span[data-r])의 글자 노드에서 찾아 물결 밑줄
    function spTextNodes() {
      const out = []; if (!slideEl) return out;
      for (const sp of slideEl.querySelectorAll(".px-front span[data-r]")) { if (sp.classList.contains("px-fld") || !sp.__run) continue; const tn = sp.firstChild; if (tn && tn.nodeType === 3 && tn.data.trim()) out.push(tn); }
      return out;
    }
    function spSchedule(ms = 400) { clearTimeout(SP.timer); SP.timer = setTimeout(() => spRun().catch((e) => Fx.L("맞춤법 검사 실패 " + e.message)), ms); }
    async function spRun() {
      const my = ++SP.gen;
      if (SP.on) await spBoot();
      if (!SP.on || editing) { SP.errs = []; spDraw(); return; }
      const cand = []; for (const tn of spTextNodes()) for (const w of spWords(tn.data)) cand.push(Object.assign(w, { tn }));
      await spKnow(cand.filter((x) => !x.ko).map((x) => x.word));
      if (my !== SP.gen) return false;
      SP.errs = cand.filter((x) => x.tn.isConnected && spBad(x));
      spDraw(); return true;
    }
    function spDraw() {
      stage.querySelectorAll(".px-splayer").forEach((e) => e.remove());
      if (!SP.on || editing || !SP.errs.length) return;
      const layer = Fx.el("div", "px-splayer"), sr = stage.getBoundingClientRect();
      SP.errs.forEach((er, k) => {
        if (!er.tn.isConnected) return;
        const rg = document.createRange(); rg.setStart(er.tn, er.a); rg.setEnd(er.tn, er.b);
        for (const r of rg.getClientRects()) { const d = Fx.el("div", "px-sperr"); d.dataset.k = k; Object.assign(d.style, { left: r.left - sr.left + "px", top: r.top - sr.top + "px", width: r.width + "px", height: r.height + "px" }); layer.append(d); }
      });
      stage.append(layer);
    }
    function spHit(x, y) { for (const d of stage.querySelectorAll(".px-sperr")) { const r = d.getBoundingClientRect(); if (x >= r.left && x <= r.right && y >= r.top - 2 && y <= r.bottom + 3) return SP.errs[+d.dataset.k]; } return null; }
    async function spSuggest(er) { await spBoot(); return SP.eng.suggest(er); }
    // a:t 의 [a,b) 를 바꾼다(그 자리에 그 낱말이 그대로 있을 때만)
    function spReplaceAt(t, a, b, word, to) { const s = t.textContent; if (s.slice(a, b).replace(/’/g, "'") !== word) return false; t.textContent = s.slice(0, a) + to + s.slice(b); return true; }
    const spAddPersonal = (w) => SP.eng.addPersonal(w);
    async function spMenu(e, er) {
      const list = await spSuggest(er);
      const run = er.tn.parentElement && er.tn.parentElement.__run, t = run && kid(run, "t");
      menu({ x: e.clientX, y: e.clientY }, [Fx.el("div", "fx-sub", er.ko ? "맞춤법: 고칠 말" : "철자: 고칠 말"), ...(list.length ? list.map((s) => [s, () => { if (!t) return; change([curPath()], () => { if (!spReplaceAt(t, er.a, er.b, er.word, s)) Fx.status("글이 바뀌어 고치지 못했습니다 — 다시 검사합니다"); }); }]) : [Fx.el("div", "fx-sub", "고칠 말 없음")]), "-",
        ["모두 무시", () => { SP.eng.ignore(er.word); spRun(); }], ["사전에 추가", () => { spAddPersonal(er.word); spRun(); }], ["맞춤법 검사… (F7)", () => spellDialog()]]);
    }
    // 문서 전체(슬라이드 · 노트) 맞춤법 검사 창 — PowerPoint 의 「맞춤법 검사」 창처럼 하나씩
    function spAllCands() {
      const out = [];
      SL.forEach((s, i) => {
        const doc = D(s.path), tree = spTreeOf(doc);
        for (const top of kids(tree)) for (const t of Array.from(top.getElementsByTagNameNS(NS.a, "t"))) { if (t.parentElement.localName === "fld") continue; for (const w of spWords(t.textContent)) out.push(Object.assign(w, { i, path: s.path, top, t })); }
      });
      return out;
    }
    let spDlg = null;
    async function spellDialog() {
      if (VO) return;
      if (editing) endEdit();
      await spBoot();
      if (spDlg) spDlg.close();
      const back = Fx.el("div", "fx-dlg-back px-spback"), dlg = Fx.el("div", "fx-dlg px-more-dlg px-spdlg"), body = Fx.el("div", "fx-dlg-body"), foot = Fx.el("div", "fx-dlg-foot");
      dlg.append(Fx.el("div", "fx-dlg-head", "맞춤법 검사"), body, foot); back.append(dlg); document.body.append(back);
      const close = () => { back.remove(); document.removeEventListener("keydown", key, true); spDlg = null; spSchedule(10); };
      const key = (e) => { if (e.key === "Escape") { e.preventDefault(); e.stopPropagation(); close(); } };
      document.addEventListener("keydown", key, true); spDlg = { close };
      const word = Fx.el("div", "px-spword"), where = Fx.el("div", "px-more-note"), lst = Fx.el("select", "fx-select px-splist"); lst.size = 6;
      body.append(where, word, lst);
      const B = (t, fn, p) => { const b = Fx.el("button", "fx-btn" + (p ? " fx-primary" : ""), t); b.type = "button"; b.onclick = fn; foot.append(b); return b; };
      let cur0 = null, skip = new Set();
      const bIgn = B("무시", () => { skip.add(cur0); next(); }), bIgnAll = B("모두 무시", () => { SP.eng.ignore(cur0.word); next(); }), bAdd = B("사전에 추가", () => { spAddPersonal(cur0.word); next(); });
      const bCh = B("바꾸기", () => fix(false), true), bChAll = B("모두 바꾸기", () => fix(true)); B("닫기", close);
      async function next() {
        const cands = spAllCands(); await spKnow(cands.filter((x) => !x.ko).map((x) => x.word));
        const order = (x) => ((x.i - cur + SL.length) % SL.length);
        const bad = cands.filter((x) => spBad(x) && ![...skip].some((s) => s.t === x.t && s.a === x.a && s.word === x.word)).sort((p, q) => order(p) - order(q));
        cur0 = bad[0] || null;
        if (!cur0) { word.textContent = "맞춤법 검사를 마쳤습니다."; where.textContent = ""; lst.innerHTML = ""; [bIgn, bIgnAll, bAdd, bCh, bChAll].forEach((b) => (b.disabled = true)); Fx.status("맞춤법 검사를 마쳤습니다"); return; }
        if (cur0.i !== cur) go(cur0.i);
        sel = [cur0.top]; drawSel(); updateTools();
        where.textContent = `슬라이드 ${cur0.i + 1} — ${cur0.ko ? "맞춤법" : "사전에 없는 낱말"}`;
        word.textContent = cur0.word;
        const sug = await spSuggest(cur0); lst.innerHTML = ""; for (const s of sug) lst.append(new Option(s, s)); if (sug.length) lst.selectedIndex = 0;
        bCh.disabled = bChAll.disabled = !sug.length;
      }
      function fix(all) {
        const to = lst.value; if (!to || !cur0) return;
        const ps = all ? SL.map((s) => s.path) : [cur0.path], w = cur0.word;
        change(ps, () => {
          if (!all) { spReplaceAt(cur0.t, cur0.a, cur0.b, w, to); return; }
          for (const x of spAllCands().filter((q) => q.word === w).reverse()) spReplaceAt(x.t, x.a, x.b, w, to);
        }, all);
        next();
      }
      await next();
      return { next, fix };
    }
    function spellToggle(v) { if (VO) return false; SP.on = v == null ? !SP.on : !!v; spSchedule(10); return SP.on; }

    // ---------- OLE 개체: 포함된 xlsx·docx·pptx 를 한장 편집기로 열어 고치고 다시 넣기 · 내보내기 · 바꿔 넣기 ----------
    // 하위 편집기는 같은 웹뷰 안 덮개 창에서 돈다(Fx.view·Fx.bar 를 잠시 덮개 것으로 바꿔 끼움). 다시 넣으면 새 파트로 쓰고 관계만 바꾸므로 실행 취소가 된다.
    let subOpen = null;
    const abandoned = new Set();
    const OLE_CT = { xlsx: "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet", xlsm: "application/vnd.ms-excel.sheet.macroEnabled.12", docx: "application/vnd.openxmlformats-officedocument.wordprocessingml.document", docm: "application/vnd.ms-word.document.macroEnabled.12", pptx: "application/vnd.openxmlformats-officedocument.presentationml.presentation", bin: "application/vnd.openxmlformats-officedocument.oleObject" };
    const OLE_PROG = { xlsx: "Excel.Sheet.12", xlsm: "Excel.SheetMacroEnabled.12", docx: "Word.Document.12", docm: "Word.DocumentMacroEnabled.12", pptx: "PowerPoint.Show.12" };
    const OLE_BASE = { xlsx: "Microsoft_Excel_Worksheet", xlsm: "Microsoft_Excel_Macro-Enabled_Worksheet", docx: "Microsoft_Word_Document", docm: "Microsoft_Word_Macro-Enabled_Document", pptx: "Microsoft_PowerPoint_Presentation", bin: "oleObject" };
    const SUBKIND = { xlsx: "sheet", xlsm: "sheet", docx: "docx", docm: "docx", pptx: "pptx" };
    const isOle = (n) => !!(n && n.localName === "graphicFrame" && /\/ole$/.test(attr(path(n, "graphic/graphicData"), "uri", "")));
    function oleInfo(frame, sp) {
      sp = sp || curPath();
      const gd = path(frame, "graphic/graphicData"); if (!gd) return null;
      const oos = Array.from(gd.getElementsByTagNameNS(NS.p, "oleObj")); const oo = oos.find((q) => ratt(q, "id")) || oos[0]; if (!oo) return null;
      const rid = ratt(oo, "id"), r = rid && rels(sp).get(rid); if (!r || r.ext || !zip.file(r.path)) return null;
      return { oos, rid, path: r.path, ext: r.path.split(".").pop().toLowerCase(), prog: attr(oo, "progId", ""), name: attr(oo, "name", "") || "개체" };
    }
    // 미리보기 그림(PNG): 표(시트 앞쪽 칸) · 문서(앞 문단) · 발표(첫 슬라이드 글)
    async function olePreview(ext, bytes, wEmu, hEmu) {
      const Wp = 900, Hp = Math.max(120, Math.round((Wp * hEmu) / Math.max(1, wEmu)));
      const c = document.createElement("canvas"); c.width = Wp; c.height = Hp; const g = c.getContext("2d");
      g.fillStyle = "#fff"; g.fillRect(0, 0, Wp, Hp); g.fillStyle = "#222"; g.textBaseline = "middle";
      const font = (px, b) => `${b ? "bold " : ""}${px}px "Noto Sans KR","Malgun Gothic",sans-serif`;
      let z2 = null; try { z2 = await JSZip.loadAsync(bytes); } catch {}
      const X = async (p) => { const f = z2 && z2.file(p); return f ? parseXml(await f.async("string")) : null; };
      const allT = (d, ns, n) => (d ? Array.from(d.getElementsByTagNameNS(ns, n)) : []);
      if (z2 && /^xls/.test(ext)) {
        const wb = await X("xl/workbook.xml"), wr = await X("xl/_rels/workbook.xml.rels"), sst = await X("xl/sharedStrings.xml");
        const S0 = allT(wb, wb && wb.documentElement.namespaceURI, "sheet")[0], rid = S0 && ratt(S0, "id");
        const rel = rid && wr && Array.from(wr.documentElement.children).find((q) => q.getAttribute("Id") === rid);
        const sh = rel ? await X("xl/" + rel.getAttribute("Target").replace(/^\/?xl\//, "").replace(/^\//, "")) : null;
        const ss = sst ? Array.from(sst.documentElement.children).map((si) => Array.from(si.getElementsByTagName("*")).filter((q) => q.localName === "t").map((q) => q.textContent).join("")) : [];
        const cells = {}; let mr = 0, mc = 0;
        for (const cEl of sh ? Array.from(sh.getElementsByTagName("*")).filter((q) => q.localName === "c") : []) {
          const ref = cEl.getAttribute("r") || "", m = /^([A-Z]+)(\d+)$/.exec(ref); if (!m) continue;
          const col = m[1].split("").reduce((a, ch) => a * 26 + ch.charCodeAt(0) - 64, 0) - 1, row = +m[2] - 1; if (row > 30 || col > 12) continue;
          const v = Array.from(cEl.children).find((q) => q.localName === "v"), is = Array.from(cEl.children).find((q) => q.localName === "is"), ty = cEl.getAttribute("t");
          let s = ty === "s" ? ss[+(v && v.textContent)] : ty === "inlineStr" ? (is ? is.textContent : "") : v ? v.textContent : "";
          if (s == null || s === "") continue; if (!ty && /^-?\d+\.\d{4,}$/.test(s)) s = String(+(+s).toFixed(4));
          cells[row + ":" + col] = s; mr = Math.max(mr, row + 1); mc = Math.max(mc, col + 1);
        }
        mr = Math.max(1, mr); mc = Math.max(1, mc);
        const cw = Wp / mc, rh = Math.min(48, Hp / mr);
        g.strokeStyle = "#c8c8c8"; g.lineWidth = 1;
        for (let r = 0; r <= mr; r++) { g.beginPath(); g.moveTo(0, r * rh + 0.5); g.lineTo(Wp, r * rh + 0.5); g.stroke(); }
        for (let k = 0; k <= mc; k++) { g.beginPath(); g.moveTo(k * cw + 0.5, 0); g.lineTo(k * cw + 0.5, mr * rh); g.stroke(); }
        g.font = font(Math.max(10, Math.min(26, rh * 0.5)));
        for (const key in cells) { const [r, k] = key.split(":").map(Number), s = cells[key], num2 = /^-?[\d.,]+$/.test(s); g.textAlign = num2 ? "right" : "left"; g.save(); g.beginPath(); g.rect(k * cw, r * rh, cw, rh); g.clip(); g.fillText(s, num2 ? k * cw + cw - 6 : k * cw + 6, r * rh + rh / 2); g.restore(); }
      } else if (z2) {
        let lines = [];
        if (/^doc/.test(ext)) { const d = await X("word/document.xml"); lines = d ? Array.from(d.getElementsByTagName("*")).filter((q) => q.localName === "p" && q.namespaceURI && /wordprocessingml/.test(q.namespaceURI)).map((p) => Array.from(p.getElementsByTagName("*")).filter((q) => q.localName === "t").map((q) => q.textContent).join("")) : []; }
        else { const d = await X("ppt/slides/slide1.xml"); lines = d ? Array.from(d.getElementsByTagNameNS(NS.a, "p")).map((p) => Array.from(p.getElementsByTagNameNS(NS.a, "t")).map((q) => q.textContent).join("")) : []; }
        const px = Math.max(14, Math.min(34, Hp / 12)); g.font = font(px); g.textAlign = "left"; let y = px;
        for (const ln of lines) {
          let rest = ln; if (!rest) { y += px * 0.8; continue; }
          while (rest && y < Hp - px / 2) { let n = rest.length; while (n > 1 && g.measureText(rest.slice(0, n)).width > Wp - 2 * px) n--; g.fillText(rest.slice(0, n), px, y); rest = rest.slice(n); y += px * 1.45; }
          if (y >= Hp - px / 2) break;
        }
      } else { g.font = font(28); g.textAlign = "center"; g.fillText("포함된 개체", Wp / 2, Hp / 2); }
      return new Uint8Array(await (await new Promise((ok) => c.toBlob(ok, "image/png"))).arrayBuffer());
    }
    // 개체 파일을 새 파트로 쓰고 관계·미리보기를 바꾼다(실행 취소 한 번)
    async function oleWrite(frame, o, bytes, ext) {
      const sp = curPath(), x = slideCtx(sp), r = rectOf(frame, x) || { w: 3000000, h: 2250000 };
      const np = nextName("ppt/embeddings/" + (OLE_BASE[ext] || "oleObject"), "." + ext), ip = nextName("ppt/media/image", ".png");
      const png = await olePreview(ext, bytes, r.w, r.h);
      const oldImgs = o.oos.flatMap((oo) => Array.from(oo.getElementsByTagNameNS(NS.a, "blip"))).map((b) => rels(sp).get(ratt(b, "embed"))).filter((q) => q && !q.ext).map((q) => q.path);
      zip.file(np, bytes); zip.file(ip, png);
      change(slideParts(sp), () => {
        ensureDefault(ext, OLE_CT[ext] || "application/octet-stream"); ensureDefault("png", "image/png");
        const nr = addRel(sp, ext === "bin" ? RT("oleObject") : RT("package"), np), ir = addRel(sp, RT("image"), ip);
        for (const oo of o.oos) {
          if (ratt(oo, "id")) oo.setAttributeNS(NS.r, "r:id", nr);
          if (OLE_PROG[ext] && o.ext !== ext) oo.setAttribute("progId", OLE_PROG[ext]);
          for (const b of Array.from(oo.getElementsByTagNameNS(NS.a, "blip"))) b.setAttributeNS(NS.r, "r:embed", ir);
        }
      });
      for (const q of [o.path, np, ip, ...oldImgs]) abandoned.add(q);   // 저장할 때 아무 관계도 안 가리키면 지운다(실행 취소 대비 지금은 둔다)
      return np;
    }
    async function oleEdit(frame) {
      if (VO) return;
      if (subOpen) return;
      const o = oleInfo(frame); if (!o) return Fx.status("포함된 파일을 찾지 못했습니다");
      const kind = SUBKIND[o.ext];
      if (!kind) return Fx.status(`이 개체(${o.prog || o.ext})는 한장 편집기로 열 수 없는 형식입니다 — 우클릭 「개체 내보내기」로 꺼내거나 「개체 바꿔 넣기」로 바꿀 수 있습니다`);
      if (editing) endEdit();
      const bytes = await zip.file(o.path).async("uint8array");
      if (!window.FxEd[kind]) await new Promise((ok, no) => { const s = document.createElement("script"); s.src = Fx.media + "/ed/" + kind + ".js"; s.onload = ok; s.onerror = () => no(new Error(kind + ".js 를 읽지 못함")); document.head.append(s); }).catch((e) => Fx.status(e.message));
      if (!window.FxEd[kind]) return;
      const ov = Fx.el("div", "px-oleov"), head = Fx.el("div", "px-olehead"), top2 = Fx.el("div", "px-oletop"), bar2 = Fx.el("div", "px-olebar"), view2 = Fx.el("div", "px-oleview");
      top2.id = "top"; top2.append(bar2);
      const KN = { sheet: "Excel 워크시트", docx: "Word 문서", pptx: "PowerPoint 프레젠테이션" };
      const bOk = Fx.el("button", "fx-btn fx-primary px-ole-ok", "슬라이드에 넣고 닫기"), bNo = Fx.el("button", "fx-btn px-ole-no", "닫기 (고친 것 버림)");
      head.append(Fx.el("span", "px-oletitle", `포함된 개체 편집 — ${KN[kind]} · ${o.name}`), bNo, bOk);
      ov.append(head, top2, view2); document.body.append(ov);
      // 하위 편집기가 건드리는 공용 상태(배너·상태 줄·도구 줄·AI·정리 함수·body 표시)를 모두 기억했다가 닫을 때 되돌린다
      const topEl = Fx.bar.closest("#top");
      const saved = { view: Fx.view, bar: Fx.bar, cleanup: window.__fxCleanup, ai: Fx.aiAdapter, kind: document.body.dataset.kind, bodyCls: document.body.className,
        banner: Fx.banner ? { html: Fx.banner.innerHTML, hidden: Fx.banner.hidden, cls: Fx.banner.className, css: Fx.banner.style.cssText } : null,
        status: Fx.statusEl ? Fx.statusEl.textContent : null, topDisp: topEl ? topEl.style.display : null, barHtml: Fx.bar.innerHTML.length };
      Fx.view = view2; Fx.bar = bar2; window.__fxCleanup = null; document.body.dataset.kind = kind;
      let sub = null;
      const restore = () => {
        try { window.__fxCleanup && window.__fxCleanup(); } catch (e) { Fx.L("개체 편집기 정리 실패 " + e.message); }
        Fx.view = saved.view; Fx.bar = saved.bar; window.__fxCleanup = saved.cleanup; Fx.aiAdapter = saved.ai; document.body.dataset.kind = saved.kind;
        document.body.className = saved.bodyCls;
        if (saved.banner && Fx.banner) { Fx.banner.innerHTML = saved.banner.html; Fx.banner.hidden = saved.banner.hidden; Fx.banner.className = saved.banner.cls; Fx.banner.style.cssText = saved.banner.css; }
        if (saved.status != null && Fx.statusEl) Fx.statusEl.textContent = saved.status;
        if (topEl) topEl.style.display = saved.topDisp;
        ov.remove(); subOpen = null; renderStage(); drawSel();
      };
      subOpen = { ov, o, frame, restore, commit: async () => { if (!sub) return; const nb = await sub.getBytes(); await oleWrite(frame, o, nb, o.ext); } };
      try { sub = await window.FxEd[kind]({ bytes, ext: o.ext, name: `${o.name}.${o.ext}`, msg: {} }); }
      catch (e) { restore(); return Fx.status("개체를 열지 못했습니다: " + e.message); }
      subOpen.sub = sub;
      bNo.onclick = () => restore();
      bOk.onclick = async () => { bOk.disabled = true; try { await subOpen.commit(); } catch (e) { bOk.disabled = false; return Fx.status("개체를 다시 넣지 못했습니다: " + e.message); } restore(); Fx.status("고친 개체를 슬라이드에 다시 넣었습니다 (Ctrl+Z 로 되돌리기)"); };
      Fx.status(`포함된 ${KN[kind]}를 한장 편집기로 열었습니다 — 고친 뒤 「슬라이드에 넣고 닫기」`);
    }
    async function oleExport(frame) {
      const o = oleInfo(frame); if (!o) return Fx.status("포함된 파일을 찾지 못했습니다");
      const bytes = await zip.file(o.path).async("uint8array"), nm = `${o.name || "개체"}.${o.ext}`;
      if (Fx.saveAs && !window.__msgs) Fx.saveAs(bytes, nm);   // VS Code: 확장 저장 창(웹뷰 내려받기는 막힐 수 있음)
      else { const a = document.createElement("a"); a.href = URL.createObjectURL(new Blob([bytes], { type: OLE_CT[o.ext] || "application/octet-stream" })); a.download = nm; document.body.append(a); a.click(); a.remove(); setTimeout(() => URL.revokeObjectURL(a.href), 60000); }
      Fx.status(`개체 파일 내보내기: ${nm} (${bytes.length.toLocaleString()} 바이트)`);
      return { name: nm, size: bytes.length };
    }
    async function oleReplace(frame, file) {
      const o = oleInfo(frame); if (!o) return Fx.status("포함된 파일을 찾지 못했습니다");
      const f = file || (await Fx.pickFile(".xlsx,.xlsm,.docx,.docm,.pptx,.bin")); if (!f) return;
      const ext = (f.name.split(".").pop() || "").toLowerCase(); if (!OLE_CT[ext]) return Fx.status("바꿔 넣을 수 있는 형식: xlsx · xlsm · docx · docm · pptx · bin(OLE)");
      if ((ext === "bin") !== (o.ext === "bin")) return Fx.status(o.ext === "bin" ? "이 OLE 개체는 같은 형식(.bin)으로만 바꿀 수 있습니다" : "Office 파일 개체는 Office 파일(xlsx · docx · pptx)로 바꿔 넣으세요");
      await oleWrite(frame, o, f.bytes, ext);
      Fx.status(`개체를 「${f.name}」(으)로 바꿨습니다`);
    }
    // ---------- 키보드 ----------
    let focusArea = "canvas";
    const ALGNKEY = { l: "l", e: "ctr", r: "r", j: "just" };
    main.addEventListener("pointerdown", () => (focusArea = "canvas"), true);
    function onKey(e) {
      if (subOpen) return;
      const tg = e.target;
      if (tg && (tg.tagName === "INPUT" || tg.tagName === "SELECT" || tg.tagName === "TEXTAREA") ) return;
      const ctrl = e.ctrlKey || e.metaKey, k = e.key;
      if (VO) return voKey(e, ctrl, k);
      if (editing) {
        if (e.isComposing || k === "Process") return;
        if (k === "Escape") { e.preventDefault(); endEdit(); return; }
        if (ctrl && ["b", "i", "u"].includes(k.toLowerCase())) { e.preventDefault(); textCmd(k.toLowerCase()); return; }
        if (ctrl && (k === "]" || k === "[")) { e.preventDefault(); textCmd("sz", k === "]" ? 1 : -1); return; }
        if (ctrl && e.shiftKey && (k === ">" || k === "." || k === "<" || k === ",")) { e.preventDefault(); textCmd("sz", k === ">" || k === "." ? 1 : -1); return; }
        if (ctrl && ALGNKEY[k.toLowerCase()]) { e.preventDefault(); textCmd("algn", ALGNKEY[k.toLowerCase()]); return; }
        if (k === "Tab") { e.preventDefault(); level(e.shiftKey ? -1 : 1); return; }
        if (ctrl && k.toLowerCase() === "k") { e.preventDefault(); linkDialog(); return; }
        if (ctrl && e.shiftKey && k.toLowerCase() === "a") { e.preventDefault(); openAI(); return; }
        return;
      }
      if (ctrl && e.shiftKey && k.toLowerCase() === "a") { e.preventDefault(); openAI(); return; }
      if (ctrl && k.toLowerCase() === "k") { e.preventDefault(); linkDialog(); return; }
      if (ctrl && k.toLowerCase() === "f") { e.preventDefault(); if (frFind) { frFind.focus(); frFind.select(); } return; }
      if (k === "F7") { e.preventDefault(); spellDialog(); return; }
      if (k === "F5") { e.preventDefault(); if (e.altKey) slideShow(cur, { presenter: true }); else slideShow(e.shiftKey ? cur : 0); return; }
      if (ctrl && k.toLowerCase() === "g") { e.preventDefault(); if (e.shiftKey) ungroupSel(); else groupSel(); return; }
      if (k === "Tab" && focusArea !== "panel") { e.preventDefault(); nextObj(e.shiftKey ? -1 : 1); return; }
      if (ctrl && sel.length && ALGNKEY[k.toLowerCase()]) { e.preventDefault(); textCmd("algn", ALGNKEY[k.toLowerCase()]); return; }
      if (ctrl && sel.length && (k === "]" || k === "[" || (e.shiftKey && (k === ">" || k === "." || k === "<" || k === ",")))) { e.preventDefault(); textCmd("sz", k === "]" || k === ">" || k === "." ? 1 : -1); return; }
      if (ctrl && k.toLowerCase() === "z" && !e.shiftKey) { e.preventDefault(); undo(); return; }
      if (ctrl && (k.toLowerCase() === "y" || (k.toLowerCase() === "z" && e.shiftKey))) { e.preventDefault(); redo(); return; }
      if (ctrl && k.toLowerCase() === "m") { e.preventDefault(); newSlide(); return; }
      if (focusArea === "panel" && !sel.length) {
        if (k === "Delete" || k === "Backspace") { e.preventDefault(); delSlide(cur); return; }
        if (ctrl && k.toLowerCase() === "d") { e.preventDefault(); dupSlide(cur); return; }
      }
      if (ctrl && k.toLowerCase() === "c") { if (sel.length) { e.preventDefault(); copy(); } return; }
      if (ctrl && k.toLowerCase() === "x") { if (sel.length) { e.preventDefault(); cut(); } return; }
      if (ctrl && k.toLowerCase() === "v") { if (clip) { e.preventDefault(); paste(); } return; }
      if (ctrl && k.toLowerCase() === "d") { e.preventDefault(); dup(); return; }
      if (ctrl && k.toLowerCase() === "a") { e.preventDefault(); const x = slideCtx(curPath()); sel = kids(path(x.sroot, "cSld/spTree")).filter((n) => rectOf(n, x)); drawSel(); updateTools(); return; }
      if (ctrl && ["b", "i", "u"].includes(k.toLowerCase()) && sel.length) { e.preventDefault(); textCmd(k.toLowerCase()); return; }
      if (k === "Delete" || k === "Backspace") { if (sel.length) { e.preventDefault(); delSel(); } return; }
      if (cropNode && (k === "Escape" || k === "Enter")) { e.preventDefault(); cropMode(false); return; }
      if (k === "Escape") { sel = []; drawSel(); updateTools(); return; }
      // 도형을 고른 채 바로 입력하면 그 도형 글이 입력한 글로 바뀐다(PowerPoint 와 같음). 한글 IME 첫 키(Process)도 같은 길
      if (!ctrl && !e.altKey && sel.length === 1 && focusArea !== "panel" && (k.length === 1 || k === "Process") && sel[0].localName === "sp") {
        const n = sel[0]; let d = divOf(n);
        if (d && !d.__text) { addTxBody(n); d = divOf(n); }
        if (d && d.__text) { startEdit(d.__text, d, null, true); return; }   // 기본 동작은 막지 않는다 → 그 글자가 편집 상자로 들어간다
      }
      if ((k === "Enter" || k === "F2") && sel.length === 1) { const d = divOf(sel[0]); if (d && d.__text) { e.preventDefault(); startEdit(d.__text, d, null); } return; }
      if (k.startsWith("Arrow")) {
        e.preventDefault();
        if (!sel.length || focusArea === "panel") { if (k === "ArrowDown" || k === "ArrowRight") go(cur + 1); else go(cur - 1); return; }
        const st = ctrl || e.altKey ? 9525 : 38100, dx = k === "ArrowLeft" ? -st : k === "ArrowRight" ? st : 0, dy = k === "ArrowUp" ? -st : k === "ArrowDown" ? st : 0;
        const x = slideCtx(curPath());
        change([curPath()], () => { for (const n of sel) { const r = rectOf(n, x); if (r) setRect(n, Object.assign({}, r, { x: r.x + dx, y: r.y + dy, rot: null })); } });
        return;
      }
      if (k === "PageDown") { e.preventDefault(); go(cur + 1); } else if (k === "PageUp") { e.preventDefault(); go(cur - 1); }
    }
    document.addEventListener("keydown", onKey);
    // 편집 중 붙여넣기는 글자만, 브라우저 서식 명령은 막는다
    function onPaste(e) {
      if (VO) { e.preventDefault(); return; }   // 보기 전용: 붙여넣기 없음
      if (subOpen) return;
      if (editing) { e.preventDefault(); const t = (e.clipboardData && e.clipboardData.getData("text/plain")) || ""; document.execCommand("insertText", false, t.replace(/\r\n?/g, "\n")); return; }
      const tg = e.target; if (tg && (tg.tagName === "INPUT" || tg.tagName === "TEXTAREA")) return;
      const f = e.clipboardData && Array.from(e.clipboardData.files || []).find((q) => /^image\//.test(q.type));
      if (f) { e.preventDefault(); f.arrayBuffer().then((b) => insertImage({ name: f.name || "붙여넣은 그림.png", type: f.type, bytes: new Uint8Array(b) })); }
    }
    document.addEventListener("paste", onPaste);
    stage.addEventListener("beforeinput", (e) => { if (/^format|insertFromDrop/.test(e.inputType)) e.preventDefault(); });
    stage.addEventListener("drop", (e) => e.preventDefault());
    if (VO) { main.addEventListener("dragover", (e) => e.preventDefault()); main.addEventListener("drop", (e) => e.preventDefault()); stage.addEventListener("beforeinput", (e) => e.preventDefault()); stage.addEventListener("cut", (e) => e.preventDefault()); }

    // ---------- 저장 ----------
    async function getBytes() {
      if (subOpen && subOpen.sub) { try { await subOpen.commit(); } catch (e) { Fx.L("열린 개체 넣기 실패 " + e.message); } }
      if (editing) endEdit();
      saveNotes();
      if (embedDirty.size) await syncEmbeds();
      // 없는 파트를 가리키는 Content_Types Override 는 지운다(PowerPoint 가 복구 창을 띄우는 원인)
      { const d = D(CTP); if (d) for (const o of kids(d.documentElement, "Override")) { const q = o.getAttribute("PartName").replace(/^\//, ""); const live = parts.has(q) ? parts.get(q) != null : !!zip.file(q); if (!live) { o.remove(); changed.add(CTP); } } }
      for (const p of changed) { const d = parts.get(p); if (d) zip.file(p, ser(d)); else zip.remove(p); }
      changed.clear();
      if (abandoned.size) {
        const refd = new Set();
        for (const n of allNames()) if (/\.rels$/.test(n) && exists(n)) { const d = D(n); if (!d) continue; const base = n.replace(/_rels\/([^/]+)\.rels$/, "$1"); for (const r of kids(d.documentElement, "Relationship")) if (r.getAttribute("TargetMode") !== "External") refd.add(resolve(base === n ? "" : base, r.getAttribute("Target"))); }
        for (const q of abandoned) if (!refd.has(q) && zip.file(q)) { zip.remove(q); abandoned.delete(q); }
      }
      return await zip.generateAsync({ type: "uint8array", compression: "DEFLATE", compressionOptions: { level: 6 } });
    }

    window.__fxCleanup = () => {
      if (subOpen) { try { subOpen.restore(); } catch {} }
      window.removeEventListener("resize", onResize); window.removeEventListener("pointermove", onMove); window.removeEventListener("pointerup", onUp);
      document.removeEventListener("keydown", onKey); document.removeEventListener("paste", onPaste); document.removeEventListener("pointerdown", onDocDown, true);
      document.removeEventListener("selectionchange", onSelChange);
      if (Fx.aiAdapter === curAdapterRef) Fx.aiAdapter = null;
      if (SP.eng) SP.eng.destroy(); clearTimeout(SP.timer);
      ro.disconnect(); topRo.disconnect(); thumbIO.disconnect(); if (showing) showing.stop(); closeMenu(); view.classList.remove("px-view");
      for (const u of urlReady.values()) URL.revokeObjectURL(u);
    };

    renderThumbs(); renderStage(); markThumbs(); loadNotes();   // 첫 슬라이드 노트도 열자마자 채운다(전에는 go() 를 거쳐야 보였다)
    if (!SL.length) Fx.status("슬라이드 0장");
    // 시험·진단용
    const api = {
      get cur() { return cur; }, get count() { return SL.length; }, get sel() { return sel.map((n) => attr(path(nvOf(n), "cNvPr"), "name", n.localName)); },
      go, newSlide, dupSlide, delSlide, moveSlide, insertShape, insertTextBox, insertTable, mergeCells, splitCells, cellSel: () => cellSel && { r1: cellSel.r1, c1: cellSel.c1, r2: cellSel.r2, c2: cellSel.c2 }, insertImage, insertChart, undo, redo, layouts,
      rotate90, flip, alignCmd, groupSel, ungroupSel, tableOp, bullets, lineSpacing, setAlpha, shapeCmd, textCmd, slideShow, toggleHide, zorder, copy, paste, setZoom,
      notes: () => notesTa.value,
      trans: () => { const q = transOf(D(curPath()).documentElement); return q && { type: q.type, opt: q.opt, dur: q.dur, advClick: q.advClick, advTm: q.advTm }; },
      setTrans: (v, all) => change(all ? SL.map((s) => s.path) : [curPath()], () => { for (const s of all ? SL.map((q) => q.path) : [curPath()]) writeTrans(s, v); }, !!all),
      effects: () => effectList(D(curPath()).documentElement).map((e) => ({ cls: e.cls, id: e.id, spid: e.spid, start: e.start, dur: e.dur, delay: e.delay, pRg: e.pRg, name: effName(e) })),
      addEffect, openPane, showState: () => (showing ? showing.state : null), showNext: () => showing && showing.next(), showPrev: () => showing && showing.prev(), showStop: () => showing && showing.stop(),
      pdfPageCount: (kind, n, which) => pdfPages(kind, n, which).length,
      async pdfProbe(kind, n, which, i) { const pg = pdfPages(kind, n, which)[i || 0]; const wpx = Math.round(pg.w * 1.5), hpx = Math.round(pg.h * 1.5); const c = await pg.draw({ wpx, hpx, dpi: 108 }); const g = c.getContext("2d"), d = g.getImageData(0, 0, c.width, c.height).data; let nw = 0; for (let q = 0; q < d.length; q += 16) if (d[q] < 240 || d[q + 1] < 240 || d[q + 2] < 240) nw++; return { w: pg.w, h: pg.h, cw: c.width, ch: c.height, ink: nw / (d.length / 16), url: c.toDataURL("image/png").length }; },
      aiAdapter, openAI, spellDialog, spellToggle, spellErrors: () => SP.errs.map((e) => e.word), spellWait: async () => {   // 화면 글이 그려지고(첫 그리기 뒤 다시 그릴 수 있음) 검사 결과가 두 번 연속 같을 때까지
        let last = null;
        for (let k = 0; k < 80; k++) {
          clearTimeout(SP.timer);
          const done = await spRun();
          if (done && spTextNodes().length && SP.errs.every((e) => e.tn.isConnected)) { const key = SP.errs.map((e) => e.word).join("|"); if (key === last) break; last = key; }
          await new Promise((r) => setTimeout(r, 150));
        }
        return SP.errs.map((e) => e.word);
      },
      exportPdf, editDiagram: () => sel[0] && editDiagram(sel[0]),
      setSlideSize, setBackground, setThemeColors: (i) => setThemeColors(THEME_COLORS[i][0], THEME_COLORS[i][1]), setThemeFonts: (i) => setThemeFonts(THEME_FONTS[i]), setHeaderFooter, addSectionNamed: (at, name) => { const o = askText; askText = async () => name; try { return addSection(at); } finally { askText = o; } }, removeSection, sections: () => sections().map((s) => ({ name: s.name, n: s.ids.length })),
      cropSel: (l, tt, r, b, keep) => selPic() && crop(selPic(), l, tt, r, b, keep), selectAt: (i) => { const x = slideCtx(curPath()); sel = [kids(path(x.sroot, "cSld/spTree")).filter((n) => rectOf(n, x))[i]].filter(Boolean); drawSel(); updateTools(); return sel.length; },
      cellFill, cellBorder, setCellSel: (r1, c1, r2, c2) => { const tbl = sel[0] && path(sel[0], "graphic/graphicData/tbl"); if (tbl) { cellSel = { tbl, r1, c1, r2, c2 }; markCells(); } }, crop, picAdjust, setEffect: (k, i) => setEffect(k, i == null ? null : EFF_PRESETS[k][i][1]), setAutofit, findNext, toggleMaster, get masterMode() { return masterMode; },
      setGrid: (v) => { gridOn = !!v; drawGridBg(); }, applyLink: (target) => { linkDialog(); const d = document.querySelector(".px-more-dlg"); return d; }, fitInfo: () => sel[0] && path(sel[0], "txBody/bodyPr/normAutofit") && { fontScale: path(sel[0], "txBody/bodyPr/normAutofit").getAttribute("fontScale") },
      selectByName(name) { const x = slideCtx(curPath()); sel = kids(path(x.sroot, "cSld/spTree")).filter((n) => attr(path(nvOf(n), "cNvPr"), "name", "") === name); drawSel(); updateTools(); return sel.length; },
      rectOfSel() { const x = slideCtx(curPath()); return sel.map((n) => rectOf(n, x)); },
partBytes: async (q) => { const f = zip.file(q); return f ? Array.from(await f.async("uint8array")) : null; },
      oleEdit: () => sel[0] && oleEdit(sel[0]), oleExport: () => sel[0] && oleExport(sel[0]), oleReplace: (f) => sel[0] && oleReplace(sel[0], f), get subOpen() { return !!subOpen; }, oleCommit: async () => { if (subOpen) { await subOpen.commit(); subOpen.restore(); } }, oleClose: () => subOpen && subOpen.restore(),
      cropMode, get cropping() { return !!cropNode; }, setGuidesOn, addGuide, delGuide, guides: () => readGuides(), get guidesOn() { return guidesOn; },
      addLayout, dupLayout, delLayout, renameLayoutTo: async (i, name) => { const o = askText; askText = async () => name; try { await renameLayout(i); } finally { askText = o; } }, insertPlaceholder, layoutUsers,
      insertMedia, reverseMotion, motionPaths: () => motionEffects().map((q) => q.mo.getAttribute("path")), playersPlaying: () => Array.from(players).filter((e) => !e.paused).length,
      xml(p) { return partStr(p || curPath()); }, get editing() { return !!editing; }, endEdit, zoom: () => z, slidePaths: () => SL.map((s) => s.path),
    };
    return { getBytes, api };
  };
})();
