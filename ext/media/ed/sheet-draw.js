// 한장 에디터 — 표 편집기 도형 · 차트: xlsx 의 drawing XML 읽기 · SVG 로 그리기 · 저장 때 다시 써넣기
// ExcelJS 는 그림(xdr:pic)만 다루므로 도형(xdr:sp · cxnSp · grpSp)과 차트(graphicFrame)는 여기서 원본 zip 을 직접 읽고 쓴다.
(function () {
  "use strict";
  const NS = {
    xdr: "http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing",
    a: "http://schemas.openxmlformats.org/drawingml/2006/main",
    r: "http://schemas.openxmlformats.org/officeDocument/2006/relationships",
    c: "http://schemas.openxmlformats.org/drawingml/2006/chart",
    mc: "http://schemas.openxmlformats.org/markup-compatibility/2006",
    rel: "http://schemas.openxmlformats.org/package/2006/relationships",
  };
  const EMU = 9525;
  const T_DRAWING = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/drawing";
  const T_CHART = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/chart";
  const CT_DRAWING = "application/vnd.openxmlformats-officedocument.drawing+xml";
  const CT_CHART = "application/vnd.openxmlformats-officedocument.drawingml.chart+xml";
  const xesc = (s) => String(s).replace(/&/g, "&amp;").replace(/</g, "&lt;").replace(/>/g, "&gt;").replace(/"/g, "&quot;");
  const kids = (n, name, ns = NS.xdr) => (n ? [...n.childNodes].filter((x) => x.nodeType === 1 && x.localName === name && (!ns || x.namespaceURI === ns)) : []);
  const kid = (n, name, ns) => kids(n, name, ns)[0] || null;
  const deep = (n, name, ns = NS.a) => (n ? n.getElementsByTagNameNS(ns, name)[0] || null : null);
  const parseXml = (s) => new DOMParser().parseFromString(s, "application/xml");
  // 경로 풀기: base 파일 기준 상대 경로
  function resolve(base, target) {
    if (target.startsWith("/")) return target.slice(1);
    const parts = base.split("/"); parts.pop();
    for (const p of target.split("/")) { if (p === "..") parts.pop(); else if (p !== ".") parts.push(p); }
    return parts.join("/");
  }
  const relsPath = (p) => { const i = p.lastIndexOf("/"); return p.slice(0, i) + "/_rels/" + p.slice(i + 1) + ".rels"; };
  async function readRels(zip, p) {
    const f = zip.file(relsPath(p)); if (!f) return [];
    const d = parseXml(await f.async("string"));
    return [...d.getElementsByTagName("Relationship")].map((r) => ({ id: r.getAttribute("Id"), type: r.getAttribute("Type"), target: r.getAttribute("Target"), mode: r.getAttribute("TargetMode") }));
  }
  // 워크북 시트 이름 → 시트 XML 경로
  async function sheetPaths(zip) {
    const wb = parseXml(await zip.file("xl/workbook.xml").async("string"));
    const rels = await readRels(zip, "xl/workbook.xml");
    const out = [];
    for (const s of wb.getElementsByTagNameNS("*", "sheet")) {
      const id = s.getAttributeNS(NS.r, "id") || s.getAttribute("r:id");
      const rel = rels.find((r) => r.id === id); if (!rel) continue;
      out.push({ name: s.getAttribute("name"), path: resolve("xl/workbook.xml", rel.target) });
    }
    return out;
  }

  // ---------------- 색 ----------------
  const THEME = { accent1: "4472C4", accent2: "ED7D31", accent3: "A5A5A5", accent4: "FFC000", accent5: "5B9BD5", accent6: "70AD47", tx1: "000000", dk1: "000000", bg1: "FFFFFF", lt1: "FFFFFF", tx2: "44546A", dk2: "44546A", bg2: "E7E6E6", lt2: "E7E6E6", hlink: "0563C1", folHlink: "954F72" };
  function clr(node) {
    if (!node) return null;
    let hex = null, el = null;
    for (const k of node.childNodes) {
      if (k.nodeType !== 1) continue;
      if (k.localName === "srgbClr") { hex = k.getAttribute("val"); el = k; }
      else if (k.localName === "schemeClr") { hex = THEME[k.getAttribute("val")] || "4472C4"; el = k; }
      else if (k.localName === "sysClr") { hex = k.getAttribute("lastClr") || (k.getAttribute("val") === "window" ? "FFFFFF" : "000000"); el = k; }
      else if (k.localName === "prstClr") { hex = { black: "000000", white: "FFFFFF", red: "FF0000", blue: "0000FF", green: "008000", yellow: "FFFF00" }[k.getAttribute("val")] || "000000"; el = k; }
      if (hex) break;
    }
    if (!hex) return null;
    let [r, g, b] = [0, 2, 4].map((i) => parseInt(hex.slice(i, i + 2), 16));
    const mod = (name) => { const m = kid(el, name, NS.a); return m ? +m.getAttribute("val") / 1e5 : null; };
    const lm = mod("lumMod"), lo = mod("lumOff"), sh = mod("shade"), ti = mod("tint");
    if (lm != null || lo != null) [r, g, b] = [r, g, b].map((v) => Math.max(0, Math.min(255, Math.round(v * (lm ?? 1) + 255 * (lo ?? 0)))));
    if (sh != null) [r, g, b] = [r, g, b].map((v) => Math.round(v * sh));
    if (ti != null) [r, g, b] = [r, g, b].map((v) => Math.round(v + (255 - v) * (1 - ti)));
    const al = mod("alpha");
    return { hex: "#" + [r, g, b].map((v) => v.toString(16).padStart(2, "0")).join("").toUpperCase(), alpha: al == null ? 1 : al };
  }

  // ---------------- 읽기 ----------------
  const pos = (n) => (n ? { col: +kid(n, "col").textContent, colOff: +kid(n, "colOff").textContent / EMU, row: +kid(n, "row").textContent, rowOff: +kid(n, "rowOff").textContent / EMU } : null);
  function shapeOf(sp, isLine) {
    const o = { kind: isLine ? "line" : "shape", prst: isLine ? "line" : "rect", fill: isLine ? null : "#4472C4", fillA: 1, line: isLine ? "#4472C4" : "#2F528F", lw: 1, dash: "solid", rot: 0, flipH: false, flipV: false, text: "", tcolor: null, tsize: 11, talign: "l", tanchor: "t", head: null, tail: null };
    const nv = kid(sp, isLine ? "nvCxnSpPr" : "nvSpPr"); const cnv = nv && kid(nv, "cNvPr"); if (cnv) o.name = cnv.getAttribute("name") || "";
    const csp = nv && kid(nv, "cNvSpPr"); if (csp && csp.getAttribute("txBox") === "1") { o.kind = "text"; o.fill = null; o.line = null; }
    // 스타일(테마 참조) 기본 색
    const st = kid(sp, "style");
    if (st) {
      const fr = kid(st, "fillRef", NS.a), lr = kid(st, "lnRef", NS.a), fo = kid(st, "fontRef", NS.a);
      if (fr && o.kind === "shape" && +fr.getAttribute("idx") > 0) { const c = clr(fr); if (c) o.fill = c.hex; }
      if (lr && +lr.getAttribute("idx") > 0) { const c = clr(lr); if (c) o.line = c.hex; }
      if (fo) { const c = clr(fo); if (c) o.tcolor = c.hex; }
    }
    const pr = kid(sp, "spPr");
    if (pr) {
      const xf = kid(pr, "xfrm", NS.a);
      if (xf) { o.rot = (+xf.getAttribute("rot") || 0) / 60000; o.flipH = xf.getAttribute("flipH") === "1"; o.flipV = xf.getAttribute("flipV") === "1"; }
      const g = kid(pr, "prstGeom", NS.a); if (g) o.prst = g.getAttribute("prst"); else if (kid(pr, "custGeom", NS.a)) o.prst = "rect";
      if (kid(pr, "noFill", NS.a)) o.fill = null;
      const sf = kid(pr, "solidFill", NS.a); if (sf) { const c = clr(sf); if (c) { o.fill = c.hex; o.fillA = c.alpha; } }
      const gf = kid(pr, "gradFill", NS.a); if (gf) { const c = clr(deep(gf, "gs")); if (c) o.fill = c.hex; }
      const ln = kid(pr, "ln", NS.a);
      if (ln) {
        if (ln.getAttribute("w")) o.lw = Math.max(0.5, +ln.getAttribute("w") / 12700 * 4 / 3);
        if (kid(ln, "noFill", NS.a)) o.line = null;
        const lf = kid(ln, "solidFill", NS.a); if (lf) { const c = clr(lf); if (c) o.line = c.hex; }
        const d = kid(ln, "prstDash", NS.a); if (d) { const v = d.getAttribute("val"); o.dash = /dot/i.test(v) && !/dash/i.test(v) ? "dot" : v === "solid" ? "solid" : "dash"; }
        const he = kid(ln, "headEnd", NS.a), te = kid(ln, "tailEnd", NS.a);
        if (he && he.getAttribute("type") && he.getAttribute("type") !== "none") o.head = he.getAttribute("type");
        if (te && te.getAttribute("type") && te.getAttribute("type") !== "none") o.tail = te.getAttribute("type");
      }
    }
    const tb = kid(sp, "txBody");
    if (tb) {
      const bp = kid(tb, "bodyPr", NS.a); if (bp && bp.getAttribute("anchor")) o.tanchor = bp.getAttribute("anchor");
      const paras = kids(tb, "p", NS.a);
      o.text = paras.map((p) => [...p.getElementsByTagNameNS(NS.a, "t")].map((t) => t.textContent).join("")).join("\n");
      const p0 = paras[0]; const pp = p0 && kid(p0, "pPr", NS.a); if (pp && pp.getAttribute("algn")) o.talign = pp.getAttribute("algn");
      const rp = deep(tb, "rPr") || deep(tb, "defRPr") || deep(tb, "endParaRPr");
      if (rp) { if (rp.getAttribute("sz")) o.tsize = +rp.getAttribute("sz") / 100; const c = clr(kid(rp, "solidFill", NS.a)); if (c) o.tcolor = c.hex; if (rp.getAttribute("b") === "1") o.tbold = true; }
    }
    if (!o.tcolor) o.tcolor = o.kind === "shape" ? "#FFFFFF" : "#000000";
    return o;
  }
  // 묶음 도형: 안쪽 도형들을 묶음 상자 기준 비율로
  function groupOf(g) {
    const pr = kid(g, "grpSpPr"), xf = pr && kid(pr, "xfrm", NS.a);
    const off = xf && kid(xf, "chOff", NS.a), ext = xf && kid(xf, "chExt", NS.a);
    const ox = off ? +off.getAttribute("x") : 0, oy = off ? +off.getAttribute("y") : 0, ew = ext ? +ext.getAttribute("cx") || 1 : 1, eh = ext ? +ext.getAttribute("cy") || 1 : 1;
    const items = [];
    for (const k of g.childNodes) {
      if (k.nodeType !== 1) continue;
      let o = null;
      if (k.localName === "sp") o = shapeOf(k, false); else if (k.localName === "cxnSp") o = shapeOf(k, true);
      else if (k.localName === "grpSp") { o = groupOf(k); }
      if (!o) continue;
      const kx = k.localName === "grpSp" ? kid(kid(k, "grpSpPr"), "xfrm", NS.a) : kid(kid(k, "spPr"), "xfrm", NS.a);
      const ko = kx && kid(kx, "off", NS.a), ke = kx && kid(kx, "ext", NS.a);
      if (!ko || !ke) continue;
      o.fx = (+ko.getAttribute("x") - ox) / ew; o.fy = (+ko.getAttribute("y") - oy) / eh; o.fw = +ke.getAttribute("cx") / ew; o.fh = +ke.getAttribute("cy") / eh;
      items.push(o);
    }
    return { kind: "group", items, rot: 0, flipH: false, flipV: false };
  }
  // 원본 xlsx 에서 시트별 도형·차트 읽기 → Map(시트 이름 → [obj])
  async function read(bytes) {
    const out = new Map();
    if (!window.JSZip) return out;
    const zip = await JSZip.loadAsync(bytes);
    const ser = new XMLSerializer();
    for (const sh of await sheetPaths(zip)) {
      const rels = await readRels(zip, sh.path);
      const dr = rels.find((r) => r.type === T_DRAWING); if (!dr) continue;
      const dpath = resolve(sh.path, dr.target), f = zip.file(dpath); if (!f) continue;
      const doc = parseXml(await f.async("string")), drels = await readRels(zip, dpath);
      const list = [];
      for (const an of doc.documentElement.childNodes) {
        if (an.nodeType !== 1 || !/Anchor$/.test(an.localName)) continue;
        let body = null;
        for (const k of an.childNodes) {
          if (k.nodeType !== 1) continue;
          if (k.localName === "AlternateContent") { const ch = kid(k, "Choice", NS.mc) || kid(k, "Fallback", NS.mc); body = ch && [...ch.childNodes].find((x) => x.nodeType === 1); break; }
          if (["sp", "cxnSp", "grpSp", "graphicFrame", "pic"].includes(k.localName)) { body = k; break; }
        }
        if (!body || body.localName === "pic") continue;   // 그림은 ExcelJS 가 다룬다
        let o = null;
        if (body.localName === "sp") o = shapeOf(body, false);
        else if (body.localName === "cxnSp") o = shapeOf(body, true);
        else if (body.localName === "grpSp") o = groupOf(body);
        else if (body.localName === "graphicFrame") {
          const ch = body.getElementsByTagNameNS(NS.c, "chart")[0];
          if (!ch) continue;
          const rid = ch.getAttributeNS(NS.r, "id"), rel = drels.find((r) => r.id === rid); if (!rel) continue;
          const cpath = resolve(dpath, rel.target), cf = zip.file(cpath); if (!cf) continue;
          const xml = await cf.async("string");
          // 차트에 딸린 파트(스타일·색·내장 통합 문서)
          const parts = [];
          const crels = zip.file(relsPath(cpath)) ? await zip.file(relsPath(cpath)).async("string") : null;
          for (const r of await readRels(zip, cpath)) { if (r.mode === "External") continue; const p = resolve(cpath, r.target), pf = zip.file(p); if (pf) parts.push({ path: p, data: await pf.async("uint8array") }); }
          let spec = null; try { spec = window.FxChart ? FxChart.parse(xml) : null; } catch (e) { spec = null; }
          o = { kind: "chart", spec, chartXml: xml, chartPath: cpath, chartRels: crels, parts, name: (deep(body, "cNvPr", NS.xdr) || {}).getAttribute ? deep(body, "cNvPr", NS.xdr).getAttribute("name") : "" };
        }
        if (!o) continue;
        o.from = pos(kid(an, "from")); o.to = pos(kid(an, "to"));
        const ext = kid(an, "ext"); if (ext) o.ext = { w: +ext.getAttribute("cx") / EMU, h: +ext.getAttribute("cy") / EMU };
        const ap = kid(an, "pos"); if (ap) o.abs = { x: +ap.getAttribute("x") / EMU, y: +ap.getAttribute("y") / EMU };
        o.raw = ser.serializeToString(an); o.anchorType = an.localName; o.dirty = false;
        list.push(o);
      }
      if (list.length) out.set(sh.name, list);
    }
    return out;
  }

  // ---------------- 그리기 (SVG) ----------------
  // 도형 윤곽 경로는 공용(lib/fxshape.js) — 조정값(adj)도 반영
  const geom = (prst, w, h, adj) => window.FxShape.path(prst, w, h, adj);
  const dashOf = (d, lw) => window.FxShape.dashArray(d, lw);
  const LINEY = (p) => p === "line" || /Connector/.test(p);
  // 도형 하나 → <svg> 문자열 (상자 w×h, 회전·뒤집기는 바깥 div 가 한다)
  function svgOf(o, w, h) {
    if (o.kind === "group") {
      let s = `<svg xmlns="http://www.w3.org/2000/svg" width="${w}" height="${h}" overflow="visible">`;
      for (const it of o.items) {
        const x = it.fx * w, y = it.fy * h, iw = it.fw * w, ih = it.fh * h;
        const tf = `translate(${x},${y})` + (it.rot ? ` rotate(${it.rot} ${iw / 2} ${ih / 2})` : "") + (it.flipH || it.flipV ? ` translate(${it.flipH ? iw : 0},${it.flipV ? ih : 0}) scale(${it.flipH ? -1 : 1},${it.flipV ? -1 : 1})` : "");
        s += `<g transform="${tf}">${inner(it, iw, ih)}</g>`;
      }
      return s + "</svg>";
    }
    return `<svg xmlns="http://www.w3.org/2000/svg" width="${w}" height="${h}" overflow="visible">${inner(o, w, h)}</svg>`;
  }
  function inner(o, w, h) {
    if (o.kind === "group") return svgOf(o, w, h).replace(/^<svg[^>]*>|<\/svg>$/g, "");
    const lw = o.lw || 1, line = LINEY(o.prst) || o.kind === "line";
    const stroke = o.line ? `stroke="${o.line}" stroke-width="${lw}"${o.dash && o.dash !== "solid" ? ` stroke-dasharray="${dashOf(o.dash, lw)}"` : ""}` : `stroke="none"`;
    let s = "";
    if (line) {
      let mk = "";
      const id = "m" + Math.random().toString(36).slice(2, 8);
      if (o.tail || o.head) s += `<defs><marker id="${id}" viewBox="0 0 10 10" refX="9" refY="5" markerWidth="${Math.max(4, 5)}" markerHeight="5" orient="auto-start-reverse"><path d="M0,0L10,5L0,10z" fill="${o.line || "#000"}"/></marker></defs>`;
      if (o.tail) mk += ` marker-end="url(#${id})"`; if (o.head) mk += ` marker-start="url(#${id})"`;
      s += `<path d="M0,0L${w},${h}" fill="none" ${stroke}${mk}/>`;
    } else s += `<path d="${geom(o.prst, w, h)}" fill="${o.fill || "none"}"${o.fill && o.fillA < 1 ? ` fill-opacity="${o.fillA}"` : ""} ${stroke}/>`;
    return s;
  }
  // 글자 HTML (도형 안)
  function textHtml(o) {
    if (!o.text || o.kind === "line") return "";
    const al = { ctr: "center", r: "right", just: "justify" }[o.talign] || "left";
    const va = { ctr: "center", b: "flex-end" }[o.tanchor] || "flex-start";
    return `<div class="xd-txt" style="justify-content:${va};text-align:${al};color:${o.tcolor || "#000"};font-size:${(o.tsize || 11) * 4 / 3}px;${o.tbold ? "font-weight:bold;" : ""}">${xesc(o.text).replace(/\n/g, "<br>")}</div>`;
  }

  // ---------------- 쓰기 ----------------
  const pt = (p) => `<xdr:col>${p.col}</xdr:col><xdr:colOff>${Math.round(p.colOff * EMU)}</xdr:colOff><xdr:row>${p.row}</xdr:row><xdr:rowOff>${Math.round(p.rowOff * EMU)}</xdr:rowOff>`;
  const solid = (hex) => `<a:solidFill><a:srgbClr val="${hex.replace("#", "").toUpperCase()}"/></a:solidFill>`;
  function xfrm(o, b, tag = "a:xfrm") {
    return `<${tag}${o.rot ? ` rot="${Math.round(o.rot * 60000)}"` : ""}${o.flipH ? ' flipH="1"' : ""}${o.flipV ? ' flipV="1"' : ""}><a:off x="${Math.round(b.x * EMU)}" y="${Math.round(b.y * EMU)}"/><a:ext cx="${Math.round(b.w * EMU)}" cy="${Math.round(b.h * EMU)}"/></${tag}>`;
  }
  function lnXml(o) {
    if (!o.line) return "<a:ln><a:noFill/></a:ln>";
    const d = o.dash === "dash" ? '<a:prstDash val="dash"/>' : o.dash === "dot" ? '<a:prstDash val="sysDot"/>' : "";
    return `<a:ln w="${Math.round((o.lw || 1) * 0.75 * 12700)}">${solid(o.line)}${d}${o.head ? `<a:headEnd type="${o.head}"/>` : ""}${o.tail ? `<a:tailEnd type="${o.tail}"/>` : ""}</a:ln>`;
  }
  function txXml(o) {
    const al = o.talign === "ctr" ? "ctr" : o.talign === "r" ? "r" : "l";
    const lines = (o.text || "").split("\n");
    const rpr = `<a:rPr lang="ko-KR" altLang="en-US" sz="${Math.round((o.tsize || 11) * 100)}"${o.tbold ? ' b="1"' : ""}>${solid(o.tcolor || "#000000")}<a:latin typeface="+mn-lt"/><a:ea typeface="+mn-ea"/></a:rPr>`;
    const ps = lines.map((l) => `<a:p><a:pPr algn="${al}"/>${l ? `<a:r>${rpr}<a:t>${xesc(l)}</a:t></a:r>` : `<a:endParaRPr lang="ko-KR" sz="${Math.round((o.tsize || 11) * 100)}"/>`}</a:p>`).join("");
    return `<xdr:txBody><a:bodyPr vertOverflow="clip" horzOverflow="clip" wrap="square" rtlCol="0" anchor="${o.tanchor === "ctr" ? "ctr" : o.tanchor === "b" ? "b" : "t"}"/><a:lstStyle/>${ps}</xdr:txBody>`;
  }
  // 도형 → 앵커 XML (id 는 나중에 매김)
  function anchorXml(o, a) {
    const head = `<xdr:twoCellAnchor editAs="oneCell"><xdr:from>${pt(a.from)}</xdr:from><xdr:to>${pt(a.to)}</xdr:to>`, tail = `<xdr:clientData/></xdr:twoCellAnchor>`;
    const b = a.box, name = xesc(o.name || "도형");
    if (o.kind === "chart") {
      return head + `<xdr:graphicFrame macro=""><xdr:nvGraphicFramePr><xdr:cNvPr id="0" name="${xesc(o.name || "차트")}"/><xdr:cNvGraphicFramePr/></xdr:nvGraphicFramePr><xdr:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/></xdr:xfrm><a:graphic><a:graphicData uri="${NS.c}"><c:chart xmlns:c="${NS.c}" xmlns:r="${NS.r}" r:id="${a.rid}"/></a:graphicData></a:graphic></xdr:graphicFrame>` + tail;
    }
    if (o.kind === "line") {
      return head + `<xdr:cxnSp macro=""><xdr:nvCxnSpPr><xdr:cNvPr id="0" name="${name}"/><xdr:cNvCxnSpPr/></xdr:nvCxnSpPr><xdr:spPr>${xfrm(o, b)}<a:prstGeom prst="${o.prst === "line" ? "line" : o.prst}"><a:avLst/></a:prstGeom>${lnXml(o)}</xdr:spPr></xdr:cxnSp>` + tail;
    }
    const fill = o.fill ? solid(o.fill) : "<a:noFill/>";
    return head + `<xdr:sp macro="" textlink=""><xdr:nvSpPr><xdr:cNvPr id="0" name="${name}"/><xdr:cNvSpPr${o.kind === "text" ? ' txBox="1"' : ""}/></xdr:nvSpPr><xdr:spPr>${xfrm(o, b)}<a:prstGeom prst="${o.prst || "rect"}"><a:avLst/></a:prstGeom>${fill}${lnXml(o)}</xdr:spPr>${txXml(o)}</xdr:sp>` + tail;
  }
  // 원본 앵커에서 위치만 바꾸기(묶음·차트·고치지 않은 서식 유지)
  function moveRaw(raw, a) {
    const E = (v) => Math.round(v * EMU);
    let s = raw;
    if (/^<(\w+:)?absoluteAnchor/.test(s)) {
      s = s.replace(/<((\w+:)?)pos x="-?\d+" y="-?\d+"\/>/, (m, p) => `<${p}pos x="${E(a.box.x)}" y="${E(a.box.y)}"/>`);
      s = s.replace(/<((\w+:)?)ext cx="\d+" cy="\d+"\/>/, (m, p) => `<${p}ext cx="${E(a.box.w)}" cy="${E(a.box.h)}"/>`);
    } else {
      s = s.replace(/<((\w+:)?)from>[\s\S]*?<\/(\w+:)?from>/, (m, p) => `<${p}from>${pt(a.from).replace(/xdr:/g, p)}</${p}from>`);
      if (/<(\w+:)?to>/.test(s)) s = s.replace(/<((\w+:)?)to>[\s\S]*?<\/(\w+:)?to>/, (m, p) => `<${p}to>${pt(a.to).replace(/xdr:/g, p)}</${p}to>`);
      else s = s.replace(/<((\w+:)?)ext cx="\d+" cy="\d+"\/>/, (m, p) => `<${p}ext cx="${E(a.box.w)}" cy="${E(a.box.h)}"/>`);
    }
    // 도형 자체 xfrm(첫 a:off · a:ext)도 맞춘다
    s = s.replace(/<((\w+:)?)off x="-?\d+" y="-?\d+"\/>(\s*)<((\w+:)?)ext cx="\d+" cy="\d+"\/>/, (m, p, q, sp, p2) => `<${p}off x="${E(a.box.x)}" y="${E(a.box.y)}"/>${sp}<${p2}ext cx="${E(a.box.w)}" cy="${E(a.box.h)}"/>`);
    return s;
  }
  function nextFree(zip, dir, base, ext) { let n = 1; while (zip.file(`${dir}/${base}${n}.${ext}`)) n++; return n; }
  // xlsx 바이트(ExcelJS 가 쓴 것)에 도형·차트 덧붙이기
  // sheets: [{ name, objs: [{ o, a:{from,to,box} }] }],  valueOf(ref) → [[값]]
  async function write(bytes, sheets, valueOf) {
    if (!sheets.some((s) => s.objs.length)) return bytes;
    const zip = await JSZip.loadAsync(bytes);
    let ct = await zip.file("[Content_Types].xml").async("string");
    const addCT = (part, type) => { if (!ct.includes(`PartName="/${part}"`)) ct = ct.replace("</Types>", `<Override PartName="/${part}" ContentType="${type}"/></Types>`); };
    const addDefault = (ext, type) => { if (!new RegExp(`Extension="${ext}"`, "i").test(ct)) ct = ct.replace("</Types>", `<Default Extension="${ext}" ContentType="${type}"/></Types>`); };
    const paths = await sheetPaths(zip);
    const usedChart = new Set();
    for (const s of sheets) {
      if (!s.objs.length) continue;
      const sp = paths.find((p) => p.name === s.name); if (!sp) continue;
      const srel = relsPath(sp.path);
      let srels = zip.file(srel) ? await zip.file(srel).async("string") : `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<Relationships xmlns="${NS.rel}"></Relationships>`;
      const rels = await readRels(zip, sp.path);
      let dr = rels.find((r) => r.type === T_DRAWING), dpath, dxml;
      if (dr) { dpath = resolve(sp.path, dr.target); dxml = await zip.file(dpath).async("string"); }
      else {
        const n = nextFree(zip, "xl/drawings", "drawing", "xml"); dpath = `xl/drawings/drawing${n}.xml`;
        dxml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<xdr:wsDr xmlns:xdr="${NS.xdr}" xmlns:a="${NS.a}"></xdr:wsDr>`;
        let rid = 1; while (new RegExp(`Id="rId${rid}"`).test(srels)) rid++;
        srels = srels.replace("</Relationships>", `<Relationship Id="rId${rid}" Type="${T_DRAWING}" Target="../drawings/drawing${n}.xml"/></Relationships>`);
        zip.file(srel, srels);
        let sx = await zip.file(sp.path).async("string");
        if (!/xmlns:r=/.test(sx.slice(0, 600))) sx = sx.replace(/<worksheet\b/, `<worksheet xmlns:r="${NS.r}"`);
        const tag = `<drawing r:id="rId${rid}"/>`;
        const m = /<(legacyDrawing|legacyDrawingHF|picture|oleObjects|controls|webPublishItems|tableParts|extLst)\b/.exec(sx);
        sx = m ? sx.slice(0, m.index) + tag + sx.slice(m.index) : sx.replace("</worksheet>", tag + "</worksheet>");
        zip.file(sp.path, sx);
        zip.file(dpath, dxml); addCT(dpath, CT_DRAWING);
      }
      // 도형 그리기 관계(차트)
      const drel = relsPath(dpath);
      let drels = zip.file(drel) ? await zip.file(drel).async("string") : `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<Relationships xmlns="${NS.rel}"></Relationships>`;
      const newRid = () => { let i = 1; while (new RegExp(`Id="rId${i}"`).test(drels)) i++; return "rId" + i; };
      let maxId = 0; dxml.replace(/<xdr:cNvPr id="(\d+)"/g, (m, n) => { maxId = Math.max(maxId, +n); });
      let add = "";
      for (const { o, a } of s.objs) {
        let x;
        if (o.kind === "chart") {
          // 차트 파트: 원본은 그대로(캐시만 새로), 새 차트는 toXml
          let cpath = o.chartPath, cxml;
          if (cpath && !usedChart.has(cpath) && !zip.file(cpath)) {
            cxml = refreshCache(o.dirtySpec ? FxChart.toXml(o.spec) : o.chartXml, valueOf);
            if (!o.dirtySpec && o.chartRels) {
              zip.file(relsPath(cpath), o.chartRels);
              for (const p of o.parts) { if (!zip.file(p.path)) zip.file(p.path, p.data); const ext = p.path.split(".").pop().toLowerCase(); if (/colors\d*\.xml$/.test(p.path)) addCT(p.path, "application/vnd.ms-office.chartcolorstyle+xml"); else if (/style\d*\.xml$/.test(p.path)) addCT(p.path, "application/vnd.ms-office.chartstyle+xml"); else if (ext === "xlsx") addDefault("xlsx", "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"); else if (ext === "bin") addDefault("bin", "application/vnd.openxmlformats-officedocument.oleObject"); }
            }
          } else {
            cpath = `xl/charts/chart${nextFree(zip, "xl/charts", "chart", "xml")}.xml`;
            cxml = refreshCache(FxChart.toXml(o.spec), valueOf);
          }
          usedChart.add(cpath);
          zip.file(cpath, cxml); addCT(cpath, CT_CHART);
          const rid = newRid();
          drels = drels.replace("</Relationships>", `<Relationship Id="${rid}" Type="${T_CHART}" Target="../charts/${cpath.split("/").pop()}"/></Relationships>`);
          if (o.raw && !o.dirtyShape) x = moveRaw(o.raw, a).replace(/(<(\w+:)?chart\b[^>]*?\b)(\w+:)?id="[^"]*"/, `$1r:id="${rid}"`).replace(/(<(\w+:)?chart\b)(?![^>]*xmlns:r=)/, `$1 xmlns:r="${NS.r}"`);
          else x = anchorXml(o, { ...a, rid });
        } else if (o.raw && !o.dirtyShape) x = o.dirty ? moveRaw(o.raw, a) : o.raw;
        else x = anchorXml(o, a);
        // 원본 묶음 안 그림 채우기(r:embed)는 관계를 못 옮기므로 뺀다
        x = x.replace(/<a:blipFill\b[\s\S]*?<\/a:blipFill>/g, "<a:noFill/>");
        x = x.replace(/(<(\w+:)?cNvPr\b[^>]*?\bid=")\d+"/g, (m, p) => p + ++maxId + '"');
        add += x;
      }
      dxml = dxml.replace(/<\/(\w+:)?wsDr>\s*$/, (m) => add + m);
      zip.file(dpath, dxml);
      if (/<Relationship\b/.test(drels)) zip.file(drel, drels);
    }
    zip.file("[Content_Types].xml", ct);
    return await zip.generateAsync({ type: "uint8array", compression: "DEFLATE" });
  }
  // 차트 XML 안 캐시를 지금 칸 값으로
  function refreshCache(xml, valueOf) {
    if (!valueOf) return xml;
    try {
      const doc = parseXml(xml);
      for (const tag of ["numRef", "strRef"]) for (const ref of [...doc.getElementsByTagNameNS(NS.c, tag)]) {
        const f = kid(ref, "f", NS.c); if (!f) continue;
        const vals = valueOf(f.textContent); if (!vals) continue;
        const flat = vals.flat();
        const cache = kid(ref, tag === "numRef" ? "numCache" : "strCache", NS.c); if (!cache) continue;
        for (const p of kids(cache, "pt", NS.c)) cache.removeChild(p);
        let cnt = kid(cache, "ptCount", NS.c);
        if (!cnt) { cnt = doc.createElementNS(NS.c, "c:ptCount"); cache.appendChild(cnt); }
        cnt.setAttribute("val", String(flat.length));
        flat.forEach((v, i) => {
          if (v == null || v === "" || (tag === "numRef" && typeof v !== "number")) return;
          const p = doc.createElementNS(NS.c, "c:pt"); p.setAttribute("idx", String(i));
          const vv = doc.createElementNS(NS.c, "c:v"); vv.textContent = String(v); p.appendChild(vv); cache.appendChild(p);
        });
      }
      return new XMLSerializer().serializeToString(doc);
    } catch { return xml; }
  }

  // 메뉴용 도형 목록
  const SHAPES = [...window.FxShape.MENU, ["textBox", "글상자"]];
  window.FxSheetDraw = { read, write, svgOf, textHtml, geom, SHAPES, EMU };
})();
