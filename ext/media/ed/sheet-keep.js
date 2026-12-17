// 한장 에디터 — 표 편집기: ExcelJS 가 저장하며 버리는 부품(피벗 표 · 피벗 캐시 · 매크로 vbaProject.bin · 리본 customUI)을
// 원본 zip 에서 다시 옮겨 싣고, 피벗 표를 원본 범위로 다시 집계한다.
// 전역 FxSheetKeep 하나만 만든다. JSZip · DOMParser 만 쓴다(바깥 요청 없음). node 시험에서도 돈다(globalThis).
(function () {
  "use strict";
  const G = typeof window !== "undefined" ? window : globalThis;
  const T = {
    pivotTable: "http://schemas.openxmlformats.org/officeDocument/2006/relationships/pivotTable",
    pivotCache: "http://schemas.openxmlformats.org/officeDocument/2006/relationships/pivotCacheDefinition",
    officeDoc: "http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument",
    rel: "http://schemas.openxmlformats.org/package/2006/relationships",
    r: "http://schemas.openxmlformats.org/officeDocument/2006/relationships",
  };
  const isVbaRel = (t) => /\/vbaProject$/.test(t || "");
  const isUiRel = (t) => /ui\/extensibility$|\/customUI$/i.test(t || "");
  const parse = (s) => new G.DOMParser().parseFromString(s, "application/xml");
  const lname = (n) => n.localName || String(n.nodeName).split(":").pop();
  function els(n, name) { const out = []; const walk = (x) => { for (let c = x.firstChild; c; c = c.nextSibling) if (c.nodeType === 1) { if (lname(c) === name) out.push(c); walk(c); } }; walk(n); return out; }
  const kids = (n, name) => { const out = []; if (n) for (let c = n.firstChild; c; c = c.nextSibling) if (c.nodeType === 1 && lname(c) === name) out.push(c); return out; };
  const kid = (n, name) => kids(n, name)[0] || null;
  const rid = (e) => { for (const a of [...e.attributes]) if (lname(a) === "id" && /relationships$/.test(a.namespaceURI || "") || a.name === "r:id") return a.value; return null; };
  const xesc = (s) => String(s).replace(/&/g, "&amp;").replace(/</g, "&lt;").replace(/>/g, "&gt;").replace(/"/g, "&quot;");
  const unesc = (s) => String(s).replace(/&quot;/g, '"').replace(/&apos;/g, "'").replace(/&lt;/g, "<").replace(/&gt;/g, ">").replace(/&amp;/g, "&");

  // ---------- 경로 · 관계 ----------
  const relsPath = (p) => { const i = p.lastIndexOf("/"); return (i < 0 ? "" : p.slice(0, i + 1)) + "_rels/" + p.slice(i + 1) + ".rels"; };
  function resolve(base, target) {
    if (target.startsWith("/")) return target.slice(1);
    const parts = base.split("/"); parts.pop();
    for (const p of target.split("/")) { if (p === "..") parts.pop(); else if (p !== "." && p !== "") parts.push(p); }
    return parts.join("/");
  }
  function relTarget(from, to) {   // from 파트 기준 to 의 상대 경로
    const a = from.split("/"); a.pop(); const b = to.split("/");
    let i = 0; while (i < a.length && i < b.length - 1 && a[i] === b[i]) i++;
    return "../".repeat(a.length - i) + b.slice(i).join("/");
  }
  async function readRels(zip, part) {
    const f = zip.file(relsPath(part)); if (!f) return [];
    const d = parse(await f.async("string"));
    return els(d, "Relationship").map((r) => ({ id: r.getAttribute("Id"), type: r.getAttribute("Type"), target: r.getAttribute("Target"), mode: r.getAttribute("TargetMode"), path: r.getAttribute("TargetMode") === "External" ? null : resolve(part, r.getAttribute("Target")) }));
  }
  async function addRel(zip, part, type, toPath) {
    const rp = relsPath(part), f = zip.file(rp);
    let x = f ? await f.async("string") : `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<Relationships xmlns="${T.rel}"></Relationships>`;
    let n = 1; while (new RegExp(`Id="rId${n}"`).test(x)) n++;
    const id = "rId" + n;
    x = x.replace(/<\/Relationships>\s*$/, `<Relationship Id="${id}" Type="${type}" Target="${xesc(relTarget(part, toPath))}"/></Relationships>`);
    if (!/<Relationship\b/.test(x.replace(/<Relationships\b/, ""))) x = x.replace(/<Relationships([^>]*)\/>/, `<Relationships$1><Relationship Id="${id}" Type="${type}" Target="${xesc(relTarget(part, toPath))}"/></Relationships>`);
    zip.file(rp, x);
    return id;
  }
  async function mainPart(zip) {
    const r = (await readRels(zip, "")).find((x) => x.type === T.officeDoc || /\/officeDocument$/.test(x.type || ""));
    return r ? r.path : "xl/workbook.xml";
  }
  // 시트 이름 → 경로
  async function sheets(zip, wbPath) {
    const wb = parse(await zip.file(wbPath).async("string")), rels = await readRels(zip, wbPath);
    return els(wb, "sheet").map((s) => { const r = rels.find((x) => x.id === rid(s)); return { name: s.getAttribute("name"), path: r && r.path }; }).filter((s) => s.path);
  }
  // [Content_Types].xml
  function ctInfo(xml) {
    const d = parse(xml), def = new Map(), ovr = new Map();
    for (const e of els(d, "Default")) def.set(String(e.getAttribute("Extension")).toLowerCase(), e.getAttribute("ContentType"));
    for (const e of els(d, "Override")) ovr.set(e.getAttribute("PartName"), e.getAttribute("ContentType"));
    return { def, ovr };
  }

  // ---------- 셀 주소 ----------
  const colIdx = (s) => { let n = 0; for (const ch of s.toUpperCase()) n = n * 26 + ch.charCodeAt(0) - 64; return n - 1; };
  const colName = (c) => { let s = ""; c++; while (c > 0) { const m = (c - 1) % 26; s = String.fromCharCode(65 + m) + s; c = Math.floor((c - 1) / 26); } return s; };
  function parseA1(ref) {
    const m = /^\$?([A-Za-z]{1,3})\$?(\d+)(?::\$?([A-Za-z]{1,3})\$?(\d+))?$/.exec(String(ref || "").trim()); if (!m) return null;
    const r1 = +m[2] - 1, c1 = colIdx(m[1]), r2 = m[3] ? +m[4] - 1 : r1, c2 = m[3] ? colIdx(m[3]) : c1;
    return { r1: Math.min(r1, r2), c1: Math.min(c1, c2), r2: Math.max(r1, r2), c2: Math.max(c1, c2) };
  }
  const a1 = (g) => colName(g.c1) + (g.r1 + 1) + (g.r1 === g.r2 && g.c1 === g.c2 ? "" : ":" + colName(g.c2) + (g.r2 + 1));

  // ---------- 1. 훑기 ----------
  const itemVal = (e) => { const t = lname(e), v = e.getAttribute("v"); return t === "n" ? +v : t === "b" ? v === "1" || v === "true" : t === "m" ? null : v; };
  async function scan(bytes) {
    const zip = await G.JSZip.loadAsync(bytes);
    const out = { vba: false, pivots: [], other: [] };
    const wbPath = await mainPart(zip); if (!zip.file(wbPath)) return out;
    const wrels = await readRels(zip, wbPath);
    out.vba = wrels.some((r) => isVbaRel(r.type) && r.path && zip.file(r.path));
    for (const r of wrels) if (isVbaRel(r.type) && r.path) out.other.push(r.path);
    for (const r of await readRels(zip, "")) if (isUiRel(r.type) && r.path) out.other.push(r.path);
    const wb = parse(await zip.file(wbPath).async("string"));
    const cacheIdOf = new Map();   // 캐시 경로 → cacheId
    for (const pc of els(wb, "pivotCache")) { const r = wrels.find((x) => x.id === rid(pc)); if (r) cacheIdOf.set(r.path, pc.getAttribute("cacheId")); }
    for (const sh of await sheets(zip, wbPath)) {
      for (const r of await readRels(zip, sh.path)) {
        if (r.type !== T.pivotTable || !r.path || !zip.file(r.path)) continue;
        try { out.pivots.push(await readPivot(zip, sh.name, r.path, cacheIdOf)); } catch (e) { out.pivots.push({ sheet: sh.name, path: r.path, error: String(e && e.message || e) }); }
      }
    }
    for (const p of Object.keys(zip.files)) if (/^xl\/(pivotTables|pivotCache|slicers|slicerCaches|timelines|timelineCaches|activeX|ctrlProps|embeddings|externalLinks|queryTables|model)\/|^xl\/connections\.xml$/.test(p) && !zip.files[p].dir && !/\/_rels\//.test(p)) out.other.push(p);
    // 배너 안내용 이름
    const has = (re) => out.other.some((p) => re.test(p));
    out.extras = [has(/slicer/) && "슬라이서", has(/timeline/) && "시간 표시 막대", has(/activeX|ctrlProps/) && "컨트롤", has(/embeddings/) && "포함된 개체", has(/connections|queryTables|model\//) && "외부 데이터 연결", has(/externalLinks/) && "외부 통합 문서 링크"].filter(Boolean);
    return out;
  }
  async function readPivot(zip, sheet, path, cacheIdOf) {
    const d = parse(await zip.file(path).async("string")), root = d.documentElement;
    const cr = (await readRels(zip, path)).find((x) => x.type === T.pivotCache);
    const loc = kid(root, "location");
    const p = {
      sheet, path, name: root.getAttribute("name"), cacheId: root.getAttribute("cacheId"),
      location: parseA1(loc && loc.getAttribute("ref")),
      firstHeaderRow: +(loc && loc.getAttribute("firstHeaderRow") || 0), firstDataRow: +(loc && loc.getAttribute("firstDataRow") || 0), firstDataCol: +(loc && loc.getAttribute("firstDataCol") || 0),
      grandRow: root.getAttribute("rowGrandTotals") !== "0", grandCol: root.getAttribute("colGrandTotals") !== "0",
      dataOnRows: root.getAttribute("dataOnRows") === "1", compact: root.getAttribute("compact") !== "0",
      rowHeader: root.getAttribute("rowHeaderCaption"), colHeader: root.getAttribute("colHeaderCaption"), grandCaption: root.getAttribute("grandTotalCaption"),
      rowFields: kids(kid(root, "rowFields"), "field").map((f) => +f.getAttribute("x")),
      colFields: kids(kid(root, "colFields"), "field").map((f) => +f.getAttribute("x")),
      dataFields: kids(kid(root, "dataFields"), "dataField").map((f) => ({ name: f.getAttribute("name"), fld: +f.getAttribute("fld"), subtotal: f.getAttribute("subtotal") || "sum", numFmtId: f.getAttribute("numFmtId") })),
      pageFields: kids(kid(root, "pageFields"), "pageField").map((f) => ({ fld: +f.getAttribute("fld"), item: f.getAttribute("item") == null ? null : +f.getAttribute("item") })),
      fieldItems: kids(kid(root, "pivotFields"), "pivotField").map((pf) => kids(kid(pf, "items"), "item").filter((i) => !i.getAttribute("t")).map((i) => ({ x: +i.getAttribute("x"), h: i.getAttribute("h") === "1" }))),
      cachePath: cr ? cr.path : null, cacheFields: [], cacheItems: [], source: { sheet: null, ref: null, name: null },
    };
    if (p.cachePath && cacheIdOf && cacheIdOf.has(p.cachePath)) p.cacheId = cacheIdOf.get(p.cachePath);
    if (p.cachePath && zip.file(p.cachePath)) {
      const c = parse(await zip.file(p.cachePath).async("string")).documentElement;
      const ws = els(c, "worksheetSource")[0];
      if (ws) p.source = { sheet: ws.getAttribute("sheet"), ref: ws.getAttribute("ref"), name: ws.getAttribute("name") };
      for (const cf of kids(kid(c, "cacheFields"), "cacheField")) {
        p.cacheFields.push(cf.getAttribute("name"));
        const si = kid(cf, "sharedItems");
        p.cacheItems.push(si ? [...si.childNodes].filter((x) => x.nodeType === 1).map(itemVal) : []);
      }
    }
    return p;
  }

  // ---------- 2. 옮겨 싣기 ----------
  async function carry(origBytes, outBytes, opts = {}) {
    const O = await G.JSZip.loadAsync(origBytes), Z = await G.JSZip.loadAsync(outBytes);
    const report = { copied: [], skipped: [] };
    const oWb = await mainPart(O), zWb = await mainPart(Z);
    if (!O.file(oWb) || !Z.file(zWb)) return outBytes;
    const oCt = ctInfo(await O.file("[Content_Types].xml").async("string"));
    let ct = await Z.file("[Content_Types].xml").async("string");
    const zCt = () => ctInfo(ct);
    const ensureCT = (path) => {
      const pn = "/" + path, cur = zCt(); if (cur.ovr.has(pn)) return;
      const ext = (path.split(".").pop() || "").toLowerCase();
      if (oCt.ovr.has(pn)) { ct = ct.replace(/<\/Types>\s*$/, `<Override PartName="${xesc(pn)}" ContentType="${xesc(oCt.ovr.get(pn))}"/></Types>`); return; }
      if (!cur.def.has(ext) && oCt.def.has(ext)) ct = ct.replace(/<\/Types>\s*$/, `<Default Extension="${xesc(ext)}" ContentType="${xesc(oCt.def.get(ext))}"/></Types>`);
    };
    const seen = new Set();
    // 파트 하나와 그 관계로 이어진 파트들 복사(이미 있으면 그대로 둔다)
    async function copyTree(path) {
      if (!path || seen.has(path)) return; seen.add(path);
      const f = O.file(path); if (!f) return;
      if (!Z.file(path)) { Z.file(path, await f.async("uint8array")); report.copied.push(path); }
      ensureCT(path);
      const rp = relsPath(path);
      if (O.file(rp) && !Z.file(rp)) Z.file(rp, await O.file(rp).async("uint8array"));
      for (const r of await readRels(O, path)) if (r.path && r.mode !== "External") await copyTree(r.path);
    }
    // 시트 이름 맞추기(원래 이름 → 지금 이름)
    const ren = new Map(); let deleted = new Set();
    if (opts.sheets) {
      for (const s of opts.sheets) if (s.orig != null) ren.set(s.orig, s.name);
      const kept = new Set(opts.sheets.map((s) => s.orig).filter((x) => x != null));
      for (const s of await sheets(O, oWb)) if (!kept.has(s.name)) deleted.add(s.name);
    }
    const nowName = (n) => (ren.has(n) ? ren.get(n) : deleted.has(n) ? null : n);
    const zSheets = await sheets(Z, zWb);
    const oRels = await readRels(O, oWb), zRels = await readRels(Z, zWb);

    // (가) 매크로 · 리본
    const vba = oRels.filter((r) => isVbaRel(r.type) && r.path && O.file(r.path));
    if (vba.length) {
      for (const r of vba) { await copyTree(r.path); if (!zRels.some((x) => isVbaRel(x.type))) await addRel(Z, zWb, r.type, r.path); }
      const want = oCt.ovr.get("/" + oWb);
      const type = want && /macroEnabled/i.test(want) ? want : "application/vnd.ms-excel.sheet.macroEnabled.main+xml";
      const pn = "/" + zWb;
      if (zCt().ovr.has(pn)) ct = ct.replace(new RegExp(`(<Override\\b[^>]*PartName="${pn.replace(/[.*+?^${}()|[\]\\/]/g, "\\$&")}"[^>]*ContentType=")[^"]*(")`), `$1${type}$2`).replace(new RegExp(`(<Override\\b[^>]*ContentType=")[^"]*("[^>]*PartName="${pn.replace(/[.*+?^${}()|[\]\\/]/g, "\\$&")}")`), `$1${type}$2`);
      else ct = ct.replace(/<\/Types>\s*$/, `<Override PartName="${pn}" ContentType="${type}"/></Types>`);
      // 매크로에 딸린 바깥 공유 이름(codeName)은 workbookPr 에 — ExcelJS 가 지우면 원본 값을 되살린다
      const ow = await O.file(oWb).async("string"), cn = /<workbookPr\b[^>]*\bcodeName="([^"]*)"/.exec(ow);
      if (cn) { let zw = await Z.file(zWb).async("string"); if (!/<workbookPr\b[^>]*\bcodeName=/.test(zw)) { zw = /<workbookPr\b/.test(zw) ? zw.replace(/<workbookPr\b/, `<workbookPr codeName="${cn[1]}"`) : zw; Z.file(zWb, zw); } }
    }
    const rootRels = await readRels(O, "");
    const zRoot = await readRels(Z, "");
    for (const r of rootRels) if (isUiRel(r.type) && r.path && O.file(r.path) && !zRoot.some((x) => x.path === r.path)) { await copyTree(r.path); await addRel(Z, "", r.type, r.path); }

    // (나) 피벗 캐시 · 피벗 표
    const owx = parse(await O.file(oWb).async("string"));
    const caches = els(owx, "pivotCache").map((pc) => ({ cacheId: pc.getAttribute("cacheId"), path: (oRels.find((r) => r.id === rid(pc)) || {}).path })).filter((c) => c.path && O.file(c.path));
    let zw = await Z.file(zWb).async("string");
    const cachePaths = [];
    if (caches.length && !/<(\w+:)?pivotCaches\b/.test(zw)) {
      let items = "";
      const zr2 = await readRels(Z, zWb);
      for (const c of caches) {
        await copyTree(c.path); cachePaths.push(c.path);
        const have = zr2.find((r) => r.path === c.path);
        const id = have ? have.id : await addRel(Z, zWb, T.pivotCache, c.path);
        items += `<pivotCache cacheId="${xesc(c.cacheId)}" r:id="${id}"/>`;
      }
      const pre = (/<(\w+:)?workbook\b/.exec(zw) || [])[1] || "";
      const block = `<${pre}pivotCaches>${pre ? items.replace(/<pivotCache /g, `<${pre}pivotCache `) : items}</${pre}pivotCaches>`;
      const m = new RegExp(`<(${pre})?(smartTagPr|smartTagTypes|webPublishing|fileRecoveryPr|webPublishObjects|extLst)\\b`).exec(zw);
      zw = m ? zw.slice(0, m.index) + block + zw.slice(m.index) : zw.replace(new RegExp(`</${pre}workbook>\\s*$`), block + `</${pre}workbook>`);
      if (!/xmlns:r=/.test(zw.slice(0, zw.indexOf(">", zw.indexOf("workbook"))))) zw = zw.replace(new RegExp(`<${pre}workbook\\b`), `<${pre}workbook xmlns:r="${T.r}"`);
      Z.file(zWb, zw);
    }
    // 시트의 피벗 표
    let idx = 0;
    const sources = new Map((opts.pivotSources || []).map((s) => [s.pivot, s]));
    const cacheEdits = new Map();   // 캐시 경로 → { sheet, ref }
    for (const s of await sheets(O, oWb)) {
      for (const r of await readRels(O, s.path)) {
        if (r.type !== T.pivotTable || !r.path || !O.file(r.path)) continue;
        const myIdx = idx++;
        const nn = nowName(s.name), zs = nn != null && zSheets.find((x) => x.name === nn);
        if (!zs) { report.skipped.push(r.path); continue; }
        const zr = await readRels(Z, zs.path);
        if (!zr.some((x) => x.path === r.path)) { await copyTree(r.path); await addRel(Z, zs.path, T.pivotTable, r.path); }
        const cr = (await readRels(O, r.path)).find((x) => x.type === T.pivotCache);
        if (cr && sources.has(myIdx)) cacheEdits.set(cr.path, sources.get(myIdx));
      }
    }
    // 캐시 정의: 원본 시트 이름 바꿈 · 다시 집계 범위 · 열 때 새로 고침
    for (const cp of cachePaths) {
      if (!Z.file(cp)) continue;
      let x = await Z.file(cp).async("string");
      x = x.replace(/<(\w+:)?worksheetSource\b[^>]*?\/?>/, (tag) => {
        const sm = /\bsheet="([^"]*)"/.exec(tag);
        const e = cacheEdits.get(cp);
        let t = tag;
        const setA = (name, val) => { const re = new RegExp(`\\b${name}="[^"]*"`); t = re.test(t) ? t.replace(re, `${name}="${xesc(val)}"`) : t.replace(/(<(\w+:)?worksheetSource)\b/, `$1 ${name}="${xesc(val)}"`); };
        if (sm) { const nm = nowName(unesc(sm[1])); if (nm != null && nm !== unesc(sm[1])) setA("sheet", nm); }
        if (e && e.sheet) setA("sheet", e.sheet);
        if (e && e.ref) setA("ref", e.ref);
        return t;
      });
      x = x.replace(/<(\w+:)?pivotCacheDefinition\b[^>]*>/, (tag) => (/\brefreshOnLoad="/.test(tag) ? tag.replace(/\brefreshOnLoad="[^"]*"/, 'refreshOnLoad="1"') : tag.replace(/(<(\w+:)?pivotCacheDefinition)\b/, '$1 refreshOnLoad="1"')));
      Z.file(cp, x);
    }
    // (나-2) 배치를 바꿨거나 새로 만든 피벗: 정의 · 캐시 · 레코드를 새로 쓴다
    if (opts.pivotSpecs && opts.pivotSpecs.some((s) => s.dirty || s.isNew)) {
      const ctRef = { get: () => ct, set: (v) => { ct = v; } };
      report.pivots = await writePivots(Z, zWb, opts.pivotSpecs, opts.getVal, ctRef);
    }
    // (다) 슬라이서 · 타임라인 · ActiveX/양식 컨트롤 · 포함된 개체 · 외부 데이터 연결(쿼리 표) · 외부 통합 문서 링크
    await carryExtras({ O, Z, oWb, zWb, oRels, copyTree, nowName, report, ensureCT, ctRef: { get: () => ct, set: (v) => { ct = v; } } });
    Z.file("[Content_Types].xml", ct);
    carry.last = report;
    return await Z.generateAsync({ type: "uint8array", compression: "DEFLATE" });
  }

  // ---------- 2-1. 그 밖의 부품 옮겨 싣기 ----------
  // ExcelJS 가 저장하며 버리는 것: 원본 XML 조각을 그대로 떼어 와 새 파일의 제자리(스키마 순서)에 넣고, 조각이 가리키는 관계(r:id)는 새 번호로 바꾼다.
  const WB_TYPES = /\/(slicerCache|timelineCache|connections|externalLink|powerPivotData|customXml)$/;
  // 통합 문서 extLst: x14 슬라이서 캐시 · x15 표 슬라이서 캐시 · x15 타임라인 캐시 · x15 데이터 모델
  const WB_EXT = ["{BBE1A952-AA13-448e-AADC-164F8A28A991}", "{46F421CA-312F-682F-3DD2-61675219B42D}", "{D0CA8CA8-9F24-4464-BF8E-62219DCF47F9}", "{FCE2AD5D-F65C-4FA6-A056-5C36A1767C68}"];
  // 시트 extLst: x14 슬라이서 목록 · x15 표 슬라이서 목록 · x15 타임라인
  const SH_EXT = ["{A8765BA9-456A-4dab-B4F3-ACF838C121DE}", "{3A4CF648-6AED-40f4-86FF-DC5316D8AED3}", "{7E03D99C-DC04-49d9-9315-930204A7B6E9}"];
  const T_TABLE = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/table";
  const T_QT = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/queryTable";
  const T_DRAW = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/drawing";
  const T_VML = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/vmlDrawing";
  const esc = (s) => s.replace(/[.*+?^${}()|[\]\\/]/g, "\\$&");
  // <ext uri="…">…</ext> 조각(안에 ext 가 또 있어도 짝을 맞춘다)
  function extBlocks(xml, uris) {
    const out = [], re = /<((?:\w+:)?ext)\b[^>]*\buri="([^"]+)"[^>]*>/g; let m;
    while ((m = re.exec(xml))) {
      if (!uris.includes(m[2])) continue;
      const tag = m[1], open = new RegExp(`<${esc(tag)}\\b`, "g"), close = `</${tag}>`;
      let depth = 1, p = re.lastIndex;
      while (depth > 0) { const c = xml.indexOf(close, p); if (c < 0) break; open.lastIndex = p; const o = open.exec(xml); if (o && o.index < c) { depth++; p = o.index + 1; } else { depth--; p = c + close.length; } }
      out.push({ uri: m[2], xml: xml.slice(m.index, p) }); re.lastIndex = p;
    }
    return out;
  }
  // 최상위 요소 조각(필요하면 둘러싼 mc:AlternateContent 까지)
  function topBlock(xml, name) {
    const m = new RegExp(`<(\\w+:)?${name}\\b`).exec(xml); if (!m) return null;
    const pre = m[1] || "", close = `</${pre}${name}>`;
    const selfEnd = xml.indexOf(">", m.index); let end;
    if (xml[selfEnd - 1] === "/") end = selfEnd + 1; else { const c = xml.indexOf(close, m.index); if (c < 0) return null; end = c + close.length; }
    // <mc:AlternateContent><mc:Choice …><controls>…</controls></mc:Choice>[<mc:Fallback>…</mc:Fallback>]</mc:AlternateContent>
    const ac = xml.lastIndexOf("<mc:AlternateContent", m.index);
    if (ac >= 0 && /^<mc:AlternateContent\b[^>]*>\s*<mc:Choice\b[^>]*>\s*$/.test(xml.slice(ac, m.index))) {
      const e2 = xml.indexOf("</mc:AlternateContent>", end); if (e2 >= 0) return xml.slice(ac, e2 + 22);
    }
    return xml.slice(m.index, end);
  }
  // 뿌리 요소 xmlns 선언 맞추기(원본에 있고 새 것에 없는 접두사를 더한다)
  function addNs(dst, src, rootName) {
    const rs = new RegExp(`<(\\w+:)?${rootName}\\b[^>]*>`), so = rs.exec(src), dm = rs.exec(dst); if (!so || !dm) return dst;
    let tag = dm[0];
    for (const [, pfx, uri] of so[0].matchAll(/\sxmlns:(\w+)="([^"]*)"/g)) if (!new RegExp(`\\sxmlns:${pfx}=`).test(tag)) tag = tag.replace(/(\/?>)$/, ` xmlns:${pfx}="${uri}"$1`);
    return dst.slice(0, dm.index) + tag + dst.slice(dm.index + dm[0].length);
  }
  // 조각을 넣을 자리: names 중 처음 나오는 요소 앞(없으면 뿌리 닫는 태그 앞)
  function insertBefore(xml, names, block, rootName) {
    const m = new RegExp(`<(\\w+:)?(${names})\\b`).exec(xml);
    if (m) { const ac = xml.lastIndexOf("<mc:AlternateContent", m.index); const at = ac >= 0 && /^<mc:AlternateContent\b[^>]*>\s*<mc:Choice\b[^>]*>\s*$/.test(xml.slice(ac, m.index)) ? ac : m.index; return xml.slice(0, at) + block + xml.slice(at); }
    return xml.replace(new RegExp(`</(\\w+:)?${rootName}>\\s*$`), (c) => block + c);
  }
  function addExt(xml, exts, rootName) {
    if (!exts.length) return xml;
    const add = exts.join("");
    const i = Math.max(xml.lastIndexOf("</extLst>"), xml.lastIndexOf(":extLst>") > 0 ? xml.lastIndexOf("</", xml.lastIndexOf(":extLst>")) : -1);
    if (i >= 0 && i > xml.lastIndexOf("</sheetData>")) return xml.slice(0, i) + add + xml.slice(i);
    return xml.replace(new RegExp(`</(\\w+:)?${rootName}>\\s*$`), (c) => `<extLst>${add}</extLst>` + c);
  }
  async function carryExtras({ O, Z, oWb, zWb, oRels, copyTree, nowName, report, ensureCT, ctRef }) {
    const read = async (zip, p) => { const f = zip.file(p); return f ? f.async("string") : null; };
    // 관계 조각 옮기기: 조각 안 r:id 를 원본 관계로 찾아 부품을 복사하고 새 관계 번호로 바꾼다
    async function remap(block, oPart, zPart, done) {
      const oR = await readRels(O, oPart);
      const ids = [...new Set([...block.matchAll(/\br:(?:id|pict|link)="([^"]+)"/g)].map((m) => m[1]))];
      for (const id of ids) {
        if (done.has(id)) continue;
        const r = oR.find((x) => x.id === id); if (!r) continue;
        let nid;
        if (r.mode === "External") nid = await addRelRaw(Z, zPart, r.type, r.target, "External");
        else { if (!r.path || !O.file(r.path)) continue; await copyTree(r.path); const zr = (await readRels(Z, zPart)).find((x) => x.path === r.path && x.type === r.type); nid = zr ? zr.id : await addRel(Z, zPart, r.type, r.path); }
        done.set(id, nid);
      }
      return block.replace(/\b(r:(?:id|pict|link))="([^"]+)"/g, (m, a, id) => (done.has(id) ? `${a}="${done.get(id)}"` : m));
    }
    // (1) 통합 문서: 관계 · externalReferences · extLst
    let zw = await read(Z, zWb); const ow = await read(O, oWb);
    const wbDone = new Map();
    for (const r of oRels) {
      if (!WB_TYPES.test(r.type || "") || !r.path || !O.file(r.path)) continue;
      const have = (await readRels(Z, zWb)).find((x) => x.path === r.path);
      if (have) { wbDone.set(r.id, have.id); continue; }
      await copyTree(r.path); wbDone.set(r.id, await addRel(Z, zWb, r.type, r.path)); report.copied.push(r.path);
    }
    zw = await read(Z, zWb);
    if (/<(\w+:)?externalReferences\b/.test(ow) && !/<(\w+:)?externalReferences\b/.test(zw)) {
      const b = await remap(topBlock(ow, "externalReferences"), oWb, zWb, wbDone);
      zw = insertBefore(zw, "definedNames|calcPr|oleSize|customWorkbookViews|pivotCaches|smartTagPr|smartTagTypes|webPublishing|fileRecoveryPr|webPublishObjects|extLst", b, "workbook");
    }
    const wExt = [];
    for (const e of extBlocks(ow, WB_EXT)) if (!zw.includes(`uri="${e.uri}"`)) wExt.push(await remap(e.xml, oWb, zWb, wbDone));
    zw = addExt(zw, wExt, "workbook");
    if (wExt.length || /externalReferences/.test(zw)) zw = addNs(zw, ow, "workbook");
    Z.file(zWb, zw);

    // (2) 시트마다
    const oSheets = await sheets(O, oWb), zSheets = await sheets(Z, zWb);
    for (const os of oSheets) {
      const nn = nowName(os.name), zs = nn != null && zSheets.find((x) => x.name === nn); if (!zs) continue;
      const osx = await read(O, os.path); let zsx = await read(Z, zs.path); if (!osx || !zsx) continue;
      const done = new Map(); let touched = false;
      // 포함된 개체 · 컨트롤
      for (const name of ["oleObjects", "controls"]) {
        const b = topBlock(osx, name); if (!b || new RegExp(`<(\\w+:)?${name}\\b`).test(zsx)) continue;
        zsx = insertBefore(zsx, "webPublishItems|tableParts|extLst", await remap(b, os.path, zs.path, done), "worksheet"); touched = true;
      }
      // extLst 슬라이서 · 타임라인 목록
      const sExt = [];
      for (const e of extBlocks(osx, SH_EXT)) if (!zsx.includes(`uri="${e.uri}"`)) sExt.push(await remap(e.xml, os.path, zs.path, done));
      if (sExt.length) { zsx = addExt(zsx, sExt, "worksheet"); touched = true; }
      // 그리기: 슬라이서 · 타임라인 모양(sle:slicer · tsle:timeslicer)
      const oR = await readRels(O, os.path), odr = oR.find((r) => r.type === T_DRAW);
      if (odr && odr.path && O.file(odr.path)) {
        const odx = await read(O, odr.path);
        const anchors = [...odx.matchAll(/<(xdr:)?(twoCellAnchor|oneCellAnchor|absoluteAnchor)\b[\s\S]*?<\/\1\2>/g)].map((m) => m[0]).filter((a) => /drawing\/2010\/slicer"|drawing\/2012\/timeslicer"/.test(a));
        if (anchors.length) {
          zsx = await ensureDrawing(Z, zs.path, zsx, ctRef);
          const zdr = (await readRels(Z, zs.path)).find((r) => r.type === T_DRAW);
          let zdx = await read(Z, zdr.path);
          let maxId = 0; zdx.replace(/<(?:\w+:)?cNvPr\b[^>]*\bid="(\d+)"/g, (m, n) => { maxId = Math.max(maxId, +n); return m; });
          const add = anchors.map((a) => a.replace(/(<(?:\w+:)?cNvPr\b[^>]*?\bid=")\d+"/g, (m, q) => q + ++maxId + '"')).join("");
          zdx = zdx.replace(/<\/((\w+:)?wsDr)>\s*$/, (c) => add + c);
          zdx = addNs(zdx, odx, "wsDr");
          Z.file(zdr.path, zdx); touched = true;
        }
      }
      // VML: 컨트롤 모양(메모가 아닌 v:shape)
      const ovr = oR.find((r) => r.type === T_VML);
      if (ovr && ovr.path && O.file(ovr.path)) {
        const ovx = await read(O, ovr.path);
        const shapes = [...ovx.matchAll(/<v:shape\b[\s\S]*?<\/v:shape>/g)].map((m) => m[0]).filter((x) => !/ObjectType="Note"/.test(x));
        if (shapes.length) { zsx = await mergeVml(Z, O, zs.path, zsx, ovr.path, ovx, shapes, ctRef, copyTree); touched = true; }
      }
      // 쿼리 표: 원본 표가 queryTable 과 이어져 있으면(범위 · 열 이름이 같을 때) 원본 표 XML 을 다시 쓰고 관계를 잇는다
      for (const tr of oR.filter((r) => r.type === T_TABLE && r.path && O.file(r.path))) {
        const qt = (await readRels(O, tr.path)).find((r) => r.type === T_QT && r.path && O.file(r.path)); if (!qt) continue;
        const otx = await read(O, tr.path), nm = (/<(?:\w+:)?table\b[^>]*\bname="([^"]*)"/.exec(otx) || [])[1];
        let hit = null;
        for (const zr of (await readRels(Z, zs.path)).filter((r) => r.type === T_TABLE)) { const x = await read(Z, zr.path); if (x && (/<(?:\w+:)?table\b[^>]*\bname="([^"]*)"/.exec(x) || [])[1] === nm) { hit = { path: zr.path, xml: x }; break; } }
        const sig = (x) => [(/<(?:\w+:)?table\b[^>]*\bref="([^"]*)"/.exec(x) || [])[1], [...x.matchAll(/<(?:\w+:)?tableColumn\b[^>]*\bname="([^"]*)"/g)].map((m) => m[1]).join("|")].join("#");
        if (!hit || sig(hit.xml) !== sig(otx)) { report.skipped.push(qt.path + " (표 모양이 바뀜)"); continue; }
        const zid = (/<(?:\w+:)?table\b[^>]*\bid="(\d+)"/.exec(hit.xml) || [])[1];
        Z.file(hit.path, zid ? otx.replace(/(<(?:\w+:)?table\b[^>]*\bid=")\d+"/, `$1${zid}"`) : otx);
        await copyTree(qt.path);
        if (!(await readRels(Z, hit.path)).some((r) => r.type === T_QT)) await addRel(Z, hit.path, T_QT, qt.path);
        report.copied.push(qt.path);
      }
      if (touched) { zsx = addNs(zsx, osx, "worksheet"); Z.file(zs.path, zsx); }
    }
  }
  async function addRelRaw(zip, part, type, target, mode) {
    const rp = relsPath(part), f = zip.file(rp);
    let x = f ? await f.async("string") : `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<Relationships xmlns="${T.rel}"></Relationships>`;
    let n = 1; while (new RegExp(`Id="rId${n}"`).test(x)) n++;
    const id = "rId" + n, tag = `<Relationship Id="${id}" Type="${type}" Target="${xesc(target)}"${mode ? ` TargetMode="${mode}"` : ""}/>`;
    x = /<Relationships([^>]*)\/>/.test(x) ? x.replace(/<Relationships([^>]*)\/>/, `<Relationships$1>${tag}</Relationships>`) : x.replace(/<\/Relationships>\s*$/, tag + "</Relationships>");
    zip.file(rp, x); return id;
  }
  const nextName = (zip, dir, base, ext) => { let n = 1; while (zip.file(`${dir}/${base}${n}.${ext}`)) n++; return `${dir}/${base}${n}.${ext}`; };
  // 시트에 그리기 부품이 없으면 만든다(<drawing> 은 스키마 순서 자리에)
  async function ensureDrawing(Z, sp, sx, ctRef) {
    if ((await readRels(Z, sp)).some((r) => r.type === T_DRAW)) return sx;
    const dp = nextName(Z, "xl/drawings", "drawing", "xml");
    Z.file(dp, `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<xdr:wsDr xmlns:xdr="http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"></xdr:wsDr>`);
    const id = await addRel(Z, sp, T_DRAW, dp);
    let ct = ctRef.get(); if (!ct.includes(`PartName="/${dp}"`)) ct = ct.replace(/<\/Types>\s*$/, `<Override PartName="/${dp}" ContentType="application/vnd.openxmlformats-officedocument.drawing+xml"/></Types>`); ctRef.set(ct);
    if (!/xmlns:r=/.test(sx.slice(0, sx.indexOf(">", sx.indexOf("<worksheet"))))) sx = sx.replace(/<worksheet\b/, `<worksheet xmlns:r="${T.r}"`);
    return insertBefore(sx, "legacyDrawing|legacyDrawingHF|drawingHF|picture|oleObjects|controls|webPublishItems|tableParts|extLst", `<drawing r:id="${id}"/>`, "worksheet");
  }
  // VML 컨트롤 모양 합치기: 새 파일에 메모 VML 이 있으면 거기에 더하고(메모 모양 번호는 비켜 준다), 없으면 원본 VML 에서 메모를 뺀 새 부품을 만든다
  async function mergeVml(Z, O, sp, sx, oPath, ovx, shapes, ctRef, copyTree) {
    const zr = (await readRels(Z, sp)).find((r) => r.type === T_VML);
    const oVr = await readRels(O, oPath);
    const types = new Set(shapes.map((x) => (/\btype="#([^"]+)"/.exec(x) || [])[1]).filter(Boolean));
    const shapeTypes = [...ovx.matchAll(/<v:shapetype\b[\s\S]*?<\/v:shapetype>/g)].map((m) => m[0]).filter((x) => types.has((/\bid="([^"]+)"/.exec(x) || [])[1]));
    const used = new Set(shapes.map((x) => +((/\bo:spid="_x0000_s(\d+)"/.exec(x) || /\bid="_x0000_s(\d+)"/.exec(x) || [])[1] || 0)));
    let vp, vx;
    if (zr) { vp = zr.path; vx = await Z.file(vp).async("string"); }
    else {
      vp = nextName(Z, "xl/drawings", "vmlDrawing", "vml");
      vx = ovx.replace(/<v:shape\b[\s\S]*?<\/v:shape>/g, (m) => (/ObjectType="Note"/.test(m) ? "" : m));
      Z.file(vp, vx);
      // VML 안 그림(o:relid · r:id) 관계 — 같은 폴더라 상대 경로 그대로
      for (const r of oVr) if (r.path && O.file(r.path)) await copyTree(r.path);
      if (oVr.length) { const f = O.file(relsPath(oPath)); if (f) Z.file(relsPath(vp), await f.async("string")); }
      const id = await addRel(Z, sp, T_VML, vp);
      let ct = ctRef.get(); if (!/Extension="vml"/i.test(ct)) ct = ct.replace(/<\/Types>\s*$/, `<Default Extension="vml" ContentType="application/vnd.openxmlformats-officedocument.vmlDrawing"/></Types>`); ctRef.set(ct);
      if (!/xmlns:r=/.test(sx.slice(0, sx.indexOf(">", sx.indexOf("<worksheet"))))) sx = sx.replace(/<worksheet\b/, `<worksheet xmlns:r="${T.r}"`);
      return insertBefore(sx, "legacyDrawingHF|drawingHF|picture|oleObjects|controls|webPublishItems|tableParts|extLst", `<legacyDrawing r:id="${id}"/>`, "worksheet");
    }
    // 메모 모양 번호가 컨트롤 번호와 겹치면 비어 있는 번호로
    let next = Math.max(1024, ...used) + 1;
    vx = vx.replace(/<v:shape\b[^>]*>/g, (tag) => tag.replace(/\bid="_x0000_s(\d+)"/, (m, n) => (used.has(+n) ? `id="_x0000_s${next++}"` : m)));
    // 그림 관계 번호 옮기기
    const done = new Map();
    let add = shapeTypes.filter((t) => !vx.includes(`id="${(/\bid="([^"]+)"/.exec(t) || [])[1]}"`)).join("") + shapes.join("");
    for (const id of new Set([...add.matchAll(/\b(?:o:relid|r:id)="([^"]+)"/g)].map((m) => m[1]))) {
      const r = oVr.find((x) => x.id === id); if (!r || !r.path || !O.file(r.path)) continue;
      await copyTree(r.path); done.set(id, await addRel(Z, vp, r.type, r.path));
    }
    add = add.replace(/\b(o:relid|r:id)="([^"]+)"/g, (m, a, id) => (done.has(id) ? `${a}="${done.get(id)}"` : m));
    // idmap: 두 쪽 블록 번호 합치기
    const blocks = new Set([...used].map((n) => Math.floor(n / 1024)).filter((n) => n > 0));
    vx = vx.replace(/(<o:idmap\b[^>]*\bdata=")([^"]*)"/, (m, a, d) => { for (const x of d.split(",")) if (x.trim()) blocks.add(+x); return `${a}${[...blocks].sort((p, q) => p - q).join(",")}"`; });
    vx = vx.replace(/<\/xml>\s*$/, add + "</xml>");
    for (const [, pfx, uri] of ovx.matchAll(/\sxmlns:(\w+)="([^"]*)"/g)) if (!new RegExp(`\\sxmlns:${pfx}=`).test(vx.slice(0, vx.indexOf(">", vx.indexOf("<xml"))))) vx = vx.replace(/<xml\b/, `<xml xmlns:${pfx}="${uri}"`);
    Z.file(vp, vx);
    return sx;
  }

  // ---------- 3. 다시 집계 ----------
  const SUBNAME = { sum: "합계", count: "개수", average: "평균", max: "최대", min: "최소", product: "곱", countNums: "숫자 개수", stdDev: "표준 편차", stdDevp: "표준 편차(전체)", var: "분산", varp: "분산(전체)" };
  const BLANK = "(비어 있음)";
  function aggregate(vals, how) {
    const nums = vals.filter((v) => typeof v === "number");
    switch (how) {
      case "count": return vals.filter((v) => v != null && v !== "").length;
      case "countNums": return nums.length;
      case "average": return nums.length ? nums.reduce((a, b) => a + b, 0) / nums.length : null;
      case "max": return nums.length ? Math.max(...nums) : 0;
      case "min": return nums.length ? Math.min(...nums) : 0;
      case "product": return nums.length ? nums.reduce((a, b) => a * b, 1) : 0;
      case "stdDev": case "stdDevp": case "var": case "varp": {
        const n = nums.length, samp = how === "stdDev" || how === "var"; if (n < (samp ? 2 : 1)) return null;
        const m = nums.reduce((a, b) => a + b, 0) / n, s = nums.reduce((a, b) => a + (b - m) * (b - m), 0) / (samp ? n - 1 : n);
        return how.startsWith("std") ? Math.sqrt(s) : s;
      }
      default: return nums.reduce((a, b) => a + b, 0);
    }
  }
  function computePivot(p, getVal) {
    const src = parseA1(p.source && p.source.ref); if (!src || !p.location) return { cells: [], location: p.location };
    const ssh = p.source.sheet || p.sheet;
    const nF = src.c2 - src.c1 + 1;
    const names = []; for (let j = 0; j < nF; j++) { const v = getVal(ssh, src.r1, src.c1 + j); names.push(v == null || v === "" ? p.cacheFields[j] || "필드" + (j + 1) : String(v)); }
    const recs = [];
    for (let r = src.r1 + 1; r <= src.r2; r++) { const row = []; let any = false; for (let j = 0; j < nF; j++) { let v = getVal(ssh, r, src.c1 + j); if (v && typeof v === "object" && v.error) v = null; if (v != null && v !== "") any = true; row.push(v); } if (any) recs.push(row); }
    const key = (v) => (v == null || v === "" ? BLANK : typeof v === "boolean" ? (v ? "TRUE" : "FALSE") : String(v));
    // 보고서 필터(한 항목 고른 것만)
    for (const pf of p.pageFields || []) {
      let want = null;
      if (pf.key !== undefined) want = pf.key;
      else { if (pf.item == null || !p.fieldItems[pf.fld]) continue; const it = p.fieldItems[pf.fld][pf.item]; want = it && p.cacheItems[pf.fld] ? key(p.cacheItems[pf.fld][it.x]) : null; }
      if (want != null) for (let i = recs.length - 1; i >= 0; i--) if (key(recs[i][pf.fld]) !== want) recs.splice(i, 1);
    }
    // 숨긴 항목 빼기
    for (let f = 0; f < nF; f++) {
      const hid = (p.fieldItems[f] || []).filter((i) => i.h).map((i) => key((p.cacheItems[f] || [])[i.x]));
      if (hid.length) for (let i = recs.length - 1; i >= 0; i--) if (hid.includes(key(recs[i][f]))) recs.splice(i, 1);
    }
    // 항목 순서: 피벗 정의의 순서 → 새 항목은 정렬해서 뒤에
    const order = (f, list) => {
      const ks = [...new Set(list.map((r) => key(r[f])))];
      const def = (p.fieldItems[f] || []).map((i) => key((p.cacheItems[f] || [])[i.x]));
      const cmp = (a, b) => { if (a === BLANK) return 1; if (b === BLANK) return -1; const na = Number(a), nb = Number(b); if (!isNaN(na) && !isNaN(nb) && a.trim() !== "" && b.trim() !== "") return na - nb; return a.localeCompare(b, "ko", { numeric: true }); };
      const known = def.filter((k) => ks.includes(k)), rest = ks.filter((k) => !def.includes(k)).sort(cmp);
      return [...known, ...rest];
    };
    const rawOf = (f, k, list) => { const r = list.find((x) => key(x[f]) === k); return r ? r[f] : k; };
    const rowF = p.rowFields.filter((f) => f >= 0 && f < nF), colF = p.colFields.filter((f) => f >= 0 && f < nF), D = p.dataFields.filter((d) => d.fld >= 0 && d.fld < nF);
    const dname = (d) => d.name || `${SUBNAME[d.subtotal] || "합계"} : ${names[d.fld]}`;
    const L = p.location, existing = (r, c) => { const v = getVal(p.sheet, r, c); return typeof v === "string" && v.trim() ? v : null; };
    const multi = D.length > 1, hasCol = colF.length > 0;
    const headRows = hasCol ? 1 + colF.length + (multi ? 1 : 0) : 1;
    const rowLabel = p.rowHeader || (!p.dirty && existing(L.r1 + headRows - 1, L.c1)) || "행 레이블";
    const colLabel = p.colHeader || (hasCol && !p.dirty ? existing(L.r1, L.c1 + 1) : null) || "열 레이블";
    const grand = p.grandCaption || (!p.dirty && existing(L.r2, L.c1)) || "총합계";
    // 열 목록: 열 필드 여러 개면 바깥 항목마다 '… 요약' 열(엑셀 기본)
    const colKeys = [];
    const walkC = (list, depth, path) => {
      const f = colF[depth];
      for (const k of order(f, list)) {
        const sub = list.filter((r) => key(r[f]) === k), pth = [...path, { k, raw: rawOf(f, k, sub) }];
        if (depth + 1 < colF.length) { walkC(sub, depth + 1, pth); colKeys.push({ path: pth, sub: true }); } else colKeys.push({ path: pth });
      }
    };
    if (hasCol) walkC(recs, 0, []);
    const cols = [];
    if (hasCol) { for (const ck of colKeys) for (const d of D) cols.push({ ck, d }); if (p.grandCol && D.length) for (const d of D) cols.push({ ck: null, d }); }
    else for (const d of D) cols.push({ ck: undefined, d });
    const inCol = (rr, ck) => ck.path.every((x, i) => key(rr[colF[i]]) === x.k);
    // 행 목록
    const rows = [];
    const walk = (list, depth) => {
      if (depth >= rowF.length) return;
      const f = rowF[depth];
      for (const k of order(f, list)) { const sub = list.filter((r) => key(r[f]) === k); rows.push({ label: k === BLANK ? BLANK : rawOf(f, k, sub), recs: sub, depth }); walk(sub, depth + 1); }
    };
    walk(recs, 0);
    if (!rowF.length && D.length) rows.push({ label: null, recs, depth: 0 });
    if (p.grandRow && rowF.length && D.length) rows.push({ label: grand, recs, depth: 0, grand: true });
    const out = [], put = (r, c, v) => out.push({ r, c, v: v === undefined ? null : v });
    const r0 = L.r1, c0 = L.c1, W = 1 + cols.length;
    // 보고서 필터 칸(위쪽): 필드 이름 | 고른 항목 또는 (모두)
    const pf = (p.pageFields || []).filter((x) => x.fld >= 0 && x.fld < nF);
    pf.forEach((x, i) => {
      const r = r0 - pf.length - 1 + i; if (r < 0) return;
      let shown = "(모두)";
      if (x.key !== undefined) { if (x.key != null) { const hit = recs.find((rr) => key(rr[x.fld]) === x.key); shown = hit ? hit[x.fld] : x.key; } }
      else { const it = x.item != null && p.fieldItems[x.fld] ? p.fieldItems[x.fld][x.item] : null; if (it) shown = (p.cacheItems[x.fld] || [])[it.x] ?? "(모두)"; }
      put(r, c0, names[x.fld]); put(r, c0 + 1, shown);
    });
    // 머리글
    if (hasCol) {
      put(r0, c0, multi || !D.length ? null : dname(D[0])); put(r0, c0 + 1, colLabel); for (let j = 2; j < W; j++) put(r0, c0 + j, null);
      for (let lv = 0; lv < colF.length; lv++) {
        const r = r0 + 1 + lv;
        put(r, c0, !multi && lv === colF.length - 1 ? rowLabel : null);
        cols.forEach((x, j) => {
          let v = null;
          if (x.ck == null) { if (lv === 0 && (j === 0 || cols[j - 1].ck != null || multi)) v = multi ? `전체 ${dname(x.d)}` : grand; }
          else {
            const p0 = x.ck.path;
            if (x.ck.sub) { if (p0.length - 1 === lv && x.d === D[0]) v = `${p0[lv].raw} 요약`; }
            else if (lv < p0.length) { const prev = cols[j - 1]; const same = prev && prev.ck && !prev.ck.sub && prev.ck.path.slice(0, lv + 1).every((y, i) => y.k === p0[i].k); if (!same) v = p0[lv].raw; }
          }
          put(r, c0 + 1 + j, v);
        });
      }
      if (multi) { const r = r0 + 1 + colF.length; put(r, c0, rowLabel); cols.forEach((x, j) => put(r, c0 + 1 + j, x.ck == null ? null : dname(x.d))); }
    } else { put(r0, c0, rowF.length ? rowLabel : null); cols.forEach((x, j) => put(r0, c0 + 1 + j, dname(x.d))); }
    // 값
    rows.forEach((row, i) => {
      const r = r0 + headRows + i;
      put(r, c0, row.label);
      cols.forEach((x, j) => {
        const sub = x.ck == null ? row.recs : row.recs.filter((rr) => inCol(rr, x.ck));
        put(r, c0 + 1 + j, sub.length ? aggregate(sub.map((rr) => rr[x.d.fld]), x.d.subtotal) : null);
      });
    });
    const location = { r1: r0, c1: c0, r2: r0 + headRows + Math.max(rows.length, 1) - 1, c2: c0 + W - 1 };
    // 범위가 줄었으면 남는 옛 칸은 비운다(표 영역 · 보고서 필터 두 열)
    const done = new Set(out.map((x) => x.r * 16384 + x.c));
    const clr = (r, c) => { const k = r * 16384 + c; if (r >= 0 && !done.has(k)) { done.add(k); put(r, c, null); } };
    for (let r = r0; r <= Math.max(L.r2, location.r2); r++) for (let c = c0; c <= Math.max(L.c2, location.c2); c++) clr(r, c);
    if (pf.length) for (let r = r0 - pf.length - 1; r < r0; r++) for (let c = c0; c <= c0 + 1; c++) clr(r, c);
    return { cells: out, location, ref: a1(location) };
  }

  // ---------- 4. 피벗 다시 쓰기(필드 배치를 바꿨거나 새로 만든 피벗) ----------
  // spec: { path, cachePath, isNew, dirty, name, cacheId, sheet(지금 이름), srcSheet(지금 이름), srcRef, location, rowFields, colFields,
  //         dataFields[{fld,subtotal,name}], pageFields[{fld,key|null}], hidden{fld:[key…]}, grandRow, grandCol, rowHeader, colHeader }
  // 캐시를 같이 쓰는 피벗이 하나라도 바뀌면 그 캐시와 거기 딸린 피벗을 모두 새로 쓴다(공유 항목 번호가 바뀌므로).
  // 엑셀 스키마 순서를 지키고, 행/열 항목(rowItems · colItems)은 쓰지 않는다 — refreshOnLoad="1" 로 엑셀이 열 때 다시 만든다.
  const pkey = (v) => (v == null || v === "" ? BLANK : typeof v === "boolean" ? (v ? "TRUE" : "FALSE") : String(v));
  const pcmp = (a, b) => { if (a === BLANK) return 1; if (b === BLANK) return -1; const na = Number(a), nb = Number(b); if (!isNaN(na) && !isNaN(nb) && a.trim() !== "" && b.trim() !== "") return na - nb; return a.localeCompare(b, "ko", { numeric: true }); };
  const T_PCR = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/pivotCacheRecords";
  const CT_PT = "application/vnd.openxmlformats-officedocument.spreadsheetml.pivotTable+xml", CT_PCD = "application/vnd.openxmlformats-officedocument.spreadsheetml.pivotCacheDefinition+xml", CT_PCR = "application/vnd.openxmlformats-officedocument.spreadsheetml.pivotCacheRecords+xml";
  const xn = (v) => (Number.isFinite(v) ? String(v) : "0");
  function buildCache(spec, getVal, axisSet) {
    const g = parseA1(spec.srcRef); if (!g) throw new Error("피벗 원본 범위가 이상합니다: " + spec.srcRef);
    const nF = g.c2 - g.c1 + 1, names = [], used = new Set();
    for (let j = 0; j < nF; j++) { let n = getVal(spec.srcSheet, g.r1, g.c1 + j); n = n == null || n === "" ? "열" + (j + 1) : String(n); let m = n, i = 2; while (used.has(m.toLowerCase())) m = n + i++; used.add(m.toLowerCase()); names.push(m); }
    const rows = [];
    for (let r = g.r1 + 1; r <= g.r2; r++) { const row = []; for (let j = 0; j < nF; j++) { let v = getVal(spec.srcSheet, r, g.c1 + j); if (v && typeof v === "object") v = v.error ? null : v.richText ? v.richText.map((x) => x.text).join("") : null; row.push(v === "" ? null : v); } rows.push(row); }
    const fields = names.map((name, j) => {
      let hasStr = false, hasNum = false, hasBool = false, hasBlank = false, allInt = true, mn = Infinity, mx = -Infinity;
      for (const row of rows) { const v = row[j]; if (v == null) hasBlank = true; else if (typeof v === "number") { hasNum = true; if (!Number.isInteger(v)) allInt = false; mn = Math.min(mn, v); mx = Math.max(mx, v); } else if (typeof v === "boolean") hasBool = true; else hasStr = true; }
      const list = hasStr || hasBool || axisSet.has(j);
      const items = [], idx = new Map();
      if (list) for (const row of rows) { const k = pkey(row[j]); if (!idx.has(k)) { idx.set(k, items.length); items.push(row[j]); } }
      return { name, list, items, idx, hasStr, hasNum, hasBool, hasBlank, allInt, mn, mx };
    });
    return { g, names, rows, fields };
  }
  function cacheXml(spec, cache, recId, keepExt) {
    let x = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<pivotCacheDefinition xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="${T.r}" r:id="${recId}" refreshOnLoad="1" refreshedBy="Hanjang" refreshedDate="${(Date.now() / 864e5 + 25569).toFixed(6)}" createdVersion="6" refreshedVersion="6" minRefreshableVersion="3" recordCount="${cache.rows.length}">`;
    x += `<cacheSource type="worksheet"><worksheetSource ref="${xesc(a1(cache.g))}" sheet="${xesc(spec.srcSheet)}"/></cacheSource><cacheFields count="${cache.fields.length}">`;
    for (const f of cache.fields) {
      let at = "";
      const kinds = (f.hasStr ? 1 : 0) + (f.hasNum ? 1 : 0) + (f.hasBool ? 1 : 0);
      if (!f.hasStr && (f.hasNum || f.hasBool)) at += ' containsSemiMixedTypes="0" containsString="0"';
      if (kinds > 1) at += ' containsMixedTypes="1"';
      if (f.hasNum) { at += ' containsNumber="1"'; if (f.allInt) at += ' containsInteger="1"'; at += ` minValue="${xn(f.mn)}" maxValue="${xn(f.mx)}"`; }
      if (f.hasBlank) at += ' containsBlank="1"';
      if (f.list) {
        x += `<cacheField name="${xesc(f.name)}" numFmtId="0"><sharedItems${at} count="${f.items.length}">`;
        for (const v of f.items) x += v == null ? "<m/>" : typeof v === "number" ? `<n v="${xn(v)}"/>` : typeof v === "boolean" ? `<b v="${v ? 1 : 0}"/>` : `<s v="${xesc(v)}"/>`;
        x += "</sharedItems></cacheField>";
      } else x += `<cacheField name="${xesc(f.name)}" numFmtId="0"><sharedItems${at}/></cacheField>`;
    }
    x += "</cacheFields>" + (keepExt || "") + "</pivotCacheDefinition>";
    return x;
  }
  function recordsXml(cache) {
    let x = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<pivotCacheRecords xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="${T.r}" count="${cache.rows.length}">`;
    const parts = [];
    for (const row of cache.rows) {
      let r = "<r>";
      cache.fields.forEach((f, j) => { const v = row[j]; r += f.list ? `<x v="${f.idx.get(pkey(v))}"/>` : v == null ? "<m/>" : typeof v === "number" ? `<n v="${xn(v)}"/>` : `<s v="${xesc(v)}"/>`; });
      parts.push(r + "</r>");
    }
    return x + parts.join("") + "</pivotCacheRecords>";
  }
  const SUBS = new Set(["sum", "count", "average", "max", "min", "product", "countNums", "stdDev", "stdDevp", "var", "varp"]);
  function pivotXml(spec, cache, keep) {
    const nF = cache.fields.length, ok = (f) => f >= 0 && f < nF;
    const rowF = spec.rowFields.filter(ok), colF = spec.colFields.filter(ok), D = spec.dataFields.filter((d) => ok(d.fld)), pf = spec.pageFields.filter((x) => ok(x.fld));
    const multi = D.length > 1, hasCol = colF.length > 0;
    const headRows = hasCol ? 1 + colF.length + (multi ? 1 : 0) : 1;
    const axis = (f) => (rowF.includes(f) ? "axisRow" : colF.includes(f) ? "axisCol" : pf.some((x) => x.fld === f) ? "axisPage" : null);
    // 항목 순서(보이는 순서) — 원래 순서(spec.order) 먼저, 새 항목은 정렬해서 뒤에
    const itemOrder = (f) => { const ks = cache.fields[f].items.map(pkey), pre = (spec.order && spec.order[f]) || []; const known = pre.filter((k) => ks.includes(k)), rest = ks.filter((k) => !pre.includes(k)).sort(pcmp); return [...known, ...rest]; };
    const L = spec.location, loc = { r1: L.r1, c1: L.c1, r2: Math.max(L.r1 + headRows, L.r2), c2: Math.max(L.c1 + 1, L.c2) };
    let x = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<pivotTableDefinition xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" name="${xesc(spec.name)}" cacheId="${xesc(spec.cacheId)}" applyNumberFormats="0" applyBorderFormats="0" applyFontFormats="0" applyPatternFormats="0" applyAlignmentFormats="0" applyWidthHeightFormats="1" dataCaption="값"`;
    if (spec.grandRow === false) x += ' rowGrandTotals="0"';
    if (spec.grandCol === false) x += ' colGrandTotals="0"';
    x += ' updatedVersion="6" minRefreshableVersion="3" useAutoFormatting="1" itemPrintTitles="1" createdVersion="6" indent="0" outline="1" outlineData="1" multipleFieldFilters="0"';
    if (spec.rowHeader) x += ` rowHeaderCaption="${xesc(spec.rowHeader)}"`;
    if (spec.colHeader) x += ` colHeaderCaption="${xesc(spec.colHeader)}"`;
    x += ">";
    x += `<location ref="${a1(loc)}" firstHeaderRow="1" firstDataRow="${headRows}" firstDataCol="${rowF.length ? 1 : 0}"${pf.length ? ` rowPageCount="${pf.length}" colPageCount="1"` : ""}/>`;
    x += `<pivotFields count="${nF}">`;
    const pos = new Map();   // 필드 → 보이는 순서 키 목록
    for (let f = 0; f < nF; f++) {
      const ax = axis(f), isData = D.some((d) => d.fld === f);
      let a = (ax ? ` axis="${ax}"` : "") + (isData ? ' dataField="1"' : "") + ' showAll="0"';
      if (ax) {
        const ord = itemOrder(f), hid = new Set(((spec.hidden || {})[f]) || []); pos.set(f, ord);
        x += `<pivotField${a}><items count="${ord.length + 1}">` + ord.map((k) => `<item x="${cache.fields[f].idx.get(k)}"${hid.has(k) ? ' h="1"' : ""}/>`).join("") + '<item t="default"/></items></pivotField>';
      } else x += `<pivotField${a}/>`;
    }
    x += "</pivotFields>";
    if (rowF.length) x += `<rowFields count="${rowF.length}">` + rowF.map((f) => `<field x="${f}"/>`).join("") + "</rowFields>";
    const cf = [...colF, ...(multi ? [-2] : [])];
    if (cf.length) x += `<colFields count="${cf.length}">` + cf.map((f) => `<field x="${f}"/>`).join("") + "</colFields>";
    if (pf.length) x += `<pageFields count="${pf.length}">` + pf.map((p0) => { const i = p0.key != null ? (pos.get(p0.fld) || []).indexOf(p0.key) : -1; return `<pageField fld="${p0.fld}"${i >= 0 ? ` item="${i}"` : ""} hier="-1"/>`; }).join("") + "</pageFields>";
    if (D.length) x += `<dataFields count="${D.length}">` + D.map((d) => `<dataField name="${xesc(d.name || `${SUBNAME[d.subtotal] || "합계"} : ${cache.names[d.fld]}`)}" fld="${d.fld}"${d.subtotal && d.subtotal !== "sum" && SUBS.has(d.subtotal) ? ` subtotal="${d.subtotal}"` : ""} baseField="0" baseItem="0"/>`).join("") + "</dataFields>";
    x += keep.style || '<pivotTableStyleInfo name="PivotStyleLight16" showRowHeaders="1" showColHeaders="1" showRowStripes="0" showColStripes="0" showLastColumn="1"/>';
    x += (keep.ext || "") + "</pivotTableDefinition>";
    return x;
  }
  async function writePivots(Z, zWb, specs, getVal, ctRef) {
    const report = { written: [] };
    const groups = new Map();
    for (const s of specs) { const k = s.cachePath || "new:" + (s.cacheKey || s.name); if (!groups.has(k)) groups.set(k, []); groups.get(k).push(s); }
    const zSheets = await sheets(Z, zWb);
    let ct = ctRef.get(); const ov = (p, t) => { if (!ct.includes(`PartName="/${p}"`)) ct = ct.replace(/<\/Types>\s*$/, `<Override PartName="/${p}" ContentType="${t}"/></Types>`); };
    let zw = await Z.file(zWb).async("string");
    let maxCid = 0; zw.replace(/<(?:\w+:)?pivotCache\b[^>]*\bcacheId="(\d+)"/g, (m, n) => { maxCid = Math.max(maxCid, +n); return m; });
    const nextName = (dir, base) => { let n = 1; while (Z.file(`${dir}/${base}${n}.xml`)) n++; return `${dir}/${base}${n}.xml`; };
    for (const list of groups.values()) {
      if (!list.some((s) => s.dirty || s.isNew)) continue;
      const first = list[0];
      const axisSet = new Set(list.flatMap((s) => [...s.rowFields, ...s.colFields, ...s.pageFields.map((x) => x.fld)]));
      const cache = buildCache(first, getVal, axisSet);
      let cp = first.cachePath && Z.file(first.cachePath) ? first.cachePath : null, cid = first.cacheId, keepExt = "";
      if (cp) { const ox = await Z.file(cp).async("string"); keepExt = (/<extLst>[\s\S]*<\/extLst>/.exec(ox) || [""])[0]; }
      else {
        cp = nextName("xl/pivotCache", "pivotCacheDefinition"); cid = String(++maxCid);
        Z.file(cp, "<x/>");   // 이름 잡아 두기
        const rid = await addRel(Z, zWb, T.pivotCache, cp);
        zw = await Z.file(zWb).async("string");
        const item = `<pivotCache cacheId="${cid}" r:id="${rid}"/>`;
        if (/<\/(\w+:)?pivotCaches>/.test(zw)) zw = zw.replace(/<\/((\w+:)?pivotCaches)>/, (m) => item + m);
        else { const m = /<(smartTagPr|smartTagTypes|webPublishing|fileRecoveryPr|webPublishObjects|extLst)\b/.exec(zw); const b = `<pivotCaches>${item}</pivotCaches>`; zw = m ? zw.slice(0, m.index) + b + zw.slice(m.index) : zw.replace(/<\/workbook>\s*$/, b + "</workbook>"); }
        Z.file(zWb, zw); ov(cp, CT_PCD);
      }
      // 레코드
      let rr = (await readRels(Z, cp)).find((r) => r.type === T_PCR);
      let rp = rr && rr.path;
      if (!rp) { rp = nextName("xl/pivotCache", "pivotCacheRecords"); Z.file(rp, "<x/>"); const id = await addRel(Z, cp, T_PCR, rp); rr = { id, path: rp }; }
      ov(rp, CT_PCR);
      Z.file(rp, recordsXml(cache));
      Z.file(cp, cacheXml(first, cache, rr.id, keepExt));
      for (const s of list) {
        let tp = s.path && Z.file(s.path) ? s.path : null, keep = {};
        if (tp) { const ox = await Z.file(tp).async("string"); keep.style = (/<pivotTableStyleInfo\b[^>]*\/>/.exec(ox) || [])[0]; keep.ext = (/<extLst>[\s\S]*<\/extLst>/.exec(ox) || [""])[0]; }
        else if (!s.isNew) continue;   // 원래 피벗인데 시트가 지워짐
        else {
          const zs = zSheets.find((x) => x.name === s.sheet); if (!zs) continue;
          tp = nextName("xl/pivotTables", "pivotTable"); Z.file(tp, "<x/>");
          await addRel(Z, zs.path, T.pivotTable, tp); await addRel(Z, tp, T.pivotCache, cp); ov(tp, CT_PT);
        }
        Z.file(tp, pivotXml({ ...s, cacheId: cid }, cache, keep));
        report.written.push(tp);
      }
    }
    ctRef.set(ct);
    return report;
  }

  G.FxSheetKeep = { scan, carry, computePivot, parseA1, a1, relTarget, writePivots, buildCache, pivotXml };
})();
