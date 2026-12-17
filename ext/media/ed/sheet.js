// 한장 에디터 — 표 편집기 (xlsx · xls · csv)
// 엑셀처럼: 칸 고르기 → 치면 바로 입력, 수식 계산, 서식 · 병합 · 행/열 · 시트 탭 · 그림 · 붙여넣기 · 채우기 · 되돌리기.
// 보이는 칸만 그린다(가상화) — 수만 행도 가볍게.
(function () {
  "use strict";
  window.FxEd = window.FxEd || {};
  const Fx = window.Fx;
  const loadJs = (src) => new Promise((ok, no) => { const s = document.createElement("script"); s.src = src; s.onload = ok; s.onerror = () => no(new Error(src + " 못 읽음")); document.head.append(s); });

  window.FxEd.sheet = async (ctx) => {
    const { el } = Fx;
    const T0 = performance.now(), tm = (l) => Fx.L(`열기 단계 ${l} ${Math.round(performance.now() - T0)}ms`);
    const ext = ctx.ext === "xlsm" ? "xlsx" : ctx.ext, isXlsm = ctx.ext === "xlsm";
    // 뷰어(한장 뷰어): 고르기 · 복사 · 찾기 · 확대 · 시트 보기 · PDF 만 — 문서를 바꾸는 길은 모두 막는다
    const VO = !!ctx.viewOnly;
    const voMsg = () => Fx.status("뷰어에서는 문서를 고칠 수 없습니다");
    const css = document.createElement("link"); css.rel = "stylesheet"; css.href = Fx.media + "/ed/sheet.css"; document.head.append(css);
    await Promise.all([
      window.FxSheetCore ? 0 : loadJs(Fx.media + "/ed/sheet-core.js"),
      window.FFP ? 0 : Fx.script("formula.js"),
      Fx.script("xlsx.full.min.js"),
      ext === "xlsx" ? Fx.script("exceljs.min.js") : 0,
      ext === "xlsx" ? Fx.script("jszip.min.js") : 0,
      ext === "xlsx" ? Fx.script("fxchart.js").catch(() => 0) : 0,
      ext === "xlsx" && !window.FxSheetDraw ? loadJs(Fx.media + "/ed/sheet-draw.js") : 0,
      ext === "xlsx" && !window.FxSheetKeep ? loadJs(Fx.media + "/ed/sheet-keep.js").catch(() => 0) : 0,
      ext === "xls" && !window.FxSheetXls ? loadJs(Fx.media + "/ed/sheet-xls.js").catch(() => 0) : 0,
      !window.FxSheetFnHelp ? loadJs(Fx.media + "/ed/sheet-fnhelp.js").catch(() => 0) : 0,
    ]);
    const C = window.FxSheetCore;
    const { MAXR, MAXC, K, KR, KC, colName, addr, rangeName } = C;
    const FE = window.FFP.FormulaError;
    const SSF = window.XLSX.SSF;

    // =====================================================================
    // 읽기 — 모든 형식을 같은 모양(book)으로
    // =====================================================================
    let uidSeq = 1;
    const newSheet = (name) => ({ uid: uidSeq++, name, cells: new Map(), val: new Map(), deps: new Map(), colMeta: new Map(), rowMeta: new Map(), merges: [], objs: [], defW: 64, defH: 20, hidden: false, grid: true, view: null, ext: null, extOk: false, fix: null, cf: [], dv: [], page: null, rowBreaks: [], colBreaks: [], tables: [], protect: null });
    let dxfRead = [];
    let fastXml = null, bgLoad = null;   // bgLoad: 큰 시트 나머지 행 뒤에서 읽기 { jobs:[{sh,info,opt}] }   // 큰 시트 빠른 읽기: 경로 → sheetData 를 비운 시트 XML(zip 훑기에서 다시 풀지 않게)
    const SPLIT_HY = 20, SPLIT_HX = 25;   // Excel 나누기 위치에 들어가는 머리 칸 크기(px, 100%)   // 원본 styles.xml 의 dxf 색(날것) — 열 때 읽음, 색 필터에서 씀
    const book = { kind: ext === "csv" ? "csv" : "xlsx", sheets: [], names: new Map(), namesRaw: [], wb: null, xwb: null, keep: null };
    let saveMode = ext === "csv" ? "csv" : ext === "xls" ? (window.FxSheetXls ? "xls" : "sheetjs-xls") : "exceljs";
    let csvInfo = null;
    const imgUrls = [];

    // 시트별 픽셀 위치 (지금 시트가 아니어도)
    const cw = (sh, c) => { const m = sh.colMeta.get(c); return m ? (m.hidden ? 0 : m.w != null ? m.w : sh.defW) : sh.defW; };
    const rh = (sh, r) => { const m = sh.rowMeta.get(r); return m ? (m.hidden || m.fh ? 0 : m.h != null ? m.h : sh.defH) : sh.defH; };
    function pxCol(sh, c) { let x = 0; for (let i = 0; i < c; i++) x += cw(sh, i); return x; }
    function pxRow(sh, r) { if (!sh.rowMeta.size) return r * sh.defH; let y = 0; for (let i = 0; i < r; i++) y += rh(sh, i); return y; }
    function anchorPx(sh, x, y) {
      let c = 0, xx = 0; while (c < MAXC - 1 && xx + cw(sh, c) <= x) { xx += cw(sh, c); c++; }
      let r = 0, yy = 0; while (r < MAXR - 1 && yy + rh(sh, r) <= y) { yy += rh(sh, r); r++; }
      return { col: c, colOff: Math.max(0, x - xx), row: r, rowOff: Math.max(0, y - yy) };
    }
    // ---- 큰 시트 빠른 읽기 ----
    // 큰 시트(풀어서 4MB 넘음)는 ExcelJS 에 sheetData 를 비운 zip 을 주고(서식·병합·조건부 서식·그림 등은 그대로 ExcelJS 가 읽음),
    // 칸은 sheet-core 의 parseSheetData 가 직접 훑는다. 스타일 객체·서식 있는 공유 문자열은 ExcelJS 가 만든 것을 그대로 쓰려고
    // 맨 아래쪽 행에 자리표 칸을 넣었다가 읽고 지운다. 하이퍼링크 칸도 자리표로 넣어 ExcelJS 가 링크를 붙이게 한다.
    const FAST_MIN = (() => { const q = /[?&]sheetFastMin=(\d+)/.exec(location.search || ""); return q ? +q[1] : 4e6; })(), FAST_ROW0 = 1040001;   // sheetFastMin: 시험용(작은 파일도 빠른 길로)
    // 큰 zip 항목 풀기: 브라우저 내장 DecompressionStream + TextDecoder(JSZip 의 JS 풀기·UTF-8 보다 몇 배 빠름), 안 되면 JSZip
    async function bigText(zip, p) {
      const f = zip.files[p], d = f && f._data;
      try {
        if (d && d.compressedContent && d.compression && typeof DecompressionStream === "function") {
          const raw = d.compressedContent, m = d.compression.magic;
          let u8 = raw;
          if (m === "\x08\x00") u8 = new Uint8Array(await new Response(new Blob([raw]).stream().pipeThrough(new DecompressionStream("deflate-raw"))).arrayBuffer());
          else if (m !== "\x00\x00") u8 = null;
          if (u8 && u8.length === d.uncompressedSize) return new TextDecoder().decode(u8);
        }
      } catch (e) { Fx.L("내장 풀기 실패 → JSZip " + e); }
      return new TextDecoder().decode(await f.async("uint8array"));
    }
    async function fastPrep() {
      const zip = await JSZip.loadAsync(ctx.bytes);
      const size = (p) => { const f = zip.files[p]; return (f && f._data && f._data.uncompressedSize) || 0; };
      const big = Object.keys(zip.files).filter((p) => /^xl\/worksheets\/[^/]+\.xml$/i.test(p) && size(p) > FAST_MIN);
      if (!big.length) return null;
      const rd = async (p) => { const f = zip.file(p); return f ? f.async("string") : ""; };
      const wbt = await rd("xl/workbook.xml"), wrel = await rd("xl/_rels/workbook.xml.rels");
      const relT = new Map(); wrel.replace(/<Relationship\b[^>]*>/g, (m) => { const id = /\bId="([^"]*)"/.exec(m), tg = /\bTarget="([^"]*)"/.exec(m); if (id && tg) relT.set(id[1], tg[1].startsWith("/") ? tg[1].slice(1) : "xl/" + tg[1].replace(/^\.\//, "")); return m; });
      const nameOf = new Map(); wbt.replace(/<sheet\b[^>]*>/g, (m) => { const nm = /\bname="([^"]*)"/.exec(m), id = /\br:id="([^"]*)"/.exec(m) || /\b\w+:id="([^"]*)"/.exec(m); if (nm && id && relT.has(id[1])) nameOf.set(relT.get(id[1]), C.xmlText(nm[1])); return m; });
      const stx = await rd("xl/styles.xml"), xfs = /<cellXfs\b[^>]*>([\s\S]*?)<\/cellXfs>/.exec(stx), nXf = xfs ? (xfs[1].match(/<xf\b/g) || []).length : 0;
      const sstP = Object.keys(zip.files).find((p) => /^xl\/sharedStrings\.xml$/i.test(p));
      const sst = C.parseSst(sstP ? await rd(sstP) : "");
      const sheets = new Map(), xmlMap = new Map();
      let dummy = false;
      for (const p of big) {
        const name = nameOf.get(p); if (name == null) continue;
        let xml = await bigText(zip, p);
        const i0 = xml.indexOf("<sheetData"); if (i0 < 0) continue;
        const gt = xml.indexOf(">", i0); if (xml.charCodeAt(gt - 1) === 47) continue;
        const i1 = xml.indexOf("</sheetData>", gt); if (i1 < 0) continue;
        const lr = xml.lastIndexOf("<row ", i1), lm = lr > 0 ? /\br="(\d+)"/.exec(xml.slice(lr, lr + 200)) : null;
        if (lm && +lm[1] >= FAST_ROW0) continue;
        const head = xml.slice(0, i0), tail = xml.slice(i1 + 12);
        // 자리표: 하이퍼링크 칸(행끼리 묶음) + (첫 큰 시트에만) 스타일 번호마다 한 칸 · 서식 있는 공유 문자열마다 한 칸
        const lk = new Map(); tail.replace(/<hyperlink\b[^>]*?\bref="([A-Z]+)(\d+)/g, (m, cl, rw) => { if (!lk.has(+rw)) lk.set(+rw, []); lk.get(+rw).push(cl + rw); return m; });
        let ph = "";
        for (const r of [...lk.keys()].sort((a, b) => a - b)) ph += `<row r="${r}">` + lk.get(r).map((a) => `<c r="${a}"/>`).join("") + "</row>";
        let styleRow = 0, richRow = 0;
        if (!dummy) {
          dummy = true;
          let r = FAST_ROW0;
          if (nXf) { styleRow = r; for (let i = 0; i < nXf; i += 1000, r++) { ph += `<row r="${r}">`; for (let j = i; j < Math.min(nXf, i + 1000); j++) ph += `<c r="${C.colName(j - i)}${r}" s="${j}"/>`; ph += "</row>"; } }
          if (sst.rich.length) { richRow = r; for (let i = 0; i < sst.rich.length; i += 1000, r++) { ph += `<row r="${r}">`; for (let j = i; j < Math.min(sst.rich.length, i + 1000); j++) ph += `<c r="${C.colName(j - i)}${r}" t="s"><v>${sst.rich[j]}</v></c>`; ph += "</row>"; } }
        }
        zip.file(p, head + "<sheetData>" + ph + "</sheetData>" + tail);
        xmlMap.set(p, head + "<sheetData/>" + tail);
        const dm = /<dimension\b[^>]*\bref="([^"]*)"/.exec(head), dim = dm ? C.parseRef(dm[1]) : null;
        sheets.set(name, { xml, from: gt + 1, to: i1, links: [...lk.values()].flat(), styleRow, richRow, lastRow: lm ? +lm[1] - 1 : -1, dim });
        xml = null;
      }
      if (!sheets.size) return null;
      const bytes = await zip.generateAsync({ type: "uint8array", compression: "STORE" });
      return { bytes, sheets, xmlMap, sst, nXf, style: null };
    }
    const FAST_FIRST = (() => { const q = /[?&]sheetFastFirst=(\d+)/.exec(location.search || ""); return q ? +q[1] : 4000; })();   // 처음에 읽는 행 수(첫 화면 + 여유). 나머지는 열린 뒤 뒤에서(bgLoad)
    function fastCells(sh, ws, fast) {
      const info = fast.sheets.get(ws.name);
      // 스타일 · 서식 있는 공유 문자열: ExcelJS 가 자리표 칸에 붙인 것을 꺼낸다
      if (info.styleRow && !fast.style) {
        fast.style = new Array(fast.nXf);
        for (let i = 0; i < fast.nXf; i++) { const c = ws.findCell(info.styleRow + Math.floor(i / 1000), (i % 1000) + 1), st = c && c.style; fast.style[i] = i && st && Object.keys(st).length ? st : undefined; }
      }
      if (info.richRow) for (let i = 0; i < fast.sst.rich.length; i++) { const c = ws.findCell(info.richRow + Math.floor(i / 1000), (i % 1000) + 1); if (c && c.value != null) fast.sst.list[fast.sst.rich[i]] = c.value; }
      if (ws._rows && ws._rows.length >= FAST_ROW0) ws._rows.length = FAST_ROW0 - 1;
      const styles = fast.style || [];
      // 빈자리 서식(ExcelJS Cell 생성자의 _mergeStyle(행, 열) 과 같게)
      const colSt = (c) => { const col = ws._columns && ws._columns[c]; return col && col.style; }, KEYS = ["numFmt", "font", "alignment", "border", "fill", "protection"];
      const gap = (rs, c) => {
        const a = rs && +rs ? styles[+rs] : null, b = colSt(c);
        if (!a && !(b && Object.keys(b).length)) return undefined;
        const o = {}; for (const k of KEYS) { const v = (a && a[k]) || (b && b[k]); if (v) o[k] = v; }
        return Object.keys(o).length ? o : undefined;
      };
      const opt = { cells: sh.cells, rowMeta: sh.rowMeta, val: sh.val, sst: fast.sst.list, style: (i) => styles[i], FE, gap, st: null, maxRows: FAST_FIRST };
      C.parseSheetData(info.xml, info.from, info.to, opt);
      for (const a of info.links) {
        const t = C.parseRef(a), x = t && ws.findCell(t.r1 + 1, t.c1 + 1), h = x && (x.hyperlink || (x.value && x.value.hyperlink));
        if (!h) continue;
        const k = K(t.r1, t.c1), c = sh.cells.get(k);
        if (c) { if (c.f == null && c.v && typeof c.v === "object" && c.v.richText) c.v = c.v.richText.map((q) => q.text).join(""); c.link = h; } else sh.cells.set(k, { v: null, link: h });
      }
      if (opt.st.done) { info.xml = null; return; }
      // 다 읽기 전에도 스크롤 범위는 끝까지(마지막 행 · dimension 기준)
      let mr = -1, mc = -1; for (const k of sh.cells.keys()) { const r = KR(k), c = KC(k); if (r > mr) mr = r; if (c > mc) mc = c; }
      const d = info.dim;
      sh.ext = { mr: Math.max(mr, info.lastRow, d ? d.r2 : -1), mc: Math.max(mc, d ? d.c2 : -1) }; sh.extOk = true;
      (bgLoad || (bgLoad = { jobs: [], t0: 0 })).jobs.push({ sh, info, opt });
    }
    // 병합 안쪽 칸 값은 비운다(ExcelJS 길과 같게)
    function fastMergeFix(sh) {
      for (const g of sh.merges) for (let r = g.r1; r <= g.r2; r++) for (let c = g.c1; c <= g.c2; c++) { if (r === g.r1 && c === g.c1) continue; const k = K(r, c), x = sh.cells.get(k); if (x && x.v != null) { if (x.s || x.f != null || x.note || x.link) sh.cells.set(k, { ...x, v: null }); else sh.cells.delete(k); } }
    }
    async function loadExcelJS() {
      tm("스크립트");
      const wb = new ExcelJS.Workbook();
      let fast = null;
      if (window.JSZip && ctx.bytes.length >= FAST_MIN / 8) { try { fast = await fastPrep(); } catch (e) { Fx.L("빠른 읽기 준비 실패 → 보통 길로 " + (e && e.stack || e)); fast = null; } }
      if (fast) { fastXml = fast.xmlMap; tm("빠른 읽기 준비"); }
      await wb.xlsx.load(fast ? fast.bytes.buffer : ctx.bytes.slice().buffer);
      if (fast) fast.bytes = null;
      book.wb = wb; tm("ExcelJS 읽기");
      for (const ws of wb.worksheets) {
        const sh = newSheet(ws.name); sh.ws = ws; sh.hidden = ws.state && ws.state !== "visible";
        const pr = ws.properties || {};
        if (pr.defaultRowHeight) sh.defH = Math.max(12, Math.round(pr.defaultRowHeight * 4 / 3));
        if (pr.defaultColWidth) sh.defW = Math.round(pr.defaultColWidth * 7 + 5);
        const v0 = (ws.views && ws.views[0]) || {};
        if (v0.showGridLines === false) sh.grid = false;
        if (v0.state === "frozen" && (v0.xSplit || v0.ySplit)) sh.freeze = { r: v0.ySplit || 0, c: v0.xSplit || 0 };
        else if (v0.state === "split" && (v0.xSplit || v0.ySplit)) {
          // 나누기 위치(1/20 pt)에서 머리 칸 몫을 빼고 픽셀로. 위 창 첫 칸은 시트 XML 의 sheetView topLeftCell(readSheetXml), 아래 창 첫 칸은 pane topLeftCell
          const py = Math.max(0, Math.round((v0.ySplit || 0) / 15 - SPLIT_HY)), px = Math.max(0, Math.round((v0.xSplit || 0) / 15 - SPLIT_HX));
          const bl = C.parseRef(v0.topLeftCell || "A1") || { r1: 0, c1: 0 };
          sh.freeze = { r: py ? 1 : 0, c: px ? 1 : 0, split: true, py, px }; sh.split = { tr: 0, lc: 0, br: bl.r1, bc: bl.c1 };
        }
        if (pr.tabColor && pr.tabColor.argb) sh.tabColor = "#" + pr.tabColor.argb.slice(-6);
        if (ws.autoFilter) { const t = C.parseRef(typeof ws.autoFilter === "string" ? ws.autoFilter : ws.autoFilter.from ? `${ws.autoFilter.from}:${ws.autoFilter.to}` : ""); if (t) sh.filter = { r: t.r1, c1: t.c1, c2: t.c2, r2: t.r2, crit: new Map() }; }
        (ws.columns || []).forEach((col, i) => {
          if (!col) return;
          const m = {};
          if (col.width != null && col.isCustomWidth !== false) m.w = Math.round(col.width * 7 + 5);
          if (col.hidden) m.hidden = true;
          if (col.outlineLevel) m.outline = col.outlineLevel;
          const st = col.style; if (st && Object.keys(st).length) m.style = st;
          if (Object.keys(m).length) sh.colMeta.set(i, m);
        });
        if (fast && fast.sheets.has(ws.name)) { fastCells(sh, ws, fast); tm("칸 읽기 " + ws.name); }
        else ws.eachRow({ includeEmpty: true }, (row, rn) => {
          const m = {};
          if (row.height) m.h = Math.round(row.height * 4 / 3);
          if (row.hidden) m.hidden = true;
          if (row.outlineLevel) m.outline = row.outlineLevel;
          if (Object.keys(m).length) sh.rowMeta.set(rn - 1, m);
          row.eachCell({ includeEmpty: true }, (cell, cn) => {
            const k = K(rn - 1, cn - 1);
            const st = cell.style && Object.keys(cell.style).length ? cell.style : undefined;
            let v = cell.value, f, fr, arr, link = null, note = null;
            if (cell.note) note = typeof cell.note === "string" ? cell.note : ((cell.note.texts || []).map((x) => x.text).join("") || null);
            if (v && typeof v === "object" && v.hyperlink != null && v.formula == null) { link = v.hyperlink; v = v.text; if (v && typeof v === "object" && v.richText) v = v.richText.map((x) => x.text).join(""); }
            if (cell.type === ExcelJS.ValueType.Merge) v = null;
            else if (v && typeof v === "object" && !(v instanceof Date) && (v.formula != null || v.sharedFormula != null)) {
              f = cell.formula; fr = v.result;
              if (v.shareType === "array" && v.ref) arr = v.ref;
              v = null;
              if (f == null) { v = fr; f = undefined; }
              else f = C.stripXlfn(f);
            }
            if (v instanceof Date) v = C.dateToSerial(v);
            if (v == null && f == null && !st && !note && !link) return;
            const c = { v: v == null ? null : v };
            if (note) c.note = note; if (link) c.link = link;
            if (f != null) {
              c.f = f;
              if (fr !== undefined && fr !== null) { fr = fr instanceof Date ? C.dateToSerial(fr) : typeof fr === "object" ? (fr.error ? new FE(fr.error) : undefined) : fr; if (fr !== undefined) { c.fr = fr; sh.val.set(k, fr); } }
              if (arr) c.arr = arr;
            }
            if (st) c.s = st;
            sh.cells.set(k, c);
          });
        });
        for (const m of Object.values(ws._merges || {})) { const g = m.model || m; if (g && g.top) sh.merges.push({ r1: g.top - 1, c1: g.left - 1, r2: g.bottom - 1, c2: g.right - 1 }); }
        if (fast && fast.sheets.has(ws.name)) fastMergeFix(sh);
        sh.origName = ws.name; if (ws.state === "veryHidden") sh.hidden = "veryHidden";
        try { readExtras(sh, ws); } catch (e) { Fx.L("부가 정보 읽기 실패 " + (e && e.stack || e)); }
        for (const im of ws.getImages ? ws.getImages() : []) {
          try {
            const media = wb.getImage(+im.imageId); if (!media) continue;
            const tl = im.range.tl, br = im.range.br;
            const o = { kind: "image", imageId: +im.imageId, ext: media.extension || "png", bytes: media.buffer ? new Uint8Array(media.buffer) : b64ToU8(media.base64 || ""), col: tl.nativeCol, colOff: (tl.nativeColOff || 0) / 9525, row: tl.nativeRow, rowOff: (tl.nativeRowOff || 0) / 9525, w: 0, h: 0, br: br ? { col: br.nativeCol, colOff: (br.nativeColOff || 0) / 9525, row: br.nativeRow, rowOff: (br.nativeRowOff || 0) / 9525 } : null };
            if (im.range.ext && im.range.ext.width) { o.w = im.range.ext.width; o.h = im.range.ext.height; }
            sh.objs.push(o);
          } catch (e) { Fx.L("그림 읽기 실패 " + e.message); }
        }
        book.sheets.push(sh);
      }
      // 그림 상자 크기(오른쪽 아래 앵커 → 픽셀)
      for (const sh of book.sheets) for (const o of sh.objs) if ((!o.w || !o.h) && o.br) { const x = pxCol(sh, o.col) + o.colOff, y = pxRow(sh, o.row) + o.rowOff; o.w = Math.max(4, pxCol(sh, o.br.col) + o.br.colOff - x); o.h = Math.max(4, pxRow(sh, o.br.row) + o.br.rowOff - y); o.br = null; }
      // 도형 · 차트 (ExcelJS 가 못 읽는 것)
      try {
        const dm = window.FxSheetDraw ? await FxSheetDraw.read(ctx.bytes) : new Map();
        for (const [name, list] of dm) {
          const sh = book.sheets.find((s) => s.name === name); if (!sh) continue;
          for (const o of list) {
            let x, y, w, h;
            if (o.abs) { x = o.abs.x; y = o.abs.y; } else { x = pxCol(sh, o.from.col) + o.from.colOff; y = pxRow(sh, o.from.row) + o.from.rowOff; }
            if (o.to) { w = pxCol(sh, o.to.col) + o.to.colOff - x; h = pxRow(sh, o.to.row) + o.to.rowOff - y; } else if (o.ext) { w = o.ext.w; h = o.ext.h; } else { w = 100; h = 60; }
            const a = anchorPx(sh, x, y);
            sh.objs.push({ ...o, ...a, w: Math.max(0, Math.round(w)), h: Math.max(0, Math.round(h)) });
          }
        }
      } catch (e) { Fx.L("도형 읽기 실패 " + (e && e.stack || e)); }
      try {
        for (const dn of wb.definedNames.model || []) {
          const list = [];
          for (const r of dn.ranges || []) { const t = C.parseRef(r); if (t && t.sheet) list.push({ sheet: t.sheet, r1: t.r1, c1: t.c1, r2: t.r2, c2: t.c2 }); }
          if (list.length) { list.label = dn.name; book.names.set(dn.name.toUpperCase(), list); }
        }
      } catch {}
      // ExcelJS 가 못 읽는 것: 쪽 나누기 · 빈 칸 메모 · 상수 이름 — 원본 zip 에서
      tm("시트 만들기");
      try { await scanZip(); } catch (e) { Fx.L("zip 읽기 실패 " + (e && e.stack || e)); }
      tm("zip 훑기");
      if (window.FxSheetKeep) { try { book.keep = await FxSheetKeep.scan(ctx.bytes); } catch (e) { Fx.L("피벗 읽기 실패 " + e); } }
    }

    function loadSheetJS() {
      const wb = XLSX.read(ctx.bytes, { type: "array", cellFormula: true, cellNF: true, cellStyles: true, cellDates: false });
      book.xwb = wb;
      const hiddenOf = (i) => { try { return !!wb.Workbook.Sheets[i].Hidden; } catch { return false; } };
      wb.SheetNames.forEach((name, i) => {
        const ws = wb.Sheets[name], sh = newSheet(name); sh.hidden = hiddenOf(i);
        for (const a of Object.keys(ws)) {
          if (a[0] === "!") continue;
          const x = ws[a], p = XLSX.utils.decode_cell(a), k = K(p.r, p.c);
          const c = { v: null };
          if (x.t === "e") c.v = { error: x.w || "#N/A" };
          else if (x.t === "d") c.v = C.dateToSerial(x.v);
          else if (x.v != null && x.t !== "z") c.v = x.v;
          if (x.f) { c.f = C.stripXlfn(x.f); c.fr = c.v && c.v.error ? new FE(c.v.error) : c.v; c.v = null; if (c.fr != null) sh.val.set(k, c.fr); else delete c.fr; }
          if (x.z && x.z !== "General") c.s = { numFmt: x.z };
          if (c.v == null && c.f == null && !c.s) continue;
          sh.cells.set(k, c);
        }
        (ws["!cols"] || []).forEach((col, i) => { if (!col) return; const m = {}; const w = col.wpx || (col.wch ? col.wch * 7 + 5 : col.width ? col.width * 7 + 5 : 0); if (w) m.w = Math.round(w); if (col.hidden) m.hidden = true; if (Object.keys(m).length) sh.colMeta.set(i, m); });
        (ws["!rows"] || []).forEach((row, i) => { if (!row) return; const m = {}; const h = row.hpx || (row.hpt ? row.hpt * 4 / 3 : 0); if (h) m.h = Math.round(h); if (row.hidden) m.hidden = true; if (Object.keys(m).length) sh.rowMeta.set(i, m); });
        for (const m of ws["!merges"] || []) sh.merges.push({ r1: m.s.r, c1: m.s.c, r2: m.e.r, c2: m.e.c });
        book.sheets.push(sh);
      });
      const nm = (wb.Workbook && wb.Workbook.Names) || [];
      for (const n of nm) { const t = C.parseRef(n.Ref || ""); if (t && t.sheet) { const l = [{ sheet: t.sheet, r1: t.r1, c1: t.c1, r2: t.r2, c2: t.c2 }]; l.label = n.Name; book.names.set(n.Name.toUpperCase(), l); } }
      // xls 서식(글꼴·채우기·테두리·맞춤)은 SheetJS 무료판이 못 읽어 BIFF 레코드를 직접 읽는다
      if (ext === "xls" && window.FxSheetXls) {
        try {
          const st = FxSheetXls.read(ctx.bytes);
          (st.sheets || []).forEach((x, i) => {
            const sh = book.sheets[i]; if (!sh) return;
            for (const [key, s] of x.cellStyle || []) { const [r, c] = key.split(":").map(Number), k = K(r, c), cell = sh.cells.get(k); if (cell) cell.s = s; else sh.cells.set(k, { v: null, s }); }
            for (const [c, s] of x.colStyle || []) sh.colMeta.set(c, { ...(sh.colMeta.get(c) || {}), style: s });
            for (const [c, m] of x.cols || []) { const o = { ...(sh.colMeta.get(c) || {}) }; if (m.wpx != null) o.w = Math.round(m.wpx); if (m.hidden) o.hidden = true; sh.colMeta.set(c, o); }
            for (const [r, m] of x.rows || []) { const o = { ...(sh.rowMeta.get(r) || {}) }; if (m.hpx != null) o.h = Math.round(m.hpx); if (m.hidden) o.hidden = true; sh.rowMeta.set(r, o); }
            if (x.defW) sh.defW = Math.round(x.defW); if (x.defH) sh.defH = Math.round(x.defH);
            if (x.freeze && (x.freeze.r || x.freeze.c)) sh.freeze = { r: x.freeze.r, c: x.freeze.c };
          });
        } catch (e) { Fx.L("xls 서식 읽기 실패 " + (e && e.stack || e)); saveMode = "sheetjs-xls"; }
      }
    }

    // csv — 원래 인코딩(UTF-8 / CP949)·BOM·구분자·줄바꿈을 그대로 지켜서 저장
    function loadCsv() {
      const bytes = ctx.bytes;
      let enc = "utf-8", text; const bom = bytes[0] === 0xef && bytes[1] === 0xbb && bytes[2] === 0xbf;
      try { text = new TextDecoder("utf-8", { fatal: true }).decode(bom ? bytes.subarray(3) : bytes); }
      catch { enc = "cp949"; text = new TextDecoder("euc-kr").decode(bytes); }
      const eol = text.includes("\r\n") ? "\r\n" : "\n";
      const first = text.split(/\r?\n/, 1)[0];
      const delim = [",", "\t", ";", "|"].map((d) => [d, first.split(d).length]).sort((a, b) => b[1] - a[1])[0][0];
      const endNL = /\r?\n$/.test(text);
      const rows = parseCsv(text, delim);
      if (endNL && rows.length && rows[rows.length - 1].length === 1 && rows[rows.length - 1][0] === "") rows.pop();
      const sh = newSheet((ctx.name || "csv").replace(/\.[^.]+$/, ""));
      rows.forEach((row, r) => {
        sh.rowMeta.set(r, { n: row.length });
        row.forEach((s, c) => { if (s === "") return; sh.cells.set(K(r, c), s.startsWith("=") && s.length > 1 ? { v: null, f: s.slice(1) } : { v: s }); });
      });
      // 열 너비: 앞 200행 글자 길이로 대충
      const wmax = new Map();
      for (let r = 0; r < Math.min(rows.length, 200); r++) rows[r].forEach((s, c) => { const w = Math.min(320, 16 + [...s].reduce((a, ch) => a + (ch.charCodeAt(0) > 0x2e80 ? 13 : 7.5), 0)); if (w > (wmax.get(c) || 0)) wmax.set(c, w); });
      for (const [c, w] of wmax) if (w > 64) sh.colMeta.set(c, { w: Math.round(w), auto: true });
      book.sheets.push(sh);
      csvInfo = { enc, bom, eol, delim, endNL };
    }
    function parseCsv(s, d) {
      const rows = []; let row = [], f = "", q = false;
      for (let i = 0; i < s.length; i++) {
        const ch = s[i];
        if (q) { if (ch === '"') { if (s[i + 1] === '"') { f += '"'; i++; } else q = false; } else f += ch; }
        else if (ch === '"' && f === "") q = true;
        else if (ch === d) { row.push(f); f = ""; }
        else if (ch === "\n" || ch === "\r") { if (ch === "\r" && s[i + 1] === "\n") i++; row.push(f); rows.push(row); row = []; f = ""; }
        else f += ch;
      }
      row.push(f); rows.push(row);
      return rows;
    }
    function b64ToU8(s) { s = String(s).replace(/^data:[^,]*,/, ""); const b = atob(s); const u = new Uint8Array(b.length); for (let i = 0; i < b.length; i++) u[i] = b.charCodeAt(i); return u; }
    function u8ToB64(u) { let s = ""; for (let i = 0; i < u.length; i += 0x8000) s += String.fromCharCode.apply(null, u.subarray(i, i + 0x8000)); return btoa(s); }

    if (ext === "csv") loadCsv();
    else if (ext === "xlsx") {
      try { await loadExcelJS(); }
      catch (e) { Fx.L(`ExcelJS 실패 → SheetJS 로: ${e && e.message || e}`); book.sheets = []; book.wb = null; saveMode = "sheetjs-xlsx"; loadSheetJS(); }
    } else loadSheetJS();
    if (!book.sheets.length) book.sheets.push(newSheet("Sheet1"));
    const rich = saveMode === "exceljs" || saveMode === "xls";       // 서식 저장 가능
    const objOk = saveMode === "exceljs";                             // 그림·도형·차트 저장 가능
    const calc = new C.Calc(book); tm("계산기");

    // =====================================================================
    // 값 보이기 · 입력 해석
    // =====================================================================
    const isErr = (v) => v instanceof FE;
    const fmtOf = (cell) => (cell && cell.s && cell.s.numFmt) || "General";
    const isDateFmt = (f) => { try { return f !== "General" && SSF.is_date(f); } catch { return false; } };
    const fixFmt = (f) => (f === "mm-dd-yy" || f === "m/d/yy" ? "yyyy-mm-dd" : f === "General" ? "General" : f);
    function fmtNum(v, f) {
      if (f === "@") return String(v);
      try { return SSF.format(fixFmt(f), v); } catch { return String(v); }
    }
    function showVal(v, cell) {
      if (v == null) return "";
      if (isErr(v)) return v.error;
      if (typeof v === "boolean") return v ? "TRUE" : "FALSE";
      if (typeof v === "number") return book.kind === "csv" && cell && cell.f == null ? String(cell.v) : fmtNum(v, fmtOf(cell));
      return String(v);
    }
    const valueAt = (sh, r, c) => calc.value(sh, r, c);
    function textAt(sh, r, c) { const cell = sh.cells.get(K(r, c)); if (!cell) return ""; if (book.kind === "csv" && cell.f == null) return cell.v == null ? "" : String(cell.v); return showVal(calc.value(sh, r, c), cell); }
    const num15 = (v) => String(Number(v.toPrecision(15)));
    function serialToYmd(v) {
      const d = new Date(C.EPOCH + Math.round(v * 864e5)), p = (n) => String(n).padStart(2, "0");
      let s = `${d.getUTCFullYear()}-${p(d.getUTCMonth() + 1)}-${p(d.getUTCDate())}`;
      const t = Math.round((v - Math.floor(v)) * 86400);
      if (t) s += ` ${p(Math.floor(t / 3600))}:${p(Math.floor(t / 60) % 60)}` + (t % 60 ? ":" + p(t % 60) : "");
      return s;
    }
    // 편집 칸 · 수식 줄에 보일 원래 글자
    function rawText(cell) {
      if (!cell) return "";
      if (cell.f != null) return "=" + cell.f;
      const v = cell.v;
      if (v == null) return "";
      if (book.kind === "csv") return String(v);
      if (typeof v === "number") {
        const f = fmtOf(cell);
        if (isDateFmt(f)) return Math.abs(v) < 1 && v ? fmtNum(v, "h:mm:ss") : serialToYmd(v);
        if (/%/.test(f.replace(/"[^"]*"/g, ""))) return num15(v * 100) + "%";
        return num15(v);
      }
      if (typeof v === "boolean") return v ? "TRUE" : "FALSE";
      if (typeof v === "object") { const p = calc.plain(cell); return isErr(p) ? p.error : String(p ?? ""); }
      const s = String(v);
      return /^[=+\-]|^\s*[-+]?[\d.,]+%?\s*$|^(TRUE|FALSE)$/i.test(s) && s !== "-" ? "'" + s : s;
    }
    // 친 글자 → 칸 값(+필요하면 표시 형식)
    function parseInput(text, old) {
      if (book.kind === "csv") return text === "" ? null : text.startsWith("=") && text.length > 1 ? { v: null, f: text.slice(1) } : { v: text };
      const s0 = old && old.s;
      const base = (v, fmt) => { const c = { v }; let s = s0; if (fmt && (!s || !s.numFmt || s.numFmt === "General")) s = { ...(s || {}), numFmt: fmt }; if (s) c.s = s; return c; };
      if (text === "") return s0 ? { v: null, s: s0 } : null;
      if (text.startsWith("'")) return base(text.slice(1));
      if (text.startsWith("=") && text.length > 1) { const c = { v: null, f: text.slice(1) }; if (s0) c.s = s0; return c; }
      if (s0 && s0.numFmt === "@") return base(text);
      const t = text.trim();
      let m;
      if (/^[-+]?(\d+\.?\d*|\.\d+)([eE][-+]?\d+)?$/.test(t)) return base(Number(t));
      if (/^[-+]?\d{1,3}(,\d{3})+(\.\d+)?$/.test(t)) return base(Number(t.replace(/,/g, "")), "#,##0" + (t.includes(".") ? ".00" : ""));
      if ((m = /^([-+]?[\d,]*\.?\d+)\s*%$/.exec(t))) return base(Number(m[1].replace(/,/g, "")) / 100, "0%");
      if ((m = /^[₩\\]\s*([-+]?[\d,]*\.?\d+)$/.exec(t))) return base(Number(m[1].replace(/,/g, "")), '"₩"#,##0');
      if ((m = /^(\d{4})[-./](\d{1,2})[-./](\d{1,2})\.?(?:\s+(\d{1,2}):(\d{2})(?::(\d{2}))?)?$/.exec(t))) {
        const y = +m[1], mo = +m[2], d = +m[3];
        if (mo >= 1 && mo <= 12 && d >= 1 && d <= 31) { let v = C.ymdSerial(y, mo, d); if (m[4] != null) v += (+m[4] * 3600 + +m[5] * 60 + +(m[6] || 0)) / 86400; return base(v, m[4] != null ? "yyyy-mm-dd h:mm" : "yyyy-mm-dd"); }
      }
      if ((m = /^(\d{1,2}):(\d{2})(?::(\d{2}))?$/.exec(t)) && +m[1] < 24 && +m[2] < 60) return base((+m[1] * 3600 + +m[2] * 60 + +(m[3] || 0)) / 86400, m[3] ? "h:mm:ss" : "h:mm");
      if (/^(TRUE|FALSE)$/i.test(t)) return base(/^TRUE$/i.test(t));
      return base(text);
    }

    // =====================================================================
    // 되돌리기 — 묶음(tx) 단위
    // =====================================================================
    const undoS = [], redoS = [];
    let tx = null, dirtyOnce = false;
    const PARTS = ["cells", "colMeta", "rowMeta", "merges", "objs"];
    // 배열은 얕은 복사, Map 은 새 Map, 나머지(객체)는 늘 새 객체로 바꿔 끼우므로 그대로
    const copyPart = (sh, p) => { const v = sh[p]; return Array.isArray(v) ? v.slice() : v instanceof Map ? new Map(v) : v == null ? null : v; };
    function begin(label) { tx = { label, cells: new Map(), snaps: new Map(), book: null, sheet: cur && cur.uid, sel: { ...sel } }; return tx; }
    function snap(sh, parts) {
      let s = tx.snaps.get(sh.uid); if (!s) tx.snaps.set(sh.uid, (s = { sh, before: {}, after: {} }));
      for (const p of parts.split(" ")) if (!(p in s.before)) s.before[p] = copyPart(sh, p);
    }
    // 이름 정의(book.names · namesRaw) 통째 복사 — 행 삽입·시트 이름 바꾸기 되돌리기용
    const cloneNames = () => ({ m: new Map([...book.names].map(([k, l]) => { const n = l.map((x) => ({ ...x })); for (const p of ["label", "local", "hidden"]) if (p in l) n[p] = l[p]; return [k, n]; })), raw: (book.namesRaw || []).map((x) => ({ ...x })) });
    const putNames = (o) => { const c = { m: new Map([...o.m].map(([k, l]) => { const n = l.map((x) => ({ ...x })); for (const p of ["label", "local", "hidden"]) if (p in l) n[p] = l[p]; return [k, n]; })), raw: o.raw.map((x) => ({ ...x })) }; book.names = c.m; book.namesRaw = c.raw; };
    function snapNames() { if (!tx.names) tx.names = { before: cloneNames() }; }
    // 피벗 정의 목록(book.keep.pivots) — 피벗 객체는 고칠 때 늘 새 객체로 바꿔 끼우므로 배열만 복사
    function snapPivots() { if (!tx.pv) tx.pv = { before: ((book.keep && book.keep.pivots) || []).slice() }; }
    function snapBook() { if (!tx.book) tx.book = { before: { sheets: book.sheets.slice(), names: book.sheets.map((s) => s.name) } }; }
    // 칸 하나 바꾸기(되돌리기 기록 + 계산 표시)
    function putCell(sh, k, cell) {
      const old = sh.cells.get(k);
      if (tx) { let m = tx.cells.get(sh.uid); if (!m) tx.cells.set(sh.uid, (m = { sh, before: new Map() })); if (!m.before.has(k)) m.before.set(k, old); }
      if (cell == null || (cell.v == null && cell.f == null && !cell.s && !cell.note && !cell.link)) sh.cells.delete(k); else sh.cells.set(k, cell);
      const r = KR(k), c = KC(k);
      if (cell && sh.extOk && (r > sh.ext.mr || c > sh.ext.mc)) { sh.ext.mr = Math.max(sh.ext.mr, r); sh.ext.mc = Math.max(sh.ext.mc, c); }
      else if (!cell || !sh.cells.has(k)) sh.extOk = false;
      calc.touch(sh, k, (old && old.f != null) || (cell && cell.f != null));
    }
    function end(opts = {}) {
      const t = tx; tx = null; if (!t) return;
      if (VO) { voRevert(t); return; }
      if (t.names) t.names.after = cloneNames();
      if (t.pv) t.pv.after = ((book.keep && book.keep.pivots) || []).slice();
      const structural = t.book || t.snaps.size || t.names || t.pv;
      for (const s of t.snaps.values()) for (const p in s.before) s.after[p] = copyPart(s.sh, p);
      for (const m of t.cells.values()) { m.after = new Map(); for (const k of m.before.keys()) m.after.set(k, m.sh.cells.get(k)); }
      if (t.book) t.book.after = { sheets: book.sheets.slice(), names: book.sheets.map((s) => s.name) };
      if (!structural && ![...t.cells.values()].some((m) => m.before.size)) return;
      undoS.push(t); if (undoS.length > 200) undoS.shift(); redoS.length = 0;
      if (structural && !opts.metaOnly) calc.reset(); else calc.flush();
      changed();
    }
    function applyTx(t, which) {
      if (t.book) { const b = t.book[which]; book.sheets = b.sheets.slice(); book.sheets.forEach((s, i) => { s.name = b.names[i]; }); }
      if (t.names) putNames(t.names[which]);
      if (t.pv) { book.keep = book.keep || { vba: false, pivots: [], other: [] }; book.keep.pivots = t.pv[which].slice(); }
      for (const s of t.snaps.values()) for (const p in s[which]) s.sh[p] = copyPart({ [p]: s[which][p] }, p);
      let meta = true;
      for (const s of t.snaps.values()) for (const p in s[which]) if (p === "cells" || p === "merges") meta = false;
      for (const m of t.cells.values()) for (const [k, c] of m[which]) {
        if (c == null) m.sh.cells.delete(k); else m.sh.cells.set(k, c);
        m.sh.extOk = false; calc.touch(m.sh, k, true);
      }
      if (t.book || t.names || (t.snaps.size && !meta)) calc.reset(); else calc.flush();
      for (const s of t.snaps.values()) { s.sh.extOk = false; s.sh.fix = null; }
      const sh = book.sheets.find((s) => s.uid === t.sheet) || cur;
      if (!book.sheets.includes(cur)) cur = book.sheets[0];
      if (sh !== cur && book.sheets.includes(sh)) switchSheet(sh, true);
      sel = { ...t.sel }; selObj = null;
      layout(); drawTabs(); changed();
    }
    // 뷰어 마지막 방어선: 묶음 안에서 바뀐 것을 원래대로(되돌리기 기록 · 고침 표시 없이)
    function voRevert(t) {
      if (t.book) { const b = t.book.before; book.sheets = b.sheets.slice(); book.sheets.forEach((s, i) => { s.name = b.names[i]; }); }
      if (t.names) putNames(t.names.before);
      if (t.pv && book.keep) book.keep.pivots = t.pv.before.slice();
      for (const s of t.snaps.values()) for (const p in s.before) { s.sh[p] = copyPart({ [p]: s.before[p] }, p); s.sh.extOk = false; s.sh.fix = null; }
      for (const m of t.cells.values()) for (const [k, c] of m.before) { if (c == null) m.sh.cells.delete(k); else m.sh.cells.set(k, c); m.sh.extOk = false; calc.touch(m.sh, k, true); }
      calc.reset();
      if (!book.sheets.includes(cur)) cur = book.sheets.find((s) => !s.hidden) || book.sheets[0];
      selObj = null; layout(); drawTabs(); voMsg();
    }
    function undo() { if (VO) return voMsg(); if (editing) cancelEdit(); const t = undoS.pop(); if (!t) return Fx.status("되돌릴 것이 없습니다"); if (t.custom) t.undo(); else applyTx(t, "before"); redoS.push(t); Fx.status("되돌림: " + t.label); }
    function redo() { if (VO) return voMsg(); if (editing) cancelEdit(); const t = redoS.pop(); if (!t) return; if (t.custom) t.redo(); else applyTx(t, "after"); undoS.push(t); Fx.status("다시 함: " + t.label); }
    function changed() { if (VO) { dataVer++; render(); return; } dirtyOnce = true; dataVer++; Fx.dirty(); render(); }

    // =====================================================================
    // 화면 뼈대
    // =====================================================================
    const view = Fx.view, bar = Fx.bar;
    view.innerHTML = ""; view.classList.add("xs-host");
    const root = el("div", "xs");
    const fbar = el("div", "xs-fbar");
    const nameBox = el("input", "xs-name"); nameBox.spellcheck = false; nameBox.title = "이름 상자 — 주소(예: B3, A1:C5)를 넣고 Enter";
    const fxLab = el("span", "xs-fx", "fx");
    const fInput = el("textarea", "xs-finput"); fInput.rows = 1; fInput.spellcheck = false; fInput.title = "수식 입력줄";
    fbar.append(nameBox, fxLab, fInput);
    if (VO) { fInput.readOnly = true; fInput.title = "수식 입력줄(읽기 전용)"; fxLab.title = ""; fxLab.style.cursor = "default"; }
    if (!VO) { fxLab.title = "함수 삽입 (Shift+F3)"; fxLab.style.cursor = "pointer"; }
    fxLab.addEventListener("mousedown", (e) => { e.preventDefault(); if (VO) return; if (editing) commitEdit(); fnWizard(); });
    // 인수 나누기(괄호·따옴표 안 쉼표는 건너뜀)
    const splitArgs = (t) => { const o = []; let d = 0, q = false, cur2 = ""; for (const ch of t) { if (ch === '"') q = !q; if (!q && (ch === "(" || ch === "{")) d++; if (!q && (ch === ")" || ch === "}")) d--; if (!q && !d && ch === ",") { o.push(cur2); cur2 = ""; } else cur2 += ch; } o.push(cur2); return o; };
    const gridBox = el("div", "xs-grid");
    const corner = el("div", "xs-corner"); corner.title = "모두 고르기";
    const colHead = el("div", "xs-colhead"), colIn = el("div", "xs-in"); colHead.append(colIn);
    const rowHead = el("div", "xs-rowhead"), rowIn = el("div", "xs-in"); rowHead.append(rowIn);
    const scroller = el("div", "xs-scroll fx-paper");   // 셀 영역 = 종이(어두운 화면에서 「종이 어둡게」면 뒤집힘)
    const space = el("div", "xs-space");
    const linesL = el("div", "xs-lines"), bgL = el("div", "xs-bgs"), txtL = el("div", "xs-txts"), objL = el("div", "xs-imgs"), selL = el("div", "xs-sel"), refL = el("div", "xs-refs");
    const ed = el("textarea", "xs-ed idle"); ed.spellcheck = false; ed.setAttribute("autocomplete", "off"); ed.setAttribute("aria-label", "칸 입력");
    if (VO) ed.readOnly = true;   // 뷰어: 글자·한글 조합·끌어 놓기가 칸에 들어가지 않게
    // 틀 고정 창(위 · 왼쪽 · 모서리) — sticky 로 붙어 있는다
    const paneTop = el("div", "xs-pane xs-ptop"), paneLeft = el("div", "xs-pane xs-pleft"), paneCorner = el("div", "xs-pane xs-pcorner");
    paneTop.append(paneCorner);
    space.append(paneTop, paneLeft, linesL, bgL, txtL, refL, selL, objL, ed);
    scroller.append(space);
    const zoomBox = el("div", "xs-zoom");
    zoomBox.append(corner, colHead, rowHead, scroller);
    gridBox.append(zoomBox);
    const foot = el("div", "xs-foot");
    const tabsBox = el("div", "xs-tabs"), addTab = el("button", "xs-addtab", "+"); addTab.title = "새 시트";
    const summary = el("div", "xs-sum");
    const zoomUi = el("div", "xs-zoomui"), zoomR = el("input"), zoomL = el("span", "xs-zoomlab", "100%");
    zoomR.type = "range"; zoomR.min = 25; zoomR.max = 300; zoomR.step = 5; zoomR.value = 100; zoomR.title = "확대/축소 (Ctrl+휠)";
    const zb = (t, d) => { const b = el("button", "xs-zb", t); b.onmousedown = (e) => e.preventDefault(); b.onclick = () => setZoom(Math.round(Z * 100 + d) / 100); return b; };
    zoomUi.append(zb("−", -10), zoomR, zb("+", 10), zoomL);
    foot.append(addTab, tabsBox, summary, zoomUi);
    if (VO) addTab.style.display = "none";
    root.append(fbar, gridBox, foot);
    view.append(root);

    // 높이: 창 아래 끝까지
    const fit = () => { const top = root.getBoundingClientRect().top; root.style.height = Math.max(200, window.innerHeight - top) + "px"; };
    const ro = new ResizeObserver(() => { fit(); render(); });
    ro.observe(document.getElementById("top")); ro.observe(scroller);
    const bannerEl = document.getElementById("banner"); if (bannerEl) ro.observe(bannerEl);
    const onResize = () => { fit(); render(); };
    window.addEventListener("resize", onResize);

    // =====================================================================
    // 크기 · 위치
    // =====================================================================
    let cur = book.sheets.find((s) => !s.hidden) || book.sheets[0];
    let Z = 1;
    function setZoom(z) {
      z = Math.max(0.25, Math.min(3, z)); if (Math.abs(z - Z) < 0.001) return;
      const sl = scroller.scrollLeft, st = scroller.scrollTop;   // 왼쪽 위 칸을 그대로 두기
      Z = z; zoomBox.style.zoom = String(z); zoomBox.style.width = 100 / z + "%"; zoomBox.style.height = 100 / z + "%";
      // 브라우저마다 zoom 안 퍼센트 크기 계산이 달라 실제 크기를 재서 맞춘다
      if (Math.abs(zoomBox.getBoundingClientRect().width - gridBox.getBoundingClientRect().width) > 2) { zoomBox.style.width = "100%"; zoomBox.style.height = "100%"; }
      zoomR.value = Math.round(z * 100); zoomL.textContent = Math.round(z * 100) + "%";
      scroller.scrollLeft = sl; scroller.scrollTop = st;
      render();
    }
    zoomR.oninput = () => setZoom(+zoomR.value / 100);
    gridBox.addEventListener("wheel", (e) => { if (!(e.ctrlKey || e.metaKey)) return; e.preventDefault(); setZoom(Math.round((Z - Math.sign(e.deltaY) * 0.1) * 10) / 10); }, { passive: false });
    const FZ = () => cur.freeze || { r: 0, c: 0 };
    // 창 나누기: 고정 창과 같은 자리지만 위·왼쪽 창 안을 따로 굴린다(tr · lc = 그 창 첫 행·열)
    const SP = () => (cur.freeze && cur.freeze.split ? cur.split || (cur.split = { tr: 0, lc: 0 }) : null);
    const dY = () => { const s = SP(); return s ? Y[Math.min(s.tr, nR)] : 0; }, dX = () => { const s = SP(); return s ? X[Math.min(s.lc, nC)] : 0; };
    let spAct = { top: false, left: false };
    // 고정 · 나눈 창 크기(픽셀). 나누기는 픽셀 위치(py · px)를 그대로 쓰고, 아래 · 오른쪽 창은 시트 전체를 굴리도록
    // 본문을 (OX, OY) 만큼 밀어서 그린다(나눈 줄 위 행도 아래 창에서 볼 수 있게 — Excel 과 같음)
    const FH = () => { const f = FZ(); return f.split ? (f.r ? f.py || 0 : 0) : Y[Math.min(f.r, nR)]; }, FW = () => { const f = FZ(); return f.split ? (f.c ? f.px || 0 : 0) : X[Math.min(f.c, nC)]; };
    const OY = () => (FZ().split ? FH() : 0), OX = () => (FZ().split ? FW() : 0);
    let nR = 0, nC = 0, X = new Float64Array(1), Y = new Float64Array(1), RH = 46;
    const CH = 24;
    const colW = (sh, c) => { const m = sh.colMeta.get(c); return m ? (m.hidden ? 0 : m.w != null ? m.w : sh.defW) : sh.defW; };
    const rowH = (sh, r) => { const m = sh.rowMeta.get(r); return m ? (m.hidden || m.fh ? 0 : m.h != null ? m.h : sh.defH) : sh.defH; };
    function layout() {
      const e = calc.ext(cur);
      let mr = e.mr, mc = e.mc;
      for (const m of cur.merges) { mr = Math.max(mr, m.r2); mc = Math.max(mc, m.c2); }
      for (const im of cur.objs) { mr = Math.max(mr, im.row + 10); mc = Math.max(mc, im.col + 5); }
      const spx = cur.freeze && cur.freeze.split && cur.split; if (spx) { mr = Math.max(mr, spx.tr + 200); mc = Math.max(mc, spx.lc + 30); }
      nR = Math.min(MAXR, Math.max(nR, mr + 60, 100, sel.r2 >= MAXR - 1 ? 0 : sel.r2 + 30));
      nC = Math.min(MAXC, Math.max(nC, mc + 12, 26, sel.c2 >= MAXC - 1 ? 0 : sel.c2 + 6));
      X = new Float64Array(nC + 1); for (let c = 0; c < nC; c++) X[c + 1] = X[c] + colW(cur, c);
      Y = new Float64Array(nR + 1); for (let r = 0; r < nR; r++) Y[r + 1] = Y[r] + rowH(cur, r);
      space.style.width = X[nC] + OX() + "px"; space.style.height = Y[nR] + OY() + "px";
      RH = Math.max(40, String(nR).length * 8 + 16);
      gridBox.style.setProperty("--rh", RH + "px"); gridBox.style.setProperty("--ch", CH + "px");
      render();
    }
    const bsearch = (A, n, v) => { let lo = 0, hi = n; while (lo < hi) { const m = (lo + hi) >> 1; if (A[m + 1] <= v) lo = m + 1; else hi = m; } return Math.min(lo, n - 1); };
    const rowAt = (y) => bsearch(Y, nR, y), colAt = (x) => bsearch(X, nC, x);
    const cX = (c) => X[Math.min(c, nC)], rY = (r) => Y[Math.min(r, nR)];
    // 병합
    const mergeAt = (sh, r, c) => { for (const m of sh.merges) if (r >= m.r1 && r <= m.r2 && c >= m.c1 && c <= m.c2) return m; return null; };
    function expand(g) {
      let ch = true; g = { ...g };
      while (ch) { ch = false; for (const m of cur.merges) if (m.r1 <= g.r2 && m.r2 >= g.r1 && m.c1 <= g.c2 && m.c2 >= g.c1 && (m.r1 < g.r1 || m.r2 > g.r2 || m.c1 < g.c1 || m.c2 > g.c2)) { g.r1 = Math.min(g.r1, m.r1); g.r2 = Math.max(g.r2, m.r2); g.c1 = Math.min(g.c1, m.c1); g.c2 = Math.max(g.c2, m.c2); ch = true; } }
      return g;
    }

    // =====================================================================
    // 고르기 상태
    // =====================================================================
    // sel: 바탕 칸(ar,ac) · 끝(er,ec) · 범위(r1..c2) · mode cells|cols|rows|all
    let sel = { ar: 0, ac: 0, er: 0, ec: 0, r1: 0, c1: 0, r2: 0, c2: 0, mode: "cells" };
    let selObj = null;
    // 여러 범위(Ctrl+누르기) · 수식 보기 · 자동 채우기 옵션 · 참조 추적 화살표 · 쪽 나누기 캐시 · 조건부 서식 통계
    let multi = [], showF = false, afo = null, arrows = [], pbCache = null;
    let showFBtn = null;   // 뷰어 도구 줄 '수식 보기' 단추
    const cfCache = { ver: -1, m: new Map() };
    const allSel = () => [...multi, sel];
    function setSel(ar, ac, er, ec, mode = "cells", keep) {
      tabCol = null; if (!keep) multi = []; afo = null;
      const s = { ar, ac, er, ec, mode };
      let g;
      if (mode === "cols") g = { r1: 0, r2: MAXR - 1, c1: Math.min(ac, ec), c2: Math.max(ac, ec) };
      else if (mode === "rows") g = { c1: 0, c2: MAXC - 1, r1: Math.min(ar, er), r2: Math.max(ar, er) };
      else if (mode === "all") g = { r1: 0, c1: 0, r2: MAXR - 1, c2: MAXC - 1 };
      else g = expand({ r1: Math.min(ar, er), r2: Math.max(ar, er), c1: Math.min(ac, ec), c2: Math.max(ac, ec) });
      Object.assign(s, g); sel = s; selObj = null;
      if (s.r2 < MAXR - 1 && s.r2 + 20 > nR || s.c2 < MAXC - 1 && s.c2 + 4 > nC) layout();
      renderSel(); renderObjs();
    }
    const single = () => { const m = mergeAt(cur, sel.ar, sel.ac); return m ? sel.r1 === m.r1 && sel.r2 === m.r2 && sel.c1 === m.c1 && sel.c2 === m.c2 : sel.r1 === sel.r2 && sel.c1 === sel.c2; };
    // 실제로 다룰 범위(행·열 전체는 쓰는 곳까지만)
    function workRange(g = sel) {
      const e = calc.ext(cur);
      return { r1: g.r1, c1: g.c1, r2: g.r2 >= MAXR - 1 ? Math.max(g.r1, Math.max(e.mr, nR - 1)) : g.r2, c2: g.c2 >= MAXC - 1 ? Math.max(g.c1, Math.max(e.mc, nC - 1)) : g.c2 };
    }

    // =====================================================================
    // 그리기
    // =====================================================================
    const esc = (s) => String(s).replace(/&/g, "&amp;").replace(/</g, "&lt;").replace(/>/g, "&gt;").replace(/"/g, "&quot;");
    const THEME = ["FFFFFF", "000000", "E7E6E6", "44546A", "4472C4", "ED7D31", "A5A5A5", "FFC000", "5B9BD5", "70AD47", "0563C1", "954F72"];
    const INDEXED = ["000000", "FFFFFF", "FF0000", "00FF00", "0000FF", "FFFF00", "FF00FF", "00FFFF", "000000", "FFFFFF", "FF0000", "00FF00", "0000FF", "FFFF00", "FF00FF", "00FFFF", "800000", "008000", "000080", "808000", "800080", "008080", "C0C0C0", "808080", "9999FF", "993366", "FFFFCC", "CCFFFF", "660066", "FF8080", "0066CC", "CCCCFF", "000080", "FF00FF", "FFFF00", "00FFFF", "800080", "800000", "008080", "0000FF", "00CCFF", "CCFFFF", "CCFFCC", "FFFF99", "99CCFF", "FF99CC", "CC99FF", "FFCC99", "3366FF", "33CCCC", "99CC00", "FFCC00", "FF9900", "FF6600", "666699", "969696", "003366", "339966", "003300", "333300", "993300", "993366", "333399", "333333"];
    function xlColor(c, fb) {
      if (!c) return fb;
      let hex = null;
      if (c.argb) hex = c.argb.length === 8 ? c.argb.slice(2) : c.argb;
      else if (c.theme != null) hex = THEME[c.theme] || null;
      else if (c.indexed != null) hex = c.indexed === 64 ? null : INDEXED[c.indexed] || null;
      if (!hex) return fb;
      let r = parseInt(hex.slice(0, 2), 16), g = parseInt(hex.slice(2, 4), 16), b = parseInt(hex.slice(4, 6), 16);
      const t = c.tint || 0;
      if (t) { const f = (v) => Math.round(t < 0 ? v * (1 + t) : v + (255 - v) * t); r = f(r); g = f(g); b = f(b); }
      return `rgb(${r},${g},${b})`;
    }
    const BORDER = { thin: "1px solid", hair: "1px dotted", dotted: "1px dotted", dashed: "1px dashed", dashDot: "1px dashed", dashDotDot: "1px dashed", medium: "2px solid", mediumDashed: "2px dashed", mediumDashDot: "2px dashed", mediumDashDotDot: "2px dashed", slantDashDot: "2px dashed", thick: "3px solid", double: "3px double" };
    const FONTS = `"Malgun Gothic","맑은 고딕","Apple SD Gothic Neo","Noto Sans KR","Noto Sans CJK KR",sans-serif`;
    const styleCache = new WeakMap();
    function cssOf(s) {
      if (!s) return null;
      let o = styleCache.get(s); if (o) return o;
      o = { bg: "", font: "", h: null, v: null, wrap: false, indent: 0, bd: {} };
      const f = s.font;
      if (f) {
        if (f.bold) o.font += "font-weight:bold;";
        if (f.italic) o.font += "font-style:italic;";
        const d = [f.underline && "underline", f.strike && "line-through"].filter(Boolean).join(" "); if (d) o.font += "text-decoration:" + d + ";" + (/double/i.test(f.underline) ? "text-decoration-style:double;" : "");
        if (f.vertAlign === "superscript" || f.vertAlign === "subscript") o.va = f.vertAlign;
        if (f.size) o.font += "font-size:" + Math.round(f.size * 4 / 3 * 10) / 10 + "px;";
        const col = xlColor(f.color, null); if (col) o.font += "color:" + col + ";";
        if (f.name) o.font += `font-family:"${f.name.replace(/"/g, "")}",${FONTS};`;
      }
      const fl = s.fill;
      if (fl && fl.type === "pattern" && fl.pattern && fl.pattern !== "none" && fl.pattern !== "solid" && fl.fgColor) o.bg += "background:" + patternCss(fl) + ";";
      else if (fl && fl.type === "pattern" && fl.pattern && fl.pattern !== "none") { const col = xlColor(fl.fgColor, null) || xlColor(fl.bgColor, null); if (col) o.bg += "background:" + col + ";"; }
      else if (fl && fl.type === "gradient" && fl.stops && fl.stops[0]) { const col = xlColor(fl.stops[0].color, null); if (col) o.bg += "background:" + col + ";"; }
      const a = s.alignment;
      if (a) {
        if (a.horizontal && a.horizontal !== "general") o.h = { centerContinuous: "center", distributed: "center", justify: "left", fill: "left" }[a.horizontal] || a.horizontal;
        if (a.vertical) o.v = { middle: "center", distributed: "center", justify: "center" }[a.vertical] || a.vertical;
        if (a.wrapText) o.wrap = true;
        if (a.indent) o.indent = a.indent * 9;
        if (a.textRotation) o.rot = a.textRotation === 255 ? "v" : a.textRotation > 90 ? 90 - a.textRotation : a.textRotation;
        if (a.shrinkToFit && !a.wrapText) o.shrink = true;
      }
      const b = s.border;
      if (b) for (const side of ["top", "right", "bottom", "left"]) { const x = b[side]; if (x && x.style) o.bd[side] = (BORDER[x.style] || "1px solid") + " " + xlColor(x.color, "#000"); }
      if (b && b.diagonal && b.diagonal.style && (b.diagonal.up || b.diagonal.down)) o.diag = { up: !!b.diagonal.up, down: !!b.diagonal.down, col: xlColor(b.diagonal.color, "#000"), w: /thick/.test(b.diagonal.style) ? 3 : /medium/.test(b.diagonal.style) ? 2 : 1 };
      styleCache.set(s, o); return o;
    }
    // 실제 글자 폭 재기(셀에 맞춤) — 셀 글꼴 그대로 캔버스에 재고, 같은 글꼴·글자는 기억해 둔다
    const mCtx = document.createElement("canvas").getContext("2d"), mCache = new Map();
    function measureText(t, font, fs) {
      const fam = (/font-family:([^;]+);/.exec(font) || [0, FONTS])[1], wt = /font-weight:bold/.test(font) ? "bold " : "", it = /font-style:italic/.test(font) ? "italic " : "";
      const key = it + wt + fs + "|" + fam + "|" + t; let v = mCache.get(key); if (v != null) return v;
      mCtx.font = `${it}${wt}${fs}px ${fam}`; v = mCtx.measureText(t).width;
      if (mCache.size > 5000) mCache.clear(); mCache.set(key, v); return v;
    }
    const styleOf = (sh, r, c, cell) => (cell && cell.s) || (sh.colMeta.get(c) || {}).style || null;
    let raf = 0;
    const render = () => { if (!raf) raf = requestAnimationFrame(() => { raf = 0; draw(); if (showFBtn) showFBtn.classList.toggle("on", showF); }); };
    scroller.addEventListener("scroll", () => {
      colIn.style.transform = `translateX(${-scroller.scrollLeft}px)`; rowIn.style.transform = `translateY(${-scroller.scrollTop}px)`;
      if (scroller.scrollTop + scroller.clientHeight > Y[nR] - 300 && nR < MAXR) { nR = Math.min(MAXR, nR + 500); layout(); return; }
      if (scroller.scrollLeft + scroller.clientWidth > X[nC] - 300 && nC < MAXC) { nC = Math.min(MAXC, nC + 10); layout(); return; }
      draw();
    });
    // 틀 고정 창 내용
    function drawPanes(r0, r1, c0, c1) {
      const fz = FZ();
      paneTop.style.display = fz.r ? "" : "none"; paneLeft.style.display = fz.c ? "" : "none"; paneCorner.style.display = fz.r && fz.c ? "" : "none";
      if (!fz.r && !fz.c) return;
      const W = X[nC] + OX(), H = Y[nR] + OY(), fh = FH(), fw = FW();
      Object.assign(paneTop.style, { height: fh + "px", width: W + "px" });
      Object.assign(paneLeft.style, { width: fw + "px", height: H + "px", marginTop: -fh + "px" });
      Object.assign(paneCorner.style, { width: fw + "px", height: fh + "px" });
      const sp = SP(), oy = dY(), ox = dX();
      const fill = (pane, rr0, rr1, cc0, cc1) => {
        let keep = pane === paneTop ? paneCorner : null;
        const h = cellsHtml(rr0, rr1, cc0, cc1);
        // 위 창은 가로로 아래 창과 함께(OX 만큼 민 본문과 맞춤), 왼쪽 창은 세로로 함께
        const tx = pane === paneTop ? OX() : -ox, ty = pane === paneLeft ? OY() : -oy, tf = sp && (tx || ty) ? ` style="transform:translate(${tx}px,${ty}px)"` : "";
        const html = `<div class="xs-lines"${tf}>${h.lines}</div><div class="xs-bgs"${tf}>${h.bg}</div><div class="xs-txts"${tf}>${h.tx}</div><div class="xs-sel"${tf}>${selHtml}</div>`;
        if (keep) { [...pane.childNodes].forEach((n) => n !== keep && n !== ed && n.remove()); keep.insertAdjacentHTML("beforebegin", html); }
        else { [...pane.childNodes].forEach((n) => n !== ed && n.remove()); pane.insertAdjacentHTML("afterbegin", html); }
      };
      const tr0 = sp ? sp.tr : 0, tr1 = sp ? rowAt(oy + fh - 1) : fz.r - 1, lc0 = sp ? sp.lc : 0, lc1 = sp ? colAt(ox + fw - 1) : fz.c - 1;
      if (fz.r) fill(paneTop, tr0, tr1, c0, c1);
      if (fz.c) fill(paneLeft, r0, r1, lc0, lc1);
      if (fz.r && fz.c) fill(paneCorner, tr0, tr1, lc0, lc1);
    }
    // 칸 범위 → HTML (눈금 · 바탕 · 글자)
    function cellsHtml(r0, r1, c0, c1) {
      const sh = cur;
      let lines = "";
      if (sh.grid) {
        const x0 = X[c0], x1 = X[c1 + 1], y0 = Y[r0], y1 = Y[r1 + 1];
        for (let r = r0; r <= r1; r++) if (Y[r + 1] > Y[r]) lines += `<div class="hl" style="top:${Y[r + 1] - 1}px;left:${x0}px;width:${x1 - x0}px"></div>`;
        for (let c = c0; c <= c1; c++) if (X[c + 1] > X[c]) lines += `<div class="vl" style="left:${X[c + 1] - 1}px;top:${y0}px;height:${y1 - y0}px"></div>`;
      }
      const vm = sh.merges.filter((m) => m.r2 >= r0 && m.r1 <= r1 && m.c2 >= c0 && m.c1 <= c1);
      const covered = new Set();
      for (const m of vm) for (let r = Math.max(m.r1, r0); r <= Math.min(m.r2, r1); r++) for (let c = Math.max(m.c1, c0); c <= Math.min(m.c2, c1); c++) covered.add(K(r, c));
      let bg = "", tx = "";
      const flt = sh.filter && sh.filter.r >= r0 && sh.filter.r <= r1 ? sh.filter : null;
      let deco = null;
      if ((sh.cf && sh.cf.length) || (sh.tables && sh.tables.length)) { try { deco = buildDeco(sh, r0, r1, c0, c1); } catch (e) { Fx.L("조건부 서식 그리기 실패 " + (e && e.stack || e)); } }
      const textCell = (r, c, cell, x, y, w, hh, m) => {
        const s = styleOf(sh, r, c, cell), o0 = cssOf(s) || { bg: "", font: "", h: null, v: null, wrap: false, indent: 0, bd: {} };
        const dc = deco && deco.get(K(r, c));
        let o = o0;
        if (dc || (cell && cell.link)) {
          o = { ...o0 };
          if (dc && dc.fill) o.bg = "background:" + dc.fill + ";"; else if (dc && dc.tbg && !o0.bg) o.bg = "background:" + dc.tbg + ";";
          if (dc && dc.tfont) o.font = (/color:/.test(o0.font) ? dc.tfont.replace(/color:[^;]*;/, "") : dc.tfont) + o0.font;
          if (cell && cell.link && !/color:/.test(o.font)) o.font += "color:#0563C1;text-decoration:underline;";
          if (dc && dc.font) o.font += dc.font;
        }
        let bd = "";
        if (o.bd.top) bd += "border-top:" + o.bd.top + ";"; if (o.bd.left) bd += "border-left:" + o.bd.left + ";";
        if (m) { const tr = sh.cells.get(K(m.r1, m.c2)), bl = sh.cells.get(K(m.r2, m.c1)); const otr = cssOf(styleOf(sh, m.r1, m.c2, tr)), obl = cssOf(styleOf(sh, m.r2, m.c1, bl)); if (otr && otr.bd.right) bd += "border-right:" + otr.bd.right + ";"; else if (o.bd.right) bd += "border-right:" + o.bd.right + ";"; if (obl && obl.bd.bottom) bd += "border-bottom:" + obl.bd.bottom + ";"; else if (o.bd.bottom) bd += "border-bottom:" + o.bd.bottom + ";"; }
        else { if (o.bd.right) bd += "border-right:" + o.bd.right + ";"; if (o.bd.bottom) bd += "border-bottom:" + o.bd.bottom + ";"; }
        if (o.bg || bd || m) bg += `<div class="b" style="left:${x - 1}px;top:${y - 1}px;width:${w + 1}px;height:${hh + 1}px;${o.bg || (m ? "background:#fff;" : "")}${bd}"></div>`;
        if (dc && dc.bar) bg += `<div class="xs-bar" style="left:${x + 1}px;top:${y + 2}px;width:${Math.max(0, Math.round((w - 3) * dc.bar.p))}px;height:${Math.max(2, hh - 5)}px;background:linear-gradient(90deg,${dc.bar.color},${dc.bar.color.replace("rgb(", "rgba(").replace(")", ",.25)")})"></div>`;
        if (o.diag) bg += `<svg class="xs-diag" style="left:${x - 1}px;top:${y - 1}px" width="${w + 1}" height="${hh + 1}">${o.diag.down ? `<line x1="0" y1="0" x2="${w + 1}" y2="${hh + 1}" stroke="${o.diag.col}" stroke-width="${o.diag.w}"/>` : ""}${o.diag.up ? `<line x1="0" y1="${hh + 1}" x2="${w + 1}" y2="0" stroke="${o.diag.col}" stroke-width="${o.diag.w}"/>` : ""}</svg>`;
        if (cell && cell.note) tx += `<div class="xs-note" style="left:${x + w - 7}px;top:${y}px"></div>`;
        if (cell && !errOff && (cell.f != null || typeof cell.v === "string") && errKind(sh, r, c, cell)) tx += `<div class="xs-errtri" style="left:${x}px;top:${y}px"></div>`;
        if (!cell || (cell.v == null && cell.f == null)) return;
        const v = book.kind === "csv" && cell.f == null ? calc.plain(cell) : valueAt(sh, r, c);
        const fv = showF && cell.f != null && !(sh.protect && s && s.protection && s.protection.hidden);
        const t = fv ? "=" + cell.f : textAt(sh, r, c); if (t === "") return;
        let al = fv ? "left" : o.h || (typeof v === "number" ? "right" : typeof v === "boolean" || isErr(v) ? "center" : "left");
        if (dc && dc.icon) { tx += `<div class="xs-ic" style="left:${x + 1}px;top:${y}px;height:${hh - 1}px;color:${dc.icon.col}">${dc.icon.g}</div>`; if (al === "left") o = { ...o, indent: (o.indent || 0) + 14 }; }
        let tw = w;
        if (!o.wrap && al === "left" && !m && typeof v === "string") {
          // 오른쪽 빈칸으로 글자 넘치기
          for (let cc = c + 1; cc <= Math.min(c1 + 1, c + 30); cc++) { const n = sh.cells.get(K(r, cc)); if ((n && (n.v != null || n.f != null)) || covered.has(K(r, cc)) || mergeAt(sh, r, cc)) break; tw += colW(sh, cc); if (tw > 2000) break; }
        }
        if (flt && r === flt.r && c >= flt.c1 && c <= flt.c2) tw -= 18;
        const jc = al === "center" ? "center" : al === "right" ? "flex-end" : "flex-start";
        const ai = o.v === "top" ? "flex-start" : o.v === "center" ? "center" : "flex-end";
        const pad = o.indent ? (al === "right" ? `padding-right:${o.indent + 3}px;` : `padding-left:${o.indent + 3}px;`) : "";
        let sp = "";
        if (o.va) sp += o.va === "superscript" ? "font-size:75%;position:relative;top:-.4em;" : "font-size:75%;position:relative;top:.3em;";
        if (o.rot === "v") sp += "writing-mode:vertical-rl;text-orientation:upright;letter-spacing:-1px;";
        else if (o.rot) sp += `display:inline-block;transform:rotate(${-o.rot}deg);transform-origin:center;white-space:nowrap;`;
        if (o.shrink && !fv) { const fs = +(/font-size:([\d.]+)px/.exec(o.font) || [0, 14.67])[1], tw2 = measureText(t, o.font, fs), k = (w - 6 - (o.indent || 0)) / tw2; if (k < 1) { sp += `font-size:${Math.max(1, fs * k).toFixed(2)}px;`; tw = w; } }
        tx += `<div class="t${o.wrap ? " w" : ""}${cell.link ? " lnk" : ""}${o.rot ? " rot" : ""}" data-a="${addr(r, c)}" style="left:${x}px;top:${y}px;width:${tw - 1}px;height:${hh - 1}px;justify-content:${jc};align-items:${ai};${pad}${o.font}"><span${sp ? ` style="${sp}"` : ""}>${esc(t)}</span></div>`;
      };
      for (const m of vm) textCell(m.r1, m.c1, sh.cells.get(K(m.r1, m.c1)), X[m.c1], Y[m.r1], cX(m.c2 + 1) - X[m.c1], rY(m.r2 + 1) - Y[m.r1], m);
      const colStyled = []; for (let c = c0; c <= c1; c++) if ((sh.colMeta.get(c) || {}).style) colStyled.push(c);
      for (let r = r0; r <= r1; r++) {
        const y = Y[r], hh = Y[r + 1] - y; if (!hh) continue;
        for (let c = c0; c <= c1; c++) {
          const k = K(r, c); if (covered.has(k)) continue;
          const cell = sh.cells.get(k);
          if (!cell && !(colStyled.length && colStyled.includes(c)) && !(deco && deco.has(k))) continue;
          const w = X[c + 1] - X[c]; if (!w) continue;
          textCell(r, c, cell, X[c], y, w, hh, null);
        }
      }
      // 자동 필터 단추
      if (flt) for (let c = Math.max(c0, flt.c1); c <= Math.min(c1, flt.c2); c++) { if (!(X[c + 1] - X[c])) continue; const on = flt.crit && flt.crit.has(c); tx += `<div class="xs-fbtn${on ? " on" : ""}" data-fc="${c}" title="필터" style="left:${X[c + 1] - 18}px;top:${Y[flt.r + 1] - 18}px">${on ? "⏷" : "▾"}</div>`; }
      if (sh.sparks && sh.sparks.length) { try { tx += sparkHtml(sh, r0, r1, c0, c1); } catch (e) { Fx.L("스파크라인 그리기 실패 " + (e && e.stack || e)); } }
      return { lines, bg, tx };
    }
    let selHtml = "";
    function draw() {
      if (!cur) return;
      const sh = cur, st = scroller.scrollTop, sl = scroller.scrollLeft, vh = scroller.clientHeight || 600, vw = scroller.clientWidth || 800;
      const r0 = rowAt(st), r1 = rowAt(st + vh), c0 = colAt(sl), c1 = colAt(sl + vw);
      const h = cellsHtml(r0, r1, c0, c1);
      let extra = "";
      try { extra = pageBreakHtml() + arrowsHtml(); } catch (e) { Fx.L("쪽 나누기 그리기 실패 " + (e && e.stack || e)); }
      linesL.innerHTML = h.lines; bgL.innerHTML = h.bg; txtL.innerHTML = h.tx + extra;
      { const ox = OX(), oy = OY(), tf = ox || oy ? `translate(${ox}px,${oy}px)` : ""; for (const L of [linesL, bgL, txtL, refL, selL, objL]) if (L.style.transform !== tf) L.style.transform = tf; }
      drawSplitBars();
      renderSel(true);
      drawPanes(r0, r1, c0, c1);
      // 머리 (고정한 행·열은 제자리)
      const fz = FZ();
      // 그룹(윤곽): 묶음 바로 다음 행·열 머리에 +/− 단추
      const olv = (M, i) => (i < 0 ? 0 : (M.get(i) || {}).outline || 0);
      const ogb = (M, i, axis) => { if (!(olv(M, i - 1) > olv(M, i))) return ""; const hid = !!(M.get(i - 1) || {}).hidden; return `<span class="xs-ogb" data-ax="${axis}" data-i="${i - 1}" data-h="${hid ? 0 : 1}" title="${hid ? "그룹 펼치기" : "그룹 접기"}">${hid ? "+" : "−"}</span>`; };
      const hasO = (M) => { for (const m of M.values()) if (m.outline) return true; return false; };
      const oR = hasO(sh.rowMeta), oC = hasO(sh.colMeta);
      const hcol = (c, fixed) => { const w = X[c + 1] - X[c]; if (!w) return ""; const on = c >= sel.c1 && c <= sel.c2; return `<div class="hc${on ? (sel.mode === "cols" || sel.mode === "all" ? " full" : " on") : ""}${fixed ? " fz" : ""}${oC && olv(sh.colMeta, c) ? " og" : ""}" data-c="${c}" style="left:${X[c] + (fixed ? sl - dX() : OX())}px;width:${w}px">${colName(c)}${oC ? ogb(sh.colMeta, c, "c") : ""}</div>`; };
      const hrow = (r, fixed) => { const hh = Y[r + 1] - Y[r]; if (!hh) return ""; const on = r >= sel.r1 && r <= sel.r2; return `<div class="hr${on ? (sel.mode === "rows" || sel.mode === "all" ? " full" : " on") : ""}${fixed ? " fz" : ""}${oR && olv(sh.rowMeta, r) ? " og" : ""}" data-r="${r}" style="top:${Y[r] + (fixed ? st - dY() : OY())}px;height:${hh}px">${r + 1}${oR ? ogb(sh.rowMeta, r, "r") : ""}</div>`; };
      const spv = SP(), fc0 = spv ? spv.lc : 0, fc1 = spv ? colAt(dX() + FW() - 1) : fz.c - 1, fr0 = spv ? spv.tr : 0, fr1 = spv ? rowAt(dY() + FH() - 1) : fz.r - 1;
      let ch = ""; for (let c = spv ? c0 : Math.max(c0, fz.c); c <= c1; c++) ch += hcol(c, false); if (fz.c) for (let c = fc0; c <= fc1; c++) ch += hcol(c, true);
      colIn.innerHTML = ch;
      let rh = ""; for (let r = spv ? r0 : Math.max(r0, fz.r); r <= r1; r++) rh += hrow(r, false); if (fz.r) for (let r = fr0; r <= fr1; r++) rh += hrow(r, true);
      rowIn.innerHTML = rh;
      renderObjs();
    }
    // 고르기 테두리 · 채우기 손잡이 · 수식 줄
    function rectOf(g) {
      const r2 = Math.min(g.r2, nR - 1), c2 = Math.min(g.c2, nC - 1);
      return { x: X[g.c1], y: Y[g.r1], w: X[c2 + 1] - X[g.c1], h: Y[r2 + 1] - Y[g.r1] };
    }
    const cellRect = (r, c) => { const m = mergeAt(cur, r, c); return rectOf(m || { r1: r, c1: c, r2: r, c2: c }); };
    let copyMark = null, fillPrev = null;
    function renderSel(fromDraw) {
      const g = rectOf(sel), a = cellRect(sel.ar, sel.ac);
      let h = "";
      if (!single()) {
        const ix = a.x - g.x, iy = a.y - g.y;
        h += `<div class="xs-tint" style="left:${g.x}px;top:${g.y}px;width:${g.w}px;height:${g.h}px;clip-path:polygon(evenodd,0 0,100% 0,100% 100%,0 100%,0 0,${ix}px ${iy}px,${ix}px ${iy + a.h}px,${ix + a.w}px ${iy + a.h}px,${ix + a.w}px ${iy}px,${ix}px ${iy}px)"></div>`;
        h += `<div class="xs-range" style="left:${g.x - 1}px;top:${g.y - 1}px;width:${g.w + 1}px;height:${g.h + 1}px"></div>`;
      }
      h += `<div class="xs-active" style="left:${a.x - 2}px;top:${a.y - 2}px;width:${a.w + 3}px;height:${a.h + 3}px"></div>`;
      for (const mg of multi) { const q = rectOf(mg); h += `<div class="xs-tint xs-mr" style="left:${q.x}px;top:${q.y}px;width:${q.w}px;height:${q.h}px"></div>`; }
      if (!editing && !multi.length && !VO) h += `<div class="xs-fillh" title="끌어서 채우기" style="left:${g.x + g.w - 4}px;top:${g.y + g.h - 4}px"></div>`;
      const dvx = !editing && cur.dv && cur.dv.length ? dvAt(cur, sel.ar, sel.ac) : null;
      if (dvx && dvx.rule.type === "list" && !dvx.rule.showDropDown) h += `<div class="xs-dvbtn" title="목록에서 고르기 (Alt+↓)" style="left:${a.x + a.w + 1}px;top:${a.y + a.h - 18}px">▾</div>`;
      if (dvx && dvx.rule.showInputMessage && (dvx.rule.prompt || dvx.rule.promptTitle)) h += `<div class="xs-dvprompt" style="left:${a.x + 12}px;top:${a.y + a.h + 6}px">${dvx.rule.promptTitle ? "<b>" + esc(dvx.rule.promptTitle) + "</b><br>" : ""}${esc(dvx.rule.prompt || "")}</div>`;
      if (afo && !editing) { const q = rectOf(afo.dst); h += `<div class="xs-afo" title="자동 채우기 옵션" style="left:${q.x + q.w + 2}px;top:${q.y + q.h + 2}px">▤▾</div>`; }
      if (copyMark && copyMark.sheet === cur) { const q = rectOf(copyMark.g); h += `<div class="xs-copy" style="left:${q.x - 1}px;top:${q.y - 1}px;width:${q.w + 1}px;height:${q.h + 1}px"></div>`; }
      if (fillPrev) { const q = rectOf(fillPrev); h += `<div class="xs-fillprev" style="left:${q.x - 1}px;top:${q.y - 1}px;width:${q.w + 1}px;height:${q.h + 1}px"></div>`; }
      if (h !== selHtml || selL.innerHTML === "" && h) selL.innerHTML = h;   // 같으면 그대로(손잡이 등 DOM 유지)
      selHtml = h;
      const fz = FZ(); if (!fromDraw && (fz.r || fz.c)) for (const p of [paneTop, paneLeft, paneCorner]) { const q = [...p.children].find((n) => n.classList.contains("xs-sel")); if (q) q.innerHTML = h; }
      if (!fromDraw) {
        const inM = (i, a) => allSel().some((g) => i >= g[a + "1"] && i <= g[a + "2"]);
        colIn.querySelectorAll(".hc").forEach((d) => { const c = +d.dataset.c, on = inM(c, "c"); d.classList.toggle("on", on && !(sel.mode === "cols" || sel.mode === "all")); d.classList.toggle("full", on && (sel.mode === "cols" || sel.mode === "all")); });
        rowIn.querySelectorAll(".hr").forEach((d) => { const r = +d.dataset.r, on = inM(r, "r"); d.classList.toggle("on", on && !(sel.mode === "rows" || sel.mode === "all")); d.classList.toggle("full", on && (sel.mode === "rows" || sel.mode === "all")); });
      }
      if (!editing) {
        nameBox.value = single() ? addr(sel.ar, sel.ac) : rangeName(sel);
        if (document.activeElement !== fInput) { const c0 = cur.cells.get(K(sel.ar, sel.ac)), s0 = cur.protect && c0 && c0.f != null && styleOf(cur, sel.ar, sel.ac, c0); fInput.value = s0 && s0.protection && s0.protection.hidden ? "" : rawText(c0); }
        placeEd(); syncTools(); showSummary();
      }
    }
    function placeEd() {
      const a = cellRect(sel.ar, sel.ac), fz = FZ();
      // 고정 창 안 칸이면 편집 칸도 그 창으로
      const inR = fz.split ? spAct.top : sel.ar < fz.r, inC = fz.split ? spAct.left : sel.ac < fz.c;
      const host = inR && inC ? paneCorner : inR ? paneTop : inC ? paneLeft : space;
      if (ed.parentNode !== host) { const f = document.activeElement === ed; host.append(ed); if (f) ed.focus({ preventScroll: true }); }
      Object.assign(ed.style, { left: a.x - 1 - (inC && fz.split ? dX() : 0) + (host === space || host === paneTop ? OX() : 0) * (inC ? 0 : 1) + "px", top: a.y - 1 - (inR && fz.split ? dY() : 0) + (host === space || host === paneLeft ? OY() : 0) * (inR ? 0 : 1) + "px", minWidth: a.w + 1 + "px", width: a.w + 1 + "px", height: a.h + 1 + "px" });
    }
    // 수식 편집 중 참조 범위를 색으로
    const REFCOL = ["#1a73e8", "#d93025", "#7e57c2", "#188038", "#e37400", "#c2185b", "#00838f"];
    function renderRefs() {
      let h = "";
      if (editing && editing.text.startsWith("=")) {
        let i = 0;
        for (const t of C.scanRefs(editing.text.slice(1))) {
          if (t.kind === "name") continue;
          if (t.sheet != null && t.sheet.toLowerCase() !== cur.name.toLowerCase()) { i++; continue; }
          const q = rectOf({ r1: t.r1, c1: t.c1, r2: Math.min(t.r2, nR - 1), c2: Math.min(t.c2, nC - 1) }), col = REFCOL[i++ % REFCOL.length];
          h += `<div class="xs-ref" style="left:${q.x - 1}px;top:${q.y - 1}px;width:${q.w + 1}px;height:${q.h + 1}px;border-color:${col};background:${col}14"></div>`;
        }
      }
      refL.innerHTML = h;
    }
    // ---- 그림 · 도형 · 차트 그리기 ----
    // obj: { kind: image|shape|text|line|group|chart, col, colOff, row, rowOff, w, h, rot, flipH, flipV, … }
    function objBox(o) {
      const x = cX(o.col) + o.colOff, y = rY(o.row) + o.rowOff;
      return { x, y, w: Math.max(o.kind === "line" ? 0 : 4, o.w || 0), h: Math.max(o.kind === "line" ? 0 : 4, o.h || 0) };
    }
    const D = () => window.FxSheetDraw;
    let dataVer = 0;
    // 차트 계열을 지금 칸 값으로
    function refVals(ref) {
      const t = C.parseRef(String(ref || "").replace(/^\(|\)$/g, "")); if (!t) return null;
      const sh = t.sheet ? calc.sheet(t.sheet) : cur; if (!sh) return null;
      const out = [];
      for (let r = t.r1; r <= Math.min(t.r2, t.r1 + 5000); r++) { const row = []; for (let c = t.c1; c <= Math.min(t.c2, t.c1 + 200); c++) { const v = calc.value(sh, r, c); row.push(isErr(v) ? null : v); } out.push(row); }
      return out;
    }
    const refTexts = (ref) => { const t = C.parseRef(String(ref || "")); if (!t) return null; const sh = t.sheet ? calc.sheet(t.sheet) : cur; if (!sh) return null; const o = []; for (let r = t.r1; r <= Math.min(t.r2, t.r1 + 5000); r++) for (let c = t.c1; c <= Math.min(t.c2, t.c1 + 200); c++) o.push(textAt(sh, r, c)); return o; };
    function liveSpec(o) {
      if (!o.spec) return null;
      if (o.ver === dataVer && o.live) return o.live;
      const sp = { ...o.spec, series: (o.spec.series || []).map((s) => {
        const n = { ...s };
        if (s.valRef) { const v = refVals(s.valRef); if (v) n.values = v.flat().map((x) => (typeof x === "number" ? x : x == null ? null : Number(x) || 0)); }
        if (s.catRef) { const v = refTexts(s.catRef); if (v) n.categories = o.spec.type === "scatter" ? (refVals(s.catRef) || []).flat() : v; }
        if (s.xRef) { const v = refVals(s.xRef); if (v) n.categories = v.flat(); }
        if (s.nameRef) { const v = refTexts(s.nameRef); if (v && v.length) n.name = v.join(" "); }
        return n;
      }) };
      o.ver = dataVer; o.live = sp; return sp;
    }
    function renderObjs() {
      if (!cur) return;
      const have = new Map([...objL.children].filter((n) => n._o).map((n) => [n._o, n]));
      cur.objs.forEach((o, z) => {
        let n = have.get(o); have.delete(o);
        if (!n) { n = el("div", "xs-obj k-" + o.kind); n._o = o; n.append(el("div", "xs-objc" + (o.kind === "chart" ? " fx-noinv" : ""))); objL.append(n); }   // 차트는 종이를 어둡게 해도 원래 색
        n.style.zIndex = selObj === o ? 9000 : z + 1;   // 고른 개체는 손잡이가 가리지 않게 맨 위
        const b = objBox(o), c = n.firstChild;
        Object.assign(n.style, { left: b.x + "px", top: b.y + "px", width: b.w + "px", height: b.h + "px", transform: o.rot ? `rotate(${o.rot}deg)` : "" });
        c.style.transform = o.flipH || o.flipV ? `scale(${o.flipH ? -1 : 1},${o.flipV ? -1 : 1})` : "";
        let sig;
        if (o.kind === "image") sig = "img";
        else if (o.kind === "chart") { const sp = liveSpec(o); sig = "ch" + b.w + "x" + b.h + JSON.stringify(sp); }
        else sig = JSON.stringify([o.kind, o.prst, o.fill, o.fillA, o.line, o.lw, o.dash, o.text, o.tcolor, o.tsize, o.talign, o.tanchor, o.tbold, o.head, o.tail, b.w, b.h, o.kind === "group" ? o.items.length : 0]);
        if (n._sig !== sig) {
          n._sig = sig;
          if (o.kind === "image") {
            if (!o.url) { o.url = URL.createObjectURL(new Blob([o.bytes], { type: "image/" + (o.ext === "jpg" ? "jpeg" : o.ext) })); imgUrls.push(o.url); }
            c.innerHTML = ""; const img = el("img"); img.draggable = false; img.src = o.url; c.append(img);
          } else if (o.kind === "chart") {
            const sp = liveSpec(o);
            c.innerHTML = "";
            if (sp && window.FxChart) { try { FxChart.render(c, sp, { width: Math.round(b.w), height: Math.round(b.h) }); } catch (e) { c.textContent = "차트를 그리지 못했습니다"; } }
            else c.append(el("div", "xs-chartx", "차트(미리보기 없음)"));
          } else {
            c.innerHTML = D().svgOf(o, b.w, b.h);
          }
          const old = n.querySelector(".xd-txt"); if (old) old.remove();
          if (o.text && o.kind !== "line" && o.kind !== "image" && o.kind !== "chart") n.insertAdjacentHTML("beforeend", D().textHtml(o));
        }
        const on = selObj === o;
        n.classList.toggle("on", on);
        let hs = n.querySelector(".xs-handles");
        if (on && !hs) {
          hs = el("div", "xs-handles");
          const dirs = o.kind === "line" ? ["nw", "se"] : ["nw", "n", "ne", "e", "se", "s", "sw", "w"];
          for (const d of dirs) { const h = el("div", "xs-h h-" + d); h.dataset.h = d; hs.append(h); }
          if (o.kind !== "image" && o.kind !== "chart" && o.kind !== "line") { const r = el("div", "xs-h h-rot"); r.dataset.h = "rot"; r.title = "끌어서 회전 (Shift: 15°씩)"; hs.append(r); }
          n.append(hs);
        } else if (!on && hs) hs.remove();
        if (on && o.kind === "line" && hs) { const [a, z2] = hs.children; const fx = o.flipH, fy = o.flipV; a.className = "xs-h h-" + (fx === fy ? "nw" : "ne"); z2.className = "xs-h h-" + (fx === fy ? "se" : "sw"); a.dataset.h = fx === fy ? "nw" : "ne"; z2.dataset.h = fx === fy ? "se" : "sw"; }
      });
      for (const n of have.values()) n.remove();
    }
    function showSummary() {
      if (single() && !multi.length) { summary.textContent = ""; return; }
      let n = 0, cnt = 0, sum = 0, work = 0, mn = Infinity, mx = -Infinity;
      const e = calc.ext(cur), seen = new Set();
      outer: for (const sg of allSel()) {
        const g = workRange(sg);
        for (let r = g.r1; r <= Math.min(g.r2, e.mr); r++) for (let c = g.c1; c <= Math.min(g.c2, e.mc); c++) {
          if (++work > 300000) break outer;
          const k = K(r, c); if (multi.length) { if (seen.has(k)) continue; seen.add(k); }
          const cell = cur.cells.get(k); if (!cell || (cell.v == null && cell.f == null)) continue;
          if (rowH(cur, r) === 0) continue;   // 숨긴(필터된) 행은 엑셀처럼 빼고
          cnt++; const v = book.kind === "csv" && cell.f == null ? calc.plain(cell) : calc.value(cur, r, c);
          if (typeof v === "number") { n++; sum += v; if (v < mn) mn = v; if (v > mx) mx = v; }
        }
      }
      const f = (v) => (Math.abs(v) >= 1e15 ? v.toExponential(4) : Number(v.toPrecision(12)).toLocaleString("ko-KR", { maximumFractionDigits: 10 }));
      summary.textContent = cnt ? (n ? `평균: ${f(sum / n)}   개수: ${cnt}   숫자 셀 수: ${n}   최소값: ${f(mn)}   최대값: ${f(mx)}   합계: ${f(sum)}` : `개수: ${cnt}`) : "";
    }
    function ensureVisible(r, c) {
      const a = cellRect(r, c), st = scroller.scrollTop, sl = scroller.scrollLeft, vh = scroller.clientHeight, vw = scroller.clientWidth, fz = FZ();
      const fh = FH(), fw = FW(), sp = SP();
      if (sp) {
        const oy = OY(), ox = OX();
        if (fz.r && spAct.top) { if (a.y < Y[sp.tr]) sp.tr = r; else if (a.y + a.h > Y[sp.tr] + fh) { let t = sp.tr; while (t < r && a.y + a.h > Y[t] + fh) t++; sp.tr = t; } render(); }
        else { if (a.y + oy < st + fh) scroller.scrollTop = a.y + oy - fh; else if (a.y + a.h + oy > st + vh) scroller.scrollTop = a.y + a.h + oy - vh + 2; }
        if (fz.c && spAct.left) { if (a.x < X[sp.lc]) sp.lc = c; else if (a.x + a.w > X[sp.lc] + fw) { let t = sp.lc; while (t < c && a.x + a.w > X[t] + fw) t++; sp.lc = t; } render(); }
        else { if (a.x + ox < sl + fw) scroller.scrollLeft = a.x + ox - fw; else if (a.x + a.w + ox > sl + vw) scroller.scrollLeft = a.x + a.w + ox - vw + 2; }
        return;
      }
      if (false) {
        // 나눈 창: 고른 창 안에서 보이게(아래 창에서 위 창 행으로 가면 위 창으로)
        if (fz.r && (spAct.top || r < fz.r)) { spAct.top = true; if (a.y < Y[sp.tr]) sp.tr = r; else if (a.y + a.h > Y[sp.tr] + fh) { let t = sp.tr; while (t < r && a.y + a.h > Y[t] + fh) t++; sp.tr = t; } render(); }
        else if (r >= fz.r) { if (a.y < st + fh) scroller.scrollTop = a.y - fh; else if (a.y + a.h > st + vh) scroller.scrollTop = Math.min(a.y - fh, a.y + a.h - vh + 2); }
        if (fz.c && (spAct.left || c < fz.c)) { spAct.left = true; if (a.x < X[sp.lc]) sp.lc = c; else if (a.x + a.w > X[sp.lc] + fw) { let t = sp.lc; while (t < c && a.x + a.w > X[t] + fw) t++; sp.lc = t; } render(); }
        else if (c >= fz.c) { if (a.x < sl + fw) scroller.scrollLeft = a.x - fw; else if (a.x + a.w > sl + vw) scroller.scrollLeft = Math.min(a.x - fw, a.x + a.w - vw + 2); }
        return;
      }
      if (r >= fz.r) { if (a.y < st + fh) scroller.scrollTop = a.y - fh; else if (a.y + a.h > st + vh) scroller.scrollTop = Math.min(a.y - fh, a.y + a.h - vh + 2); }
      if (c >= fz.c) { if (a.x < sl + fw) scroller.scrollLeft = a.x - fw; else if (a.x + a.w > sl + vw) scroller.scrollLeft = Math.min(a.x - fw, a.x + a.w - vw + 2); }
    }

    // =====================================================================
    // 편집
    // =====================================================================
    // editing: { r, c, mode: 'enter'|'edit', text, src: ed|fInput, pref: {s,e}|null }
    let editing = null;
    const focusGrid = () => { if (document.activeElement !== ed) ed.focus({ preventScroll: true }); };
    function startEdit(mode, text, src = ed) {
      if (editing) return;
      if (VO) { ed.value = ""; return; }
      if (cur.protect && isLocked(cur, sel.ar, sel.ac)) { ed.value = ""; if (src === fInput) { fInput.blur(); fInput.value = rawText(cur.cells.get(K(sel.ar, sel.ac))); } guard({ r1: sel.ar, c1: sel.ac, r2: sel.ar, c2: sel.ac }); return; }
      const cell = cur.cells.get(K(sel.ar, sel.ac));
      editing = { r: sel.ar, c: sel.ac, mode, src, pref: null, text: "" };
      const s = cssOf(styleOf(cur, sel.ar, sel.ac, cell));
      ed.style.cssText += ";" + (s ? s.font + (s.bg || "") : "");
      ensureVisible(sel.ar, sel.ac); placeEd();
      ed.classList.remove("idle"); ed.classList.toggle("wrap", !!(s && s.wrap));
      if (text != null) { if (src === ed) ed.value = text; else fInput.value = text; }
      const v = src.value; editing.text = v; if (src === ed) fInput.value = v; else ed.value = v;
      if (src === ed) { focusGrid(); const n = ed.value.length; ed.setSelectionRange(n, n); }
      grow(); renderSel(); renderRefs();
    }
    function grow() {
      if (!editing) return;
      const a = cellRect(editing.r, editing.c);
      ed.style.width = "0px"; ed.style.height = "0px";
      const maxW = Math.max(a.w + 1, scroller.scrollLeft + scroller.clientWidth - a.x - 4);
      const w = Math.min(maxW, Math.max(a.w + 1, ed.scrollWidth + 8));
      ed.style.width = w + "px";
      ed.style.height = Math.max(a.h + 1, ed.scrollHeight + 2) + "px";
    }
    function resetEd() {
      acHide(); ed.value = ""; ed.className = "xs-ed idle"; ed.style.cssText = ""; placeEd(); editing = null; refL.innerHTML = "";
    }
    function cancelEdit() { if (!editing) return; resetEd(); renderSel(); focusGrid(); }
    function commitEdit() {
      if (!editing) return false;
      if (VO) { resetEd(); return false; }
      const { r, c } = editing, text = (editing.src === ed ? ed.value : fInput.value);
      resetEd();
      const k = K(r, c), old = cur.cells.get(k);
      if (text !== rawText(old)) {
        let t = text;
        if (t.startsWith("=")) t = autoClose(t);
        const cell = parseInput(t, old);
        const bad = cell && cur.dv && cur.dv.length ? dvViolation(cur, r, c, cell) : null;
        if (bad && bad.rule.showErrorMessage) {
          const st = bad.rule.errorStyle || "stop", msg = bad.rule.error || "이 값은 이 셀에 정의된 데이터 유효성 검사 제한과 일치하지 않습니다.";
          if (st === "stop") { msgBox(msg, bad.rule.errorTitle || "입력 오류"); Fx.status("유효성 검사: 값을 넣지 않았습니다"); return true; }
          Fx.status((st === "warning" ? "경고: " : "정보: ") + msg);
        }
        begin("입력"); putCell(cur, k, cell); end();
        const v = cell && cell.f != null ? calc.value(cur, r, c) : null;
        if (isErr(v) && (v.error === "#NAME?" || v.error === "#ERROR!")) Fx.status(v.error === "#NAME?" ? "모르는 함수나 이름이 있습니다(#NAME?)" : "수식을 읽지 못했습니다 — 괄호·따옴표를 확인하세요");
      }
      return true;
    }
    // 닫히지 않은 괄호 자동으로 닫기 (엑셀처럼)
    function autoClose(t) { let d = 0, q = false; for (const ch of t) { if (ch === '"') q = !q; else if (!q) { if (ch === "(") d++; else if (ch === ")") d--; } } return d > 0 && !q ? t + ")".repeat(d) : t; }
    // 수식 입력 중 다른 칸을 누르면 참조 넣기
    function pointable() {
      if (!editing) return false;
      const src = editing.src, t = src.value;
      if (!t.startsWith("=")) return false;
      const p = src.selectionStart;
      if (editing.pref && p === editing.pref.e) return true;
      const before = t.slice(0, p).replace(/\s+$/, "");
      return /[=(,+\-*/&^<>:;%]$/.test(before);
    }
    function insertRef(g, extendOnly) {
      const src = editing.src, t = src.value;
      let s = src.selectionStart, e = src.selectionEnd;
      if (editing.pref && (extendOnly || s === editing.pref.e)) { s = editing.pref.s; e = editing.pref.e; }
      const txt = (cur.uid !== editing.sheetUid && editing.sheetUid != null ? C.quoteSheet(cur.name) + "!" : "") + rangeName(g);
      src.value = t.slice(0, s) + txt + t.slice(e);
      editing.pref = { s, e: s + txt.length };
      src.setSelectionRange(editing.pref.e, editing.pref.e);
      onEditInput();
    }
    function onEditInput() {
      if (!editing) return;
      const v = editing.src.value; editing.text = v;
      if (editing.src === ed) fInput.value = v; else ed.value = v;
      grow(); renderRefs(); acUpdate();
    }

    // =====================================================================
    // 이동
    // =====================================================================
    function step(r, c, dr, dc) {
      const m = mergeAt(cur, r, c);
      if (m) { if (dr > 0) r = m.r2; if (dr < 0) r = m.r1; if (dc > 0) c = m.c2; if (dc < 0) c = m.c1; }
      r = Math.max(0, Math.min(MAXR - 1, r + dr)); c = Math.max(0, Math.min(MAXC - 1, c + dc));
      // 숨긴 행·열 건너뛰기
      let n = 0; while (dr && rowH(cur, r) === 0 && n++ < 1000 && r + dr >= 0) r += dr;
      n = 0; while (dc && colW(cur, c) === 0 && n++ < 1000 && c + dc >= 0) c += dc;
      return [r, c];
    }
    const filled = (r, c) => { const x = cur.cells.get(K(r, c)); return !!(x && (x.v != null || x.f != null)); };
    function jump(r, c, dr, dc) {
      const e = calc.ext(cur), lim = dr ? (dr > 0 ? Math.max(e.mr, r) + 1 : -1) : dc > 0 ? Math.max(e.mc, c) + 1 : -1;
      const at = (i) => (dr ? [i, c] : [r, i]);
      let i = dr ? r : c; const d = dr || dc;
      const nx = i + d;
      if (nx < 0) return [r, c];
      if (filled(...at(i)) && filled(...at(nx))) { while (i + d !== lim && i + d >= 0 && filled(...at(i + d))) i += d; return at(i); }
      i = nx; while (i !== lim && i >= 0 && !filled(...at(i))) i += d;
      if (i < 0) i = 0; if (i === lim && d > 0) i = dr ? (e.mr >= r ? e.mr : r) : (e.mc >= c ? e.mc : c);
      if (dr && i >= lim) i = Math.min(MAXR - 1, Math.max(r, lim - 1));
      return at(i);
    }
    function move(dr, dc, shift, ctrl) {
      if (shift) {
        let [r, c] = ctrl ? jump(sel.er, sel.ec, dr, dc) : step(sel.er, sel.ec, dr, dc);
        if (sel.mode === "cols") r = sel.er; if (sel.mode === "rows") c = sel.ec;
        setSel(sel.ar, sel.ac, r, c, sel.mode === "all" ? "cells" : sel.mode); ensureVisible(r, c); return;
      }
      let [r, c] = ctrl ? jump(sel.ar, sel.ac, dr, dc) : step(sel.ar, sel.ac, dr, dc);
      const m = mergeAt(cur, r, c); if (m) { r = m.r1; c = m.c1; }
      setSel(r, c, r, c); ensureVisible(r, c);
    }
    // Enter·Tab: 범위 안에서 돌기
    // Tab 으로 옆으로 가다 Enter 치면 처음 열의 다음 행으로(엑셀처럼)
    var tabCol = null;
    function advance(dr, dc) {
      if (single()) {
        if (dc) { const c0 = tabCol == null ? sel.ac : tabCol; move(dr, dc); tabCol = c0; return; }
        if (dr > 0 && tabCol != null && tabCol < sel.ac) { const r = sel.ar + 1, c = tabCol; tabCol = null; setSel(r, c, r, c); ensureVisible(r, c); return; }
        tabCol = null; return move(dr, dc);
      }
      const g = workRange(); let r = sel.ar, c = sel.ac;
      if (dc) { c += dc; if (c > g.c2) { c = g.c1; r++; } if (c < g.c1) { c = g.c2; r--; } if (r > g.r2) r = g.r1; if (r < g.r1) r = g.r2; }
      else { r += dr; if (r > g.r2) { r = g.r1; c++; } if (r < g.r1) { r = g.r2; c--; } if (c > g.c2) c = g.c1; if (c < g.c1) c = g.c2; }
      const keep = { ...sel }; sel = { ...keep, ar: r, ac: c }; renderSel(); ensureVisible(r, c);
    }

    // =====================================================================
    // 편집 동작 (범위)
    // =====================================================================
    function forRange(g, fn) { for (let r = g.r1; r <= g.r2; r++) for (let c = g.c1; c <= g.c2; c++) fn(r, c, K(r, c)); }
    function forCells(g, fn) {
      // 넓은 범위면 있는 칸만
      const area = (g.r2 - g.r1 + 1) * (g.c2 - g.c1 + 1);
      if (area > cur.cells.size * 2) { for (const k of [...cur.cells.keys()]) { const r = KR(k), c = KC(k); if (r >= g.r1 && r <= g.r2 && c >= g.c1 && c <= g.c2) fn(r, c, k); } }
      else forRange(g, fn);
    }
    function clearRange(what = "content") {
      if (guard()) return;
      begin(what === "all" ? "모두 지우기" : what === "format" ? "서식 지우기" : "내용 지우기");
      for (const sg of allSel()) forCells(workRange(sg), (r, c, k) => {
        const o = cur.cells.get(k); if (!o) return;
        if (what === "content") { if (o.v == null && o.f == null) return; const n = { v: null }; if (o.s) n.s = o.s; if (o.note) n.note = o.note; if (o.link) n.link = o.link; putCell(cur, k, n); }
        else if (what === "format") { if (!o.s) return; const n = { ...o }; delete n.s; putCell(cur, k, n); }
        else putCell(cur, k, null);
      });
      end();
    }
    // 서식 바꾸기: fn(옛 style) → 새 style
    function restyle(label, fn) {
      if (!rich && !/표시 형식/.test(label)) return;
      if (editing) commitEdit();
      if (cur.protect && !cur.protect.formatCells && guard()) return;
      begin(label);
      for (const sg of allSel()) { const g = workRange(sg);
      if (sg.mode === "cols" || sg.mode === "all") { snap(cur, "colMeta"); for (let c = g.c1; c <= Math.min(g.c2, nC); c++) { const m = { ...(cur.colMeta.get(c) || {}) }; const ns = fn(m.style || {}); if (ns && Object.keys(ns).length) m.style = ns; else delete m.style; cur.colMeta.set(c, m); } }
      forRange(g, (r, c, k) => {
        const o = cur.cells.get(k);
        if (!o && (sg.mode !== "cells") && !(cur.colMeta.get(c) || {}).style) return;
        const base = (o && o.s) || (cur.colMeta.get(c) || {}).style || {};
        const ns = fn(base);
        const n = o ? { ...o } : { v: null };
        if (ns && Object.keys(ns).length) n.s = ns; else delete n.s;
        putCell(cur, k, n);
      });
      }
      end();
    }
    const flip = (key) => { const a = cur.cells.get(K(sel.ar, sel.ac)), f = (a && a.s && a.s.font) || {}; const on = !f[key]; restyle({ bold: "굵게", italic: "기울임", underline: "밑줄", strike: "취소선" }[key], (s) => ({ ...s, font: { ...(s.font || {}), [key]: on ? (key === "underline" ? true : true) : false } })); };
    const setFont = (patch, label) => restyle(label, (s) => ({ ...s, font: { ...(s.font || {}), ...patch } }));
    const setAlign = (patch, label) => restyle(label, (s) => ({ ...s, alignment: { ...(s.alignment || {}), ...patch } }));
    const setFill = (hex) => restyle("채우기 색", (s) => { const n = { ...s }; if (hex) n.fill = { type: "pattern", pattern: "solid", fgColor: { argb: "FF" + hex } }; else delete n.fill; return n; });
    const setNumFmt = (f) => restyle("표시 형식", (s) => ({ ...s, numFmt: f }));
    function borders(kind) {
      if (!rich) return;
      if (editing) commitEdit();
      if (guard()) return;
      const thin = (st) => ({ style: st || "thin", color: { argb: "FF000000" } });
      begin("테두리");
      for (const sg of allSel()) { const g = workRange(sg); forRange(g, (r, c, k) => {
        const o = cur.cells.get(k), s = (o && o.s) || {};
        let b = { ...(s.border || {}) };
        if (kind === "none") b = {};
        else if (kind === "all") b = { top: thin(), left: thin(), bottom: thin(), right: thin() };
        else if (kind === "outer" || kind === "thick") { const st = kind === "thick" ? "medium" : "thin"; if (r === g.r1) b.top = thin(st); if (r === g.r2) b.bottom = thin(st); if (c === g.c1) b.left = thin(st); if (c === g.c2) b.right = thin(st); }
        else if (kind === "bottom") { if (r === g.r2) b.bottom = thin(); }
        const n = o ? { ...o } : { v: null };
        const ns = { ...s }; if (Object.keys(b).length) ns.border = b; else delete ns.border;
        if (Object.keys(ns).length) n.s = ns; else delete n.s;
        putCell(cur, k, n);
      }); }
      end();
    }
    function mergeToggle() {
      if (editing) commitEdit();
      if (multi.length) { msgBox("이 명령은 여러 범위 선택에 사용할 수 없습니다."); return; }
      if (guard()) return;
      const g = workRange();
      const hit = cur.merges.filter((m) => m.r1 >= g.r1 && m.r2 <= g.r2 && m.c1 >= g.c1 && m.c2 <= g.c2);
      if (hit.length) { begin("병합 해제"); snap(cur, "merges"); cur.merges = cur.merges.filter((m) => !hit.includes(m)); end(); setSel(sel.ar, sel.ac, sel.er, sel.ec, sel.mode); return; }
      if (g.r1 === g.r2 && g.c1 === g.c2) return Fx.status("두 칸 이상을 고르세요");
      if ((g.r2 - g.r1 + 1) * (g.c2 - g.c1 + 1) > 100000) return Fx.status("범위가 너무 큽니다");
      let lost = 0; forRange(g, (r, c, k) => { if ((r !== g.r1 || c !== g.c1) && filled(r, c)) lost++; });
      begin("병합"); snap(cur, "merges cells");
      cur.merges = cur.merges.filter((m) => m.r2 < g.r1 || m.r1 > g.r2 || m.c2 < g.c1 || m.c1 > g.c2);
      cur.merges.push({ ...g });
      forRange(g, (r, c, k) => { if (r === g.r1 && c === g.c1) return; const o = cur.cells.get(k); if (o && (o.v != null || o.f != null)) putCell(cur, k, o.s ? { v: null, s: o.s } : null); });
      end();
      setSel(g.r1, g.c1, g.r2, g.c2);
      if (lost) Fx.status(`병합하면서 왼쪽 위 칸 말고 ${lost}칸의 값을 지웠습니다(Ctrl+Z 로 되돌리기)`);
    }

    // ---- 행·열 끼우기 / 지우기 ----
    function shiftMap(m, at, n) {
      const out = new Map();
      for (const [i, v] of m) { if (i < at) out.set(i, v); else if (n < 0 && i < at - n) continue; else out.set(i + n, v); }
      return out;
    }
    function insDel(axis, at, n) {
      if (editing) commitEdit();
      const sh = cur;
      const label = (n > 0 ? (axis === "r" ? "행 삽입" : "열 삽입") : (axis === "r" ? "행 삭제" : "열 삭제"));
      if (guard()) return;
      begin(label); snap(sh, "cells colMeta rowMeta merges objs");
      // 다른 시트의 수식도 고친다
      for (const o of book.sheets) {
        if (o === sh) continue;
        for (const [k, cell] of [...o.cells]) if (cell.f != null && C.scanRefs(cell.f).some((t) => t.sheet != null && t.sheet.toLowerCase() === sh.name.toLowerCase())) {
          const f = C.shiftRefs(cell.f, o.name, sh.name, axis, at, n); if (f !== cell.f) putCell(o, k, { ...cell, f, fr: undefined });
        }
      }
      snap(sh, "cf dv tables page rowBreaks colBreaks filter sparks scen ignoreErr advFilter"); snapNames(); shiftExtras(sh, axis, at, n);
      const cells = new Map();
      for (const [k, cell] of sh.cells) {
        let r = KR(k), c = KC(k);
        const p = axis === "r" ? r : c;
        if (n < 0 && p >= at && p < at - n) continue;
        if (p >= at) { if (axis === "r") r += n; else c += n; }
        if (r >= MAXR || c >= MAXC) continue;
        let nc = cell;
        if (cell.f != null) { const f = C.shiftRefs(cell.f, sh.name, sh.name, axis, at, n); if (f !== cell.f) { nc = { ...cell, f }; delete nc.fr; } }
        cells.set(K(r, c), nc);
      }
      sh.cells = cells;
      if (axis === "r") sh.rowMeta = shiftMap(sh.rowMeta, at, n); else sh.colMeta = shiftMap(sh.colMeta, at, n);
      const A = axis === "r" ? ["r1", "r2"] : ["c1", "c2"];
      sh.merges = sh.merges.map((m) => {
        let p1 = m[A[0]], p2 = m[A[1]];
        if (n > 0) { if (p1 >= at) p1 += n; if (p2 >= at) p2 += n; }
        else { const d2 = at - n - 1; if (p1 >= at && p2 <= d2) return null; p1 = p1 < at ? p1 : p1 > d2 ? p1 + n : at; p2 = p2 < at ? p2 : p2 > d2 ? p2 + n : at - 1; }
        const o = { ...m, [A[0]]: p1, [A[1]]: p2 };
        return o.r1 === o.r2 && o.c1 === o.c2 ? null : o;
      }).filter(Boolean);
      sh.objs = sh.objs.map((im) => {
        const key = axis === "r" ? "row" : "col";
        if (im[key] < at) return im;
        if (n < 0 && im[key] < at - n) return { ...im, [key]: at, [key + "Off"]: 0 };
        return { ...im, [key]: im[key] + n, br: im.br ? { ...im.br, [key]: im.br[key] + n } : null };
      });
      // 이름 정의도
      for (const list of book.names.values()) for (const x of list) if (x.sheet.toLowerCase() === sh.name.toLowerCase()) {
        if (axis === "r") { if (x.r1 >= at) x.r1 = Math.max(at, x.r1 + n); if (x.r2 >= at) x.r2 = Math.max(at - 1, x.r2 + n); }
        else { if (x.c1 >= at) x.c1 = Math.max(at, x.c1 + n); if (x.c2 >= at) x.c2 = Math.max(at - 1, x.c2 + n); }
      }
      sh.extOk = false; sh.fix = null;
      end();
      if (n > 0) { if (axis === "r") nR += n; else nC += n; }
      layout();
      setSel(sel.ar, sel.ac, sel.er, sel.ec, sel.mode);
    }
    const rowsSel = () => [sel.r1, Math.min(sel.r2, Math.max(sel.r1, workRange().r2))];
    const colsSel = () => [sel.c1, Math.min(sel.c2, Math.max(sel.c1, workRange().c2))];
    const insRows = (below) => { const [a, b] = rowsSel(); insDel("r", below ? b + 1 : a, b - a + 1); };
    const insCols = (right) => { const [a, b] = colsSel(); insDel("c", right ? b + 1 : a, b - a + 1); };
    const delRows = () => { const [a, b] = rowsSel(); insDel("r", a, -(b - a + 1)); };
    const delCols = () => { const [a, b] = colsSel(); insDel("c", a, -(b - a + 1)); };

    // ---- 열 너비 · 행 높이 ----
    function setSize(axis, list, px) {
      begin(axis === "c" ? "열 너비" : "행 높이"); snap(cur, axis === "c" ? "colMeta" : "rowMeta");
      const M = axis === "c" ? cur.colMeta : cur.rowMeta;
      for (const i of list) { const m = { ...(M.get(i) || {}) }; if (px <= 0) m.hidden = true; else { delete m.hidden; m[axis === "c" ? "w" : "h"] = Math.round(px); delete m.auto; } M.set(i, m); }
      end({ metaOnly: true }); layout();
    }
    const measCtx = document.createElement("canvas").getContext("2d");
    function autoFit(c) {
      const e = calc.ext(cur); let w = 20;
      for (let r = 0; r <= Math.min(e.mr, 5000); r++) {
        const t = textAt(cur, r, c); if (!t) continue;
        const cell = cur.cells.get(K(r, c)), f = (cell && cell.s && cell.s.font) || {};
        measCtx.font = `${f.bold ? "bold " : ""}${f.italic ? "italic " : ""}${Math.round((f.size || 11) * 4 / 3)}px ${f.name ? `"${f.name}",` : ""}${FONTS}`;
        for (const line of t.split("\n")) w = Math.max(w, measCtx.measureText(line).width + 10);
      }
      return Math.min(600, Math.ceil(w));
    }

    // =====================================================================
    // 복사 · 붙여넣기
    // =====================================================================
    let clip = null;   // { text, cells: [[cell]], g, sheet, cut }
    function tsvOf(g) {
      const rows = [];
      for (let r = g.r1; r <= g.r2; r++) {
        const row = [];
        for (let c = g.c1; c <= g.c2; c++) { const t = textAt(cur, r, c); row.push(/[\t\n"]/.test(t) ? '"' + t.replace(/"/g, '""') + '"' : t); }
        rows.push(row.join("\t"));
      }
      return rows.join("\r\n");
    }
    function htmlOf(g) {
      let h = '<table style="border-collapse:collapse">';
      const inM = (r, c) => cur.merges.find((m) => r >= m.r1 && r <= m.r2 && c >= m.c1 && c <= m.c2);
      for (let r = g.r1; r <= g.r2; r++) {
        h += "<tr>";
        for (let c = g.c1; c <= g.c2; c++) {
          const m = inM(r, c); if (m && (m.r1 !== r || m.c1 !== c)) continue;
          const cell = cur.cells.get(K(r, c)), o = cssOf(styleOf(cur, r, c, cell));
          let st = ""; if (o) { st = o.font + o.bg + (o.h ? "text-align:" + o.h + ";" : "") + (o.v ? "vertical-align:" + o.v + ";" : ""); for (const sd in o.bd) st += `border-${sd}:${o.bd[sd]};`; }
          const sp = m ? ` rowspan="${m.r2 - m.r1 + 1}" colspan="${m.c2 - m.c1 + 1}"` : "";
          h += `<td${sp}${st ? ` style="${st.replace(/"/g, "'")}"` : ""}>` + esc(textAt(cur, r, c)).replace(/\n/g, "<br>") + "</td>";
        }
        h += "</tr>";
      }
      return h + "</table>";
    }
    function doCopy(e, cut) {
      if (multi.length) { if (e && e.preventDefault) e.preventDefault(); msgBox("이 명령은 여러 범위 선택에 사용할 수 없습니다."); return; }
      if (cut && (VO || guard())) { if (e && e.preventDefault) e.preventDefault(); if (VO) voMsg(); return; }
      const g = workRange(); const e2 = calc.ext(cur);
      const gg = { ...g, r2: Math.min(g.r2, Math.max(g.r1, e2.mr)), c2: Math.min(g.c2, Math.max(g.c1, e2.mc)) };
      if ((gg.r2 - gg.r1 + 1) * (gg.c2 - gg.c1 + 1) > 2000000) { Fx.status("범위가 너무 커서 복사하지 않았습니다"); return; }
      const cells = [];
      for (let r = gg.r1; r <= gg.r2; r++) { const row = []; for (let c = gg.c1; c <= gg.c2; c++) row.push(cur.cells.get(K(r, c)) || null); cells.push(row); }
      const text = tsvOf(gg);
      clip = { text, cells, g: gg, sheet: cur, cut, merges: cur.merges.filter((m) => m.r1 >= gg.r1 && m.r2 <= gg.r2 && m.c1 >= gg.c1 && m.c2 <= gg.c2) };
      if (e && e.clipboardData) { e.clipboardData.setData("text/plain", text); e.clipboardData.setData("text/html", htmlOf(gg)); e.preventDefault(); }
      else if (navigator.clipboard) navigator.clipboard.writeText(text).catch(() => {});
      copyMark = { sheet: cur, g: gg }; renderSel();
      Fx.status(cut ? "잘라냄 — 붙일 곳을 고르고 Ctrl+V" : `${gg.r2 - gg.r1 + 1}×${gg.c2 - gg.c1 + 1} 복사됨`);
    }
    function parseTsv(t) {
      t = t.replace(/\r\n?/g, "\n"); if (t.endsWith("\n")) t = t.slice(0, -1);
      const rows = []; let row = [], f = "", q = false;
      for (let i = 0; i < t.length; i++) {
        const ch = t[i];
        if (q) { if (ch === '"') { if (t[i + 1] === '"') { f += '"'; i++; } else q = false; } else f += ch; }
        else if (ch === '"' && f === "") q = true;
        else if (ch === "\t") { row.push(f); f = ""; }
        else if (ch === "\n") { row.push(f); rows.push(row); row = []; f = ""; }
        else f += ch;
      }
      row.push(f); rows.push(row); return rows;
    }
    function doPaste(text) {
      if (editing) return;
      if (VO) return voMsg();
      if (multi.length) { msgBox("이 명령은 여러 범위 선택에 사용할 수 없습니다."); return; }
      const g0 = sel;
      if (cur.protect) { const R0 = clip ? clip.cells.length : 1, C0 = clip ? clip.cells[0].length : 1; if (guard({ r1: g0.r1, c1: g0.c1, r2: g0.r1 + R0 - 1, c2: g0.c1 + C0 - 1 })) return; }
      if (clip && text != null && text.replace(/\r\n?/g, "\n").replace(/\n$/, "") !== clip.text.replace(/\r\n?/g, "\n")) clip = null;
      if (clip) {
        const R = clip.cells.length, Cn = clip.cells[0].length;
        const tileR = single() || sel.mode !== "cells" ? 1 : Math.max(1, Math.floor((sel.r2 - sel.r1 + 1) / R));
        const tileC = single() || sel.mode !== "cells" ? 1 : Math.max(1, Math.floor((sel.c2 - sel.c1 + 1) / Cn));
        begin(clip.cut ? "잘라 붙이기" : "붙여넣기");
        const src = clip.sheet, sg = clip.g;
        if (clip.cut) { snap(src, "cells merges"); for (let r = sg.r1; r <= sg.r2; r++) for (let c = sg.c1; c <= sg.c2; c++) src.cells.delete(K(r, c)); src.merges = src.merges.filter((m) => !clip.merges.includes(m)); src.extOk = false; }
        snap(cur, "merges");
        for (let tr = 0; tr < tileR; tr++) for (let tc = 0; tc < tileC; tc++) {
          const br = g0.r1 + tr * R, bc = g0.c1 + tc * Cn;
          for (let i = 0; i < R; i++) for (let j = 0; j < Cn; j++) {
            const r = br + i, c = bc + j; if (r >= MAXR || c >= MAXC) continue;
            let cell = clip.cells[i][j];
            if (cell && cell.f != null && !clip.cut) { cell = { ...cell, f: C.moveRefs(cell.f, r - (sg.r1 + i), c - (sg.c1 + j)) }; delete cell.fr; }
            putCell(cur, K(r, c), cell ? { ...cell } : null);
          }
          cur.merges = cur.merges.filter((m) => m.r2 < br || m.r1 > br + R - 1 || m.c2 < bc || m.c1 > bc + Cn - 1);
          for (const m of clip.merges) cur.merges.push({ r1: m.r1 - sg.r1 + br, r2: m.r2 - sg.r1 + br, c1: m.c1 - sg.c1 + bc, c2: m.c2 - sg.c1 + bc });
        }
        if (clip.cut) { clip = null; copyMark = null; }
        end(); layout();
        setSel(g0.r1, g0.c1, Math.min(MAXR - 1, g0.r1 + R * tileR - 1), Math.min(MAXC - 1, g0.c1 + Cn * tileC - 1));
        return;
      }
      if (text == null || text === "") return;
      const rows = parseTsv(text), R = rows.length, Cn = Math.max(...rows.map((r) => r.length));
      const fillAll = R === 1 && Cn === 1 && !single() && sel.mode === "cells";
      const g = fillAll ? workRange() : { r1: g0.r1, c1: g0.c1, r2: g0.r1 + R - 1, c2: g0.c1 + Cn - 1 };
      begin("붙여넣기");
      forRange(g, (r, c, k) => {
        const s = fillAll ? rows[0][0] : (rows[r - g.r1] || [])[c - g.c1];
        if (s == null) return;
        putCell(cur, k, parseInput(s, cur.cells.get(k)));
      });
      end(); layout();
      setSel(g.r1, g.c1, g.r2, g.c2);
    }

    // =====================================================================
    // 채우기 손잡이
    // =====================================================================
    function doFill(src, dst, mode = "series") {
      // dst 는 src 를 한쪽으로 늘린 범위 · mode: series(연속) | copy(셀 복사) | format(서식만) | noformat(서식 없이)
      const down = dst.r2 > src.r2, up = dst.r1 < src.r1, right = dst.c2 > src.c2, left = dst.c1 < src.c1;
      if (!(down || up || right || left)) return;
      if (guard(dst)) return;
      begin("채우기");
      const vert = down || up;
      const lines = vert ? [src.c1, src.c2] : [src.r1, src.r2];
      for (let L = lines[0]; L <= lines[1]; L++) {
        const seq = [];
        const n = vert ? src.r2 - src.r1 + 1 : src.c2 - src.c1 + 1;
        for (let i = 0; i < n; i++) { const r = vert ? src.r1 + i : L, c = vert ? L : src.c1 + i; seq.push({ r, c, cell: cur.cells.get(K(r, c)) }); }
        const nums = seq.every((x) => x.cell && x.cell.f == null && typeof x.cell.v === "number") ? seq.map((x) => x.cell.v) : null;
        let stepV = null;
        if (nums && nums.length >= 2) stepV = (nums[nums.length - 1] - nums[0]) / (nums.length - 1);
        else if (nums && nums.length === 1 && isDateFmt(fmtOf(seq[0].cell))) stepV = 1;
        const tm = n === 1 && seq[0].cell && typeof seq[0].cell.v === "string" && /^(.*?)(\d+)(\D*)$/.exec(seq[0].cell.v);
        const targets = [];
        if (down) for (let r = src.r2 + 1; r <= dst.r2; r++) targets.push([r, L, r - src.r2]);
        if (up) for (let r = src.r1 - 1; r >= dst.r1; r--) targets.push([r, L, -(src.r1 - r)]);
        if (right) for (let c = src.c2 + 1; c <= dst.c2; c++) targets.push([L, c, c - src.c2]);
        if (left) for (let c = src.c1 - 1; c >= dst.c1; c--) targets.push([L, c, -(src.c1 - c)]);
        for (const [r, c, off] of targets) {
          const idx = ((off > 0 ? off - 1 : n + (off % n === 0 ? -n : off % n)) % n + n) % n;
          const from = off > 0 ? seq[idx] : seq[(n + (off % n)) % n];
          let cell = from.cell ? { ...from.cell } : null;
          if (mode === "format" || mode === "noformat") {
            const old = cur.cells.get(K(r, c));
            if (mode === "format") { const n = old ? { ...old } : { v: null }; if (cell && cell.s) n.s = cell.s; else delete n.s; putCell(cur, K(r, c), n.v == null && n.f == null && !n.s && !n.note ? null : n); continue; }
            if (cell) { if (old && old.s) cell.s = old.s; else delete cell.s; }
          }
          if (mode === "copy") { if (cell && cell.f != null) { cell.f = C.moveRefs(cell.f, r - from.r, c - from.c); delete cell.fr; } }
          else if (cell && stepV != null) cell.v = Number(((off > 0 ? nums[nums.length - 1] : nums[0]) + stepV * off).toPrecision(15));
          else if (cell && tm) { const num = +tm[2] + off; cell.v = num >= 0 ? tm[1] + String(num).padStart(tm[2].length, "0") + tm[3] : cell.v; }
          else if (cell && cell.f != null) { cell.f = C.moveRefs(cell.f, r - from.r, c - from.c); delete cell.fr; }
          putCell(cur, K(r, c), cell);
        }
      }
      end();
      setSel(dst.r1, dst.c1, dst.r2, dst.c2);
    }

    // =====================================================================
    // 시트
    // =====================================================================
    function switchSheet(sh, noSave) {
      if (editing) commitEdit();
      if (!noSave && cur) { cur.view = { sel: { ...sel }, st: scroller.scrollTop, sl: scroller.scrollLeft }; if (cur.split) { cur.split.br = rowAt(scroller.scrollTop); cur.split.bc = colAt(scroller.scrollLeft); } }
      cur = sh; nR = 0; nC = 0; selObj = null; multi = []; arrows = []; afo = null; pbCache = null;
      objL.innerHTML = "";
      const v = sh.view;
      sel = v ? v.sel : { ar: 0, ac: 0, er: 0, ec: 0, r1: 0, c1: 0, r2: 0, c2: 0, mode: "cells" };
      layout();
      scroller.scrollTop = v ? v.st : sh.split && sh.split.br ? Y[Math.min(sh.split.br, nR)] : 0; scroller.scrollLeft = v ? v.sl : sh.split && sh.split.bc ? X[Math.min(sh.split.bc, nC)] : 0;
      drawTabs(); draw(); focusGrid();
    }
    const badName = (n, self) => {
      if (!n || n.length > 31) return "시트 이름은 1~31자여야 합니다";
      if (/[\\/?*[\]:]/.test(n) || /^'|'$/.test(n)) return "시트 이름에 \\ / ? * [ ] : 는 쓸 수 없습니다";
      if (book.sheets.some((s) => s !== self && s.name.toLowerCase() === n.toLowerCase())) return "같은 이름의 시트가 있습니다";
      return null;
    };
    function addSheet() {
      if (VO) return voMsg();
      let i = book.sheets.length + 1; while (book.sheets.some((s) => s.name.toLowerCase() === ("sheet" + i))) i++;
      const sh = newSheet("Sheet" + i);
      begin("시트 추가"); snapBook();
      book.sheets.splice(book.sheets.indexOf(cur) + 1, 0, sh);
      end(); switchSheet(sh);
    }
    function renameSheet(sh, name) {
      if (VO) return;
      name = name.trim(); if (name === sh.name) return;
      const bad = badName(name, sh); if (bad) { Fx.status(bad); return; }
      const old = sh.name;
      begin("시트 이름 바꾸기"); snapBook(); snapNames();
      sh.name = name;
      for (const o of book.sheets) for (const [k, cell] of [...o.cells]) if (cell.f != null) { const f = C.renameRefs(cell.f, old, name); if (f !== cell.f) putCell(o, k, { ...cell, f }); }
      for (const list of book.names.values()) for (const x of list) if (x.sheet.toLowerCase() === old.toLowerCase()) x.sheet = name;
      for (const n of book.namesRaw || []) if (n.text) n.text = C.renameRefs(n.text, old, name);
      end(); drawTabs();
    }
    function deleteSheet(sh) {
      if (VO) return voMsg();
      if (book.sheets.filter((s) => !s.hidden).length <= 1) { Fx.status("시트가 하나뿐이라 지울 수 없습니다"); return; }
      begin("시트 삭제"); snapBook();
      for (const o of book.sheets) if (o !== sh) for (const [k, cell] of [...o.cells]) if (cell.f != null) { const f = C.renameRefs(cell.f, sh.name, null); if (f !== cell.f) putCell(o, k, { ...cell, f }); }
      const i = book.sheets.indexOf(sh); book.sheets.splice(i, 1);
      end();
      switchSheet(book.sheets.filter((s) => !s.hidden)[Math.max(0, Math.min(i, book.sheets.length) - 1)] || book.sheets[0], true);
      Fx.status(`'${sh.name}' 시트를 지웠습니다(Ctrl+Z 로 되돌리기)`);
    }
    function moveSheet(sh, d) {
      if (VO) return;
      const i = book.sheets.indexOf(sh), j = i + d; if (j < 0 || j >= book.sheets.length) return;
      begin("시트 옮기기"); snapBook();
      book.sheets.splice(i, 1); book.sheets.splice(j, 0, sh);
      end(); drawTabs();
    }
    function drawTabs() {
      tabsBox.innerHTML = "";
      for (const sh of book.sheets) {
        if (sh.hidden) continue;
        const t = el("div", "xs-tab" + (sh === cur ? " on" : ""), sh.name); t.title = VO ? sh.name : "두 번 눌러 이름 바꾸기 · 오른쪽 단추로 메뉴";
        t.onmousedown = (e) => { if (e.button === 0 && sh !== cur) { e.preventDefault(); switchSheet(sh); } };
        t.ondblclick = () => tabRename(t, sh);
        if (sh.tabColor) t.style.boxShadow = `inset 0 -3px 0 ${sh.tabColor}`;
        if (VO) { t.oncontextmenu = (e) => e.preventDefault(); tabsBox.append(t); continue; }   // 뷰어: 누르면 옮겨 가기만
        t.draggable = true;
        t.ondragstart = (e) => { e.dataTransfer.setData("text/x-fx-tab", String(sh.uid)); e.dataTransfer.effectAllowed = "move"; };
        t.ondragover = (e) => { if ([...e.dataTransfer.types].includes("text/x-fx-tab")) { e.preventDefault(); t.classList.add("drop"); } };
        t.ondragleave = () => t.classList.remove("drop");
        t.ondrop = (e) => { e.preventDefault(); t.classList.remove("drop"); const src = book.sheets.find((x) => String(x.uid) === e.dataTransfer.getData("text/x-fx-tab")); if (src && src !== sh) moveSheet(src, book.sheets.indexOf(sh) - book.sheets.indexOf(src)); };
        t.oncontextmenu = (e) => { e.preventDefault(); menu(e.clientX, e.clientY, [
          ["새 시트", addSheet], ["이름 바꾸기", () => tabRename(t, sh)], ["복제", () => duplicateSheet(sh)], ["삭제", () => deleteSheet(sh)], null,
          ["탭 색…", () => colorPop(fake(e.clientX, e.clientY - 220), (hx) => setTabColor(sh, hx), "색 없음")],
          ["왼쪽으로 옮기기", () => moveSheet(sh, -1)], ["오른쪽으로 옮기기", () => moveSheet(sh, 1)], null,
          ["숨기기", () => hideSheet(sh, true)], ["숨기기 취소…", unhideDialog, null, !book.sheets.some((x) => x.hidden && x.hidden !== "veryHidden")],
          ...(book.kind !== "csv" ? [[sh.protect ? "시트 보호 해제…" : "시트 보호…", () => { if (sh !== cur) switchSheet(sh); protectSheet(); }]] : []),
        ]); };
        tabsBox.append(t);
      }
    }
    function tabRename(t, sh) {
      if (VO) return;
      const inp = el("input", "xs-tabin"); inp.value = sh.name; t.textContent = ""; t.append(inp); inp.focus(); inp.select();
      let done = false;
      const fin = (ok) => { if (done) return; done = true; if (ok) renameSheet(sh, inp.value); drawTabs(); focusGrid(); };
      inp.onkeydown = (e) => { e.stopPropagation(); if (e.key === "Enter") { e.preventDefault(); fin(true); } else if (e.key === "Escape") { e.preventDefault(); fin(false); } };
      inp.onblur = () => fin(true);
      inp.onmousedown = (e) => e.stopPropagation();
    }
    addTab.onmousedown = (e) => e.preventDefault();
    addTab.onclick = addSheet;

    // =====================================================================
    // 그림 · 도형 · 차트 넣기 · 옮기기 · 서식
    // =====================================================================
    const localXY = (e) => { const b = space.getBoundingClientRect(); return { x: (e.clientX - b.left) / Z, y: (e.clientY - b.top) / Z }; };
    function anchorAt(x, y) { const c = colAt(Math.max(0, x)), r = rowAt(Math.max(0, y)); return { col: c, colOff: Math.max(0, x - X[c]), row: r, rowOff: Math.max(0, y - Y[r]) }; }
    function addObj(o, label) {
      begin(label); snap(cur, "objs"); cur.objs = [...cur.objs, o]; end({ metaOnly: true });
      selObj = o; layout();
    }
    async function insertImage() {
      if (!objOk) return;
      const f = await Fx.pickFile("image/png,image/jpeg,image/gif");
      if (!f) return;
      const e = (f.name.split(".").pop() || "png").toLowerCase().replace("jpg", "jpeg");
      const ext2 = e === "jpeg" ? "jpeg" : e === "gif" ? "gif" : "png";
      const url = URL.createObjectURL(new Blob([f.bytes], { type: "image/" + ext2 })); imgUrls.push(url);
      const dim = await new Promise((ok) => { const i = new Image(); i.onload = () => ok([i.naturalWidth, i.naturalHeight]); i.onerror = () => ok([200, 150]); i.src = url; });
      let [w, h] = dim; const k = Math.min(1, 480 / w, 360 / h); w = Math.round(w * k); h = Math.round(h * k);
      addObj({ kind: "image", imageId: null, ext: ext2, bytes: f.bytes, url, col: sel.ac, colOff: 0, row: sel.ar, rowOff: 0, w, h }, "그림 넣기");
      Fx.status("그림을 넣었습니다 — 끌어서 옮기고, 손잡이로 크기 조절, Delete 로 지우기");
    }
    // 새 도형 기본값
    function newShape(prst) {
      const o = { kind: "shape", prst, fill: "#4472C4", fillA: 1, line: "#2F528F", lw: 1, dash: "solid", rot: 0, flipH: false, flipV: false, text: "", tcolor: "#FFFFFF", tsize: 11, talign: "ctr", tanchor: "ctr", name: "" };
      if (prst === "line" || prst === "arrowLine") Object.assign(o, { kind: "line", prst: "line", fill: null, line: "#4472C4", lw: 2, tail: prst === "arrowLine" ? "triangle" : null });
      if (prst === "textBox") Object.assign(o, { kind: "text", prst: "rect", fill: null, line: null, tcolor: "#000000", talign: "l", tanchor: "t", text: "" });
      o.name = (D().SHAPES.find((x) => x[0] === prst) || [0, "도형"])[1] + " " + (cur.objs.length + 1);
      return o;
    }
    // 도형 그리기 모드: 다음 끌기로 상자를 정한다
    let drawMode = null;
    function startDraw(prst) { if (!objOk) return; drawMode = prst; gridBox.classList.add("drawing"); Fx.status("격자 위를 끌어서 도형을 그리세요 (그냥 누르면 기본 크기, Esc 취소)"); }
    function insertChart() {
      if (!objOk || !window.FxChart) return;
      let g = workRange();
      if (single()) g = region(sel.ar, sel.ac);
      if (g.r2 - g.r1 < 1 || g.c2 - g.c1 < 1) { Fx.status("차트로 만들 표(첫 행=계열 이름, 첫 열=항목)를 고르세요"); return; }
      g = { ...g, r2: Math.min(g.r2, g.r1 + 500), c2: Math.min(g.c2, g.c1 + 50) };
      const q = C.quoteSheet(cur.name) + "!", A = (r, c) => "$" + colName(c) + "$" + (r + 1);
      const series = [];
      for (let c = g.c1 + 1; c <= g.c2; c++) series.push({ name: textAt(cur, g.r1, c), nameRef: q + A(g.r1, c), catRef: q + A(g.r1 + 1, g.c1) + ":" + A(g.r2, g.c1), valRef: q + A(g.r1 + 1, c) + ":" + A(g.r2, c), categories: [], values: [] });
      const spec = { type: "bar", barDir: "col", grouping: "clustered", title: "", series };
      const b = rectOf(g), at = anchorAt(b.x + b.w + 20, b.y);
      addObj({ kind: "chart", spec, dirtySpec: true, ...at, w: 480, h: 288, name: "차트 " + (cur.objs.length + 1) }, "차트 넣기");
      Fx.status("차트를 넣었습니다 — 두 번 눌러 종류·제목 바꾸기, 칸 값을 고치면 차트도 바뀝니다");
    }
    async function editChart(o) {
      if (!window.FxChart) return;
      const sp = liveSpec(o);
      const res = await FxChart.editDialog(sp, { title: "차트 편집" });
      if (!res) return;
      // 표 값이 그대로면 참조를 지키고, 바뀌었으면 직접 값
      const same = res.series.length === sp.series.length && res.series.every((s, i) => JSON.stringify(s.values) === JSON.stringify(sp.series[i].values) && JSON.stringify(s.categories.map(String)) === JSON.stringify((sp.series[i].categories || []).map(String)));
      const spec = { ...res, series: res.series.map((s, i) => (same && sp.series[i] ? { ...sp.series[i], name: s.name, color: sp.series[i].color } : s)) };
      updObj(o, { spec, dirtySpec: true, live: null }, "차트 편집");
    }
    function updObj(o, patch, label) {
      const i = cur.objs.indexOf(o); if (i < 0) return;
      begin(label); snap(cur, "objs");
      const n = { ...o, ...patch, dirty: true };
      if (!("dirtySpec" in patch) && o.kind !== "chart" && o.kind !== "group" && o.kind !== "image" && Object.keys(patch).some((k) => !["col", "colOff", "row", "rowOff", "w", "h"].includes(k))) n.dirtyShape = true;
      cur.objs = cur.objs.map((x) => (x === o ? n : x)); if (selObj === o) selObj = n;
      end({ metaOnly: true }); renderObjs();
      return n;
    }
    function deleteObj() {
      if (!selObj) return;
      const o = selObj; begin("개체 지우기"); snap(cur, "objs"); cur.objs = cur.objs.filter((x) => x !== o); end({ metaOnly: true }); selObj = null; renderObjs();
    }
    function zOrder(o, front) { const i = cur.objs.indexOf(o); if (i < 0) return; begin(front ? "맨 앞으로" : "맨 뒤로"); snap(cur, "objs"); const a = cur.objs.filter((x) => x !== o); cur.objs = front ? [...a, o] : [o, ...a]; end({ metaOnly: true }); renderObjs(); }
    const fake = (x, y) => ({ getBoundingClientRect: () => ({ left: x, top: y, bottom: y, right: x }) });
    function objMenu(x, y, o) {
      const items = [];
      if (o.kind === "chart") items.push(["차트 종류 · 데이터 편집…", () => editChart(o)], ["차트 서식(제목 · 범례 · 계열 색 · 누적)…", () => chartFormat(o)]);
      if (["shape", "text"].includes(o.kind)) items.push(["글자 편집", () => editObjText(o)]);
      if (["shape", "text"].includes(o.kind)) items.push(["채우기 색…", () => colorPop(fake(x, y), (hx) => updObj(o, { fill: hx ? "#" + hx : null }, "도형 채우기"), "채우기 없음")]);
      if (["shape", "text", "line"].includes(o.kind)) {
        items.push(["선 색…", () => colorPop(fake(x, y), (hx) => updObj(o, { line: hx ? "#" + hx : null }, "도형 선 색"), "선 없음")]);
        items.push(["선 굵기…", () => { const box = el("div"); for (const pt of [0.75, 1, 1.5, 2.25, 3, 4.5, 6]) { const d = el("div", "fx-item", pt + "pt"); d.insertAdjacentHTML("afterbegin", `<svg width="40" height="10"><line x1="0" y1="5" x2="40" y2="5" stroke="#333" stroke-width="${pt * 4 / 3}"/></svg>`); d.onmousedown = (e) => e.preventDefault(); d.onclick = () => { closePop(); updObj(o, { lw: pt * 4 / 3 }, "선 굵기"); }; box.append(d); } pop(fake(x, y), box); }]);
        items.push(["선 종류…", () => { const box = el("div"); for (const [k, l] of [["solid", "실선"], ["dash", "파선"], ["dot", "점선"]]) { const d = el("div", "fx-item", l); d.onmousedown = (e) => e.preventDefault(); d.onclick = () => { closePop(); updObj(o, { dash: k }, "선 종류"); }; box.append(d); } pop(fake(x, y), box); }]);
      }
      if (["shape", "text", "line", "group"].includes(o.kind)) {
        items.push(null, ["오른쪽으로 90° 회전", () => updObj(o, { rot: ((o.rot || 0) + 90) % 360 }, "회전")], ["왼쪽으로 90° 회전", () => updObj(o, { rot: ((o.rot || 0) + 270) % 360 }, "회전")],
          ["좌우 대칭", () => updObj(o, { flipH: !o.flipH }, "좌우 대칭")], ["상하 대칭", () => updObj(o, { flipV: !o.flipV }, "상하 대칭")]);
      }
      items.push(null, ["맨 앞으로 가져오기", () => zOrder(o, true)], ["맨 뒤로 보내기", () => zOrder(o, false)], null, ["삭제", () => { selObj = o; deleteObj(); }, "Delete"]);
      menu(x, y, items);
    }
    function shapeFmtCheck() { if (tools.objGroup) tools.objGroup.style.display = selObj && ["shape", "text", "line"].includes(selObj.kind) ? "" : "none"; }
    // 도형 안 글자 편집
    function editObjText(o) {
      const n = [...objL.children].find((x) => x._o === o); if (!n) return;
      const ta = el("textarea", "xs-objedit"); ta.value = o.text || ""; ta.spellcheck = false;
      Object.assign(ta.style, { color: o.tcolor || "#000", fontSize: (o.tsize || 11) * 4 / 3 + "px", textAlign: { ctr: "center", r: "right" }[o.talign] || "left" });
      const old = n.querySelector(".xd-txt"); if (old) old.style.visibility = "hidden";
      n.append(ta); ta.focus();
      let done = false;
      const fin = (ok) => { if (done) return; done = true; const v = ta.value; ta.remove(); if (old) old.style.visibility = ""; if (ok && v !== (o.text || "")) updObj(o, { text: v }, "도형 글자"); focusGrid(); };
      ta.onkeydown = (e) => { e.stopPropagation(); if (e.key === "Escape") { e.preventDefault(); fin(true); } };
      ta.onblur = () => fin(true);
      ta.onmousedown = (e) => e.stopPropagation();
    }
    objL.addEventListener("dblclick", (e) => {
      const n = e.target.closest(".xs-obj"); if (!n) return;
      e.stopPropagation(); if (VO) return; const o = n._o;
      if (o.kind === "chart") editChart(o); else if (["shape", "text"].includes(o.kind)) editObjText(o);
    });
    objL.addEventListener("contextmenu", (e) => { const n = e.target.closest(".xs-obj"); if (!n) return; e.preventDefault(); e.stopPropagation(); if (VO) return; selObj = n._o; renderObjs(); objMenu(e.clientX, e.clientY, n._o); });
    objL.addEventListener("mousedown", (e) => {
      const n = e.target.closest(".xs-obj"); if (!n || e.target.closest(".xs-objedit")) return;
      e.preventDefault(); e.stopPropagation();
      if (VO) { focusGrid(); return; }   // 뷰어: 그림·차트는 보기만(고르기·옮기기·크기 조절 없음)
      if (editing) commitEdit();
      const o0 = n._o; selObj = o0; renderObjs(); shapeFmtCheck(); focusGrid();
      if (e.button !== 0) return;
      const hd = e.target.dataset && e.target.dataset.h;
      const b0 = objBox(o0), s0 = localXY(e);
      const label = !hd ? "개체 옮기기" : hd === "rot" ? "회전" : "크기 조절";
      begin(label); snap(cur, "objs");
      let o = o0, moved = false;
      const mv = (ev) => {
        const p = localXY(ev), dx = p.x - s0.x, dy = p.y - s0.y;
        if (!moved && Math.abs(dx) + Math.abs(dy) < 3) return; moved = true;
        let patch;
        if (hd === "rot") {
          const cx = b0.x + b0.w / 2, cy = b0.y + b0.h / 2;
          let a = Math.atan2(p.y - cy, p.x - cx) * 180 / Math.PI + 90; if (ev.shiftKey) a = Math.round(a / 15) * 15; a = ((Math.round(a) % 360) + 360) % 360;
          patch = { rot: a };
        } else if (hd) {
          let { x, y, w, h } = b0;
          if (o0.kind === "line") {
            // 끝점 끌기: 두 끝점을 다시 정한다
            const flip = (o0.flipH ? 1 : 0) ^ (o0.flipV ? 1 : 0);
            let p1 = flip ? { x: b0.x + b0.w, y: b0.y } : { x: b0.x, y: b0.y }, p2 = flip ? { x: b0.x, y: b0.y + b0.h } : { x: b0.x + b0.w, y: b0.y + b0.h };
            if (o0.flipH && o0.flipV) { p1 = { x: b0.x + b0.w, y: b0.y + b0.h }; p2 = { x: b0.x, y: b0.y }; }
            if (hd === "nw" || hd === "ne") p1 = { x: p1.x + dx, y: p1.y + dy }; else p2 = { x: p2.x + dx, y: p2.y + dy };
            patch = lineFrom(p1, p2);
          } else {
            if (hd.includes("e")) w = b0.w + dx; if (hd.includes("s")) h = b0.h + dy;
            if (hd.includes("w")) { w = b0.w - dx; x = b0.x + dx; } if (hd.includes("n")) { h = b0.h - dy; y = b0.y + dy; }
            const keep = hd.length === 2 && (o0.kind === "image" ? !ev.shiftKey : ev.shiftKey);
            if (keep) { const k = Math.max(w / b0.w, h / b0.h); const nw = b0.w * k, nh = b0.h * k; if (hd.includes("w")) x = b0.x + b0.w - nw; if (hd.includes("n")) y = b0.y + b0.h - nh; w = nw; h = nh; }
            if (w < 6) { w = 6; } if (h < 6) { h = 6; }
            patch = { ...anchorAt(x, y), w: Math.round(w), h: Math.round(h) };
          }
        } else patch = { ...anchorAt(b0.x + dx, b0.y + dy), w: b0.w, h: b0.h };
        const nn = { ...o, ...patch, dirty: true };
        cur.objs = cur.objs.map((x) => (x === o ? nn : x)); n._o = nn; o = nn; selObj = nn; renderObjs();
      };
      const up = () => { window.removeEventListener("mousemove", mv); window.removeEventListener("mouseup", up); if (!moved) { tx = null; } else end({ metaOnly: true }); };
      window.addEventListener("mousemove", mv); window.addEventListener("mouseup", up);
    });
    // 두 점 → 선 상자 + 뒤집기
    function lineFrom(p1, p2) {
      const x = Math.min(p1.x, p2.x), y = Math.min(p1.y, p2.y);
      return { ...anchorAt(x, y), w: Math.round(Math.abs(p2.x - p1.x)), h: Math.round(Math.abs(p2.y - p1.y)), flipH: p2.x < p1.x, flipV: p2.y < p1.y };
    }
    function nudge(dx, dy) { const o = selObj, b = objBox(o); updObj(o, { ...anchorAt(b.x + dx, b.y + dy) }, "개체 옮기기"); }
    // =====================================================================
    // 마우스 — 칸
    // =====================================================================
    // 화면 좌표 → 격자 좌표 (확대 · 고정 창 반영)
    const hitXY = (e) => {
      const b = scroller.getBoundingClientRect(), fz = FZ();
      const vx = (e.clientX - b.left) / Z, vy = (e.clientY - b.top) / Z;
      const inT = fz.r && vy < FH(), inL = fz.c && vx < FW();
      if (fz.split && e.type === "mousedown") spAct = { top: !!inT, left: !!inL };
      return { x: inL ? vx + dX() : vx + scroller.scrollLeft - OX(), y: inT ? vy + dY() : vy + scroller.scrollTop - OY() };
    };
    const hitCell = (e) => { const p = hitXY(e); return { r: rowAt(Math.max(0, p.y)), c: colAt(Math.max(0, p.x)) }; };
    let autoTimer = 0, lastMove = null;
    function autoScroll(fn) {
      clearInterval(autoTimer);
      autoTimer = setInterval(() => {
        if (!lastMove) return;
        const b = scroller.getBoundingClientRect(); let dx = 0, dy = 0;
        if (lastMove.clientY > b.bottom - 10) dy = 20; else if (lastMove.clientY < b.top + 10) dy = -20;
        if (lastMove.clientX > b.right - 10) dx = 20; else if (lastMove.clientX < b.left + 10) dx = -20;
        if (dx || dy) { scroller.scrollTop += dy; scroller.scrollLeft += dx; fn(lastMove); }
      }, 40);
    }
    function dragLoop(onMove, onUp) {
      const mv = (ev) => { lastMove = ev; onMove(ev); };
      const up = (ev) => { window.removeEventListener("mousemove", mv); window.removeEventListener("mouseup", up); clearInterval(autoTimer); lastMove = null; onUp && onUp(ev); };
      window.addEventListener("mousemove", mv); window.addEventListener("mouseup", up);
      autoScroll(onMove);
    }
    scroller.addEventListener("mousedown", (e) => {
      if (e.target.closest(".xs-obj")) return;
      if (e.target === ed && editing) return;           // 편집 칸 안 글자 고르기
      const sb = e.target.closest && e.target.closest(".xs-dvbtn, .xs-afo");
      if (sb && e.button === 0 && !VO) { e.preventDefault(); e.stopPropagation(); const q = sb.getBoundingClientRect(); if (sb.classList.contains("xs-afo")) fillOptions(q.left, q.bottom); else dvPopup(q.left - 120, q.bottom); return; }
      const { r, c } = hitCell(e);
      if (e.button === 2) { if (!(r >= sel.r1 && r <= sel.r2 && c >= sel.c1 && c <= sel.c2)) { if (editing) commitEdit(); const m = mergeAt(cur, r, c); setSel(m ? m.r1 : r, m ? m.c1 : c, r, c); } return; }
      if (e.button !== 0) return;
      e.preventDefault();
      // 도형 그리기
      if (drawMode) {
        const prst = drawMode; drawMode = null; gridBox.classList.remove("drawing");
        if (editing) commitEdit();
        const p0 = localXY(e); let p1 = p0;
        const ghost = el("div", "xs-ghost"); space.append(ghost);
        const box = () => ({ x: Math.min(p0.x, p1.x), y: Math.min(p0.y, p1.y), w: Math.abs(p1.x - p0.x), h: Math.abs(p1.y - p0.y) });
        dragLoop((ev) => { p1 = localXY(ev); if (ev.shiftKey && prst !== "line" && prst !== "arrowLine") { const d = Math.max(Math.abs(p1.x - p0.x), Math.abs(p1.y - p0.y)); p1 = { x: p0.x + Math.sign(p1.x - p0.x || 1) * d, y: p0.y + Math.sign(p1.y - p0.y || 1) * d }; } const b = box(); Object.assign(ghost.style, { left: b.x + "px", top: b.y + "px", width: b.w + "px", height: b.h + "px" }); }, () => {
          ghost.remove();
          const o = newShape(prst), b = box();
          if (o.kind === "line") { if (b.w + b.h < 5) p1 = { x: p0.x + 150, y: p0.y }; Object.assign(o, lineFrom(p0, p1)); }
          else { const w = b.w < 5 ? (o.kind === "text" ? 160 : 120) : b.w, h = b.h < 5 ? (o.kind === "text" ? 40 : 80) : b.h; Object.assign(o, anchorAt(b.x, b.y), { w: Math.round(w), h: Math.round(h) }); }
          addObj(o, "도형 넣기"); shapeFmtCheck(); focusGrid();
          if (o.kind === "text") setTimeout(() => editObjText(selObj), 0);
        });
        return;
      }
      if (selObj) { selObj = null; renderObjs(); shapeFmtCheck(); }
      // 채우기 손잡이
      if (e.target.classList.contains("xs-fillh") && !VO) {
        const src = workRange();
        dragLoop((ev) => {
          const p = hitCell(ev); let g = { ...src };
          const dr = p.r > src.r2 ? p.r - src.r2 : p.r < src.r1 ? p.r - src.r1 : 0, dc = p.c > src.c2 ? p.c - src.c2 : p.c < src.c1 ? p.c - src.c1 : 0;
          if (Math.abs(dr) >= Math.abs(dc) && dr) { if (dr > 0) g.r2 = p.r; else g.r1 = p.r; } else if (dc) { if (dc > 0) g.c2 = p.c; else g.c1 = p.c; }
          fillPrev = g; renderSel();
        }, () => { const g = fillPrev; fillPrev = null; if (g && (g.r1 !== src.r1 || g.r2 !== src.r2 || g.c1 !== src.c1 || g.c2 !== src.c2)) { doFill(src, g); afo = { src, dst: g, mode: "series" }; renderSel(); } else renderSel(); focusGrid(); });
        return;
      }
      // 수식 입력 중이면 참조 넣기
      if (editing && pointable()) {
        const a = { r, c }; insertRef({ r1: r, c1: c, r2: r, c2: c });
        dragLoop((ev) => { const p = hitCell(ev); insertRef({ r1: Math.min(a.r, p.r), c1: Math.min(a.c, p.c), r2: Math.max(a.r, p.r), c2: Math.max(a.c, p.c) }, true); }, () => editing && editing.src.focus());
        return;
      }
      if (editing) commitEdit();
      copyMarkClearOnEdit();
      const add = (e.ctrlKey || e.metaKey) && !e.shiftKey;
      if (add) multi.push({ ...sel });
      const keepM = add || (e.shiftKey && multi.length > 0);
      if (e.shiftKey) setSel(sel.ar, sel.ac, r, c, "cells", keepM);
      else { const m = mergeAt(cur, r, c); setSel(m ? m.r1 : r, m ? m.c1 : c, r, c, "cells", keepM); }
      focusGrid();
      const lnk = !add && !e.shiftKey && (() => { const m = mergeAt(cur, r, c), x = cur.cells.get(K(m ? m.r1 : r, m ? m.c1 : c)); return !!(x && x.link); })();
      let moved = false;
      dragLoop((ev) => { const p = hitCell(ev); if (p.r !== sel.er || p.c !== sel.ec) { moved = true; setSel(sel.ar, sel.ac, p.r, p.c, "cells", keepM); } }, () => {
        if (painter) applyPainter();
        if (lnk && !moved) { const cell = cur.cells.get(K(sel.ar, sel.ac)); if (cell && cell.link) followLink(cell.link); }
      });
    });
    function copyMarkClearOnEdit() {}
    scroller.addEventListener("dblclick", (e) => {
      if (e.target.closest(".xs-obj") || e.target === ed) return;
      const { r, c } = hitCell(e); const m = mergeAt(cur, r, c);
      if (sel.ar !== (m ? m.r1 : r) || sel.ac !== (m ? m.c1 : c)) setSel(m ? m.r1 : r, m ? m.c1 : c, r, c);
      startEdit("edit", rawText(cur.cells.get(K(sel.ar, sel.ac))));
    });
    scroller.addEventListener("contextmenu", (e) => { e.preventDefault(); if (VO) viewMenu(e.clientX, e.clientY); else cellMenu(e.clientX, e.clientY); });

    // ---- 머리(열 문자 · 행 번호) ----
    function headPos(e, axis) {
      const b = (axis === "c" ? colHead : rowHead).getBoundingClientRect(), fz = FZ();
      const v = axis === "c" ? (e.clientX - b.left) / Z : (e.clientY - b.top) / Z;
      return axis === "c" ? (fz.c && v < FW() ? v + dX() : v + scroller.scrollLeft - OX()) : (fz.r && v < FH() ? v + dY() : v + scroller.scrollTop - OY());
    }
    function headDown(e, axis) {
      e.preventDefault();
      const og = e.target.closest && e.target.closest(".xs-ogb");
      if (og) { e.stopPropagation(); if (VO) return; if (editing) commitEdit(); collapseAt(og.dataset.ax, +og.dataset.i, og.dataset.h === "1"); return; }
      if (editing) commitEdit();
      const pos = headPos(e, axis);
      const A = axis === "c" ? X : Y, n = axis === "c" ? nC : nR, idx = axis === "c" ? colAt(pos) : rowAt(pos);
      // 경계 근처면 크기 조절
      let edge = -1;
      if (Math.abs(A[idx + 1] - pos) <= 4) edge = idx; else if (idx > 0 && Math.abs(pos - A[idx]) <= 4) edge = idx - 1;
      if (e.button === 0 && edge >= 0 && !VO) {
        const start = A[edge + 1] - A[edge], s0 = axis === "c" ? e.clientX : e.clientY;
        const guide = el("div", "xs-guide " + axis); zoomBox.append(guide);
        const place = (px) => { if (axis === "c") guide.style.left = RH + A[edge] + px - scroller.scrollLeft + "px"; else guide.style.top = CH + A[edge] + px - scroller.scrollTop + "px"; };
        let px = start; place(px);
        const mv = (ev) => { px = Math.max(0, start + (axis === "c" ? ev.clientX : ev.clientY) - s0); place(px); Fx.status(axis === "c" ? `너비 ${Math.round(px)}px` : `높이 ${Math.round(px)}px`); };
        const up = () => {
          window.removeEventListener("mousemove", mv); window.removeEventListener("mouseup", up); guide.remove();
          if (Math.round(px) === Math.round(start)) return;
          const full = axis === "c" ? (sel.mode === "cols" || sel.mode === "all") : (sel.mode === "rows" || sel.mode === "all");
          const lo = axis === "c" ? sel.c1 : sel.r1, hi = axis === "c" ? Math.min(sel.c2, nC - 1) : Math.min(sel.r2, nR - 1);
          const list = full && edge >= lo && edge <= hi ? Array.from({ length: hi - lo + 1 }, (_, i) => lo + i) : [edge];
          setSize(axis, list, px);
        };
        window.addEventListener("mousemove", mv); window.addEventListener("mouseup", up);
        return;
      }
      if (e.button === 2 && (axis === "c" ? idx >= sel.c1 && idx <= sel.c2 : idx >= sel.r1 && idx <= sel.r2) && sel.mode !== "cells") return;
      const mode = axis === "c" ? "cols" : "rows";
      const add = e.button === 0 && (e.ctrlKey || e.metaKey) && !e.shiftKey;
      if (add) multi.push({ ...sel });
      if (e.shiftKey && sel.mode === mode) setSel(sel.ar, sel.ac, axis === "c" ? sel.er : idx, axis === "c" ? idx : sel.ec, mode, multi.length > 0);
      else setSel(axis === "c" ? 0 : idx, axis === "c" ? idx : 0, axis === "c" ? 0 : idx, axis === "c" ? idx : 0, mode, add);
      focusGrid();
      if (e.button !== 0) return;
      dragLoop((ev) => {
        const p = headPos(ev, axis);
        const j = axis === "c" ? colAt(Math.max(0, p)) : rowAt(Math.max(0, p));
        setSel(sel.ar, sel.ac, axis === "c" ? sel.er : j, axis === "c" ? j : sel.ec, mode, add);
      });
    }
    function headMove(e, axis) {
      const pos = headPos(e, axis);
      const A = axis === "c" ? X : Y, idx = axis === "c" ? colAt(pos) : rowAt(pos);
      const near = Math.abs(A[idx + 1] - pos) <= 4 || (idx > 0 && Math.abs(pos - A[idx]) <= 4);
      (axis === "c" ? colHead : rowHead).style.cursor = near && !VO ? (axis === "c" ? "col-resize" : "row-resize") : "";
    }
    colHead.addEventListener("mousedown", (e) => headDown(e, "c"));
    rowHead.addEventListener("mousedown", (e) => headDown(e, "r"));
    colHead.addEventListener("mousemove", (e) => headMove(e, "c"));
    rowHead.addEventListener("mousemove", (e) => headMove(e, "r"));
    colHead.addEventListener("dblclick", (e) => {
      if (VO) return;
      const pos = headPos(e, "c"), idx = colAt(pos);
      let edge = Math.abs(X[idx + 1] - pos) <= 4 ? idx : idx > 0 && Math.abs(pos - X[idx]) <= 4 ? idx - 1 : -1;
      if (edge < 0) return;
      const list = sel.mode === "cols" && edge >= sel.c1 && edge <= sel.c2 ? Array.from({ length: sel.c2 - sel.c1 + 1 }, (_, i) => sel.c1 + i) : [edge];
      begin("열 너비 맞춤"); snap(cur, "colMeta");
      for (const c of list) cur.colMeta.set(c, { ...(cur.colMeta.get(c) || {}), w: autoFit(c), hidden: undefined });
      end({ metaOnly: true }); layout();
    });
    colHead.addEventListener("contextmenu", (e) => { e.preventDefault(); if (VO) viewMenu(e.clientX, e.clientY); else colMenu(e.clientX, e.clientY); });
    rowHead.addEventListener("contextmenu", (e) => { e.preventDefault(); if (VO) viewMenu(e.clientX, e.clientY); else rowMenu(e.clientX, e.clientY); });
    corner.addEventListener("mousedown", (e) => { e.preventDefault(); if (editing) commitEdit(); setSel(0, 0, MAXR - 1, MAXC - 1, "all"); focusGrid(); });

    // =====================================================================
    // 메뉴
    // =====================================================================
    let menuEl = null;
    function closeMenu() { if (menuEl) { menuEl.remove(); menuEl = null; } }
    function menu(x, y, items) {
      closeMenu();
      const m = el("div", "fx-menu xs-menu");
      for (const it of items) {
        if (!it) { m.append(el("div", "fx-hr")); continue; }
        const [label, fn, key, dis] = it;
        const d = el("div", "fx-item" + (dis ? " dis" : "")); d.append(el("span", null, label)); if (key) d.append(el("span", "fx-key", key));
        d.onmousedown = (e) => e.preventDefault();
        d.onclick = () => { if (dis) return; closeMenu(); fn(); focusGrid(); };
        m.append(d);
      }
      document.body.append(m); menuEl = m;
      const r = m.getBoundingClientRect();
      m.style.left = Math.max(4, Math.min(x, window.innerWidth - r.width - 4)) + "px";
      m.style.top = Math.max(4, Math.min(y, window.innerHeight - r.height - 4)) + "px";
      return m;
    }
    const onDocDown = (e) => { if (menuEl && !menuEl.contains(e.target)) closeMenu(); if (popEl && !popEl.contains(e.target) && !e.target.closest(".xs-pop-btn")) closePop(); };
    document.addEventListener("mousedown", onDocDown, true);
    async function menuPaste() {
      let t = null;
      try { t = await navigator.clipboard.readText(); } catch {}
      if (t == null && clip) t = clip.text;
      if (t == null) { Fx.status("붙여넣기는 Ctrl+V 를 쓰세요"); return; }
      doPaste(t);
    }
    const nRows = () => { const [a, b] = rowsSel(); return b - a + 1; }, nCols = () => { const [a, b] = colsSel(); return b - a + 1; };
    // ---- AI로 만들기(공용 FxAI 창) — kind "table" ----
    function aiOpen() {
      if (!window.FxAI) { Fx.status("AI 기능을 읽지 못했습니다"); return; }
      FxAI.open(aiAdapter());
    }
    // VS Code 단축키(Ctrl+Shift+A)·명령 팔레트는 app.js 가 Fx.aiAdapter() 로 연다
    function aiAdapter() {
      if (editing) commitEdit();
      const g0 = { ...sel }, wr = () => workRange(g0);
      const selText = () => { const g = wr(), e = calc.ext(cur); const gg = { ...g, r2: Math.min(g.r2, Math.max(g.r1, e.mr)), c2: Math.min(g.c2, Math.max(g.c1, e.mc)) }; if ((gg.r2 - gg.r1 + 1) * (gg.c2 - gg.c1 + 1) > 200000) return ""; const t = tsvOf(gg); return t.replace(/[\t\r\n]/g, "") ? t : ""; };
      return {
        kind: "table",
        selection: selText,
        context: () => { const e = calc.ext(cur); if (e.mr < 0) return ""; const t = tsvOf({ r1: 0, c1: 0, r2: Math.min(e.mr, 3000), c2: Math.min(e.mc, 200) }); return (book.sheets.length > 1 ? `[시트 ${cur.name}]\n` : "") + t.slice(0, 60000); },
        canReplace: !!selText(),
        insert: (text, { replace } = {}) => {
          const rows = FxAI.rows(String(text || "")); if (!rows.length) return;
          const g = wr(), has = !!selText();
          // 바꾸기: 고른 범위를 비우고 왼쪽 위부터 · 넣기: 고른 범위가 비었으면 왼쪽 위부터, 차 있으면 그 바로 아래 행부터
          const r0 = replace || !has ? g.r1 : g.r2 + 1, c0 = g.c1;
          const R = rows.length, Cn = Math.max(...rows.map((r) => r.length));
          if (guard({ r1: r0, c1: c0, r2: r0 + R - 1, c2: c0 + Cn - 1 }) || (replace && guard(g))) return;
          begin(replace ? "AI로 바꾸기" : "AI로 넣기");
          if (replace) forCells(g, (r, c, k) => { const o = cur.cells.get(k); if (o && (o.v != null || o.f != null)) putCell(cur, k, o.s ? { v: null, s: o.s } : null); });
          // 여러 행·열의 새 표는 AI 가 A1 에서 시작한다고 보고 쓴 수식이라 놓는 자리만큼 옮긴다
          const shift = R >= 2 && Cn >= 2 && (r0 || c0);
          rows.forEach((row, i) => row.forEach((v, j) => { const r = r0 + i, c = c0 + j; if (r >= MAXR || c >= MAXC) return; const k = K(r, c); const cell = parseInput(v.trim(), cur.cells.get(k)); if (shift && cell && cell.f != null) { cell.f = C.moveRefs(cell.f, r0, c0); delete cell.fr; } putCell(cur, k, cell); }));
          end(); layout(); setSel(r0, c0, Math.min(MAXR - 1, r0 + R - 1), Math.min(MAXC - 1, c0 + Cn - 1)); ensureVisible(r0, c0); setTimeout(focusGrid, 0);   // 창이 닫힌 뒤 표로 초점(Ctrl+Z 바로 되게)
          Fx.status(`AI 결과 ${R}행 × ${Cn}열을 넣었습니다(Ctrl+Z 로 되돌리기)`);
        },
      };
    }
    // 뷰어 오른쪽 단추 메뉴 — 고치지 않는 것만
    function viewMenu(x, y) {
      menu(x, y, [
        ["복사", () => document.execCommand("copy") || doCopy(null, false), "Ctrl+C"],
        ["찾기…", () => openFind(false), "Ctrl+F"],
        [showF ? "값 보기" : "수식 보기", () => { showF = !showF; render(); }, "Ctrl+`"],
        ...(typeof Fx.exportPdf === "function" ? [null, ["PDF로 인쇄…", () => printDialog(), "Ctrl+P"]] : []),
      ]);
    }
    function cellMenu(x, y) {
      const inMerge = cur.merges.some((m) => m.r1 >= sel.r1 && m.r2 <= sel.r2 && m.c1 >= sel.c1 && m.c2 <= sel.c2);
      menu(x, y, [
        ["잘라내기", () => document.execCommand("cut") || doCopy(null, true), "Ctrl+X"],
        ["복사", () => document.execCommand("copy") || doCopy(null, false), "Ctrl+C"],
        ["붙여넣기", menuPaste, "Ctrl+V"],
        ["선택하여 붙여넣기…", pasteSpecial, "Ctrl+Alt+V", !clip],
        ...(book.kind !== "csv" ? [["빠른 분석", () => quickAnalysis(), "Ctrl+Q"]] : []),
        ...(window.FxSheetKeep && book.keep && pivotAt(cur, sel.ar, sel.ac) ? [null, ["피벗 표 필드…", () => pivotFields()], ["피벗 표 새로 고침", refreshPivots, "Alt+F5"]] : []),
        null,
        [`위에 행 ${nRows()}개 삽입`, () => insRows(false)], [`아래에 행 ${nRows()}개 삽입`, () => insRows(true)],
        [`왼쪽에 열 ${nCols()}개 삽입`, () => insCols(false)], [`오른쪽에 열 ${nCols()}개 삽입`, () => insCols(true)],
        [`행 ${nRows()}개 삭제`, delRows], [`열 ${nCols()}개 삭제`, delCols],
        null,
        ["내용 지우기", () => clearRange("content"), "Delete"],
        ["서식 지우기", () => clearRange("format"), null, !rich],
        null,
        ["오름차순 정렬", () => sortRange(false)], ["내림차순 정렬", () => sortRange(true)], ["사용자 지정 정렬…", sortDialog], [cur.filter ? "필터 해제" : "필터", toggleFilter, "Ctrl+Shift+L"],
        ...errMenuItems(),
        null,
        rich ? [inMerge ? "병합 해제" : "셀 병합", mergeToggle] : null,
        rich ? ["셀 서식…", cellFormatDialog, "Ctrl+1"] : book.kind !== "csv" ? ["표시 형식…", cellFormatDialog, "Ctrl+1"] : null,
        objOk ? ["그림 넣기…", insertImage] : null,
        ...(window.FxAI ? [null, [FxAI.menuLabel || "AI로 만들기…", aiOpen, "Ctrl+Shift+A"]] : []),
        ...(book.kind !== "csv" ? [null, [(cur.cells.get(K(sel.ar, sel.ac)) || {}).note ? "메모 편집…" : "새 메모…", editNote, "Shift+F2"], ...((cur.cells.get(K(sel.ar, sel.ac)) || {}).note ? [["메모 삭제", deleteNotes]] : []), ["하이퍼링크…", linkDialog, "Ctrl+K"], ...(tableAt(sel.ar, sel.ac) ? [["표: 범위로 변환", tableToRange]] : []), ["이름 정의…", nameManager, "Ctrl+F3"]] : []),
      ].filter((x, i, a) => x !== null || (a[i - 1] !== null && i > 0)));
    }
    function colMenu(x, y) {
      menu(x, y, [
        ["잘라내기", () => document.execCommand("cut") || doCopy(null, true), "Ctrl+X"], ["복사", () => document.execCommand("copy") || doCopy(null, false), "Ctrl+C"], ["붙여넣기", menuPaste, "Ctrl+V"], null,
        [`왼쪽에 열 ${nCols()}개 삽입`, () => insCols(false)], [`오른쪽에 열 ${nCols()}개 삽입`, () => insCols(true)], [`열 ${nCols()}개 삭제`, delCols], null,
        ["내용 지우기", () => clearRange("content")], ["열 숨기기", () => { const [a, b] = colsSel(); setSize("c", range(a, b), 0); }],
        ["숨긴 열 보이기", () => unhide("c")], ["너비 맞춤", () => { const [a, b] = colsSel(); begin("열 너비 맞춤"); snap(cur, "colMeta"); for (const c of range(a, b)) cur.colMeta.set(c, { ...(cur.colMeta.get(c) || {}), w: autoFit(c), hidden: undefined }); end({ metaOnly: true }); layout(); }],
      ]);
    }
    function rowMenu(x, y) {
      menu(x, y, [
        ["잘라내기", () => document.execCommand("cut") || doCopy(null, true), "Ctrl+X"], ["복사", () => document.execCommand("copy") || doCopy(null, false), "Ctrl+C"], ["붙여넣기", menuPaste, "Ctrl+V"], null,
        [`위에 행 ${nRows()}개 삽입`, () => insRows(false)], [`아래에 행 ${nRows()}개 삽입`, () => insRows(true)], [`행 ${nRows()}개 삭제`, delRows], null,
        ["내용 지우기", () => clearRange("content")], ["행 숨기기", () => { const [a, b] = rowsSel(); setSize("r", range(a, b), 0); }], ["숨긴 행 보이기", () => unhide("r")],
      ]);
    }
    const range = (a, b) => Array.from({ length: b - a + 1 }, (_, i) => a + i);
    function unhide(axis) {
      const M = axis === "c" ? cur.colMeta : cur.rowMeta, [a, b] = axis === "c" ? [Math.max(0, sel.c1 - 1), sel.c2 + 1] : [Math.max(0, sel.r1 - 1), sel.r2 + 1];
      begin(axis === "c" ? "열 보이기" : "행 보이기"); snap(cur, axis === "c" ? "colMeta" : "rowMeta");
      for (const [i, m] of [...M]) if (m.hidden && (i >= a && i <= b || sel.mode === "all")) { const n = { ...m }; delete n.hidden; M.set(i, n); }
      end({ metaOnly: true }); layout();
    }

    // =====================================================================
    // 도구 줄
    // =====================================================================
    const tools = {};
    const ICON = {
      undo: '<path d="M7 5L3 9l4 4M3 9h9a4 4 0 010 8h-2" fill="none" stroke="currentColor" stroke-width="1.6" stroke-linecap="round" stroke-linejoin="round"/>',
      redo: '<path d="M13 5l4 4-4 4M17 9H8a4 4 0 000 8h2" fill="none" stroke="currentColor" stroke-width="1.6" stroke-linecap="round" stroke-linejoin="round"/>',
      left: '<path d="M3 5h14M3 9h9M3 13h14M3 17h9" stroke="currentColor" stroke-width="1.6"/>',
      center: '<path d="M3 5h14M5.5 9h9M3 13h14M5.5 17h9" stroke="currentColor" stroke-width="1.6"/>',
      right: '<path d="M3 5h14M8 9h9M3 13h14M8 17h9" stroke="currentColor" stroke-width="1.6"/>',
      wrap: '<path d="M3 5h14M3 10h11a2.5 2.5 0 010 5H10m0 0l2-2m-2 2l2 2M3 15h4" fill="none" stroke="currentColor" stroke-width="1.6" stroke-linecap="round"/>',
      border: '<rect x="3.5" y="3.5" width="13" height="13" fill="none" stroke="currentColor" stroke-width="1.5"/><path d="M10 3.5v13M3.5 10h13" stroke="currentColor" stroke-width="1" stroke-dasharray="1.5 1.5"/>',
      merge: '<rect x="2.5" y="4.5" width="15" height="11" fill="none" stroke="currentColor" stroke-width="1.4"/><path d="M6 10h8M6 10l2-2M6 10l2 2M14 10l-2-2M14 10l-2 2" fill="none" stroke="currentColor" stroke-width="1.3"/>',
      fill: '<path d="M5 9l5-5 5 5-5 5z" fill="none" stroke="currentColor" stroke-width="1.5" stroke-linejoin="round"/><path d="M15.5 11.5s1.5 1.8 1.5 2.7a1.5 1.5 0 01-3 0c0-.9 1.5-2.7 1.5-2.7z" fill="currentColor"/>',
      image: '<rect x="3" y="4" width="14" height="12" rx="1.5" fill="none" stroke="currentColor" stroke-width="1.5"/><circle cx="7.5" cy="8.5" r="1.4" fill="currentColor"/><path d="M4 15l4.5-4.5 3 3 2-2L17 15" fill="none" stroke="currentColor" stroke-width="1.4"/>',
      rowIns: '<rect x="3" y="3.5" width="14" height="5" fill="none" stroke="currentColor" stroke-width="1.3"/><rect x="3" y="11.5" width="14" height="5" fill="none" stroke="currentColor" stroke-width="1.3"/><path d="M10 7.5v5M7.5 10h5" stroke="currentColor" stroke-width="1.6"/>',
      colIns: '<rect x="3.5" y="3" width="5" height="14" fill="none" stroke="currentColor" stroke-width="1.3"/><rect x="11.5" y="3" width="5" height="14" fill="none" stroke="currentColor" stroke-width="1.3"/><path d="M10 7.5v5M7.5 10h5" stroke="currentColor" stroke-width="1.6"/>',
      del: '<path d="M5 6h10M8 6V4.5h4V6M6.5 6l.7 10h5.6l.7-10" fill="none" stroke="currentColor" stroke-width="1.4" stroke-linejoin="round"/>',
      paint: '<path d="M4 3.5h10v4H4zM14 5.5h2v4.5h-6.5v2.5" fill="none" stroke="currentColor" stroke-width="1.4"/><rect x="8" y="12.5" width="3" height="5" rx=".8" fill="currentColor"/>',
      vtop: '<path d="M3 3.5h14M10 7v10M7 10l3-3 3 3" fill="none" stroke="currentColor" stroke-width="1.6"/>',
      vmid: '<path d="M3 10h14M10 2.5v5M10 12.5v5M7.5 5l2.5 2.5L12.5 5M7.5 15l2.5-2.5 2.5 2.5" fill="none" stroke="currentColor" stroke-width="1.5"/>',
      vbot: '<path d="M3 16.5h14M10 3v10M7 10l3 3 3-3" fill="none" stroke="currentColor" stroke-width="1.6"/>',
      sort: '<path d="M6 3v13M3.5 13.5L6 16l2.5-2.5" fill="none" stroke="currentColor" stroke-width="1.5"/><text x="10" y="9" font-size="7" font-family="sans-serif" fill="currentColor">가</text><text x="10" y="17" font-size="7" font-family="sans-serif" fill="currentColor">하</text>',
      filter: '<path d="M3 4h14l-5.5 6.5V16l-3 1.5v-7z" fill="none" stroke="currentColor" stroke-width="1.5" stroke-linejoin="round"/>',
      find: '<circle cx="8.5" cy="8.5" r="5" fill="none" stroke="currentColor" stroke-width="1.6"/><path d="M12.3 12.3L17 17" stroke="currentColor" stroke-width="1.8" stroke-linecap="round"/>',
      freeze: '<rect x="3" y="3" width="14" height="14" fill="none" stroke="currentColor" stroke-width="1.3"/><path d="M3 7.5h14M7.5 3v14" stroke="currentColor" stroke-width="2"/>',
      chart: '<path d="M3 17h14" stroke="currentColor" stroke-width="1.4"/><rect x="4.5" y="9" width="3" height="7" fill="currentColor"/><rect x="9" y="5" width="3" height="11" fill="currentColor" opacity=".75"/><rect x="13.5" y="11" width="3" height="5" fill="currentColor" opacity=".5"/>',
      shape: '<rect x="2.5" y="8" width="8" height="8" fill="none" stroke="currentColor" stroke-width="1.4"/><circle cx="13" cy="7" r="4.5" fill="none" stroke="currentColor" stroke-width="1.4"/>',
      pen: '<path d="M4 16l1-4 8-8 3 3-8 8z" fill="none" stroke="currentColor" stroke-width="1.4" stroke-linejoin="round"/>',
      lw: '<path d="M3 5h14" stroke="currentColor" stroke-width="1"/><path d="M3 10h14" stroke="currentColor" stroke-width="2"/><path d="M3 15.5h14" stroke="currentColor" stroke-width="3"/>',
      rotate: '<path d="M15.5 8A6 6 0 104 11" fill="none" stroke="currentColor" stroke-width="1.6" stroke-linecap="round"/><path d="M16.5 3.5V8.5h-5" fill="none" stroke="currentColor" stroke-width="1.6" stroke-linejoin="round"/>',
    };
    const svg = (k) => `<svg width="18" height="18" viewBox="0 0 20 20">${ICON[k]}</svg>`;
    const group = () => { const g = el("div", "fx-group"); bar.append(g); return g; };
    const tb = (g, html, title, fn, cls) => {
      const b = el("button", "fx-btn" + (cls ? " " + cls : "")); b.innerHTML = html; b.title = title;
      b.onmousedown = (e) => e.preventDefault();
      b.onclick = (e) => { fn(e, b); if (!popEl) focusGrid(); };
      g.append(b); return b;
    };
    let popEl = null;
    function closePop() { if (popEl) { popEl.remove(); popEl = null; } }
    function pop(btn, node) {
      closePop(); const m = el("div", "fx-menu xs-pop"); m.append(node); document.body.append(m); popEl = m;
      const r = btn.getBoundingClientRect(); m.style.left = Math.min(r.left, window.innerWidth - m.offsetWidth - 4) + "px"; m.style.top = r.bottom + 4 + "px";
      return m;
    }
    // 색 판은 공용(lib/fxshape.js) — onPick("RRGGBB" | null)
    function colorPop(btn, onPick, noneLabel) {
      pop(btn, window.FxShape.swatches((h) => { closePop(); onPick(h ? h.slice(1).toUpperCase() : null); focusGrid(); }, { none: noneLabel }));
    }
    // =====================================================================
    // 더 많은 엑셀 기능: 연속 영역 · 자동 합계 · 정렬 · 자동 필터 · 서식 복사 · 찾기/바꾸기 · 틀 고정 · 셀 서식 · 시트 복제/색
    // =====================================================================
    // 둘레에 값이 있는 동안 넓히기(엑셀 Ctrl+* 영역)
    function region(r, c) {
      let g = { r1: r, c1: c, r2: r, c2: c }, ch = true, n = 0;
      const any = (r1, c1, r2, c2) => { for (let i = Math.max(0, r1); i <= r2; i++) for (let j = Math.max(0, c1); j <= c2; j++) if (filled(i, j)) return true; return false; };
      while (ch && n++ < 400) {
        ch = false;
        if (g.r1 > 0 && any(g.r1 - 1, g.c1 - 1, g.r1 - 1, g.c2 + 1)) { g.r1--; ch = true; }
        if (any(g.r2 + 1, g.c1 - 1, g.r2 + 1, g.c2 + 1)) { g.r2++; ch = true; }
        if (g.c1 > 0 && any(g.r1, g.c1 - 1, g.r2, g.c1 - 1)) { g.c1--; ch = true; }
        if (any(g.r1, g.c2 + 1, g.r2, g.c2 + 1)) { g.c2++; ch = true; }
      }
      return g;
    }
    const isNum = (r, c) => { const x = cur.cells.get(K(r, c)); if (!x) return false; const v = x.f != null ? calc.value(cur, r, c) : calc.plain(x); return typeof v === "number"; };
    // Σ 자동 합계
    function autoSum(fn = "SUM") {
      if (editing) commitEdit();
      if (single()) {
        const r = sel.ar, c = sel.ac; let g = null;
        if (r > 0 && isNum(r - 1, c)) { let a = r - 1; while (a > 0 && isNum(a - 1, c)) a--; g = { r1: a, c1: c, r2: r - 1, c2: c }; }
        else if (c > 0 && isNum(r, c - 1)) { let a = c - 1; while (a > 0 && isNum(r, a - 1)) a--; g = { r1: r, c1: a, r2: r, c2: c - 1 }; }
        startEdit("enter", g ? `=${fn}(${rangeName(g)})` : `=${fn}()`);
        if (!g) { const n = ed.value.length - 1; ed.setSelectionRange(n, n); }
        return;
      }
      const g = workRange(), e = calc.ext(cur), r2 = Math.min(g.r2, Math.max(g.r1, e.mr));
      begin("자동 합계");
      for (let c = g.c1; c <= Math.min(g.c2, e.mc); c++) {
        let last = r2; if (!filled(last, c) && last > g.r1) { /* 마지막 행이 비었으면 거기에 */ } else last = r2 + 1;
        const top = g.r1, bot = last === r2 ? r2 - 1 : r2;
        if (bot < top) continue;
        putCell(cur, K(last, c), { v: null, f: `${fn}(${rangeName({ r1: top, c1: c, r2: bot, c2: c })})`, s: (cur.cells.get(K(last, c)) || {}).s });
      }
      end(); layout();
    }
    // 정렬: 고른 범위(한 칸이면 연속 영역)를 지금 열 기준으로
    function sortRange(desc) {
      if (editing) commitEdit();
      if (multi.length) { msgBox("이 명령은 여러 범위 선택에 사용할 수 없습니다."); return; }
      if (cur.protect && !cur.protect.sort && guard()) return;
      let g = single() ? region(sel.ar, sel.ac) : workRange();
      const e = calc.ext(cur); g = { ...g, r2: Math.min(g.r2, e.mr), c2: Math.min(g.c2, e.mc) };
      if (g.r2 <= g.r1) return;
      if (cur.merges.some((m) => m.r2 >= g.r1 && m.r1 <= g.r2 && m.c2 >= g.c1 && m.c1 <= g.c2)) { Fx.status("병합된 칸이 있으면 정렬할 수 없습니다"); return; }
      const key = Math.min(Math.max(sel.ac, g.c1), g.c2);
      // 머리글: 첫 행이 모두 글자이고 둘째 행 기준 칸이 숫자이거나, 첫 행이 굵으면
      const fr = cur.cells.get(K(g.r1, key)), bold = fr && fr.s && fr.s.font && fr.s.font.bold;
      let head = !!bold || (single() && [...Array(g.c2 - g.c1 + 1)].every((_, j) => { const v = calc.value(cur, g.r1, g.c1 + j); return v == null || typeof v === "string"; }) && isNum(g.r1 + 1, key));
      if (cur.filter && cur.filter.r === g.r1) head = true;
      const r1 = head ? g.r1 + 1 : g.r1;
      const rows = [];
      for (let r = r1; r <= g.r2; r++) { const v = calc.value(cur, r, key); const cells = []; for (let c = g.c1; c <= g.c2; c++) cells.push(cur.cells.get(K(r, c))); rows.push({ r, v, cells }); }
      const rank = (v) => (v == null || v === "" ? 3 : typeof v === "number" ? 0 : typeof v === "string" ? 1 : 2);
      rows.sort((a, b) => {
        const ra = rank(a.v), rb = rank(b.v);
        if (ra === 3 || rb === 3) return ra - rb;   // 빈칸은 늘 끝
        let d = ra - rb || (ra === 0 ? a.v - b.v : ra === 1 ? a.v.localeCompare(b.v, "ko", { sensitivity: "base", numeric: true }) : +a.v - +b.v);
        return desc ? -d : d;
      });
      begin(desc ? "내림차순 정렬" : "오름차순 정렬");
      rows.forEach((row, i) => {
        const r = r1 + i;
        row.cells.forEach((cell, j) => {
          let n = cell ? { ...cell } : null;
          if (n && n.f != null && r !== row.r) { n.f = C.moveRefs(n.f, r - row.r, 0); delete n.fr; }
          putCell(cur, K(r, g.c1 + j), n);
        });
      });
      end();
      setSel(g.r1, g.c1, g.r2, g.c2);
    }
    // ---- 자동 필터 ----
    function toggleFilter() {
      if (editing) commitEdit();
      begin(cur.filter ? "필터 해제" : "필터"); snap(cur, "filter rowMeta");
      if (cur.filter) { cur.filter = null; for (const [r, m] of [...cur.rowMeta]) if (m.fh) { const n = { ...m }; delete n.fh; cur.rowMeta.set(r, n); } }
      else { const g = single() ? region(sel.ar, sel.ac) : workRange(); const e = calc.ext(cur); cur.filter = { r: g.r1, r2: Math.max(g.r1, Math.min(g.r2, e.mr)), c1: g.c1, c2: Math.min(g.c2, Math.max(g.c1, e.mc)), crit: new Map() }; }
      end({ metaOnly: true }); layout();
    }
    // 필터 범위 끝 행: 처음 범위(autoFilter ref) + 바로 아래에 이어 붙인 행(Excel 처럼 다시 적용할 때 늘어남). 범위 밖 빈 행은 숨기지 않는다
    function fEnd(sh, f) {
      const e = calc.ext(sh); let r2 = f.r2 == null ? e.mr : Math.min(f.r2, e.mr);
      const has = (r) => { for (let c = f.c1; c <= f.c2; c++) { const x = sh.cells.get(K(r, c)); if (x && (x.v != null && x.v !== "" || x.f != null)) return true; } return false; };
      while (r2 < e.mr && has(r2 + 1)) r2++;
      return Math.max(r2, f.r);
    }
    function applyFilter() {
      const f = cur.filter, e = calc.ext(cur), ctx = new Map(), fe = fEnd(cur, f);
      for (const [c, crit] of f.crit) ctx.set(c, critCtx(cur, f, c, crit));
      for (let r = f.r + 1; r <= Math.max(fe, e.mr); r++) {
        let hide = false;
        if (r <= fe)
        for (const [c, crit] of f.crit) if (!critMatch(cur, crit, r, c, ctx.get(c))) { hide = true; break; }
        const m = cur.rowMeta.get(r) || {};
        if (!!m.fh !== hide) { const n = { ...m }; if (hide) n.fh = true; else delete n.fh; if (Object.keys(n).length) cur.rowMeta.set(r, n); else cur.rowMeta.delete(r); }
      }
    }
    function filterMenu(c, x, y) {
      const f = cur.filter, vals = new Map();
      const fe = fEnd(cur, f);
      for (let r = f.r + 1; r <= fe; r++) { const t = textAt(cur, r, c); vals.set(t, (vals.get(t) || 0) + 1); }
      const list = [...vals.keys()].sort((a, b) => (a === "" ? 1 : b === "" ? -1 : a.localeCompare(b, "ko", { numeric: true })));
      const cr0 = f.crit.get(c), on = new Set(cr0 instanceof Set ? cr0 : list);
      const isNum = list.length && [...Array(Math.min(50, fe - f.r))].some((_, i) => typeof calc.value(cur, f.r + 1 + i, c) === "number");
      const box = el("div", "xs-filter");
      const item = (l, fn) => { const d = el("div", "fx-item", l); d.onmousedown = (ev) => ev.preventDefault(); d.onclick = () => { closePop(); fn(); }; return d; };
      box.append(item("오름차순 정렬", () => { setSel(f.r, c, f.r, c); sortRange(false); }), item("내림차순 정렬", () => { setSel(f.r, c, f.r, c); sortRange(true); }), item("사용자 지정 정렬…", () => { setSel(f.r, c, f.r, c); sortDialog(); }), el("div", "fx-hr"));
      if (f.crit.has(c)) box.append(item(`"${textAt(cur, f.r, c) || colName(c)}"에서 필터 해제`, () => setCrit(c, null)));
      const sub = el("div", "xs-fsub"), sh2 = (l, fn) => { const d = item(l, fn); d.classList.add("xs-fsubi"); return d; };
      const isDate = isNum && [...Array(Math.min(50, fe - f.r))].some((_, i) => { const r = f.r + 1 + i, v = calc.value(cur, r, c); return typeof v === "number" && nfCat(((styleOf(cur, r, c, cur.cells.get(K(r, c))) || {}).numFmt) || "General") === "date"; });
      try { colorFilterMenu(c, box, item); } catch (er) { Fx.L("색 필터 목록 실패 " + er); }
      if (isDate) dateFilterMenu(c, box, item);
      else if (isNum) sub.append(el("b", null, "숫자 필터"), sh2("같음…", () => customFilter(c)), sh2("보다 큼…", () => customFilter(c)), sh2("상위 10…", () => customFilter(c, "top")), sh2("평균 초과", () => setCrit(c, { kind: "avg", above: true })), sh2("평균 미만", () => setCrit(c, { kind: "avg", above: false })), sh2("사용자 지정 필터…", () => customFilter(c)));
      else sub.append(el("b", null, "텍스트 필터"), sh2("시작 문자…", () => customFilter(c)), sh2("포함…", () => customFilter(c)), sh2("사용자 지정 필터…", () => customFilter(c)));
      box.append(sub, el("div", "fx-hr"));
      const q = el("input", "fx-input xs-fq"); q.placeholder = "검색";
      const lb = el("div", "xs-flist");
      const all = el("label", "xs-fall"); const ca = el("input"); ca.type = "checkbox"; all.append(ca, el("span", null, "(모두 선택)"));
      const rows = [];
      const draw = () => {
        lb.innerHTML = ""; const k = q.value.trim().toLowerCase();
        for (const v of list) { if (k && !v.toLowerCase().includes(k)) continue; const l = el("label"); const cb = el("input"); cb.type = "checkbox"; cb.checked = on.has(v); cb.onchange = () => { cb.checked ? on.add(v) : on.delete(v); sync(); }; l.append(cb, el("span", null, v === "" ? "(빈 칸)" : v)); lb.append(l); }
        sync();
      };
      const sync = () => { ca.checked = list.every((v) => on.has(v)); };
      ca.onchange = () => { if (ca.checked) list.forEach((v) => on.add(v)); else on.clear(); draw(); };
      q.oninput = draw;
      const btns = el("div", "xs-fbtns");
      const okb = el("button", "fx-btn fx-primary", "확인"), nob = el("button", "fx-btn", "취소");
      okb.onclick = () => { closePop(); begin("필터"); snap(cur, "filter rowMeta"); cur.filter = { ...f, crit: new Map(f.crit) }; if (on.size === list.length) cur.filter.crit.delete(c); else cur.filter.crit.set(c, new Set(on)); applyFilter(); end({ metaOnly: true }); layout(); focusGrid(); };
      nob.onclick = () => { closePop(); focusGrid(); };
      btns.append(nob, okb);
      box.append(q, all, lb, btns); draw();
      pop(fake(x, y), box); q.focus();
    }
    space.addEventListener("mousedown", (e) => {
      const b = e.target.closest(".xs-fbtn"); if (!b) return;
      e.preventDefault(); e.stopPropagation(); if (VO) return voMsg(); const r = b.getBoundingClientRect(); filterMenu(+b.dataset.fc, r.left, r.bottom + 2);
    }, true);
    // ---- 서식 복사(붓) ----
    var painter = null;
    function startPainter(sticky) {
      if (painter) { painter = null; gridBox.classList.remove("painting"); if (tools.paint) tools.paint.classList.remove("on"); return; }
      const g = workRange(), rows = [];
      for (let r = g.r1; r <= Math.min(g.r2, g.r1 + 200); r++) { const row = []; for (let c = g.c1; c <= Math.min(g.c2, g.c1 + 100); c++) row.push((cur.cells.get(K(r, c)) || {}).s || null); rows.push(row); }
      painter = { rows, sticky }; gridBox.classList.add("painting"); if (tools.paint) tools.paint.classList.add("on");
      Fx.status("서식을 붙일 칸을 고르세요 (Esc 취소)");
    }
    function applyPainter() {
      if (!painter) return;
      const g = workRange(), R = painter.rows.length, Cn = painter.rows[0].length;
      const tg = single() ? { r1: g.r1, c1: g.c1, r2: g.r1 + R - 1, c2: g.c1 + Cn - 1 } : g;
      begin("서식 복사");
      forRange(tg, (r, c, k) => { const s = painter.rows[(r - tg.r1) % R][(c - tg.c1) % Cn]; const o = cur.cells.get(k); const n = o ? { ...o } : { v: null }; if (s) n.s = s; else delete n.s; putCell(cur, k, n); });
      end();
      if (!painter.sticky) { startPainter(); Fx.status("서식을 붙였습니다"); }
    }
    // ---- 찾기 · 바꾸기 ----
    var findBox = null;
    function openFind(replace) {
      if (VO) replace = false;   // 뷰어: 찾기만
      if (editing) commitEdit();
      if (!findBox) {
        findBox = el("div", "xs-find");
        findBox.innerHTML = `<div class="xs-frow"><input class="fx-input xs-ff" placeholder="찾을 내용"><button class="fx-btn" data-a="prev" title="이전 (Shift+Enter)">▲</button><button class="fx-btn" data-a="next" title="다음 (Enter)">▼</button><button class="fx-btn" data-a="all">모두 찾기</button><button class="fx-btn" data-a="x" title="닫기 (Esc)">✕</button></div>
          <div class="xs-frow xs-rrow"><input class="fx-input xs-fr" placeholder="바꿀 내용"><button class="fx-btn" data-a="rep">바꾸기</button><button class="fx-btn" data-a="repall">모두 바꾸기</button></div>
          <div class="xs-frow xs-fopt"><label><input type="checkbox" class="xs-fcase">대/소문자 구분</label><label><input type="checkbox" class="xs-fwhole">전체 셀 내용 일치</label><label><input type="checkbox" class="xs-fbook">통합 문서 전체</label><label><input type="checkbox" class="xs-fsel">선택 영역에서만</label><label>찾는 위치 <select class="fx-select xs-flook"><option value="f">수식</option><option value="v">값</option><option value="n">메모</option></select></label><span class="xs-fmsg"></span></div>
          <div class="xs-fres" style="display:none"></div>`;
        gridBox.append(findBox);
        findBox.addEventListener("mousedown", (e) => e.stopPropagation());
        findBox.addEventListener("keydown", (e) => {
          e.stopPropagation();
          if (e.key === "Escape") { closeFind(); return; }
          if (e.key === "Enter") { e.preventDefault(); if (e.target.classList.contains("xs-fr")) doReplace(false); else findNext(e.shiftKey ? -1 : 1); }
        });
        findBox.addEventListener("click", (e) => {
          const a = e.target.dataset && e.target.dataset.a; if (!a) return;
          if (a === "next") findNext(1); else if (a === "prev") findNext(-1); else if (a === "all") findAll(); else if (a === "x") closeFind(); else if (a === "rep") doReplace(false); else if (a === "repall") doReplace(true);
        });
      }
      findBox.classList.toggle("rep", !!replace); findBox.style.display = "";
      { const many = !single() || multi.length; findBox.querySelector(".xs-fsel").checked = !!many; findScope = many ? selRanges() : null; findBox.querySelector(".xs-fres").style.display = "none"; }
      findBox.querySelector(".xs-fsel").onchange = (e) => { findScope = e.target.checked ? (findScope || selRanges()) : null; };
      const f = findBox.querySelector(".xs-ff"); f.focus(); f.select();
    }
    let findScope = null;
    function closeFind() { if (findBox) findBox.style.display = "none"; focusGrid(); }
    const fopt = () => ({ q: findBox.querySelector(".xs-ff").value, r: findBox.querySelector(".xs-fr").value, cs: findBox.querySelector(".xs-fcase").checked, whole: findBox.querySelector(".xs-fwhole").checked, all: findBox.querySelector(".xs-fbook").checked, look: findBox.querySelector(".xs-flook").value, scope: findBox.querySelector(".xs-fsel").checked ? findScope : null });
    const fmsg = (t) => { findBox.querySelector(".xs-fmsg").textContent = t; };
    function matcher(o) {
      if (!o.q) return null;
      const esc2 = o.q.replace(/[.+^${}()|[\]\\]/g, "\\$&").replace(/\*/g, ".*").replace(/\?/g, ".");
      return new RegExp(o.whole ? "^" + esc2 + "$" : esc2, o.cs ? "g" : "gi");
    }
    function hits(sh, re, o = fopt()) {
      const out = [], look = o.look || "f", sc = o.scope && sh === cur ? o.scope : null;
      for (const [k, cell] of sh.cells) {
        const r = KR(k), c = KC(k);
        if (sc && !sc.some((g) => r >= g.r1 && r <= g.r2 && c >= g.c1 && c <= g.c2)) continue;
        let ok;
        if (look === "n") { if (!cell.note) continue; re.lastIndex = 0; ok = re.test(cell.note); }
        else {
          if (cell.v == null && cell.f == null) continue;
          // 수식: 수식이 있으면 수식 글자에서, 없으면 값에서 / 값: 보이는 값에서만
          const t = look === "f" && cell.f != null ? "=" + cell.f : textAt(sh, r, c);
          re.lastIndex = 0; ok = re.test(t);
        }
        re.lastIndex = 0;
        if (ok) out.push({ sh, r, c, k });
      }
      return out.sort((x, y) => x.r - y.r || x.c - y.c);
    }
    function findNext(dir) {
      const o = fopt(), re = matcher(o); if (!re) return;
      const sheets = o.all ? book.sheets.filter((s) => !s.hidden) : [cur];
      let list = [];
      for (const sh of sheets) list = list.concat(hits(sh, re));
      if (!list.length) { fmsg("찾지 못했습니다"); return; }
      const si = sheets.indexOf(cur), key = (h) => [sheets.indexOf(h.sh), h.r, h.c];
      const me = [si, sel.ar, sel.ac];
      const cmp = (a, b) => a[0] - b[0] || a[1] - b[1] || a[2] - b[2];
      let h = dir > 0 ? list.find((x) => cmp(key(x), me) > 0) || list[0] : [...list].reverse().find((x) => cmp(key(x), me) < 0) || list[list.length - 1];
      if (h.sh !== cur) switchSheet(h.sh);
      setSel(h.r, h.c, h.r, h.c); ensureVisible(h.r, h.c);
      fmsg(`${list.indexOf(h) + 1} / ${list.length}`);
    }
    function findAll() {
      const o = fopt(), re = matcher(o); if (!re) return;
      const sheets = o.all ? book.sheets.filter((s) => !s.hidden) : [cur];
      let list = []; for (const sh of sheets) list = list.concat(hits(sh, re, o));
      const box = findBox.querySelector(".xs-fres");
      if (!list.length) { fmsg("찾지 못했습니다"); box.style.display = "none"; return; }
      box.innerHTML = `<div class="xs-fresh"><span>시트</span><span>셀</span><span>값</span><span>수식</span></div>`;
      for (const h of list.slice(0, 2000)) {
        const cell = h.sh.cells.get(h.k), d = el("div", "xs-fresr");
        d.append(el("span", null, h.sh.name), el("span", null, "$" + colName(h.c) + "$" + (h.r + 1)), el("span", null, o.look === "n" ? cell.note : textAt(h.sh, h.r, h.c)), el("span", null, cell.f != null ? "=" + cell.f : ""));
        d.onclick = () => { if (h.sh !== cur) switchSheet(h.sh); setSel(h.r, h.c, h.r, h.c); ensureVisible(h.r, h.c); for (const x of box.querySelectorAll(".on")) x.classList.remove("on"); d.classList.add("on"); };
        box.append(d);
      }
      box.style.display = "";
      // 현재 시트에서 찾은 칸은 모두 고른 상태로(엑셀: 목록에서 Ctrl+A)
      const mine = list.filter((h) => h.sh === cur).slice(0, 1000);
      if (mine.length) { const f0 = mine[0]; multi = mine.slice(1).map((h) => ({ r1: h.r, c1: h.c, r2: h.r, c2: h.c, ar: h.r, ac: h.c, er: h.r, ec: h.c, mode: "cells" })); setSel(f0.r, f0.c, f0.r, f0.c, "cells", true); ensureVisible(f0.r, f0.c); }
      fmsg(`${list.length}개 셀을 찾았습니다`);
    }
    function doReplace(all) {
      if (VO) return voMsg();
      return doReplace0(all);
    }
    function doReplace0(all) {
      const o = fopt(), re = matcher(o); if (!re) return;
      const one = (sh, k) => {
        const cell = sh.cells.get(k); const raw = cell.f != null ? "=" + cell.f : (book.kind === "csv" ? String(cell.v ?? "") : rawText(cell).replace(/^'/, ""));
        re.lastIndex = 0; if (!re.test(raw)) return false; re.lastIndex = 0;
        const nt = o.whole ? o.r : raw.replace(re, o.r.replace(/\$/g, "$$$$"));
        if (nt === raw) return false;
        const prev = cur; cur = sh; const nc = parseInput(nt, cell); cur = prev;
        putCell(sh, k, nc); return true;
      };
      if (!all) {
        const k = K(sel.ar, sel.ac), cell = cur.cells.get(k);
        begin("바꾸기"); const did = cell && one(cur, k); end();
        findNext(1); if (did) fmsg("바꿨습니다"); return;
      }
      begin("모두 바꾸기"); let n = 0;
      for (const sh of o.all ? book.sheets : [cur]) for (const h of hits(sh, re, { ...o, look: o.look === "n" ? "f" : o.look })) if (one(sh, h.k)) n++;
      end(); fmsg(n ? `${n}곳 바꿈` : "바꿀 것이 없습니다"); Fx.status(n ? `${n}곳 바꿈` : "");
    }
    // ---- 틀 고정 ----
    function setFreeze(r, c) {
      if (editing) commitEdit();
      begin(r || c ? "틀 고정" : "틀 고정 취소"); snap(cur, "freeze");
      cur.freeze = r || c ? { r, c } : null; cur.split = null; spAct = { top: false, left: false };
      end({ metaOnly: true });
      scroller.scrollTop = 0; scroller.scrollLeft = 0; layout(); placeEd();
    }
    // ---- 창 나누기(현재 칸 위·왼쪽에서 나눔, 위·왼쪽 창은 따로 굴림) ----
    function setSplit(on, py, px) {
      if (editing) commitEdit();
      const st = scroller.scrollTop, sl = scroller.scrollLeft;
      const top = rowAt(st), left = colAt(sl);
      // 위치를 안 주면 현재 칸의 화면 위치(위·왼쪽 가장자리)에서 나눈다
      if (on && py == null) { py = Math.max(0, Y[sel.ar] - Y[top]); px = Math.max(0, X[sel.ac] - X[left]); }
      if (on && !py && !px) { Fx.status("창을 나누려면 화면 맨 위·맨 왼쪽이 아닌 칸을 고르세요"); return; }
      const br = on ? rowAt(Y[top] + (py || 0)) : 0, bc = on ? colAt(X[left] + (px || 0)) : 0;
      begin(on ? "창 나누기" : "창 나누기 해제"); snap(cur, "freeze split");
      cur.freeze = on ? { r: py ? 1 : 0, c: px ? 1 : 0, split: true, py: Math.round(py || 0), px: Math.round(px || 0) } : null; cur.split = on ? { tr: top, lc: left } : null; spAct = { top: false, left: false };
      end({ metaOnly: true });
      layout(); scroller.scrollTop = on ? Y[br] : Y[top]; scroller.scrollLeft = on ? X[bc] : X[left]; placeEd(); render();
    }
    // 나누기 경계선(끌어서 옮기기 · 두 번 눌러 없애기 · 가장자리로 끌면 없어짐)
    const splitH = el("div", "xs-splith"), splitV = el("div", "xs-splitv");
    splitH.title = splitV.title = "끌어서 나누기 위치 바꾸기 (두 번 누르면 없앰)";
    gridBox.append(splitH, splitV);
    function drawSplitBars() {
      const f = FZ(), on = !!f.split, b = scroller.getBoundingClientRect(), g = gridBox.getBoundingClientRect();
      splitH.style.display = on && f.r ? "" : "none"; splitV.style.display = on && f.c ? "" : "none";
      if (!on) return;
      const top = b.top - g.top, left = b.left - g.left;
      Object.assign(splitH.style, { top: top + FH() * Z - 2 + "px", left: left + "px", width: scroller.clientWidth * Z + "px" });
      Object.assign(splitV.style, { left: left + FW() * Z - 2 + "px", top: top + "px", height: scroller.clientHeight * Z + "px" });
    }
    for (const [bar, axis] of [[splitH, "r"], [splitV, "c"]]) {
      bar.addEventListener("mousedown", (e) => {
        e.preventDefault(); e.stopPropagation(); if (editing) commitEdit();
        const b = scroller.getBoundingClientRect(), g = gridBox.getBoundingClientRect(), max = axis === "r" ? scroller.clientHeight - 10 : scroller.clientWidth - 10;
        const mv = (ev) => { const v = axis === "r" ? (ev.clientY - b.top) / Z : (ev.clientX - b.left) / Z; const p = Math.max(0, Math.min(max, v)); if (axis === "r") bar.style.top = b.top - g.top + p * Z - 2 + "px"; else bar.style.left = b.left - g.left + p * Z - 2 + "px"; bar._p = p; };
        const up = () => {
          document.removeEventListener("mousemove", mv); document.removeEventListener("mouseup", up);
          if (bar._p == null) return; const p = Math.round(bar._p); bar._p = null; moveSplit(axis, p < 8 ? 0 : p);
        };
        document.addEventListener("mousemove", mv); document.addEventListener("mouseup", up);
      });
      bar.addEventListener("dblclick", (e) => { e.preventDefault(); moveSplit(axis, 0); });
    }
    function moveSplit(axis, p) {
      const f = FZ(); if (!f.split) return;
      const n = { ...f }; if (axis === "r") { n.py = p; n.r = p ? 1 : 0; } else { n.px = p; n.c = p ? 1 : 0; }
      begin(p ? "창 나누기 조정" : "창 나누기 해제"); snap(cur, "freeze split");
      const st = scroller.scrollTop, sl = scroller.scrollLeft;
      cur.freeze = n.r || n.c ? n : null; if (!cur.freeze) cur.split = null;
      end({ metaOnly: true }); layout(); scroller.scrollTop = st; scroller.scrollLeft = sl; placeEd(); render();
    }
    // 나눈 위·왼쪽 창 위에서 굴리면 그 창만 움직인다
    scroller.addEventListener("wheel", (e) => {
      const sp = SP(); if (!sp) return;
      const inT = paneTop.contains(e.target) && !paneCorner.contains(e.target), inL = paneLeft.contains(e.target), inC = paneCorner.contains(e.target);
      if (!inT && !inL && !inC) return;
      e.preventDefault();
      const step = Math.sign(e.deltaY || e.deltaX) * 3;
      if ((inT || inC) && !e.shiftKey && e.deltaY) sp.tr = Math.max(0, Math.min(MAXR - 1, sp.tr + step));
      if ((inL || inC) && (e.shiftKey || e.deltaX)) sp.lc = Math.max(0, Math.min(MAXC - 1, sp.lc + step));
      if (inL && !e.shiftKey && !e.deltaX) { scroller.scrollTop += e.deltaY; return; }
      if (inT && e.shiftKey) { scroller.scrollLeft += e.deltaY; }
      if (sp.tr + 200 > nR || sp.lc + 30 > nC) layout(); else render();
    }, { passive: false });
    // ---- 셀 서식 대화상자 ----
    function cellFormatDialog(tab) { formatCells(typeof tab === "string" ? tab : "num"); }
    // ---- 시트 복제 · 탭 색 ----
    function duplicateSheet(sh) {
      let n = 2, name; do { name = `${sh.name.slice(0, 26)} (${n++})`; } while (book.sheets.some((s) => s.name.toLowerCase() === name.toLowerCase()));
      const d = newSheet(name);
      d.cells = new Map(sh.cells); d.colMeta = new Map(sh.colMeta); d.rowMeta = new Map(sh.rowMeta); d.merges = sh.merges.map((m) => ({ ...m }));
      d.cf = (sh.cf || []).map((b) => ({ ranges: b.ranges.map((g) => ({ ...g })), rules: b.rules.map((r) => ({ ...r })) })); d.dv = (sh.dv || []).map((x) => ({ rule: { ...x.rule }, ranges: x.ranges.map((g) => ({ ...g })) }));
      d.page = sh.page ? { ...sh.page } : null; d.rowBreaks = (sh.rowBreaks || []).slice(); d.colBreaks = (sh.colBreaks || []).slice(); d.protect = sh.protect ? { ...sh.protect } : null; d.sparks = (sh.sparks || []).map((g) => ({ ...g, items: g.items.map((it) => ({ src: it.src.replace(/^('(?:[^']|'')*'|[^!]+)!/, (m, q) => (q.replace(/^'|'$/g, "").replace(/''/g, "'") === sh.name ? C.quoteSheet(d.name) + "!" : m)), at: { ...it.at } })) })); d.scen = sh.scen ? { ...sh.scen, list: sh.scen.list.map((x) => ({ ...x, cells: x.cells.map((c) => ({ ...c })) })) } : null; d.ignoreErr = sh.ignoreErr ? new Set(sh.ignoreErr) : null; d.advFilter = sh.advFilter ? { ...sh.advFilter, extract: null } : null;
      d.objs = sh.objs.map((o) => ({ ...o, dirty: true, chartPath: null, dirtySpec: o.kind === "chart" ? true : o.dirtySpec, spec: o.kind === "chart" ? liveSpec(o) : o.spec })); d.defW = sh.defW; d.defH = sh.defH; d.grid = sh.grid; d.freeze = sh.freeze ? { ...sh.freeze } : null; d.tabColor = sh.tabColor; d.filter = sh.filter ? { ...sh.filter, crit: new Map(sh.filter.crit) } : null;
      // 자기 시트를 이름으로 가리키던 수식은 새 시트를 가리키게
      for (const [k, c] of d.cells) if (c.f != null) { const f = C.renameRefs(c.f, sh.name, name); if (f !== c.f) d.cells.set(k, { ...c, f }); }
      begin("시트 복제"); snapBook(); book.sheets.splice(book.sheets.indexOf(sh) + 1, 0, d); end(); switchSheet(d);
    }
    function setTabColor(sh, hx) {
      const old = sh.tabColor;
      sh.tabColor = hx ? "#" + hx : null;
      undoS.push({ label: "탭 색", custom: true, undo: () => { sh.tabColor = old; drawTabs(); }, redo: () => { sh.tabColor = hx ? "#" + hx : null; drawTabs(); } }); redoS.length = 0;
      drawTabs(); dirtyOnce = true; Fx.dirty();
    }
    // ---- 함수 자동 완성 ----
    const FN_HELP = { SUM: "합계", AVERAGE: "평균", COUNT: "숫자 개수", COUNTA: "비어 있지 않은 칸 개수", COUNTIF: "조건에 맞는 개수", COUNTIFS: "여러 조건 개수", SUMIF: "조건 합계", SUMIFS: "여러 조건 합계", AVERAGEIF: "조건 평균", MAX: "최대값", MIN: "최소값", IF: "조건에 따라 값", IFS: "여러 조건", IFERROR: "오류일 때 값", AND: "모두 참", OR: "하나라도 참", NOT: "반대", VLOOKUP: "세로로 찾기", HLOOKUP: "가로로 찾기", XLOOKUP: "찾아서 값", INDEX: "위치의 값", MATCH: "위치 찾기", ROUND: "반올림", ROUNDUP: "올림", ROUNDDOWN: "내림", INT: "정수", ABS: "절대값", MOD: "나머지", LEFT: "왼쪽 글자", RIGHT: "오른쪽 글자", MID: "중간 글자", LEN: "글자 수", TRIM: "공백 정리", CONCAT: "이어 붙이기", TEXTJOIN: "구분자로 잇기", TEXT: "서식 글자로", VALUE: "숫자로", TODAY: "오늘 날짜", NOW: "지금 시각", DATE: "날짜 만들기", YEAR: "연도", MONTH: "월", DAY: "일", WEEKDAY: "요일 번호", DATEDIF: "날짜 차이", RANK: "순위", LARGE: "k번째 큰 값", SMALL: "k번째 작은 값", MEDIAN: "중앙값", STDEV: "표준 편차", SUBTOTAL: "부분합", SUMPRODUCT: "곱의 합", UPPER: "대문자", LOWER: "소문자", SUBSTITUTE: "글자 바꾸기", FIND: "글자 위치", INDIRECT: "글자로 참조", OFFSET: "옮긴 참조", CHOOSE: "번호로 고르기", PRODUCT: "곱" };
    var fnNames = null, acBox = null, acIdx = 0, acList = [];
    function acUpdate() {
      if (!editing) return acHide();
      const src = editing.src, t = src.value, p = src.selectionStart;
      if (!t.startsWith("=")) return acHide();
      const m = /(^|[=(,+\-*/&^<>:;\s])([A-Za-z][A-Za-z0-9.]*)$/.exec(t.slice(0, p));
      if (!m) return acHide();
      if (!fnNames) { try { fnNames = Object.keys(calc.parser(0).functions).filter((n) => /^[A-Z][A-Z0-9.]*$/.test(n)).sort(); } catch { fnNames = Object.keys(FN_HELP); } }
      const q = m[2].toUpperCase();
      acList = fnNames.filter((n) => n.startsWith(q)).sort((a, b) => (FN_HELP[b] ? 1 : 0) - (FN_HELP[a] ? 1 : 0) || a.length - b.length || a.localeCompare(b)).slice(0, 10);
      if (!acList.length || (acList.length === 1 && acList[0] === q)) return acHide();
      if (!acBox) { acBox = el("div", "fx-menu xs-ac"); document.body.append(acBox); acBox.addEventListener("mousedown", (e) => { e.preventDefault(); const it = e.target.closest(".fx-item"); if (it) acAccept(+it.dataset.i); }); }
      acIdx = 0; acDraw();
      const r = (src === ed ? ed : fInput).getBoundingClientRect();
      acBox.style.left = r.left + "px"; acBox.style.top = r.bottom + 2 + "px"; acBox.style.display = "";
      acBox._prefix = m[2];
    }
    function acDraw() { acBox.innerHTML = acList.map((n, i) => `<div class="fx-item${i === acIdx ? " on" : ""}" data-i="${i}"><b>${n}</b><span class="fx-key">${FN_HELP[n] || ""}</span></div>`).join(""); }
    function acHide() { if (acBox) acBox.style.display = "none"; acList = []; }
    function acAccept(i) {
      const n = acList[i]; if (!n || !editing) return;
      const src = editing.src, p = src.selectionStart, pre = acBox._prefix.length;
      src.value = src.value.slice(0, p - pre) + n + "(" + src.value.slice(p);
      const q = p - pre + n.length + 1; src.setSelectionRange(q, q); acHide(); onEditInput(); src.focus();
    }
    // 오늘 날짜 · 지금 시각 (Ctrl+; · Ctrl+Shift+;)
    function stamp(time) {
      const d = new Date(), p = (n) => String(n).padStart(2, "0");
      const t = time ? `${p(d.getHours())}:${p(d.getMinutes())}` : `${d.getFullYear()}-${p(d.getMonth() + 1)}-${p(d.getDate())}`;
      if (editing) { const src = editing.src, s = src.selectionStart; src.value = src.value.slice(0, s) + t + src.value.slice(src.selectionEnd); src.setSelectionRange(s + t.length, s + t.length); onEditInput(); }
      else startEdit("enter", t);
    }
    // HTML 표 붙여넣기(엑셀 · 구글 시트 서식)
    function parseHtmlTable(html) {
      const doc = new DOMParser().parseFromString(html, "text/html"); const tbl = doc.querySelector("table"); if (!tbl) return null;
      const rules = new Map(); for (const st of doc.querySelectorAll("style")) st.textContent.replace(/\.([\w-]+)\s*\{([^}]*)\}/g, (m, k, v) => rules.set(k, v));
      const out = [];
      tbl.querySelectorAll("tr").forEach((tr, i) => {
        out[i] = out[i] || []; let j = 0;
        for (const td of tr.children) {
          while (out[i][j] !== undefined) j++;
          const css = [...td.classList].map((c) => rules.get(c) || "").join(";") + ";" + (td.getAttribute("style") || "");
          const has = (re) => re.test(css) || !!td.querySelector(re.source.includes("bold") ? "b,strong" : re.source.includes("italic") ? "i,em" : "u");
          const st = {};
          const font = {};
          if (/font-weight:\s*(bold|[6-9]00)/i.test(css) || td.querySelector("b,strong")) font.bold = true;
          if (/font-style:\s*italic/i.test(css) || td.querySelector("i,em")) font.italic = true;
          if (/text-decoration:[^;]*underline/i.test(css) || td.querySelector("u")) font.underline = true;
          let m = /(?:^|;)\s*color:\s*(#[0-9a-f]{6}|rgb\([^)]*\))/i.exec(css); if (m) font.color = { argb: "FF" + toHex(m[1]) };
          m = /font-size:\s*([\d.]+)pt/i.exec(css); if (m) font.size = +m[1];
          if (Object.keys(font).length) st.font = font;
          m = /background(?:-color)?:\s*(#[0-9a-f]{6}|rgb\([^)]*\))/i.exec(css); if (m && !/^#?f{6}$/i.test(toHex(m[1]))) st.fill = { type: "pattern", pattern: "solid", fgColor: { argb: "FF" + toHex(m[1]) } };
          m = /text-align:\s*(left|center|right)/i.exec(css) || [null, td.getAttribute("align")]; if (m && m[1]) st.alignment = { horizontal: m[1].toLowerCase() };
          const text = td.innerText != null && td.innerText !== "" ? td.innerText : td.textContent;
          const rs = +td.getAttribute("rowspan") || 1, cs2 = +td.getAttribute("colspan") || 1;
          out[i][j] = { text: text.replace(/ /g, " ").replace(/\r?\n$/, ""), s: Object.keys(st).length ? st : null, span: rs > 1 || cs2 > 1 ? [rs, cs2] : null };
          for (let a = 0; a < rs; a++) for (let b = 0; b < cs2; b++) if (a || b) { out[i + a] = out[i + a] || []; out[i + a][j + b] = null; }
          j += cs2;
        }
      });
      return out;
    }
    function toHex(c) { if (c[0] === "#") return c.slice(1).toUpperCase(); const m = c.match(/\d+/g) || [0, 0, 0]; return m.slice(0, 3).map((n) => (+n).toString(16).padStart(2, "0")).join("").toUpperCase(); }
    function pasteHtml(rows) {
      if (guard()) return;
      const g0 = sel; begin("붙여넣기"); snap(cur, "merges");
      let R = rows.length, Cn = 0;
      rows.forEach((row, i) => row.forEach((x, j) => {
        Cn = Math.max(Cn, j + 1);
        const r = g0.r1 + i, c = g0.c1 + j, k = K(r, c), old = cur.cells.get(k);
        if (x === null) { putCell(cur, k, null); return; }
        if (!x) return;
        let cell = parseInput(x.text, null);
        if (rich && x.s) { cell = cell || { v: null }; cell.s = { ...(cell.s || {}), ...x.s }; }
        putCell(cur, k, cell);
        if (x.span) { cur.merges = cur.merges.filter((m) => m.r2 < r || m.r1 > r + x.span[0] - 1 || m.c2 < c || m.c1 > c + x.span[1] - 1); cur.merges.push({ r1: r, c1: c, r2: r + x.span[0] - 1, c2: c + x.span[1] - 1 }); }
      }));
      end(); layout(); setSel(g0.r1, g0.c1, g0.r1 + R - 1, g0.c1 + Math.max(1, Cn) - 1);
    }
    const FONTS_LIST = ["맑은 고딕", "굴림", "돋움", "바탕", "궁서", "나눔고딕", "Arial", "Calibri", "Times New Roman", "Courier New", "Verdana"];
    const ACCT = '_-"₩"* #,##0_-;-"₩"* #,##0_-;_-"₩"* "-"_-;_-@_-';
    const popList = (b, list) => { const box = el("div"); for (const it of list) { if (!it) { box.append(el("div", "fx-hr")); continue; } const d = el("div", "fx-item", it[0]); if (it[2]) d.append(el("span", "fx-key", it[2])); d.onmousedown = (ev) => ev.preventDefault(); d.onclick = () => { closePop(); it[1](); focusGrid(); }; box.append(d); } pop(b, box); };
    function buildToolbar() {
      let g = group();
      tools.undo = tb(g, svg("undo"), "되돌리기 (Ctrl+Z)", undo);
      tools.redo = tb(g, svg("redo"), "다시 하기 (Ctrl+Y)", redo);
      if (rich) {
        tools.paint = tb(g, svg("paint"), "서식 복사 (두 번 누르면 계속)", () => startPainter(false));
        tools.paint.ondblclick = () => { if (painter) painter.sticky = true; else startPainter(true); };
        g = group();
        tools.font = el("select", "fx-select xs-font"); tools.font.title = "글꼴";
        for (const f of FONTS_LIST) { const o = el("option", null, f); o.value = f; tools.font.append(o); }
        tools.font.onchange = () => { setFont({ name: tools.font.value }, "글꼴"); focusGrid(); };
        g.append(tools.font);
        tools.size = el("select", "fx-select xs-size"); tools.size.title = "글자 크기";
        for (const s of [8, 9, 10, 11, 12, 14, 16, 18, 20, 24, 28, 36, 48, 72]) { const o = el("option", null, String(s)); o.value = s; tools.size.append(o); }
        tools.size.onchange = () => { setFont({ size: +tools.size.value }, "글자 크기"); focusGrid(); };
        g.append(tools.size);
        tools.b = tb(g, "<b>가</b>", "굵게 (Ctrl+B)", () => flip("bold"));
        tools.i = tb(g, "<i>가</i>", "기울임 (Ctrl+I)", () => flip("italic"));
        tools.u = tb(g, "<u>가</u>", "밑줄 (Ctrl+U)", () => flip("underline"));
        tools.s = tb(g, "<s>가</s>", "취소선 (Ctrl+5)", () => flip("strike"));
        let lastFont = "FF0000", lastFill = "FFFF00";
        tools.fc = tb(g, `<span class="xs-fc">가<i style="background:#${lastFont}"></i></span>`, "글자 색", (e, b) => colorPop(b, (hx) => { if (hx) { lastFont = hx; b.querySelector("i").style.background = "#" + hx; } setFont({ color: hx ? { argb: "FF" + hx } : undefined }, "글자 색"); }, "자동(검정)"), "xs-pop-btn");
        tools.bg = tb(g, `<span class="xs-fc">${svg("fill")}<i style="background:#${lastFill}"></i></span>`, "채우기 색", (e, b) => colorPop(b, (hx) => { if (hx) { lastFill = hx; b.querySelector("i").style.background = "#" + hx; } setFill(hx); }, "채우기 없음"), "xs-pop-btn");
        g = group();
        tools.al = tb(g, svg("left"), "왼쪽 맞춤", () => setAlign({ horizontal: tools.al.classList.contains("on") ? undefined : "left" }, "맞춤"));
        tools.ac = tb(g, svg("center"), "가운데 맞춤", () => setAlign({ horizontal: tools.ac.classList.contains("on") ? undefined : "center" }, "맞춤"));
        tools.ar = tb(g, svg("right"), "오른쪽 맞춤", () => setAlign({ horizontal: tools.ar.classList.contains("on") ? undefined : "right" }, "맞춤"));
        tools.vt = tb(g, svg("vtop"), "위쪽 맞춤", () => setAlign({ vertical: "top" }, "세로 맞춤"));
        tools.vm = tb(g, svg("vmid"), "세로 가운데 맞춤", () => setAlign({ vertical: "middle" }, "세로 맞춤"));
        tools.vb = tb(g, svg("vbot"), "아래쪽 맞춤", () => setAlign({ vertical: "bottom" }, "세로 맞춤"));
        tools.wrap = tb(g, svg("wrap"), "텍스트 줄 바꿈", () => setAlign({ wrapText: !tools.wrap.classList.contains("on") }, "줄 바꿈"));
        tools.border = tb(g, svg("border") + '<span class="xs-caret">▾</span>', "테두리", (e, b) => popList(b, [["모든 테두리", () => borders("all")], ["바깥쪽 테두리", () => borders("outer")], ["굵은 바깥쪽 테두리", () => borders("thick")], ["아래쪽 테두리", () => borders("bottom")], ["테두리 없음", () => borders("none")]]), "xs-pop-btn");
        tools.merge = tb(g, svg("merge"), "셀 병합 / 병합 해제", mergeToggle);
      }
      if (book.kind !== "csv") {
        g = group();
        tools.fmt = el("select", "fx-select xs-fmt"); tools.fmt.title = "표시 형식";
        for (const [v, l] of [["General", "일반"], ["#,##0", "숫자 (1,000)"], ["#,##0.00", "숫자 (1,000.00)"], ['"₩"#,##0', "통화 (₩)"], [ACCT, "회계"], ["0%", "백분율 (%)"], ["0.00%", "백분율 (0.00%)"], ["yyyy-mm-dd", "날짜 (2026-12-15)"], ['yyyy"년" m"월" d"일"', "날짜 (2026년 12월 15일)"], ["h:mm", "시간 (13:30)"], ["h:mm:ss", "시간 (13:30:55)"], ["@", "텍스트"]]) { const o = el("option", null, l); o.value = v; tools.fmt.append(o); }
        const other = el("option", null, "사용자 지정"); other.value = "__other"; other.disabled = true; tools.fmt.append(other);
        tools.fmt.onchange = () => { setNumFmt(tools.fmt.value); focusGrid(); };
        g.append(tools.fmt);
        tb(g, ".0←", "소수 자릿수 늘리기", () => decimals(1));
        tb(g, ".00→", "소수 자릿수 줄이기", () => decimals(-1));
      }
      g = group();
      tools.sum = tb(g, "Σ", "자동 합계 (Alt+=)", () => autoSum("SUM"));
      tb(g, '<span class="xs-caret">▾</span>', "자동 합계 함수", (e, b) => popList(b, [["합계", () => autoSum("SUM")], ["평균", () => autoSum("AVERAGE")], ["숫자 개수", () => autoSum("COUNT")], ["최대값", () => autoSum("MAX")], ["최소값", () => autoSum("MIN")]]), "xs-pop-btn xs-split");
      tb(g, svg("sort") + '<span class="xs-caret">▾</span>', "정렬", (e, b) => popList(b, [["오름차순 정렬 (가→하, 1→9)", () => sortRange(false)], ["내림차순 정렬 (하→가, 9→1)", () => sortRange(true)], ["사용자 지정 정렬…", sortDialog]]), "xs-pop-btn");
      tools.filter = tb(g, svg("filter"), "필터 (Ctrl+Shift+L)", toggleFilter);
      tb(g, svg("find"), "찾기 · 바꾸기 (Ctrl+F / Ctrl+H)", (e, b) => popList(b, [["찾기", () => openFind(false), "Ctrl+F"], ["바꾸기", () => openFind(true), "Ctrl+H"]]), "xs-pop-btn");
      g = group();
      tb(g, svg("rowIns"), "행 삽입(위)", () => insRows(false));
      tb(g, svg("colIns"), "열 삽입(왼쪽)", () => insCols(false));
      tb(g, svg("del") + '<span class="xs-caret">▾</span>', "행·열 삭제", (e, b) => popList(b, [[`행 ${nRows()}개 삭제`, delRows], [`열 ${nCols()}개 삭제`, delCols]]), "xs-pop-btn");
      tools.freeze = tb(g, svg("freeze") + '<span class="xs-caret">▾</span>', "틀 고정", (e, b) => popList(b, [
        ["현재 칸 기준 틀 고정", () => setFreeze(sel.ar, sel.ac)], ["첫 행 고정", () => setFreeze(1, 0)], ["첫 열 고정", () => setFreeze(0, 1)], null, ["틀 고정 취소", () => setFreeze(0, 0)], null, [cur.freeze && cur.freeze.split ? "창 나누기 해제" : "창 나누기(현재 칸 기준)", () => setSplit(!(cur.freeze && cur.freeze.split))]]), "xs-pop-btn");
      if (objOk) {
        g = group();
        tb(g, svg("image"), "그림 넣기", insertImage);
        if (window.FxChart) tb(g, svg("chart"), "차트 넣기 (고른 표로)", insertChart);
        tb(g, svg("shape") + '<span class="xs-caret">▾</span>', "도형 넣기", (e, b) => pop(b, window.FxShape.grid((k) => { closePop(); startDraw(k); }, D().SHAPES)), "xs-pop-btn");
        // 도형을 고르면 보이는 서식 묶음
        g = tools.objGroup = group(); g.classList.add("xs-objtools"); g.style.display = "none";
        tb(g, `<span class="xs-fc">${svg("fill")}<i style="background:#4472C4"></i></span>`, "도형 채우기", (e, b) => { const o = selObj; if (o) colorPop(b, (hx) => updObj(o, { fill: hx ? "#" + hx : null }, "도형 채우기"), "채우기 없음"); }, "xs-pop-btn");
        tb(g, `<span class="xs-fc">${svg("pen")}<i style="background:#2F528F"></i></span>`, "도형 윤곽선 색", (e, b) => { const o = selObj; if (o) colorPop(b, (hx) => updObj(o, { line: hx ? "#" + hx : null }, "도형 선 색"), "선 없음"); }, "xs-pop-btn");
        tb(g, svg("lw") + '<span class="xs-caret">▾</span>', "선 굵기 · 종류", (e, b) => { const o = selObj; if (!o) return; popList(b, [...[0.75, 1.5, 2.25, 3, 4.5, 6].map((pt) => [pt + "pt", () => updObj(o, { lw: pt * 4 / 3 }, "선 굵기")]), null, ["실선", () => updObj(o, { dash: "solid" }, "선 종류")], ["파선", () => updObj(o, { dash: "dash" }, "선 종류")], ["점선", () => updObj(o, { dash: "dot" }, "선 종류")]]); }, "xs-pop-btn");
        tb(g, svg("rotate") + '<span class="xs-caret">▾</span>', "회전 · 대칭", (e, b) => { const o = selObj; if (!o) return; popList(b, [["오른쪽으로 90° 회전", () => updObj(o, { rot: ((o.rot || 0) + 90) % 360 }, "회전")], ["왼쪽으로 90° 회전", () => updObj(o, { rot: ((o.rot || 0) + 270) % 360 }, "회전")], ["좌우 대칭", () => updObj(o, { flipH: !o.flipH }, "좌우 대칭")], ["상하 대칭", () => updObj(o, { flipV: !o.flipV }, "상하 대칭")]]); }, "xs-pop-btn");
      }
    }
    // 뷰어 도구 줄: 찾기 · 수식 보기 · PDF 인쇄 (확대 · 시트 탭은 아래 줄에)
    function buildViewToolbar() {
      const g = group();
      tb(g, svg("find") + '<span class="xs-vlab">찾기</span>', "찾기 (Ctrl+F)", () => openFind(false));
      showFBtn = tb(g, '<span class="xs-vlab">수식 보기</span>', "수식 보기 / 값 보기 (Ctrl+`)", () => { showF = !showF; render(); });
      if (typeof Fx.exportPdf === "function") tb(g, svg2("print") + '<span class="xs-vlab">PDF로 인쇄</span>', "PDF로 인쇄 (Ctrl+P)", () => printDialog());
    }
    function decimals(d) {
      const a = cur.cells.get(K(sel.ar, sel.ac)); let f = fmtOf(a);
      if (f === "General") { const v = a && typeof a.v === "number" ? a.v : 0; const n = Math.max(0, (String(v).split(".")[1] || "").length + d); f = n ? "0." + "0".repeat(n) : "0"; }
      else if (d > 0) f = /\.0+/.test(f) ? f.replace(/(\.0+)/, "$10") : f.replace(/(0)(?![\d.])/, "$1.0");
      else f = f.replace(/\.(0+)/, (m, z) => (z.length > 1 ? "." + z.slice(1) : ""));
      setNumFmt(f);
    }
    function syncTools() {
      if (!tools.undo) return;
      tools.undo.disabled = !undoS.length; tools.redo.disabled = !redoS.length;
      const cell = cur.cells.get(K(sel.ar, sel.ac)), s = styleOf(cur, sel.ar, sel.ac, cell) || {};
      if (rich) {
        const f = s.font || {}, a = s.alignment || {};
        tools.b.classList.toggle("on", !!f.bold); tools.i.classList.toggle("on", !!f.italic); tools.u.classList.toggle("on", !!f.underline); tools.s.classList.toggle("on", !!f.strike);
        const fn = f.name || "맑은 고딕"; if (![...tools.font.options].some((o) => o.value === fn)) { const o = el("option", null, fn); o.value = fn; tools.font.append(o); } tools.font.value = fn;
        tools.vt.classList.toggle("on", a.vertical === "top"); tools.vm.classList.toggle("on", a.vertical === "middle"); tools.vb.classList.toggle("on", !a.vertical || a.vertical === "bottom");
        const sz = String(f.size || 11); if (![...tools.size.options].some((o) => o.value === sz)) { const o = el("option", null, sz); o.value = sz; tools.size.append(o); } tools.size.value = sz;
        tools.al.classList.toggle("on", a.horizontal === "left"); tools.ac.classList.toggle("on", a.horizontal === "center" || a.horizontal === "centerContinuous"); tools.ar.classList.toggle("on", a.horizontal === "right");
        tools.wrap.classList.toggle("on", !!a.wrapText);
        tools.merge.classList.toggle("on", !!mergeAt(cur, sel.ar, sel.ac));
      }
      if (tools.fmt) { const f = s.numFmt || "General"; tools.fmt.value = [...tools.fmt.options].some((o) => o.value === f) ? f : "__other"; }
      tools.filter.classList.toggle("on", !!cur.filter); tools.freeze.classList.toggle("on", !!cur.freeze);
    }

    // =====================================================================
    // 키보드
    // =====================================================================
    let pendingEnter = 0, compEndAt = 0;
    ed.addEventListener("compositionstart", () => { if (!editing && !VO) startEdit("enter", null); });
    ed.addEventListener("compositionend", () => {
      compEndAt = Date.now(); onEditInput();
      if (pendingEnter) { const p = pendingEnter; pendingEnter = 0; setTimeout(() => { if (editing && commitEdit()) advance(p === 2 ? -1 : 1, 0); focusGrid(); }, 0); }
    });
    ed.addEventListener("input", (e) => {
      if (VO) { ed.value = ""; return; }
      if (!editing) { if (/^[\r\n]*$/.test(ed.value)) { ed.value = ""; return; } startEdit("enter", null); }
      onEditInput();
    });
    ed.addEventListener("keydown", (e) => {
      const k = e.key, ctrl = e.ctrlKey || e.metaKey;
      if (e.isComposing || e.keyCode === 229) { if (k === "Enter" && editing) pendingEnter = e.shiftKey ? 2 : 1; return; }
      if (editing) return editKey(e, ed);
      gridKey(e);
    });
    function editKey(e, src) {
      const k = e.key, ctrl = e.ctrlKey || e.metaKey;
      const stop = () => { e.preventDefault(); e.stopPropagation(); };
      if (acList.length && acBox && acBox.style.display !== "none") {
        if (k === "ArrowDown" || k === "ArrowUp") { stop(); acIdx = (acIdx + (k === "ArrowDown" ? 1 : -1) + acList.length) % acList.length; acDraw(); return; }
        if (k === "Tab" || (k === "Enter" && !e.altKey && !e.shiftKey)) { stop(); acAccept(acIdx); return; }
        if (k === "Escape") { stop(); acHide(); return; }
      }
      if (ctrl && (k === ";" || k === ":")) { stop(); stamp(e.shiftKey || k === ":"); return; }
      if (k === "Enter" && ctrl && !e.altKey) { stop(); fillSelection(); return; }
      if (k === "Enter" && e.altKey) { stop(); const s = src.selectionStart; src.value = src.value.slice(0, s) + "\n" + src.value.slice(src.selectionEnd); src.setSelectionRange(s + 1, s + 1); onEditInput(); return; }
      if (k === "Enter") { stop(); commitEdit(); advance(e.shiftKey ? -1 : 1, 0); focusGrid(); return; }
      if (k === "Tab") { stop(); commitEdit(); advance(0, e.shiftKey ? -1 : 1); focusGrid(); return; }
      if (k === "Escape") { stop(); acHide(); cancelEdit(); return; }
      if (k === "F2") { stop(); editing.mode = editing.mode === "enter" ? "edit" : "enter"; Fx.status(editing.mode === "edit" ? "편집 모드 — 화살표로 글자 사이 이동" : "입력 모드"); return; }
      if (k === "F4" && editing.text.startsWith("=")) { stop(); cycleAbs(src); return; }
      if (/^Arrow/.test(k) && editing.mode === "enter" && src === ed) {
        const d = { ArrowUp: [-1, 0], ArrowDown: [1, 0], ArrowLeft: [0, -1], ArrowRight: [0, 1] }[k];
        if (pointable()) {
          stop();
          let p = editing.pt || { r: editing.r, c: editing.c, ar: editing.r, ac: editing.c };
          if (e.shiftKey && editing.pref) { const [r, c] = step(p.r, p.c, d[0], d[1]); p = { ...p, r, c }; }
          else { const [r, c] = step(p.r, p.c, d[0], d[1]); p = { r, c, ar: r, ac: c }; }
          editing.pt = p;
          insertRef({ r1: Math.min(p.ar, p.r), c1: Math.min(p.ac, p.c), r2: Math.max(p.ar, p.r), c2: Math.max(p.ac, p.c) });
          ensureVisible(p.r, p.c); return;
        }
        stop(); commitEdit(); move(d[0], d[1], false, false); focusGrid(); return;
      }
      if (editing) { editing.pt = null; if (!/^(Shift|Control|Alt|Meta)$/.test(k)) setTimeout(() => { if (editing && editing.pref && editing.src.selectionStart !== editing.pref.e) editing.pref = null; }, 0); }
      if (ctrl && (k === "z" || k === "y")) return;   // 글자 안 되돌리기는 기본 동작
    }
    // F4: $ 붙이기 차례로
    function cycleAbs(src) {
      const t = src.value, p = src.selectionStart;
      const body = t.slice(1);
      for (const tok of C.scanRefs(body)) {
        if (tok.kind !== "cell" && tok.kind !== "range") continue;
        if (p - 1 < tok.s || p - 1 > tok.e) continue;
        const st = (tok.ar1 ? 1 : 0) + (tok.ac1 ? 2 : 0);   // 0 A1 → 3 $A$1 → 1 A$1 → 2 $A1 → 0
        const nx = { 0: 3, 3: 1, 1: 2, 2: 0 }[st];
        const n = { ...tok, ar1: !!(nx & 1), ac1: !!(nx & 2), ar2: !!(nx & 1), ac2: !!(nx & 2) };
        const s = C.fmtTok(n);
        src.value = "=" + body.slice(0, tok.s) + s + body.slice(tok.e);
        const e = 1 + tok.s + s.length; src.setSelectionRange(e, e); onEditInput(); return;
      }
    }
    function gridKey(e) {
      const k = e.key, ctrl = e.ctrlKey || e.metaKey, sh = e.shiftKey;
      const stop = () => { e.preventDefault(); e.stopPropagation(); };
      const lower = k.length === 1 ? k.toLowerCase() : k;
      if (VO && !voKeyOk(e, k, lower, ctrl)) {
        // 뷰어: 고치는 키는 먹이고(브라우저 기본 동작도 막음) 알려 준다. Ctrl+C 는 여기 오지 않는다
        if (!/^(Shift|Control|Alt|Meta|CapsLock|NumLock)$/.test(k)) { stop(); if (k.length === 1 || /^(Delete|Backspace|F2|F4)$/.test(k) || ctrl) voMsg(); }
        return;
      }
      if (ctrl && !e.altKey) {
        if (lower === "z" && !sh) { stop(); undo(); return; }
        if (lower === "y" || (lower === "z" && sh)) { stop(); redo(); return; }
        if (lower === "b") { stop(); if (rich) flip("bold"); return; }
        if (lower === "i") { stop(); if (rich) flip("italic"); return; }
        if (lower === "u") { stop(); if (rich) flip("underline"); return; }
        if (lower === "a" && !sh) { stop(); const g = region(sel.ar, sel.ac); if (single() && (g.r2 > g.r1 || g.c2 > g.c1) && !(sel.r1 === g.r1 && sel.r2 === g.r2 && sel.c1 === g.c1 && sel.c2 === g.c2)) setSel(g.r1, g.c1, g.r2, g.c2); else setSel(0, 0, MAXR - 1, MAXC - 1, "all"); return; }
        if (lower === "f") { stop(); openFind(false); return; }
        if (lower === "h") { stop(); openFind(true); return; }
        if (lower === "l" && sh) { stop(); toggleFilter(); return; }
        if (k === ";" || k === ":") { stop(); stamp(sh || k === ":"); return; }
        if (lower === "1" || k === "1") { stop(); cellFormatDialog(); return; }
        if (lower === "5") { stop(); if (rich) flip("strike"); return; }
        if (k === "Enter") { stop(); return; }
        if (lower === "d") { stop(); fillDir("down"); return; }
        if (lower === "r") { stop(); fillDir("right"); return; }
        if (k === "Home") { stop(); setSel(0, 0, 0, 0); ensureVisible(0, 0); return; }
        if (k === "End") { stop(); const x = calc.ext(cur); setSel(Math.max(0, x.mr), Math.max(0, x.mc), Math.max(0, x.mr), Math.max(0, x.mc)); ensureVisible(Math.max(0, x.mr), Math.max(0, x.mc)); return; }
        if (k === " ") { stop(); setSel(0, sel.ac, MAXR - 1, sel.ec, "cols"); return; }
        if (/^Arrow/.test(k)) { stop(); const d = { ArrowUp: [-1, 0], ArrowDown: [1, 0], ArrowLeft: [0, -1], ArrowRight: [0, 1] }[k]; move(d[0], d[1], sh, true); return; }
        if (lower === "=" || lower === "+") { stop(); single() ? insRows(false) : sel.mode === "cols" ? insCols(false) : insRows(false); return; }
        if (lower === "-") { stop(); sel.mode === "cols" ? delCols() : delRows(); return; }
        if (lower === "p") { stop(); printDialog(); return; }
        if (lower === "t" && objOk) { stop(); createTable(); return; }
        if (lower === "k" && book.kind !== "csv") { stop(); linkDialog(); return; }
        if (lower === "q" && book.kind !== "csv") { stop(); quickAnalysis(); return; }
        if (k === "`" || e.code === "Backquote") { stop(); showF = !showF; render(); Fx.status(showF ? "수식 표시 — 다시 Ctrl+` 로 값 보기" : "값 표시"); return; }
        if (k === "F3" && book.kind !== "csv") { stop(); nameManager(); return; }
        return;   // Ctrl+C/X/V/S 등은 기본 동작(복사 이벤트)으로
      }
      if (ctrl && e.altKey && (k === "v" || k === "V" || e.code === "KeyV")) { stop(); pasteSpecial(); return; }
      if (e.altKey && sh && (k === "ArrowRight" || k === "ArrowLeft")) { stop(); outline(k === "ArrowRight" ? 1 : -1); return; }
      if (e.altKey && k === "ArrowDown") { const d = cur.dv && cur.dv.length ? dvAt(cur, sel.ar, sel.ac) : null; if (d && d.rule.type === "list") { stop(); const a = cellRect(sel.ar, sel.ac), b = space.getBoundingClientRect(); dvPopup(b.left + a.x * Z, b.top + (a.y + a.h) * Z); return; } }
      if (e.altKey && k === "F5") { stop(); refreshPivots(); return; }
      if (sh && k === "F2" && book.kind !== "csv") { stop(); editNote(); return; }
      if (sh && k === "F3") { stop(); const c0 = cur.cells.get(K(sel.ar, sel.ac)), m = c0 && c0.f != null && /^([A-Z][A-Z0-9.]*)\((.*)\)$/i.exec(c0.f); fnWizard(m ? { fn: m[1].toUpperCase(), args: splitArgs(m[2]) } : null); return; }
      if (ctrl && e.altKey && (k === "l" || k === "L" || e.code === "KeyL") && cur.filter) { stop(); begin("필터 다시 적용"); snap(cur, "rowMeta"); applyFilter(); end({ metaOnly: true }); layout(); return; }
      if (sh && k === " ") { stop(); setSel(sel.ar, 0, sel.er, MAXC - 1, "rows"); return; }
      if (e.altKey && (k === "=" || e.code === "Equal")) { stop(); autoSum("SUM"); return; }
      if (selObj && /^Arrow/.test(k)) { stop(); const d = sh ? 10 : 1; nudge(k === "ArrowLeft" ? -d : k === "ArrowRight" ? d : 0, k === "ArrowUp" ? -d : k === "ArrowDown" ? d : 0); return; }
      switch (k) {
        case "ArrowUp": stop(); move(-1, 0, sh); return;
        case "ArrowDown": stop(); move(1, 0, sh); return;
        case "ArrowLeft": stop(); move(0, -1, sh); return;
        case "ArrowRight": stop(); move(0, 1, sh); return;
        case "Enter": stop(); advance(sh ? -1 : 1, 0); return;
        case "Tab": stop(); advance(0, sh ? -1 : 1); return;
        case "F2": stop(); startEdit("edit", rawText(cur.cells.get(K(sel.ar, sel.ac)))); return;
        case "Delete": stop(); if (selObj) { deleteObj(); shapeFmtCheck(); } else clearRange("content"); return;
        case "Backspace": stop(); if (selObj) { deleteObj(); return; } begin("내용 지우기"); { const o = cur.cells.get(K(sel.ar, sel.ac)); if (o) putCell(cur, K(sel.ar, sel.ac), o.s ? { v: null, s: o.s } : null); } end(); startEdit("enter", ""); return;
        case "Escape": stop(); multi = []; afo = null; if (painter) startPainter(); if (findBox && findBox.style.display !== "none") closeFind(); if (drawMode) { drawMode = null; gridBox.classList.remove("drawing"); Fx.status(""); } copyMark = null; clip = clip && !clip.cut ? clip : null; selObj = null; renderSel(); renderObjs(); return;
        case "PageDown": case "PageUp": { stop(); const n = Math.max(1, Math.floor(scroller.clientHeight / cur.defH) - 1) * (k === "PageDown" ? 1 : -1); scroller.scrollTop += n * cur.defH; move(n, 0, sh); return; }
        case "Home": stop(); setSel(sel.ar, 0, sel.ar, 0); ensureVisible(sel.ar, 0); return;
      }
      if (k === "F4") { stop(); redo(); return; }
    }
    // 뷰어에서 쓸 수 있는 키: 고르기 · 이동 · 복사 · 찾기 · 인쇄 · 수식 보기
    function voKeyOk(e, k, lower, ctrl) {
      if (e.altKey) return false;
      if (ctrl) return ["a", "c", "f", "h", "p", "`"].includes(lower) || e.code === "Backquote" || /^(Arrow\w+|Home|End| )$/.test(k);
      if (k === " ") return e.shiftKey;
      if (selObj && /^Arrow/.test(k)) return false;
      return /^(Arrow\w+|Enter|Tab|Escape|PageUp|PageDown|Home)$/.test(k);
    }
    // Ctrl+Enter: 입력한 내용을 고른 칸 전부에
    function fillSelection() {
      if (!editing) return;
      const { r, c } = editing; let t = editing.src === ed ? ed.value : fInput.value;
      resetEd(); if (t.startsWith("=")) t = autoClose(t);
      if (guard()) return;
      begin("여러 칸 입력");
      for (const sg of allSel()) { const g = workRange(sg); forRange({ ...g, r2: Math.min(g.r2, g.r1 + 20000), c2: Math.min(g.c2, g.c1 + 500) }, (rr, cc, k) => {
        const old = cur.cells.get(k); const cell = parseInput(t, old);
        if (cell && cell.f != null && (rr !== r || cc !== c)) cell.f = C.moveRefs(cell.f, rr - r, cc - c);
        putCell(cur, k, cell);
      }); }
      end(); focusGrid();
    }
    function fillDir(dir) {
      const g = workRange();
      if (dir === "down") { if (g.r1 === g.r2) { if (g.r1 === 0) return; doFill({ ...g, r1: g.r1 - 1, r2: g.r1 - 1 }, { ...g, r1: g.r1 - 1 }); } else doFill({ ...g, r2: g.r1 }, g); }
      else { if (g.c1 === g.c2) { if (g.c1 === 0) return; doFill({ ...g, c1: g.c1 - 1, c2: g.c1 - 1 }, { ...g, c1: g.c1 - 1 }); } else doFill({ ...g, c2: g.c1 }, g); }
    }
    // 복사 · 잘라내기 · 붙여넣기 (편집 중이 아닐 때만 표를 다룬다)
    const isGridFocus = () => document.activeElement === ed && !editing;
    const onCopy = (e) => { if (isGridFocus()) doCopy(e, false); };
    const onCut = (e) => { if (isGridFocus()) { doCopy(e, true); } };
    const onPaste = (e) => {
      if (!isGridFocus()) return;
      e.preventDefault();
      const t = e.clipboardData && e.clipboardData.getData("text/plain");
      const h = e.clipboardData && e.clipboardData.getData("text/html");
      const internal = clip && t != null && t.replace(/\r\n?/g, "\n").replace(/\n$/, "") === clip.text.replace(/\r\n?/g, "\n");
      if (!internal && h && /<table/i.test(h) && book.kind !== "csv") { const rows = parseHtmlTable(h); if (rows && rows.length) { clip = null; pasteHtml(rows); return; } }
      doPaste(t == null ? "" : t);
    };
    document.addEventListener("copy", onCopy); document.addEventListener("cut", onCut); document.addEventListener("paste", onPaste);

    // ---- 이름 상자 · 수식 줄 ----
    nameBox.addEventListener("focus", () => nameBox.select());
    nameBox.addEventListener("keydown", (e) => {
      e.stopPropagation();
      if (e.key === "Escape") { renderSel(); focusGrid(); return; }
      if (e.key !== "Enter") return;
      e.preventDefault();
      let t = C.parseRef(nameBox.value);
      if (!t) {
        // 정의된 이름이면 그리로, 새 이름이면 고른 범위에 이름 붙이기(엑셀 이름 상자처럼)
        const nm = nameBox.value.trim(), hit = book.names.get(nm.toUpperCase());
        if (hit && hit[0]) t = { ...hit[0], kind: "range" };
        else if (!VO && book.kind !== "csv" && /^[A-Za-z_\\ㄱ-힣][\w.ㄱ-힣]*$/.test(nm) && !/^[RC]$/i.test(nm) && !/^(TRUE|FALSE)$/i.test(nm)) {
          const g = workRange(), l = [{ sheet: cur.name, r1: g.r1, c1: g.c1, r2: g.r2, c2: g.c2 }]; l.label = nm;
          const before = new Map(book.names); book.names.set(nm.toUpperCase(), l); const after = new Map(book.names);
          undoS.push({ label: "이름 정의", custom: true, undo: () => { book.names = new Map(before); calc.reset(); changed(); }, redo: () => { book.names = new Map(after); calc.reset(); changed(); } }); redoS.length = 0;
          calc.reset(); changed(); Fx.status(`이름 '${nm}' = ${rangeName(g)}`); renderSel(); focusGrid(); return;
        }
        else { Fx.status("주소를 읽지 못했습니다 (예: B3, A1:C5)"); return; }
      }
      if (t.sheet) { const s = calc.sheet(t.sheet); if (s && s !== cur) switchSheet(s); }
      const mode = t.kind === "cols" ? "cols" : t.kind === "rows" ? "rows" : "cells";
      setSel(t.r1, t.c1, t.r2, t.c2, mode); ensureVisible(t.r1, t.c1); focusGrid();
    });
    fInput.addEventListener("focus", () => { if (!editing && !VO) startEdit("edit", null, fInput); });
    fInput.addEventListener("input", () => { if (!editing) startEdit("edit", null, fInput); onEditInput(); });
    fInput.addEventListener("keydown", (e) => { e.stopPropagation(); if (e.isComposing || e.keyCode === 229) return; if (!editing) return; if (e.key === "Enter" && !e.altKey) { e.preventDefault(); commitEdit(); focusGrid(); renderSel(); return; } editKey(e, fInput); });
    fInput.addEventListener("blur", () => { setTimeout(() => { if (editing && editing.src === fInput && document.activeElement !== fInput && !pointing) { commitEdit(); renderSel(); } }, 0); });
    let pointing = false;
    scroller.addEventListener("mousedown", () => { pointing = !!(editing && editing.src === fInput && pointable()); setTimeout(() => { pointing = false; }, 0); }, true);
    fInput.addEventListener("mousedown", (e) => e.stopPropagation());

    // =====================================================================
    // 저장
    // =====================================================================
    // 저장 단계별 시간(기록 창 · 성능 시험에서 본다)
    let ST0 = 0; const st = (l) => { const n = performance.now(); Fx.L(`저장 단계 ${l} ${Math.round(n - ST0)}ms`); ST0 = n; };
    async function getBytes() {
      ST0 = performance.now();
      bgFinishNow(); st("마저 읽기");
      if (editing) { commitEdit(); }
      if (!dirtyOnce) return ctx.bytes;
      if (saveMode === "csv") return saveCsv();
      calc.computeAll(); st("다시 계산");
      if (saveMode === "exceljs") return saveExcelJS();
      if (saveMode === "xls") return saveXls();
      return saveSheetJS(saveMode === "sheetjs-xls" ? "biff8" : "xlsx");
    }
    function saveCsv() {
      const { enc, bom, eol, delim, endNL } = csvInfo, sh = book.sheets[0];
      const e = calc.ext(sh); let lastRow = e.mr;
      for (const r of sh.rowMeta.keys()) if (r > lastRow && sh.rowMeta.get(r).n > 1) lastRow = Math.max(lastRow, r);
      const q = (s) => (s.includes(delim) || s.includes('"') || s.includes("\n") || s.includes("\r") ? '"' + s.replace(/"/g, '""') + '"' : s);
      const lines = [];
      // 행마다 쓰인 마지막 칸
      const lastCol = new Map(); for (const k of sh.cells.keys()) { const r = KR(k), c = KC(k); if ((lastCol.get(r) ?? -1) < c) lastCol.set(r, c); }
      let last = lastRow; while (last >= 0 && !lastCol.has(last)) last--;
      for (let r = 0; r <= last; r++) {
        const n = Math.max((lastCol.get(r) ?? -1) + 1, (sh.rowMeta.get(r) || {}).n || 0);
        const row = [];
        for (let c = 0; c < n; c++) { const cell = sh.cells.get(K(r, c)); row.push(q(!cell ? "" : cell.f != null ? "=" + cell.f : cell.v == null ? "" : String(cell.v))); }
        lines.push(row.join(delim));
      }
      const out = lines.join(eol) + (endNL ? eol : "");
      if (enc === "utf-8") { const b = new TextEncoder().encode(out); if (!bom) return b; const o = new Uint8Array(b.length + 3); o.set([0xef, 0xbb, 0xbf]); o.set(b, 3); return o; }
      return new Uint8Array(cptable.utils.encode(949, out));
    }
    const BIG_SAVE = (() => { const q = /[?&]sheetBigSave=(\d+)/.exec(location.search || ""); return q ? +q[1] : 200000; })();   // sheetBigSave: 시험용(작은 시트도 직접 쓰기)
    const XL_ERRORS = ["#NULL!", "#DIV/0!", "#VALUE!", "#REF!", "#NAME?", "#NUM!", "#N/A"];
    async function saveExcelJS() {
      const wb = book.wb, direct = [];
      const keep = new Set(book.sheets.map((s) => s.ws).filter(Boolean));
      for (const ws of [...wb.worksheets]) if (!keep.has(ws)) wb.removeWorksheet(ws.id);
      try { wb.definedNames.model = []; } catch {}   // 이름은 zip 단계에서 직접 쓴다(넓은 범위 이름도 가볍게)
      book.sheets.forEach((sh, idx) => {
        let ws = sh.ws;
        if (!ws) { ws = sh.ws = wb.addWorksheet(sh.name); }
        if (ws.name !== sh.name) ws.name = sh.name;
        ws.orderNo = idx;
        ws._rows = []; ws._merges = {}; ws._columns = [];
        try { writeTables(sh, ws); } catch (e) { Fx.L("표 저장 실패 " + (e && e.stack || e)); }
        for (const [c, m] of [...sh.colMeta].sort((a, b) => a[0] - b[0])) {
          const col = ws.getColumn(c + 1);
          if (m.style) col.style = m.style;
          if (m.w != null) col.width = Math.max(0, Math.round((m.w - 5) / 7 * 100) / 100);
          if (m.hidden) col.hidden = true;
          if (m.outline) col.outlineLevel = m.outline;
        }
        for (const [r, m] of sh.rowMeta) {
          if (m.h == null && !m.hidden && !m.fh && !m.outline) continue;
          const row = ws.getRow(r + 1);
          if (m.h != null) row.height = Math.round(m.h * 0.75 * 100) / 100;
          if (m.hidden || m.fh) row.hidden = true;
          if (m.outline) row.outlineLevel = m.outline;
        }
        const dp = sh.cells.size >= BIG_SAVE ? directPlan(sh, sortedCells(sh)) : null; if (dp) { direct.push(dp); st(" ─ 대표 칸 고르기"); }
        const keys = dp ? null : [...sh.cells.keys()].sort((a, b) => a - b);
        for (const k of dp ? dp.excel : keys) {
          const cell = sh.cells.get(k), xc = ws.getCell(KR(k) + 1, KC(k) + 1);
          if (cell.f != null) {
            const r = calc.computed(sh, k); let result;
            if (r instanceof FE) result = XL_ERRORS.includes(r.error) ? { error: r.error } : undefined;
            else result = r;
            const fv = { formula: C.addXlfn(cell.f) }; if (result !== undefined) fv.result = result;
            if (cell.arr) { fv.shareType = "array"; fv.ref = cell.arr; }
            xc.value = fv;
          } else if (cell.link) xc.value = { text: cell.v == null ? cell.link : textAt(sh, KR(k), KC(k)), hyperlink: cell.link };
          else xc.value = cell.v == null ? null : cell.v;
          if (cell.s) xc.style = cell.s;   // 새 칸은 이미 빈 서식 — 빈 {} 를 넣으면 10만 칸에서 서식 목록 작업만 늘어난다
          if (cell.note) xc.note = cell.note;
        }
        for (const m of sh.merges) { try { ws.mergeCellsWithoutStyle(m.r1 + 1, m.c1 + 1, m.r2 + 1, m.c2 + 1); } catch (e) { Fx.L("병합 저장 실패 " + e.message); } }
        ws._media = (ws._media || []).filter((m) => m.type !== "image");
        const v0 = (ws.views && ws.views[0]) || {};
        const fz = sh.freeze;
        if (fz && fz.split && (fz.r || fz.c)) {
          // 나누기 위치(1/20 pt) = 머리 칸(가로 머리 높이 20px · 행 번호 너비 25px) + 위·왼쪽 창 픽셀 크기. 1px = 0.75pt = 15 twip
          const spx = sh.split || { tr: 0, lc: 0 }, live = sh === cur, br = live ? rowAt(scroller.scrollTop) : spx.br || spx.tr, bc = live ? colAt(scroller.scrollLeft) : spx.bc || spx.lc;
          const n = { ...v0, state: "split", xSplit: fz.c ? Math.round((fz.px + SPLIT_HX) * 15) : 0, ySplit: fz.r ? Math.round((fz.py + SPLIT_HY) * 15) : 0, topLeftCell: addr(br, bc), activePane: fz.r && fz.c ? "bottomRight" : fz.r ? "bottomLeft" : "topRight" };
          ws.views = [n];
        }
        else if (fz && (fz.r || fz.c)) ws.views = [{ ...v0, state: "frozen", xSplit: fz.c, ySplit: fz.r, topLeftCell: addr(fz.r, fz.c) }];
        else if (v0.state === "frozen" || v0.state === "split") { const n = { ...v0, state: "normal" }; delete n.xSplit; delete n.ySplit; delete n.topLeftCell; ws.views = [n]; }
        ws.properties = { ...(ws.properties || {}) };
        if (sh.tabColor) ws.properties.tabColor = { argb: "FF" + sh.tabColor.replace("#", "").toUpperCase() }; else delete ws.properties.tabColor;
        if (sh.filter) ws.autoFilter = rangeName({ r1: sh.filter.r, c1: sh.filter.c1, r2: fEnd(sh, sh.filter), c2: sh.filter.c2 }); else ws.autoFilter = undefined;
        try { writeExtras(sh, ws); } catch (e) { Fx.L("부가 정보 저장 실패 " + (e && e.stack || e)); }
        for (const im of sh.objs) {
          if (im.kind !== "image") continue;
          if (im.imageId == null) im.imageId = wb.addImage({ base64: u8ToB64(im.bytes), extension: im.ext === "jpg" ? "jpeg" : im.ext });
          ws.addImage(im.imageId, { tl: { nativeCol: im.col, nativeColOff: Math.round(im.colOff * 9525), nativeRow: im.row, nativeRowOff: Math.round(im.rowOff * 9525) }, ext: { width: Math.round(im.w), height: Math.round(im.h) }, editAs: "oneCell" });
        }
      });
      st("칸 옮기기");
      wb.calcProperties = { ...(wb.calcProperties || {}), fullCalcOnLoad: true };
      // 큰 문서는 압축을 가볍게(저장 시간 대부분이 압축) — 파일은 조금 커진다
      const nCells = book.sheets.reduce((a, s) => a + s.cells.size, 0);
      if (wb._themes && !Object.keys(wb._themes).length) wb._themes = undefined;   // 테마 없는 원본: ExcelJS 가 theme1 관계만 쓰고 파일은 빠뜨림 → 기본 테마로
      let out = new Uint8Array(await wb.xlsx.writeBuffer({ zip: { compression: "DEFLATE", compressionOptions: { level: nCells > 300000 ? 1 : 6 } } })); st("ExcelJS 쓰기");
      if (direct.length) { out = await directWrite(out, direct); st("큰 시트 칸 직접 쓰기"); }
      // 도형 · 차트 덧붙이기
      const draws = book.sheets.map((sh) => ({ name: sh.name, objs: sh.objs.filter((o) => o.kind !== "image").map((o) => {
        const x = pxCol(sh, o.col) + o.colOff, y = pxRow(sh, o.row) + o.rowOff;
        return { o: o.kind === "chart" && o.dirtySpec ? { ...o, spec: liveSpec(o) || o.spec } : o, a: { from: { col: o.col, colOff: o.colOff, row: o.row, rowOff: o.rowOff }, to: anchorPx(sh, x + o.w, y + o.h), box: { x, y, w: o.w, h: o.h } } };
      }) }));
      if (draws.some((d) => d.objs.length)) out = await FxSheetDraw.write(out, draws, (ref) => refVals(ref));
      st("도형·차트");
      out = await finishZip(out); st("zip 마무리");
      if (window.FxSheetKeep && book.keep && (book.keep.vba || (book.keep.pivots || []).length || (book.keep.other || []).length)) {
        try { out = await FxSheetKeep.carry(ctx.bytes, out, { sheets: book.sheets.map((s) => ({ orig: s.origName || null, name: s.name })), pivotSpecs: pivotSpecs(), getVal: (sn, r, c) => { const s = calc.sheet(sn); return s ? calc.value(s, r, c) : null; } }); }
        catch (e) { Fx.L("피벗·매크로 옮기기 실패 " + (e && e.stack || e)); Fx.status("피벗 표·매크로를 옮겨 싣지 못했습니다: " + e.message); }
        st("옮겨 싣기");
      }
      return out;
    }
    // ---- 큰 시트 저장: 칸 수백만 개를 ExcelJS 셀 객체로 만들면 느리다(셀 객체 · 서식 합치기 · 가비지 수집).
    // 서식(+값 종류)마다 대표 칸 하나와 복잡한 칸(링크 · 메모 · 배열 수식 · 병합 · 특수 값)만 ExcelJS 로 쓰고,
    // 나머지는 ExcelJS 가 쓴 대표 칸의 s 번호 · 공유 문자열 목록을 이어 받아 sheetData 를 직접 쓴다. 결과는 ExcelJS 가 쓴 것과 같은 모양
    // 칸을 열쇠 순서(행 → 열)로: Map 순서가 이미 맞으면 그대로, 아니면 행별 셈 정렬(큰 열쇠 Map.get 을 피한다)
    function sortedCells(sh) {
      const n = sh.cells.size, ks = new Float64Array(n), cs = new Array(n); let i = 0, sorted = true, prev = -1, maxR = 0;
      for (const [k, c] of sh.cells) { ks[i] = k; cs[i++] = c; if (k < prev) sorted = false; prev = k; const r = KR(k); if (r > maxR) maxR = r; }
      if (sorted) return { ks, cs };
      const pos = new Uint32Array(maxR + 2); for (i = 0; i < n; i++) pos[KR(ks[i]) + 1]++;
      for (let r = 1; r < pos.length; r++) pos[r] += pos[r - 1];
      const start = pos.slice(), ks2 = new Float64Array(n), cs2 = new Array(n);
      for (i = 0; i < n; i++) { const p = pos[KR(ks[i])]++; ks2[p] = ks[i]; cs2[p] = cs[i]; }
      for (let r = 0; r <= maxR; r++) {
        const a = start[r], b = start[r + 1]; let ok = true; for (let x = a + 1; x < b; x++) if (ks2[x] < ks2[x - 1]) { ok = false; break; }
        if (ok) continue;
        const seg = []; for (let x = a; x < b; x++) seg.push([ks2[x], cs2[x]]); seg.sort((u, v) => u[0] - v[0]); seg.forEach((e, t) => { ks2[a + t] = e[0]; cs2[a + t] = e[1]; });
      }
      return { ks: ks2, cs: cs2 };
    }
    function directPlan(sh, so) {
      const { ks, cs } = so, n = ks.length, excel = [], isGen = new Uint8Array(n), vals = new Array(n), reps = new Map(), NONE = {};
      const inMerge = sh.merges.length ? (r, c) => sh.merges.some((m) => r >= m.r1 && r <= m.r2 && c >= m.c1 && c <= m.c2) : null;
      const simple = (v) => v == null || typeof v === "number" || typeof v === "string" || typeof v === "boolean" || v instanceof FE;
      const colSt = []; for (const [c, m] of sh.colMeta) if (m.style) colSt[c] = m.style;
      let strRep = false;
      for (let i = 0; i < n; i++) {
        const k = ks[i], cell = cs[i], c = KC(k);
        let val = cell.v;
        if (cell.f != null) { if (cell.arr) { excel.push(i); continue; } val = calc.computed(sh, k); if (!simple(val)) { excel.push(i); continue; } }
        if (cell.link || cell.note || !simple(cell.v) || (inMerge && inMerge(KR(k), c))) { excel.push(i); continue; }
        vals[i] = val;
        const so2 = cell.s || colSt[c] || NONE, cls = typeof val === "number" ? "n" : "o";
        let m = reps.get(so2); if (!m) reps.set(so2, (m = {}));
        if (m[cls] == null) { m[cls] = k; excel.push(i); continue; }
        if (!strRep && cell.f == null && typeof val === "string") { strRep = true; excel.push(i); continue; }
        isGen[i] = 1;
      }
      return { sh, ks, cs, vals, isGen, excel: excel.map((i) => ks[i]), reps, NONE, colSt };
    }
    async function directWrite(out, plans) {
      const zip = await JSZip.loadAsync(out); st(" ─ zip 열기");
      const wx = await zip.file("xl/workbook.xml").async("string"), rx = await zip.file("xl/_rels/workbook.xml.rels").async("string");
      const unesc = (t) => t.replace(/&(lt|gt|quot|apos|amp);/g, (m, e) => ({ lt: "<", gt: ">", quot: '"', apos: "'", amp: "&" })[e]);
      const esc = (t) => xmlEsc(String(t).replace(/[\x00-\x08\x0B\x0C\x0E-\x1F\x7F]/g, ""));
      // 공유 문자열: ExcelJS 목록 뒤에 잇는다(같은 글자는 기존 번호를 쓴다)
      const sstF = zip.file("xl/sharedStrings.xml"); let sstX = sstF ? await sstF.async("string") : null;
      const sMap = new Map(), sAdd = []; let sN = 0, sRefs = 0;
      if (sstX) { const re = /<si>([\s\S]*?)<\/si>/g; let m; while ((m = re.exec(sstX))) { const t = /^<t(?: xml:space="preserve")?>([^<]*)<\/t>$/.exec(m[1]); if (t && !sMap.has(unesc(t[1]))) sMap.set(unesc(t[1]), sN); sN++; } sRefs = +((/<sst\b[^>]*\bcount="(\d+)"/.exec(sstX) || [])[1] || sN); }
      const sIdx = (t) => { let i = sMap.get(t); if (i == null) { i = sN + sAdd.length; sAdd.push(t); sMap.set(t, i); } sRefs++; return i; };
      for (const P of plans) {
        const { sh, ks, cs, vals, isGen, reps, NONE, colSt } = P;
        const find = (k) => { let lo = 0, hi = ks.length - 1; while (lo <= hi) { const md = (lo + hi) >> 1; if (ks[md] < k) lo = md + 1; else if (ks[md] > k) hi = md - 1; else return md; } return -1; };
        const inGen = (k) => { const i = find(k); return i >= 0 && isGen[i] === 1; };
        const se = new RegExp(`<sheet\\b[^>]*\\bname="${xmlEsc(sh.name).replace(/[.*+?^${}()|[\]\\]/g, "\\$&")}"[^>]*>`).exec(wx); if (!se) throw new Error("시트를 못 찾음 " + sh.name);
        const id = (/\br:id="([^"]+)"/.exec(se[0]) || [])[1], rel = new RegExp(`<Relationship\\b[^>]*\\bId="${id}"[^>]*>`).exec(rx);
        const tg = rel && (/\bTarget="([^"]+)"/.exec(rel[0]) || [])[1]; if (!tg) throw new Error("시트 경로를 못 찾음 " + sh.name);
        const path = tg.startsWith("/") ? tg.slice(1) : "xl/" + tg.replace(/^\.\//, "");
        const sx = await zip.file(path).async("string");
        const a = sx.indexOf("<sheetData"), b0 = sx.indexOf("</sheetData>"), selfClose = /^<sheetData\s*\/>/.test(sx.slice(a));
        if (a < 0) throw new Error("sheetData 없음");
        const b = selfClose ? sx.indexOf(">", a) + 1 : b0 + "</sheetData>".length;
        // ExcelJS 가 쓴 칸: 주소 → xml, 대표 칸의 s 번호
        const exRows = new Map(), sOf = new Map();
        const body = selfClose ? "" : sx.slice(sx.indexOf(">", a) + 1, b0);
        const cre = /<c r="([A-Z]+)(\d+)"([^>]*?)(?:\/>|>[\s\S]*?<\/c>)/g; let m;
        while ((m = cre.exec(body))) { const r = +m[2] - 1, c = C.parseRef(m[1] + "1").c1; let L = exRows.get(r); if (!L) exRows.set(r, (L = [])); L.push([c, m[0]]); sOf.set(K(r, c), +((/\bs="(\d+)"/.exec(m[3]) || [])[1] || 0)); }
        for (const [r, mm] of sh.rowMeta) if (mm.h != null && !exRows.has(r)) exRows.set(r, []);   // 높이만 있는 빈 행도 ExcelJS 처럼 쓴다
        const sid = new Map(); for (const [so, x] of reps) sid.set(so, { n: x.n != null ? sOf.get(x.n) || 0 : null, o: x.o != null ? sOf.get(x.o) || 0 : null });
        const CN = []; const cn = (c) => CN[c] || (CN[c] = colName(c));
        const chunks = []; let bytes = 0; const enc = new TextEncoder();
        const pushStr = (t) => { const u = enc.encode(t); chunks.push(u); bytes += u.length; };
        const rowA = (r) => { const mm = sh.rowMeta.get(r) || {}; let t = `<row r="${r + 1}"`; if (mm.h != null) t += ` ht="${Math.round(mm.h * 0.75 * 100) / 100}" customHeight="1"`; if (mm.hidden || mm.fh) t += ' hidden="1"'; t += ' x14ac:dyDescent="0.25"'; if (mm.outline) t += ` outlineLevel="${mm.outline}"`; return t; };
        const parts = { push: pushStr }; let line = "", curR = -1, rmin = 0, rmax = 0, any = false;
        // dimension: ExcelJS Range.expand 와 같은 규칙(쓴 행마다 그 행의 첫 · 끝 열, 높이만 있는 행은 0)
        const D = { t: 0, l: 0, b: 0, r: 0 }, dexp = (r1, mn, mx) => { any = true; if (!D.t || r1 < D.t) D.t = r1; if (!D.l || mn < D.l) D.l = mn; if (!D.b || r1 > D.b) D.b = r1; if (!D.r || mx > D.r) D.r = mx; };
        const seen = (c) => { c++; if (!rmin || rmin > c) rmin = c; if (rmax < c) rmax = c; };
        const exR = [...exRows.keys()].sort((x, y) => x - y); let ei = 0;
        const flushEx = (upto) => { while (ei < exR.length && exR[ei] < upto) { const r = exR[ei++], L = exRows.get(r).filter(([c]) => !inGen(K(r, c))); if (!L.length) { if ((sh.rowMeta.get(r) || {}).h != null) { parts.push(rowA(r) + "/>"); dexp(r + 1, 0, 0); } continue; } parts.push(rowA(r) + ">" + L.map((x) => x[1]).join("") + "</row>"); dexp(r + 1, L[0][0] + 1, L[L.length - 1][0] + 1); } };
        let exInRow = null, exJ = 0;
        const closeRow = () => { if (curR < 0) return; if (exInRow) while (exJ < exInRow.length) { const x = exInRow[exJ++]; line += x[1]; seen(x[0]); } parts.push(line + "</row>"); line = ""; dexp(curR + 1, rmin, rmax); };
        for (let gi = 0; gi < ks.length; gi++) {
          if (!isGen[gi]) continue;
          const k = ks[gi], r = KR(k), c = KC(k), cell = cs[gi];
          if (r !== curR) {
            closeRow(); flushEx(r); curR = r;
            exInRow = exRows.has(r) ? exRows.get(r).filter(([c2]) => !inGen(K(r, c2))) : null; exJ = 0; if (exInRow) { if (ei < exR.length && exR[ei] === r) ei++; }
            line = rowA(r) + ">"; rmin = rmax = 0;
          }
          if (exInRow) while (exJ < exInRow.length && exInRow[exJ][0] < c) { const x = exInRow[exJ++]; line += x[1]; seen(x[0]); }
          seen(c);
          const so = cell.s || colSt[c] || NONE, f = cell.f, val = vals[gi], ids = sid.get(so), si = ids ? (typeof val === "number" ? ids.n : ids.o) : 0;
          const sa = si ? ` s="${si}"` : "", ref = cn(c) + (r + 1);
          let x;
          if (f != null) {
            const fx = `<f>${esc(C.addXlfn(f))}</f>`;
            if (val == null) x = `<c r="${ref}"${sa}>${fx}</c>`;
            else if (val instanceof FE) x = XL_ERRORS.includes(val.error) ? `<c r="${ref}"${sa} t="e">${fx}<v>${val.error}</v></c>` : `<c r="${ref}"${sa}>${fx}</c>`;
            else if (typeof val === "number") x = `<c r="${ref}"${sa}>${fx}<v>${val}</v></c>`;
            else if (typeof val === "boolean") x = `<c r="${ref}"${sa} t="b">${fx}<v>${val ? 1 : 0}</v></c>`;
            else x = `<c r="${ref}"${sa} t="str">${fx}<v>${esc(val)}</v></c>`;
          } else if (val == null) { if (!si) continue; x = `<c r="${ref}"${sa}/>`; }
          else if (typeof val === "number") x = `<c r="${ref}"${sa}><v>${val}</v></c>`;
          else if (typeof val === "boolean") x = `<c r="${ref}"${sa} t="b"><v>${val ? 1 : 0}</v></c>`;
          else if (val instanceof FE) x = `<c r="${ref}"${sa} t="e"><v>${val.error}</v></c>`;
          else x = sstX ? `<c r="${ref}"${sa} t="s"><v>${sIdx(val)}</v></c>` : `<c r="${ref}"${sa} t="inlineStr"><is><t xml:space="preserve">${esc(val)}</t></is></c>`;
          line += x;
          if (line.length > 65536) { parts.push(line); line = ""; }
        }
        closeRow(); flushEx(Infinity); st(" ─ 칸 글 만들기");
        let head = sx.slice(0, a) + "<sheetData>";
        if (any) head = head.replace(/<dimension ref="[^"]*"\/>/, `<dimension ref="${colName(Math.max(0, D.l - 1)) + Math.max(1, D.t)}:${colName(Math.max(0, D.r - 1)) + Math.max(1, D.b)}"/>`);
        const h8 = enc.encode(head), t8 = enc.encode("</sheetData>" + sx.slice(b)), all = new Uint8Array(h8.length + bytes + t8.length);
        all.set(h8, 0); let o = h8.length; for (const u of chunks) { all.set(u, o); o += u.length; } all.set(t8, o);
        zip.file(path, all); st(" ─ 이어 붙이기");
      }
      if (sstX && sAdd.length) {
        const items = sAdd.map((t) => `<si><t${/^\s|\s$|\n/.test(t) ? ' xml:space="preserve"' : ""}>${esc(t)}</t></si>`).join("");
        sstX = sstX.replace(/<sst\b[^>]*>/, (h) => h.replace(/\bcount="\d+"/, `count="${sRefs}"`).replace(/\buniqueCount="\d+"/, `uniqueCount="${sN + sAdd.length}"`)).replace("</sst>", items + "</sst>");
        zip.file("xl/sharedStrings.xml", sstX);
      }
      const z = new Uint8Array(await zip.generateAsync({ type: "uint8array", compression: "DEFLATE", compressionOptions: { level: 1 } })); st(" ─ 압축");
      return z;
    }
    function saveSheetJS(bookType) {
      const xwb = book.xwb || XLSX.utils.book_new();
      const ERRN = { "#NULL!": 0x00, "#DIV/0!": 0x07, "#VALUE!": 0x0f, "#REF!": 0x17, "#NAME?": 0x1d, "#NUM!": 0x24, "#N/A": 0x2a };
      const toX = (v) => {
        if (v == null) return { t: "z" };
        if (v instanceof FE) return { t: "e", v: ERRN[v.error] ?? 0x2a, w: v.error };
        if (typeof v === "number") return { t: "n", v };
        if (typeof v === "boolean") return { t: "b", v };
        return { t: "s", v: String(v) };
      };
      const sheets = {};
      for (const sh of book.sheets) {
        const ws = {}; let mr = 0, mc = 0;
        for (const [k, cell] of sh.cells) {
          const r = KR(k), c = KC(k);
          let x;
          if (cell.f != null) { x = toX(calc.computed(sh, k)); if (x.t === "z") x = { t: "n", v: 0 }; x.f = cell.f; }
          else { x = toX(calc.plain(cell)); if (x.t === "z" && !(cell.s && cell.s.numFmt)) continue; }
          if (cell.s && cell.s.numFmt && cell.s.numFmt !== "General") x.z = cell.s.numFmt;
          ws[XLSX.utils.encode_cell({ r, c })] = x; mr = Math.max(mr, r); mc = Math.max(mc, c);
        }
        ws["!ref"] = XLSX.utils.encode_range({ s: { r: 0, c: 0 }, e: { r: mr, c: mc } });
        if (sh.merges.length) ws["!merges"] = sh.merges.map((m) => ({ s: { r: m.r1, c: m.c1 }, e: { r: m.r2, c: m.c2 } }));
        const cols = []; for (const [c, m] of sh.colMeta) if (c <= mc + 50) cols[c] = { wpx: m.w != null ? m.w : sh.defW, hidden: !!m.hidden };
        if (cols.length) { for (let i = 0; i < cols.length; i++) if (!cols[i]) cols[i] = { wpx: sh.defW }; ws["!cols"] = cols; }
        const rows = []; for (const [r, m] of sh.rowMeta) if (r <= mr && (m.h != null || m.hidden || m.fh)) rows[r] = { hpx: m.h != null ? m.h : sh.defH, hidden: !!(m.hidden || m.fh) };
        if (rows.length) ws["!rows"] = rows;
        sheets[sh.name] = ws;
      }
      xwb.SheetNames = book.sheets.map((s) => s.name); xwb.Sheets = sheets;
      xwb.Workbook = xwb.Workbook || {};
      xwb.Workbook.Sheets = book.sheets.map((s) => ({ name: s.name, Hidden: s.hidden ? 1 : 0 }));
      return new Uint8Array(XLSX.write(xwb, { bookType, type: "array", cellStyles: true }));
    }

    // =====================================================================
    // 엑셀 부가 기능 ① 읽기 · 쓰기: 조건부 서식 · 유효성 · 인쇄 설정 · 표 · 보호 · 쪽 나누기 · 메모 · 이름
    // (읽기 함수는 열 때 먼저 불리므로 아래 const 에 기대지 않는다)
    // =====================================================================
    function refsOf(str) { const out = []; for (const p of String(str || "").split(/[\s,]+/)) { if (!p) continue; const t = C.parseRef(p.replace(/^range:/, "")); if (t) out.push({ r1: t.r1, c1: t.c1, r2: t.r2, c2: t.c2 }); } return out; }
    // 칸마다 풀린 유효성 규칙 → 같은 규칙끼리 직사각형으로 묶기
    function dvGroups(model) {
      const groups = new Map();
      for (const [key, rule] of Object.entries(model || {})) {
        if (!rule) continue; const j = JSON.stringify(rule); let g = groups.get(j); if (!g) groups.set(j, (g = { rule, cells: [], ranges: [] }));
        const t = C.parseRef(key.replace(/^range:/, "")); if (!t) continue;
        if (t.r1 === t.r2 && t.c1 === t.c2) g.cells.push([t.r1, t.c1]); else g.ranges.push({ r1: t.r1, c1: t.c1, r2: t.r2, c2: t.c2 });
      }
      const out = [];
      for (const g of groups.values()) {
        const byC = new Map(); for (const [r, c] of g.cells) { let a = byC.get(c); if (!a) byC.set(c, (a = [])); a.push(r); }
        const runs = [], open = new Map();
        for (const [c, rows] of [...byC].sort((a, b) => a[0] - b[0])) {
          rows.sort((a, b) => a - b);
          let s0 = rows[0], p = rows[0];
          for (let i = 1; i <= rows.length; i++) {
            if (i < rows.length && rows[i] === p + 1) { p = rows[i]; continue; }
            const key = s0 + ":" + p, prev = open.get(key);
            if (prev && prev.c2 === c - 1) prev.c2 = c; else { const x = { r1: s0, r2: p, c1: c, c2: c }; runs.push(x); open.set(key, x); }
            if (i < rows.length) s0 = p = rows[i];
          }
        }
        out.push({ rule: g.rule, ranges: [...g.ranges, ...runs] });
      }
      return out;
    }
    function readExtras(sh, ws) {
      sh.cf = (ws.conditionalFormattings || []).map((x) => ({ ranges: refsOf(x.ref), rules: (x.rules || []).filter(Boolean) })).filter((x) => x.ranges.length && x.rules.length);
      sh.dv = dvGroups(ws.dataValidations && ws.dataValidations.model);
      const ps = ws.pageSetup || {}, hf = ws.headerFooter || {};
      sh.page = { paperSize: ps.paperSize || 9, orientation: ps.orientation || "portrait", margins: ps.margins ? { ...ps.margins } : null, scale: ps.scale || 100, fitToPage: !!ps.fitToPage, fitToWidth: ps.fitToWidth ?? 1, fitToHeight: ps.fitToHeight ?? 1, printArea: ps.printArea || null, printTitlesRow: ps.printTitlesRow || null, printTitlesColumn: ps.printTitlesColumn || null, showGridLines: !!ps.showGridLines, horizontalCentered: !!ps.horizontalCentered, verticalCentered: !!ps.verticalCentered, pageOrder: ps.pageOrder || "downThenOver", firstPageNumber: ps.useFirstPageNumber ? ps.firstPageNumber : undefined, header: hf.oddHeader || "", footer: hf.oddFooter || "" };
      sh.tables = Object.values(ws.tables || {}).map((t) => { const m = t.table || t.model || t; const g = C.parseRef(m.tableRef || m.ref || ""); return g ? { name: m.name || m.displayName, g: { r1: g.r1, c1: g.c1, r2: g.r2, c2: g.c2 }, style: { ...(m.style || {}) }, header: m.headerRow !== false, totals: !!m.totalsRow, obj: t } : null; }).filter(Boolean);
      sh.protect = ws.sheetProtection && ws.sheetProtection.sheet ? { ...ws.sheetProtection } : null;
    }
    // 원본 zip: 쪽 나누기 · 메모(빈 칸 포함) · 이름(상수·지역 이름 포함)
    async function scanZip() {
      if (!window.JSZip) return;
      const zip = await JSZip.loadAsync(ctx.bytes), RNS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
      const X = (s) => new DOMParser().parseFromString(s, "application/xml");
      const read = async (p) => { if (fastXml && fastXml.has(p)) return fastXml.get(p); const f = zip.file(p); return f ? f.async("string") : null; };
      const relsOf = async (p) => { const t = await read(p.replace(/([^/]+)$/, "_rels/$1.rels")); if (!t) return []; return [...X(t).getElementsByTagName("Relationship")].map((r) => ({ id: r.getAttribute("Id"), type: r.getAttribute("Type") || "", target: r.getAttribute("Target") || "" })); };
      const res = (base, t) => { if (t.startsWith("/")) return t.slice(1); const a = base.split("/"); a.pop(); for (const x of t.split("/")) { if (x === "..") a.pop(); else if (x !== ".") a.push(x); } return a.join("/"); };
      const wbt = await read("xl/workbook.xml"); if (!wbt) return;
      const wd = X(wbt), wrels = await relsOf("xl/workbook.xml"), sheetEls = [...wd.getElementsByTagNameNS("*", "sheet")];
      const names = new Map(), raw = [], advRaw = [];
      // 색 기준 필터를 읽으려고 styles.xml 의 dxf 색만 미리 읽어 둔다
      { const st = await read("xl/styles.xml"); dxfRead = []; if (st && /<dxfs\b/.test(st)) { const dx = X((/<dxfs\b[\s\S]*?<\/dxfs>/.exec(st) || ["<dxfs/>"])[0].replace("<dxfs", `<dxfs xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"`)); const col = (n) => { if (!n) return null; const o = {}; for (const a of ["rgb", "theme", "tint", "indexed"]) if (n.getAttribute(a) != null) o[a === "rgb" ? "argb" : a] = a === "rgb" ? n.getAttribute(a) : +n.getAttribute(a); return o; }; for (const d of dx.getElementsByTagNameNS("*", "dxf")) { const pf = d.getElementsByTagNameNS("*", "patternFill")[0], fn = d.getElementsByTagNameNS("*", "font")[0]; dxfRead.push({ fill: pf ? col(pf.getElementsByTagNameNS("*", "bgColor")[0] || pf.getElementsByTagNameNS("*", "fgColor")[0]) : null, font: fn ? col(fn.getElementsByTagNameNS("*", "color")[0]) : null }); } } }
      for (const d of wd.getElementsByTagNameNS("*", "definedName")) {
        const name = d.getAttribute("name") || "", text = d.textContent || "", local = d.getAttribute("localSheetId"), hidden = /^(1|true)$/.test(d.getAttribute("hidden") || "");
        if (/^_xlnm\.(_FilterDatabase|Criteria|Extract)$/i.test(name) && local != null && sheetEls[+local]) { const sh = book.sheets.find((s) => s.origName === sheetEls[+local].getAttribute("name")), t = C.parseRef(text.split(",")[0].replace(/^.*!/, "").replace(/\$/g, "")); if (sh && t) { advRaw.push({ sh, kind: name.slice(6).toLowerCase(), g: { r1: t.r1, c1: t.c1, r2: t.r2, c2: t.c2 } }); } continue; }
        if (/^_xlnm\./i.test(name)) continue;
        const lsh = local != null && sheetEls[+local] ? book.sheets.find((s) => s.origName === sheetEls[+local].getAttribute("name")) || null : null;
        const t = C.parseRef(text);
        if (t && t.sheet && !names.has(name.toUpperCase())) { const l = [{ sheet: t.sheet, r1: t.r1, c1: t.c1, r2: t.r2, c2: t.c2 }]; l.label = name; l.local = lsh; l.hidden = hidden; names.set(name.toUpperCase(), l); }
        else raw.push({ name, text, local: lsh, hidden });
      }
      if (names.size || raw.length) { book.names = names; book.namesRaw = raw; }
      // 고급 필터: 목록(_FilterDatabase)과 조건(Criteria)이 있고 자동 필터가 없으면 숨은 행을 고급 필터 숨김으로
      for (const a of advRaw.filter((x) => x.kind === "criteria" || x.kind === "extract")) {
        const db = advRaw.find((x) => x.sh === a.sh && x.kind === "_filterdatabase"); if (!db || (a.sh.filter && a.kind === "criteria")) continue;
        const sh = a.sh; sh.advFilter = sh.advFilter || { list: db.g, crit: null, unique: false, extract: null };
        if (a.kind === "criteria") { sh.advFilter.crit = a.g; for (let r = db.g.r1 + 1; r <= db.g.r2; r++) { const m = sh.rowMeta.get(r); if (m && m.hidden) { const n = { ...m, fh: true }; delete n.hidden; sh.rowMeta.set(r, n); } } }
        else { let r2 = a.g.r1; while (r2 < MAXR - 1 && sh.cells.has(K(r2 + 1, a.g.c1))) r2++; sh.advFilter.extract = { r1: a.g.r1, c1: a.g.c1, r2, c2: a.g.c1 + (db.g.c2 - db.g.c1) }; }
      }
      for (const se of sheetEls) {
        const nm = se.getAttribute("name"), id = se.getAttributeNS(RNS, "id") || se.getAttribute("r:id"), rel = wrels.find((r) => r.id === id); if (!rel) continue;
        const sh = book.sheets.find((s) => s.origName === nm); if (!sh) continue;
        const path = res("xl/workbook.xml", rel.target), xml = await read(path); if (!xml) continue;
        const brk = (tag) => { const m = new RegExp(`<(?:\\w+:)?${tag}\\b[^>]*>([\\s\\S]*?)</(?:\\w+:)?${tag}>`).exec(xml); if (!m) return []; const o = []; m[1].replace(/<(?:\w+:)?brk\b[^>]*?\bid="(\d+)"/g, (x, n) => o.push(+n)); return o.filter((n) => n > 0); };
        sh.rowBreaks = brk("rowBreaks"); sh.colBreaks = brk("colBreaks");
        try { readSheetXml(sh, xml); } catch (e) { Fx.L("시트 XML 부가 정보 읽기 실패 " + e); }
        // 문서 안 링크(location 만 있는 hyperlink) — ExcelJS 가 버리므로 여기서 "#시트!칸" 으로
        { const hs = xml.lastIndexOf("<hyperlinks"); if (hs >= 0) xml.slice(hs, xml.indexOf("</hyperlinks>", hs)).replace(/<hyperlink\b[^>]*>/g, (m) => {
          if (/\br:id=/.test(m)) return m; const ref = /\bref="([^"]+)"/.exec(m), loc = /\blocation="([^"]*)"/.exec(m); if (!ref || !loc) return m;
          const t = C.parseRef(ref[1].split(":")[0]); if (!t) return m;
          const k = K(t.r1, t.c1), c = sh.cells.get(k), L = "#" + C.xmlText(loc[1]);
          if (c) { if (!c.link) c.link = L; } else sh.cells.set(k, { v: null, link: L });
          return m;
        }); }
        for (const r of await relsOf(path)) if (/\/comments$/.test(r.type)) {
          const cx = await read(res(path, r.target)); if (!cx) continue;
          for (const cm of X(cx).getElementsByTagNameNS("*", "comment")) {
            const t = C.parseRef(cm.getAttribute("ref") || ""); if (!t) continue;
            const txt = [...cm.getElementsByTagNameNS("*", "t")].map((n) => n.textContent).join("");
            const k = K(t.r1, t.c1), cell = sh.cells.get(k); if (cell) { if (!cell.note) cell.note = txt; } else sh.cells.set(k, { v: null, note: txt });
          }
        }
      }
    }
    // 표(ListObject) — ExcelJS 표 객체의 범위·열 이름을 지금 칸에 맞춘다
    function writeTables(sh, ws) {
      ws.tables = ws.tables || {};
      const keepN = new Set();
      for (const t of sh.tables) {
        const g = t.g, heads = [];
        for (let c = g.c1; c <= g.c2; c++) heads.push(String(textAt(sh, g.r1, c) || "열" + (c - g.c1 + 1)));
        if (!t.obj) t.obj = ws.addTable({ name: t.name, displayName: t.name, ref: addr(g.r1, g.c1), headerRow: t.header, totalsRow: false, style: t.style, columns: heads.map((name) => ({ name, filterButton: true })), rows: [] });
        const m = t.obj.table || t.obj.model;
        m.name = t.name; m.displayName = t.name; m.ref = addr(g.r1, g.c1); m.tableRef = rangeName(g); m.style = t.style;
        if (t.header) m.autoFilterRef = rangeName({ ...g, r2: t.totals ? g.r2 - 1 : g.r2 });
        if (!m.columns || m.columns.length !== heads.length) m.columns = heads.map((name, i) => ({ ...((m.columns || [])[i] || { filterButton: true }), name }));
        else if (t.header) m.columns.forEach((col, i) => { col.name = heads[i]; });
        keepN.add(t.name); ws.tables[t.name] = t.obj;
      }
      for (const k of Object.keys(ws.tables)) if (!keepN.has(k)) delete ws.tables[k];
    }
    function writeExtras(sh, ws) {
      ws.state = sh.hidden ? (sh.hidden === "veryHidden" ? "veryHidden" : "hidden") : "visible";
      ws.conditionalFormattings = (sh.cf || []).map((x) => ({ ref: x.ranges.map(rangeName).join(" "), rules: x.rules }));
      const dv = {}; for (const d of sh.dv || []) for (const g of d.ranges) dv[rangeName(g)] = d.rule;
      if (ws.dataValidations) ws.dataValidations.model = dv;
      const p = sh.page;
      if (p) {
        const ps = { ...(ws.pageSetup || {}) };
        Object.assign(ps, { paperSize: p.paperSize, orientation: p.orientation, scale: p.scale, fitToPage: p.fitToPage, fitToWidth: p.fitToWidth, fitToHeight: p.fitToHeight, showGridLines: p.showGridLines, horizontalCentered: p.horizontalCentered, verticalCentered: p.verticalCentered, pageOrder: p.pageOrder });
        if (p.firstPageNumber) { ps.firstPageNumber = p.firstPageNumber; ps.useFirstPageNumber = true; }
        if (p.margins) ps.margins = { ...p.margins };
        for (const k of ["printArea", "printTitlesRow", "printTitlesColumn"]) delete ps[k];   // 인쇄 영역 · 제목은 zip 단계 이름(_xlnm.*)으로 직접 쓴다
        ws.pageSetup = ps;
        const hf = { ...(ws.headerFooter || {}) };
        if (p.header) hf.oddHeader = p.header; else delete hf.oddHeader;
        if (p.footer) hf.oddFooter = p.footer; else delete hf.oddFooter;
        ws.headerFooter = hf;
      }
      ws.rowBreaks = (sh.rowBreaks || []).map((id) => ({ id, max: 16383, man: 1 }));
      ws.sheetProtection = sh.protect ? { ...sh.protect } : null;
    }
    const xmlEsc = (s) => String(s).replace(/&/g, "&amp;").replace(/</g, "&lt;").replace(/>/g, "&gt;").replace(/"/g, "&quot;");
    function absRange(g) {
      if (g.r1 === 0 && g.r2 >= MAXR - 1) return "$" + colName(g.c1) + ":$" + colName(g.c2);
      if (g.c1 === 0 && g.c2 >= MAXC - 1) return "$" + (g.r1 + 1) + ":$" + (g.r2 + 1);
      const a = "$" + colName(g.c1) + "$" + (g.r1 + 1);
      return g.r1 === g.r2 && g.c1 === g.c2 ? a : a + ":$" + colName(g.c2) + "$" + (g.r2 + 1);
    }
    function namesXml() {
      let x = "";
      const attrs = (l) => { const i = l.local ? book.sheets.indexOf(l.local) : -1; return (i >= 0 ? ` localSheetId="${i}"` : "") + (l.hidden ? ' hidden="1"' : ""); };
      for (const l of book.names.values()) {
        const g = l[0], s = g && calc.sheet(g.sheet); if (!s || (l.local && !book.sheets.includes(l.local))) continue;
        x += `<definedName name="${xmlEsc(l.label || "")}"${attrs(l)}>${xmlEsc(C.quoteSheet(s.name) + "!" + absRange(g))}</definedName>`;
      }
      for (const n of book.namesRaw || []) { if (n.local && !book.sheets.includes(n.local)) continue; x += `<definedName name="${xmlEsc(n.name)}"${attrs(n)}>${xmlEsc(n.text)}</definedName>`; }
      return x;
    }
    // 인쇄 영역 · 인쇄 제목 → _xlnm.Print_Area / _xlnm.Print_Titles (여러 영역은 쉼표로 한 이름에)
    function printNamesXml() {
      let x = "";
      book.sheets.forEach((sh, i) => {
        const p = sh.page; if (!p) return;
        const q = C.quoteSheet(sh.name) + "!";
        const areas = String(p.printArea || "").split(/&&|,/).map((a) => C.parseRef(a.trim().replace(/^.*!/, ""))).filter(Boolean);
        if (areas.length) x += `<definedName name="_xlnm.Print_Area" localSheetId="${i}">${xmlEsc(areas.map((g) => q + absRange(g)).join(","))}</definedName>`;
        const tr = p.printTitlesRow && C.parseRef(String(p.printTitlesRow).replace(/^.*!/, "")), tc = p.printTitlesColumn && C.parseRef(String(p.printTitlesColumn).replace(/^.*!/, ""));
        const tt = [tc && q + "$" + colName(tc.c1) + ":$" + colName(tc.c2), tr && q + "$" + (tr.r1 + 1) + ":$" + (tr.r2 + 1)].filter(Boolean);
        if (tt.length) x += `<definedName name="_xlnm.Print_Titles" localSheetId="${i}">${xmlEsc(tt.join(","))}</definedName>`;
      });
      return x;
    }
    // ExcelJS 가 못 쓰는 것: 이름(넓은 범위·상수) · 열 쪽 나누기
    async function finishZip(out) {
      const nx = namesXml() + printNamesXml() + advNamesXml();
      // 시트 XML 을 손봐야 하는 시트: 열 쪽 나누기 · 표(+메모 순서) · 스파크라인 · 시나리오 · 필터 조건
      const intLink = (s) => { for (const c of s.cells.values()) if (c.link && c.link[0] === "#") return true; return false; };
      const need = book.sheets.filter((s) => (s.colBreaks && s.colBreaks.length) || (s.tables && s.tables.length) || sheetXmlNeeded(s) || intLink(s));
      if (!nx && !need.length) return out;
      dxfAdd = null;
      const zip = await JSZip.loadAsync(out);
      let wx = await zip.file("xl/workbook.xml").async("string");
      if (nx) {
        if (/<definedNames>/.test(wx)) wx = wx.replace("</definedNames>", nx + "</definedNames>");
        else if (/<definedNames\s*\/>/.test(wx)) wx = wx.replace(/<definedNames\s*\/>/, "<definedNames>" + nx + "</definedNames>");
        else wx = wx.replace("</sheets>", "</sheets><definedNames>" + nx + "</definedNames>");
        zip.file("xl/workbook.xml", wx);
      }
      // 색 기준 필터: styles.xml 의 <dxfs> 에 서식을 더하고 그 번호를 쓴다
      let stx = null, dxfNew = [];
      if (need.some((s) => s.filter && [...s.filter.crit.values()].some((v) => v && v.kind === "color")) && zip.file("xl/styles.xml")) {
        stx = await zip.file("xl/styles.xml").async("string");
        const base = (/<dxfs\b[^>]*count="(\d+)"/.exec(stx) || [0, (stx.match(/<dxf>/g) || []).length])[1] | 0;
        dxfAdd = (x) => { const i = dxfNew.indexOf(x); if (i >= 0) return base + i; dxfNew.push(x); return base + dxfNew.length - 1; };
      }
      if (need.length) {
        const X = (s) => new DOMParser().parseFromString(s, "application/xml");
        const wd = X(wx), rels = [...X(await zip.file("xl/_rels/workbook.xml.rels").async("string")).getElementsByTagName("Relationship")];
        for (const sh of need) {
          const se = [...wd.getElementsByTagNameNS("*", "sheet")].find((n) => n.getAttribute("name") === sh.name); if (!se) continue;
          const id = se.getAttributeNS("http://schemas.openxmlformats.org/officeDocument/2006/relationships", "id") || se.getAttribute("r:id");
          const rel = rels.find((r) => r.getAttribute("Id") === id); if (!rel) continue;
          const t = rel.getAttribute("Target"), path = t.startsWith("/") ? t.slice(1) : "xl/" + t.replace(/^\.\//, "");
          let sx = await zip.file(path).async("string");
          const before = (sx2, tags, tag) => { const m = new RegExp(`<(${tags})\\b`).exec(sx2); return m ? sx2.slice(0, m.index) + tag + sx2.slice(m.index) : sx2.replace("</worksheet>", tag + "</worksheet>"); };
          if (sh.colBreaks && sh.colBreaks.length) sx = before(sx, "customProperties|cellWatches|ignoredErrors|smartTags|drawing|legacyDrawing|legacyDrawingHF|picture|oleObjects|controls|webPublishItems|tableParts|extLst", `<colBreaks count="${sh.colBreaks.length}" manualBreakCount="${sh.colBreaks.length}">${sh.colBreaks.map((c) => `<brk id="${c}" max="1048575" man="1"/>`).join("")}</colBreaks>`);
          // ExcelJS 가 표+메모 시트에서 <legacyDrawing> 을 <tableParts> 뒤에 쓴다 → 앞으로
          const tp = sx.indexOf("<tableParts"), m = /<legacyDrawing\b[^>]*\/>/.exec(sx);
          if (tp >= 0 && m && m.index > tp) { sx = sx.slice(0, m.index) + sx.slice(m.index + m[0].length); sx = before(sx, "legacyDrawingHF|picture|oleObjects|controls|webPublishItems|tableParts", m[0]); }
          sx = patchSheetXml(sh, sx, before);
          zip.file(path, sx);
        }
      }
      if (stx && dxfNew.length) {
        if (/<dxfs\b[^>]*\/>/.test(stx)) stx = stx.replace(/<dxfs\b[^>]*\/>/, `<dxfs count="${dxfNew.length}">${dxfNew.join("")}</dxfs>`);
        else if (/<dxfs\b/.test(stx)) stx = stx.replace(/<dxfs\b[^>]*>([\s\S]*?)<\/dxfs>/, (m, inner) => { const n = (inner.match(/<dxf>/g) || []).length + dxfNew.length; return `<dxfs count="${n}">${inner}${dxfNew.join("")}</dxfs>`; });
        else { const x = `<dxfs count="${dxfNew.length}">${dxfNew.join("")}</dxfs>`; stx = /<tableStyles\b/.test(stx) ? stx.replace(/<tableStyles\b/, x + "<tableStyles") : /<colors\b/.test(stx) ? stx.replace(/<colors\b/, x + "<colors") : /<extLst>/.test(stx) ? stx.replace(/<extLst>/, x + "<extLst>") : stx.replace("</styleSheet>", x + "</styleSheet>"); }
        zip.file("xl/styles.xml", stx);
      }
      dxfAdd = null;
      return await zip.generateAsync({ type: "uint8array", compression: "DEFLATE", compressionOptions: { level: book.sheets.reduce((a, s) => a + s.cells.size, 0) > 300000 ? 1 : 6 } });
    }
    // xls(BIFF8) 직접 쓰기 — 값 · 수식 · 서식 · 열 너비 · 행 높이 · 병합 · 틀 고정 · 이름
    function saveXls() {
      const model = { sheets: book.sheets.map((sh) => {
        const cells = [];
        for (const [k, cell] of sh.cells) {
          let v = cell.f != null ? calc.computed(sh, k) : calc.plain(cell);
          if (isErr(v)) v = { error: v.error }; else if (v != null && typeof v === "object") v = null;
          cells.push({ r: KR(k), c: KC(k), v, f: cell.f != null ? cell.f : undefined, s: cell.s });
        }
        return { name: sh.name, hidden: !!sh.hidden, grid: sh.grid, defW: sh.defW, defH: sh.defH, freeze: sh.freeze || null, tabColor: sh.tabColor || null, cells,
          cols: [...sh.colMeta].map(([c, m]) => ({ c, wpx: m.w != null ? m.w : sh.defW, hidden: !!m.hidden, s: m.style })),
          rows: [...sh.rowMeta].filter(([, m]) => m.h != null || m.hidden || m.fh).map(([r, m]) => ({ r, hpx: m.h != null ? m.h : sh.defH, hidden: !!(m.hidden || m.fh) })),
          merges: sh.merges };
      }), names: [...book.names.values()].filter((l) => l[0] && !l.local).map((l) => ({ name: l.label || "", sheet: l[0].sheet, r1: l[0].r1, c1: l[0].c1, r2: l[0].r2, c2: l[0].c2 })) };
      const out = FxSheetXls.write(model);
      const objs = book.sheets.reduce((a, s) => a + s.objs.length, 0), extra = book.sheets.some((s) => s.cf.length || s.dv.length || s.tables.length);
      let notes = false; for (const s of book.sheets) { for (const c of s.cells.values()) if (c.note || c.link) { notes = true; break; } if (notes) break; }
      const msg = [];
      if (out.skipped) msg.push(`수식 ${out.skipped}개는 xls 형식으로 옮기지 못해 값만 저장`);
      if (out.dropped) msg.push(`xls 한도(65536행·256열) 밖 ${out.dropped}칸 빠짐`);
      if (objs) msg.push(`그림·도형·차트 ${objs}개는 xls 에 저장되지 않음`);
      if (extra || notes) msg.push("조건부 서식·유효성·표·메모·하이퍼링크는 xls 에 저장되지 않음");
      Fx.status(msg.length ? "xls 저장: " + msg.join(" · ") + " — 모두 지키려면 xlsx 로 저장하세요" : "xls 로 저장했습니다(서식·수식 포함)");
      return out;
    }
    // 행·열 끼우기/지우기 때 범위 옮기기 — null 이면 다 지워짐
    function adjG(g, axis, at, n) {
      const A = axis === "r" ? ["r1", "r2"] : ["c1", "c2"], lim = axis === "r" ? MAXR - 1 : MAXC - 1;
      let p1 = g[A[0]], p2 = g[A[1]];
      if (p1 === 0 && p2 >= lim) return g;
      if (n > 0) { if (p1 >= at) p1 += n; if (p2 >= at) p2 += n; }
      else { const d2 = at - n - 1; if (p1 >= at && p2 <= d2) return null; p1 = p1 < at ? p1 : p1 > d2 ? p1 + n : at; p2 = p2 < at ? p2 : p2 > d2 ? p2 + n : at - 1; }
      if (p1 > lim) return null;
      return { ...g, [A[0]]: p1, [A[1]]: Math.min(p2, lim) };
    }
    function shiftExtras(sh, axis, at, n) {
      const mg = (list) => list.map((g) => adjG(g, axis, at, n)).filter(Boolean);
      sh.cf = sh.cf.map((x) => ({ ...x, ranges: mg(x.ranges) })).filter((x) => x.ranges.length);
      sh.dv = sh.dv.map((x) => ({ ...x, ranges: mg(x.ranges) })).filter((x) => x.ranges.length);
      sh.tables = sh.tables.map((t) => { if (t.header && axis === "r" && n < 0 && t.g.r1 >= at && t.g.r1 < at - n) return null; const g = adjG(t.g, axis, at, n); return g ? { ...t, g } : null; }).filter(Boolean);
      if (sh.page) {
        const p = { ...sh.page };
        if (p.printArea) { const l = String(p.printArea).split(/&&|,/).map((x) => C.parseRef(x.trim().replace(/^.*!/, ""))).filter(Boolean).map((t) => adjG({ r1: t.r1, c1: t.c1, r2: t.r2, c2: t.c2 }, axis, at, n)).filter(Boolean); p.printArea = l.length ? l.map(rangeName).join(",") : null; }
        if (axis === "r" && p.printTitlesRow) { const t = C.parseRef(String(p.printTitlesRow).replace(/^.*!/, "")); const g = t && adjG({ r1: t.r1, r2: t.r2, c1: 0, c2: MAXC - 1 }, "r", at, n); p.printTitlesRow = g ? `${g.r1 + 1}:${g.r2 + 1}` : null; }
        if (axis === "c" && p.printTitlesColumn) { const t = C.parseRef(String(p.printTitlesColumn).replace(/^.*!/, "")); const g = t && adjG({ c1: t.c1, c2: t.c2, r1: 0, r2: MAXR - 1 }, "c", at, n); p.printTitlesColumn = g ? `${colName(g.c1)}:${colName(g.c2)}` : null; }
        sh.page = p;
      }
      const sb = (list) => [...new Set(list.map((b) => (b < at ? b : n < 0 && b < at - n ? at : b + n)).filter((b) => b > 0))].sort((a, b) => a - b);
      if (axis === "r") sh.rowBreaks = sb(sh.rowBreaks || []); else sh.colBreaks = sb(sh.colBreaks || []);
      if (sh.filter) {
        const f = sh.filter, g = adjG({ r1: f.r, r2: f.r, c1: f.c1, c2: f.c2 }, axis, at, n), g2 = f.r2 != null && axis === "r" ? adjG({ r1: f.r, r2: f.r2, c1: f.c1, c2: f.c2 }, axis, at, n) : null;
        if (!g) sh.filter = null;
        else { const crit = new Map(); for (const [c, v] of f.crit || []) { const nc = axis === "c" ? (c < at ? c : n < 0 && c < at - n ? -1 : c + n) : c; if (nc >= 0) crit.set(nc, v); } sh.filter = { ...f, r: g.r1, c1: g.c1, c2: g.c2, crit }; if (g2) sh.filter.r2 = g2.r2; }
      }
      const mv = (r, c) => { const g = adjG({ r1: r, r2: r, c1: c, c2: c }, axis, at, n); return g ? { r: g.r1, c: g.c1 } : null; };
      if (sh.sparks && sh.sparks.length) sh.sparks = sh.sparks.map((g) => ({ ...g, items: g.items.map((it) => { const a = mv(it.at.r, it.at.c); if (!a) return null; let src = it.src; try { src = C.shiftRefs("=" + it.src, sh.name, sh.name, axis, at, n).replace(/^=/, ""); } catch (e) { /* 그대로 */ } return /#REF!/.test(src) ? null : { src, at: a }; }).filter(Boolean) })).filter((g) => g.items.length);
      if (sh.scen && sh.scen.list.length) sh.scen = { ...sh.scen, list: sh.scen.list.map((x) => ({ ...x, cells: x.cells.map((c) => { const a = mv(c.r, c.c); return a ? { ...c, ...a } : null; }).filter(Boolean) })).filter((x) => x.cells.length) };
      if (sh.advFilter) { const a = sh.advFilter, l = adjG(a.list, axis, at, n); sh.advFilter = l ? { ...a, list: l, crit: a.crit && adjG(a.crit, axis, at, n), extract: a.extract && adjG(a.extract, axis, at, n) } : null; }
      if (sh.ignoreErr && sh.ignoreErr.size) sh.ignoreErr = new Set([...sh.ignoreErr].map((k) => { const a = mv(KR(k), KC(k)); return a ? K(a.r, a.c) : -1; }).filter((k) => k >= 0));
    }

    // =====================================================================
    // 엑셀 부가 기능 ② 화면: 조건부 서식 · 표 서식 · 메모 · 하이퍼링크 · 유효성 목록 · 보호
    // =====================================================================
    const clamp01 = (x) => (x < 0 ? 0 : x > 1 ? 1 : isNaN(x) ? 0 : x);
    const cfKey = (v) => (typeof v === "string" ? "s" + v.toLowerCase() : typeof v + String(v));
    const pctl = (a, p) => { if (!a.length) return 0; const x = (a.length - 1) * p, i = Math.floor(x); return i + 1 < a.length ? a[i] + (x - i) * (a[i + 1] - a[i]) : a[i]; };
    function cfStats(sh, blk) {
      if (cfCache.ver !== dataVer) { cfCache.ver = dataVer; cfCache.m.clear(); }
      let st = cfCache.m.get(blk); if (st) return st;
      const e = calc.ext(sh), nums = [], cnt = new Map(); let n = 0;
      for (const g of blk.ranges) {
        const r2 = Math.min(g.r2, e.mr), c2 = Math.min(g.c2, e.mc);
        for (let r = g.r1; r <= r2 && n < 300000; r++) for (let c = g.c1; c <= c2; c++, n++) {
          const v = calc.value(sh, r, c);
          if (typeof v === "number") nums.push(v);
          if (v != null && v !== "" && !isErr(v)) { const key = cfKey(v); cnt.set(key, (cnt.get(key) || 0) + 1); }
        }
      }
      nums.sort((a, b) => a - b);
      st = { nums, cnt, min: nums.length ? nums[0] : 0, max: nums.length ? nums[nums.length - 1] : 0, avg: nums.length ? nums.reduce((a, b) => a + b, 0) / nums.length : 0 };
      cfCache.m.set(blk, st); return st;
    }
    const toNumF = (x) => (x instanceof Date ? C.dateToSerial(x) : typeof x === "number" ? x : x == null || x === "" ? 0 : typeof x === "boolean" ? +x : (isNaN(+x) ? null : +x));
    function cfvo(sh, blk, o, st, def) {
      if (!o) return def; const v = parseFloat(o.value);
      switch (o.type) {
        case "min": case "autoMin": return st.min;
        case "max": case "autoMax": return st.max;
        case "num": return isNaN(v) ? def : v;
        case "percent": return st.min + (st.max - st.min) * (v || 0) / 100;
        case "percentile": return pctl(st.nums, (v || 0) / 100);
        case "formula": { const g = blk.ranges[0]; const x = calc.evalAt(sh, String(o.value).replace(/^=/, ""), g.r1, g.c1); return typeof x === "number" ? x : def; }
      }
      return def;
    }
    // 규칙 수식은 첫 범위 왼쪽 위 칸 기준 상대 참조
    const cfF = (sh, blk, f, r, c) => { const g = blk.ranges[0]; return calc.evalAt(sh, C.moveRefs(String(f).replace(/^=/, ""), r - g.r1, c - g.c1), r, c); };
    const truthy = (x) => x === true || (typeof x === "number" && x !== 0);
    function cfMatch(sh, blk, rule, r, c, v, st) {
      switch (rule.type) {
        case "cellIs": {
          if (isErr(v)) return false;
          const fs = rule.formulae || [], a = cfF(sh, blk, fs[0] ?? "0", r, c);
          const cmp = (x, y) => {
            if (typeof y === "string" || typeof x === "string") { const xs = x == null ? "" : String(x).toLowerCase(), ys = y == null ? "" : String(y).toLowerCase(); return typeof x === "number" ? -1 : xs < ys ? -1 : xs > ys ? 1 : 0; }
            const xn = toNumF(x), yn = toNumF(y); return xn == null || yn == null ? NaN : xn - yn;
          };
          const d = cmp(v, a);
          switch (rule.operator) {
            case "equal": return d === 0; case "notEqual": return d !== 0;
            case "greaterThan": return d > 0; case "lessThan": return d < 0;
            case "greaterThanOrEqual": return d >= 0; case "lessThanOrEqual": return d <= 0;
            case "between": case "notBetween": { const b = cfF(sh, blk, fs[1] ?? "0", r, c), x = toNumF(v), lo = Math.min(toNumF(a), toNumF(b)), hi = Math.max(toNumF(a), toNumF(b)); const inn = x != null && x >= lo && x <= hi; return rule.operator === "between" ? inn : !inn; }
          }
          return false;
        }
        case "expression": return truthy(cfF(sh, blk, (rule.formulae || [])[0] || "FALSE", r, c));
        case "containsText": case "notContainsText": case "beginsWith": case "endsWith": {
          const t = String(rule.text || "").toLowerCase(), s = v == null || isErr(v) ? "" : String(v).toLowerCase(), op = rule.operator || rule.type;
          if (!t && (rule.formulae || [])[0]) return truthy(cfF(sh, blk, rule.formulae[0], r, c));
          return op === "notContains" || op === "notContainsText" ? !s.includes(t) : op === "beginsWith" ? s.startsWith(t) : op === "endsWith" ? s.endsWith(t) : s.includes(t);
        }
        case "containsBlanks": return v == null || String(v).trim() === "";
        case "notContainsBlanks": return !(v == null || String(v).trim() === "");
        case "containsErrors": return isErr(v);
        case "notContainsErrors": return !isErr(v);
        case "top10": {
          if (typeof v !== "number" || !st.nums.length) return false;
          const a = st.nums, k = rule.percent ? Math.max(1, Math.floor(a.length * (rule.rank || 10) / 100)) : Math.min(a.length, rule.rank || 10);
          return rule.bottom ? v <= a[k - 1] : v >= a[a.length - k];
        }
        case "aboveAverage": { if (typeof v !== "number") return false; const eq = !!rule.equalAverage; return rule.aboveAverage === false ? (eq ? v <= st.avg : v < st.avg) : (eq ? v >= st.avg : v > st.avg); }
        case "duplicateValues": return v != null && v !== "" && !isErr(v) && (st.cnt.get(cfKey(v)) || 0) > 1;
        case "uniqueValues": return v != null && v !== "" && !isErr(v) && (st.cnt.get(cfKey(v)) || 0) === 1;
      }
      return false;
    }
    function cfStyle(rule) {
      const s = rule.style || {}, o = {};
      const fl = s.fill; if (fl) { const col = xlColor(fl.bgColor, null) || xlColor(fl.fgColor, null); if (col) o.fill = col; }
      const f = s.font;
      if (f) {
        let css = ""; const col = xlColor(f.color, null); if (col) css += "color:" + col + ";";
        if (f.bold) css += "font-weight:bold;"; if (f.italic) css += "font-style:italic;";
        const d = [f.underline && "underline", f.strike && "line-through"].filter(Boolean).join(" "); if (d) css += "text-decoration:" + d + ";";
        if (css) { o.font = css; o.fontObj = f; }
      }
      return o;
    }
    const mix = (a, b, t) => { const p = (s) => (s.match(/\d+/g) || [255, 255, 255]).map(Number); const A = p(a), B = p(b); return `rgb(${A.slice(0, 3).map((x, i) => Math.round(x + (B[i] - x) * t)).join(",")})`; };
    function iconOf(set, i, n) {
      const s = String(set || "3TrafficLights1"), t = n > 1 ? i / (n - 1) : 1;
      const col = t > 0.75 ? "rgb(99,190,123)" : t < 0.25 ? "rgb(248,105,107)" : "rgb(255,192,0)";
      if (/Arrows/.test(s)) return { g: t > 0.75 ? "▲" : t < 0.25 ? "▼" : "▶", col };
      if (/Symbols|Signs/.test(s)) return { g: t > 0.75 ? "✔" : t < 0.25 ? "✖" : "!", col };
      if (/Flags/.test(s)) return { g: "⚑", col };
      if (/Stars/.test(s)) return { g: t > 0.75 ? "★" : t < 0.25 ? "☆" : "✬", col: "rgb(255,192,0)" };
      return { g: "●", col };
    }
    function tableTheme(t) {
      const nm = (t.style && t.style.theme) || "TableStyleMedium2", m = /(Light|Medium|Dark)(\d+)/.exec(nm) || [0, "Medium", "2"];
      const idx = (+m[2] - 1) % 7, acc = idx ? "#" + THEME[3 + idx] : "#404040";
      const tint = (hex, k) => { const v = hex.slice(1).match(/../g).map((x) => parseInt(x, 16)); return `rgb(${v.map((x) => Math.round(x + (255 - x) * k)).join(",")})`; };
      if (m[1] === "Light") return { head: null, headFont: "font-weight:bold;", band: tint(acc, 0.8), acc };
      if (m[1] === "Dark") return { head: "#000000", headFont: "color:#fff;font-weight:bold;", band: tint(acc, 0.4), acc };
      return { head: acc, headFont: "color:#fff;font-weight:bold;", band: tint(acc, 0.8), acc };
    }
    // 보이는 범위의 꾸밈: k → { tbg, tfont, fill, font, fontObj, bar, icon }
    function buildDeco(sh, r0, r1, c0, c1) {
      const m = new Map();
      for (const t of sh.tables || []) {
        const g = t.g; if (g.r2 < r0 || g.r1 > r1 || g.c2 < c0 || g.c1 > c1) continue;
        const th = tableTheme(t), stripes = !t.style || t.style.showRowStripes !== false;
        for (let r = Math.max(g.r1, r0); r <= Math.min(g.r2, r1); r++) for (let c = Math.max(g.c1, c0); c <= Math.min(g.c2, c1); c++) {
          const head = t.header && r === g.r1, tot = t.totals && r === g.r2, i = r - g.r1 - (t.header ? 1 : 0);
          let bg = null, font = null;
          if (head) { bg = th.head; font = th.headFont; } else if (tot) font = "font-weight:bold;"; else if (stripes && i % 2 === 0) bg = th.band;
          if (bg || font) m.set(K(r, c), { tbg: bg, tfont: font, thead: head });
        }
      }
      const pairs = []; for (const blk of sh.cf || []) for (const rule of blk.rules) pairs.push([blk, rule]);
      if (!pairs.length) return m;
      pairs.sort((a, b) => (a[1].priority || 0) - (b[1].priority || 0));
      for (const [blk, rule] of pairs) {
        let st = null; const s = /^(colorScale|dataBar|iconSet)$/.test(rule.type) ? null : cfStyle(rule);
        for (const g of blk.ranges) {
          if (g.r2 < r0 || g.r1 > r1 || g.c2 < c0 || g.c1 > c1) continue;
          if (!st) st = cfStats(sh, blk);
          for (let r = Math.max(g.r1, r0); r <= Math.min(g.r2, r1); r++) for (let c = Math.max(g.c1, c0); c <= Math.min(g.c2, c1); c++) {
            const k = K(r, c); let e = m.get(k); if (e && e.stop) continue;
            const v = calc.value(sh, r, c);
            if (rule.type === "colorScale") {
              if (typeof v !== "number") continue;
              const cols = (Array.isArray(rule.color) ? rule.color : [rule.color]).map((x) => xlColor(x, "rgb(255,255,255)")), cv = rule.cfvo || [];
              const lo = cfvo(sh, blk, cv[0], st, st.min), hi = cfvo(sh, blk, cv[cv.length - 1], st, st.max);
              let col;
              if (cols.length >= 3) { const mid = cfvo(sh, blk, cv[1], st, (lo + hi) / 2); col = v <= mid ? mix(cols[0], cols[1], mid === lo ? 1 : clamp01((v - lo) / (mid - lo))) : mix(cols[1], cols[2], hi === mid ? 1 : clamp01((v - mid) / (hi - mid))); }
              else col = mix(cols[0], cols[1] || cols[0], hi === lo ? 1 : clamp01((v - lo) / (hi - lo)));
              e = e || {}; if (!e.fill) e.fill = col; m.set(k, e); continue;
            }
            if (rule.type === "dataBar") {
              if (typeof v !== "number") continue;
              const cv = rule.cfvo || [], lo = cfvo(sh, blk, cv[0], st, Math.min(0, st.min)), hi = cfvo(sh, blk, cv[1], st, st.max);
              e = e || {}; if (!e.bar) e.bar = { p: hi === lo ? 1 : clamp01((v - lo) / (hi - lo)), color: xlColor(rule.color, "rgb(99,142,198)") }; m.set(k, e); continue;
            }
            if (rule.type === "iconSet") {
              if (typeof v !== "number") continue;
              const vals = (rule.cfvo || []).map((o) => cfvo(sh, blk, o, st, 0)), n = vals.length || 3; let i = 0;
              for (let j = 1; j < vals.length; j++) if (v >= vals[j]) i = j;
              e = e || {}; if (!e.icon) e.icon = iconOf(rule.iconSet, rule.reverse ? n - 1 - i : i, n); m.set(k, e); continue;
            }
            if (!cfMatch(sh, blk, rule, r, c, v, st)) continue;
            e = e || {}; if (s.fill && !e.fill) e.fill = s.fill; if (s.font && !e.font) { e.font = s.font; e.fontObj = s.fontObj; }
            if (rule.stopIfTrue) e.stop = true; m.set(k, e);
          }
        }
      }
      return m;
    }
    // ---- 유효성 ----
    function dvAt(sh, r, c) { for (const d of sh.dv || []) for (const g of d.ranges) if (r >= g.r1 && r <= g.r2 && c >= g.c1 && c <= g.c2) return d; return null; }
    function dvItems(sh, rule) {
      const f = String((rule.formulae || [])[0] ?? "").trim();
      if (/^".*"$/.test(f)) return f.slice(1, -1).split(",");
      const body = f.replace(/^=/, "");
      let t = C.parseRef(body);
      if (!t) { const l = book.names.get(body.toUpperCase()); if (l && l[0]) t = l[0]; }
      if (t) { const s = t.sheet ? calc.sheet(t.sheet) : sh; if (!s) return []; const e = calc.ext(s), out = []; for (let r = t.r1; r <= Math.min(t.r2, e.mr, t.r1 + 5000); r++) for (let c = t.c1; c <= Math.min(t.c2, e.mc); c++) { const x = textAt(s, r, c); if (x !== "") out.push(x); } return out; }
      return f ? f.split(",") : [];
    }
    function dvTest(sh, rule, v, r, c, d) {
      const fv = (f) => { if (f instanceof Date) return C.dateToSerial(f); if (typeof f === "number") return f; const x = calc.evalAt(sh, String(f ?? "0").replace(/^=/, ""), r, c); return typeof x === "number" ? x : toNumF(x); };
      const opOk = (x) => {
        const fs = rule.formulae || [], a = fv(fs[0]), b = fs.length > 1 ? fv(fs[1]) : null;
        switch (rule.operator || "between") {
          case "between": return x >= Math.min(a, b) && x <= Math.max(a, b);
          case "notBetween": return !(x >= Math.min(a, b) && x <= Math.max(a, b));
          case "equal": return x === a; case "notEqual": return x !== a;
          case "greaterThan": return x > a; case "lessThan": return x < a;
          case "greaterThanOrEqual": return x >= a; case "lessThanOrEqual": return x <= a;
        }
        return true;
      };
      switch (rule.type) {
        case "list": { const s = typeof v === "number" ? null : String(v).toLowerCase(); return dvItems(sh, rule).some((x) => (s == null ? toNumF(x) === v || String(x) === showVal(v, sh.cells.get(K(r, c))) : String(x).trim().toLowerCase() === s.trim())); }
        case "whole": return typeof v === "number" && Number.isInteger(v) && opOk(v);
        case "decimal": case "date": case "time": return typeof v === "number" && opOk(v);
        case "textLength": return opOk(String(v).length);
        case "custom": { const g = d.ranges[0]; return truthy(calc.evalAt(sh, C.moveRefs(String((rule.formulae || [])[0] || "TRUE").replace(/^=/, ""), r - g.r1, c - g.c1), r, c)); }
      }
      return true;
    }
    function dvViolation(sh, r, c, cell) {
      const d = dvAt(sh, r, c); if (!d || !cell || cell.f != null) return null;
      const v = calc.plain(cell); if (v == null || v === "") return null;
      return dvTest(sh, d.rule, v, r, c, d) ? null : d;
    }
    function dvPopup(x, y) {
      const d = dvAt(cur, sel.ar, sel.ac); if (!d) return;
      const box = el("div", "xs-dvlist"), cell = cur.cells.get(K(sel.ar, sel.ac)), now = cell ? textAt(cur, sel.ar, sel.ac) : "";
      for (const it of dvItems(cur, d.rule)) {
        const t = String(it).replace(/^\s+/, ""), it2 = el("div", "fx-item" + (t === now ? " on" : ""), t);
        it2.onmousedown = (e) => e.preventDefault();
        it2.onclick = () => { closePop(); if (guard()) return; begin("목록에서 고르기"); putCell(cur, K(sel.ar, sel.ac), parseInput(t, cur.cells.get(K(sel.ar, sel.ac)))); end(); focusGrid(); };
        box.append(it2);
      }
      if (!box.children.length) box.append(el("div", "fx-item dis", "(목록 비어 있음)"));
      pop(fake(x, y), box);
    }
    // ---- 보호 ----
    function isLocked(sh, r, c) { const s = styleOf(sh, r, c, sh.cells.get(K(r, c))); return !(s && s.protection && s.protection.locked === false); }
    function guard(g) {
      if (VO) { voMsg(); return true; }
      if (!cur || !cur.protect) return false;
      const list = g ? [g] : allSel().map((x) => workRange(x));
      let n = 0;
      for (const q of list) for (let r = q.r1; r <= q.r2; r++) for (let c = q.c1; c <= q.c2; c++) {
        if (++n > 20000) return false;
        if (isLocked(cur, r, c)) { msgBox("변경하려는 셀이 보호된 시트에 있습니다. 변경하려면 시트 보호를 해제하세요(검토 ▸ 시트 보호 해제)."); return true; }
      }
      return false;
    }
    async function xlHash(pw, saltB64, spin) {
      const salt = b64ToU8(saltB64), pb = new Uint8Array(pw.length * 2);
      for (let i = 0; i < pw.length; i++) { const c = pw.charCodeAt(i); pb[i * 2] = c & 255; pb[i * 2 + 1] = c >> 8; }
      const cat = new Uint8Array(salt.length + pb.length); cat.set(salt); cat.set(pb, salt.length);
      let h = new Uint8Array(await crypto.subtle.digest("SHA-512", cat));
      const it = new Uint8Array(68);
      for (let i = 0; i < spin; i++) { it.set(h, 0); it[64] = i & 255; it[65] = (i >>> 8) & 255; it[66] = (i >>> 16) & 255; it[67] = (i >>> 24) & 255; h = new Uint8Array(await crypto.subtle.digest("SHA-512", it)); }
      return u8ToB64(h);
    }
    // ---- 대화 상자 도구 ----
    function dialog(title, body, { okLabel = "확인", cancel = true, onOk, cls } = {}) {
      const back = el("div", "fx-dlg-back"), dlg = el("div", "fx-dlg xs-dlg" + (cls ? " " + cls : ""));
      const head = el("div", "fx-dlg-head", title), bodyEl = el("div", "fx-dlg-body xs-dlgbody"), foot = el("div", "fx-dlg-foot");
      bodyEl.append(body);
      const onEsc = (e) => { if (e.key === "Escape" && back.isConnected && !back.contains(e.target) && [...document.querySelectorAll(".fx-dlg-back")].pop() === back) { e.preventDefault(); e.stopPropagation(); close(); } };
      const close = () => { document.removeEventListener("keydown", onEsc, true); back.remove(); focusGrid(); };
      document.addEventListener("keydown", onEsc, true);
      const okb = el("button", "fx-btn fx-primary", okLabel);
      okb.onclick = async () => { if (onOk && (await onOk()) === false) return; close(); };
      if (cancel) { const nob = el("button", "fx-btn", "취소"); nob.onclick = close; foot.append(nob); }
      foot.append(okb);
      dlg.append(head, bodyEl, foot); back.append(dlg); document.body.append(back);
      back.addEventListener("keydown", (e) => { e.stopPropagation(); if (e.key === "Escape") close(); if (e.key === "Enter" && !/^(TEXTAREA|SELECT|BUTTON)$/.test(e.target.tagName)) { e.preventDefault(); okb.click(); } });
      back.addEventListener("mousedown", (e) => { if (e.target === back) close(); });
      setTimeout(() => { const f = bodyEl.querySelector("input:not([type=checkbox]):not([type=radio]),select,textarea") || okb; f.focus(); if (f.select) f.select(); }, 0);
      return { back, dlg, close, okb, foot, body: bodyEl };
    }
    const msgBox = (t, title = "한장") => dialog(title, el("div", "xs-msg", t), { cancel: false });
    const frow = (label, node) => { const d = el("label", "fx-dlg-row xs-dr"); d.append(el("span", null, label), node); return d; };
    const inp = (v, ph) => { const x = el("input", "fx-input"); x.value = v == null ? "" : v; if (ph) x.placeholder = ph; x.spellcheck = false; return x; };
    const selBox = (opts, v) => { const x = el("select", "fx-select"); for (const [k, l] of opts) { const o = el("option", null, l); o.value = k; x.append(o); } if (v != null) x.value = v; return x; };
    const chkBox = (label, v) => { const x = el("label", "xs-chk"); const i = el("input"); i.type = "checkbox"; i.checked = !!v; x.append(i, el("span", null, label)); x.i = i; return x; };
    const col = (...kids) => { const d = el("div", "fx-dlg-col"); d.append(...kids); return d; };
    // ---- 메모 ----
    const noteTip = el("div", "xs-notetip"); noteTip.style.display = "none"; document.body.append(noteTip);
    scroller.addEventListener("mousemove", (e) => {
      if (e.buttons) { noteTip.style.display = "none"; return; }
      const { r, c } = hitCell(e), m = mergeAt(cur, r, c), cell = cur.cells.get(K(m ? m.r1 : r, m ? m.c1 : c));
      const d = !cell ? null : cur.protect || cell.note ? cell : null;
      if (cell && cell.note) { noteTip.textContent = cell.note; noteTip.style.display = ""; noteTip.style.left = e.clientX + 14 + "px"; noteTip.style.top = e.clientY + 10 + "px"; }
      else if (cell && cell.link) { noteTip.textContent = cell.link + "\n(눌러서 열기)"; noteTip.style.display = ""; noteTip.style.left = e.clientX + 14 + "px"; noteTip.style.top = e.clientY + 10 + "px"; }
      else noteTip.style.display = "none";
      void d;
    });
    scroller.addEventListener("mouseleave", () => { noteTip.style.display = "none"; });
    function editNote() {
      if (guard({ r1: sel.ar, c1: sel.ac, r2: sel.ar, c2: sel.ac })) return;
      const k = K(sel.ar, sel.ac), cell = cur.cells.get(k), ta = el("textarea", "fx-input xs-notein"); ta.value = (cell && cell.note) || ""; ta.rows = 5;
      dialog(`메모 — ${addr(sel.ar, sel.ac)}`, col(ta), { onOk: () => { const v = ta.value; const old = cur.cells.get(k); if ((old && old.note || "") === v) return; begin(v ? "메모" : "메모 삭제"); const n = old ? { ...old } : { v: null }; if (v) n.note = v; else delete n.note; putCell(cur, k, n.v == null && n.f == null && !n.s && !n.note && !n.link ? null : n); end(); } });
    }
    function deleteNotes() {
      begin("메모 삭제"); let n = 0;
      for (const sg of allSel()) forCells(workRange(sg), (r, c, k) => { const o = cur.cells.get(k); if (!o || !o.note) return; const x = { ...o }; delete x.note; putCell(cur, k, x.v == null && x.f == null && !x.s && !x.link ? null : x); n++; });
      end(); Fx.status(n ? `메모 ${n}개를 지웠습니다` : "고른 칸에 메모가 없습니다");
    }
    // ---- 하이퍼링크 ----
    function linkDialog() {
      if (guard({ r1: sel.ar, c1: sel.ac, r2: sel.ar, c2: sel.ac })) return;
      const k = K(sel.ar, sel.ac), cell = cur.cells.get(k);
      const t = inp(cell ? textAt(cur, sel.ar, sel.ac) : "", "셀에 보일 글자"), u = inp((cell && cell.link) || "", "https://… · mailto:… · #시트!A1");
      const box = col(frow("표시", t), frow("주소", u), el("div", "xs-hint", "문서 안 위치는 #시트이름!A1 처럼 씁니다."));
      const d = dialog("하이퍼링크", box, { onOk: () => {
        const url = u.value.trim(), text = t.value; const old = cur.cells.get(k);
        begin(url ? "하이퍼링크" : "하이퍼링크 제거");
        const n = old ? { ...old } : { v: null };
        if (url) { n.link = url; if (n.f == null) n.v = text || url; } else delete n.link;
        putCell(cur, k, n.v == null && n.f == null && !n.s && !n.note && !n.link ? null : n); end();
      } });
      if (cell && cell.link) { const rm = el("button", "fx-btn", "링크 제거"); rm.onclick = () => { u.value = ""; d.okb.click(); }; d.foot.prepend(rm); }
    }
    function followLink(link) {
      if (!link) return;
      if (link.startsWith("#")) {
        const t = C.parseRef(link.slice(1)) || (() => { const l = book.names.get(link.slice(1).toUpperCase()); return l && l[0] ? { ...l[0] } : null; })();
        if (!t) { Fx.status("문서 안 위치를 찾지 못했습니다: " + link); return; }
        if (t.sheet) { const s = calc.sheet(t.sheet); if (s && s !== cur) switchSheet(s); }
        setSel(t.r1, t.c1, t.r2, t.c2); ensureVisible(t.r1, t.c1); return;
      }
      // 확장이 http · https · mailto 만 바깥 브라우저로 연다
      if (/^(https?:|mailto:)/i.test(link)) { try { Fx.vscode.postMessage({ type: "openLink", url: link }); } catch {} Fx.status("링크를 엽니다: " + link); }
      else { if (navigator.clipboard) navigator.clipboard.writeText(link).catch(() => {}); Fx.status("이 주소 형식은 바로 열 수 없어 클립보드에 복사했습니다: " + link); }
    }

    // =====================================================================
    // 엑셀 부가 기능 ③ 인쇄: 페이지 설정 · 쪽 나누기 · 미리보기 · PDF
    // =====================================================================
    const PAPER = { 9: [595.28, 841.89, "A4 (210×297mm)"], 8: [841.89, 1190.55, "A3 (297×420mm)"], 11: [419.53, 595.28, "A5 (148×210mm)"], 12: [728.5, 1031.8, "B4 (257×364mm)"], 13: [515.9, 728.5, "B5 (182×257mm)"], 1: [612, 792, "Letter"], 5: [612, 1008, "Legal"] };
    const DEF_MARGIN = { left: 0.7, right: 0.7, top: 0.75, bottom: 0.75, header: 0.3, footer: 0.3 };
    function pageOf(sh, over) {
      const p = { paperSize: 9, orientation: "portrait", scale: 100, fitToPage: false, fitToWidth: 1, fitToHeight: 1, showGridLines: false, header: "", footer: "", horizontalCentered: false, verticalCentered: false, pageOrder: "downThenOver", ...(sh.page || {}), ...(over || {}) };
      p.margins = { ...DEF_MARGIN, ...((sh.page && sh.page.margins) || {}), ...((over && over.margins) || {}) };
      return p;
    }
    function usedArea(sh) {
      const e = calc.ext(sh); let mr = e.mr, mc = e.mc;
      for (const m of sh.merges) { mr = Math.max(mr, m.r2); mc = Math.max(mc, m.c2); }
      for (const o of sh.objs) { const a = anchorPx(sh, pxCol(sh, o.col) + o.colOff + (o.w || 0), pxRow(sh, o.row) + o.rowOff + (o.h || 0)); mr = Math.max(mr, a.row); mc = Math.max(mc, a.col); }
      return mr < 0 || mc < 0 ? null : { r1: 0, c1: 0, r2: mr, c2: mc };
    }
    function printAreas(sh, p) {
      if (p.printArea) {
        const u = usedArea(sh) || { r2: 0, c2: 0 };
        const l = String(p.printArea).split(/&&|,/).map((x) => C.parseRef(x.trim().replace(/^.*!/, ""))).filter(Boolean).map((t) => ({ r1: t.r1, c1: t.c1, r2: t.r2 >= MAXR - 1 ? Math.max(t.r1, u.r2) : t.r2, c2: t.c2 >= MAXC - 1 ? Math.max(t.c1, u.c2) : t.c2 }));
        if (l.length) return l;
      }
      const u = usedArea(sh); return u ? [u] : [];
    }
    const titlesOf = (s, axis) => { if (!s) return null; const t = C.parseRef(String(s).replace(/^.*!/, "")); return t ? (axis === "r" ? [t.r1, t.r2] : [t.c1, t.c2]) : null; };
    // 쪽 나누기: pages = [{ A, rb:[r1,r2], cb:[c1,c2] }], s = 배율
    function paginate(sh, over) {
      const p = pageOf(sh, over);
      let [W, H] = PAPER[p.paperSize] || PAPER[9]; if (p.orientation === "landscape") [W, H] = [H, W];
      const m = p.margins, aw = W - (m.left + m.right) * 72, ah = H - (m.top + m.bottom) * 72;
      const tr = titlesOf(p.printTitlesRow, "r"), tc = titlesOf(p.printTitlesColumn, "c");
      const RHp = (r) => rh(sh, r) * 0.75, CWp = (c) => cw(sh, c) * 0.75;
      const sum = (a, b, f) => { let t = 0; for (let i = a; i <= b; i++) t += f(i); return t; };
      const trH = tr ? sum(tr[0], tr[1], RHp) : 0, tcW = tc ? sum(tc[0], tc[1], CWp) : 0;
      const areas = printAreas(sh, p);
      const base = { p, W, H, aw, ah, tr, tc, s: 1, pages: [] };
      if (!areas.length) return base;
      // 엑셀처럼 「한 페이지에 맞추기」를 쓰면 수동 쪽 나누기는 무시한다
      const rB = new Set(p.fitToPage ? [] : sh.rowBreaks || []), cB = new Set(p.fitToPage ? [] : sh.colBreaks || []);
      const cut = (a, b, size, avail, brk, tEnd, tSize) => {
        const out = []; let s0 = a, acc = 0;
        for (let i = a; i <= b; i++) {
          const z = size(i), lim = avail - (tEnd != null && s0 > tEnd ? tSize : 0);
          if (i > s0 && (brk.has(i) || acc + z > lim + 0.01)) { out.push([s0, i - 1]); s0 = i; acc = 0; }
          acc += z;
        }
        out.push([s0, b]); return out;
      };
      const lay = (s) => {
        const pages = []; let wN = 0, hN = 0;
        for (const A of areas) {
          const rb = cut(A.r1, A.r2, (i) => RHp(i) * s, ah, rB, tr ? tr[1] : null, trH * s), cbs = cut(A.c1, A.c2, (i) => CWp(i) * s, aw, cB, tc ? tc[1] : null, tcW * s);
          wN = Math.max(wN, cbs.length); hN = Math.max(hN, rb.length);
          if (p.pageOrder === "overThenDown") { for (const r of rb) for (const c of cbs) pages.push({ A, rb: r, cb: c }); }
          else for (const c of cbs) for (const r of rb) pages.push({ A, rb: r, cb: c });
        }
        return { pages, wN, hN };
      };
      let s = Math.max(0.1, Math.min(4, (p.scale || 100) / 100)), res;
      if (p.fitToPage) {
        const fw = +p.fitToWidth || 0, fh = +p.fitToHeight || 0;
        const totW = areas.reduce((a, A) => Math.max(a, sum(A.c1, A.c2, CWp)), 0), totH = areas.reduce((a, A) => Math.max(a, sum(A.r1, A.r2, RHp)), 0);
        s = Math.min(1, fw ? (fw * aw) / Math.max(1, totW + tcW) : 1, fh ? (fh * ah) / Math.max(1, totH + trH) : 1);
        for (let it = 0; it < 60; it++) { res = lay(s); if ((fw && res.wN > fw) || (fh && res.hN > fh)) { if (s <= 0.1) break; s = Math.max(0.1, s * 0.97); } else break; }
      }
      res = lay(s);
      return { ...base, s, pages: res.pages };
    }
    // 머리글 · 바닥글 코드(&L &C &R &P &N &D &T &F &A)
    function hfText(src, info) {
      const out = { L: "", C: "", R: "" }; let at = "C", i = 0; const s = String(src || "");
      while (i < s.length) {
        const ch = s[i];
        if (ch !== "&") { out[at] += ch; i++; continue; }
        const n = s[i + 1]; i += 2;
        if (n === "L" || n === "C" || n === "R") at = n;
        else if (n === "P") { let off = 0; const m = /^([+-]\d+)/.exec(s.slice(i)); if (m) { off = +m[1]; i += m[1].length; } out[at] += info.page + off; }
        else if (n === "N") out[at] += info.total;
        else if (n === "D") { const d = new Date(), p2 = (x) => String(x).padStart(2, "0"); out[at] += `${d.getFullYear()}-${p2(d.getMonth() + 1)}-${p2(d.getDate())}`; }
        else if (n === "T") { const d = new Date(), p2 = (x) => String(x).padStart(2, "0"); out[at] += `${p2(d.getHours())}:${p2(d.getMinutes())}`; }
        else if (n === "F") out[at] += info.file;
        else if (n === "A") out[at] += info.sheet;
        else if (n === "Z") out[at] += "";
        else if (n === "&") out[at] += "&";
        else if (n === '"') { const j = s.indexOf('"', i); i = j < 0 ? s.length : j + 1; }
        else if (n === "K") i += 6;
        else if (/\d/.test(n || "")) { while (/\d/.test(s[i] || "")) i++; }
      }
      return out;
    }
    const FONT_CANVAS = (f, scale = 1) => `${f.italic ? "italic " : ""}${f.bold ? "bold " : ""}${Math.round((f.size || 11) * 4 / 3 * scale * 100) / 100}px ${f.name ? `"${f.name.replace(/"/g, "")}",` : ""}${FONTS}`;
    function drawHF(g, src, k, y, info, page, bottom) {
      if (!src) return;
      const t = hfText(src, page), m = info.p.margins;
      g.save(); g.fillStyle = "#000"; g.font = FONT_CANVAS({ size: 10 }, k * 0.75); g.textBaseline = bottom ? "alphabetic" : "top";
      if (t.L) { g.textAlign = "left"; g.fillText(t.L, m.left * 72 * k, y * k); }
      if (t.C) { g.textAlign = "center"; g.fillText(t.C, info.W / 2 * k, y * k); }
      if (t.R) { g.textAlign = "right"; g.fillText(t.R, (info.W - m.right * 72) * k, y * k); }
      g.restore();
    }
    const fillOf = (s) => { if (!s || !s.fill) return null; const fl = s.fill; if (fl.type === "pattern" && fl.pattern && fl.pattern !== "none") return xlColor(fl.fgColor, null) || xlColor(fl.bgColor, null); if (fl.type === "gradient" && fl.stops && fl.stops[0]) return xlColor(fl.stops[0].color, null); return null; };
    const LW = { thin: 1, hair: 0.5, dotted: 1, dashed: 1, dashDot: 1, dashDotDot: 1, medium: 2, mediumDashed: 2, mediumDashDot: 2, mediumDashDotDot: 2, slantDashDot: 2, thick: 3, double: 3 };
    function strokeSide(g, b, x1, y1, x2, y2, u) {
      if (!b || !b.style) return;
      g.strokeStyle = xlColor(b.color, "#000"); g.lineWidth = Math.max(LW[b.style] || 1, 1 / u);
      g.setLineDash(/dot|hair/i.test(b.style) ? [1, 2] : /dash/i.test(b.style) ? [4, 2] : []);
      if (b.style === "double") { g.lineWidth = Math.max(0.6, 1 / u); const dx = y1 === y2 ? 0 : 1, dy = y1 === y2 ? 1 : 0; for (const d of [-1, 1]) { g.beginPath(); g.moveTo(x1 + dx * d, y1 + dy * d); g.lineTo(x2 + dx * d, y2 + dy * d); g.stroke(); } return; }
      g.beginPath(); g.moveTo(x1, y1); g.lineTo(x2, y2); g.stroke();
    }
    function wrapLines(g, t, w) {
      const out = [];
      for (const para of String(t).split("\n")) {
        let line = "";
        for (const ch of para.match(/[⺀-￿]|\S+\s*|\s+/g) || [""]) {
          if (line && g.measureText(line + ch).width > w) { out.push(line.replace(/\s+$/, "")); line = ch.replace(/^\s+/, ""); } else line += ch;
        }
        out.push(line);
      }
      return out;
    }
    // 쪽 한 장의 칸 그리기(시트 px 단위로) — rows/cols 는 이 쪽에 그릴 행·열 순서
    function drawCellsTo(g, sh, rows, cols, ry, cx, grid, u) {
      const rowSet = new Set(rows), colSet = new Set(cols), W = cols.reduce((a, c) => a + cw(sh, c), 0), H = rows.reduce((a, r) => a + rh(sh, r), 0);
      const seg = (list) => { const o = []; for (const i of list) { const l = o[o.length - 1]; if (l && l[1] === i - 1) l[1] = i; else o.push([i, i]); } return o; };
      const deco = new Map(); for (const [a, b] of seg(rows)) for (const [c0, c1] of seg(cols)) for (const [k2, v] of buildDeco(sh, a, b, c0, c1)) deco.set(k2, v);
      const merges = sh.merges.filter((m) => rows.some((r) => r >= m.r1 && r <= m.r2) && cols.some((c) => c >= m.c1 && c <= m.c2));
      const covered = new Set(); for (const m of merges) for (let r = m.r1; r <= m.r2; r++) for (let c = m.c1; c <= m.c2; c++) if (rowSet.has(r) && colSet.has(c)) covered.add(K(r, c));
      const box = (r1, c1, r2, c2) => { let w = 0, h = 0; for (let c = c1; c <= c2; c++) if (colSet.has(c)) w += cw(sh, c); for (let r = r1; r <= r2; r++) if (rowSet.has(r)) h += rh(sh, r); const r0 = rowSet.has(r1) ? r1 : rows.find((r) => r >= r1 && r <= r2), c0 = colSet.has(c1) ? c1 : cols.find((c) => c >= c1 && c <= c2); return { x: cx.get(c0), y: ry.get(r0), w, h }; };
      if (grid) {
        g.strokeStyle = "#c8c8c8"; g.lineWidth = 1 / u; g.setLineDash([]); g.beginPath();
        for (const r of rows) { const y = ry.get(r) + rh(sh, r); g.moveTo(0, y); g.lineTo(W, y); }
        for (const c of cols) { const x = cx.get(c) + cw(sh, c); g.moveTo(x, 0); g.lineTo(x, H); }
        g.moveTo(0, 0); g.lineTo(W, 0); g.moveTo(0, 0); g.lineTo(0, H); g.stroke();
      }
      // 채우기
      const fillAt = (r, c) => { const k = K(r, c), s = styleOf(sh, r, c, sh.cells.get(k)), d = deco.get(k); return (d && d.fill) || fillOf(s) || (d && d.tbg) || null; };
      for (const r of rows) for (const c of cols) { if (covered.has(K(r, c))) continue; const f = fillAt(r, c); if (f) { g.fillStyle = f; g.fillRect(cx.get(c), ry.get(r), cw(sh, c), rh(sh, r)); } }
      for (const m of merges) { const b = box(m.r1, m.c1, m.r2, m.c2), f = fillAt(m.r1, m.c1); g.fillStyle = f || "#fff"; g.fillRect(b.x, b.y, b.w, b.h); }
      // 막대(데이터 막대)
      for (const r of rows) for (const c of cols) { const d = deco.get(K(r, c)); if (d && d.bar) { g.fillStyle = d.bar.color; g.globalAlpha = 0.75; g.fillRect(cx.get(c) + 1, ry.get(r) + 2, Math.max(0, (cw(sh, c) - 3) * d.bar.p), rh(sh, r) - 4); g.globalAlpha = 1; } }
      // 테두리
      for (const r of rows) for (const c of cols) {
        const s = styleOf(sh, r, c, sh.cells.get(K(r, c))); if (!s || !s.border) continue;
        const x = cx.get(c), y = ry.get(r), w = cw(sh, c), h = rh(sh, r), b = s.border;
        strokeSide(g, b.top, x, y, x + w, y, u); strokeSide(g, b.bottom, x, y + h, x + w, y + h, u); strokeSide(g, b.left, x, y, x, y + h, u); strokeSide(g, b.right, x + w, y, x + w, y + h, u);
      }
      g.setLineDash([]);
      // 글자
      const drawText = (r, c, b, m) => {
        const cell = sh.cells.get(K(r, c)); if (!cell || (cell.v == null && cell.f == null)) return;
        const t = showF && cell.f != null ? "=" + cell.f : textAt(sh, r, c); if (t === "") return;
        const v = calc.value(sh, r, c), s = styleOf(sh, r, c, cell) || {}, d = deco.get(K(r, c)) || {};
        const f = { ...(s.font || {}), ...(d.thead && !(s.font && s.font.color) ? { bold: true } : {}), ...(d.fontObj || {}) };
        const a = s.alignment || {};
        let al = a.horizontal && a.horizontal !== "general" ? ({ centerContinuous: "center", distributed: "center", justify: "left", fill: "left" }[a.horizontal] || a.horizontal) : typeof v === "number" ? "right" : typeof v === "boolean" || isErr(v) ? "center" : "left";
        if (showF && cell.f != null) al = "left";
        g.font = FONT_CANVAS(f);
        let color = (d.fontObj && xlColor(d.fontObj.color, null)) || xlColor(f.color, null) || (d.thead && /color:#fff/.test(d.tfont || "") ? "#fff" : null) || (cell.link ? "#0563C1" : "#000");
        g.fillStyle = color;
        let w = b.w;
        if (!a.wrapText && al === "left" && !m && typeof v === "string") { const i0 = cols.indexOf(c); for (let j = i0 + 1; j < cols.length && j < i0 + 30; j++) { const cc = cols[j], n = sh.cells.get(K(r, cc)); if ((n && (n.v != null || n.f != null)) || covered.has(K(r, cc))) break; w += cw(sh, cc); } }
        const pad = 3 + (a.indent ? a.indent * 9 : 0), size = (f.size || 11) * 4 / 3, lh = size * 1.2;
        const lines = a.wrapText ? wrapLines(g, t, b.w - 6) : [t];
        const vt = a.vertical === "top" ? "top" : a.vertical === "middle" || a.vertical === "center" ? "middle" : "bottom";
        let y0 = vt === "top" ? b.y + 2 + lh / 2 : vt === "middle" ? b.y + b.h / 2 - (lines.length - 1) * lh / 2 : b.y + b.h - 3 - lh / 2 - (lines.length - 1) * lh;
        g.save(); g.beginPath(); g.rect(b.x, b.y, w, b.h); g.clip();
        g.textBaseline = "middle"; g.textAlign = al === "center" ? "center" : al === "right" ? "right" : "left";
        const tx = al === "center" ? b.x + b.w / 2 : al === "right" ? b.x + b.w - pad : b.x + pad;
        if (d.icon) { g.save(); g.fillStyle = d.icon.col; g.textAlign = "left"; g.fillText(d.icon.g, b.x + 2, y0); g.restore(); }
        lines.forEach((ln, i) => {
          const y = y0 + i * lh; g.fillText(ln, tx, y);
          if (f.underline || f.strike || cell.link) {
            const tw = g.measureText(ln).width, lx = al === "center" ? tx - tw / 2 : al === "right" ? tx - tw : tx;
            g.strokeStyle = color; g.lineWidth = Math.max(0.6, size / 16); g.beginPath();
            if (f.underline || cell.link) { g.moveTo(lx, y + size * 0.45); g.lineTo(lx + tw, y + size * 0.45); }
            if (f.strike) { g.moveTo(lx, y); g.lineTo(lx + tw, y); }
            g.stroke();
          }
        });
        g.restore();
      };
      for (const m of merges) if (rowSet.has(m.r1) && colSet.has(m.c1)) drawText(m.r1, m.c1, box(m.r1, m.c1, m.r2, m.c2), m);
      for (const r of rows) for (const c of cols) { if (covered.has(K(r, c))) continue; drawText(r, c, { x: cx.get(c), y: ry.get(r), w: cw(sh, c), h: rh(sh, r) }, null); }
    }
    const loadImg = (url) => new Promise((ok) => { const i = new Image(); i.onload = () => ok(i); i.onerror = () => ok(null); i.src = url; });
    async function objCanvas(o, w, h, u) {
      if (o.kind === "image") { if (!o.url) { o.url = URL.createObjectURL(new Blob([o.bytes], { type: "image/" + (o.ext === "jpg" ? "jpeg" : o.ext) })); imgUrls.push(o.url); } return loadImg(o.url); }
      if (o.kind === "chart") {
        const sp = liveSpec(o); if (!sp || !window.FxChart) return null;
        const box = el("div"); FxChart.render(box, sp, { width: Math.round(w), height: Math.round(h) });
        const svgS = box.innerHTML; if (!/<svg/.test(svgS)) return null;
        if (Fx.svgToCanvas) return Fx.svgToCanvas(svgS, Math.ceil(w * u), Math.ceil(h * u));
        return loadImg("data:image/svg+xml;charset=utf-8," + encodeURIComponent(svgS));
      }
      const url = URL.createObjectURL(new Blob([D().svgOf(o, w, h)], { type: "image/svg+xml" }));
      try { return await loadImg(url); } finally { setTimeout(() => URL.revokeObjectURL(url), 1000); }
    }
    async function drawObjsTo(g, sh, pg, rows, cols, ry, cx, u) {
      if (!sh.objs.length) return;
      const bx0 = pxCol(sh, pg.cb[0]), bx1 = pxCol(sh, pg.cb[1] + 1), by0 = pxRow(sh, pg.rb[0]), by1 = pxRow(sh, pg.rb[1] + 1);
      const ox = cx.get(pg.cb[0]), oy = ry.get(pg.rb[0]), W = cols.reduce((a, c) => a + cw(sh, c), 0), H = rows.reduce((a, r) => a + rh(sh, r), 0);
      for (const o of sh.objs) {
        const X0 = pxCol(sh, o.col) + o.colOff, Y0 = pxRow(sh, o.row) + o.rowOff, w = Math.max(1, o.w || 0), h = Math.max(1, o.h || 0);
        if (X0 > bx1 || X0 + w < bx0 || Y0 > by1 || Y0 + h < by0) continue;
        const px = ox + X0 - bx0, py = oy + Y0 - by0;
        g.save(); g.beginPath(); g.rect(ox, oy, W - ox, H - oy); g.clip();
        g.translate(px + w / 2, py + h / 2); if (o.rot) g.rotate(o.rot * Math.PI / 180);
        g.save(); g.scale(o.flipH ? -1 : 1, o.flipV ? -1 : 1);
        try { const im = await objCanvas(o, w, h, u); if (im) g.drawImage(im, -w / 2, -h / 2, w, h); } catch (e) { Fx.L("인쇄 개체 그리기 실패 " + e); }
        g.restore();
        if (o.text && /^(shape|text)$/.test(o.kind)) {
          g.fillStyle = o.tcolor || "#000"; g.font = FONT_CANVAS({ size: o.tsize || 11, bold: o.tbold });
          const lines = wrapLines(g, o.text, w - 12), lh = (o.tsize || 11) * 4 / 3 * 1.2;
          g.textAlign = o.talign === "ctr" ? "center" : o.talign === "r" ? "right" : "left"; g.textBaseline = "middle";
          const tx = o.talign === "ctr" ? 0 : o.talign === "r" ? w / 2 - 6 : -w / 2 + 6;
          const y0 = o.tanchor === "t" ? -h / 2 + 4 + lh / 2 : o.tanchor === "b" ? h / 2 - 4 - lh * (lines.length - 0.5) : -(lines.length - 1) * lh / 2;
          lines.forEach((ln, i) => g.fillText(ln, tx, y0 + i * lh));
        }
        g.restore();
      }
    }
    async function drawPage(sh, info, i, wpx, hpx) {
      const cv = document.createElement("canvas"); cv.width = wpx; cv.height = hpx;
      const g = cv.getContext("2d"); g.fillStyle = "#fff"; g.fillRect(0, 0, wpx, hpx);
      const pg = info.pages[i]; if (!pg) return cv;
      try { await document.fonts.ready; } catch {}
      const k = wpx / info.W, p = info.p, m = p.margins, s = info.s;
      const hfInfo = { page: (p.firstPageNumber || 1) + i, total: info.pages.length, sheet: sh.name, file: (ctx.name || "").replace(/\.[^.]+$/, "") };
      drawHF(g, p.header, k, m.header * 72, info, hfInfo, false); drawHF(g, p.footer, k, info.H - m.footer * 72, info, hfInfo, true);
      const rows = [], cols = [];
      if (info.tr && pg.rb[0] > info.tr[1]) for (let r = info.tr[0]; r <= info.tr[1]; r++) rows.push(r);
      for (let r = pg.rb[0]; r <= pg.rb[1]; r++) if (rh(sh, r) > 0) rows.push(r);
      if (info.tc && pg.cb[0] > info.tc[1]) for (let c = info.tc[0]; c <= info.tc[1]; c++) cols.push(c);
      for (let c = pg.cb[0]; c <= pg.cb[1]; c++) if (cw(sh, c) > 0) cols.push(c);
      if (!rows.length || !cols.length) return cv;
      const ry = new Map(), cx = new Map(); let y = 0, x = 0;
      for (const r of rows) { ry.set(r, y); y += rh(sh, r); } for (const c of cols) { cx.set(c, x); x += cw(sh, c); }
      if (!ry.has(pg.rb[0])) ry.set(pg.rb[0], ry.get(rows.find((r) => r >= pg.rb[0])) ?? y);
      if (!cx.has(pg.cb[0])) cx.set(pg.cb[0], cx.get(cols.find((c) => c >= pg.cb[0])) ?? x);
      let ox = m.left * 72, oy = m.top * 72;
      if (p.horizontalCentered) ox += Math.max(0, (info.aw - x * 0.75 * s) / 2);
      if (p.verticalCentered) oy += Math.max(0, (info.ah - y * 0.75 * s) / 2);
      const u = k * 0.75 * s;
      g.save(); g.translate(ox * k, oy * k); g.scale(u, u);
      g.beginPath(); g.rect(-2, -2, x + 4, y + 4); g.clip();
      drawCellsTo(g, sh, rows, cols, ry, cx, p.showGridLines, u);
      await drawObjsTo(g, sh, pg, rows, cols, ry, cx, u);
      g.restore();
      return cv;
    }
    // ---- PDF 로 인쇄 ----
    async function exportPdf(which = "sheet", over) {
      if (typeof Fx.exportPdf !== "function") { Fx.status("이 환경에서는 PDF 내보내기를 쓸 수 없습니다"); return null; }
      if (editing) commitEdit();
      const list = which === "book" ? book.sheets.filter((s) => !s.hidden) : [cur], pages = [];
      for (const sh of list) {
        const info = paginate(sh, sh === cur ? over : null);
        info.pages.forEach((pg, i) => pages.push({ w: info.W, h: info.H, draw: ({ wpx, hpx }) => drawPage(sh, info, i, wpx || Math.round(info.W * 150 / 72), hpx || Math.round(info.H * 150 / 72)) }));
      }
      if (!pages.length) { Fx.status("인쇄할 내용이 없습니다"); return null; }
      return Fx.exportPdf(pages, { name: (ctx.name || "sheet").replace(/\.[^.]+$/, "") });
    }
    // ---- 쪽 나누기 선 · 쪽 나누기 미리보기 ----
    function pageBreakHtml() {
      if (!cur.showBreaks && !cur.breakView) return "";
      if (!pbCache || pbCache.ver !== dataVer || pbCache.sh !== cur || pbCache.n !== nR + "," + nC) pbCache = { ver: dataVer, sh: cur, n: nR + "," + nC, info: paginate(cur) };
      const info = pbCache.info; let h = "";
      const yAt = (r) => rY(r), xAt = (c) => cX(c);
      if (cur.breakView) {
        for (const A of printAreas(cur, info.p)) h += `<div class="xs-pbarea" style="left:${xAt(A.c1)}px;top:${yAt(A.r1)}px;width:${xAt(A.c2 + 1) - xAt(A.c1)}px;height:${yAt(A.r2 + 1) - yAt(A.r1)}px"></div>`;
        info.pages.forEach((pg, i) => {
          const x = xAt(pg.cb[0]), y = yAt(pg.rb[0]), w = xAt(pg.cb[1] + 1) - x, hh = yAt(pg.rb[1] + 1) - y;
          const man = (cur.rowBreaks || []).includes(pg.rb[0]) || (cur.colBreaks || []).includes(pg.cb[0]);
          h += `<div class="xs-pbpage${man ? " man" : ""}" style="left:${x}px;top:${y}px;width:${w}px;height:${hh}px"><span>${i + 1}쪽</span></div>`;
        });
        return h;
      }
      const rs = new Set(), cs = new Set();
      for (const pg of info.pages) { if (pg.rb[1] + 1 <= pg.A.r2) rs.add(pg.rb[1] + 1); if (pg.cb[1] + 1 <= pg.A.c2) cs.add(pg.cb[1] + 1); }
      const A0 = info.pages[0] && info.pages[0].A; if (!A0) return "";
      for (const r of rs) h += `<div class="xs-pb h${(cur.rowBreaks || []).includes(r) ? " man" : ""}" style="left:${xAt(A0.c1)}px;top:${yAt(r) - 1}px;width:${xAt(A0.c2 + 1) - xAt(A0.c1)}px"></div>`;
      for (const c of cs) h += `<div class="xs-pb v${(cur.colBreaks || []).includes(c) ? " man" : ""}" style="top:${yAt(A0.r1)}px;left:${xAt(c) - 1}px;height:${yAt(A0.r2 + 1) - yAt(A0.r1)}px"></div>`;
      return h;
    }
    function setBreaks(kind) {
      if (editing) commitEdit();
      begin(kind === "reset" ? "페이지 나누기 원래대로" : kind === "ins" ? "페이지 나누기 삽입" : "페이지 나누기 제거"); snap(cur, "rowBreaks colBreaks");
      const rb = new Set(cur.rowBreaks || []), cb = new Set(cur.colBreaks || []);
      if (kind === "reset") { rb.clear(); cb.clear(); }
      else {
        const r = sel.mode === "cols" ? 0 : sel.r1, c = sel.mode === "rows" ? 0 : sel.c1;
        if (kind === "ins") { if (r > 0) rb.add(r); if (c > 0) cb.add(c); }
        else { rb.delete(r); cb.delete(c); }
      }
      cur.rowBreaks = [...rb].sort((a, b) => a - b); cur.colBreaks = [...cb].sort((a, b) => a - b); cur.showBreaks = true;
      end({ metaOnly: true }); pbCache = null; render();
    }
    function setPrintArea(clear) {
      begin(clear ? "인쇄 영역 해제" : "인쇄 영역 설정"); snap(cur, "page");
      cur.page = { ...pageOf(cur), printArea: clear ? null : allSel().map((sg) => rangeName(workRange(sg))).join(",") };
      cur.showBreaks = true; end({ metaOnly: true }); pbCache = null; render();
      Fx.status(clear ? "인쇄 영역을 지웠습니다" : "인쇄 영역: " + cur.page.printArea);
    }
    function toggleBreakView() { cur.breakView = !cur.breakView; cur.showBreaks = true; pbCache = null; render(); Fx.status(cur.breakView ? "쪽 나누기 미리보기 — 파란 선이 쪽 경계입니다" : "기본 보기"); }
    // ---- 인쇄 미리보기 · 페이지 설정 창 ----
    function printDialog(focus) {
      if (editing) commitEdit();
      const sh = cur; let tmp = pageOf(sh), info = paginate(sh, tmp), at = 0;
      const back = el("div", "fx-dlg-back"), dlg = el("div", "fx-dlg xs-prdlg");
      const head = el("div", "fx-dlg-head", "인쇄 미리보기 · 페이지 설정"), body = el("div", "xs-prbody"), foot = el("div", "fx-dlg-foot");
      const left = el("div", "xs-prleft"), right = el("div", "xs-prright"), view2 = el("div", "xs-prview"), nav = el("div", "xs-prnav");
      const paper = selBox(Object.entries(PAPER).map(([k, v]) => [k, v[2]]), String(tmp.paperSize in PAPER ? tmp.paperSize : 9));
      const orient = selBox([["portrait", "세로"], ["landscape", "가로"]], tmp.orientation);
      const marg = selBox([["normal", "보통"], ["wide", "넓게"], ["narrow", "좁게"], ["custom", "사용자 지정"]], "custom");
      const cm = (v) => Math.round(v * 2.54 * 100) / 100, mIn = {};
      const mbox = el("div", "xs-prmargins");
      for (const [k, l] of [["top", "위"], ["bottom", "아래"], ["left", "왼쪽"], ["right", "오른쪽"], ["header", "머리글"], ["footer", "바닥글"]]) { const x = inp(cm(tmp.margins[k])); x.type = "number"; x.step = "0.1"; x.min = "0"; mIn[k] = x; const lab = el("label"); lab.append(el("span", null, l), x); mbox.append(lab); }
      const PRE = { normal: DEF_MARGIN, wide: { left: 1, right: 1, top: 1, bottom: 1, header: 0.5, footer: 0.5 }, narrow: { left: 0.25, right: 0.25, top: 0.75, bottom: 0.75, header: 0.3, footer: 0.3 } };
      for (const [k, v] of Object.entries(PRE)) if (Object.keys(v).every((x) => Math.abs(v[x] - tmp.margins[x]) < 0.01)) marg.value = k;
      const fitSel = selBox([["none", "현재 크기"], ["page", "한 페이지에 시트 맞추기"], ["cols", "한 페이지에 모든 열 맞추기"], ["rows", "한 페이지에 모든 행 맞추기"], ["custom", "배율 직접 입력"]], tmp.fitToPage ? (tmp.fitToWidth === 1 && tmp.fitToHeight === 1 ? "page" : tmp.fitToWidth === 1 && !tmp.fitToHeight ? "cols" : !tmp.fitToWidth && tmp.fitToHeight === 1 ? "rows" : "page") : tmp.scale !== 100 ? "custom" : "none");
      const scaleIn = inp(tmp.scale || 100); scaleIn.type = "number"; scaleIn.min = "10"; scaleIn.max = "400"; scaleIn.style.width = "70px";
      const areaIn = inp(tmp.printArea || "", "비우면 쓰인 범위 전체"), selBtn = el("button", "fx-btn", "고른 범위");
      const trIn = inp(tmp.printTitlesRow || "", "예: 1:1"), tcIn = inp(tmp.printTitlesColumn || "", "예: A:A");
      const HFP = [["", "(없음)"], ["&P쪽", "1쪽"], ["&P / &N 쪽", "1 / ?쪽"], ["&A", "시트 이름"], ["&F", "파일 이름"], ["&D", "날짜"], ["&L&A&R&P / &N", "시트 이름 … 1 / ?"]];
      const hIn = inp(tmp.header, "머리글 (&P 쪽 번호, &N 전체 쪽, &D 날짜, &A 시트)"), fIn = inp(tmp.footer, "바닥글");
      const hSel = selBox(HFP, ""), fSel = selBox(HFP, "");
      hSel.onchange = () => { hIn.value = hSel.value; upd(); }; fSel.onchange = () => { fIn.value = fSel.value; upd(); };
      const gridC = chkBox("눈금선 인쇄", tmp.showGridLines), hcC = chkBox("가로 가운데", tmp.horizontalCentered), vcC = chkBox("세로 가운데", tmp.verticalCentered);
      const orderS = selBox([["downThenOver", "행 우선(위→아래 다음 옆)"], ["overThenDown", "열 우선(옆 다음 아래)"]], tmp.pageOrder);
      const whatS = selBox([["sheet", "현재 시트"], ["book", "통합 문서 전체"]], "sheet");
      const sec = (t) => el("b", "xs-prsec", t);
      const ck = el("div", "xs-chks"); ck.append(gridC, hcC, vcC);
      const fitRow = el("div", "xs-chks"); fitRow.append(fitSel, scaleIn, el("span", null, "%"));
      const areaRow = el("div", "xs-chks"); areaRow.append(areaIn, selBtn);
      left.append(sec("인쇄"), frow("대상", whatS), sec("용지"), frow("크기", paper), frow("방향", orient), frow("배율", fitRow),
        sec("여백 (cm)"), frow("미리 설정", marg), mbox,
        sec("시트"), frow("인쇄 영역", areaRow), frow("반복할 행", trIn), frow("반복할 열", tcIn), frow("순서", orderS), ck,
        sec("머리글 / 바닥글"), frow("머리글", hSel), hIn, frow("바닥글", fSel), fIn);
      const prev = el("button", "fx-btn", "◀"), next = el("button", "fx-btn", "▶"), lab = el("span", "xs-prlab");
      nav.append(prev, lab, next); right.append(view2, nav);
      body.append(left, right);
      const read = () => {
        const m = {}; for (const k in mIn) m[k] = Math.max(0, (+mIn[k].value || 0) / 2.54);
        const fit = fitSel.value;
        tmp = { ...tmp, paperSize: +paper.value, orientation: orient.value, margins: m, fitToPage: fit === "page" || fit === "cols" || fit === "rows", fitToWidth: fit === "rows" ? 0 : 1, fitToHeight: fit === "cols" ? 0 : 1, scale: fit === "custom" ? Math.max(10, Math.min(400, +scaleIn.value || 100)) : 100,
          printArea: areaIn.value.trim() || null, printTitlesRow: trIn.value.trim() || null, printTitlesColumn: tcIn.value.trim() || null, header: hIn.value, footer: fIn.value,
          showGridLines: gridC.i.checked, horizontalCentered: hcC.i.checked, verticalCentered: vcC.i.checked, pageOrder: orderS.value };
        scaleIn.disabled = fit !== "custom";
      };
      let drawing = 0;
      const show = async () => {
        const my = ++drawing, n = info.pages.length;
        lab.textContent = n ? `${at + 1} / ${n}쪽` + (info.s !== 1 ? ` · 배율 ${Math.round(info.s * 100)}%` : "") : "인쇄할 내용 없음";
        prev.disabled = at <= 0; next.disabled = at >= n - 1;
        const bw = Math.max(200, view2.clientWidth - 24), bh = Math.max(200, view2.clientHeight - 24), k = Math.min(bw / info.W, bh / info.H), dpr = window.devicePixelRatio || 1;
        const cv = await drawPage(sh, info, at, Math.round(info.W * k * dpr), Math.round(info.H * k * dpr));
        if (my !== drawing) return;
        cv.style.width = Math.round(info.W * k) + "px"; cv.style.height = Math.round(info.H * k) + "px"; cv.className = "xs-prpage";
        view2.innerHTML = ""; view2.append(cv);
      };
      const upd = () => { read(); info = paginate(sh, tmp); at = Math.min(at, Math.max(0, info.pages.length - 1)); show(); };
      marg.onchange = () => { const p = PRE[marg.value]; if (p) for (const k in mIn) mIn[k].value = cm(p[k]); upd(); };
      for (const x of [paper, orient, fitSel, scaleIn, areaIn, trIn, tcIn, hIn, fIn, orderS, gridC.i, hcC.i, vcC.i, ...Object.values(mIn)]) { x.addEventListener("change", upd); if (x.tagName === "INPUT" && x.type !== "checkbox") x.addEventListener("input", () => { clearTimeout(x._t); x._t = setTimeout(upd, 250); }); }
      for (const x of Object.values(mIn)) x.addEventListener("input", () => { marg.value = "custom"; });
      selBtn.onclick = () => { areaIn.value = allSel().map((sg) => rangeName(workRange(sg))).join(","); upd(); };
      prev.onclick = () => { if (at > 0) { at--; show(); } }; next.onclick = () => { if (at < info.pages.length - 1) { at++; show(); } };
      const onEsc = (e) => { if (e.key === "Escape" && back.isConnected && !back.contains(e.target)) { e.preventDefault(); e.stopPropagation(); close(); } };
      document.addEventListener("keydown", onEsc, true);
      const close = () => { document.removeEventListener("keydown", onEsc, true); back.remove(); focusGrid(); };
      const apply = () => { read(); begin("페이지 설정"); snap(sh, "page"); sh.page = { ...tmp }; sh.showBreaks = true; end({ metaOnly: true }); pbCache = null; render(); };
      const nob = el("button", "fx-btn", "닫기"), okb = el("button", "fx-btn", "설정 저장"), pdf = el("button", "fx-btn fx-primary", "PDF로 인쇄");
      nob.onclick = close; okb.onclick = () => { apply(); close(); Fx.status("페이지 설정을 저장했습니다"); };
      pdf.onclick = async () => { if (VO) { read(); close(); await exportPdf(whatS.value, { ...tmp }); return; } apply(); close(); await exportPdf(whatS.value); };
      if (VO) okb.style.display = "none";   // 뷰어: 페이지 설정은 이번 인쇄에만 쓰고 문서에 넣지 않는다
      if (typeof Fx.exportPdf !== "function") pdf.style.display = "none";
      foot.append(nob, okb, pdf);
      dlg.append(head, body, foot); back.append(dlg); document.body.append(back);
      back.addEventListener("keydown", (e) => { e.stopPropagation(); if (e.key === "Escape") close(); if (e.key === "PageDown") next.click(); if (e.key === "PageUp") prev.click(); });
      back.addEventListener("mousedown", (e) => { if (e.target === back) close(); });
      read(); scaleIn.disabled = fitSel.value !== "custom";
      setTimeout(() => { show(); (focus === "setup" ? paper : pdf.style.display === "none" ? okb : pdf).focus(); }, 0);
      window.__fxPrint = { info: () => info, at: () => at, tmp: () => tmp, upd, show };
    }

    // =====================================================================
    // 엑셀 부가 기능 ④ 데이터 도구: 조건부 서식 · 유효성 · 이름 · 선택하여 붙여넣기 · 텍스트 나누기 · 중복 제거 ·
    //   보호 · 시트 숨기기 · 그룹 · 참조 추적 · 빠른 분석 · 자동 채우기 옵션 · 피벗 새로 고침 · 표
    // =====================================================================
    const selRanges = () => allSel().map((sg) => (sg.mode === "cells" ? workRange(sg) : { r1: sg.r1, c1: sg.c1, r2: sg.r2, c2: sg.c2 }));
    function subRect(g, x) {
      if (x.r2 < g.r1 || x.r1 > g.r2 || x.c2 < g.c1 || x.c1 > g.c2) return [g];
      const o = [];
      if (g.r1 < x.r1) o.push({ ...g, r2: x.r1 - 1 });
      if (g.r2 > x.r2) o.push({ ...g, r1: x.r2 + 1 });
      const r1 = Math.max(g.r1, x.r1), r2 = Math.min(g.r2, x.r2);
      if (g.c1 < x.c1) o.push({ r1, r2, c1: g.c1, c2: x.c1 - 1 });
      if (g.c2 > x.c2) o.push({ r1, r2, c1: x.c2 + 1, c2: g.c2 });
      return o;
    }
    const cutAll = (ranges, cuts) => { let l = ranges; for (const x of cuts) l = l.flatMap((g) => subRect(g, x)); return l; };
    // ---- 조건부 서식 ----
    const CF_STY = { red: ["FFC7CE", "9C0006", "진한 빨강 텍스트가 있는 연한 빨강 채우기"], yellow: ["FFEB9C", "9C5700", "진한 노랑 텍스트가 있는 노랑 채우기"], green: ["C6EFCE", "006100", "진한 녹색 텍스트가 있는 녹색 채우기"], fill: ["FFC7CE", null, "연한 빨강 채우기"], text: [null, "FF0000", "빨강 텍스트"] };
    const cfStyleOf = (k) => { const [bg, fc] = CF_STY[k] || CF_STY.red, s = {}; if (bg) s.fill = { type: "pattern", pattern: "solid", bgColor: { argb: "FF" + bg } }; if (fc) s.font = { color: { argb: "FF" + fc } }; return s; };
    function addCF(rule, ranges = selRanges(), label = "조건부 서식") {
      if (!rich) return Fx.status("이 형식은 조건부 서식을 저장하지 못합니다");
      if (editing) commitEdit();
      begin(label); snap(cur, "cf");
      cur.cf = cur.cf.map((b) => ({ ...b, rules: b.rules.map((r) => ({ ...r, priority: (r.priority || 1) + 1 })) }));
      cur.cf = [...cur.cf, { ranges, rules: [{ ...rule, priority: 1 }] }];
      end({ metaOnly: true }); render();
    }
    const cfVal = (s) => { s = String(s).trim(); return s.startsWith("=") ? s.slice(1) : /^[-+]?(\d+\.?\d*|\.\d+)(e[-+]?\d+)?$/i.test(s) ? s : '"' + s.replace(/"/g, '""') + '"'; };
    function cfDialog(kind) {
      const g = selRanges()[0], tl = addr(g.r1, g.c1), absR = absRange(g);
      const titles = { gt: "보다 큼", lt: "보다 작음", between: "다음 값의 사이에 있음", eq: "같음", text: "텍스트 포함", dup: "중복 값", top: "상위 10개 항목", bottom: "하위 10개 항목", formula: "수식으로 서식 지정" };
      const a = inp(kind === "top" || kind === "bottom" ? "10" : ""), b = inp(""), sty = selBox(Object.entries(CF_STY).map(([k, v]) => [k, v[2]]), "red");
      const pct = chkBox("% (백분율)", false);
      const box = col();
      if (kind === "between") box.append(frow("최소", a), frow("최대", b));
      else if (kind === "dup") box.append(el("div", "xs-hint", "고른 범위에서 두 번 이상 나오는 값에 서식을 지정합니다."));
      else if (kind === "formula") { a.placeholder = `예: =${tl}>100  (${tl} 기준 상대 참조)`; box.append(frow("수식", a)); }
      else if (kind === "top" || kind === "bottom") box.append(frow("개수", a), pct);
      else box.append(frow(kind === "text" ? "텍스트" : "값", a));
      box.append(frow("서식", sty));
      dialog("조건부 서식 — " + titles[kind], box, { onOk: () => {
        const v = a.value, style = cfStyleOf(sty.value);
        let rule;
        if (kind === "gt" || kind === "lt" || kind === "eq") { if (v === "") return false; rule = { type: "cellIs", operator: { gt: "greaterThan", lt: "lessThan", eq: "equal" }[kind], formulae: [cfVal(v)], style }; }
        else if (kind === "between") { if (v === "" || b.value === "") return false; rule = { type: "cellIs", operator: "between", formulae: [cfVal(v), cfVal(b.value)], style }; }
        else if (kind === "text") { if (!v) return false; rule = { type: "containsText", operator: "containsText", text: v, formulae: [`NOT(ISERROR(SEARCH("${v.replace(/"/g, '""')}",${tl})))`], style }; }
        else if (kind === "dup") rule = { type: "expression", formulae: [`COUNTIF(${absR},${tl})>1`], style };
        else if (kind === "formula") { if (!v.trim()) return false; rule = { type: "expression", formulae: [v.trim().replace(/^=/, "")], style }; }
        else rule = { type: "top10", rank: Math.max(1, Math.round(+v || 10)), percent: pct.i.checked, bottom: kind === "bottom", style };
        addCF(rule);
      } });
    }
    const CF_BAR = { "파랑": "FF638EC6", "녹색": "FF63C384", "빨강": "FFFF555A", "주황": "FFFFB628" };
    const CF_SCALE = { "녹색-노랑-빨강": ["FF63BE7B", "FFFFEB84", "FFF8696B"], "빨강-노랑-녹색": ["FFF8696B", "FFFFEB84", "FF63BE7B"], "녹색-흰색": ["FFFFFFFF", "FF63BE7B"], "흰색-빨강": ["FFFFFFFF", "FFF8696B"] };
    const quick = {
      bar: (c = "파랑") => addCF({ type: "dataBar", cfvo: [{ type: "min" }, { type: "max" }], color: { argb: CF_BAR[c] }, gradient: true }, undefined, "데이터 막대"),
      scale: (c = "녹색-노랑-빨강") => { const cs = CF_SCALE[c]; addCF({ type: "colorScale", cfvo: cs.length === 3 ? [{ type: "min" }, { type: "percentile", value: 50 }, { type: "max" }] : [{ type: "min" }, { type: "max" }], color: cs.map((argb) => ({ argb })) }, undefined, "색조"); },
      icons: (set = "3TrafficLights1") => addCF({ type: "iconSet", iconSet: set, cfvo: [{ type: "percent", value: 0 }, { type: "percent", value: 33 }, { type: "percent", value: 67 }], showValue: true }, undefined, "아이콘 집합"),
      top10: () => addCF({ type: "top10", rank: 10, percent: true, bottom: false, style: cfStyleOf("red") }, undefined, "상위 10%"),
      above: (below) => addCF({ type: "aboveAverage", aboveAverage: !below, style: cfStyleOf(below ? "yellow" : "green") }, undefined, below ? "평균 미만" : "평균 초과"),
    };
    function clearCF(all) {
      begin("조건부 서식 지우기"); snap(cur, "cf");
      if (all) cur.cf = []; else { const cuts = selRanges(); cur.cf = cur.cf.map((b) => ({ ...b, ranges: cutAll(b.ranges, cuts) })).filter((b) => b.ranges.length); }
      end({ metaOnly: true }); render();
    }
    function cfDesc(r) {
      const op = { greaterThan: ">", lessThan: "<", equal: "=", notEqual: "≠", greaterThanOrEqual: "≥", lessThanOrEqual: "≤", between: "사이", notBetween: "사이 아님" };
      switch (r.type) {
        case "cellIs": return `셀 값 ${op[r.operator] || r.operator} ${(r.formulae || []).join(" ~ ")}`;
        case "expression": return "수식: =" + ((r.formulae || [])[0] || "");
        case "dataBar": return "데이터 막대"; case "colorScale": return "색조"; case "iconSet": return "아이콘 집합 " + (r.iconSet || "");
        case "top10": return `${r.bottom ? "하위" : "상위"} ${r.rank}${r.percent ? "%" : "개"}`;
        case "aboveAverage": return r.aboveAverage === false ? "평균 미만" : "평균 초과";
        case "containsText": return `텍스트 포함 "${r.text || ""}"`;
      }
      return r.type;
    }
    function cfManager() {
      const box = el("div", "xs-list");
      const draw = () => {
        box.innerHTML = "";
        const all = []; cur.cf.forEach((b, bi) => b.rules.forEach((r, ri) => all.push({ b, bi, r, ri })));
        all.sort((x, y) => (x.r.priority || 0) - (y.r.priority || 0));
        if (!all.length) box.append(el("div", "xs-hint", "이 시트에 조건부 서식 규칙이 없습니다."));
        for (const x of all) {
          const row = el("div", "xs-lrow"), sw = el("i", "xs-sw"); const st = cfStyle(x.r); sw.style.background = st.fill || (x.r.type === "dataBar" ? xlColor(x.r.color, "#638EC6") : "#fff");
          const del = el("button", "fx-btn", "삭제");
          del.onclick = () => { begin("조건부 서식 규칙 삭제"); snap(cur, "cf"); cur.cf = cur.cf.map((b, i) => (i === x.bi ? { ...b, rules: b.rules.filter((_, j) => j !== x.ri) } : b)).filter((b) => b.rules.length); end({ metaOnly: true }); render(); draw(); };
          row.append(sw, el("span", "xs-lname", cfDesc(x.r)), el("span", "xs-lref", x.b.ranges.map(rangeName).join(" ")), del); box.append(row);
        }
      };
      draw(); dialog("조건부 서식 규칙 관리", box, { cancel: false, okLabel: "닫기" });
    }
    // ---- 데이터 유효성 ----
    function dvDialog() {
      if (!rich) return Fx.status("이 형식은 데이터 유효성을 저장하지 못합니다");
      const d0 = dvAt(cur, sel.ar, sel.ac), r0 = (d0 && d0.rule) || { type: "any" };
      const type = selBox([["any", "모든 값"], ["whole", "정수"], ["decimal", "소수점"], ["list", "목록"], ["date", "날짜"], ["time", "시간"], ["textLength", "텍스트 길이"], ["custom", "사용자 지정"]], r0.type || "any");
      const op = selBox([["between", "해당 범위"], ["notBetween", "제외 범위"], ["equal", "="], ["notEqual", "≠"], ["greaterThan", ">"], ["lessThan", "<"], ["greaterThanOrEqual", "≥"], ["lessThanOrEqual", "≤"]], r0.operator || "between");
      const fv = (x) => (x instanceof Date ? serialToYmd(C.dateToSerial(x)) : x == null ? "" : String(x));
      const f1 = inp(r0.type === "list" ? String((r0.formulae || [])[0] || "").replace(/^"|"$/g, "") : fv((r0.formulae || [])[0])), f2 = inp(fv((r0.formulae || [])[1]));
      const blank = chkBox("공백 무시", r0.allowBlank !== false), drop = chkBox("드롭다운 표시", !r0.showDropDown);
      const es = selBox([["stop", "중지"], ["warning", "경고"], ["information", "정보"]], r0.errorStyle || "stop");
      const et = inp(r0.errorTitle || ""), em = inp(r0.error || "", "입력한 값이 올바르지 않습니다."), pt = inp(r0.promptTitle || ""), pm = inp(r0.prompt || "");
      const showE = chkBox("오류 메시지 표시", d0 ? r0.showErrorMessage !== false : true), showP = chkBox("설명 메시지 표시", !!r0.showInputMessage);
      const l1 = el("span", null, "최소값"), l2 = el("span", null, "최대값"), row1 = el("label", "fx-dlg-row xs-dr"), row2 = el("label", "fx-dlg-row xs-dr"), opRow = frow("제한 방법", op);
      row1.append(l1, f1); row2.append(l2, f2);
      const sync = () => {
        const t = type.value, two = op.value === "between" || op.value === "notBetween";
        opRow.style.display = /whole|decimal|date|time|textLength/.test(t) ? "" : "none";
        row1.style.display = t === "any" ? "none" : ""; row2.style.display = /whole|decimal|date|time|textLength/.test(t) && two ? "" : "none";
        l1.textContent = t === "list" ? "원본" : t === "custom" ? "수식" : two ? "최소값" : "값"; f1.placeholder = t === "list" ? "예: 사과,배,감  또는  =$A$1:$A$5" : t === "date" ? "2026-01-01" : "";
        drop.style.display = t === "list" ? "" : "none";
      };
      type.onchange = sync; op.onchange = sync; sync();
      const box = el("div", "xs-dvdlg");
      box.append(col(el("b", null, "제한 대상"), frow("종류", type), opRow, row1, row2, blank, drop), col(el("b", null, "설명 메시지"), showP, frow("제목", pt), frow("내용", pm), el("b", null, "오류 메시지"), showE, frow("스타일", es), frow("제목", et), frow("내용", em)));
      const d = dialog("데이터 유효성 검사", box, { onOk: () => {
        const ranges = selRanges(), t = type.value;
        const conv = (s) => { s = String(s).trim(); if (/^(date|time)$/.test(t)) { const c = parseInput(s, null); if (c && typeof c.v === "number") return String(c.v); } return s.replace(/^=/, ""); };
        let rule = null;
        if (t !== "any") {
          rule = { type: t, allowBlank: blank.i.checked, showErrorMessage: showE.i.checked, showInputMessage: showP.i.checked };
          if (t === "list") { const s = f1.value.trim(); if (!s) return false; rule.formulae = [s.startsWith("=") ? s.slice(1) : '"' + s + '"']; if (!drop.i.checked) rule.showDropDown = true; }
          else if (t === "custom") { if (!f1.value.trim()) return false; rule.formulae = [conv(f1.value)]; }
          else { rule.operator = op.value; rule.formulae = op.value === "between" || op.value === "notBetween" ? [conv(f1.value), conv(f2.value)] : [conv(f1.value)]; if (rule.formulae.some((x) => x === "")) return false; }
          if (es.value !== "stop") rule.errorStyle = es.value;
          if (et.value) rule.errorTitle = et.value; if (em.value) rule.error = em.value; if (pt.value) rule.promptTitle = pt.value; if (pm.value) rule.prompt = pm.value;
        }
        begin("데이터 유효성"); snap(cur, "dv");
        cur.dv = cur.dv.map((x) => ({ ...x, ranges: cutAll(x.ranges, ranges) })).filter((x) => x.ranges.length);
        if (rule) cur.dv = [...cur.dv, { rule, ranges }];
        end({ metaOnly: true }); renderSel();
      } });
      const clr = el("button", "fx-btn", "모두 지우기"); clr.onclick = () => { type.value = "any"; sync(); d.okb.click(); }; d.foot.prepend(clr);
    }
    // ---- 이름 관리자 ----
    function nameManager() {
      const box = el("div", "xs-list xs-names");
      const nIn = inp("", "이름 (예: 매출)"), rIn = inp(C.quoteSheet(cur.name) + "!" + absRange(workRange()), "참조 대상"), add = el("button", "fx-btn fx-primary", "추가 · 고치기"), msg = el("div", "xs-hint");
      const form = el("div", "xs-chks"); form.append(nIn, rIn, add);
      const commit = (label, fn) => { const before = new Map(book.names); fn(); const after = new Map(book.names); undoS.push({ label, custom: true, undo: () => { book.names = new Map(before); calc.reset(); changed(); }, redo: () => { book.names = new Map(after); calc.reset(); changed(); } }); redoS.length = 0; calc.reset(); changed(); };
      const draw = () => {
        box.innerHTML = "";
        const all = [...book.names.values()].filter((l) => !l.hidden).sort((a, b) => String(a.label).localeCompare(String(b.label), "ko"));
        if (!all.length && !(book.namesRaw || []).length) box.append(el("div", "xs-hint", "정의된 이름이 없습니다."));
        for (const l of all) {
          const g = l[0], row = el("div", "xs-lrow"), del = el("button", "fx-btn", "삭제"), go = el("button", "fx-btn", "이동");
          del.onclick = () => { commit("이름 삭제", () => book.names.delete(String(l.label).toUpperCase())); draw(); };
          go.onclick = () => { followLink("#" + C.quoteSheet(g.sheet) + "!" + rangeName(g)); };
          row.onclick = (e) => { if (e.target.tagName === "BUTTON") return; nIn.value = l.label; rIn.value = C.quoteSheet(g.sheet) + "!" + absRange(g); };
          row.append(el("span", "xs-lname", l.label + (l.local ? ` (${l.local.name})` : "")), el("span", "xs-lref", C.quoteSheet(g.sheet) + "!" + absRange(g)), go, del); box.append(row);
        }
        for (const n of book.namesRaw || []) { const row = el("div", "xs-lrow"); row.append(el("span", "xs-lname", n.name), el("span", "xs-lref", "=" + n.text)); box.append(row); }
      };
      add.onclick = () => {
        const n = nIn.value.trim(), t = C.parseRef(rIn.value.trim().replace(/^=/, ""));
        if (!/^[A-Za-z_\\ㄱ-힣][\w.ㄱ-힣]*$/.test(n) || C.parseRef(n) || /^[RC]$/i.test(n) || /^(TRUE|FALSE)$/i.test(n)) { msg.textContent = "이름은 글자·밑줄로 시작하고 칸 주소와 같으면 안 됩니다."; return; }
        if (!t) { msg.textContent = "참조 대상을 읽지 못했습니다(예: Sheet1!$A$1:$B$5)."; return; }
        const l = [{ sheet: t.sheet || cur.name, r1: t.r1, c1: t.c1, r2: t.r2, c2: t.c2 }]; l.label = n;
        commit("이름 정의", () => book.names.set(n.toUpperCase(), l)); msg.textContent = `'${n}' 을(를) 정의했습니다.`; draw();
      };
      draw();
      dialog("이름 관리자", col(box, form, msg), { cancel: false, okLabel: "닫기" });
    }
    // ---- 선택하여 붙여넣기 ----
    function pasteSpecial() {
      if (!clip) { Fx.status("먼저 이 표에서 복사(Ctrl+C)하세요 — 선택하여 붙여넣기는 표 안에서 복사한 내용에 씁니다"); return; }
      if (clip.cut) { Fx.status("잘라낸 내용은 선택하여 붙여넣기를 할 수 없습니다"); return; }
      const rad = (name, list, v) => { const d = el("div", "xs-radios"); for (const [k, l] of list) { const x = el("label"); const i = el("input"); i.type = "radio"; i.name = name; i.value = k; i.checked = k === v; x.append(i, el("span", null, l)); d.append(x); } d.val = () => (d.querySelector("input:checked") || {}).value; return d; };
      const what = rad("xs-psw", [["all", "모두"], ["formulas", "수식"], ["values", "값"], ["formats", "서식"], ["notes", "메모"], ["widths", "열 너비"]], "all");
      const op = rad("xs-pso", [["none", "없음"], ["add", "더하기"], ["sub", "빼기"], ["mul", "곱하기"], ["div", "나누기"]], "none");
      const skip = chkBox("내용 있는 셀만 붙여넣기", false), tr = chkBox("행/열 바꿈", false);
      const box = el("div", "xs-pastesp"); box.append(col(el("b", null, "붙여넣기"), what), col(el("b", null, "연산"), op, skip, tr));
      dialog("선택하여 붙여넣기", box, { onOk: () => pasteWith({ what: what.val(), op: op.val(), skipBlanks: skip.i.checked, transpose: tr.i.checked }) });
    }
    function pasteWith(o) {
      if (guard()) return;
      const R = clip.cells.length, Cn = clip.cells[0].length, sg = clip.g, src = clip.sheet, g0 = sel;
      const TR = o.transpose ? Cn : R, TC = o.transpose ? R : Cn;
      if (o.what === "widths") { begin("열 너비 붙여넣기"); snap(cur, "colMeta"); for (let j = 0; j < Cn; j++) { const m = src.colMeta.get(sg.c1 + j), n = { ...(cur.colMeta.get(g0.c1 + j) || {}) }; if (m && m.w != null) n.w = m.w; else delete n.w; cur.colMeta.set(g0.c1 + j, n); } end({ metaOnly: true }); layout(); return; }
      const opf = { add: (a, b) => a + b, sub: (a, b) => a - b, mul: (a, b) => a * b, div: (a, b) => (b === 0 ? null : a / b) }[o.op];
      begin("선택하여 붙여넣기");
      for (let i = 0; i < R; i++) for (let j = 0; j < Cn; j++) {
        const s0 = clip.cells[i][j];
        if (o.skipBlanks && (!s0 || (s0.v == null && s0.f == null))) continue;
        const r = g0.r1 + (o.transpose ? j : i), c = g0.c1 + (o.transpose ? i : j); if (r >= MAXR || c >= MAXC) continue;
        const k = K(r, c), old = cur.cells.get(k), n = old ? { ...old } : { v: null };
        const sv = s0 ? (s0.f != null ? calc.value(src, sg.r1 + i, sg.c1 + j) : calc.plain(s0)) : null;
        if (o.what === "all" || o.what === "formulas" || o.what === "values") {
          if (opf) {
            const a = calc.value(cur, r, c), b = sv;
            if ((typeof a === "number" || a == null) && (typeof b === "number" || b == null)) { const x = opf(a || 0, b || 0); delete n.f; delete n.fr; n.v = x == null ? { error: "#DIV/0!" } : x; }
          } else if (o.what === "values" || !s0 || s0.f == null) { delete n.f; delete n.fr; n.v = isErr(sv) ? { error: sv.error } : sv; }
          else { n.f = C.moveRefs(s0.f, r - (sg.r1 + i), c - (sg.c1 + j)); delete n.fr; n.v = null; }
          if (o.what !== "all" && s0 && s0.s && s0.s.numFmt && !(n.s && n.s.numFmt && n.s.numFmt !== "General") && o.what === "formulas") n.s = { ...(n.s || {}), numFmt: s0.s.numFmt };
        }
        if (o.what === "all" || o.what === "formats") { if (s0 && s0.s) n.s = s0.s; else delete n.s; }
        if (o.what === "all" || o.what === "notes") { if (s0 && s0.note) n.note = s0.note; else if (o.what === "notes") delete n.note; }
        if (o.what === "all") { if (s0 && s0.link) n.link = s0.link; else delete n.link; }
        putCell(cur, k, n.v == null && n.f == null && !n.s && !n.note && !n.link ? null : n);
      }
      end(); layout(); setSel(g0.r1, g0.c1, Math.min(MAXR - 1, g0.r1 + TR - 1), Math.min(MAXC - 1, g0.c1 + TC - 1));
    }
    // ---- 텍스트 나누기 ----
    function textToColumns() {
      const g = workRange(), e = calc.ext(cur);
      if (g.c1 !== g.c2) { msgBox("텍스트 나누기는 한 번에 한 열만 할 수 있습니다."); return; }
      const r2 = Math.min(g.r2, e.mr); if (r2 < g.r1) { Fx.status("나눌 글자가 없습니다"); return; }
      const ds = { tab: chkBox("탭", true), semi: chkBox("세미콜론", false), comma: chkBox("쉼표", true), space: chkBox("공백", false) }, other = inp("", "기타"), cons = chkBox("연속된 구분 기호를 하나로", false);
      other.style.width = "60px";
      const pv = el("div", "xs-tcprev");
      const split = (s) => {
        const set = []; if (ds.tab.i.checked) set.push("\t"); if (ds.semi.i.checked) set.push(";"); if (ds.comma.i.checked) set.push(","); if (ds.space.i.checked) set.push(" "); if (other.value) set.push(other.value[0]);
        const out = []; let f = "", q = false;
        for (let i = 0; i < s.length; i++) { const ch = s[i]; if (q) { if (ch === '"') { if (s[i + 1] === '"') { f += '"'; i++; } else q = false; } else f += ch; continue; } if (ch === '"' && f === "") { q = true; continue; } if (set.includes(ch)) { if (!(cons.i.checked && f === "" && out.length && set.includes(s[i - 1]))) out.push(f); f = ""; continue; } f += ch; }
        out.push(f); return out;
      };
      const texts = []; for (let r = g.r1; r <= r2; r++) { const cell = cur.cells.get(K(r, g.c1)); texts.push(cell && cell.f == null && cell.v != null ? String(textAt(cur, r, g.c1)) : null); }
      const prev = () => { pv.innerHTML = ""; const t = el("table", "fx-dlg-grid"); for (const s of texts.slice(0, 6)) { const tr = el("tr"); for (const x of s == null ? [""] : split(s)) tr.append(el("td", null, x)); t.append(tr); } pv.append(t); };
      for (const x of [...Object.values(ds).map((d) => d.i), other, cons.i]) x.addEventListener(x.type === "checkbox" ? "change" : "input", prev);
      const opts = el("div", "xs-chks"); opts.append(...Object.values(ds), other);
      prev();
      dialog("텍스트 나누기", col(el("b", null, "구분 기호"), opts, cons, el("b", null, "미리 보기"), pv), { onOk: () => {
        if (guard({ r1: g.r1, c1: g.c1, r2, c2: g.c1 + 30 })) return false;
        begin("텍스트 나누기");
        texts.forEach((s, i) => { if (s == null) return; const r = g.r1 + i; split(s).forEach((x, j) => { const k = K(r, g.c1 + j); putCell(cur, k, parseInput(x, cur.cells.get(k))); }); });
        end(); layout();
      } });
    }
    // ---- 중복된 항목 제거 ----
    function removeDuplicates() {
      let g = single() ? region(sel.ar, sel.ac) : workRange(); const e = calc.ext(cur);
      g = { ...g, r2: Math.min(g.r2, e.mr), c2: Math.min(g.c2, e.mc) };
      if (g.r2 < g.r1) return Fx.status("데이터가 없습니다");
      if (cur.merges.some((m) => m.r2 >= g.r1 && m.r1 <= g.r2 && m.c2 >= g.c1 && m.c1 <= g.c2)) { msgBox("병합된 셀이 있으면 중복을 제거할 수 없습니다."); return; }
      const headGuess = [...Array(g.c2 - g.c1 + 1)].every((_, j) => typeof calc.value(cur, g.r1, g.c1 + j) === "string");
      const head = chkBox("내 데이터에 머리글 표시", headGuess), cols = el("div", "xs-chkcol"), boxes = [];
      const drawCols = () => { cols.innerHTML = ""; boxes.length = 0; for (let c = g.c1; c <= g.c2; c++) { const b = chkBox(head.i.checked ? String(textAt(cur, g.r1, c) || "열 " + colName(c)) : "열 " + colName(c), true); b.c = c; boxes.push(b); cols.append(b); } };
      head.i.onchange = drawCols; drawCols();
      dialog("중복된 항목 제거", col(el("div", "xs-hint", `범위 ${rangeName(g)}`), head, el("b", null, "열"), cols), { onOk: () => {
        const keyCols = boxes.filter((b) => b.i.checked).map((b) => b.c); if (!keyCols.length) return false;
        if (guard(g)) return false;
        const r0 = head.i.checked ? g.r1 + 1 : g.r1, seen = new Set(), keep = [];
        for (let r = r0; r <= g.r2; r++) { const key = keyCols.map((c) => { const v = calc.value(cur, r, c); return v == null ? "" : typeof v === "string" ? "s" + v.toLowerCase() : typeof v + v; }).join("\u0001"); if (seen.has(key)) continue; seen.add(key); keep.push(r); }
        const dup = g.r2 - r0 + 1 - keep.length;
        if (dup) {
          begin("중복된 항목 제거");
          const rows = keep.map((r) => { const a = []; for (let c = g.c1; c <= g.c2; c++) a.push(cur.cells.get(K(r, c))); return { r, a }; });
          rows.forEach((row, i) => row.a.forEach((cell, j) => { const r = r0 + i; let n = cell ? { ...cell } : null; if (n && n.f != null && r !== row.r) { n.f = C.moveRefs(n.f, r - row.r, 0); delete n.fr; } putCell(cur, K(r, g.c1 + j), n); }));
          for (let r = r0 + keep.length; r <= g.r2; r++) for (let c = g.c1; c <= g.c2; c++) putCell(cur, K(r, c), null);
          end(); layout();
        }
        setTimeout(() => msgBox(dup ? `중복된 값 ${dup}개를 찾아 제거했습니다. 고유한 값 ${keep.length}개가 남아 있습니다.` : "중복된 값이 없습니다."), 0);
      } });
    }
    // ---- 시트 보호 ----
    async function protectSheet() {
      const sh = cur;
      if (sh.protect) {
        const off = () => { begin("시트 보호 해제"); snap(sh, "protect"); sh.protect = null; end({ metaOnly: true }); syncTools(); Fx.status("시트 보호를 해제했습니다"); };
        if (!sh.protect.hashValue && !sh.protect.password) { off(); return; }
        const pw = inp(""); pw.type = "password";
        dialog("시트 보호 해제", col(frow("암호", pw)), { onOk: async () => {
          let ok = false;
          if (sh.protect.hashValue) ok = (await xlHash(pw.value, sh.protect.saltValue || "", +sh.protect.spinCount || 0)) === sh.protect.hashValue;
          else { let h = 0; for (let i = pw.value.length - 1; i >= 0; i--) { h = ((h >> 14) & 1) | ((h << 1) & 0x7fff); h ^= pw.value.charCodeAt(i); } h = ((h >> 14) & 1) | ((h << 1) & 0x7fff); h ^= pw.value.length; h ^= 0xce4b; ok = h.toString(16).toUpperCase() === String(sh.protect.password).toUpperCase(); }
          if (!ok) { setTimeout(() => msgBox("암호가 올바르지 않습니다."), 0); return; }
          off();
        } });
        return;
      }
      const pw = inp(""), pw2 = inp(""); pw.type = pw2.type = "password";
      dialog("시트 보호", col(el("div", "xs-hint", "잠긴 셀은 고칠 수 없게 됩니다. 암호는 선택입니다."), frow("암호", pw), frow("암호 확인", pw2)), { onOk: async () => {
        if (pw.value !== pw2.value) { setTimeout(() => msgBox("암호 확인이 같지 않습니다."), 0); return false; }
        const p = { sheet: true, objects: true, scenarios: true };
        if (pw.value) { const salt = new Uint8Array(16); crypto.getRandomValues(salt); Object.assign(p, { algorithmName: "SHA-512", saltValue: u8ToB64(salt), spinCount: 100000 }); Fx.status("암호를 굳히는 중…"); p.hashValue = await xlHash(pw.value, p.saltValue, 100000); }
        begin("시트 보호"); snap(sh, "protect"); sh.protect = p; end({ metaOnly: true }); syncTools(); Fx.status("시트를 보호했습니다");
      } });
    }
    function lockCells(lock) {
      restyle(lock ? "셀 잠금" : "셀 잠금 해제", (s) => ({ ...s, protection: { ...(s.protection || {}), locked: lock } }));
    }
    // ---- 시트 숨기기 ----
    function hideSheet(sh, hide) {
      if (hide && book.sheets.filter((s) => !s.hidden).length <= 1) { msgBox("통합 문서에는 보이는 시트가 하나 이상 있어야 합니다."); return; }
      const old = sh.hidden;
      const apply = (h) => { sh.hidden = h; if (h && sh === cur) switchSheet(book.sheets.find((s) => !s.hidden), true); else if (!h) switchSheet(sh, true); drawTabs(); dirtyOnce = true; Fx.dirty(); };
      apply(hide ? "hidden" : false);
      undoS.push({ label: hide ? "시트 숨기기" : "시트 숨기기 취소", custom: true, undo: () => apply(old), redo: () => apply(hide ? "hidden" : false) }); redoS.length = 0;
    }
    function unhideDialog() {
      const list = book.sheets.filter((s) => s.hidden && s.hidden !== "veryHidden");
      if (!list.length) { Fx.status("숨긴 시트가 없습니다"); return; }
      const s = selBox(list.map((x) => [String(x.uid), x.name]), String(list[0].uid)); s.size = Math.min(8, list.length + 1);
      dialog("숨기기 취소", col(el("div", "xs-hint", "다시 보일 시트:"), s), { onOk: () => { const sh = list.find((x) => String(x.uid) === s.value); if (sh) hideSheet(sh, false); } });
    }
    // ---- 그룹(윤곽) ----
    const outAxis = () => (sel.mode === "cols" ? "c" : "r");
    function outline(d) {
      const axis = outAxis(), [a, b] = axis === "c" ? colsSel() : rowsSel(), M0 = axis === "c" ? "colMeta" : "rowMeta";
      begin(d > 0 ? "그룹" : "그룹 해제"); snap(cur, M0); const M = cur[M0];
      for (let i = a; i <= b; i++) { const m = { ...(M.get(i) || {}) }; const l = Math.max(0, Math.min(7, (m.outline || 0) + d)); if (l) m.outline = l; else { delete m.outline; if (d < 0) delete m.hidden; } if (Object.keys(m).length) M.set(i, m); else M.delete(i); }
      end({ metaOnly: true }); layout();
    }
    function outBlock(axis, i) {
      const M = axis === "c" ? cur.colMeta : cur.rowMeta, lv = (j) => ((M.get(j) || {}).outline || 0);
      if (!lv(i) && lv(i - 1)) i--; else if (!lv(i) && lv(i + 1)) i++;
      const L = lv(i); if (!L) return null;
      let a = i, b = i; while (a > 0 && lv(a - 1) >= L) a--; while (lv(b + 1) >= L) b++;
      return [a, b];
    }
    function collapseAt(axis, i, hide) {
      const blk = outBlock(axis, i); if (!blk) { Fx.status("그룹이 없습니다 — 먼저 데이터 ▸ 그룹"); return; }
      const M0 = axis === "c" ? "colMeta" : "rowMeta";
      begin(hide ? "그룹 접기" : "그룹 펼치기"); snap(cur, M0); const M = cur[M0];
      for (let j = blk[0]; j <= blk[1]; j++) { const m = { ...(M.get(j) || {}) }; if (hide) m.hidden = true; else delete m.hidden; M.set(j, m); }
      end({ metaOnly: true }); layout();
    }
    // ---- 수식 감사(참조 추적) ----
    function tracePrec() {
      const cell = cur.cells.get(K(sel.ar, sel.ac)); if (!cell || cell.f == null) { Fx.status("수식이 있는 셀을 고르세요"); return; }
      let n = 0;
      for (const t of C.scanRefs(cell.f)) {
        let g = t; if (t.kind === "name") { const l = book.names.get(t.name.toUpperCase()); if (!l || !l[0]) continue; g = l[0]; }
        if (g.sheet != null && g.sheet.toLowerCase() !== cur.name.toLowerCase()) { arrows.push({ ext: true, to: { r: sel.ar, c: sel.ac } }); n++; continue; }
        arrows.push({ from: { r1: g.r1, c1: g.c1, r2: Math.min(g.r2, MAXR - 1), c2: Math.min(g.c2, MAXC - 1) }, to: { r: sel.ar, c: sel.ac } }); n++;
      }
      render(); Fx.status(n ? `참조되는 셀 ${n}곳을 표시했습니다` : "참조하는 칸이 없습니다");
    }
    function traceDep() {
      const r0 = sel.ar, c0 = sel.ac; let n = 0;
      for (const sh of book.sheets) for (const [k, cell] of sh.cells) {
        if (cell.f == null) continue;
        const hit = calc.depsOf(sh, k, cell).some((d) => d.sheet.toLowerCase() === cur.name.toLowerCase() && r0 >= d.r1 && r0 <= d.r2 && c0 >= d.c1 && c0 <= d.c2);
        if (!hit) continue; n++;
        if (sh === cur) arrows.push({ from: { r1: r0, c1: c0, r2: r0, c2: c0 }, to: { r: KR(k), c: KC(k) }, dep: true }); else arrows.push({ ext: true, from: { r1: r0, c1: c0, r2: r0, c2: c0 }, dep: true });
      }
      render(); Fx.status(n ? `참조하는 셀 ${n}곳을 표시했습니다` : "이 셀을 참조하는 수식이 없습니다");
    }
    function arrowsHtml() {
      if (!arrows.length) return "";
      let h = "", x0 = Infinity, y0 = Infinity, x1 = 0, y1 = 0; const segs = [];
      const ctr = (r, c) => { const q = cellRect(r, c); return [q.x + Math.min(q.w / 2, 30), q.y + q.h / 2]; };
      for (const a of arrows) {
        if (a.ext) { const p = a.to ? ctr(a.to.r, a.to.c) : ctr(a.from.r1, a.from.c1); const q = a.to ? [p[0] - 40, p[1] - 30] : [p[0] + 40, p[1] - 30]; segs.push({ a: a.to ? q : p, b: a.to ? p : q, ext: true }); continue; }
        const p = ctr(a.from.r1, a.from.c1), q = ctr(a.to.r, a.to.c), box = a.from.r1 !== a.from.r2 || a.from.c1 !== a.from.c2 ? rectOf(a.from) : null;
        segs.push({ a: p, b: q, box });
      }
      for (const s of segs) { for (const p of [s.a, s.b]) { x0 = Math.min(x0, p[0]); y0 = Math.min(y0, p[1]); x1 = Math.max(x1, p[0]); y1 = Math.max(y1, p[1]); } if (s.box) { x0 = Math.min(x0, s.box.x); y0 = Math.min(y0, s.box.y); x1 = Math.max(x1, s.box.x + s.box.w); y1 = Math.max(y1, s.box.y + s.box.h); } }
      x0 -= 12; y0 -= 12; x1 += 12; y1 += 12;
      h += `<svg class="xs-arrows" style="left:${x0}px;top:${y0}px" width="${x1 - x0}" height="${y1 - y0}"><defs><marker id="xsah" markerWidth="8" markerHeight="8" refX="7" refY="4" orient="auto"><path d="M0,0 L8,4 L0,8 z" fill="#1f4bd8"/></marker></defs>`;
      for (const s of segs) {
        if (s.box) h += `<rect x="${s.box.x - x0}" y="${s.box.y - y0}" width="${s.box.w}" height="${s.box.h}" fill="none" stroke="#1f4bd8" stroke-width="1.5"/>`;
        h += `<line x1="${s.a[0] - x0}" y1="${s.a[1] - y0}" x2="${s.b[0] - x0}" y2="${s.b[1] - y0}" stroke="${s.ext ? "#000" : "#1f4bd8"}" stroke-width="1.5" ${s.ext ? 'stroke-dasharray="4 3"' : ""} marker-end="url(#xsah)"/><circle cx="${s.a[0] - x0}" cy="${s.a[1] - y0}" r="3" fill="#1f4bd8"/>`;
        if (s.ext) h += `<rect x="${(s.ext && s.a[0] < s.b[0] ? s.a[0] : s.b[0]) - x0 - 9}" y="${Math.min(s.a[1], s.b[1]) - y0 - 7}" width="16" height="12" fill="#fff" stroke="#000"/>`;
      }
      return h + "</svg>";
    }
    // ---- 빠른 분석 ----
    function quickAnalysis(btn) {
      const g = workRange(), e = calc.ext(cur), gg = { ...g, r2: Math.min(g.r2, Math.max(g.r1, e.mr)), c2: Math.min(g.c2, Math.max(g.c1, e.mc)) };
      const totals = (fn, right) => {
        if (guard()) return; begin("빠른 분석 합계");
        if (right) { const c = gg.c2 + 1; for (let r = gg.r1; r <= gg.r2; r++) putCell(cur, K(r, c), { v: null, f: `${fn}(${rangeName({ r1: r, c1: gg.c1, r2: r, c2: gg.c2 })})` }); }
        else { const r = gg.r2 + 1; for (let c = gg.c1; c <= gg.c2; c++) putCell(cur, K(r, c), { v: null, f: `${fn}(${rangeName({ r1: gg.r1, c1: c, r2: gg.r2, c2: c })})`, s: { font: { bold: true } } }); }
        end(); layout();
      };
      const r = btn ? btn.getBoundingClientRect() : (() => { const q = rectOf(sel), b = space.getBoundingClientRect(); return { left: b.left + (q.x + q.w) * Z, bottom: b.top + (q.y + q.h) * Z, top: 0, right: 0 }; })();
      popList(fake(r.left, r.bottom), [
        ["서식: 데이터 막대", () => quick.bar()], ["서식: 색조", () => quick.scale()], ["서식: 아이콘 집합", () => quick.icons()], ["서식: 보다 큼…", () => cfDialog("gt")], ["서식: 상위 10%", () => quick.top10()], ["서식: 지우기", () => clearCF(false)], null,
        ["합계: 합계(아래 행)", () => totals("SUM")], ["합계: 평균(아래 행)", () => totals("AVERAGE")], ["합계: 개수(아래 행)", () => totals("COUNT")], ["합계: 합계(오른쪽 열)", () => totals("SUM", true)], null,
        ...(objOk && window.FxChart ? [["차트 만들기", insertChart]] : []), ...(objOk ? [["표로 만들기", createTable]] : []),
      ]);
    }
    // ---- 자동 채우기 옵션 ----
    function fillOptions(x, y) {
      if (!afo) return; const f = afo;
      const redo2 = (mode) => { const t = undoS[undoS.length - 1]; if (t && t.label === "채우기") { undo(); redoS.pop(); } doFill(f.src, f.dst, mode); afo = { ...f, mode }; renderSel(); };
      popList(fake(x, y), [["셀 복사", () => redo2("copy")], ["연속 데이터 채우기", () => redo2("series")], ["서식만 채우기", () => redo2("format")], ["서식 없이 채우기", () => redo2("noformat")]]);
    }
    // ---- 피벗 표: 새로 고침 · 필드 배치 편집 · 새로 만들기 ----
    const PV_SUBS = [["sum", "합계"], ["count", "개수"], ["average", "평균"], ["max", "최대"], ["min", "최소"], ["product", "곱"], ["countNums", "숫자 개수"], ["stdDev", "표준 편차"], ["stdDevp", "표준 편차(전체)"], ["var", "분산"], ["varp", "분산(전체)"]];
    const PV_BLANK = "(비어 있음)";
    const pvKey = (v) => (v == null || v === "" ? PV_BLANK : typeof v === "boolean" ? (v ? "TRUE" : "FALSE") : String(v));
    const pvList = () => ((book.keep && book.keep.pivots) || []).filter((p) => !p.error);
    const pvByName = (n) => book.sheets.find((s) => s.origName === n) || calc.sheet(n);
    const pvSheetOf = (p) => (p.sh && book.sheets.includes(p.sh) ? p.sh : pvByName(p.sheet));
    const pvSrcOf = (p) => (p.srcSh && book.sheets.includes(p.srcSh) ? p.srcSh : pvByName(p.source.sheet || p.sheet));
    // 피벗 계산(시트는 객체로 찾는다 — 새로 만든 피벗은 시트 이름이 바뀌어도 따라간다)
    function pvCompute(p) {
      const sh = pvSheetOf(p), src = pvSrcOf(p);
      const q = { ...p, sheet: "\u0001T", source: { ...p.source, sheet: "\u0001S" } };
      return FxSheetKeep.computePivot(q, (sn, r, c) => { const s = sn === "\u0001T" ? sh : sn === "\u0001S" ? src : calc.sheet(sn); return s ? calc.value(s, r, c) : null; });
    }
    function pvWrite(sh, cells) {
      let n = 0;
      for (const x of cells || []) {
        const k = K(x.r, x.c), old = sh.cells.get(k), v = x.v === undefined ? null : x.v;
        if (old && old.f == null && calc.plain(old) === v) continue;
        if (!old && v == null) continue;
        const nc = old ? { ...old, v } : { v }; delete nc.f; delete nc.fr;
        putCell(sh, k, nc.v == null && !nc.s && !nc.note && !nc.link ? null : nc); n++;
      }
      return n;
    }
    // 보고서 필터 칸까지 포함한 피벗 영역
    const pvArea = (p) => { const L = p.location; if (!L) return null; const np = (p.pageFields || []).length; return { r1: Math.max(0, L.r1 - (np ? np + 1 : 0)), c1: L.c1, r2: L.r2, c2: L.c2 }; };
    function pivotAt(sh, r, c) { return pvList().find((p) => { const a = pvArea(p); return a && pvSheetOf(p) === sh && r >= a.r1 && r <= a.r2 && c >= a.c1 && c <= a.c2; }) || null; }
    function replacePivot(p0, np) { book.keep.pivots = book.keep.pivots.map((x) => (x === p0 ? np : x)); }
    function refreshPivots() {
      const ps = pvList();
      if (!ps.length || !window.FxSheetKeep) { Fx.status("이 문서에는 피벗 표가 없습니다"); return; }
      begin("피벗 표 새로 고침"); snapPivots(); let n = 0;
      for (const p of ps) {
        const sh = pvSheetOf(p); if (!sh) continue;
        let res; try { res = pvCompute(p); } catch (e) { Fx.L("피벗 계산 실패 " + e); continue; }
        n += pvWrite(sh, res.cells);
        if (res.location && JSON.stringify(res.location) !== JSON.stringify(p.location)) replacePivot(p, { ...p, location: res.location });
      }
      end(); Fx.status(`피벗 표 ${ps.length}개를 원본 데이터로 다시 집계했습니다 — 칸 ${n}개 바뀜(엑셀에서 열 때도 새로 고침됨)`);
    }
    // 원본 머리글(필드 이름)
    function pvNames(p) {
      const g = FxSheetKeep.parseA1(p.source.ref), src = pvSrcOf(p); if (!g || !src) return [];
      const out = [], used = new Set();
      for (let c = g.c1; c <= g.c2; c++) { let n = calc.value(src, g.r1, c); n = n == null || n === "" ? "열" + (c - g.c1 + 1) : String(n); let m = n, i = 2; while (used.has(m.toLowerCase())) m = n + i++; used.add(m.toLowerCase()); out.push(m); }
      return out;
    }
    // 보고서 필터에 고른 항목(키) — 원래 피벗은 항목 번호로 들고 있다
    const pvPageKey = (p, x) => { if (x.key !== undefined) return x.key; if (x.item == null || !p.fieldItems[x.fld]) return null; const it = p.fieldItems[x.fld][x.item]; return it && p.cacheItems[x.fld] ? pvKey(p.cacheItems[x.fld][it.x]) : null; };
    // 배치 바꾸기(되돌리기 한 번)
    function applyPivotLayout(p0, L, label = "피벗 표 필드") {
      const names = pvNames(p0);
      const auto = (d) => !d.name || PV_SUBS.some(([, l]) => d.name === `${l} : ${names[d.fld]}`) || /^(Sum|Count|Average|Max|Min) of /.test(d.name);
      const old = new Map(p0.dataFields.map((d) => [d.fld + ":" + (d.subtotal || "sum"), d]));
      const np = {
        ...p0, dirty: true,
        rowFields: L.rows.slice(), colFields: L.cols.slice(),
        dataFields: L.vals.map((v) => { const o = old.get(v.fld + ":" + v.subtotal); return { fld: v.fld, subtotal: v.subtotal, name: o && !auto(o) ? o.name : null, numFmtId: o ? o.numFmtId : null }; }),
        pageFields: L.filters.map((x) => ({ fld: x.fld, item: null, key: x.key == null ? null : x.key })),
        grandRow: L.grandRow, grandCol: L.grandCol,
      };
      const sh = pvSheetOf(p0); if (!sh) return;
      let before = []; try { before = pvCompute(p0).cells; } catch {}
      // 보고서 필터 칸(위쪽 nPg 행 + 빈 행)이 남의 내용과 겹치면 피벗을 그만큼 아래로(엑셀처럼 덮어쓰지 않는다)
      const nPg = np.pageFields.length; let loc = { ...p0.location };
      const mine = new Set(before.map((x) => K(x.r, x.c)));
      const busy = (r, c) => { const x = sh.cells.get(K(r, c)); return !!x && !mine.has(K(r, c)) && (x.v != null || x.f != null); };
      if (nPg) { let k = Math.max(0, nPg + 1 - loc.r1); while (k < 1000) { const top = loc.r1 + k - nPg - 1; let ok = true; for (let r = top; r < loc.r1 + k && ok; r++) for (let c = loc.c1; c <= loc.c1 + 1; c++) if (busy(r, c)) { ok = false; break; } if (ok) break; k++; } if (k) loc = { ...loc, r1: loc.r1 + k, r2: loc.r2 + k }; }
      np.location = loc;
      begin(label); snapPivots();
      let res; try { res = pvCompute(np); } catch (e) { end(); msgBox("피벗 표를 계산하지 못했습니다: " + e.message); return; }
      const keep = new Set(res.cells.map((x) => K(x.r, x.c)));
      pvWrite(sh, before.filter((x) => !keep.has(K(x.r, x.c))).map((x) => ({ r: x.r, c: x.c, v: null })));
      pvWrite(sh, res.cells);
      np.location = res.location;
      replacePivot(p0, np);
      end(); layout();
      Fx.status("피벗 표 배치를 바꿨습니다 — 저장하면 피벗 정의 · 캐시도 새로 씁니다");
      return np;
    }
    // 필드 목록 창: 필드를 필터 · 열 · 행 · 값 칸으로 끌어 놓는다(칸마다 옮기기 메뉴도 있음)
    function pivotFields(p0) {
      if (!window.FxSheetKeep) return;
      p0 = p0 || pivotAt(cur, sel.ar, sel.ac);
      if (!p0) { Fx.status("피벗 표 안의 칸을 고르세요"); return; }
      const names = pvNames(p0), g = FxSheetKeep.parseA1(p0.source.ref), src = pvSrcOf(p0);
      if (!names.length) { msgBox("피벗 원본 범위를 찾지 못했습니다: " + p0.source.ref); return; }
      const isNum = (f) => { let n = 0, t = 0; for (let r = g.r1 + 1; r <= Math.min(g.r2, g.r1 + 500); r++) { const v = calc.value(src, r, g.c1 + f); if (v == null || v === "") continue; t++; if (typeof v === "number") n++; } return t > 0 && n === t; };
      const itemsOf = (f) => { const set = new Set(); for (let r = g.r1 + 1; r <= g.r2; r++) set.add(pvKey(calc.value(src, r, g.c1 + f))); return [...set].sort((a, b) => (a === PV_BLANK ? 1 : b === PV_BLANK ? -1 : a.localeCompare(b, "ko", { numeric: true }))); };
      const L = {
        rows: p0.rowFields.filter((f) => f >= 0), cols: p0.colFields.filter((f) => f >= 0),
        vals: p0.dataFields.map((d) => ({ fld: d.fld, subtotal: d.subtotal || "sum" })),
        filters: (p0.pageFields || []).map((x) => ({ fld: x.fld, key: pvPageKey(p0, x) })),
        grandRow: p0.grandRow !== false, grandCol: p0.grandCol !== false,
      };
      const AREAS = [["filters", "필터"], ["cols", "열"], ["rows", "행"], ["vals", "값"]];
      const used = (f) => L.rows.includes(f) || L.cols.includes(f) || L.filters.some((x) => x.fld === f) || L.vals.some((x) => x.fld === f);
      const removeAll = (f) => { L.rows = L.rows.filter((x) => x !== f); L.cols = L.cols.filter((x) => x !== f); L.filters = L.filters.filter((x) => x.fld !== f); L.vals = L.vals.filter((x) => x.fld !== f); };
      // 항목 하나를 area 의 at 자리로(값 칸은 같은 필드를 여러 번 넣을 수 있다 — 엑셀처럼)
      const moveTo = (from, idx, f, area, at) => {
        let entry = null;
        if (from) { const arr = L[from]; entry = arr[idx]; L[from] = arr.filter((_, i) => i !== idx); }
        if (area === "vals") { if (from === "vals" && entry) L.vals.splice(at == null ? L.vals.length : Math.min(at, L.vals.length), 0, entry); else L.vals.splice(at == null ? L.vals.length : at, 0, { fld: f, subtotal: isNum(f) ? "sum" : "count" }); return; }
        if (area == null) return;
        // 행 · 열 · 필터에는 한 번만
        L.rows = L.rows.filter((x) => x !== f); L.cols = L.cols.filter((x) => x !== f); L.filters = L.filters.filter((x) => x.fld !== f);
        const item = area === "filters" ? (from === "filters" && entry ? entry : { fld: f, key: null }) : f;
        const arr = L[area]; arr.splice(at == null ? arr.length : Math.min(at, arr.length), 0, item);
      };
      const wrap = el("div", "xs-pv");
      const list = el("div", "xs-pvlist"), grid = el("div", "xs-pvgrid"), opts = el("div", "xs-pvopts");
      const gr = chkBox("행 총합계", L.grandRow), gc = chkBox("열 총합계", L.grandCol);
      gr.i.onchange = () => { L.grandRow = gr.i.checked; }; gc.i.onchange = () => { L.grandCol = gc.i.checked; };
      opts.append(gr, gc);
      let drag = null;   // { from, idx, f }
      const dropOn = (node, area, atFn) => {
        node.addEventListener("dragover", (e) => { if (!drag) return; e.preventDefault(); node.classList.add("xs-pvover"); });
        node.addEventListener("dragleave", () => node.classList.remove("xs-pvover"));
        node.addEventListener("drop", (e) => { e.preventDefault(); e.stopPropagation(); node.classList.remove("xs-pvover"); if (!drag) return; const d = drag; drag = null; let at = atFn ? atFn(e) : null; if (d.from === area && at != null && d.idx < at) at--; moveTo(d.from, d.idx, d.f, area, at); draw(); });
      };
      const draw = () => {
        list.innerHTML = ""; grid.innerHTML = "";
        list.append(el("div", "xs-pvhead", "보고서에 넣을 필드"));
        names.forEach((n, f) => {
          const row = chkBox(n, used(f)); row.classList.add("xs-pvfield"); row.dataset.fld = f; row.draggable = true;
          row.addEventListener("dragstart", (e) => { drag = { from: null, idx: -1, f }; e.dataTransfer.setData("text/plain", String(f)); });
          row.i.onchange = () => { if (row.i.checked) moveTo(null, -1, f, isNum(f) ? "vals" : "rows"); else removeAll(f); draw(); };
          list.append(row);
        });
        dropOn(list, null);
        for (const [area, label] of AREAS) {
          const box = el("div", "xs-pvarea"); box.dataset.area = area;
          box.append(el("div", "xs-pvhead", label));
          const arr = L[area];
          arr.forEach((it, i) => {
            const f = area === "vals" || area === "filters" ? it.fld : it;
            const chip = el("div", "xs-pvchip"); chip.draggable = true; chip.dataset.fld = f; chip.dataset.i = i;
            chip.addEventListener("dragstart", (e) => { drag = { from: area, idx: i, f }; e.dataTransfer.setData("text/plain", String(f)); });
            chip.append(el("span", "xs-pvname", area === "vals" ? `${(PV_SUBS.find((x) => x[0] === it.subtotal) || PV_SUBS[0])[1]} : ${names[f]}` : names[f]));
            if (area === "vals") { const sb = selBox(PV_SUBS, it.subtotal); sb.className += " xs-pvsub"; sb.title = "값 요약 기준"; sb.onchange = () => { it.subtotal = sb.value; draw(); }; chip.append(sb); }
            if (area === "filters") { const sb = selBox([["", "(모두)"], ...itemsOf(f).map((k) => [k, k])], it.key == null ? "" : it.key); sb.className += " xs-pvpage"; sb.title = "보고서 필터 항목"; sb.onchange = () => { it.key = sb.value === "" ? null : sb.value; }; chip.append(sb); }
            const mv = selBox([["", "옮기기…"], ["filters", "필터로"], ["cols", "열로"], ["rows", "행으로"], ["vals", "값으로"], ["up", "위로"], ["down", "아래로"], ["remove", "필드 제거"]], ""); mv.className += " xs-pvmove";
            mv.onchange = () => {
              const v = mv.value; if (!v) return;
              if (v === "remove") L[area] = arr.filter((_, j) => j !== i);
              else if (v === "up" || v === "down") { const j = v === "up" ? i - 1 : i + 1; if (j >= 0 && j < arr.length) { const t = arr[i]; arr[i] = arr[j]; arr[j] = t; } }
              else moveTo(area, i, f, v);
              draw();
            };
            chip.append(mv);
            dropOn(chip, area, () => i);
            box.append(chip);
          });
          dropOn(box, area, null);
          grid.append(box);
        }
      };
      draw();
      wrap.append(list, el("div", "xs-pvright", ""), opts);
      wrap.children[1].append(el("div", "xs-pvtip", "아래 칸 사이로 필드를 끌어 놓으세요"), grid);
      dialog(`피벗 표 필드 — ${p0.name}`, wrap, { cls: "xs-pvdlg", onOk: () => { applyPivotLayout(p0, L); } });
    }
    // 저장용 피벗 명세(sheet-keep writePivots) — 시트 이름은 지금 이름, 숨긴 항목 · 고른 필터 항목 · 항목 순서는 키(글자)로
    function pivotSpecs() {
      return pvList().map((p) => {
        const sh = pvSheetOf(p), src = pvSrcOf(p), hidden = {}, order = {};
        (p.fieldItems || []).forEach((list, f) => { if (!list || !list.length) return; const ci = p.cacheItems[f] || []; order[f] = list.map((i) => pvKey(ci[i.x])); const h = list.filter((i) => i.h).map((i) => pvKey(ci[i.x])); if (h.length) hidden[f] = h; });
        return { path: p.path || null, cachePath: p.cachePath || null, isNew: !!p.isNew, dirty: !!p.dirty, name: p.name, cacheId: p.cacheId, cacheKey: p.name,
          sheet: sh ? sh.name : p.sheet, srcSheet: src ? src.name : p.source.sheet, srcRef: p.source.ref, location: p.location,
          rowFields: p.rowFields.slice(), colFields: p.colFields.slice(), dataFields: p.dataFields.map((d) => ({ fld: d.fld, subtotal: d.subtotal || "sum", name: d.name || null })),
          pageFields: (p.pageFields || []).map((x) => ({ fld: x.fld, key: pvPageKey(p, x) })), hidden, order,
          grandRow: p.grandRow !== false, grandCol: p.grandCol !== false, rowHeader: p.rowHeader || null, colHeader: p.colHeader || null };
      });
    }
    // 새 피벗 표: 원본 범위 + 놓을 곳(새 워크시트 · 기존 워크시트)
    function createPivot() {
      if (!objOk || !window.FxSheetKeep) { Fx.status("피벗 표는 xlsx 에서만 만들 수 있습니다"); return; }
      if (editing) commitEdit();
      let g = single() ? region(sel.ar, sel.ac) : workRange(); const e = calc.ext(cur);
      g = { ...g, r2: Math.min(g.r2, Math.max(e.mr, g.r1)), c2: Math.min(g.c2, Math.max(e.mc, g.c1)) };
      const srcIn = inp(C.quoteSheet(cur.name) + "!" + rangeName(g));
      const whereSel = selBox([["new", "새 워크시트"], ["here", "기존 워크시트"]], "new"); whereSel.className += " xs-pvwhere";
      const atIn = inp(""); atIn.placeholder = "예: Sheet1!H3"; atIn.className += " xs-pvat";
      dialog("피벗 테이블 만들기", col(frow("표/범위", srcIn), frow("놓을 위치", whereSel), frow("위치(기존 워크시트)", atIn)), { onOk: () => {
        const t = C.parseRef(srcIn.value.trim()); if (!t) { msgBox("원본 범위가 올바르지 않습니다."); return false; }
        const srcSh = t.sheet ? calc.sheet(t.sheet) : cur; if (!srcSh) { msgBox("원본 시트를 찾지 못했습니다."); return false; }
        if (t.r2 <= t.r1) { msgBox("원본 범위에 머리글 행과 데이터 행이 있어야 합니다."); return false; }
        for (let c = t.c1; c <= t.c2; c++) { const v = calc.value(srcSh, t.r1, c); if (v == null || v === "") { msgBox("원본 범위의 첫 행(머리글)에 빈 칸이 있으면 피벗 표를 만들 수 없습니다."); return false; } }
        let sh = null, r1 = 2, c1 = 0;
        if (whereSel.value !== "new") {
          const a = C.parseRef(atIn.value.trim() || addr(sel.ar, sel.ac)); if (!a) { msgBox("놓을 위치가 올바르지 않습니다."); return false; }
          sh = a.sheet ? calc.sheet(a.sheet) : cur; if (!sh) { msgBox("놓을 시트를 찾지 못했습니다."); return false; }
          r1 = a.r1; c1 = a.c1;
          if (sh === srcSh && r1 <= t.r2 && r1 + 2 >= t.r1 && c1 <= t.c2 && c1 + 2 >= t.c1) { msgBox("피벗 표를 원본 범위와 겹치게 놓을 수 없습니다."); return false; }
        }
        begin("피벗 표 만들기"); snapBook(); snapPivots();
        if (!sh) {
          let i = book.sheets.length + 1; while (book.sheets.some((s) => s.name.toLowerCase() === ("sheet" + i))) i++;
          sh = newSheet("Sheet" + i); book.sheets.splice(book.sheets.indexOf(srcSh), 0, sh);
        }
        book.keep = book.keep || { vba: false, pivots: [], other: [] };
        let n = 1; const taken = new Set(pvList().map((p) => String(p.name).toLowerCase())); while (taken.has("피벗 테이블" + n)) n++;
        const p = { sheet: sh.name, sh, srcSh, path: null, cachePath: null, isNew: true, dirty: true, name: "피벗 테이블" + n, cacheId: null,
          location: { r1, c1, r2: r1 + 2, c2: c1 + 2 }, firstHeaderRow: 1, firstDataRow: 1, firstDataCol: 1, grandRow: true, grandCol: true, dataOnRows: false, compact: true,
          rowHeader: null, colHeader: null, grandCaption: null, rowFields: [], colFields: [], dataFields: [], pageFields: [], fieldItems: [], cacheFields: [], cacheItems: [],
          source: { sheet: srcSh.name, ref: rangeName({ r1: t.r1, c1: t.c1, r2: t.r2, c2: t.c2 }), name: null } };
        book.keep.pivots = [...(book.keep.pivots || []), p];
        end(); drawTabs(); if (sh !== cur) switchSheet(sh); setSel(r1, c1, r1, c1);
        Fx.status(`'${p.name}' 을(를) 만들었습니다 — 필드를 끌어 놓아 보고서를 만드세요`);
        setTimeout(() => pivotFields(p), 0);
      } });
    }
    // ---- 표(서식 있는 표) ----
    function tableAt(r, c) { return cur.tables.find((t) => r >= t.g.r1 && r <= t.g.r2 && c >= t.g.c1 && c <= t.g.c2) || null; }
    function createTable() {
      if (!objOk) { Fx.status("표 서식은 xlsx 에서만 저장됩니다"); return; }
      if (editing) commitEdit();
      if (tableAt(sel.ar, sel.ac)) { Fx.status("이미 표 안입니다"); return; }
      let g = single() ? region(sel.ar, sel.ac) : workRange(); const e = calc.ext(cur);
      g = { ...g, r2: Math.max(g.r1 + 1, Math.min(g.r2, Math.max(e.mr, g.r1 + 1))), c2: Math.min(g.c2, Math.max(g.c1, e.mc)) };
      if (cur.tables.some((t) => t.g.r2 >= g.r1 && t.g.r1 <= g.r2 && t.g.c2 >= g.c1 && t.g.c1 <= g.c2)) { msgBox("표는 다른 표와 겹칠 수 없습니다."); return; }
      if (cur.merges.some((m) => m.r2 >= g.r1 && m.r1 <= g.r2 && m.c2 >= g.c1 && m.c1 <= g.c2)) { msgBox("병합된 셀이 있는 범위는 표로 만들 수 없습니다."); return; }
      if (guard(g)) return;
      const inT = inp(rangeName(g)), head = chkBox("머리글 포함", [...Array(g.c2 - g.c1 + 1)].every((_, j) => typeof calc.value(cur, g.r1, g.c1 + j) === "string"));
      dialog("표 만들기", col(frow("범위", inT), head), { onOk: () => {
        const t0 = C.parseRef(inT.value.trim()); if (!t0) return false;
        g = { r1: t0.r1, c1: t0.c1, r2: t0.r2, c2: t0.c2 };
        begin("표 만들기"); snap(cur, "tables");
        if (!head.i.checked) { insDelInTx("r", g.r1); g = { ...g, r2: g.r2 + 1 }; }
        const used = new Set();
        for (let c = g.c1; c <= g.c2; c++) { let s = String(textAt(cur, g.r1, c) || "").trim() || "열" + (c - g.c1 + 1), b = s, i = 2; while (used.has(s.toLowerCase())) s = b + i++; used.add(s.toLowerCase()); const k = K(g.r1, c), old = cur.cells.get(k); if (!old || old.f != null || textAt(cur, g.r1, c) !== s) putCell(cur, k, { ...(old || {}), v: s, f: undefined }); }
        let n = 1; const all = new Set(book.sheets.flatMap((s) => s.tables.map((t) => t.name.toLowerCase()))); while (all.has("표" + n)) n++;
        cur.tables = [...cur.tables, { name: "표" + n, g, style: { theme: "TableStyleMedium2", showRowStripes: true }, header: true, totals: false, obj: null }];
        end(); layout(); Fx.status(`'표${n}' 을(를) 만들었습니다 — 서식 ▸ 표 스타일로 색을 바꿀 수 있습니다`);
      } });
    }
    // 표 만들기 안에서 머리글 행을 끼울 때(같은 되돌리기 묶음)
    function insDelInTx(axis, at) {
      const sh = cur; snap(sh, "cells colMeta rowMeta merges objs cf dv tables page rowBreaks colBreaks filter sparks scen ignoreErr");
      const cells = new Map(); for (const [k, cell] of sh.cells) { let r = KR(k), c = KC(k); if (r >= at) r++; let nc = cell; if (cell.f != null) { const f = C.shiftRefs(cell.f, sh.name, sh.name, "r", at, 1); if (f !== cell.f) { nc = { ...cell, f }; delete nc.fr; } } cells.set(K(r, c), nc); }
      sh.cells = cells; sh.rowMeta = shiftMap(sh.rowMeta, at, 1); sh.merges = sh.merges.map((m) => adjG(m, "r", at, 1)); shiftExtras(sh, "r", at, 1); sh.extOk = false; sh.fix = null;
    }
    function tableStyle(theme) {
      const t = tableAt(sel.ar, sel.ac); if (!t) { Fx.status("표 안의 칸을 고르세요"); return; }
      begin("표 스타일"); snap(cur, "tables"); cur.tables = cur.tables.map((x) => (x === t ? { ...x, style: { ...x.style, theme } } : x)); end({ metaOnly: true }); render();
    }
    function tableToRange() {
      const t = tableAt(sel.ar, sel.ac); if (!t) { Fx.status("표 안의 칸을 고르세요"); return; }
      begin("범위로 변환"); snap(cur, "tables"); cur.tables = cur.tables.filter((x) => x !== t); end({ metaOnly: true }); render();
    }

    // =====================================================================
    // 엑셀 부가 기능 ⑤ 도구 줄 · 메뉴
    // =====================================================================
    const ICON2 = {
      cf: '<rect x="3" y="3" width="14" height="14" fill="none" stroke="currentColor" stroke-width="1.3"/><rect x="5" y="5" width="4" height="4" fill="#d93025"/><rect x="11" y="5" width="4" height="4" fill="#f4b400"/><rect x="5" y="11" width="4" height="4" fill="#188038"/><path d="M11 13h4" stroke="currentColor" stroke-width="1.5"/>',
      table: '<rect x="3" y="4" width="14" height="12" fill="none" stroke="currentColor" stroke-width="1.3"/><rect x="3" y="4" width="14" height="3.5" fill="currentColor" opacity=".55"/><path d="M3 11h14M8 7.5v8.5M12.5 7.5v8.5" stroke="currentColor" stroke-width="1"/>',
      data: '<ellipse cx="10" cy="5" rx="6" ry="2.2" fill="none" stroke="currentColor" stroke-width="1.4"/><path d="M4 5v10c0 1.2 2.7 2.2 6 2.2s6-1 6-2.2V5M4 10c0 1.2 2.7 2.2 6 2.2s6-1 6-2.2" fill="none" stroke="currentColor" stroke-width="1.4"/>',
      review: '<path d="M4 4h12v9H9l-3 3v-3H4z" fill="none" stroke="currentColor" stroke-width="1.4" stroke-linejoin="round"/>',
      print: '<path d="M6 8V3h8v5M6 14H4V8h12v6h-2" fill="none" stroke="currentColor" stroke-width="1.4"/><rect x="6" y="11.5" width="8" height="5.5" fill="none" stroke="currentColor" stroke-width="1.4"/>',
    };
    const svg2 = (k) => `<svg width="18" height="18" viewBox="0 0 20 20">${ICON2[k]}</svg>`;
    function buildToolbar2() {
      if (book.kind === "csv") {
        const g = group();
        tb(g, svg2("data") + '<span class="xs-caret">▾</span>', "데이터 도구", (e, b) => popList(b, dataItems()), "xs-pop-btn");
        if (typeof Fx.exportPdf === "function") tb(g, svg2("print") + '<span class="xs-caret">▾</span>', "인쇄 · PDF (Ctrl+P)", (e, b) => popList(b, printItems()), "xs-pop-btn");
        return;
      }
      const g = group();
      if (rich) tb(g, svg2("cf") + '<span class="xs-caret">▾</span>', "조건부 서식", (e, b) => popList(b, cfItems()), "xs-pop-btn");
      if (objOk) tb(g, svg2("table") + '<span class="xs-caret">▾</span>', "표 서식 (Ctrl+T)", (e, b) => popList(b, tableItems()), "xs-pop-btn");
      tb(g, svg2("data") + '<span class="xs-caret">▾</span>', "데이터 도구", (e, b) => popList(b, dataItems()), "xs-pop-btn");
      tools.review = tb(g, svg2("review") + '<span class="xs-caret">▾</span>', "검토 — 메모 · 링크 · 참조 추적 · 보호", (e, b) => popList(b, reviewItems()), "xs-pop-btn");
      tb(g, svg2("print") + '<span class="xs-caret">▾</span>', "인쇄 · 페이지 설정 (Ctrl+P)", (e, b) => popList(b, printItems()), "xs-pop-btn");
    }
    const cfItems = () => [
      ["셀 강조: 보다 큼…", () => cfDialog("gt")], ["셀 강조: 보다 작음…", () => cfDialog("lt")], ["셀 강조: 다음 값의 사이에 있음…", () => cfDialog("between")], ["셀 강조: 같음…", () => cfDialog("eq")], ["셀 강조: 텍스트 포함…", () => cfDialog("text")], ["셀 강조: 중복 값…", () => cfDialog("dup")], null,
      ["상위 10개 항목…", () => cfDialog("top")], ["하위 10개 항목…", () => cfDialog("bottom")], ["평균 초과", () => quick.above(false)], ["평균 미만", () => quick.above(true)], null,
      ...Object.keys(CF_BAR).map((k) => ["데이터 막대: " + k, () => quick.bar(k)]), null,
      ...Object.keys(CF_SCALE).map((k) => ["색조: " + k, () => quick.scale(k)]), null,
      ["아이콘: 신호등", () => quick.icons("3TrafficLights1")], ["아이콘: 화살표", () => quick.icons("3Arrows")], ["아이콘: 기호", () => quick.icons("3Symbols")], null,
      ["새 규칙(수식)…", () => cfDialog("formula")], ["규칙 지우기: 선택한 셀", () => clearCF(false)], ["규칙 지우기: 시트 전체", () => clearCF(true)], ["규칙 관리…", cfManager],
    ];
    const tableItems = () => [
      ["표 만들기…", createTable, "Ctrl+T"], null,
      ["표 스타일: 파랑(보통)", () => tableStyle("TableStyleMedium2")], ["표 스타일: 주황(보통)", () => tableStyle("TableStyleMedium3")], ["표 스타일: 녹색(보통)", () => tableStyle("TableStyleMedium7")],
      ["표 스타일: 파랑(연함)", () => tableStyle("TableStyleLight9")], ["표 스타일: 회색(연함)", () => tableStyle("TableStyleLight1")], ["표 스타일: 진한 파랑", () => tableStyle("TableStyleDark2")], null,
      ["범위로 변환", tableToRange],
    ];
    const dataItems = () => [
      ...(book.kind !== "csv" ? [["데이터 유효성 검사…", dvDialog]] : []),
      ["텍스트 나누기…", textToColumns], ["중복된 항목 제거…", removeDuplicates], null,
      ["그룹", () => outline(1), "Shift+Alt+→"], ["그룹 해제", () => outline(-1), "Shift+Alt+←"], ["그룹 접기", () => collapseAt(outAxis(), outAxis() === "c" ? sel.ac : sel.ar, true)], ["그룹 펼치기", () => collapseAt(outAxis(), outAxis() === "c" ? sel.ac : sel.ar, false)], null,
      ...(book.kind !== "csv" ? [["이름 관리자…", nameManager, "Ctrl+F3"]] : []),
      ...(rich && window.FxSheetKeep && saveMode === "exceljs" ? [["피벗 테이블 만들기…", createPivot]] : []),
      ...(((book.keep && book.keep.pivots) || []).length ? [["피벗 표 필드…", () => pivotFields()], ["피벗 표 새로 고침", refreshPivots, "Alt+F5"]] : []),
      ["선택하여 붙여넣기…", pasteSpecial, "Ctrl+Alt+V"], ["빠른 분석", () => quickAnalysis(), "Ctrl+Q"], null,
      ["사용자 지정 정렬…", sortDialog], ["고급 필터…", advancedFilter], ...(cur.advFilter ? [["고급 필터 지우기(모든 행 표시)", clearAdvanced]] : []), ...(cur.filter ? [["필터 다시 적용", () => { begin("필터 다시 적용"); snap(cur, "rowMeta"); applyFilter(); end({ metaOnly: true }); layout(); }, "Ctrl+Alt+L"], ["필터 조건 모두 지우기", () => { if (!cur.filter.crit.size) return; begin("필터 지우기"); snap(cur, "filter rowMeta"); cur.filter = { ...cur.filter, crit: new Map() }; applyFilter(); end({ metaOnly: true }); layout(); }]] : []), null,
      ["가상 분석: 목표값 찾기…", goalSeek], ...(rich ? [["가상 분석: 시나리오 관리자…", scenarioManager]] : []), null,
      ...(rich ? [["스파크라인: 꺾은선형 · 열 · 승패…", sparkDialog], ["스파크라인 지우기", clearSparks], null] : []),
      ["함수 삽입(함수 마법사)…", () => fnWizard(), "Shift+F3"],
    ];
    const reviewItems = () => [
      ["메모 삽입 · 편집…", editNote, "Shift+F2"], ["메모 삭제", deleteNotes], ["하이퍼링크…", linkDialog, "Ctrl+K"], null,
      ["참조되는 셀 추적", tracePrec], ["참조하는 셀 추적", traceDep], ["연결선 제거", () => { arrows = []; render(); }], [showF ? "수식 숨기기" : "수식 표시", () => { showF = !showF; render(); }, "Ctrl+`"], null,
      ["오류 검사…", errorCheck], null, [cur.protect ? "시트 보호 해제…" : "시트 보호…", protectSheet], ["셀 잠금 해제(보호돼도 고칠 수 있게)", () => lockCells(false)], ["셀 잠금", () => lockCells(true)],
    ];
    const printItems = () => [
      ...(typeof Fx.exportPdf === "function" ? [["PDF로 인쇄…", () => printDialog(), "Ctrl+P"]] : [["인쇄 미리보기…", () => printDialog(), "Ctrl+P"]]),
      ["페이지 설정…", () => printDialog("setup")], null,
      ["인쇄 영역 설정", () => setPrintArea(false)], ["인쇄 영역 해제", () => setPrintArea(true)], null,
      [cur.breakView ? "기본 보기" : "쪽 나누기 미리보기", toggleBreakView], ["페이지 나누기 삽입", () => setBreaks("ins")], ["페이지 나누기 제거", () => setBreaks("del")], ["페이지 나누기 모두 원래대로", () => setBreaks("reset")],
    ];

    // =====================================================================
    // 엑셀 부가 기능 ⑥ 셀 서식 전체 · 사용자 지정 정렬 · 고급 필터 · 스파크라인 · 함수 마법사 ·
    //   오류 검사 · 목표값 찾기 · 시나리오 · 차트 서식
    // =====================================================================
    const hexOf = (c, fb) => { const v = xlColor(c, null); if (!v) return fb; const m = v.match(/\d+/g); return "#" + m.slice(0, 3).map((n) => (+n).toString(16).padStart(2, "0")).join(""); };
    const argbOf = (hex) => "FF" + hex.replace("#", "").toUpperCase();
    // ---- 셀 서식(Ctrl+1) — 표시 형식 · 맞춤 · 글꼴 · 테두리 · 채우기 · 보호 ----
    const NF_CATS = [
      ["general", "일반"], ["number", "숫자"], ["currency", "통화"], ["acct", "회계"], ["date", "날짜"], ["time", "시간"], ["pct", "백분율"], ["frac", "분수"], ["sci", "지수"], ["text", "텍스트"], ["special", "기타"], ["custom", "사용자 지정"],
    ];
    const NF_DATE = ["yyyy-mm-dd", 'yyyy"년" m"월" d"일"', "yyyy/m/d", "m/d", 'm"월" d"일"', "yy-mm-dd", "yyyy-mm-dd h:mm", 'yyyy"년" m"월" d"일" dddd', "d-mmm-yy", "mmm-yy"];
    const NF_TIME = ["h:mm", "h:mm:ss", "h:mm AM/PM", "h:mm:ss AM/PM", 'h"시" mm"분"', 'h"시" mm"분" ss"초"', "[h]:mm:ss", "mm:ss.0"];
    const NF_FRAC = ["# ?/?", "# ??/??", "# ???/???", "# ?/2", "# ?/4", "# ?/8", "# ??/16", "# ?/10", "# ??/100"];
    const NF_SPECIAL = [["000-000", "우편번호(옛)"], ["00000", "우편번호"], ["[<=9999999]###-####;(0##) ###-####", "전화번호"], ["000000-0000000", "주민등록번호"], ['[DBNum1][$-412]General', "숫자(한자)"], ['[DBNum4][$-412]General', "숫자(한글)"]];
    const BSTYLES = ["thin", "hair", "dotted", "dashed", "dashDot", "dashDotDot", "medium", "mediumDashed", "mediumDashDot", "mediumDashDotDot", "slantDashDot", "thick", "double"];
    const PATTERNS = [["solid", "단색"], ["darkGray", "75% 회색"], ["mediumGray", "50% 회색"], ["lightGray", "25% 회색"], ["gray125", "12.5% 회색"], ["gray0625", "6.25% 회색"], ["darkHorizontal", "가로 줄무늬"], ["darkVertical", "세로 줄무늬"], ["darkDown", "대각선 줄무늬 ↘"], ["darkUp", "대각선 줄무늬 ↗"], ["darkGrid", "격자"], ["darkTrellis", "굵은 격자"], ["lightHorizontal", "얇은 가로 줄무늬"], ["lightVertical", "얇은 세로 줄무늬"], ["lightDown", "얇은 대각선 ↘"], ["lightUp", "얇은 대각선 ↗"], ["lightGrid", "얇은 격자"], ["lightTrellis", "얇은 굵은 격자"]];
    function nfCat(f) {
      if (!f || f === "General") return "general";
      if (f === "@") return "text";
      if (NF_SPECIAL.some((x) => x[0] === f)) return "special";
      if (/^_-|_\(|\* /.test(f)) return "acct";
      if (/%/.test(f)) return "pct";
      if (/E[+-]/i.test(f)) return "sci";
      if (/\?\/[\d?]/.test(f)) return "frac";
      if (/[yd]|m{3,}|"년"|"월"/i.test(f.replace(/"[^"]*"/g, (x) => (/[년월일]/.test(x) ? x : "")))) return "date";
      if (/h|ss|AM\/PM/i.test(f)) return "time";
      if (/[₩$€¥£]/.test(f)) return "currency";
      if (/^[#0,.\-;()[\]a-z가-힣 ]+$/i.test(f)) return "number";
      return "custom";
    }
    function formatCells(tab = "num") {
      if (book.kind === "csv") return;
      if (editing) commitEdit();
      const cell = cur.cells.get(K(sel.ar, sel.ac)), s = styleOf(cur, sel.ar, sel.ac, cell) || {};
      const f = s.font || {}, a = s.alignment || {}, b = s.border || {}, fl = s.fill || {}, pr = s.protection || {};
      const touched = new Set(), T = (k) => () => touched.add(k);
      const back = el("div", "fx-dlg-back"), dlg = el("div", "fx-dlg xs-fmtdlg xs-fmt2");
      const head = el("div", "fx-dlg-head", "셀 서식"), body = el("div", "fx-dlg-body"), foot = el("div", "fx-dlg-foot");
      const tabs = el("div", "xs-tabsel"), panes = {};
      const TABS = [["num", "표시 형식"], ["align", "맞춤"], ["font", "글꼴"], ["border", "테두리"], ["fill", "채우기"], ["prot", "보호"]].filter((x) => rich || x[0] === "num");
      const show = (k) => { for (const [id] of TABS) { panes[id].style.display = id === k ? "" : "none"; tabs.querySelector(`[data-t="${id}"]`).classList.toggle("on", id === k); } };
      for (const [id, l] of TABS) { const bt = el("button", "fx-btn", l); bt.dataset.t = id; bt.type = "button"; bt.onclick = () => show(id); tabs.append(bt); panes[id] = el("div", "fx-dlg-col xs-fpane"); }
      const row = (label, node) => { const d = el("label", "fx-dlg-row xs-dr"); d.append(el("span", null, label), node); return d; };
      const ck = (l, v, k) => { const x = chkBox(l, v); x.i.addEventListener("change", T(k)); return x; };
      // 표시 형식
      const curF = s.numFmt || "General";
      const fmtIn = inp(curF, "서식 코드 (예: #,##0.0)"); fmtIn.addEventListener("input", T("num"));
      const cat = selBox(NF_CATS, nfCat(curF)), dec = inp(2); dec.type = "number"; dec.min = 0; dec.max = 30; dec.style.width = "60px";
      const sep = chkBox("1000 단위 구분 기호(,) 사용", /#,##/.test(curF)), neg = selBox([["-", "-1,234"], ["red", "1,234 (빨강)"], ["paren", "(1,234)"], ["redparen", "(1,234) (빨강)"]], /\[Red\]/i.test(curF) ? (/\(/.test(curF) ? "redparen" : "red") : /\(#/.test(curF) ? "paren" : "-");
      const sym = selBox([["₩", "₩ 한국어"], ["$", "$ 영어(미국)"], ["€", "€ 유로"], ["¥", "¥ 일본어"], ["£", "£ 영국"], ["", "없음"]], (/[₩$€¥£]/.exec(curF) || ["₩"])[0]);
      const list = el("select", "fx-select xs-nflist"); list.size = 7;
      const prev = el("div", "xs-fprev");
      const d0 = /\.(0+)/.exec(curF); dec.value = d0 ? d0[1].length : /^(0|#,##0)$/.test(curF) ? 0 : 2;
      const sample = cell ? (cell.f != null ? calc.value(cur, sel.ar, sel.ac) : calc.plain(cell)) : 1234.5;
      const upd = () => { const code = fmtIn.value || "General"; prev.textContent = "보기: " + (typeof sample === "number" ? fmtNum(sample, code) : showVal(sample, { s: { numFmt: code } })); };
      const build = () => {
        const c = cat.value, z = +dec.value > 0 ? "." + "0".repeat(+dec.value) : "", base = (sep.i.checked || c === "currency" ? "#,##0" : "0") + z;
        const ng = (p) => ({ "-": p, red: `${p};[Red]${p}`, paren: `${p}_);(${p})`, redparen: `${p}_);[Red](${p})` })[neg.value];
        if (c === "general") return "General";
        if (c === "number") return ng(base);
        if (c === "currency") return ng((sym.value ? `"${sym.value}"` : "") + "#,##0" + z);
        if (c === "acct") { const q = sym.value ? `"${sym.value}"` : ""; return `_-${q}* #,##0${z}_-;-${q}* #,##0${z}_-;_-${q}* "-"${"?".repeat(+dec.value)}_-;_-@_-`; }
        if (c === "pct") return "0" + z + "%";
        if (c === "sci") return "0" + z + "E+00";
        if (c === "text") return "@";
        return list.value || fmtIn.value;
      };
      const syncCat = () => {
        const c = cat.value; list.innerHTML = "";
        const L = c === "date" ? NF_DATE.map((x) => [x, x]) : c === "time" ? NF_TIME.map((x) => [x, x]) : c === "frac" ? NF_FRAC.map((x) => [x, x]) : c === "special" ? NF_SPECIAL : c === "custom" ? [...new Set(["General", "0", "0.00", "#,##0", "#,##0.00", "0%", "0.00E+00", "@", ...NF_DATE, ...NF_TIME, ...[...cur.cells.values()].slice(0, 3000).map((x) => x.s && x.s.numFmt).filter(Boolean)])].map((x) => [x, x]) : [];
        for (const [v, l] of L) { const o = el("option", null, l + (l !== v ? "  " + v : "")); o.value = v; list.append(o); }
        if (L.some((x) => x[0] === fmtIn.value)) list.value = fmtIn.value;
        list.parentNode && (list.style.display = L.length ? "" : "none");
        for (const [n, on] of [[decRow, /number|currency|acct|pct|sci/.test(c)], [sep, c === "number"], [negRow, /number|currency/.test(c)], [symRow, /currency|acct/.test(c)]]) n.style.display = on ? "" : "none";
      };
      const decRow = row("소수 자릿수", dec), negRow = row("음수", neg), symRow = row("기호", sym);
      const rebuild = () => { touched.add("num"); fmtIn.value = build(); upd(); };
      cat.onchange = () => { syncCat(); if (list.options.length && !list.value) list.selectedIndex = 0; rebuild(); };
      for (const x of [dec, sep.i, neg, sym]) x.addEventListener("change", rebuild); dec.addEventListener("input", rebuild);
      list.onchange = () => { touched.add("num"); fmtIn.value = list.value; upd(); };
      fmtIn.addEventListener("input", upd);
      panes.num.append(row("서식 코드", fmtIn), row("범주", cat), decRow, sep, negRow, symRow, list, prev);
      syncCat(); upd();
      // 맞춤
      const ha = selBox([["", "일반"], ["left", "왼쪽(들여쓰기)"], ["center", "가운데"], ["right", "오른쪽(들여쓰기)"], ["fill", "채우기"], ["justify", "양쪽 맞춤"], ["centerContinuous", "선택 영역의 가운데로"], ["distributed", "균등 분할(들여쓰기)"]], a.horizontal && a.horizontal !== "general" ? a.horizontal : "");
      const va = selBox([["top", "위쪽"], ["middle", "가운데"], ["bottom", "아래쪽"], ["justify", "양쪽 맞춤"], ["distributed", "균등 분할"]], a.vertical || "bottom");
      const ind = inp(a.indent || 0); ind.type = "number"; ind.min = 0; ind.max = 15; ind.style.width = "60px";
      const rot = inp(a.textRotation === 255 ? 0 : a.textRotation > 90 ? 90 - a.textRotation : a.textRotation || 0); rot.type = "number"; rot.min = -90; rot.max = 90; rot.style.width = "60px";
      const vert = ck("세로 쓰기", a.textRotation === 255, "align"), wrap = ck("자동 줄 바꿈", a.wrapText, "align"), shrink = ck("셀에 맞춤", a.shrinkToFit, "align"), mrg = ck("셀 병합", !!mergeAt(cur, sel.ar, sel.ac), "merge");
      for (const x of [ha, va, ind, rot]) { x.addEventListener("change", T("align")); x.addEventListener("input", T("align")); }
      panes.align && panes.align.append(el("b", null, "텍스트 맞춤"), row("가로", ha), row("세로", va), row("들여쓰기", ind), el("b", null, "방향"), row("각도(°)", rot), vert, el("b", null, "텍스트 조정"), wrap, shrink, mrg);
      // 글꼴
      const fname = selBox([...new Set([...FONTS_LIST, f.name || "맑은 고딕"])].map((x) => [x, x]), f.name || "맑은 고딕");
      const fst = selBox([["", "보통"], ["i", "기울임꼴"], ["b", "굵게"], ["bi", "굵은 기울임꼴"]], (f.bold ? "b" : "") + (f.italic ? "i" : "") === "ib" ? "bi" : (f.bold ? "b" : "") + (f.italic ? "i" : ""));
      const fsz = inp(f.size || 11); fsz.type = "number"; fsz.min = 1; fsz.max = 409; fsz.style.width = "60px";
      const ul = selBox([["", "없음"], ["single", "실선"], ["double", "이중 실선"], ["singleAccounting", "실선(회계용)"], ["doubleAccounting", "이중 실선(회계용)"]], f.underline === true ? "single" : f.underline || "");
      const fcol = el("input"); fcol.type = "color"; fcol.value = hexOf(f.color, "#000000");
      const strike = ck("취소선", f.strike, "font"), sup = ck("위 첨자", f.vertAlign === "superscript", "font"), sub = ck("아래 첨자", f.vertAlign === "subscript", "font");
      sup.i.addEventListener("change", () => { if (sup.i.checked) sub.i.checked = false; }); sub.i.addEventListener("change", () => { if (sub.i.checked) sup.i.checked = false; });
      for (const x of [fname, fst, fsz, ul, fcol]) { x.addEventListener("change", T("font")); x.addEventListener("input", T("font")); }
      const fprev = el("div", "xs-fprev xs-fsample fx-paper", "가나다 AaBbCc 123");
      const fupd = () => { Object.assign(fprev.style, { fontFamily: `"${fname.value}",${FONTS}`, fontWeight: /b/.test(fst.value) ? "bold" : "", fontStyle: /i/.test(fst.value) ? "italic" : "", fontSize: Math.min(40, (+fsz.value || 11) * 4 / 3) + "px", color: fcol.value, textDecoration: [ul.value && "underline", strike.i.checked && "line-through"].filter(Boolean).join(" ") || "none", textDecorationStyle: /double/i.test(ul.value) ? "double" : "solid" }); };
      for (const x of [fname, fst, fsz, ul, fcol, strike.i]) { x.addEventListener("change", fupd); x.addEventListener("input", fupd); } fupd();
      const fx2 = el("div", "xs-chks"); fx2.append(strike, sup, sub);
      panes.font && panes.font.append(row("글꼴", fname), row("글꼴 스타일", fst), row("크기", fsz), row("밑줄", ul), row("색", fcol), el("b", null, "효과"), fx2, fprev);
      // 테두리
      const bst = selBox(BSTYLES.map((x) => [x, { thin: "가는 실선", hair: "아주 가는 선", dotted: "점선", dashed: "파선", dashDot: "일점 쇄선", dashDotDot: "이점 쇄선", medium: "중간 실선", mediumDashed: "중간 파선", mediumDashDot: "중간 일점 쇄선", mediumDashDotDot: "중간 이점 쇄선", slantDashDot: "기울어진 일점 쇄선", thick: "굵은 실선", double: "이중 실선" }[x]]), "thin");
      const bcol = el("input"); bcol.type = "color"; bcol.value = "#000000";
      const multiCell = !single() || multi.length;
      const SIDES = [["top", "위"], ["bottom", "아래"], ["left", "왼쪽"], ["right", "오른쪽"], ["insideH", "안쪽 가로"], ["insideV", "안쪽 세로"], ["diagDown", "대각선 ↘"], ["diagUp", "대각선 ↗"]];
      // 상태: undefined = 그대로, null = 지움, {style,color} = 그음
      const bset = {};
      const bprev = el("div", "xs-bprev fx-paper");
      const bdraw = () => {
        const cur0 = (k) => (k in bset ? bset[k] : k === "diagDown" ? (b.diagonal && b.diagonal.down ? b.diagonal : null) : k === "diagUp" ? (b.diagonal && b.diagonal.up ? b.diagonal : null) : k.startsWith("inside") ? null : b[k] && b[k].style ? b[k] : null);
        const ln = (k, x1, y1, x2, y2) => { const v = cur0(k); return v ? `<line x1="${x1}" y1="${y1}" x2="${x2}" y2="${y2}" stroke="${v.color && v.color.argb ? "#" + v.color.argb.slice(2) : "#000"}" stroke-width="${/thick/.test(v.style) ? 3 : /medium/.test(v.style) ? 2 : 1}" ${/dash|dot|hair/i.test(v.style) ? 'stroke-dasharray="4 3"' : ""}/>` : ""; };
        bprev.innerHTML = `<svg width="160" height="100"><rect x="10" y="10" width="140" height="80" fill="#fff" stroke="#ddd"/><text x="80" y="55" font-size="12" text-anchor="middle" fill="#999">텍스트</text>${ln("top", 10, 10, 150, 10)}${ln("bottom", 10, 90, 150, 90)}${ln("left", 10, 10, 10, 90)}${ln("right", 150, 10, 150, 90)}${multiCell ? ln("insideH", 10, 50, 150, 50) + ln("insideV", 80, 10, 80, 90) : ""}${ln("diagDown", 10, 10, 150, 90)}${ln("diagUp", 10, 90, 150, 10)}</svg>`;
      };
      const pen = () => ({ style: bst.value, color: { argb: argbOf(bcol.value) } });
      const sideBtns = el("div", "xs-chks");
      for (const [k, l] of SIDES) { if (k.startsWith("inside") && !multiCell) continue; const bt = el("button", "fx-btn", l); bt.type = "button"; bt.onclick = () => { touched.add("border"); const was = bset[k]; bset[k] = was && was.style === bst.value ? null : pen(); bdraw(); }; sideBtns.append(bt); }
      const pre = el("div", "xs-chks");
      for (const [k, l] of [["none", "없음"], ["outline", "윤곽선"], ["inside", "안쪽"]]) { if (k === "inside" && !multiCell) continue; const bt = el("button", "fx-btn", l); bt.type = "button"; bt.onclick = () => { touched.add("border"); if (k === "none") for (const [s2] of SIDES) bset[s2] = null; else if (k === "outline") for (const s2 of ["top", "bottom", "left", "right"]) bset[s2] = pen(); else for (const s2 of ["insideH", "insideV"]) bset[s2] = pen(); bdraw(); }; pre.append(bt); }
      bdraw();
      panes.border && panes.border.append(el("b", null, "선"), row("스타일", bst), row("색", bcol), el("b", null, "미리 설정"), pre, el("b", null, "테두리 (누르면 그음/지움)"), sideBtns, bprev);
      // 채우기
      const isPat = fl.type === "pattern" && fl.pattern && fl.pattern !== "none";
      const noFill = chkBox("채우기 없음", !isPat && fl.type !== "gradient");
      const bg = el("input"); bg.type = "color"; bg.value = isPat ? hexOf(fl.pattern === "solid" ? fl.fgColor : fl.bgColor, "#ffff00") : "#ffff00";
      const pst = selBox(PATTERNS, isPat ? fl.pattern : "solid"), pcol = el("input"); pcol.type = "color"; pcol.value = isPat && fl.pattern !== "solid" ? hexOf(fl.fgColor, "#000000") : "#000000";
      for (const x of [noFill.i, bg, pst, pcol]) { x.addEventListener("change", T("fill")); x.addEventListener("input", T("fill")); }
      bg.addEventListener("input", () => { noFill.i.checked = false; });
      const fsw = el("div", "xs-fprev xs-fillprev2 fx-paper");
      const fdraw = () => { const n = fillNew(); fsw.style.background = n ? patternCss(n) : "#fff"; };
      const fillNew = () => noFill.i.checked ? null : pst.value === "solid" ? { type: "pattern", pattern: "solid", fgColor: { argb: argbOf(bg.value) } } : { type: "pattern", pattern: pst.value, fgColor: { argb: argbOf(pcol.value) }, bgColor: { argb: argbOf(bg.value) } };
      for (const x of [noFill.i, bg, pst, pcol]) { x.addEventListener("change", fdraw); x.addEventListener("input", fdraw); } fdraw();
      panes.fill && panes.fill.append(noFill, row("배경색", bg), row("무늬 스타일", pst), row("무늬 색", pcol), el("b", null, "보기"), fsw);
      // 보호
      const lock = ck("잠금", pr.locked !== false, "prot"), hid = ck("숨김(수식 숨기기)", !!pr.hidden, "prot");
      panes.prot && panes.prot.append(lock, hid, el("div", "xs-hint", "셀을 잠그거나 수식을 숨기는 것은 시트를 보호해야 효과가 있습니다(검토 ▸ 시트 보호)."));
      body.append(tabs, ...TABS.map(([id]) => panes[id]));
      const close = () => { back.remove(); focusGrid(); };
      const okb = el("button", "fx-btn fx-primary", "확인"), nob = el("button", "fx-btn", "취소");
      nob.onclick = close;
      okb.onclick = () => {
        if (fmtIn.value !== curF) touched.add("num");
        close();
        if (!touched.size) return;
        if (guard()) return;
        const nf = fmtIn.value || "General", deg = Math.max(-90, Math.min(90, Math.round(+rot.value || 0)));
        begin("셀 서식");
        if (touched.has("merge") && rich) { const g = workRange(); const m0 = mergeAt(cur, sel.ar, sel.ac); snap(cur, "merges"); if (mrg.i.checked && !m0 && (g.r2 > g.r1 || g.c2 > g.c1)) { cur.merges = cur.merges.filter((m) => m.r2 < g.r1 || m.r1 > g.r2 || m.c2 < g.c1 || m.c1 > g.c2); cur.merges.push({ ...g }); } else if (!mrg.i.checked) cur.merges = cur.merges.filter((m) => m.r2 < g.r1 || m.r1 > g.r2 || m.c2 < g.c1 || m.c1 > g.c2); }
        for (const sg of allSel()) {
          const g = workRange(sg);
          forRange({ ...g, r2: Math.min(g.r2, g.r1 + 100000) }, (r, c, k) => {
            const o = cur.cells.get(k), base = (o && o.s) || (cur.colMeta.get(c) || {}).style || {};
            const n = { ...base };
            if (touched.has("num")) n.numFmt = nf;
            if (rich && touched.has("align")) { const al = { ...(base.alignment || {}), horizontal: ha.value || undefined, vertical: va.value === "bottom" ? undefined : va.value, indent: +ind.value || undefined, wrapText: wrap.i.checked || undefined, shrinkToFit: shrink.i.checked || undefined, textRotation: vert.i.checked ? 255 : deg ? (deg < 0 ? 90 - deg : deg) : undefined }; for (const x in al) if (al[x] === undefined) delete al[x]; if (Object.keys(al).length) n.alignment = al; else delete n.alignment; }
            if (rich && touched.has("font")) { const ft = { ...(base.font || {}), name: fname.value, size: +fsz.value || 11, bold: /b/.test(fst.value), italic: /i/.test(fst.value), underline: ul.value ? (ul.value === "single" ? true : ul.value) : false, strike: strike.i.checked, color: { argb: argbOf(fcol.value) } }; if (sup.i.checked) ft.vertAlign = "superscript"; else if (sub.i.checked) ft.vertAlign = "subscript"; else delete ft.vertAlign; n.font = ft; }
            if (rich && touched.has("border")) {
              const bd = { ...(base.border || {}) };
              const put = (side, v) => { if (v === undefined) return; if (v) bd[side] = { ...v }; else delete bd[side]; };
              put("top", r === g.r1 ? bset.top : bset.insideH); put("bottom", r === g.r2 ? bset.bottom : bset.insideH);
              put("left", c === g.c1 ? bset.left : bset.insideV); put("right", c === g.c2 ? bset.right : bset.insideV);
              if (bset.diagDown !== undefined || bset.diagUp !== undefined) { const dn = bset.diagDown !== undefined ? bset.diagDown : bd.diagonal && bd.diagonal.down ? bd.diagonal : null, up = bset.diagUp !== undefined ? bset.diagUp : bd.diagonal && bd.diagonal.up ? bd.diagonal : null; const v = dn || up; if (v) bd.diagonal = { style: v.style, color: v.color, down: !!dn, up: !!up }; else delete bd.diagonal; }
              if (Object.keys(bd).length) n.border = bd; else delete n.border;
            }
            if (rich && touched.has("fill")) { const nf2 = fillNew(); if (nf2) n.fill = nf2; else delete n.fill; }
            if (rich && touched.has("prot")) n.protection = { locked: lock.i.checked, hidden: hid.i.checked };
            const nc = o ? { ...o } : { v: null }; if (Object.keys(n).length) nc.s = n; else delete nc.s;
            putCell(cur, k, nc);
          });
        }
        end(); layout();
      };
      foot.append(nob, okb);
      dlg.append(head, body, foot); back.append(dlg); document.body.append(back);
      back.addEventListener("keydown", (e) => { e.stopPropagation(); if (e.key === "Escape") close(); if (e.key === "Enter" && !/^(SELECT|BUTTON|TEXTAREA)$/.test(e.target.tagName)) okb.click(); });
      back.addEventListener("mousedown", (e) => { if (e.target === back) close(); });
      show(TABS.some((x) => x[0] === tab) ? tab : "num"); setTimeout(() => (tab === "num" ? fmtIn : tabs.querySelector(".on")).focus(), 0);
    }
    // 무늬 채우기 → CSS 배경
    function patternCss(fl) {
      const fg = xlColor(fl.fgColor, "#000"), bg = xlColor(fl.bgColor, "#fff"), p = fl.pattern;
      if (!p || p === "solid") return fg;
      const pct = { darkGray: 0.75, mediumGray: 0.5, lightGray: 0.25, gray125: 0.125, gray0625: 0.0625 }[p];
      if (pct != null) return `repeating-conic-gradient(${fg} 0 ${pct * 25}%, ${bg} 0 25%) 0 0/4px 4px`;
      const w = /^light/.test(p) ? 1 : 2;
      if (/Horizontal/.test(p)) return `repeating-linear-gradient(0deg, ${fg} 0 ${w}px, ${bg} ${w}px 4px)`;
      if (/Vertical/.test(p)) return `repeating-linear-gradient(90deg, ${fg} 0 ${w}px, ${bg} ${w}px 4px)`;
      if (/Down/.test(p)) return `repeating-linear-gradient(45deg, ${fg} 0 ${w}px, ${bg} ${w}px 4px)`;
      if (/Up/.test(p)) return `repeating-linear-gradient(-45deg, ${fg} 0 ${w}px, ${bg} ${w}px 4px)`;
      if (/Grid/.test(p)) return `repeating-linear-gradient(0deg, ${fg} 0 ${w}px, transparent ${w}px 4px), repeating-linear-gradient(90deg, ${fg} 0 ${w}px, ${bg} ${w}px 4px)`;
      return `repeating-linear-gradient(45deg, ${fg} 0 ${w}px, transparent ${w}px 4px), repeating-linear-gradient(-45deg, ${fg} 0 ${w}px, ${bg} ${w}px 4px)`;
    }

    // ---- 사용자 지정 정렬(여러 기준) ----
    function sortDialog() {
      if (editing) commitEdit();
      if (multi.length) { msgBox("이 명령은 여러 범위 선택에 사용할 수 없습니다."); return; }
      let g = single() ? region(sel.ar, sel.ac) : workRange(); const e = calc.ext(cur);
      g = { ...g, r2: Math.min(g.r2, e.mr), c2: Math.min(g.c2, e.mc) };
      if (g.r2 <= g.r1 && g.c2 <= g.c1) { Fx.status("정렬할 데이터가 없습니다"); return; }
      const headGuess = [...Array(g.c2 - g.c1 + 1)].every((_, j) => typeof calc.value(cur, g.r1, g.c1 + j) === "string") || (cur.filter && cur.filter.r === g.r1);
      const head = chkBox("내 데이터에 머리글 표시", headGuess), cs = chkBox("대/소문자 구분", false), ltr = chkBox("왼쪽에서 오른쪽으로(열 정렬)", false);
      const lv = el("div", "xs-sortlv"), levels = [];
      const colOpts = () => { const L = []; if (ltr.i.checked) { for (let r = g.r1; r <= g.r2; r++) L.push([String(r), `${r + 1}행`]); } else for (let c = g.c1; c <= g.c2; c++) L.push([String(c), head.i.checked ? String(textAt(cur, g.r1, c) || "열 " + colName(c)) : "열 " + colName(c)]); return L; };
      const addLv = (k) => { const s1 = selBox(colOpts(), k != null ? String(k) : colOpts()[0][0]), o = selBox([["asc", "오름차순"], ["desc", "내림차순"]], "asc"), on = selBox([["v", "셀 값"], ["fill", "셀 색"], ["font", "글꼴 색"]], "v"); const d = el("div", "xs-chks"); const rm = el("button", "fx-btn", "기준 삭제"); rm.type = "button"; rm.onclick = () => { levels.splice(levels.indexOf(x), 1); d.remove(); }; d.append(el("span", null, levels.length ? "다음 기준" : "정렬 기준"), s1, on, o, rm); const x = { s1, o, on, d }; levels.push(x); lv.append(d); };
      const refresh = () => { for (const x of levels) { const v = x.s1.value; x.s1.innerHTML = ""; for (const [k, l] of colOpts()) { const op = el("option", null, l); op.value = k; x.s1.append(op); } if ([...x.s1.options].some((o) => o.value === v)) x.s1.value = v; } };
      head.i.onchange = refresh; ltr.i.onchange = refresh;
      addLv(Math.min(Math.max(sel.ac, g.c1), g.c2));
      const add = el("button", "fx-btn", "+ 기준 추가"); add.type = "button"; add.onclick = () => addLv(null);
      dialog("정렬", col(el("div", "xs-hint", `범위 ${rangeName(g)}`), add, lv, el("div", "xs-chks"), head, cs, ltr), { onOk: () => {
        const keys = levels.map((x) => ({ i: +x.s1.value, desc: x.o.value === "desc", on: x.on.value }));
        sortBy(g, keys, { header: head.i.checked, cs: cs.i.checked, ltr: ltr.i.checked });
      } });
    }
    function sortBy(g, keys, o) {
      if (cur.protect && !cur.protect.sort && guard(g)) return;
      if (cur.merges.some((m) => m.r2 >= g.r1 && m.r1 <= g.r2 && m.c2 >= g.c1 && m.c1 <= g.c2)) { msgBox("병합된 셀이 있으면 정렬할 수 없습니다."); return; }
      const ltr = !!o.ltr, a1 = ltr ? (o.header ? g.c1 + 1 : g.c1) : (o.header ? g.r1 + 1 : g.r1), a2 = ltr ? g.c2 : g.r2;
      const keyVal = (i, k) => { const r = ltr ? k.i : i, c = ltr ? i : k.i; if (k.on === "v") return calc.value(cur, r, c); const st = styleOf(cur, r, c, cur.cells.get(K(r, c))) || {}; return k.on === "fill" ? (st.fill && st.fill.pattern && st.fill.pattern !== "none" ? 0 : 1) : (st.font && st.font.color ? 0 : 1); };
      const items = []; for (let i = a1; i <= a2; i++) { const cells = []; if (ltr) for (let r = g.r1; r <= g.r2; r++) cells.push(cur.cells.get(K(r, i))); else for (let c = g.c1; c <= g.c2; c++) cells.push(cur.cells.get(K(i, c))); items.push({ i, keys: keys.map((k) => keyVal(i, k)), cells }); }
      const rank = (v) => (v == null || v === "" ? 3 : typeof v === "number" ? 0 : typeof v === "string" ? 1 : 2);
      const cmp1 = (a, b, desc) => { const ra = rank(a), rb = rank(b); if (ra === 3 || rb === 3) return ra - rb; const d = ra - rb || (ra === 0 ? a - b : ra === 1 ? (o.cs ? a.localeCompare(b, "ko", { sensitivity: "case", numeric: true, caseFirst: "lower" }) : a.localeCompare(b, "ko", { sensitivity: "base", numeric: true })) : +a - +b); return desc ? -d : d; };
      items.sort((a, b) => { for (let j = 0; j < keys.length; j++) { const d = cmp1(a.keys[j], b.keys[j], keys[j].desc); if (d) return d; } return a.i - b.i; });
      begin("정렬");
      items.forEach((it, n) => { const to = a1 + n; it.cells.forEach((cell, j) => { let x = cell ? { ...cell } : null; if (x && x.f != null && to !== it.i) { x.f = ltr ? C.moveRefs(x.f, 0, to - it.i) : C.moveRefs(x.f, to - it.i, 0); delete x.fr; } putCell(cur, ltr ? K(g.r1 + j, to) : K(to, g.c1 + j), x); }); });
      end(); render(); Fx.status(`${items.length}${ltr ? "열" : "행"}을 ${keys.length}개 기준으로 정렬했습니다`);
    }

    // ---- 필터 조건(숫자 · 텍스트 · 상위 10 · 평균) ----
    const FOPS = [["equal", "="], ["notEqual", "<>"], ["greaterThan", ">"], ["greaterThanOrEqual", ">="], ["lessThan", "<"], ["lessThanOrEqual", "<="], ["begins", "시작 문자"], ["ends", "끝 문자"], ["contains", "포함"], ["notContains", "포함하지 않음"]];
    function critMatch(sh, crit, r, c, ctx) {
      if (crit instanceof Set) return crit.has(textAt(sh, r, c));
      const v = calc.value(sh, r, c), t = textAt(sh, r, c);
      if (crit.kind === "custom") {
        const one = (x) => {
          const q = String(x.val ?? ""), n = Number(q), num = q !== "" && !isNaN(n) && typeof v === "number", low = t.toLowerCase(), ql = q.toLowerCase();
          const wild = (s) => new RegExp("^" + s.replace(/[.+^${}()|[\]\\]/g, "\\$&").replace(/\*/g, ".*").replace(/\?/g, ".") + "$", "i");
          switch (x.op) {
            case "equal": return num ? v === n : /[*?]/.test(q) ? wild(q).test(t) : low === ql;
            case "notEqual": return num ? v !== n : /[*?]/.test(q) ? !wild(q).test(t) : low !== ql;
            case "greaterThan": return num ? v > n : typeof v !== "number" && low > ql;
            case "greaterThanOrEqual": return num ? v >= n : typeof v !== "number" && low >= ql;
            case "lessThan": return num ? v < n : typeof v !== "number" && low < ql;
            case "lessThanOrEqual": return num ? v <= n : typeof v !== "number" && low <= ql;
            case "begins": return low.startsWith(ql);
            case "ends": return low.endsWith(ql);
            case "contains": return low.includes(ql);
            case "notContains": return !low.includes(ql);
          }
          return true;
        };
        const res = crit.list.map(one);
        return crit.and ? res.every(Boolean) : res.some(Boolean);
      }
      if (crit.kind === "date") return dateMatch(crit.op, v);
      if (crit.kind === "color") { const x = cellColors(sh, r, c, ctx && ctx.deco); return (crit.cell ? x.fill : x.font) === critColor(crit); }
      if (typeof v !== "number") return false;
      if (crit.kind === "top") { const th = ctx && ctx.th; return crit.bottom ? v <= th : v >= th; }
      if (crit.kind === "avg") return crit.above ? v > ctx.avg : v < ctx.avg;
      return true;
    }
    function critCtx(sh, f, c, crit) {
      if (crit instanceof Set || crit.kind === "custom" || crit.kind === "date") return null;
      if (crit.kind === "color") { return { deco: sh.cf && sh.cf.length ? buildDeco(sh, f.r + 1, Math.min(fEnd(sh, f), f.r + 100000), c, c) : null }; }
      const fe = fEnd(sh, f), nums = []; for (let r = f.r + 1; r <= fe; r++) { const v = calc.value(sh, r, c); if (typeof v === "number") nums.push(v); }
      nums.sort((a, b) => a - b);
      const avg = nums.reduce((a, b) => a + b, 0) / Math.max(1, nums.length);
      let th = 0; if (crit.kind === "top") { const n = Math.max(1, crit.percent ? Math.ceil(nums.length * crit.n / 100) : crit.n); th = crit.bottom ? nums[Math.min(nums.length - 1, n - 1)] : nums[Math.max(0, nums.length - n)]; }
      return { avg, th };
    }
    function customFilter(c, kind = "custom") {
      const f = cur.filter; if (!f) return;
      const old = f.crit.get(c), oc = old && !(old instanceof Set) ? old : null;
      const box = col();
      let read;
      if (kind === "custom") {
        const l = (oc && oc.kind === "custom" && oc.list) || [];
        const o1 = selBox(FOPS, (l[0] && l[0].op) || "equal"), v1 = inp((l[0] && l[0].val) || ""), o2 = selBox([["", "(없음)"], ...FOPS], (l[1] && l[1].op) || ""), v2 = inp((l[1] && l[1].val) || "");
        const andS = selBox([["and", "그리고"], ["or", "또는"]], oc && oc.and === false ? "or" : "and");
        box.append(el("div", "xs-hint", `찾을 조건: ${textAt(cur, f.r, c) || "열 " + colName(c)} — ? 는 한 글자, * 는 여러 글자`), el("div", "xs-chks"), o1, v1, andS, o2, v2);
        for (const x of [o1, v1, andS, o2, v2]) x.classList.add("xs-cfw");
        read = () => { const list = [{ op: o1.value, val: v1.value }]; if (o2.value) list.push({ op: o2.value, val: v2.value }); return { kind: "custom", and: andS.value === "and", list }; };
      } else if (kind === "top") {
        const tb = selBox([["top", "상위"], ["bottom", "하위"]], oc && oc.bottom ? "bottom" : "top"), n = inp((oc && oc.n) || 10), pc = selBox([["items", "항목"], ["percent", "%"]], oc && oc.percent ? "percent" : "items"); n.type = "number"; n.min = 1;
        box.append(el("div", "xs-chks"), tb, n, pc); read = () => ({ kind: "top", bottom: tb.value === "bottom", n: Math.max(1, +n.value || 10), percent: pc.value === "percent" });
      }
      dialog(kind === "top" ? "상위 10 자동 필터" : "사용자 지정 자동 필터", box, { onOk: () => setCrit(c, read()) });
    }
    function setCrit(c, crit) {
      const f = cur.filter; begin("필터"); snap(cur, "filter rowMeta");
      cur.filter = { ...f, crit: new Map(f.crit) }; if (crit) cur.filter.crit.set(c, crit); else cur.filter.crit.delete(c);
      applyFilter(); end({ metaOnly: true }); layout(); focusGrid();
    }

    // ---- 스파크라인 ----
    // sh.sparks: [{ type: line|column|stacked, color, neg, markers, high, low, first, last, negOn, items: [{ src, at:{r,c} }] }]
    function sparkVals(sp) {
      const t = C.parseRef(sp.src); if (!t) return [];
      const sh = t.sheet ? calc.sheet(t.sheet) : cur; if (!sh) return [];
      const o = []; for (let r = t.r1; r <= Math.min(t.r2, t.r1 + 1000); r++) for (let c = t.c1; c <= Math.min(t.c2, t.c1 + 1000); c++) { const v = calc.value(sh, r, c); o.push(typeof v === "number" ? v : null); }
      return o;
    }
    function sparkSvg(g, it, w, h) {
      const vals = sparkVals(it), nums = vals.filter((v) => v != null); if (!nums.length) return "";
      const col = (x, fb) => (x ? "#" + String(x).slice(-6) : fb);
      const lo = Math.min(...nums, g.type === "line" ? Infinity : 0), hi = Math.max(...nums, g.type === "line" ? -Infinity : 0), span = hi - lo || 1, n = vals.length, pad = 2;
      const X0 = (i) => pad + (n === 1 ? (w - 2 * pad) / 2 : i * (w - 2 * pad) / (n - 1)), Y0 = (v) => pad + (h - 2 * pad) * (1 - (v - lo) / span);
      const ci = nums.length ? { hi: vals.indexOf(Math.max(...nums)), lo: vals.indexOf(Math.min(...nums)), first: vals.findIndex((v) => v != null), last: vals.length - 1 - [...vals].reverse().findIndex((v) => v != null) } : {};
      const special = (i, v) => (g.high && i === ci.hi ? col(g.colHigh, "#d00000") : g.low && i === ci.lo ? col(g.colLow, "#d00000") : g.first && i === ci.first ? col(g.colFirst, "#d00000") : g.last && i === ci.last ? col(g.colLast, "#d00000") : g.negOn && v < 0 ? col(g.colNeg, "#d00000") : null);
      let s = "";
      if (g.type === "line") {
        let d = ""; vals.forEach((v, i) => { if (v == null) return; d += (d ? "L" : "M") + X0(i).toFixed(1) + "," + Y0(v).toFixed(1); });
        s += `<path d="${d}" fill="none" stroke="${col(g.color, "#376092")}" stroke-width="1.2"/>`;
        vals.forEach((v, i) => { if (v == null) return; const sc = special(i, v) || (g.markers ? col(g.colMarkers, "#d00000") : null); if (sc) s += `<circle cx="${X0(i).toFixed(1)}" cy="${Y0(v).toFixed(1)}" r="1.8" fill="${sc}"/>`; });
      } else {
        const bw = Math.max(1, (w - 2 * pad) / n - 1), z = g.type === "stacked" ? h / 2 : Y0(Math.max(lo, Math.min(hi, 0)));
        vals.forEach((v, i) => {
          if (v == null || v === 0) return;
          const x = pad + i * (w - 2 * pad) / n, c0 = special(i, v) || (v < 0 && (g.negOn || g.type === "stacked") ? col(g.colNeg, "#d00000") : col(g.color, "#376092"));
          if (g.type === "stacked") s += `<rect x="${x.toFixed(1)}" y="${v > 0 ? pad : z}" width="${bw.toFixed(1)}" height="${(h / 2 - pad).toFixed(1)}" fill="${c0}"/>`;
          else { const y = Y0(v); s += `<rect x="${x.toFixed(1)}" y="${Math.min(y, z).toFixed(1)}" width="${bw.toFixed(1)}" height="${Math.max(1, Math.abs(z - y)).toFixed(1)}" fill="${c0}"/>`; }
        });
      }
      return `<svg width="${w}" height="${h}" style="display:block">${s}</svg>`;
    }
    function sparkHtml(sh, r0, r1, c0, c1) {
      let h = "";
      for (const g of sh.sparks || []) for (const it of g.items) {
        const { r, c } = it.at; if (r < r0 || r > r1 || c < c0 || c > c1) continue;
        const w = X[c + 1] - X[c], hh = Y[r + 1] - Y[r]; if (!w || !hh) continue;
        h += `<div class="xs-spark" style="left:${X[c]}px;top:${Y[r]}px;width:${w - 1}px;height:${hh - 1}px">${sparkSvg(g, it, w - 1, hh - 1)}</div>`;
      }
      return h;
    }
    function sparkDialog() {
      if (!rich) return;
      const g0 = workRange();
      const type = selBox([["line", "꺾은선형"], ["column", "열"], ["stacked", "승패"]], "line");
      const src = inp(rangeName(g0), "데이터 범위 (예: A2:E2)"), at = inp(g0.c2 + 1 < MAXC ? rangeName({ r1: g0.r1, c1: g0.c2 + 1, r2: g0.r2, c2: g0.c2 + 1 }) : "", "위치 범위 (예: F2:F5)");
      const color = el("input"); color.type = "color"; color.value = "#376092";
      const hl = el("div", "xs-chks"), ops = {}; for (const [k, l] of [["high", "높은 점"], ["low", "낮은 점"], ["negOn", "음수 점"], ["first", "첫 점"], ["last", "마지막 점"], ["markers", "표식"]]) { ops[k] = chkBox(l, false); hl.append(ops[k]); }
      dialog("스파크라인 만들기", col(frow("종류", type), frow("데이터 범위", src), frow("위치 범위", at), frow("색", color), el("b", null, "표시"), hl), { onOk: () => {
        const s = C.parseRef(src.value.trim().replace(/^=/, "")), a = C.parseRef(at.value.trim().replace(/^=/, ""));
        if (!s || !a) { setTimeout(() => msgBox("데이터 범위나 위치 범위를 읽지 못했습니다."), 0); return false; }
        const cells = []; for (let r = a.r1; r <= Math.min(a.r2, a.r1 + 5000); r++) for (let c = a.c1; c <= Math.min(a.c2, a.c1 + 200); c++) cells.push({ r, c });
        const sheetQ = s.sheet ? C.quoteSheet(s.sheet) + "!" : C.quoteSheet(cur.name) + "!";
        let items;
        if (cells.length === 1) items = [{ src: sheetQ + rangeName(s), at: cells[0] }];
        else if (a.c1 === a.c2 && s.r2 - s.r1 + 1 === cells.length) items = cells.map((x, i) => ({ src: sheetQ + rangeName({ r1: s.r1 + i, r2: s.r1 + i, c1: s.c1, c2: s.c2 }), at: x }));
        else if (a.r1 === a.r2 && s.c2 - s.c1 + 1 === cells.length) items = cells.map((x, i) => ({ src: sheetQ + rangeName({ r1: s.r1, r2: s.r2, c1: s.c1 + i, c2: s.c1 + i }), at: x }));
        else { setTimeout(() => msgBox("위치 범위의 칸 수와 데이터 범위의 행(또는 열) 수가 맞지 않습니다."), 0); return false; }
        const grp = { type: type.value, color: argbOf(color.value), items }; for (const k in ops) if (ops[k].i.checked) grp[k] = true;
        begin("스파크라인"); snap(cur, "sparks"); cur.sparks = [...(cur.sparks || []).map((x) => ({ ...x, items: x.items.filter((it) => !items.some((n) => n.at.r === it.at.r && n.at.c === it.at.c)) })).filter((x) => x.items.length), grp]; end({ metaOnly: true }); render();
      } });
    }
    function clearSparks() {
      const gs = selRanges(), inG = (it) => gs.some((g) => it.at.r >= g.r1 && it.at.r <= g.r2 && it.at.c >= g.c1 && it.at.c <= g.c2);
      if (!(cur.sparks || []).some((x) => x.items.some(inG))) { Fx.status("고른 칸에 스파크라인이 없습니다"); return; }
      begin("스파크라인 지우기"); snap(cur, "sparks"); cur.sparks = cur.sparks.map((x) => ({ ...x, items: x.items.filter((it) => !inG(it)) })).filter((x) => x.items.length); end({ metaOnly: true }); render();
    }

    // ---- 시트 XML 에 직접 읽고 쓰는 것: 스파크라인 · 시나리오 · 필터 조건 ----
    let dxfAdd = null;
    const sheetXmlNeeded = (sh) => !!((sh.freeze && sh.freeze.split) || (sh.sparks && sh.sparks.length) || (sh.scen && sh.scen.list.length) || (sh.filter && sh.filter.crit && sh.filter.crit.size));
    const xA = (s) => xmlEsc(s);
    function readSheetXml(sh, xml) {
      // 큰 시트(10만 행)에서 전체를 DOM 으로 읽지 않게: 필요한 조각만 잘라 읽는다
      const head = xml.slice(0, Math.max(0, xml.indexOf("<sheetData")) || 4000), sv = /<(?:\w+:)?sheetView\b[^>]*>/.exec(head);
      if (sh.freeze && sh.freeze.split && sh.split && sv) { const m = /\btopLeftCell="([A-Z]+\d+)"/.exec(sv[0]), t = m && C.parseRef(m[1]); if (t) { sh.split.tr = t.r1; sh.split.lc = t.c1; } }
      const tail = xml.slice(Math.max(0, xml.lastIndexOf("</sheetData>")));
      const pick = (re) => { const m = re.exec(tail); return m ? m[0] : ""; };
      const parts = [pick(/<(?:\w+:)?scenarios\b[\s\S]*?<\/(?:\w+:)?scenarios>/), pick(/<(?:\w+:)?autoFilter\b[^>]*?(?:\/>|>[\s\S]*?<\/(?:\w+:)?autoFilter>)/), pick(/<(?:\w+:)?extLst>[\s\S]*<\/(?:\w+:)?extLst>/)].filter(Boolean);
      sh.sparks = [];
      if (!parts.length) return;
      const nsDecl = (/<(?:\w+:)?worksheet\b([^>]*)>/.exec(xml) || ["", ""])[1].match(/xmlns(?::\w+)?="[^"]*"/g) || [];
      const D = new DOMParser().parseFromString(`<root ${nsDecl.join(" ")}>${parts.join("")}</root>`, "application/xml");
      if (D.getElementsByTagName("parsererror").length) return;
      const at = (n, a) => n.getAttribute(a);
      // 스파크라인
      const sparks = [];
      for (const gEl of D.getElementsByTagNameNS("*", "sparklineGroup")) {
        const g = { type: at(gEl, "type") || "line", items: [] };
        for (const [a, k] of [["markers", "markers"], ["high", "high"], ["low", "low"], ["first", "first"], ["last", "last"], ["negative", "negOn"]]) if (at(gEl, a) === "1") g[k] = true;
        const cl = (tag) => { const n = gEl.getElementsByTagNameNS("*", tag)[0]; return n ? (at(n, "rgb") || null) : null; };
        g.color = cl("colorSeries"); g.colNeg = cl("colorNegative"); g.colMarkers = cl("colorMarkers"); g.colHigh = cl("colorHigh"); g.colLow = cl("colorLow"); g.colFirst = cl("colorFirst"); g.colLast = cl("colorLast");
        for (const sp of gEl.getElementsByTagNameNS("*", "sparkline")) {
          const fN = sp.getElementsByTagNameNS("*", "f")[0], qN = sp.getElementsByTagNameNS("*", "sqref")[0];
          const t = qN && C.parseRef(qN.textContent.trim()); if (!t || !fN) continue;
          g.items.push({ src: fN.textContent.trim(), at: { r: t.r1, c: t.c1 } });
        }
        if (g.items.length) sparks.push(g);
      }
      sh.sparks = sparks;
      // 시나리오
      const sc = D.getElementsByTagNameNS("*", "scenarios")[0];
      if (sc) sh.scen = { current: +(at(sc, "current") || 0), list: [...sc.getElementsByTagNameNS("*", "scenario")].map((n) => ({ name: at(n, "name") || "", comment: at(n, "comment") || "", user: at(n, "user") || "", locked: at(n, "locked") === "1", hidden: at(n, "hidden") === "1", cells: [...n.getElementsByTagNameNS("*", "inputCells")].map((x) => { const t = C.parseRef(at(x, "r") || ""); const v = at(x, "val"); return t ? { r: t.r1, c: t.c1, v: v != null && v !== "" && !isNaN(+v) ? +v : v } : null; }).filter(Boolean) })) };
      // 필터 조건
      const af = [...D.documentElement.childNodes].find((n) => n.localName === "autoFilter");
      if (af && sh.filter) {
        for (const fc of af.getElementsByTagNameNS("*", "filterColumn")) {
          const c = sh.filter.c1 + +(at(fc, "colId") || 0), kid = [...fc.childNodes].find((n) => n.nodeType === 1); if (!kid) continue;
          if (kid.localName === "filters") { const s2 = new Set([...kid.getElementsByTagNameNS("*", "filter")].map((n) => at(n, "val"))); if (at(kid, "blank") === "1") s2.add(""); sh.filter.crit.set(c, s2); }
          else if (kid.localName === "customFilters") { const OPM = (op, v) => { op = op || "equal"; if (op === "equal" && /^\*.*\*$/.test(v)) return ["contains", v.slice(1, -1)]; if (op === "notEqual" && /^\*.*\*$/.test(v)) return ["notContains", v.slice(1, -1)]; if (op === "equal" && /\*$/.test(v) && !/^\*/.test(v)) return ["begins", v.slice(0, -1)]; if (op === "equal" && /^\*/.test(v)) return ["ends", v.slice(1)]; return [op, v]; }; sh.filter.crit.set(c, { kind: "custom", and: at(kid, "and") === "1", list: [...kid.getElementsByTagNameNS("*", "customFilter")].map((n) => { const [op, val] = OPM(at(n, "operator"), at(n, "val") || ""); return { op, val }; }) }); }
          else if (kid.localName === "top10") sh.filter.crit.set(c, { kind: "top", bottom: at(kid, "top") === "0", percent: at(kid, "percent") === "1", n: +(at(kid, "val") || 10) });
          else if (kid.localName === "dynamicFilter" && /Average/.test(at(kid, "type") || "")) sh.filter.crit.set(c, { kind: "avg", above: at(kid, "type") === "aboveAverage" });
          else if (kid.localName === "dynamicFilter") sh.filter.crit.set(c, { kind: "date", op: at(kid, "type") });
          else if (kid.localName === "colorFilter") { const d = dxfRead[+(at(kid, "dxfId") || 0)] || {}, cell = at(kid, "cellColor") !== "0"; sh.filter.crit.set(c, { kind: "color", cell, raw: (cell ? d.fill : d.font) || null }); }
        }
      }
    }
    function patchSheetXml(sh, sx, before) {
      // 문서 안 링크(#시트!칸 · #이름): 바깥 관계(r:id) 대신 location 으로(Excel 방식)
      sx = sx.replace(/<hyperlink\b[^>]*?\bref="([^"]+)"[^>]*>/g, (m, ref) => {
        const t = C.parseRef(ref.split(":")[0]), c = t && sh.cells.get(K(t.r1, t.c1));
        if (!c || !c.link || c.link[0] !== "#") return m;
        const tip = /\btooltip="[^"]*"/.exec(m);
        return `<hyperlink ref="${ref}" location="${xmlEsc(c.link.slice(1))}"${tip ? " " + tip[0] : ""}${m.endsWith("/>") ? "/>" : ">"}`;
      });
      if (sh.freeze && sh.freeze.split && sh.split) sx = sx.replace(/<sheetView\b([^>]*?)(\/?)>/, (m, a, sl) => `<sheetView${a.replace(/\s+topLeftCell="[^"]*"/, "")} topLeftCell="${addr(sh.split.tr, sh.split.lc)}"${sl}>`);
      // 필터 조건 → <autoFilter> 안 filterColumn
      if (sh.filter && sh.filter.crit && sh.filter.crit.size) {
        let fcs = "";
        for (const [c, crit] of [...sh.filter.crit].sort((a, b) => a[0] - b[0])) {
          const id = c - sh.filter.c1; if (id < 0) continue;
          if (crit instanceof Set) { const vals = [...crit]; fcs += `<filterColumn colId="${id}"><filters${vals.includes("") ? ' blank="1"' : ""}>${vals.filter((v) => v !== "").map((v) => `<filter val="${xA(v)}"/>`).join("")}</filters></filterColumn>`; }
          else if (crit.kind === "custom") { const W = (o) => ({ begins: ["equal", o.val + "*"], ends: ["equal", "*" + o.val], contains: ["equal", "*" + o.val + "*"], notContains: ["notEqual", "*" + o.val + "*"] })[o.op] || [o.op, o.val]; fcs += `<filterColumn colId="${id}"><customFilters${crit.and && crit.list.length > 1 ? ' and="1"' : ""}>${crit.list.map((o) => { const [op, v] = W(o); return `<customFilter${op !== "equal" ? ` operator="${op}"` : ""} val="${xA(v)}"/>`; }).join("")}</customFilters></filterColumn>`; }
          else if (crit.kind === "top") fcs += `<filterColumn colId="${id}"><top10${crit.bottom ? ' top="0"' : ""}${crit.percent ? ' percent="1"' : ""} val="${crit.n}"/></filterColumn>`;
          else if (crit.kind === "avg") fcs += `<filterColumn colId="${id}"><dynamicFilter type="${crit.above ? "aboveAverage" : "belowAverage"}"/></filterColumn>`;
          else if (crit.kind === "date") { const sp = dateSpan(crit.op); fcs += `<filterColumn colId="${id}"><dynamicFilter type="${crit.op}"${sp ? ` val="${sp[0]}" maxVal="${sp[1]}"` : ""}/></filterColumn>`; }
          else if (crit.kind === "color" && dxfAdd) { const cc = critColor(crit), hex = cc ? "FF" + cc.slice(1).toUpperCase() : null; const id2 = dxfAdd(crit.cell ? `<dxf><fill><patternFill patternType="solid">${hex ? `<fgColor rgb="${hex}"/><bgColor rgb="${hex}"/>` : ""}</patternFill></fill></dxf>` : `<dxf><font>${hex ? `<color rgb="${hex}"/>` : ""}</font></dxf>`); fcs += `<filterColumn colId="${id}"><colorFilter dxfId="${id2}"${crit.cell ? "" : ' cellColor="0"'}/></filterColumn>`; }
        }
        if (fcs) sx = sx.replace(/<autoFilter\b([^>]*?)\/>/, `<autoFilter$1>${fcs}</autoFilter>`).replace(/<autoFilter\b([^>]*?[^/])>(?:(?!<\/autoFilter>)[\s\S])*<\/autoFilter>/, (m, a) => `<autoFilter${a}>${fcs}</autoFilter>`);
      }
      // 시나리오 → sheetProtection/protectedRanges 뒤
      if (sh.scen && sh.scen.list.length) {
        const x = `<scenarios current="${sh.scen.current || 0}" show="${sh.scen.current || 0}">${sh.scen.list.map((s) => `<scenario name="${xA(s.name)}"${s.locked ? ' locked="1"' : ""}${s.hidden ? ' hidden="1"' : ""} count="${s.cells.length}"${s.user ? ` user="${xA(s.user)}"` : ""}${s.comment ? ` comment="${xA(s.comment)}"` : ""}>${s.cells.map((c) => `<inputCells r="${addr(c.r, c.c)}" val="${xA(c.v == null ? "" : c.v)}"/>`).join("")}</scenario>`).join("")}</scenarios>`;
        sx = sx.replace(/<scenarios\b[\s\S]*?<\/scenarios>/, "");
        sx = before(sx, "autoFilter|sortState|dataConsolidate|customSheetViews|mergeCells|phoneticPr|conditionalFormatting|dataValidations|hyperlinks|printOptions|pageMargins|pageSetup|headerFooter|rowBreaks|colBreaks|customProperties|cellWatches|ignoredErrors|smartTags|drawing|legacyDrawing|legacyDrawingHF|picture|oleObjects|controls|webPublishItems|tableParts|extLst", x);
      }
      // 스파크라인 → extLst
      if (sh.sparks && sh.sparks.length) {
        const C2 = (tag, v, fb) => `<x14:${tag} rgb="${v || fb}"/>`;
        const groups = sh.sparks.map((g) => `<x14:sparklineGroup${g.type !== "line" ? ` type="${g.type}"` : ""} displayEmptyCellsAs="gap"${g.markers ? ' markers="1"' : ""}${g.high ? ' high="1"' : ""}${g.low ? ' low="1"' : ""}${g.first ? ' first="1"' : ""}${g.last ? ' last="1"' : ""}${g.negOn ? ' negative="1"' : ""}>${C2("colorSeries", g.color, "FF376092")}${C2("colorNegative", g.colNeg, "FFD00000")}${C2("colorAxis", null, "FF000000")}${C2("colorMarkers", g.colMarkers, "FFD00000")}${C2("colorFirst", g.colFirst, "FFD00000")}${C2("colorLast", g.colLast, "FFD00000")}${C2("colorHigh", g.colHigh, "FFD00000")}${C2("colorLow", g.colLow, "FFD00000")}<x14:sparklines>${g.items.map((it) => `<x14:sparkline><xm:f>${xA(it.src.replace(/\$/g, ""))}</xm:f><xm:sqref>${addr(it.at.r, it.at.c)}</xm:sqref></x14:sparkline>`).join("")}</x14:sparklines></x14:sparklineGroup>`).join("");
        const ext = `<ext uri="{05C60535-1F16-4fd2-B633-F4F36F0B64E0}" xmlns:x14="http://schemas.microsoft.com/office/spreadsheetml/2009/9/main"><x14:sparklineGroups xmlns:xm="http://schemas.microsoft.com/office/excel/2006/main">${groups}</x14:sparklineGroups></ext>`;
        sx = sx.replace(/<ext\b[^>]*\{05C60535-1F16-4fd2-B633-F4F36F0B64E0\}[\s\S]*?<\/ext>/i, "");
        if (/<extLst>/.test(sx)) sx = sx.replace("</extLst>", ext + "</extLst>");
        else sx = sx.replace("</worksheet>", "<extLst>" + ext + "</extLst></worksheet>");
      }
      return sx;
    }

    // ---- 함수 마법사(함수 삽입, Shift+F3) — 자료는 sheet-fnhelp.js(지원하는 함수 전부의 한국어 인수·설명) ----
    const FNH = () => window.FxSheetFnHelp || { CAT: {}, ALL: {} };
    const RECENT = [];
    function fnWizard(prefill) {
      if (book.kind === "csv" && false) return;
      const H = FNH(), all = Object.keys(H.ALL).sort();
      const cat = selBox([["*", "모두"], ["recent", "최근에 사용한 함수"], ...Object.keys(H.CAT).map((k) => [k, k])], RECENT.length ? "recent" : "*");
      const q = inp("", "함수 검색 (예: 합계, VLOOKUP)"), list = el("select", "fx-select xs-fnlist"); list.size = 9;
      const desc = el("div", "xs-hint xs-fndesc"), argsBox = el("div", "fx-dlg-col xs-fnargs"), res = el("div", "xs-fprev");
      let args = [];
      const fill = () => {
        const k = q.value.trim().toUpperCase(), kk = q.value.trim(), L = (cat.value === "recent" ? RECENT : cat.value === "*" ? all : H.CAT[cat.value]).filter((n) => !k || n.includes(k) || ((H.ALL[n] || {}).desc || "").includes(kk) || (FN_HELP[n] || "").includes(kk));
        // 이름이 검색어로 시작하는 것을 먼저
        if (k) L.sort((a, b) => (b.startsWith(k) - a.startsWith(k)) || (a === k ? -1 : b === k ? 1 : a.localeCompare(b)));
        list.innerHTML = ""; for (const n of L) { const o = el("option", null, n + (FN_HELP[n] ? " — " + FN_HELP[n] : "")); o.value = n; list.append(o); }
        if (list.options.length) { list.selectedIndex = 0; pick(); }
      };
      const preview = () => {
        const f = build(); if (!f) { res.textContent = ""; return; }
        const v = calc.evalAt(cur, f, sel.ar, sel.ac);
        res.textContent = "수식 결과 = " + (isErr(v) ? v.error || "#ERROR!" : Array.isArray(v) ? "(배열)" : v == null ? "" : typeof v === "number" ? fmtNum(v, "General") : String(v));
      };
      const build = () => { const n = list.value; if (!n) return ""; let a = args.map((x) => x.value.trim()); while (a.length && a[a.length - 1] === "") a.pop(); return `${n}(${a.join(",")})`; };
      const pick = () => {
        const n = list.value; argsBox.innerHTML = ""; args = [];
        const h = FNH().ALL[n] || { args: [], desc: "" }, names = h.args.filter((l) => l !== "…"), vari = h.args.includes("…");
        desc.textContent = `${n}(${h.args.join(", ")})\n${h.desc}`;
        // 반복 인수(숫자1, [숫자2], …): 마지막 칸을 채우면 다음 번호 칸이 생긴다
        const nextLabel = () => { const last = names[names.length - 1] || "인수1", m = /^\[?(.*?)(\d+)\]?$/.exec(last); if (!m) return "[인수" + (args.length + 1) + "]"; const base = m[1], n0 = +m[2], i = args.length - names.length + 1; return `[${base}${n0 + i}]`; };
        const add = (label) => { const opt = /^\[.*\]$/.test(label), nm = label.replace(/^\[|\]$/g, "").replace(/_/g, " "); const x = inp("", opt ? nm + " (선택)" : nm); x.addEventListener("input", () => { preview(); if (vari && x === args[args.length - 1] && x.value && args.length < 255) add(nextLabel()); }); args.push(x); const r = frow(nm + (opt ? " (선택)" : ""), x); if (!opt) r.classList.add("xs-req"); argsBox.append(r); };
        for (const l of names) add(l);
        if (!names.length) argsBox.append(el("div", "xs-hint", "이 함수는 인수가 없습니다."));
        if (prefill && prefill.fn === n) prefill.args.forEach((v, i) => { if (args[i]) args[i].value = v; });
        preview();
      };
      cat.onchange = fill; q.oninput = fill; list.onchange = pick; list.ondblclick = () => d.okb.click();
      const d = dialog("함수 마법사", col(frow("검색", q), frow("범주", cat), list, desc, el("b", null, "함수 인수"), argsBox, res), { cls: "xs-fnwiz", onOk: () => {
        const f = build(); if (!f) return false;
        const n = list.value; RECENT.splice(0, RECENT.length, n, ...RECENT.filter((x) => x !== n).slice(0, 9));
        if (guard({ r1: sel.ar, c1: sel.ac, r2: sel.ar, c2: sel.ac })) return;
        const k = K(sel.ar, sel.ac); begin("함수 삽입"); putCell(cur, k, parseInput("=" + f, cur.cells.get(k))); end(); renderSel();
      } });
      if (prefill && prefill.fn) { q.value = prefill.fn; cat.value = "*"; }
      fill();
      if (prefill && prefill.fn) { list.value = prefill.fn; pick(); }
    }

    // ---- 오류 검사(Excel 의 규칙 전부: 파일 ▸ 옵션 ▸ 수식 ▸ 오류 검사 규칙) ----
    const ERR_RULES = [
      ["err", "오류를 일으키는 수식이 있는 셀", true],
      ["calcCol", "표에서 일관성 없는 계산된 열 수식", true],
      ["year2", "두 자리로 표시된 연도가 있는 셀", true],
      ["numtxt", "텍스트 형식이거나 앞에 아포스트로피가 있는 숫자", true],
      ["inconsistent", "영역의 다른 수식과 일치하지 않는 수식", true],
      ["omit", "영역의 셀을 생략하는 수식", true],
      ["unlocked", "수식이 있는 잠금 해제된 셀", true],
      ["emptyRef", "빈 셀을 참조하는 수식", false],
      ["tableInvalid", "표에 입력된 데이터가 잘못됨(유효성 검사)", true],
      ["misleadFmt", "잘못된 숫자 형식(참조한 칸과 다른 날짜·백분율 형식)", true],
    ];
    const errRules = Object.fromEntries(ERR_RULES.map(([k, , on]) => [k, on]));
    let errOff = false;
    const NUMTXT = /^\s*[-+]?(\d{1,3}(,\d{3})+|\d+)(\.\d+)?\s*$/;
    const YEAR2 = /^\s*(\d{1,2}[/.-]\d{1,2}[/.-]\d{2}|\d{2}[/.-]\d{1,2}[/.-]\d{1,2})\s*$/;
    // 수식을 dr·dc 만큼 옮긴 글자(자주 부르므로 기억)
    const mvCache = new Map();
    const moved = (f, dr, dc) => { const k = dr + "," + dc + "|" + f; let v = mvCache.get(k); if (v === undefined) { try { v = C.moveRefs(f, dr, dc); } catch (e) { v = null; } if (mvCache.size > 20000) mvCache.clear(); mvCache.set(k, v); } return v; };
    const fAt = (sh, r, c) => { if (r < 0 || c < 0) return null; const x = sh.cells.get(K(r, c)); return x && x.f != null ? x.f : null; };
    const AGG = /^\s*(SUM|AVERAGE|COUNT|COUNTA|MAX|MIN|PRODUCT|MEDIAN|STDEV|VAR)\s*\(\s*([A-Z]{1,3}\$?\d+:\$?[A-Z]{1,3}\$?\d+|\$?[A-Z]{1,3}\$?\d+:\$?[A-Z]{1,3}\$?\d+)\s*\)\s*$/i;
    function inTable(sh, r, c) { for (const t of sh.tables || []) if (r > t.g.r1 && r <= t.g.r2 && c >= t.g.c1 && c <= t.g.c2) return t; return null; }
    // 칸 하나에 걸리는 첫 규칙 → { kind, msg, fix? }
    function errKind(sh, r, c, cell) {
      if (!cell || errOff || (sh.ignoreErr && sh.ignoreErr.has(K(r, c)))) return null;
      const R = errRules;
      if (cell.f != null) {
        const f = cell.f;
        if (R.err) { const v = calc.value(sh, r, c); if (isErr(v) && v.error !== "#N/A") return { kind: "err", msg: `수식에서 오류 값(${v.error})이 발생합니다.` }; }
        // 표 계산된 열: 같은 열 다른 행 수식과 상대 모양이 다름
        if (R.calcCol) { const t = inTable(sh, r, c); if (t) { const up = r - 1 > t.g.r1 ? fAt(sh, r - 1, c) : null, dn = r + 1 <= t.g.r2 ? fAt(sh, r + 1, c) : null; const ref = up != null ? moved(up, 1, 0) : dn != null ? moved(dn, -1, 0) : null; if (ref != null && ref !== f && (up == null || dn == null || moved(up, 2, 0) === dn)) return { kind: "calcCol", msg: "이 셀은 이 열의 수식과 일치하지 않습니다(표의 계산된 열).", fixLabel: "이 수식으로 열 수식 맞추기", fix: () => fixFormulaFrom(r, c, up != null ? [r - 1, c] : [r + 1, c]) }; } }
        // 인접 수식과 다름: 위아래(또는 좌우) 수식끼리는 같은 모양인데 이 칸만 다름
        if (R.inconsistent && !inTable(sh, r, c)) {
          const up = fAt(sh, r - 1, c), dn = fAt(sh, r + 1, c), lf = fAt(sh, r, c - 1), rt = fAt(sh, r, c + 1);
          if (up != null && dn != null && moved(up, 2, 0) === dn && moved(up, 1, 0) !== f) return { kind: "inconsistent", msg: "이 셀의 수식은 이 영역의 수식 패턴과 일치하지 않습니다.", fixLabel: "위에서 수식 복사", fix: () => fixFormulaFrom(r, c, [r - 1, c]) };
          if (lf != null && rt != null && moved(lf, 0, 2) === rt && moved(lf, 0, 1) !== f) return { kind: "inconsistent", msg: "이 셀의 수식은 이 영역의 수식 패턴과 일치하지 않습니다.", fixLabel: "왼쪽에서 수식 복사", fix: () => fixFormulaFrom(r, c, [r, c - 1]) };
          // 끝 칸: 한쪽 두 칸이 같은 모양이고 반대쪽엔 수식이 없는데 이 칸만 다름(Excel 처럼 행·열 끝도 잡는다)
          const one = (a1, a2, dr, dc, lab) => a1 != null && a2 != null && moved(a2, dr, dc) === a1 && moved(a1, dr, dc) !== f ? { kind: "inconsistent", msg: "이 셀의 수식은 이 영역의 수식 패턴과 일치하지 않습니다.", fixLabel: lab, fix: () => fixFormulaFrom(r, c, [r - dr, c - dc]) } : null;
          const e1 = (dn == null && one(up, fAt(sh, r - 2, c), 1, 0, "위에서 수식 복사")) || (up == null && one(dn, fAt(sh, r + 2, c), -1, 0, "아래에서 수식 복사")) || (rt == null && one(lf, fAt(sh, r, c - 2), 0, 1, "왼쪽에서 수식 복사")) || (lf == null && one(rt, fAt(sh, r, c + 2), 0, -1, "오른쪽에서 수식 복사"));
          if (e1) return e1;
        }
        // 영역 밖 참조(셀 생략): =SUM(A1:A5) 인데 범위 바로 다음 칸(수식 칸 쪽)에 숫자
        if (R.omit) {
          const m = AGG.exec(f), t = m && C.parseRef(m[2].replace(/\$/g, ""));
          if (t) {
            const vert = t.c1 === t.c2, horiz = t.r1 === t.r2;
            const cand = vert && c === t.c1 && r > t.r2 + 1 ? [t.r2 + 1, t.c1, { ...t, r2: r - 1 }] : vert && c === t.c1 && r < t.r1 - 1 ? [t.r1 - 1, t.c1, { ...t, r1: r + 1 }] : horiz && r === t.r1 && c > t.c2 + 1 ? [t.r1, t.c2 + 1, { ...t, c2: c - 1 }] : horiz && r === t.r1 && c < t.c1 - 1 ? [t.r1, t.c1 - 1, { ...t, c1: c + 1 }] : null;
            if (cand && typeof calc.value(sh, cand[0], cand[1]) === "number") { const ng = cand[2]; return { kind: "omit", msg: "이 셀의 수식은 인접한 추가 숫자를 참조하지 않습니다.", fixLabel: "셀을 포함하도록 수식 업데이트", fix: () => setF(r, c, f.replace(m[2], rangeName(ng))) }; }
          }
        }
        if (R.unlocked) { const st = styleOf(sh, r, c, cell); if (st && st.protection && st.protection.locked === false) return { kind: "unlocked", msg: "이 셀은 잠기지 않았지만 수식이 있습니다. 시트를 보호해도 고칠 수 있습니다.", fixLabel: "셀 잠금", fix: () => lockAt(r, c) }; }
        if (R.year2) { const m = /"([^"]*)"/g; let x; while ((x = m.exec(f))) if (YEAR2.test(x[1])) return { kind: "year2", msg: "이 수식의 텍스트 날짜에는 두 자리로 표시된 연도가 있습니다.", fixLabel: null }; }
        if (R.emptyRef) { for (const t of C.scanRefs(f)) { if (t.kind !== "cell" || (t.sheet && t.sheet !== sh.name)) continue; const x = sh.cells.get(K(t.r1, t.c1)); if (!x || (x.v == null && x.f == null)) return { kind: "emptyRef", msg: `이 수식은 빈 셀(${addr(t.r1, t.c1)})을 참조합니다.` }; } }
        if (R.misleadFmt && f.length < 40 && /^[A-Z]*\(?\$?[A-Z]+\$?\d+\)?$/i.test(f.trim())) {
          const st = styleOf(sh, r, c, cell), myF = (st && st.numFmt) || "General", refs = C.scanRefs(f).filter((t) => t.kind === "cell" && !t.sheet);
          if (refs.length && myF === "General") { const fm = refs.map((t) => (styleOf(sh, t.r1, t.c1, sh.cells.get(K(t.r1, t.c1))) || {}).numFmt || "General"); const k0 = nfCat(fm[0]); if ((k0 === "date" || k0 === "pct" || k0 === "time") && fm.every((x) => nfCat(x) === k0) && typeof calc.value(sh, r, c) === "number" && /^[A-Z]*\(?\$?[A-Z]+\$?\d+\)?$/i.test(f.trim())) return { kind: "misleadFmt", msg: `이 셀의 숫자 형식이 참조한 칸(${k0 === "date" ? "날짜" : k0 === "time" ? "시간" : "백분율"})과 다릅니다.`, fixLabel: "참조한 칸의 형식 적용", fix: () => fmtAt(r, c, fm[0]) }; }
        }
        return null;
      }
      if (typeof cell.v === "string") {
        if (R.numtxt && NUMTXT.test(cell.v) && !(cell.s && cell.s.numFmt === "@")) return { kind: "numtxt", msg: "이 셀의 숫자는 텍스트 형식이거나 앞에 아포스트로피가 있습니다.", fixLabel: "숫자로 변환", fix: null };
        if (R.year2 && YEAR2.test(cell.v)) { const m = /(\d{2})\s*$/.exec(cell.v) || /^\s*(\d{2})/.exec(cell.v); return { kind: "year2", msg: "이 셀에는 두 자리로 표시된 연도가 있는 텍스트 날짜가 있습니다.", yy: m ? +m[1] : 0, fixLabel: null }; }
      }
      if (R.tableInvalid && inTable(sh, r, c) && sh.dv && sh.dv.length && dvViolation(sh, r, c, cell)) return { kind: "tableInvalid", msg: "이 셀의 값은 이 칸의 데이터 유효성 검사 규칙에 맞지 않습니다." };
      return null;
    }
    const setF = (r, c, f) => { const k = K(r, c), o = cur.cells.get(k) || { v: null }; const n = { ...o, f, v: null }; delete n.fr; putCell(cur, k, n); };
    function fixFormulaFrom(r, c, [sr, sc]) { const f = fAt(cur, sr, sc); if (f == null) return; setF(r, c, moved(f, r - sr, c - sc)); }
    function lockAt(r, c) { const k = K(r, c), o = cur.cells.get(k); if (!o) return; const s = { ...(o.s || {}), protection: { ...((o.s || {}).protection || {}), locked: true } }; putCell(cur, k, { ...o, s }); }
    function fmtAt(r, c, f) { const k = K(r, c), o = cur.cells.get(k); if (!o) return; putCell(cur, k, { ...o, s: { ...(o.s || {}), numFmt: f } }); }
    // 두 자리 연도 텍스트 → 19XX / 20XX 로
    function year2Fix(o, cent) { const t = o.v; const rep = (yy) => String(cent + +yy); let n = t.replace(/(\d{1,2}[/.-]\d{1,2}[/.-])(\d{2})\s*$/, (m, a, y) => a + rep(y)); if (n === t) n = t.replace(/^\s*(\d{2})([/.-])/, (m, y, s2) => rep(y) + s2); return parseInput(n, o); }
    function fixErr(kind, cells, opt) {
      if (guard()) return;
      begin(kind === "ignore" ? "오류 무시" : "오류 고치기");
      if (kind === "ignore") { snap(cur, "ignoreErr"); cur.ignoreErr = new Set(cur.ignoreErr || []); for (const [r, c] of cells) cur.ignoreErr.add(K(r, c)); }
      else for (const [r, c] of cells) {
        const k = K(r, c), o = cur.cells.get(k); if (!o) continue;
        if (kind === "num") { if (typeof o.v === "string" && NUMTXT.test(o.v)) putCell(cur, k, { ...o, v: Number(o.v.replace(/,/g, "")) }); }
        else if (kind === "y19" || kind === "y20") { if (typeof o.v === "string") putCell(cur, k, year2Fix(o, kind === "y19" ? 1900 : 2000)); }
        else { const e = errKind(cur, r, c, o); if (e && e.fix) e.fix(); }
      }
      end({ metaOnly: kind === "ignore" }); render();
    }
    function errCellsIn(gs) { const out = []; for (const g of gs) forCells(g, (r, c, k) => { const e = errKind(cur, r, c, cur.cells.get(k)); if (e) out.push([r, c, e]); }); return out; }
    function errFixItems(e, cells) {
      if (e.kind === "numtxt") return [["숫자로 변환", () => fixErr("num", cells)]];
      if (e.kind === "year2" && e.yy != null && e.fixLabel === null && typeof (cur.cells.get(K(cells[0][0], cells[0][1])) || {}).v === "string") return [[`XX 를 19XX 로 변환`, () => fixErr("y19", cells)], [`XX 를 20XX 로 변환`, () => fixErr("y20", cells)]];
      if (e.fix) return [[e.fixLabel, () => fixErr("fix", cells)]];
      return [["오류 추적", tracePrec]];
    }
    function errMenuItems() {
      const e = errKind(cur, sel.ar, sel.ac, cur.cells.get(K(sel.ar, sel.ac))); if (!e) return [];
      const cells = errCellsIn(selRanges()).filter((x) => x[2].kind === e.kind).map((x) => [x[0], x[1]]);
      return [null, ...errFixItems(e, cells), ["오류 무시", () => fixErr("ignore", cells)], ["오류 검사 옵션…", errorCheck]];
    }
    function errorCheck() {
      const list = () => { const e = calc.ext(cur); return errCellsIn([{ r1: 0, c1: 0, r2: Math.max(0, e.mr), c2: Math.max(0, e.mc) }]); };
      let L = list(), i = Math.max(0, L.findIndex((x) => x[0] > sel.ar || (x[0] === sel.ar && x[1] >= sel.ac)));
      const info = el("div", "xs-msg"), where = el("b"), fixBox = el("div", "xs-chks");
      const B2 = (t, fn) => { const b = el("button", "fx-btn", t); b.type = "button"; b.onclick = fn; return b; };
      const show = () => {
        L = list(); fixBox.innerHTML = "";
        if (!L.length) { where.textContent = ""; info.textContent = "시트에서 오류 검사를 마쳤습니다. 오류가 없습니다."; return; }
        i = (i + L.length) % L.length; const [r, c, e] = L[i]; setSel(r, c, r, c); ensureVisible(r, c);
        where.textContent = `${addr(r, c)} 셀의 오류 (${i + 1} / ${L.length})`; info.textContent = e.msg + (cur.cells.get(K(r, c)).f != null ? "\n=" + cur.cells.get(K(r, c)).f : "");
        for (const [l, fn] of errFixItems(e, [[r, c]])) fixBox.append(B2(l, () => { fn(); show(); }));
      };
      const acts = el("div", "xs-chks");
      acts.append(B2("◀ 이전", () => { i--; show(); }), B2("다음 ▶", () => { i++; show(); }), B2("오류 무시", () => { if (L[i]) { fixErr("ignore", [[L[i][0], L[i][1]]]); show(); } }), B2("무시한 오류 다시 설정", () => { begin("무시한 오류 다시 설정"); snap(cur, "ignoreErr"); cur.ignoreErr = new Set(); end({ metaOnly: true }); render(); show(); }));
      const opts = el("div", "fx-dlg-col xs-errrules");
      const off = chkBox("다른 작업을 하면서 오류 검사(초록 삼각형)", !errOff); off.i.onchange = () => { errOff = !off.i.checked; render(); show(); };
      opts.append(el("b", null, "오류 검사 규칙"), off);
      for (const [k, l] of ERR_RULES) { const x = chkBox(l, errRules[k]); x.i.dataset.rule = k; x.i.onchange = () => { errRules[k] = x.i.checked; mvCache.clear(); render(); show(); }; opts.append(x); }
      dialog("오류 검사", col(where, info, fixBox, acts, opts), { cancel: false, okLabel: "닫기" });
      show();
    }

    // ---- 목표값 찾기 ----
    function goalSeek() {
      if (editing) commitEdit();
      const setC = inp(addr(sel.ar, sel.ac)), to = inp(""), by = inp("");
      dialog("목표값 찾기", col(frow("수식 셀", setC), frow("찾는 값", to), frow("값을 바꿀 셀", by)), { onOk: () => {
        const a = C.parseRef(setC.value.replace(/^=/, "")), b = C.parseRef(by.value.replace(/^=/, "")), target = Number(to.value);
        const sa = a && (a.sheet ? calc.sheet(a.sheet) : cur), sb = b && (b.sheet ? calc.sheet(b.sheet) : cur);
        if (!a || !sa || !(sa.cells.get(K(a.r1, a.c1)) || {}).f) { setTimeout(() => msgBox("수식 셀에는 수식이 있어야 합니다."), 0); return false; }
        if (!b || !sb || (sb.cells.get(K(b.r1, b.c1)) || {}).f != null) { setTimeout(() => msgBox("값을 바꿀 셀에는 상수 값이 있어야 합니다."), 0); return false; }
        if (to.value.trim() === "" || isNaN(target)) { setTimeout(() => msgBox("찾는 값에는 숫자를 넣으세요."), 0); return false; }
        const kb = K(b.r1, b.c1), orig = sb.cells.get(kb);
        const f = (x) => { sb.cells.set(kb, { ...(orig || {}), v: x }); calc.touch(sb, kb, false); calc.flush(); const v = calc.value(sa, a.r1, a.c1); return typeof v === "number" ? v - target : NaN; };
        let x0 = typeof (orig && orig.v) === "number" ? orig.v : 0, x1 = x0 === 0 ? 1 : x0 * 1.1, f0 = f(x0), f1 = f(x1), ok = false, it = 0;
        for (; it < 200 && isFinite(f1); it++) {
          if (Math.abs(f1) < 1e-7 * Math.max(1, Math.abs(target))) { ok = true; break; }
          let x2 = f1 !== f0 ? x1 - f1 * (x1 - x0) / (f1 - f0) : x1 + 1;
          if (!isFinite(x2)) x2 = x1 * 2 + 1;
          x0 = x1; f0 = f1; x1 = x2; f1 = f(x1);
        }
        if (!ok) { // 부호 바뀌는 곳 찾아 이분법
          let lo = -1, hi = 1, flo = f(lo), fhi = f(hi), n = 0; while (flo * fhi > 0 && n++ < 60) { lo *= 2; hi *= 2; flo = f(lo); fhi = f(hi); }
          if (flo * fhi <= 0) { for (let j = 0; j < 200; j++) { const m = (lo + hi) / 2, fm = f(m); if (Math.abs(fm) < 1e-9 * Math.max(1, Math.abs(target))) { x1 = m; ok = true; break; } if (flo * fm <= 0) { hi = m; fhi = fm; } else { lo = m; flo = fm; } x1 = m; } ok = ok || Math.abs(f(x1)) < 1e-6 * Math.max(1, Math.abs(target)); }
        }
        const found = Number(x1.toPrecision(15)), now = calc.value(sa, a.r1, a.c1);
        if (orig) sb.cells.set(kb, orig); else sb.cells.delete(kb); calc.touch(sb, kb, false); calc.flush();
        setTimeout(() => {
          if (!ok) { msgBox(`${addr(a.r1, a.c1)} 셀로 목표값 찾기를 했지만 해를 찾지 못했습니다.`, "목표값 찾기 상태"); return; }
          const d2 = dialog("목표값 찾기 상태", el("div", "xs-msg", `${addr(a.r1, a.c1)} 셀로 목표값 찾기\n답을 찾았습니다.\n목표값: ${target}\n현재값: ${typeof now === "number" ? Number(now.toPrecision(12)) : now}\n${addr(b.r1, b.c1)} = ${found}`), { onOk: () => { begin("목표값 찾기"); putCell(sb, kb, { ...(orig || {}), v: found }); end(); } });
          void d2;
        }, 0);
      } });
    }

    // ---- 시나리오 관리자 ----
    function scenarioManager() {
      if (!rich) return;
      if (editing) commitEdit();
      cur.scen = cur.scen || { current: 0, list: [] };
      const box = el("div", "xs-list"), info = el("div", "xs-hint");
      let pickI = cur.scen.list.length ? 0 : -1;
      const draw = () => {
        box.innerHTML = "";
        if (!cur.scen.list.length) box.append(el("div", "xs-hint", "정의된 시나리오가 없습니다. 「추가」를 누르세요."));
        cur.scen.list.forEach((s, i) => { const r = el("div", "xs-lrow" + (i === pickI ? " on" : "")); r.append(el("span", "xs-lname", s.name), el("span", "xs-lref", s.cells.map((c) => addr(c.r, c.c)).join(","))); r.onclick = () => { pickI = i; draw(); }; r.ondblclick = () => showS(i); box.append(r); });
        const s = cur.scen.list[pickI]; info.textContent = s ? `변경 셀: ${s.cells.map((c) => addr(c.r, c.c) + "=" + c.v).join(", ")}${s.comment ? "\n설명: " + s.comment : ""}` : "";
      };
      const commitScen = (label, fn) => { begin(label); snap(cur, "scen"); cur.scen = { ...cur.scen, list: cur.scen.list.map((s) => ({ ...s, cells: s.cells.map((c) => ({ ...c })) })) }; fn(); end({ metaOnly: true }); draw(); };
      const edit = (i) => {
        const s = i >= 0 ? cur.scen.list[i] : null, gs = selRanges();
        const nm = inp(s ? s.name : "시나리오 " + (cur.scen.list.length + 1)), cells = inp(s ? s.cells.map((c) => addr(c.r, c.c)).join(",") : gs.map(rangeName).join(",")), cm = inp(s ? s.comment : "");
        dialog(s ? "시나리오 편집" : "시나리오 추가", col(frow("이름", nm), frow("변경 셀", cells), frow("설명", cm)), { onOk: () => {
          const list = []; for (const p of cells.value.split(",")) { const t = C.parseRef(p.trim()); if (!t) continue; for (let r = t.r1; r <= Math.min(t.r2, t.r1 + 31); r++) for (let c = t.c1; c <= Math.min(t.c2, t.c1 + 31); c++) list.push({ r, c }); }
          if (!list.length || list.length > 32) { setTimeout(() => msgBox("변경 셀은 1~32개여야 합니다."), 0); return false; }
          // 값 입력 창
          const ins = list.map((x) => { const old = s && s.cells.find((y) => y.r === x.r && y.c === x.c); const v = old ? old.v : calc.plain(cur.cells.get(K(x.r, x.c))); return inp(v == null ? "" : v); });
          setTimeout(() => dialog("시나리오 값", col(...list.map((x, j) => frow(addr(x.r, x.c), ins[j]))), { onOk: () => {
            const ns = { name: nm.value.trim() || "시나리오", comment: cm.value, user: "", locked: true, cells: list.map((x, j) => { const t = ins[j].value.trim(); return { ...x, v: t !== "" && !isNaN(+t) ? +t : t }; }) };
            commitScen(s ? "시나리오 편집" : "시나리오 추가", () => { if (s) cur.scen.list[i] = ns; else { cur.scen.list.push(ns); pickI = cur.scen.list.length - 1; } });
            setTimeout(scenarioManager, 0);
          } }), 0);
        } });
      };
      const showS = (i) => { const s = cur.scen.list[i]; if (!s) return; if (guard()) return; begin("시나리오 표시: " + s.name); for (const c of s.cells) { const k = K(c.r, c.c); putCell(cur, k, { ...(cur.cells.get(k) || {}), v: c.v, f: undefined }); const n = cur.cells.get(k); if (n) { delete n.f; delete n.fr; } } snap(cur, "scen"); cur.scen = { ...cur.scen, current: i }; end(); render(); };
      const summary = () => {
        if (!cur.scen.list.length) return;
        const res = inp("", "결과 셀 (예: B10,C10)");
        setTimeout(() => dialog("시나리오 요약", col(frow("결과 셀", res)), { onOk: () => {
          const src = cur, outs = []; for (const p of res.value.split(",")) { const t = C.parseRef(p.trim()); if (t) outs.push({ r: t.r1, c: t.c1 }); }
          const cellsAll = []; for (const s of src.scen.list) for (const c of s.cells) if (!cellsAll.some((x) => x.r === c.r && x.c === c.c)) cellsAll.push({ r: c.r, c: c.c });
          // 결과 셀 값: 시나리오마다 잠깐 넣어 계산
          const vals = src.scen.list.map((s) => { const saved = s.cells.map((c) => [K(c.r, c.c), src.cells.get(K(c.r, c.c))]); for (const c of s.cells) { const k = K(c.r, c.c); src.cells.set(k, { ...(src.cells.get(k) || {}), v: c.v }); calc.touch(src, k, false); } calc.flush(); const o = outs.map((x) => calc.value(src, x.r, x.c)); for (const [k, v] of saved) { if (v) src.cells.set(k, v); else src.cells.delete(k); calc.touch(src, k, false); } calc.flush(); return o; });
          let i = 1; while (book.sheets.some((x) => x.name === "시나리오 요약" + (i > 1 ? " " + i : ""))) i++;
          const sh = newSheet("시나리오 요약" + (i > 1 ? " " + i : ""));
          const put = (r, c, v, bold) => sh.cells.set(K(r, c), { v, ...(bold ? { s: { font: { bold: true } } } : {}) });
          // B: 제목 · C: 셀 주소 · D: 현재 값 · E~: 시나리오마다
          put(0, 1, "시나리오 요약", true); put(2, 3, "현재 값:", true); src.scen.list.forEach((s, j) => put(2, 4 + j, s.name, true));
          put(3, 1, "변경 셀:", true);
          cellsAll.forEach((x, n) => { put(4 + n, 2, addr(x.r, x.c)); put(4 + n, 3, calc.plain(src.cells.get(K(x.r, x.c)))); src.scen.list.forEach((s, j) => { const y = s.cells.find((z) => z.r === x.r && z.c === x.c); put(4 + n, 4 + j, y ? y.v : calc.plain(src.cells.get(K(x.r, x.c)))); }); });
          const r0 = 4 + cellsAll.length; put(r0, 1, "결과 셀:", true);
          outs.forEach((x, n) => { put(r0 + 1 + n, 2, addr(x.r, x.c)); const cv = calc.value(src, x.r, x.c); put(r0 + 1 + n, 3, isErr(cv) ? cv.error : cv); vals.forEach((o, j) => put(r0 + 1 + n, 4 + j, isErr(o[n]) ? o[n].error : o[n])); });
          sh.colMeta.set(1, { w: 90 }); sh.colMeta.set(2, { w: 80 });
          begin("시나리오 요약"); snapBook(); book.sheets.splice(book.sheets.indexOf(src) + 1, 0, sh); end(); switchSheet(sh);
        } }), 0);
      };
      const B2 = (t, fn) => { const b = el("button", "fx-btn", t); b.type = "button"; b.onclick = fn; return b; };
      const acts = el("div", "xs-chks");
      acts.append(B2("추가…", () => { d.close(); edit(-1); }), B2("편집…", () => { if (pickI >= 0) { d.close(); edit(pickI); } }), B2("삭제", () => { if (pickI < 0) return; commitScen("시나리오 삭제", () => { cur.scen.list.splice(pickI, 1); pickI = Math.min(pickI, cur.scen.list.length - 1); }); }), B2("표시", () => { if (pickI >= 0) showS(pickI); }), B2("요약…", () => { d.close(); summary(); }));
      const d = dialog("시나리오 관리자", col(box, info, acts), { cancel: false, okLabel: "닫기" });
      draw();
    }

    // ---- 차트 서식 ----
    function chartFormat(o) {
      const sp = liveSpec(o) || o.spec; if (!sp) return;
      const T = (window.FxChart && FxChart.TYPES) || [];
      const curId = sp.combo ? "combo" : ((T.find((t) => !t.spec.combo && t.spec.type === sp.type && (t.spec.barDir || "col") === (sp.barDir || "col") && (t.spec.type !== "radar" || (t.spec.radarStyle === "filled") === (sp.radarStyle === "filled")) && (!t.spec.grouping || /stacked/i.test(t.spec.grouping) === /stacked/i.test(sp.grouping || ""))) || T[0] || {}).id);
      const typ = selBox(T.map((t) => [t.id, t.label]), curId); typ.classList.add("xs-ctype");
      const ttl = inp(sp.title || "", "차트 제목"), leg = selBox([["r", "오른쪽"], ["b", "아래쪽"], ["t", "위쪽"], ["l", "왼쪽"], ["none", "없음"]], sp.legendPos === null ? "none" : sp.legendPos || "r"); leg.classList.add("xs-clegend");
      const grp = selBox([["clustered", "묶은"], ["stacked", "누적"], ["percentStacked", "100% 누적"]], /percent/i.test(sp.grouping || "") ? "percentStacked" : /stacked/i.test(sp.grouping || "") ? "stacked" : "clustered"); grp.classList.add("xs-cgroup");
      const dl = sp.dataLabels || {}, dV = chkBox("값", dl.val), dP = chkBox("백분율", dl.pct), dC = chkBox("항목 이름", dl.cat);
      const at = sp.axisTitles || {}, axC = inp(at.cat || "", "가로(항목) 축 제목"), axV = inp(at.val || "", "세로(값) 축 제목");
      const ser = sp.series || [];
      const cols = ser.map((s, i) => { const x = el("input"); x.type = "color"; x.value = s.color ? (s.color[0] === "#" ? s.color : "#" + String(s.color).slice(-6)) : ((window.FxChart && FxChart.PALETTE) || ["#4472c4"])[i % 6].toLowerCase(); return x; });
      // 콤보: 계열마다 막대·꺾은선·영역
      const sty = ser.map((s, i) => selBox([["bar", "막대"], ["line", "꺾은선"], ["area", "영역"]], s.type || (sp.combo && i === ser.length - 1 && ser.length > 1 ? "line" : "bar")));
      const rows = ser.map((s, i) => { const d = el("div", "xs-chks"); d.append(el("span", null, String(s.name || "계열" + (i + 1))), cols[i], sty[i]); return d; });
      const syncT = () => { const combo = typ.value === "combo"; sty.forEach((x) => (x.style.display = combo ? "" : "none")); };
      typ.onchange = syncT; syncT();
      const lab = el("div", "xs-chks"); lab.append(dV, dP, dC);
      dialog("차트 서식", col(frow("종류", typ), frow("제목", ttl), frow("범례", leg), frow("묶음 방식", grp), el("b", null, "데이터 레이블"), lab, el("b", null, "축 제목"), frow("가로 축", axC), frow("세로 축", axV), el("b", null, "계열(색 · 콤보일 때 종류)"), ...rows), { cls: "xs-chartfmt", onOk: () => {
        const t = T.find((x) => x.id === typ.value) || { spec: {} };
        const ns = { ...o.spec, combo: false, ...t.spec, title: ttl.value.trim(), legendPos: leg.value === "none" ? null : leg.value, showLegend: leg.value !== "none" };
        if (ns.type === "bar" || ns.type === "line" || ns.type === "area") ns.grouping = ns.type === "bar" ? grp.value : grp.value === "clustered" ? "standard" : grp.value;
        ns.dataLabels = dV.i.checked || dP.i.checked || dC.i.checked ? { val: dV.i.checked, pct: dP.i.checked, cat: dC.i.checked } : undefined;
        ns.axisTitles = axC.value.trim() || axV.value.trim() ? { cat: axC.value.trim(), val: axV.value.trim() } : undefined;
        ns.series = ser.map((s0, i) => { const s = { ...((o.spec.series || [])[i] || s0), color: cols[i].value.toUpperCase() }; if (ns.combo) s.type = sty[i].value; else delete s.type; return s; });
        updObj(o, { spec: ns, dirtySpec: true, live: null, ver: -1 }, "차트 서식");
      } });
    }

    // =====================================================================
    // 엑셀 부가 기능 ⑦ 날짜 필터 · 색 기준 필터 · 고급 필터
    // =====================================================================
    const DATE_OPS = [["today", "오늘"], ["yesterday", "어제"], ["tomorrow", "내일"], ["thisWeek", "이번 주"], ["lastWeek", "지난주"], ["nextWeek", "다음 주"], ["thisMonth", "이번 달"], ["lastMonth", "지난달"], ["nextMonth", "다음 달"], ["thisQuarter", "이번 분기"], ["lastQuarter", "지난 분기"], ["nextQuarter", "다음 분기"], ["thisYear", "올해"], ["lastYear", "작년"], ["nextYear", "내년"], ["yearToDate", "올해 오늘까지"]];
    const serialMonth = (v) => new Date(C.EPOCH + Math.floor(v) * 864e5).getUTCMonth() + 1;
    // 날짜 필터 → [시작, 끝) 일련번호(오늘 기준, 주는 일요일 시작 — Excel 과 같음)
    function dateSpan(op, now = new Date()) {
      const y = now.getFullYear(), m = now.getMonth() + 1, d = now.getDate(), t = C.ymdSerial(y, m, d), dow = now.getDay();
      const M = (yy, mm) => C.ymdSerial(yy, mm, 1), q0 = Math.floor((m - 1) / 3) * 3 + 1;
      switch (op) {
        case "today": return [t, t + 1]; case "yesterday": return [t - 1, t]; case "tomorrow": return [t + 1, t + 2];
        case "thisWeek": return [t - dow, t - dow + 7]; case "lastWeek": return [t - dow - 7, t - dow]; case "nextWeek": return [t - dow + 7, t - dow + 14];
        case "thisMonth": return [M(y, m), M(y, m + 1)]; case "lastMonth": return [M(y, m - 1), M(y, m)]; case "nextMonth": return [M(y, m + 1), M(y, m + 2)];
        case "thisQuarter": return [M(y, q0), M(y, q0 + 3)]; case "lastQuarter": return [M(y, q0 - 3), M(y, q0)]; case "nextQuarter": return [M(y, q0 + 3), M(y, q0 + 6)];
        case "thisYear": return [M(y, 1), M(y + 1, 1)]; case "lastYear": return [M(y - 1, 1), M(y, 1)]; case "nextYear": return [M(y + 1, 1), M(y + 2, 1)];
        case "yearToDate": return [M(y, 1), t + 1];
      }
      return null;
    }
    function dateMatch(op, v) {
      if (typeof v !== "number") return false;
      let m; if ((m = /^Q([1-4])$/.exec(op))) return Math.floor((serialMonth(v) - 1) / 3) + 1 === +m[1];
      if ((m = /^M(\d{1,2})$/.exec(op))) return serialMonth(v) === +m[1];
      const s = dateSpan(op); return !!s && v >= s[0] && v < s[1];
    }
    // 칸이 화면에 보이는 색(조건부 서식 색 우선) → "#rrggbb" 또는 null(채우기 없음 · 자동)
    const cssHex = (s) => { if (!s) return null; if (s[0] === "#") return s.length === 4 ? "#" + [...s.slice(1)].map((x) => x + x).join("") : s.slice(0, 7).toLowerCase(); const m = s.match(/\d+/g); return m && m.length >= 3 ? "#" + m.slice(0, 3).map((n) => (+n).toString(16).padStart(2, "0")).join("") : null; };
    function cellColors(sh, r, c, deco) {
      const cell = sh.cells.get(K(r, c)), st = styleOf(sh, r, c, cell) || {}, dc = deco && deco.get(K(r, c));
      let fill = dc && dc.fill ? cssHex(dc.fill) : null;
      if (!fill && st.fill && st.fill.type === "pattern" && st.fill.pattern && st.fill.pattern !== "none") fill = cssHex(xlColor(st.fill.pattern === "solid" ? st.fill.fgColor : st.fill.bgColor || st.fill.fgColor, null));
      let font = dc && dc.tfont ? cssHex((/color:([^;]+)/.exec(dc.tfont) || [])[1]) : null;
      if (!font && st.font && st.font.color) font = cssHex(xlColor(st.font.color, null));
      return { fill, font };
    }
    // 파일에서 읽은 색 필터는 날것(테마 색 등)으로 두었다가 처음 쓸 때 "#rrggbb" 로
    function critColor(crit) { if (crit.color === undefined) crit.color = crit.raw ? cssHex(xlColor(crit.raw, null)) : null; return crit.color || null; }
    function colorChoices(sh, f, c) {
      const fe = fEnd(sh, f), deco = sh.cf && sh.cf.length ? buildDeco(sh, f.r + 1, Math.min(fe, f.r + 20000), c, c) : null, fills = new Map(), fonts = new Map();
      for (let r = f.r + 1; r <= Math.min(fe, f.r + 20000); r++) { const x = cellColors(sh, r, c, deco); fills.set(x.fill, (fills.get(x.fill) || 0) + 1); fonts.set(x.font, (fonts.get(x.font) || 0) + 1); }
      return { fills: fills.size > 1 ? [...fills.keys()] : [], fonts: fonts.size > 1 ? [...fonts.keys()] : [] };
    }
    function colorFilterMenu(c, box, item) {
      const f = cur.filter, ch = colorChoices(cur, f, c); if (!ch.fills.length && !ch.fonts.length) return;
      const sub = el("div", "xs-fsub"); sub.append(el("b", null, "색 기준 필터"));
      const sw = (hex) => `<span class="xs-sw2" style="background:${hex || "transparent"}"></span>`;
      for (const h of ch.fills) { const d = item("", () => setCrit(c, { kind: "color", cell: true, color: h })); d.innerHTML = `${sw(h)} 셀 색: ${h || "채우기 없음"}`; d.classList.add("xs-fsubi"); sub.append(d); }
      for (const h of ch.fonts) { const d = item("", () => setCrit(c, { kind: "color", cell: false, color: h })); d.innerHTML = `<span class="xs-sw2" style="color:${h || "#000"}">가</span> 글꼴 색: ${h || "자동"}`; d.classList.add("xs-fsubi"); sub.append(d); }
      box.append(sub);
    }
    function dateBetween(c, mode) {
      const a = inp("", "예: 2026-01-01"), b = inp("", "예: 2026-12-31");
      const ser = (t) => { const x = parseInput(t.trim(), null); return x && typeof x.v === "number" ? x.v : null; };
      dialog(mode === "between" ? "날짜 필터: 해당 범위" : mode === "before" ? "날짜 필터: 이전" : "날짜 필터: 이후", col(frow(mode === "after" ? "이후" : mode === "before" ? "이전" : "시작", a), ...(mode === "between" ? [frow("끝", b)] : [])), { onOk: () => {
        const x = ser(a.value), y = mode === "between" ? ser(b.value) : 0;
        if (x == null || y == null) { setTimeout(() => msgBox("날짜를 읽지 못했습니다(예: 2026-01-31)."), 0); return false; }
        setCrit(c, mode === "between" ? { kind: "custom", and: true, list: [{ op: "greaterThanOrEqual", val: String(x) }, { op: "lessThanOrEqual", val: String(y) }] } : { kind: "custom", and: true, list: [{ op: mode === "before" ? "lessThan" : "greaterThan", val: String(x) }] });
      } });
    }
    function dateFilterMenu(c, box, item) {
      const sub = el("div", "xs-fsub"); sub.append(el("b", null, "날짜 필터"));
      const add = (l, fn) => { const d = item(l, fn); d.classList.add("xs-fsubi"); sub.append(d); };
      add("같음…", () => customFilter(c)); add("이전…", () => dateBetween(c, "before")); add("이후…", () => dateBetween(c, "after")); add("해당 범위…", () => dateBetween(c, "between"));
      const sel2 = selBox([["", "기간 고르기…"], ...DATE_OPS, ...[1, 2, 3, 4].map((q) => ["Q" + q, q + "분기"]), ...[...Array(12)].map((_, i) => ["M" + (i + 1), (i + 1) + "월"])], "");
      sel2.classList.add("xs-fdate"); sel2.onmousedown = (e) => e.stopPropagation();
      sel2.onchange = () => { if (!sel2.value) return; closePop(); setCrit(c, { kind: "date", op: sel2.value }); };
      sub.append(sel2); box.append(sub);
    }
    // ---- 고급 필터(조건 범위 · 다른 곳에 복사 · 고유 레코드만) ----
    function critTest(spec, v, t) {
      // spec: ">35", "<>영업", "=가*", "가" — 연산자 없는 글자는 "그 글자로 시작"(Excel 규칙)
      const m = /^(<=|>=|<>|<|>|=)?([\s\S]*)$/.exec(String(spec)), op = m[1] || "", q = m[2];
      if (op === "" && q === "") return true;
      const n = q.trim() !== "" && !isNaN(+q) ? +q : null;
      const wild = (s, whole) => new RegExp("^" + s.replace(/[.+^${}()|[\]\\]/g, "\\$&").replace(/~\*/g, "\u0001").replace(/\*/g, ".*").replace(/\?/g, ".").replace(/\u0001/g, "\\*") + (whole ? "$" : ""), "i");
      const tl = String(t);
      switch (op) {
        case "": return n != null && typeof v === "number" ? v === n : wild(q, false).test(tl);
        case "=": return q === "" ? v == null || v === "" : n != null && typeof v === "number" ? v === n : wild(q, true).test(tl);
        case "<>": return q === "" ? !(v == null || v === "") : n != null && typeof v === "number" ? v !== n : !wild(q, true).test(tl);
      }
      if (n != null) { if (typeof v !== "number") return false; return op === ">" ? v > n : op === ">=" ? v >= n : op === "<" ? v < n : v <= n; }
      if (typeof v === "number" || v == null) return false;
      const a = tl.toLowerCase(), b = q.toLowerCase(); return op === ">" ? a > b : op === ">=" ? a >= b : op === "<" ? a < b : a <= b;
    }
    function advRows(sh, list, crit, unique) {
      const heads = []; for (let c = list.c1; c <= list.c2; c++) heads.push(String(textAt(sh, list.r1, c)).trim().toLowerCase());
      const rules = [];
      if (crit) {
        const ch = []; for (let c = crit.c1; c <= crit.c2; c++) ch.push(String(textAt(sh, crit.r1, c)).trim().toLowerCase());
        for (let r = crit.r1 + 1; r <= crit.r2; r++) {
          const conds = [];
          for (let j = 0; j < ch.length; j++) {
            const cell = sh.cells.get(K(r, crit.c1 + j)); if (!cell || (cell.v == null && cell.f == null)) continue;
            const li = heads.indexOf(ch[j]);
            if (li >= 0) { const v = cell.f != null ? calc.value(sh, r, crit.c1 + j) : calc.plain(cell); if (v != null && v !== "") conds.push({ c: list.c1 + li, spec: String(v) }); }
            else if (cell.f != null) conds.push({ formula: cell.f });   // 계산 조건(첫 데이터 행 기준 수식)
          }
          if (conds.length) rules.push(conds);
        }
      }
      const out = [], seen = new Set();
      for (let r = list.r1 + 1; r <= list.r2; r++) {
        const ok = !rules.length || rules.some((conds) => conds.every((x) => x.formula ? truthyV(calc.evalAt(sh, moved(x.formula, r - list.r1 - 1, 0), r, list.c1)) : critTest(x.spec, calc.value(sh, r, x.c), textAt(sh, r, x.c))));
        if (!ok) continue;
        if (unique) { const key = []; for (let c = list.c1; c <= list.c2; c++) key.push(textAt(sh, r, c)); const k = key.join("\u0000"); if (seen.has(k)) continue; seen.add(k); }
        out.push(r);
      }
      return out;
    }
    const truthyV = (v) => v === true || (typeof v === "number" && v !== 0) || (typeof v === "string" && v.toUpperCase() === "TRUE");
    function advancedFilter() {
      if (editing) commitEdit();
      const g0 = single() ? region(sel.ar, sel.ac) : workRange(), e = calc.ext(cur);
      const g = { ...g0, r2: Math.min(g0.r2, e.mr), c2: Math.min(g0.c2, e.mc) };
      const af = cur.advFilter;
      const mode = selBox([["here", "현재 위치에 필터"], ["copy", "다른 장소에 복사"]], af && af.extract ? "copy" : "here");
      const listI = inp(af ? rangeName(af.list) : rangeName(g)), critI = inp(af && af.crit ? rangeName(af.crit) : "", "예: H1:I3 (첫 행은 머리글)"), toI = inp(af && af.extract ? rangeName(af.extract) : "", "예: K1"), uq = chkBox("동일한 레코드는 하나만", !!(af && af.unique));
      const toRow = frow("복사 위치", toI); const sync = () => { toRow.style.display = mode.value === "copy" ? "" : "none"; }; mode.onchange = sync; sync();
      dialog("고급 필터", col(frow("결과", mode), frow("목록 범위", listI), frow("조건 범위", critI), toRow, uq, el("div", "xs-hint", "조건 범위: 첫 행에 목록 머리글, 아래 행에 조건(>35, <>영업, 가*). 같은 행은 그리고, 다른 행은 또는. 머리글이 없는 열에 수식(=C2>35)을 쓰면 계산 조건이 됩니다.")), { onOk: () => {
        const p = (t) => { const x = C.parseRef(t.trim().replace(/^=/, "").replace(/^.*!/, "")); return x ? { r1: x.r1, c1: x.c1, r2: x.r2, c2: x.c2 } : null; };
        const list = p(listI.value), crit = critI.value.trim() ? p(critI.value) : null, to = mode.value === "copy" ? p(toI.value) : null;
        if (!list || list.r2 <= list.r1) { setTimeout(() => msgBox("목록 범위를 읽지 못했습니다. 머리글 행과 데이터가 있는 범위를 넣으세요."), 0); return false; }
        if (critI.value.trim() && (!crit || crit.r2 <= crit.r1)) { setTimeout(() => msgBox("조건 범위는 머리글 행과 조건 행이 있어야 합니다."), 0); return false; }
        if (mode.value === "copy" && !to) { setTimeout(() => msgBox("복사 위치를 넣으세요."), 0); return false; }
        runAdvanced(list, crit, uq.i.checked, to);
      } });
    }
    function runAdvanced(list, crit, unique, to) {
      if (guard(to ? { r1: to.r1, c1: to.c1, r2: to.r1, c2: to.c1 } : null)) return;
      const rows = advRows(cur, list, crit, unique);
      if (!to) {
        begin("고급 필터"); snap(cur, "rowMeta advFilter filter");
        if (cur.filter && !(cur.filter.r > list.r2 || cur.filter.c2 < list.c1 || cur.filter.c1 > list.c2)) cur.filter = null;
        const keep = new Set(rows);
        for (let r = list.r1 + 1; r <= list.r2; r++) { const m = cur.rowMeta.get(r) || {}, hide = !keep.has(r); if (!!m.fh !== hide) { const n = { ...m }; if (hide) n.fh = true; else delete n.fh; if (Object.keys(n).length) cur.rowMeta.set(r, n); else cur.rowMeta.delete(r); } }
        cur.advFilter = { list, crit, unique, extract: null };
        end({ metaOnly: true }); layout(); Fx.status(`${list.r2 - list.r1}개 레코드 중 ${rows.length}개를 찾았습니다`); return;
      }
      // 다른 장소에 복사: 복사 위치 첫 행에 목록 머리글이 있으면 그 열만, 없으면 모든 열
      let cols = [];
      for (let c = to.c1; c <= to.c2; c++) { const h = String(textAt(cur, to.r1, c)).trim().toLowerCase(); if (!h) continue; for (let lc = list.c1; lc <= list.c2; lc++) if (String(textAt(cur, list.r1, lc)).trim().toLowerCase() === h) { cols.push(lc); break; } }
      if (!cols.length) for (let c = list.c1; c <= list.c2; c++) cols.push(c);
      const single1 = to.r1 === to.r2;   // 한 행만 주면 아래로 얼마든지(Excel 처럼 이전 결과는 지움)
      const old = cur.advFilter && cur.advFilter.extract;
      begin("고급 필터: 복사"); snap(cur, "advFilter");
      if (old) forRange({ r1: old.r1, c1: old.c1, r2: old.r2, c2: old.c2 }, (r, c, k) => { if (cur.cells.has(k)) putCell(cur, k, null); });
      const all = [list.r1, ...rows], lim = single1 ? all.length : Math.min(all.length, to.r2 - to.r1 + 1);
      for (let i = 0; i < lim; i++) cols.forEach((sc, j) => { const src = cur.cells.get(K(all[i], sc)); const v = src ? (src.f != null ? calc.value(cur, all[i], sc) : src.v) : null; const n = src ? { v: isErr(v) ? null : v } : null; if (n && src.s) n.s = src.s; putCell(cur, K(to.r1 + i, to.c1 + j), n); });
      const extract = { r1: to.r1, c1: to.c1, r2: to.r1 + lim - 1, c2: to.c1 + cols.length - 1 };
      cur.advFilter = { list, crit, unique, extract };
      end(); layout(); Fx.status(`${rows.length}개 레코드를 ${rangeName(extract)} 에 복사했습니다`);
    }
    function clearAdvanced() {
      if (!cur.advFilter) return;
      begin("고급 필터 지우기"); snap(cur, "rowMeta advFilter");
      const l = cur.advFilter.list; for (let r = l.r1 + 1; r <= l.r2; r++) { const m = cur.rowMeta.get(r); if (m && m.fh) { const n = { ...m }; delete n.fh; if (Object.keys(n).length) cur.rowMeta.set(r, n); else cur.rowMeta.delete(r); } }
      cur.advFilter = null; end({ metaOnly: true }); layout();
    }
    // 고급 필터 이름(_FilterDatabase · Criteria · Extract) — 시트 순번 기준
    function advNamesXml() {
      let x = "";
      book.sheets.forEach((sh, i) => {
        const a = sh.advFilter; if (!a) return; const q = C.quoteSheet(sh.name) + "!";
        x += `<definedName name="_xlnm._FilterDatabase" localSheetId="${i}" hidden="1">${xmlEsc(q + absRange(a.list))}</definedName>`;
        if (a.crit) x += `<definedName name="_xlnm.Criteria" localSheetId="${i}">${xmlEsc(q + absRange(a.crit))}</definedName>`;
        if (a.extract) x += `<definedName name="_xlnm.Extract" localSheetId="${i}">${xmlEsc(q + absRange({ ...a.extract, r2: a.extract.r1 }))}</definedName>`;
      });
      return x;
    }

    // ---- 큰 시트 나머지 행 뒤에서 읽기 ----
    // 첫 화면은 앞 FAST_FIRST 행만으로 그리고, 나머지는 100ms 씩 끊어 읽는다(그동안 굴리기 · 보기는 됨).
    // 키 · 마우스 누르기 · 붙여넣기 · 저장 등 무엇이든 하려 하면 남은 것을 그 자리에서 다 읽고 나서 처리한다(값이 덜 들어온 채로 고치지 않게).
    const BG_ROWS = 2000, BG_EV = ["keydown", "mousedown", "paste", "drop", "contextmenu", "dblclick", "touchstart", "message"];
    function bgGate(e) { if (!bgLoad) return; if (e.type === "mousedown" && e.target === scroller) return; bgFinishNow(); }
    function bgStart() {
      if (!bgLoad) return;
      bgLoad.t0 = performance.now();
      bgLoad.total = bgLoad.jobs.reduce((a, j) => a + (j.info.to - j.info.from), 0) || 1;
      for (const j of bgLoad.jobs) {
        // 아직 안 읽은 행에 먼저 생긴 칸(메모 · 링크 자리표)은 진짜 칸이 들어올 때 옮겨 붙인다
        const r0 = j.opt.st.rn + 1, pre = new Map(); for (const [k, c] of j.sh.cells) if (KR(k) >= r0) pre.set(k, c);
        j.opt.pre = pre; j.opt.maxRows = BG_ROWS;
      }
      for (const t of BG_EV) window.addEventListener(t, bgGate, true);
      Fx.status("나머지 행 읽는 중…"); tm("나머지 행 뒤에서 읽기 시작");
      const step = () => {
        if (!bgLoad) return;
        const t0 = performance.now();
        while (bgLoad.jobs.length && performance.now() - t0 < 100) { const j = bgLoad.jobs[0]; C.parseSheetData(j.info.xml, j.info.from, j.info.to, j.opt); if (j.opt.st.done) { bgJobDone(j); bgLoad.jobs.shift(); } }
        if (!bgLoad.jobs.length) return bgDone();
        const left = bgLoad.jobs.reduce((a, j) => a + (j.info.to - j.opt.st.p), 0);
        Fx.status(`나머지 행 읽는 중 ${Math.round(100 - left * 100 / bgLoad.total)}%`);
        if (t0 - (bgLoad.drawn || 0) > 500) { bgLoad.drawn = t0; render(); }
        setTimeout(step, 0);
      };
      setTimeout(step, 0);
    }
    function bgJobDone(j) { j.info.xml = null; fastMergeFix(j.sh); j.sh.extOk = false; }
    function bgFinishNow() {
      if (!bgLoad) return;
      for (const j of bgLoad.jobs) { j.opt.maxRows = 0; C.parseSheetData(j.info.xml, j.info.from, j.info.to, j.opt); bgJobDone(j); }
      bgLoad.jobs = []; bgDone();
    }
    function bgDone() {
      const ms = Math.round(performance.now() - bgLoad.t0); bgLoad = null;
      for (const t of BG_EV) window.removeEventListener(t, bgGate, true);
      calc.reset(); dataVer++; pbCache = null; layout();
      Fx.status(`시트 ${book.sheets.length}개`);
      tm(`나머지 행 다 읽음(뒤에서 ${ms}ms)`);
    }

    // =====================================================================
    // 시작
    // =====================================================================
    if (VO) buildViewToolbar(); else { buildToolbar(); buildToolbar2(); }
    if (!VO) Fx.aiAdapter = aiAdapter;   // 뷰어: AI 없음
    if (ext === "xls" && saveMode === "xls") Fx.showBanner("옛 형식(.xls) — 값·수식·글꼴·색·테두리·병합·열 너비는 그대로 저장합니다. 그림·도형·차트·메모·조건부 서식·유효성 검사는 .xls 에 저장되지 않으니 이런 것을 넣었다면 .xlsx 로 저장하세요.");
    else if (ext === "xls") Fx.showBanner("옛 형식(.xls)을 간단한 방식으로 열었습니다 — 저장하면 서식이 사라질 수 있습니다. 서식을 지키려면 .xlsx 로 저장하세요.");
    else if (ext === "xlsx" && rich) { const k = book.keep || {}; const kept = [k.vba && "매크로", (k.pivots || []).length && "피벗 표", ...(k.extras || [])].filter(Boolean); if (kept.length || isXlsm) Fx.showBanner((kept.length ? kept.join("·") + "는 저장할 때 그대로 옮겨 싣습니다(매크로·컨트롤은 실행하지 않고, 외부 데이터는 새로 고치지 않음)." : "") + (isXlsm ? " 매크로 문서(.xlsm)입니다." : "")); }
    else if (ext === "xlsx") Fx.showBanner("이 파일은 간단한 방식으로 열었습니다 — 저장하면 서식이 사라질 수 있습니다.");
    fit(); drawTabs(); layout();
    if (cur.view) switchSheet(cur, true); else setSel(0, 0, 0, 0);
    focusGrid(); tm("첫 화면");
    bgStart();
    if (csvInfo) Fx.status(`${csvInfo.enc.toUpperCase()}${csvInfo.bom ? " (BOM)" : ""} · 구분자 ${csvInfo.delim === "\t" ? "탭" : csvInfo.delim} · ${calc.ext(cur).mr + 1}행`);
    else Fx.status(`시트 ${book.sheets.length}개`);
    syncTools();

    window.__fxCleanup = () => {
      bgLoad = null; for (const t of BG_EV) window.removeEventListener(t, bgGate, true);
      window.removeEventListener("resize", onResize);
      document.removeEventListener("mousedown", onDocDown, true);
      document.removeEventListener("copy", onCopy); document.removeEventListener("cut", onCut); document.removeEventListener("paste", onPaste);
      ro.disconnect(); closeMenu(); closePop(); css.remove(); view.classList.remove("xs-host");
      imgUrls.forEach((u) => URL.revokeObjectURL(u));
      if (Fx.aiAdapter === aiAdapter) Fx.aiAdapter = null;
      noteTip.remove(); document.querySelectorAll(".xs-dlg-back").forEach((n) => n.remove());
      delete window.__fxSheet; delete window.__fxPrint;
    };
    // 시험·진단용
    window.__fxSheet = {
      book, calc,
      rect: (a) => { const t = C.parseRef(a); const q = cellRect(t.r1, t.c1); const b = space.getBoundingClientRect(); return { x: b.left + (q.x + OX() + q.w / 2) * Z, y: b.top + (q.y + OY() + q.h / 2) * Z }; },
      text: (a, sheet) => { const t = C.parseRef(a); const sh = sheet ? calc.sheet(sheet) : cur; return textAt(sh, t.r1, t.c1); },
      raw: (a) => { const t = C.parseRef(a); return rawText(cur.cells.get(K(t.r1, t.c1))); },
      sel: () => ({ ...sel }), sheet: () => cur.name, editing: () => !!editing,
      select: (a) => { const t = C.parseRef(a); setSel(t.r1, t.c1, t.r2, t.c2); ensureVisible(t.r1, t.c1); focusGrid(); },
      cur: () => cur, objs: () => cur.objs, selObj: () => selObj, zoom: () => Z,
      allSel: () => allSel().map((g) => ({ ...g })), multi: () => multi.length, summary: () => summary.textContent,
      paginate: (over) => { const i = paginate(cur, over); return { W: i.W, H: i.H, s: i.s, n: i.pages.length, pages: i.pages.map((p) => ({ rb: p.rb, cb: p.cb })) }; },
      drawPage, exportPdf, refreshPivots, guard: () => !!cur.protect, render: () => draw(), deco: () => { const m = buildDeco(cur, 0, 60, 0, 30); return [...m].map(([k, v]) => [addr(KR(k), KC(k)), v]); },
      fns: { cfDialog, quick, clearCF, dvDialog, nameManager, pasteSpecial, pasteWith, textToColumns, removeDuplicates, protectSheet, lockCells, hideSheet, outline, collapseAt, tracePrec, traceDep, quickAnalysis, fillOptions, createTable, tableToRange, setBreaks, setPrintArea, toggleBreakView, printDialog, editNote, linkDialog, followLink, doFill, insDel, formatCells, sortDialog, sortBy, setCrit, customFilter, setSplit, fnWizard, errorCheck, goalSeek, scenarioManager, sparkDialog, clearSparks, chartFormat, openFind, SP: () => SP() && { ...SP() }, advancedFilter, runAdvanced, clearAdvanced, errRules: () => errRules, pivotFields, createPivot, applyPivotLayout, pivotAt: (a) => { const t = C.parseRef(a); return pivotAt(cur, t.r1, t.c1); }, pivots: () => pvList(), pivotSpecs, errAt: (a) => { const t = C.parseRef(a), e = errKind(cur, t.r1, t.c1, cur.cells.get(K(t.r1, t.c1))); return e ? { kind: e.kind, msg: e.msg, fixLabel: e.fixLabel } : null; }, fixErrAt: (kind, list) => fixErr(kind, list.map((a) => { const t = C.parseRef(a); return [t.r1, t.c1]; })) },
      objRect: (i) => { const n = [...objL.children].find((x) => x._o === cur.objs[i]); const r = n.getBoundingClientRect(); return { x: r.left, y: r.top, w: r.width, h: r.height }; },
    };
    return { getBytes };
  };
})();
