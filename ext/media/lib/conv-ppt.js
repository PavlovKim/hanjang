// 옛 PowerPoint 바이너리(.ppt, 97–2003) → .pptx 변환기
//   (globalThis.FxConv ||= {}).ppt2pptx(u8) → { bytes: Uint8Array(pptx), warnings: string[] }
// 근거: 마이크로소프트 공개 명세 [MS-PPT] · [MS-ODRAW] · ECMA-376 (Open Specification Promise). 다른 구현 코드를 베끼지 않았다.
// 기대는 전역: XLSX.CFB(복합 문서 읽기) · JSZip(zip 쓰기) · pako(압축 그림 풀기). 브라우저(웹뷰)와 node 둘 다에서 돈다.
(function () {
  "use strict";
  const G = typeof globalThis !== "undefined" ? globalThis : window;
  const EMU = 1587.5; // 마스터 단위(1/576 인치) → EMU
  const fail = (m) => { const e = new Error(m); e.pptConv = true; throw e; };

  // ───────────── 레코드 읽기 ─────────────
  function reader(u8) {
    const dv = new DataView(u8.buffer, u8.byteOffset, u8.byteLength);
    const R = {
      u8, dv, n: u8.length,
      U8: (o) => (o < u8.length ? u8[o] : 0),
      U16: (o) => (o + 2 <= u8.length ? dv.getUint16(o, true) : 0),
      I16: (o) => (o + 2 <= u8.length ? dv.getInt16(o, true) : 0),
      U32: (o) => (o + 4 <= u8.length ? dv.getUint32(o, true) : 0),
      I32: (o) => (o + 4 <= u8.length ? dv.getInt32(o, true) : 0),
      hdr(o) { if (o < 0 || o + 8 > u8.length) return null; const vi = dv.getUint16(o, true); const len = dv.getUint32(o + 4, true); return { ver: vi & 15, inst: vi >> 4, type: dv.getUint16(o + 2, true), len, at: o, off: o + 8, end: Math.min(o + 8 + len, u8.length) }; },
      list(start, end) { const out = []; let o = start; while (o + 8 <= end) { const h = R.hdr(o); if (!h) break; out.push(h); if (h.off + h.len > end + 0) { h.end = end; break; } o = h.off + h.len; } return out; },
      kids(r) { return r ? R.list(r.off, r.end) : []; },
      find(r, type, inst) { return R.kids(r).find((k) => k.type === type && (inst == null || k.inst === inst)) || null; },
      all(r, type) { return R.kids(r).filter((k) => k.type === type); },
      bytes(o, n) { return u8.subarray(o, Math.min(o + n, u8.length)); },
      utf16(o, n) { let s = ""; for (let i = 0; i + 1 < n; i += 2) s += String.fromCharCode(R.U16(o + i)); return s; },
      latin(o, n) { let s = ""; for (let i = 0; i < n; i++) s += String.fromCharCode(R.U8(o + i)); return s; },
      // 깊이 우선으로 레코드 하나 찾기
      deep(r, type) { for (const k of R.kids(r)) { if (k.type === type) return k; if (k.ver === 15) { const f = R.deep(k, type); if (f) return f; } } return null; },
    };
    return R;
  }

  // ───────────── XML 도움 ─────────────
  const esc = (s) => String(s).replace(/[\u0000-\u0008\u000B\u000C\u000E-\u001F￾￿]/g, "").replace(/[\uD800-\uDBFF](?![\uDC00-\uDFFF])|(^|[^\uD800-\uDBFF])[\uDC00-\uDFFF]/g, "$1").replace(/&/g, "&amp;").replace(/</g, "&lt;").replace(/>/g, "&gt;").replace(/"/g, "&quot;");
  const HEAD = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n';
  const NSA = "http://schemas.openxmlformats.org/drawingml/2006/main", NSR = "http://schemas.openxmlformats.org/officeDocument/2006/relationships", NSP = "http://schemas.openxmlformats.org/presentationml/2006/main";
  const NS3 = `xmlns:a="${NSA}" xmlns:r="${NSR}" xmlns:p="${NSP}"`;
  const RT = (s) => "http://schemas.openxmlformats.org/officeDocument/2006/relationships/" + s;
  const CTP = "application/vnd.openxmlformats-officedocument.presentationml.";
  const hex = (c) => ((c.r << 16) | (c.g << 8) | c.b).toString(16).padStart(6, "0").toUpperCase();
  const clamp = (v, a, b) => Math.max(a, Math.min(b, v));
  const E = (v) => Math.round(v * EMU);
  const HANGUL = /[ᄀ-ᇿ㄰-㆏가-힯]/, CJK = /[ᄀ-ᇿ⺀-鿿가-힯豈-﫿＀-￯]/;

  // ───────────── 글 서식 예외(TextPFException · TextCFException) ─────────────
  function readPF(R, o, masks) {
    const pf = {};
    if (masks & 0xF) { const f = R.U16(o); o += 2; if (masks & 1) pf.bullet = !!(f & 1); if (masks & 2) pf.bulletHasFont = !!(f & 2); if (masks & 4) pf.bulletHasColor = !!(f & 4); if (masks & 8) pf.bulletHasSize = !!(f & 8); }
    if (masks & 0x80) { pf.bulletChar = R.U16(o); o += 2; }
    if (masks & 0x10) { pf.bulletFont = R.U16(o); o += 2; }
    if (masks & 0x40) { pf.bulletSize = R.I16(o); o += 2; }
    if (masks & 0x20) { pf.bulletColor = colorIdx(R, o); o += 4; }
    if (masks & 0x800) { pf.align = R.U16(o); o += 2; }
    if (masks & 0x1000) { pf.lineSpacing = R.I16(o); o += 2; }
    if (masks & 0x2000) { pf.spaceBefore = R.I16(o); o += 2; }
    if (masks & 0x4000) { pf.spaceAfter = R.I16(o); o += 2; }
    if (masks & 0x100) { pf.leftMargin = R.I16(o); o += 2; }
    if (masks & 0x400) { pf.indent = R.I16(o); o += 2; }
    if (masks & 0x8000) { pf.defaultTab = R.I16(o); o += 2; }
    if (masks & 0x100000) { const n = R.U16(o); o += 2; const tabs = []; for (let i = 0; i < n; i++) { tabs.push({ pos: R.I16(o), type: R.U16(o + 2) }); o += 4; } pf.tabs = tabs; }
    if (masks & 0x10000) { pf.fontAlign = R.U16(o); o += 2; }
    if (masks & 0xE0000) o += 2;
    if (masks & 0x200000) { pf.textDirection = R.U16(o); o += 2; }
    return { pf, o };
  }
  function readCF(R, o) {
    const masks = R.U32(o); o += 4; const cf = {};
    if (masks & 0xFFFF) {
      const s = R.U16(o); o += 2;
      if (masks & 1) cf.bold = !!(s & 1); if (masks & 2) cf.italic = !!(s & 2); if (masks & 4) cf.underline = !!(s & 4); if (masks & 0x10) cf.shadow = !!(s & 0x10); if (masks & 0x200) cf.emboss = !!(s & 0x200);
    }
    if (masks & 0x10000) { cf.font = R.U16(o); o += 2; }
    if (masks & 0x200000) { cf.eaFont = R.U16(o); o += 2; }
    if (masks & 0x400000) { cf.ansiFont = R.U16(o); o += 2; }
    if (masks & 0x800000) { cf.symFont = R.U16(o); o += 2; }
    if (masks & 0x20000) { cf.size = R.U16(o); o += 2; }
    if (masks & 0x40000) { cf.color = colorIdx(R, o); o += 4; }
    if (masks & 0x80000) { cf.position = R.I16(o); o += 2; }
    return { cf, o };
  }
  function colorIdx(R, o) { const idx = R.U8(o + 3); return idx === 0xFE ? { r: R.U8(o), g: R.U8(o + 1), b: R.U8(o + 2) } : idx < 8 ? { scheme: idx } : null; }
  const merge = (...xs) => { const o = {}; for (const x of xs) if (x) for (const k in x) if (x[k] !== undefined && x[k] !== null) o[k] = x[k]; return o; };

  function readMasterStyle(R, rec) {
    const levels = []; let o = rec.off; const n = R.U16(o); o += 2;
    for (let i = 0; i < n && o < rec.end; i++) {
      let lvl = i; if (rec.inst >= 5) { lvl = R.U16(o); o += 2; }
      const masks = R.U32(o); o += 4; const p = readPF(R, o, masks); o = p.o;
      const c = readCF(R, o); o = c.o;
      levels[lvl] = { pf: p.pf, cf: c.cf };
    }
    return levels;
  }
  function readStyleText(R, rec, len) {
    const pfs = [], cfs = []; let o = rec.off, tot = 0;
    while (tot < len + 1 && o + 10 <= rec.end) { const count = R.U32(o), lvl = R.U16(o + 4), masks = R.U32(o + 6); o += 10; const p = readPF(R, o, masks); o = p.o; pfs.push({ count, lvl: Math.min(lvl, 4), pf: p.pf }); tot += count; if (!count) break; }
    tot = 0;
    while (tot < len + 1 && o + 8 <= rec.end) { const count = R.U32(o); o += 4; const c = readCF(R, o); o = c.o; cfs.push({ count, cf: c.cf }); tot += count; if (!count) break; }
    return { pfs, cfs };
  }
  function readRuler(R, rec) {
    let o = rec.off; const m = R.U32(o); o += 4; const r = { lm: [], ind: [] };
    if (m & 2) o += 2; if (m & 1) { r.defaultTab = R.I16(o); o += 2; }
    if (m & 4) { const n = R.U16(o); o += 2 + n * 4; }
    for (let i = 0; i < 5; i++) { if (m & (8 << i)) { r.lm[i] = R.I16(o); o += 2; } if (m & (0x100 << i)) { r.ind[i] = R.I16(o); o += 2; } }
    return r;
  }
  // 글 묶음(TextHeaderAtom 부터 다음 TextHeaderAtom 앞까지)
  function readTextGroup(R, recs) {
    const g = { type: 4, text: "", style: null, ruler: null, fields: [], links: [], masterLvls: null, ref: null };
    let pendingLink = null;
    for (const r of recs) {
      switch (r.type) {
        case 0xF9F: g.type = R.U32(r.off); break;
        case 0xFA0: g.text = R.utf16(r.off, r.len); break;
        case 0xFA8: g.text = R.latin(r.off, r.len); break;
        case 0xFA1: g.styleRec = r; break;
        case 0xFA6: g.ruler = readRuler(R, r); break;
        case 0xFA2: { const a = []; for (let o = r.off; o + 6 <= r.end; o += 6) a.push({ count: R.U32(o), lvl: R.U16(o + 4) }); g.masterLvls = a; break; }
        case 0xF9E: g.ref = R.I32(r.off); break;
        case 0xFD8: g.fields.push({ pos: R.U32(r.off), kind: "slidenum" }); break;
        case 0xFF7: g.fields.push({ pos: R.U32(r.off), kind: "datetime", fmt: R.U8(r.off + 4) }); break;
        case 0xFF8: case 0x1015: g.fields.push({ pos: R.U32(r.off), kind: "datetime", fmt: 0 }); break;
        case 0xFF9: g.fields.push({ pos: R.U32(r.off), kind: "header" }); break;
        case 0xFFA: g.fields.push({ pos: R.U32(r.off), kind: "footer" }); break;
        case 0xFF2: { const a = R.find(r, 0xFF3); if (a && r.inst === 0) pendingLink = interAtom(R, a); break; }
        case 0xFDF: if (pendingLink) { g.links.push({ s: R.I32(r.off), e: R.I32(r.off + 4), link: pendingLink }); pendingLink = null; } break;
      }
    }
    if (g.styleRec) g.style = readStyleText(R, g.styleRec, g.text.length);
    return g;
  }
  const interAtom = (R, a) => ({ hl: R.U32(a.off + 4), action: R.U8(a.off + 8), jump: R.U8(a.off + 10) });
  function splitTextGroups(R, recs) {
    const out = []; let cur = null;
    for (const r of recs) { if (r.type === 0xF9F) { cur = [r]; out.push(cur); } else if (cur) cur.push(r); }
    return out.map((rs) => readTextGroup(R, rs));
  }

  // ───────────── OfficeArt 속성(FOPT) ─────────────
  function readOpt(R, rec, props) {
    const n = rec.inst; let o = rec.off, cx = rec.off + n * 6; const list = [];
    for (let i = 0; i < n && o + 6 <= rec.end; i++, o += 6) { const id = R.U16(o), v = R.U32(o + 2); list.push({ pid: id & 0x3FFF, bid: !!(id & 0x4000), complex: !!(id & 0x8000), v }); }
    // IMsoArray(모양 꼭짓점·구간·수식 등)는 머리 6바이트를 크기에 안 넣는 프로그램이 있다 — 머리로 맞춰 본다
    for (const p of list) {
      if (p.complex) {
        let len = p.v;
        if (ARRAY_PROPS.has(p.pid) && cx + 6 <= rec.end) { const n = R.U16(cx), cb = R.U16(cx + 4), es = cb === 0xFFF0 ? 4 : cb; if (es && n * es === p.v) len = p.v + 6; }
        p.data = R.bytes(cx, len); cx += len;
      }
      props[p.pid] = p;
    }
  }
  const ARRAY_PROPS = new Set([0x145, 0x146, 0x151, 0x152, 0x153, 0x154, 0x155, 0x156, 0x157, 0x158, 0x197, 0x1CF]);
  const pv = (P, id, def) => (P[id] ? P[id].v : def);
  const boolProp = (P, id, bit, def) => { const p = P[id]; if (!p) return def; const use = bit << 16; return p.v & use ? !!(p.v & bit) : def; };
  const fix16 = (v) => (v | 0) / 65536;
  const wzStr = (p) => { if (!p || !p.data) return ""; let s = ""; for (let i = 0; i + 1 < p.data.length; i += 2) { const c = p.data[i] | (p.data[i + 1] << 8); if (!c) break; s += String.fromCharCode(c); } return s; };

  // ───────────── 도형 종류 → prstGeom ─────────────
  const SPT = { 1: "rect", 2: "roundRect", 3: "ellipse", 4: "diamond", 5: "triangle", 6: "rtTriangle", 7: "parallelogram", 8: "trapezoid", 9: "hexagon", 10: "octagon", 11: "plus", 12: "star5", 13: "rightArrow", 14: "rightArrow", 15: "homePlate", 16: "cube", 18: "irregularSeal1", 19: "arc", 20: "line", 21: "plaque", 22: "can", 23: "donut",
    32: "straightConnector1", 33: "bentConnector2", 34: "bentConnector3", 35: "bentConnector4", 36: "bentConnector5", 37: "curvedConnector2", 38: "curvedConnector3", 39: "curvedConnector4", 40: "curvedConnector5",
    41: "callout1", 42: "callout2", 43: "callout3", 44: "accentCallout1", 45: "accentCallout2", 46: "accentCallout3", 47: "borderCallout1", 48: "borderCallout2", 49: "borderCallout3", 50: "accentBorderCallout1", 51: "accentBorderCallout2", 52: "accentBorderCallout3",
    53: "ribbon", 54: "ribbon2", 55: "chevron", 56: "pentagon", 57: "noSmoking", 58: "star8", 59: "star16", 60: "star32", 61: "wedgeRectCallout", 62: "wedgeRoundRectCallout", 63: "wedgeEllipseCallout", 64: "wave", 65: "foldedCorner", 66: "leftArrow", 67: "downArrow", 68: "upArrow", 69: "leftRightArrow", 70: "upDownArrow",
    71: "irregularSeal1", 72: "irregularSeal2", 73: "lightningBolt", 74: "heart", 75: "rect", 76: "quadArrow", 77: "leftArrowCallout", 78: "rightArrowCallout", 79: "upArrowCallout", 80: "downArrowCallout", 81: "leftRightArrowCallout", 82: "upDownArrowCallout", 83: "quadArrowCallout",
    84: "bevel", 85: "leftBracket", 86: "rightBracket", 87: "leftBrace", 88: "rightBrace", 89: "leftUpArrow", 90: "bentUpArrow", 91: "bentArrow", 92: "star24", 93: "stripedRightArrow", 94: "notchedRightArrow", 95: "blockArc", 96: "smileyFace", 97: "verticalScroll", 98: "horizontalScroll",
    99: "circularArrow", 100: "circularArrow", 101: "uturnArrow", 102: "curvedRightArrow", 103: "curvedLeftArrow", 104: "curvedUpArrow", 105: "curvedDownArrow", 106: "cloudCallout", 107: "ellipseRibbon", 108: "ellipseRibbon2",
    109: "flowChartProcess", 110: "flowChartDecision", 111: "flowChartInputOutput", 112: "flowChartPredefinedProcess", 113: "flowChartInternalStorage", 114: "flowChartDocument", 115: "flowChartMultidocument", 116: "flowChartTerminator", 117: "flowChartPreparation", 118: "flowChartManualInput", 119: "flowChartManualOperation",
    120: "flowChartConnector", 121: "flowChartPunchedCard", 122: "flowChartPunchedTape", 123: "flowChartSummingJunction", 124: "flowChartOr", 125: "flowChartCollate", 126: "flowChartSort", 127: "flowChartExtract", 128: "flowChartMerge", 129: "flowChartOfflineStorage", 130: "flowChartOnlineStorage",
    131: "flowChartMagneticTape", 132: "flowChartMagneticDisk", 133: "flowChartMagneticDrum", 134: "flowChartDisplay", 135: "flowChartDelay", 176: "flowChartAlternateProcess", 177: "flowChartOffpageConnector", 178: "callout1", 179: "accentCallout1", 180: "borderCallout1", 181: "accentBorderCallout1",
    182: "leftRightUpArrow", 183: "sun", 184: "moon", 185: "bracketPair", 186: "bracePair", 187: "star4", 188: "doubleWave", 189: "actionButtonBlank", 190: "actionButtonHome", 191: "actionButtonHelp", 192: "actionButtonInformation", 193: "actionButtonForwardNext", 194: "actionButtonBackPrevious",
    195: "actionButtonEnd", 196: "actionButtonBeginning", 197: "actionButtonReturn", 198: "actionButtonDocument", 199: "actionButtonSound", 200: "actionButtonMovie", 201: "rect", 202: "rect" };
  // 조절점(adjustValue, 21600 좌표) → OOXML adj(100000 비율) 로 옮길 수 있는 도형
  const ADJ = { 2: (v) => v * 100000 / 21600, 5: (v) => v * 100000 / 21600, 7: (v) => v * 100000 / 21600, 8: (v) => v * 100000 / 21600, 9: (v) => v * 100000 / 21600, 10: (v) => v * 100000 / 21600, 11: (v) => v * 100000 / 21600, 16: (v) => v * 100000 / 21600, 21: (v) => v * 100000 / 21600, 22: (v) => v * 100000 / 21600, 23: (v) => v * 100000 / 21600, 65: (v) => (21600 - v) * 100000 / 21600, 84: (v) => v * 100000 / 21600 };
  const isLineSpt = (t) => t === 20 || (t >= 32 && t <= 40);

  // ───────────── 본 변환 ─────────────
  async function ppt2pptx(input) {
    const u8 = input instanceof Uint8Array ? input : new Uint8Array(input);
    if (!G.XLSX || !G.XLSX.CFB) fail("복합 문서 읽기 도구(XLSX.CFB)가 없습니다.");
    if (!G.JSZip) fail("zip 도구(JSZip)가 없습니다.");
    if (u8.length >= 4 && u8[0] === 0x50 && u8[1] === 0x4B) fail("이 파일은 옛 .ppt 가 아니라 .pptx(zip) 형식입니다. 확장자를 .pptx 로 바꿔 여세요.");
    let cfb;
    try { cfb = G.XLSX.CFB.read(u8, { type: "array" }); } catch (e) { fail("PowerPoint 97–2003(.ppt) 파일이 아니거나 깨졌습니다: " + (e && e.message || e)); }
    const stream = (name) => { const f = G.XLSX.CFB.find(cfb, name); return f && f.content ? (f.content instanceof Uint8Array ? f.content : new Uint8Array(f.content)) : null; };
    const W = new Set(); const warn = (m) => W.add(m);
    if (stream("EncryptedSummary") || stream("EncryptionInfo") || stream("EncryptedPackage")) fail("암호가 걸린 PowerPoint 파일은 열 수 없습니다. PowerPoint 에서 암호를 푼 뒤 다시 여세요.");
    const docBytes = stream("PowerPoint Document");
    if (!docBytes) { if (stream("PP40") || stream("Header")) fail("PowerPoint 95 이하로 만든 옛 형식이라 열 수 없습니다. PowerPoint 97 이후 형식으로 다시 저장해 여세요."); fail("PowerPoint 문서가 아닙니다(‘PowerPoint Document’ 스트림이 없음)."); }
    const R = reader(docBytes);
    const picBytes = stream("Pictures"), PR = picBytes ? reader(picBytes) : null;

    // Current User → UserEditAtom 사슬 → 영구 객체 목록
    let editOff = -1;
    const cu = stream("Current User");
    if (cu && cu.length >= 24) {
      const C = reader(cu); const token = C.U32(12);
      if (token === 0xF3D1C4DF) fail("암호가 걸린 PowerPoint 파일은 열 수 없습니다. PowerPoint 에서 암호를 푼 뒤 다시 여세요.");
      if (token === 0xE391C05F) editOff = C.U32(16);
      const ver = C.U16(22); if (token === 0xE391C05F && ver && ver !== 0x3F4) fail("PowerPoint 95 이하로 만든 옛 형식이라 열 수 없습니다. PowerPoint 97 이후 형식으로 다시 저장해 여세요.");
    }
    const isEdit = (o) => { const h = R.hdr(o); return h && h.type === 0xFF5 && h.len >= 28; };
    if (!isEdit(editOff)) { editOff = -1; for (const h of R.list(0, R.n)) if (h.type === 0xFF5) editOff = h.at; }
    if (editOff < 0) fail("PowerPoint 97–2003 문서 구조(UserEditAtom)를 찾을 수 없습니다. PowerPoint 95 이하 형식이거나 파일이 깨졌습니다.");
    const edits = []; const seen = new Set();
    for (let o = editOff; isEdit(o) && !seen.has(o); ) { seen.add(o); const h = R.hdr(o); edits.push(h); const last = R.U32(h.off + 8); if (!last) break; o = last; }
    const top = edits[0];
    if (top.len >= 32 && R.U32(top.off + 28)) fail("암호가 걸린 PowerPoint 파일은 열 수 없습니다. PowerPoint 에서 암호를 푼 뒤 다시 여세요.");
    const persist = new Map();
    for (const ed of edits.slice().reverse()) {
      const pd = R.hdr(R.U32(ed.off + 12)); if (!pd || pd.type !== 0x1772) continue;
      for (let o = pd.off; o + 4 <= pd.end; ) { const w = R.U32(o); o += 4; const id = w & 0xFFFFF, cnt = w >>> 20; for (let i = 0; i < cnt && o + 4 <= pd.end; i++, o += 4) persist.set(id + i, R.U32(o)); }
    }
    const recOf = (pid) => (persist.has(pid) ? R.hdr(persist.get(pid)) : null);
    const doc = recOf(R.U32(top.off + 16));
    if (!doc || doc.type !== 0x3E8) fail("PowerPoint 문서 본체(DocumentContainer)를 찾을 수 없습니다. 파일이 깨졌거나 지원하지 않는 형식입니다.");
    for (const k of R.kids(doc)) if (k.type === 0x3F2) { /* environment */ }
    if (R.deep(doc, 0x2F14)) fail("암호가 걸린 PowerPoint 파일은 열 수 없습니다. PowerPoint 에서 암호를 푼 뒤 다시 여세요.");

    // DocumentAtom
    const da = R.find(doc, 0x3E9);
    const slideW = da ? R.I32(da.off) : 5760, slideH = da ? R.I32(da.off + 4) : 4320;
    const notesW = da ? R.I32(da.off + 8) : 4320, notesH = da ? R.I32(da.off + 12) : 5760;
    const omitTitlePlace = da ? !!R.U8(da.off + 35) : false;

    // 글꼴 모음
    const env = R.find(doc, 0x3F2);
    const fonts = [];
    const fc = env && R.find(env, 0x7D5);
    for (const f of R.all(fc, 0xFB7)) { let name = R.utf16(f.off, 64); const z = name.indexOf("\0"); if (z >= 0) name = name.slice(0, z); fonts[f.inst] = { name, charset: R.U8(f.off + 64), pitch: R.U8(f.off + 67) }; }
    const cjkFont = fonts.find((f) => f && ([129, 130, 128, 134, 136].includes(f.charset) || CJK.test(f.name)));
    const fontName = (i) => (i != null && fonts[i] ? fonts[i].name : null);
    // 문서 기본 글 서식
    let defCF = {}, defPF = {};
    const dcf = env && R.find(env, 0xFA4); if (dcf) defCF = readCF(R, dcf.off).cf;
    const dpf = env && R.find(env, 0xFA5); if (dpf) defPF = readPF(R, dpf.off + 6, R.U32(dpf.off + 2)).pf;
    const envStyles = {}; for (const s of R.all(env, 0xFA3)) envStyles[s.inst] = readMasterStyle(R, s);

    // 그림 저장소(BStore)
    const blips = []; // pib(1부터) → {ext, data} | null
    const dgg = R.find(doc, 0x40B), dggc = dgg && R.find(dgg, 0xF000), bst = dggc && R.find(dggc, 0xF001);
    const readBlip = (RR, h) => {
      if (!h || h.type < 0xF018 || h.type > 0xF117) return null;
      const two = h.inst & 1, uid = 16 * (two ? 2 : 1); let o = h.off + uid;
      const meta = { 0xF01A: "emf", 0xF01B: "wmf", 0xF01C: "pict" }[h.type];
      if (meta) {
        const rc = { l: RR.I32(o + 4), t: RR.I32(o + 8), r: RR.I32(o + 12), b: RR.I32(o + 16) }, cx = RR.I32(o + 20), cy = RR.I32(o + 24), comp = RR.U8(o + 32);
        let data = RR.bytes(o + 34, h.end - (o + 34));
        if (comp === 0) { try { data = G.pako.inflate(data); } catch (e) { try { data = G.pako.inflateRaw(data); } catch (e2) { warn("압축된 그림 하나를 풀지 못해 뺐습니다."); return null; } } }
        if (meta === "pict") { warn("Mac PICT 그림은 옮기지 못해 뺐습니다."); return null; }
        if (meta === "wmf" && !(data[0] === 0xD7 && data[1] === 0xCD && data[2] === 0xC6 && data[3] === 0x9A)) {
          const w = rc.r - rc.l, hh = rc.b - rc.t; let inch = cx > 0 && w > 0 ? Math.round(w / (cx / 914400)) : 1440; if (!(inch > 0 && inch < 65536)) inch = 1440;
          const ph = new Uint8Array(22), pdv = new DataView(ph.buffer);
          pdv.setUint32(0, 0x9AC6CDD7, true); pdv.setInt16(6, rc.l, true); pdv.setInt16(8, rc.t, true); pdv.setInt16(10, rc.r, true); pdv.setInt16(12, rc.b, true); pdv.setUint16(14, inch, true);
          let x = 0; for (let i = 0; i < 20; i += 2) x ^= pdv.getUint16(i, true); pdv.setUint16(20, x, true);
          const out = new Uint8Array(22 + data.length); out.set(ph); out.set(data, 22); data = out; void hh;
        }
        return { ext: meta, data };
      }
      o += 1; const data = RR.bytes(o, h.end - o);
      switch (h.type) {
        case 0xF01D: case 0xF02A: return { ext: "jpeg", data };
        case 0xF01E: return { ext: "png", data };
        case 0xF029: return { ext: "tiff", data };
        case 0xF01F: { // DIB → BMP
          const d = reader(data); const bi = d.U32(0), bits = d.U16(14), compn = d.U32(16), used = d.U32(32);
          const pal = (used || (bits <= 8 ? 1 << bits : 0)) * 4 + (compn === 3 ? 12 : 0);
          const out = new Uint8Array(14 + data.length), od = new DataView(out.buffer);
          out[0] = 0x42; out[1] = 0x4D; od.setUint32(2, out.length, true); od.setUint32(10, 14 + bi + pal, true); out.set(data, 14);
          return { ext: "bmp", data: out };
        }
      }
      return null;
    };
    for (const f of R.all(bst, 0xF007)) {
      const cbName = R.U8(f.off + 33), fo = R.U32(f.off + 28); let b = null;
      if (f.len > 36 + cbName) b = readBlip(R, R.hdr(f.off + 36 + cbName));
      else if (PR && fo !== 0xFFFFFFFF) b = readBlip(PR, PR.hdr(fo));
      blips.push(b);
    }

    // 슬라이드 목록(SlideListWithText)
    const slwt = { 0: [], 1: [], 2: [] };
    for (const l of R.all(doc, 0xFF0)) {
      let cur = null, recs = [];
      const flush = () => { if (cur) cur.texts = splitTextGroups(R, recs); };
      for (const k of R.kids(l)) {
        if (k.type === 0x3F3) { flush(); cur = { pid: R.U32(k.off), slideId: R.U32(k.off + 12), texts: [] }; recs = []; (slwt[l.inst] || (slwt[l.inst] = [])).push(cur); }
        else recs.push(k);
      }
      flush();
    }
    // 하이퍼링크
    const links = new Map();
    const exl = R.find(doc, 0x409);
    for (const h of R.all(exl, 0xFD7)) {
      const a = R.find(h, 0xFD3); if (!a) continue; const id = R.U32(a.off); const s = {};
      for (const c of R.all(h, 0xFBA)) s[c.inst] = R.utf16(c.off, c.len);
      links.set(id, { friendly: s[0] || "", target: s[1] || "", location: s[3] || "" });
    }
    if (exl && R.all(exl, 0xFCC).length) warn("OLE 개체(차트·표 계산 등)는 미리보기 그림으로만 옮겼습니다.");
    if (exl && (R.all(exl, 0x1006).length || R.all(exl, 0x1007).length || R.all(exl, 0x100E).length || R.all(exl, 0x100F).length || R.all(exl, 0x1010).length)) warn("소리·동영상은 옮기지 못했습니다.");
    // 머리글/바닥글(문서 단위)
    const readHF = (c) => { if (!c) return null; const a = R.find(c, 0xFDA); const s = {}; for (const x of R.all(c, 0xFBA)) s[x.inst] = R.utf16(x.off, x.len); return { fmt: a ? R.U16(a.off) : 0, flags: a ? R.U16(a.off + 2) : 0, userDate: s[0] || "", header: s[1] || "", footer: s[2] || "" }; };
    const docHF = readHF(R.all(doc, 0xFD9).find((c) => c.inst === 3));

    // ── 마스터 ──
    const masterById = new Map(); // slideId → info
    for (const m of slwt[1]) { const rec = recOf(m.pid); if (rec) masterById.set(m.slideId, { slideId: m.slideId, rec, texts: m.texts }); }
    const schemeOf = (rec) => { const c = R.find(rec, 0x7F0, 1) || R.all(rec, 0x7F0).find((x) => x.len === 32); if (!c) return null; const a = []; for (let i = 0; i < 8; i++) a.push({ r: R.U8(c.off + i * 4), g: R.U8(c.off + i * 4 + 1), b: R.U8(c.off + i * 4 + 2) }); return a; };
    const slideAtom = (rec) => { const a = R.find(rec, 0x3EF); if (!a) return { geom: 1, master: 0, notes: 0, flags: 7 }; return { geom: R.I32(a.off), ph: Array.from(R.bytes(a.off + 4, 8)), master: R.U32(a.off + 12), notes: R.U32(a.off + 16), flags: R.U16(a.off + 20) }; };
    const DEF_SCHEME = [{ r: 255, g: 255, b: 255 }, { r: 0, g: 0, b: 0 }, { r: 128, g: 128, b: 128 }, { r: 0, g: 0, b: 0 }, { r: 187, g: 224, b: 227 }, { r: 51, g: 51, b: 153 }, { r: 0, g: 153, b: 153 }, { r: 153, g: 204, b: 0 }];
    function masterInfo(id, depth = 0) {
      const m = masterById.get(id); if (!m) return null; if (m.ready) return m;
      const sa = slideAtom(m.rec); m.atom = sa; m.isTitle = m.rec.type === 0x3EE;
      m.parent = m.isTitle && depth < 4 ? masterInfo(sa.master, depth + 1) : null;
      m.scheme = schemeOf(m.rec) || (m.parent && m.parent.scheme) || DEF_SCHEME;
      const own = {}; for (const s of R.all(m.rec, 0xFA3)) own[s.inst] = readMasterStyle(R, s);
      const base = m.parent ? m.parent.rawStyles : envStyles;
      m.rawStyles = Object.assign({}, base, own);
      m.styles = buildStyles(m.rawStyles);
      m.ready = true; return m;
    }
    function buildStyles(raw) {
      const S = {}; const PARENT = { 5: 1, 7: 1, 8: 1, 6: 0 };
      const get = (t) => { if (S[t]) return S[t]; const out = []; const own = raw[t] || (t === 4 ? envStyles[4] : null) || [];
        for (let l = 0; l < 5; l++) { const prev = l ? out[l - 1] : PARENT[t] != null ? get(PARENT[t])[0] : { pf: defPF, cf: defCF }; const par = PARENT[t] != null && l ? get(PARENT[t])[l] : null;
          const o = own[l] || {}; out[l] = { pf: merge(prev.pf, par && par.pf, o.pf), cf: merge(prev.cf, par && par.cf, o.cf) }; }
        return (S[t] = out); };
      for (const t of [0, 1, 2, 3, 4, 5, 6, 7, 8]) get(t);
      return S;
    }

    // ── 슬라이드 · 노트 목록 ──
    const notesById = new Map(); for (const n of slwt[2]) notesById.set(n.slideId, n);
    const slides = [];
    for (const s of slwt[0]) { const rec = recOf(s.pid); if (!rec || rec.type !== 0x3EE) { warn("깨진 슬라이드 하나를 건너뛰었습니다."); continue; } slides.push({ slideId: s.slideId, rec, texts: s.texts, atom: slideAtom(rec) }); }
    if (!slides.length) warn("슬라이드가 하나도 없습니다.");

    // ── 쓸 마스터 정하기 ──
    const usedMasters = [];
    const firstMasterId = slwt[1].find((m) => masterById.get(m.slideId) && masterById.get(m.slideId).rec.type === 0x3F8);
    for (const s of slides) {
      let m = masterInfo(s.atom.master);
      if (!m) m = firstMasterId ? masterInfo(firstMasterId.slideId) : null;
      if (!m) { const any = slwt[1][0]; m = any ? masterInfo(any.slideId) : null; }
      if (!m) { m = { slideId: -1, rec: null, texts: [], atom: { geom: 0, flags: 0 }, scheme: DEF_SCHEME, rawStyles: envStyles, styles: buildStyles(envStyles), ready: true }; masterById.set(-1, m); }
      s.master = m; if (!usedMasters.includes(m)) usedMasters.push(m);
    }
    if (!usedMasters.length) { const any = slwt[1][0]; const m = any && masterInfo(any.slideId); usedMasters.push(m || { slideId: -1, rec: null, texts: [], atom: { geom: 0, flags: 0 }, scheme: DEF_SCHEME, rawStyles: envStyles, styles: buildStyles(envStyles), ready: true }); }

    // ───────────── pptx 꾸러미 ─────────────
    const zip = new G.JSZip();
    const overrides = [], defaults = new Map([["rels", "application/vnd.openxmlformats-package.relationships+xml"], ["xml", "application/xml"]]);
    const put = (p, s, ct) => { zip.file(p, s); if (ct) overrides.push([p, ct]); };
    const relsXml = (list) => HEAD + `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">${list.map((r) => `<Relationship Id="${r.id}" Type="${r.type}" Target="${esc(r.target)}"${r.ext ? ' TargetMode="External"' : ""}/>`).join("")}</Relationships>`;
    const relsPath = (p) => p.replace(/([^/]+)$/, "_rels/$1.rels");
    const media = new Map(); let mediaN = 0;
    const MIME = { png: "image/png", jpeg: "image/jpeg", emf: "image/x-emf", wmf: "image/x-wmf", bmp: "image/bmp", tiff: "image/tiff", gif: "image/gif" };
    const mediaFor = (pib) => {
      if (media.has(pib)) return media.get(pib);
      const b = blips[pib - 1]; if (!b) { media.set(pib, null); return null; }
      const name = `image${++mediaN}.${b.ext}`; zip.file("ppt/media/" + name, b.data); defaults.set(b.ext, MIME[b.ext]); media.set(pib, name); return name;
    };
    const slideIndexById = new Map(slides.map((s, i) => [s.slideId, i]));
    let fldSeq = 0;
    const fldId = () => { const n = (++fldSeq).toString(16).toUpperCase().padStart(12, "0"); return `{B6F15528-21DE-4FAA-801E-${n}}`; };

    // ───────────── 한 부분(슬라이드·마스터·노트) 만들기 문맥 ─────────────
    function partCtx(kind, scheme, styles) {
      const rels = []; let rid = 0, sid = 1;
      const C = { kind, scheme, styles, rels, hf: null, slideNo: 0,
        rel(type, target, ext) { const f = rels.find((r) => r.type === type && r.target === target && !!r.ext === !!ext); if (f) return f.id; const id = "rId" + ++rid; rels.push({ id, type, target, ext }); return id; },
        nextId: () => ++sid };
      return C;
    }
    // 색 풀기(OfficeArtCOLORREF)
    function colorRef(v, P, C, depth = 0) {
      const r = v & 0xFF, g = (v >>> 8) & 0xFF, b = (v >>> 16) & 0xFF, fl = (v >>> 24) & 0xFF;
      if (fl & 0x08) return C.scheme[r] || null;
      if (fl & 0x10) {
        const idx = v & 0xFF, mod = (v >>> 8) & 0xF, par = b; let base = null;
        if (depth > 3) return null;
        const pick = (pid, def) => colorRef(pv(P, pid, def), P, C, depth + 1);
        if (idx === 0xF0) base = pick(0x181, 0xFFFFFF); else if (idx === 0xF1 || idx === 0xF7) base = pick(boolProp(P, 0x1FF, 8, true) && idx === 0xF1 ? 0x1C0 : 0x181, 0); else if (idx === 0xF2) base = pick(0x1C0, 0); else if (idx === 0xF3) base = pick(0x201, 0x808080); else if (idx === 0xF5) base = pick(0x183, 0xFFFFFF); else if (idx === 0xF6) base = pick(0x1C3, 0xFFFFFF);
        else if (idx < 8 && C.scheme[idx]) base = C.scheme[idx];
        if (!base) return null;
        const f = par / 255; const m = (fn) => ({ r: clamp(Math.round(fn(base.r)), 0, 255), g: clamp(Math.round(fn(base.g)), 0, 255), b: clamp(Math.round(fn(base.b)), 0, 255) });
        switch (mod) { case 1: return m((c) => c * f); case 2: return m((c) => 255 - (255 - c) * f); case 3: return m((c) => c + par); case 4: return m((c) => c - par); case 5: return m((c) => par - c); case 6: return m((c) => (c < par ? 0 : 255)); default: return base; }
      }
      return { r, g, b };
    }
    const clrXml = (c, alpha) => (c ? `<a:srgbClr val="${hex(c)}">${alpha != null && alpha < 1 ? `<a:alpha val="${Math.round(clamp(alpha, 0, 1) * 100000)}"/>` : ""}</a:srgbClr>` : `<a:srgbClr val="000000"/>`);
    const tcolor = (ci, C) => (!ci ? null : ci.scheme != null ? C.scheme[ci.scheme] : ci);

    // 채우기
    function fillXml(P, C, o = {}) {
      const filled = boolProp(P, 0x1BF, 0x10, o.defFilled !== undefined ? o.defFilled : true);
      if (!filled) return "<a:noFill/>";
      const type = pv(P, 0x180, 0), col = colorRef(pv(P, 0x181, 0xFFFFFF), P, C), op = P[0x182] ? fix16(P[0x182].v) : 1;
      const back = colorRef(pv(P, 0x183, 0xFFFFFF), P, C), bop = P[0x184] ? fix16(P[0x184].v) : 1;
      if (type === 0) return `<a:solidFill>${clrXml(col, op)}</a:solidFill>`;
      if (type === 1) { warn("무늬 채우기는 단색으로 바꿨습니다."); return `<a:solidFill>${clrXml(col, op)}</a:solidFill>`; }
      if (type === 2 || type === 3) {
        const pib = P[0x186] && !P[0x186].complex ? P[0x186].v : 0; const name = pib ? mediaFor(pib) : null;
        if (!name) return `<a:solidFill>${clrXml(col, op)}</a:solidFill>`;
        const id = C.rel(RT("image"), "../media/" + name);
        return `<a:blipFill dpi="0" rotWithShape="1"><a:blip r:embed="${id}"/><a:srcRect/>${type === 2 ? '<a:tile tx="0" ty="0" sx="100000" sy="100000" flip="none" algn="tl"/>' : "<a:stretch><a:fillRect/></a:stretch>"}</a:blipFill>`;
      }
      if (type === 9) return o.bg ? `<a:solidFill>${clrXml(o.bg)}</a:solidFill>` : "<a:noFill/>";
      // 그러데이션
      let stops = null;
      const sc = P[0x197];
      if (sc && sc.data && sc.data.length > 6) {
        const d = reader(sc.data); const n = d.U16(0), cb = d.U16(4) === 0xFFF0 ? 4 : d.U16(4) || 8; stops = [];
        for (let i = 0; i < n && 6 + i * cb + 8 <= sc.data.length; i++) { const c = colorRef(d.U32(6 + i * 8), P, C); const pos = fix16(d.I32(6 + i * 8 + 4)); stops.push({ c, a: op + (bop - op) * pos, pos }); }
      }
      if (!stops || stops.length < 2) {
        const focus = clamp(pv(P, 0x18C, 0) | 0, -100, 100);
        const a = { c: col, a: op }, z = { c: back, a: bop };
        if (focus === 0) stops = [{ ...a, pos: 0 }, { ...z, pos: 1 }];
        else if (focus === 100 || focus === -100) stops = [{ ...z, pos: 0 }, { ...a, pos: 1 }];
        else { const f = Math.abs(focus) / 100; stops = focus > 0 ? [{ ...a, pos: 0 }, { ...z, pos: f }, { ...a, pos: 1 }] : [{ ...z, pos: 0 }, { ...a, pos: f }, { ...z, pos: 1 }]; }
      }
      const gs = stops.map((s) => `<a:gs pos="${Math.round(clamp(s.pos, 0, 1) * 100000)}">${clrXml(s.c, s.a)}</a:gs>`).join("");
      if (type === 5 || type === 6) { // 가운데에서 퍼지는 그러데이션(shadeCenter · shadeShape)
        const fr = (pid) => (P[pid] ? clamp(Math.round(fix16(P[pid].v) * 100000), 0, 100000) : 0);
        const l = fr(0x18D), t = fr(0x18E), r = 100000 - (P[0x18F] ? fr(0x18F) : 0), b = 100000 - (P[0x190] ? fr(0x190) : 0);
        const rect = type === 5 && (P[0x18D] || P[0x18E] || P[0x18F] || P[0x190]) ? `<a:fillToRect l="${l}" t="${t}" r="${r}" b="${b}"/>` : '<a:fillToRect l="50000" t="50000" r="50000" b="50000"/>';
        return `<a:gradFill rotWithShape="1"><a:gsLst>${gs}</a:gsLst><a:path path="${type === 6 ? "shape" : "rect"}">${rect}</a:path></a:gradFill>`;
      }
      const ang = fix16(pv(P, 0x18B, 0));
      const deg = (((90 - ang) % 360) + 360) % 360;
      return `<a:gradFill rotWithShape="1"><a:gsLst>${gs}</a:gsLst><a:lin ang="${Math.round(deg * 60000) % 21600000}" scaled="0"/></a:gradFill>`;
    }
    // 선
    const DASH = { 1: "sysDash", 2: "sysDot", 3: "sysDashDot", 4: "sysDashDotDot", 5: "dot", 6: "dash", 7: "lgDash", 8: "dashDot", 9: "lgDashDot", 10: "lgDashDotDot" };
    const ARROW = { 1: "triangle", 2: "stealth", 3: "diamond", 4: "oval", 5: "arrow" };
    function lineXml(P, C, o = {}, tag = "a:ln") {
      const on = boolProp(P, 0x1FF, 8, o.defLine !== undefined ? o.defLine : true);
      if (!on) return `<${tag}><a:noFill/></${tag}>`;
      const w = pv(P, 0x1CB, 9525), col = colorRef(pv(P, 0x1C0, 0), P, C), op = P[0x1C1] ? fix16(P[0x1C1].v) : 1;
      const cap = { 0: "rnd", 1: "sq", 2: "flat" }[pv(P, 0x1D7, 2)] || "flat";
      let s = `<${tag} w="${Math.max(0, Math.round(w))}" cap="${cap}"><a:solidFill>${clrXml(col, op)}</a:solidFill>`;
      const d = DASH[pv(P, 0x1CE, 0)]; s += `<a:prstDash val="${d || "solid"}"/>`;
      const j = pv(P, 0x1D6, 2); s += j === 0 ? "<a:bevel/>" : j === 1 ? '<a:miter lim="800000"/>' : "<a:round/>";
      if (tag === "a:ln") {
        const W3 = ["sm", "med", "lg"];
        const hs = ARROW[pv(P, 0x1D0, 0)], te = ARROW[pv(P, 0x1D1, 0)];
        if (hs) s += `<a:headEnd type="${hs}" w="${W3[pv(P, 0x1D2, 1)] || "med"}" len="${W3[pv(P, 0x1D3, 1)] || "med"}"/>`;
        if (te) s += `<a:tailEnd type="${te}" w="${W3[pv(P, 0x1D4, 1)] || "med"}" len="${W3[pv(P, 0x1D5, 1)] || "med"}"/>`;
      }
      return s + `</${tag}>`;
    }
    function effectXml(P, C) {
      if (!boolProp(P, 0x23F, 2, false)) return "";
      const col = colorRef(pv(P, 0x201, 0x808080), P, C), op = P[0x204] ? fix16(P[0x204].v) : 1;
      const dx = pv(P, 0x205, 25400) | 0, dy = pv(P, 0x206, 25400) | 0;
      const dist = Math.round(Math.hypot(dx, dy)), dir = Math.round(((Math.atan2(dy, dx) * 180 / Math.PI + 360) % 360) * 60000) % 21600000;
      return `<a:effectLst><a:outerShdw dist="${dist}" dir="${dir}" algn="ctr" rotWithShape="0">${clrXml(col, op)}</a:outerShdw></a:effectLst>`;
    }

    // 모양 수식(pGuides) 계산 — [MS-ODRAW] 2.2.? MSOSG: 연산 13비트 + 인자1~3 특수값 표시
    function evalGuides(P, gl, gt, gr, gb) {
      const gp = P[0x156]; const out = [];
      if (!gp || !gp.data || gp.data.length < 6) return out;
      const d = reader(gp.data); const n = d.U16(0), cb = d.U16(4) || 8;
      const adj = (i) => (P[0x147 + i] ? P[0x147 + i].v | 0 : 0);
      const lw = pv(P, 0x1CB, 9525);
      const special = (v) => {
        if (v >= 0x400 && v < 0x480) return out[v - 0x400] || 0;
        if (v >= 0x147 && v <= 0x150) return adj(v - 0x147);
        switch (v) { case 0x140: return (gl + gr) / 2; case 0x141: return (gt + gb) / 2; case 0x142: return gr - gl; case 0x143: return gb - gt; case 0x4F7: return lw; case 0x4F8: return (gl + gr) / 2; case 0x4F9: return (gt + gb) / 2; case 0x4FA: return gr - gl; case 0x4FB: return gb - gt; }
        return 0;
      };
      const D = Math.PI / 180;
      for (let i = 0; i < n && 6 + i * cb + 8 <= gp.data.length; i++) {
        const o = 6 + i * cb, sgf = d.U16(o); const op = sgf & 0x1FFF;
        const a = sgf & 0x2000 ? special(d.U16(o + 2)) : d.I16(o + 2), b = sgf & 0x4000 ? special(d.U16(o + 4)) : d.I16(o + 4), c = sgf & 0x8000 ? special(d.U16(o + 6)) : d.I16(o + 6);
        let r = 0;
        switch (op) {
          case 0: r = a + b - c; break; case 1: r = c ? (a * b) / c : 0; break; case 2: r = (a + b) / 2; break; case 3: r = Math.abs(a); break; case 4: r = Math.min(a, b); break; case 5: r = Math.max(a, b); break;
          case 6: r = a > 0 ? b : c; break; case 7: r = Math.sqrt(a * a + b * b + c * c); break; case 8: r = Math.atan2(b, a) / D * 65536; break; case 9: r = a * Math.sin(b / 65536 * D); break; case 10: r = a * Math.cos(b / 65536 * D); break;
          case 11: r = a * Math.cos(Math.atan2(c, b)); break; case 12: r = a * Math.sin(Math.atan2(c, b)); break; case 13: r = Math.sqrt(Math.max(0, a)); break; case 14: r = a + b * 65536 - c * 65536; break;
          case 15: r = b ? c * Math.sqrt(Math.max(0, 1 - (a / b) * (a / b))) : 0; break; case 16: r = a * Math.tan(b / 65536 * D); break; default: r = 0;
        }
        out.push(isFinite(r) ? r : 0);
      }
      return out;
    }
    // 사용자 정의 모양(pVertices · pSegmentInfo)
    function custGeomXml(P, w, h) {
      const vp = P[0x145]; if (!vp || !vp.data) return null;
      const arr = (d) => { const r = reader(d); const n = r.U16(0); let cb = r.U16(4); const half = cb === 0xFFF0; if (half) cb = 4; return { r, n, cb, half }; };
      const V = arr(vp.data), raw = [];
      for (let i = 0; i < V.n; i++) { const o = 6 + i * V.cb; if (o + V.cb > vp.data.length) break; raw.push(V.cb === 8 ? [V.r.U32(o), V.r.U32(o + 4)] : [V.r.U16(o), V.r.U16(o + 2)]); }
      if (!raw.length) return null;
      let gl = pv(P, 0x140, 0) | 0, gt = pv(P, 0x141, 0) | 0, gr = pv(P, 0x142, 21600) | 0, gb = pv(P, 0x143, 21600) | 0;
      // 수식(pGuides): 꼭짓점 값이 0x80000000|n 이면 n 번째 수식 결과
      const guides = evalGuides(P, gl, gt, gr, gb);
      const val = (v, wide) => { if (wide ? v >= 0x80000000 && v < 0x80000400 : v >= 0xFFF0 && false) return guides[v & 0x3FF] || 0; return wide ? v | 0 : (v << 16) >> 16; };
      const pts = raw.map(([x, y]) => [val(x, V.cb === 8), val(y, V.cb === 8)]);
      if (pts.some((q) => !isFinite(q[0]) || !isFinite(q[1]))) return null;
      if (gr - gl <= 0 || gb - gt <= 0) { gl = Math.min(0, ...pts.map((q) => q[0])); gt = Math.min(0, ...pts.map((q) => q[1])); gr = Math.max(...pts.map((q) => q[0])); gb = Math.max(...pts.map((q) => q[1])); }
      const pw = Math.max(1, Math.round(gr - gl)), ph = Math.max(1, Math.round(gb - gt));
      const pt = (p) => `<a:pt x="${clamp(Math.round(p[0] - gl), -2e9, 2e9)}" y="${clamp(Math.round(p[1] - gt), -2e9, 2e9)}"/>`;
      const paths = []; let cur = null, k = 0; const open = () => { cur = { d: "", fill: true, line: true }; paths.push(cur); };
      const take = () => pts[k++] || pts[pts.length - 1];
      const sp = P[0x146];
      if (sp && sp.data) {
        const S = arr(sp.data); const cb = S.cb || 2;
        for (let i = 0; i < S.n; i++) {
          const v = cb === 4 ? S.r.U32(6 + i * 4) : S.r.U16(6 + i * 2); const t = (v >> 13) & 7;
          if (t === 2) { open(); cur.d += `<a:moveTo>${pt(take())}</a:moveTo>`; }
          else if (t === 0) { if (!cur) open(); const n = v & 0x1FFF || 1; for (let j = 0; j < n; j++) cur.d += `<a:lnTo>${pt(take())}</a:lnTo>`; }
          else if (t === 1) { if (!cur) open(); const n = v & 0x1FFF || 1; for (let j = 0; j < n; j++) cur.d += `<a:cubicBezTo>${pt(take())}${pt(take())}${pt(take())}</a:cubicBezTo>`; }
          else if (t === 3) { if (cur) cur.d += "<a:close/>"; }
          else if (t === 4) { /* 끝 */ }
          else if (t === 5) {
            const code = (v >> 8) & 0x1F, n = v & 0xFF;
            if (code === 10) { if (cur) cur.fill = false; } else if (code === 11) { if (cur) cur.line = false; }
            else if (n) { if (!cur) open(); warn("곡선 일부(호·타원 조각)는 직선으로 근사했습니다."); let last = null; for (let j = 0; j < n; j++) last = take(); if (last) cur.d += `<a:lnTo>${pt(last)}</a:lnTo>`; }
          }
        }
      } else {
        open(); cur.d += `<a:moveTo>${pt(pts[0])}</a:moveTo>`; for (let i = 1; i < pts.length; i++) cur.d += `<a:lnTo>${pt(pts[i])}</a:lnTo>`; if (pv(P, 0x144, 1) & 1) cur.d += "<a:close/>";
      }
      const body = paths.filter((p) => p.d.startsWith("<a:moveTo>") || p.d).map((p) => `<a:path w="${pw}" h="${ph}"${p.fill ? "" : ' fill="none"'}${p.line ? "" : ' stroke="0"'}>${p.d.startsWith("<a:moveTo>") ? p.d : `<a:moveTo>${pt(pts[0])}</a:moveTo>` + p.d}</a:path>`).join("");
      if (!body) return null; void w; void h;
      if (sp && sp.data && k < pts.length) return null; // 꼭짓점이 남으면 구간 정보가 이상한 것 — 사각형으로 둔다
      return `<a:custGeom><a:avLst/><a:gdLst/><a:ahLst/><a:cxnLst/><a:rect l="l" t="t" r="r" b="b"/><a:pathLst>${body}</a:pathLst></a:custGeom>`;
    }

    // ───────────── 글 → a:p ─────────────
    const ALIGN = ["l", "ctr", "r", "just", "dist", "thaiDist", "justLow"];
    function linkAttr(L, C) {
      if (!L) return "";
      if (L.action === 3) { const j = { 1: "nextslide", 2: "previousslide", 3: "firstslide", 4: "lastslide", 5: "lastslideviewed", 6: "endshow" }[L.jump]; return j ? `<a:hlinkClick r:id="" action="ppaction://hlinkshowjump?jump=${j}"/>` : ""; }
      if (L.action !== 4) return "";
      const h = links.get(L.hl); if (!h) return "";
      let m = /^(\d+),(\d+),/.exec(h.location) || null; let idx = null;
      if (m && slideIndexById.has(+m[1])) idx = slideIndexById.get(+m[1]); else if (m) idx = +m[2] - 1;
      if (idx == null && !h.target) { const q = /slide(\d+)\.xml$/i.exec(h.friendly); if (q) idx = +q[1] - 1; }
      if (idx == null) { const q = /^slide(\d+)\.xml$/i.exec(h.target); if (q) idx = +q[1] - 1; }
      if (idx != null && idx >= 0 && idx < slides.length && C.kind === "slide") return `<a:hlinkClick r:id="${C.rel(RT("slide"), `slide${idx + 1}.xml`)}" action="ppaction://hlinksldjump"/>`;
      if (h.target) return `<a:hlinkClick r:id="${C.rel(RT("hyperlink"), h.target, true)}"/>`;
      return "";
    }
    function textXml(g, C, o = {}) {
      const st = C.styles || {};
      const typeStyle = st[g.type] || st[4] || [];
      const text = g.text || "";
      const pfs = (g.style && g.style.pfs.length ? g.style.pfs : [{ count: text.length + 1, lvl: 0, pf: {} }]);
      const cfs = (g.style && g.style.cfs.length ? g.style.cfs : [{ count: text.length + 1, cf: {} }]);
      // 글자 i → cf 번호
      const cfAt = new Int32Array(text.length + 1); { let i = 0; cfs.forEach((r, k) => { for (let j = 0; j < r.count && i <= text.length; j++) cfAt[i++] = k; }); while (i <= text.length) cfAt[i++] = cfs.length - 1; }
      const pfList = []; { let i = 0; for (const r of pfs) { pfList.push({ s: i, e: i + r.count, r }); i += r.count; } }
      const pfFor = (pos) => (pfList.find((p) => pos >= p.s && pos < p.e) || pfList[pfList.length - 1]).r;
      const fieldAt = new Map(g.fields.map((f) => [f.pos, f]));
      const linkAt = (i) => g.links.find((l) => i >= l.s && i < l.e);
      const paras = []; let ps = 0;
      for (let i = 0; i <= text.length; i++) { if (i === text.length || text[i] === "\r") { paras.push([ps, i]); ps = i + 1; } }
      let out = "";
      let mlIdx = 0, mlPos = 0;
      const masterLvl = (pos) => { if (!g.masterLvls) return null; while (mlIdx < g.masterLvls.length && pos >= mlPos + g.masterLvls[mlIdx].count) { mlPos += g.masterLvls[mlIdx].count; mlIdx++; } return g.masterLvls[mlIdx] ? g.masterLvls[mlIdx].lvl : null; };
      for (const [s, e] of paras) {
        const pr = pfFor(s); let lvl = pr.lvl; const ml = masterLvl(s); if (ml != null && !(g.style && g.style.pfs.length)) lvl = ml; lvl = clamp(lvl | 0, 0, 4);
        const base = typeStyle[lvl] || { pf: defPF, cf: defCF };
        const rl = g.ruler ? { leftMargin: g.ruler.lm[lvl], indent: g.ruler.ind[lvl] } : null;
        const pf = merge(base.pf, rl, pr.pf);
        const cf0 = merge(base.cf, cfs[cfAt[s]] && cfs[cfAt[s]].cf);
        // 문단 속성
        let pa = ` lvl="${lvl}"`;
        if (pf.leftMargin != null) pa = ` marL="${Math.max(0, E(pf.leftMargin))}"` + pa;
        if (pf.leftMargin != null || pf.indent != null) pa += ` indent="${E((pf.indent || 0) - (pf.leftMargin || 0))}"`;
        if (pf.align != null && ALIGN[pf.align]) pa += ` algn="${ALIGN[pf.align]}"`;
        let pc = "";
        const sp = (v, tag) => (v == null ? "" : v >= 0 ? `<a:${tag}><a:spcPct val="${Math.min(13200000, Math.round(v * 1000))}"/></a:${tag}>` : `<a:${tag}><a:spcPts val="${Math.min(158400, Math.round(-v * 12.5))}"/></a:${tag}>`);
        pc += sp(pf.lineSpacing, "lnSpc");
        pc += sp(pf.spaceBefore, "spcBef") + sp(pf.spaceAfter, "spcAft");
        const hasText = e > s;
        if (pf.bullet && hasText && !o.noBullets) {
          if (pf.bulletHasColor && pf.bulletColor) { const c = tcolor(pf.bulletColor, C); if (c) pc += `<a:buClr>${clrXml(c)}</a:buClr>`; }
          if (pf.bulletHasSize && pf.bulletSize) pc += pf.bulletSize > 0 ? `<a:buSzPct val="${clamp(pf.bulletSize, 25, 400) * 1000}"/>` : `<a:buSzPts val="${clamp(-pf.bulletSize * 100, 100, 400000)}"/>`;
          let ch = pf.bulletChar || 0x2022; let bf = pf.bulletHasFont && pf.bulletFont != null ? fontName(pf.bulletFont) : null;
          if (ch >= 0xF000 && ch <= 0xF0FF) ch -= 0xF000;
          if (bf) pc += `<a:buFont typeface="${esc(bf)}"/>`;
          pc += `<a:buChar char="${esc(String.fromCharCode(ch)) || "•"}"/>`;
        } else pc += "<a:buNone/>";
        out += `<a:p><a:pPr${pa}>${pc}</a:pPr>`;
        // 줄 안 글토막
        let i = s;
        const runProps = (cf, linkX, sample) => {
          let a = ""; const sz = cf.size ? clamp(cf.size, 1, 4000) * 100 : null;
          a += ` lang="${HANGUL.test(sample) ? "ko-KR" : "en-US"}"`; if (HANGUL.test(sample)) a += ' altLang="en-US"';
          if (sz) a += ` sz="${sz}"`; if (cf.bold != null) a += ` b="${cf.bold ? 1 : 0}"`; if (cf.italic != null) a += ` i="${cf.italic ? 1 : 0}"`; if (cf.underline) a += ' u="sng"';
          if (cf.position) a += ` baseline="${clamp(cf.position, -100, 100) * 1000}"`;
          a += ' dirty="0"';
          let c = ""; const col = tcolor(cf.color, C) || (C.scheme && C.scheme[g.type === 0 || g.type === 6 ? 3 : 1]);
          if (col) c += `<a:solidFill>${clrXml(col)}</a:solidFill>`;
          if (cf.shadow) c += '<a:effectLst><a:outerShdw dist="25400" dir="2700000" algn="tl" rotWithShape="0"><a:srgbClr val="000000"><a:alpha val="50000"/></a:srgbClr></a:outerShdw></a:effectLst>';
          const lat = fontName(cf.font); let ea = fontName(cf.eaFont);
          const lf = cf.font != null ? fonts[cf.font] : null;
          if (!ea && lf && ([129, 128, 134, 136].includes(lf.charset) || CJK.test(lf.name))) ea = lf.name;
          if (!ea && CJK.test(sample) && cjkFont) ea = cjkFont.name;
          if (lat) c += `<a:latin typeface="${esc(lat)}"/>`; if (ea) c += `<a:ea typeface="${esc(ea)}"/>`;
          if (cf.symFont != null && fontName(cf.symFont) && /[-]/.test(sample)) c += `<a:sym typeface="${esc(fontName(cf.symFont))}"/>`;
          c += linkX || "";
          return `<a:rPr${a}>${c}</a:rPr>`;
        };
        while (i < e) {
          const f = fieldAt.get(i);
          const cf = merge(base.cf, cfs[cfAt[i]] && cfs[cfAt[i]].cf);
          if (f) {
            if (f.kind === "slidenum") out += `<a:fld id="${fldId()}" type="slidenum">${runProps(cf, "", "1")}<a:t>${C.slideNo || "‹#›"}</a:t></a:fld>`;
            else if (f.kind === "datetime") out += `<a:fld id="${fldId()}" type="datetime${clamp((f.fmt | 0) + 1, 1, 13)}">${runProps(cf, "", "1")}<a:t>${esc(o.dateText || "")}</a:t></a:fld>`;
            else { const t = f.kind === "footer" ? (C.hf && C.hf.footer) || "" : (C.hf && C.hf.header) || ""; if (t) out += `<a:r>${runProps(cf, "", t)}<a:t>${esc(t)}</a:t></a:r>`; }
            i++; continue;
          }
          if (text[i] === "\u000B") { out += `<a:br>${runProps(cf, "", "")}</a:br>`; i++; continue; }
          const key = cfAt[i], lk = linkAt(i); let j = i + 1;
          while (j < e && cfAt[j] === key && linkAt(j) === lk && !fieldAt.has(j) && text[j] !== "\u000B") j++;
          const seg = text.slice(i, j).replace(/[\u0000-\u0008\u000C\u000E-\u001F]/g, "");
          if (seg) out += `<a:r>${runProps(cf, lk ? linkAttr(lk.link, C) : "", seg)}<a:t>${esc(seg)}</a:t></a:r>`;
          i = j;
        }
        const endCf = merge(base.cf, cfs[cfAt[Math.min(e, text.length)]] && cfs[cfAt[Math.min(e, text.length)]].cf);
        out += `<a:endParaRPr${endCf.size ? ` sz="${clamp(endCf.size, 1, 4000) * 100}"` : ""} dirty="0"/></a:p>`;
      }
      return out || "<a:p><a:endParaRPr/></a:p>";
    }
    function bodyPrXml(P, o = {}) {
      const ins = (id, d) => Math.max(0, pv(P, id, d) | 0);
      let a = ` wrap="${pv(P, 0x85, 0) === 2 ? "none" : "square"}" lIns="${ins(0x81, 91440)}" tIns="${ins(0x82, 45720)}" rIns="${ins(0x83, 91440)}" bIns="${ins(0x84, 45720)}"`;
      const an = pv(P, 0x87, o.anchor != null ? o.anchor : 0);
      a += ` anchor="${["t", "ctr", "b", "t", "ctr", "b", "t", "ctr", "b", "t"][an] || "t"}"`; if (an >= 3 && an <= 5) a += ' anchorCtr="1"';
      const fl = pv(P, 0x88, 0); if (fl === 1 || fl === 5) a += ' vert="vert"'; else if (fl === 2) a += ' vert="vert270"';
      a += ' rtlCol="0"';
      const fit = boolProp(P, 0xBF, 2, false);
      return `<a:bodyPr${a}>${fit ? "<a:spAutoFit/>" : "<a:noAutofit/>"}</a:bodyPr>`;
    }

    // ───────────── 도형 ─────────────
    const PH = { 1: ["title"], 2: ["body"], 3: ["ctrTitle"], 4: ["subTitle"], 5: ["sldImg"], 6: ["body"], 7: ["dt"], 8: ["sldNum"], 9: ["ftr"], 10: ["hdr"], 11: ["sldImg"], 12: ["body"], 13: ["title"], 14: ["body"], 15: ["ctrTitle"], 16: ["subTitle"], 17: ["title", 1], 18: ["body", 1], 19: ["obj"], 20: ["chart"], 21: ["tbl"], 22: ["clipArt"], 23: ["dgm"], 24: ["media"], 25: ["obj", 1], 26: ["pic"] };
    const PH_TXTYPE = { title: 0, ctrTitle: 6, subTitle: 5, body: 1, obj: 1 };
    function readSp(sp) {
      const s = { P: {}, sp };
      for (const k of R.kids(sp)) {
        switch (k.type) {
          case 0xF00A: s.spid = R.U32(k.off); s.flags = R.U32(k.off + 4); s.spt = k.inst; break;
          case 0xF00B: case 0xF121: case 0xF122: readOpt(R, k, s.P); if (k.type === 0xF122) s.tert = true; break;
          case 0xF009: s.grp = { l: R.I32(k.off), t: R.I32(k.off + 4), r: R.I32(k.off + 8), b: R.I32(k.off + 12) }; break;
          case 0xF010: s.anchor = k.len >= 16 ? { t: R.I32(k.off), l: R.I32(k.off + 4), r: R.I32(k.off + 8), b: R.I32(k.off + 12) } : { t: R.I16(k.off), l: R.I16(k.off + 2), r: R.I16(k.off + 4), b: R.I16(k.off + 6) }; break;
          case 0xF00F: s.child = { l: R.I32(k.off), t: R.I32(k.off + 4), r: R.I32(k.off + 8), b: R.I32(k.off + 12) }; break;
          case 0xF011: s.cdata = k; for (const c of R.kids(k)) {
            if (c.type === 0xBC3) s.ph = { pos: R.I32(c.off), type: R.U8(c.off + 4), size: R.U8(c.off + 5) };
            else if (c.type === 0xFF2 && c.inst === 0) { const a = R.find(c, 0xFF3); if (a) s.click = interAtom(R, a); }
            else if (c.type === 0xBC1) s.ole = R.U32(c.off);
            else if (c.type === 0xFF1) s.anim = true;
          } break;
          case 0xF00D: s.tb = k; break;
        }
      }
      return s;
    }
    // 그룹 좌표 변환
    const mapFn = (grpCh, abs) => { const sx = grpCh.r - grpCh.l ? abs.w / (grpCh.r - grpCh.l) : 1, sy = grpCh.b - grpCh.t ? abs.h / (grpCh.b - grpCh.t) : 1; return (r) => ({ x: abs.x + (r.l - grpCh.l) * sx, y: abs.y + (r.t - grpCh.t) * sy, w: (r.r - r.l) * sx, h: (r.b - r.t) * sy }); };
    const topMap = (r) => ({ x: r.l * EMU, y: r.t * EMU, w: (r.r - r.l) * EMU, h: (r.b - r.t) * EMU });
    function absRect(s, map) {
      const a = s.child || s.anchor; if (!a) return null;
      let r = (s.child ? map : topMap)(a);
      const rot = rotOf(s);
      const n = ((rot % 360) + 360) % 360;
      if ((n >= 45 && n < 135) || (n >= 225 && n < 315)) { const cx = r.x + r.w / 2, cy = r.y + r.h / 2; r = { x: cx - r.h / 2, y: cy - r.w / 2, w: r.h, h: r.w }; }
      return r;
    }
    const rotOf = (s) => (s.P[4] ? fix16(s.P[4].v) : 0);
    const xfrmXml = (r, s, tag = "a:xfrm", grp) => {
      let a = ""; const rot = s ? rotOf(s) : 0; const rv = Math.round((((rot % 360) + 360) % 360) * 60000) % 21600000; if (rv) a += ` rot="${rv}"`;
      if (s && s.flags & 0x40) a += ' flipH="1"'; if (s && s.flags & 0x80) a += ' flipV="1"';
      const x = Math.round(r.x), y = Math.round(r.y), w = Math.max(0, Math.round(r.w)), h = Math.max(0, Math.round(r.h));
      return `<${tag}${a}><a:off x="${x}" y="${y}"/><a:ext cx="${w}" cy="${h}"/>${grp ? `<a:chOff x="${x}" y="${y}"/><a:chExt cx="${w}" cy="${h}"/>` : ""}</${tag}>`;
    };
    const nameOf = (s, def) => wzStr(s.P[0x380]) || def;
    const hiddenAttr = (s) => (boolProp(s.P, 0x3BF, 2, false) ? ' hidden="1"' : "");
    const descrAttr = (s) => { const d = wzStr(s.P[0x381]); return d ? ` descr="${esc(d)}"` : ""; };
    function shapeText(s, C, texts) {
      if (!s.tb) return null;
      const recs = R.kids(s.tb);
      const g = readTextGroup(R, recs);
      if (g.ref != null && texts) { const t = texts[g.ref]; if (t) return t; }
      if (!recs.some((r) => r.type === 0xF9F)) return null;
      return g;
    }

    function convChildren(list, C, map, o) { let x = ""; for (const k of list) x += convNode(k, C, map, o); return x; }
    function convNode(node, C, map, o) {
      if (node.type === 0xF003) return convGroup(node, C, map, o);
      if (node.type === 0xF004) return convShape(readSp(node), C, map, o);
      return "";
    }
    function convGroup(node, C, map, o) {
      const kids = R.kids(node).filter((k) => k.type === 0xF003 || k.type === 0xF004);
      if (!kids.length) return "";
      const gs = readSp(kids[0]); if (gs.flags & 8) return "";
      const abs = absRect(gs, map) || { x: 0, y: 0, w: 0, h: 0 };
      const ch = gs.grp && gs.grp.r !== gs.grp.l ? gs.grp : gs.child || gs.anchor || { l: 0, t: 0, r: 1, b: 1 };
      const cm = mapFn(ch, { x: abs.x, y: abs.y, w: abs.w, h: abs.h });
      if (gs.P[0x3A0] || gs.P[0x39F]) { const t = convTable(gs, kids.slice(1), C, cm, abs, o); if (t) return t; }
      if (gs.anim || kids.slice(1).some((k) => k.type === 0xF004 && readSp(k).anim)) C.anim = true;
      const id = C.nextId();
      const inner = convChildren(kids.slice(1), C, cm, o);
      if (!inner) return "";
      return `<p:grpSp><p:nvGrpSpPr><p:cNvPr id="${id}" name="${esc(nameOf(gs, "그룹 " + id))}"${hiddenAttr(gs)}/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr>${xfrmXml(abs, gs, "a:xfrm", true)}</p:grpSpPr>${inner}</p:grpSp>`;
    }
    function convShape(s, C, map, o = {}) {
      if (s.flags & 8) return ""; // 지운 도형
      if (s.flags & 0x400) return ""; // 배경 도형은 따로
      if (s.flags & 4) return ""; // 바탕(patriarch)
      if (s.anim) C.anim = true;
      const r = absRect(s, map); if (!r) return "";
      const P = s.P, spt = s.spt;
      // 마스터 자리표시자 중 슬라이드에 안 넣을 것
      if (o.skipPh && s.ph && o.skipPh(s.ph)) return "";
      const id = C.nextId();
      const ph = s.ph && PH[s.ph.type] ? PH[s.ph.type] : null;
      let phXml = "";
      if (ph && !o.noPh) {
        const [t, vert] = ph; const idx = t === "title" || t === "ctrTitle" ? null : t === "dt" ? 10 : t === "ftr" ? 11 : t === "sldNum" ? 12 : t === "sldImg" ? null : t === "hdr" ? 13 : Math.max(1, (s.ph.pos | 0) + 1);
        phXml = `<p:ph${t === "obj" ? "" : ` type="${t}"`}${vert ? ' orient="vert"' : ""}${idx != null ? ` idx="${idx}"` : ""}${s.ph.size === 1 ? ' sz="half"' : s.ph.size === 2 ? ' sz="quarter"' : ""}/>`;
      }
      const name = esc(nameOf(s, (ph ? ph[0] : "도형") + " " + id));
      let clickX = s.click ? linkAttr(s.click, C) : "";
      const nvExtra = clickX ? `>${clickX}</p:cNvPr>` : "/>";
      const cnv = `<p:cNvPr id="${id}" name="${name}"${descrAttr(s)}${hiddenAttr(s)}${nvExtra}`;
      // 그림
      const pib = P[0x104] && !P[0x104].complex ? P[0x104].v : 0;
      if (pib && (spt === 75 || s.ole || !s.tb)) {
        const mname = mediaFor(pib);
        if (s.ole) warn("OLE 개체(차트·표 계산 등)는 미리보기 그림으로만 옮겼습니다.");
        if (!mname) { warn("그림 하나를 읽지 못해 빈 상자로 두었습니다."); }
        else {
          const rid = C.rel(RT("image"), "../media/" + mname);
          const crop = (pid) => (P[pid] ? Math.round(fix16(P[pid].v) * 100000) : 0);
          const ct = crop(0x100), cb = crop(0x101), cl = crop(0x102), cr = crop(0x103);
          const src = ct || cb || cl || cr ? `<a:srcRect${cl ? ` l="${cl}"` : ""}${ct ? ` t="${ct}"` : ""}${cr ? ` r="${cr}"` : ""}${cb ? ` b="${cb}"` : ""}/>` : "";
          return `<p:pic><p:nvPicPr>${cnv}<p:cNvPicPr><a:picLocks noChangeAspect="1"/></p:cNvPicPr><p:nvPr>${phXml}</p:nvPr></p:nvPicPr><p:blipFill><a:blip r:embed="${rid}"/>${src}<a:stretch><a:fillRect/></a:stretch></p:blipFill><p:spPr>${xfrmXml(r, s)}<a:prstGeom prst="rect"><a:avLst/></a:prstGeom>${P[0x1BF] && boolProp(P, 0x1BF, 0x10, false) ? fillXml(P, C, o) : ""}${lineXml(P, C, { defLine: false })}${effectXml(P, C)}</p:spPr></p:pic>`;
        }
      }
      // 모양
      let geom = null;
      if (spt === 0 || spt === 0xFFF || (!SPT[spt] && P[0x145])) geom = custGeomXml(P, r.w, r.h);
      if (!geom) {
        let prst = SPT[spt] || "rect";
        if (!SPT[spt] && spt !== 0) warn("일부 도형 모양은 사각형으로 바꿨습니다.");
        if (spt >= 136 && spt <= 175) { prst = "rect"; warn("워드아트 글자 효과는 일반 글상자로 바꿨습니다."); }
        let av = "";
        if (ADJ[spt] && P[0x147]) av = `<a:gd name="adj" fmla="val ${Math.round(clamp(ADJ[spt](P[0x147].v | 0), 0, 100000))}"/>`;
        geom = `<a:prstGeom prst="${prst}"><a:avLst>${av}</a:avLst></a:prstGeom>`;
      }
      const isText = spt === 202;
      const tg = shapeText(s, C, o.texts);
      const fill = fillXml(P, C, { defFilled: isText || (ph && !P[0x1BF]) ? false : true, bg: o.bg });
      const line = lineXml(P, C, { defLine: isText || (ph && !P[0x1FF]) ? false : true });
      const spPr = `<p:spPr>${xfrmXml(r, s)}${geom}${isLineSpt(spt) ? "<a:noFill/>" : fill}${line}${effectXml(P, C)}</p:spPr>`;
      if (isLineSpt(spt) && !tg) {
        return `<p:cxnSp><p:nvCxnSpPr>${cnv}<p:cNvCxnSpPr/><p:nvPr>${phXml}</p:nvPr></p:nvCxnSpPr>${spPr}</p:cxnSp>`;
      }
      let tx = "";
      if (tg) {
        let g = tg;
        if (o.textOverride && s.ph) { const ov = o.textOverride(s.ph, g); if (ov) g = ov; }
        tx = `<p:txBody>${bodyPrXml(P)}<a:lstStyle/>${textXml(g, C, o)}</p:txBody>`;
      } else if (ph || isText) tx = `<p:txBody>${bodyPrXml(P)}<a:lstStyle/><a:p><a:endParaRPr/></a:p></p:txBody>`;
      return `<p:sp><p:nvSpPr>${cnv}<p:cNvSpPr${isText ? ' txBox="1"' : ""}/><p:nvPr>${phXml}</p:nvPr></p:nvSpPr>${spPr}${tx}</p:sp>`;
    }

    // 표(그룹 + tableRowProperties)
    function convTable(gs, kids, C, cm, abs, o) {
      const cells = [], lines = [];
      for (const k of kids) {
        if (k.type !== 0xF004) return null;
        const s = readSp(k); if (s.flags & 8) continue; const r = absRect(s, cm); if (!r) return null;
        if (rotOf(s)) return null;
        if (isLineSpt(s.spt)) lines.push({ s, r }); else cells.push({ s, r });
      }
      if (!cells.length) return null;
      const tol = 2 * EMU;
      const uniq = (a) => { a.sort((x, y) => x - y); const out = []; for (const v of a) if (!out.length || v - out[out.length - 1] > tol) out.push(v); return out; };
      const xs = uniq(cells.flatMap((c) => [c.r.x, c.r.x + c.r.w])), ys = uniq(cells.flatMap((c) => [c.r.y, c.r.y + c.r.h]));
      const near = (arr, v) => { let b = -1, d = Infinity; arr.forEach((a, i) => { const q = Math.abs(a - v); if (q < d) { d = q; b = i; } }); return d <= tol ? b : -1; };
      const nC = xs.length - 1, nR = ys.length - 1; if (nC < 1 || nR < 1 || nC * nR > 4000) return null;
      const grid = Array.from({ length: nR }, () => new Array(nC).fill(null));
      for (const c of cells) {
        const c0 = near(xs, c.r.x), c1 = near(xs, c.r.x + c.r.w), r0 = near(ys, c.r.y), r1 = near(ys, c.r.y + c.r.h);
        if (c0 < 0 || c1 <= c0 || r0 < 0 || r1 <= r0) return null;
        for (let i = r0; i < r1; i++) for (let j = c0; j < c1; j++) { if (grid[i][j]) return null; grid[i][j] = { c, main: i === r0 && j === c0, r0, c0, rs: r1 - r0, cs: c1 - c0 }; }
      }
      // 테두리 선
      const B = (i, j, side) => { const key = `${i},${j},${side}`; return bord.get(key); }; const bord = new Map();
      for (const l of lines) {
        const x1 = l.r.x, y1 = l.r.y, x2 = l.r.x + l.r.w, y2 = l.r.y + l.r.h; const lx = lineXml(l.s.P, C, {}, "TAG");
        if (Math.abs(y2 - y1) <= tol) { const yi = near(ys, y1); if (yi < 0) continue; for (let j = 0; j < nC; j++) { const mx = (xs[j] + xs[j + 1]) / 2; if (mx < Math.min(x1, x2) - tol || mx > Math.max(x1, x2) + tol) continue; if (yi < nR) bord.set(`${yi},${j},T`, lx); if (yi > 0) bord.set(`${yi - 1},${j},B`, lx); } }
        else if (Math.abs(x2 - x1) <= tol) { const xi = near(xs, x1); if (xi < 0) continue; for (let i = 0; i < nR; i++) { const my = (ys[i] + ys[i + 1]) / 2; if (my < Math.min(y1, y2) - tol || my > Math.max(y1, y2) + tol) continue; if (xi < nC) bord.set(`${i},${xi},L`, lx); if (xi > 0) bord.set(`${i},${xi - 1},R`, lx); } }
      }
      const id = C.nextId();
      let rows = "";
      for (let i = 0; i < nR; i++) {
        rows += `<a:tr h="${Math.round(ys[i + 1] - ys[i])}">`;
        for (let j = 0; j < nC; j++) {
          const g = grid[i][j];
          const lnx = (side, tag) => { const v = B(i, j, side); return v ? v.replace(/TAG/g, tag) : `<${tag} w="0"><a:noFill/></${tag}>`; };
          const borders = lnx("L", "a:lnL") + lnx("R", "a:lnR") + lnx("T", "a:lnT") + lnx("B", "a:lnB");
          if (!g) { rows += `<a:tc><a:txBody><a:bodyPr/><a:lstStyle/><a:p><a:endParaRPr/></a:p></a:txBody><a:tcPr>${borders}<a:noFill/></a:tcPr></a:tc>`; continue; }
          if (!g.main) { rows += `<a:tc${g.r0 !== i ? ' vMerge="1"' : ""}${g.c0 !== j ? ' hMerge="1"' : ""}><a:txBody><a:bodyPr/><a:lstStyle/><a:p><a:endParaRPr/></a:p></a:txBody><a:tcPr>${borders}<a:noFill/></a:tcPr></a:tc>`; continue; }
          const s = g.c.s, P = s.P; const tg = shapeText(s, C, o.texts);
          const an = pv(P, 0x87, 0); const anchor = ["t", "ctr", "b", "t", "ctr", "b"][an] || "t";
          const mar = ` marL="${pv(P, 0x81, 91440) | 0}" marR="${pv(P, 0x83, 91440) | 0}" marT="${pv(P, 0x82, 45720) | 0}" marB="${pv(P, 0x84, 45720) | 0}" anchor="${anchor}"`;
          rows += `<a:tc${g.cs > 1 ? ` gridSpan="${g.cs}"` : ""}${g.rs > 1 ? ` rowSpan="${g.rs}"` : ""}><a:txBody><a:bodyPr/><a:lstStyle/>${tg ? textXml(tg, C, o) : "<a:p><a:endParaRPr/></a:p>"}</a:txBody><a:tcPr${mar}>${borders}${fillXml(P, C, { defFilled: false })}</a:tcPr></a:tc>`;
        }
        rows += "</a:tr>";
      }
      const gridXml = xs.slice(0, -1).map((x, j) => `<a:gridCol w="${Math.round(xs[j + 1] - x)}"/>`).join("");
      const fr = { x: xs[0], y: ys[0], w: xs[nC] - xs[0], h: ys[nR] - ys[0] }; void abs;
      return `<p:graphicFrame><p:nvGraphicFramePr><p:cNvPr id="${id}" name="${esc(nameOf(gs, "표 " + id))}"/><p:cNvGraphicFramePr><a:graphicFrameLocks noGrp="1"/></p:cNvGraphicFramePr><p:nvPr/></p:nvGraphicFramePr>${xfrmXml(fr, null, "p:xfrm")}<a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/table"><a:tbl><a:tblPr firstRow="1" bandRow="1"/><a:tblGrid>${gridXml}</a:tblGrid>${rows}</a:tbl></a:graphicData></a:graphic></p:graphicFrame>`;
    }

    // 그림판(PPDrawing) 풀기
    function drawingOf(rec) {
      const pd = rec && R.find(rec, 0x40C); const dg = pd && R.find(pd, 0xF002); if (!dg) return { shapes: [], bg: null };
      const root = R.find(dg, 0xF003); let bg = null;
      for (const k of R.kids(dg)) if (k.type === 0xF004) { const s = readSp(k); if (s.flags & 0x400) bg = s; }
      const shapes = root ? R.kids(root).filter((k) => k.type === 0xF003 || k.type === 0xF004) : [];
      if (root && shapes.length && shapes[0].type === 0xF004) { const s0 = readSp(shapes[0]); if (s0.flags & 4) shapes.shift(); }
      for (const k of shapes) if (k.type === 0xF004) { const s = readSp(k); if (s.flags & 0x400) { bg = bg || s; } }
      return { shapes, bg };
    }
    const bgXml = (bgs, C) => { if (!bgs) return ""; const f = fillXml(bgs.P, C, { defFilled: true }); return `<p:bg><p:bgPr>${f === "<a:noFill/>" ? `<a:solidFill>${clrXml(C.scheme[0])}</a:solidFill>` : f}<a:effectLst/></p:bgPr></p:bg>`; };
    const GRP = '<p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/><a:chOff x="0" y="0"/><a:chExt cx="0" cy="0"/></a:xfrm></p:grpSpPr>';

    // ───────────── 마스터 · 레이아웃 · 테마 쓰기 ─────────────
    const today = new Date(); const dateText = `${today.getFullYear()}-${String(today.getMonth() + 1).padStart(2, "0")}-${String(today.getDate()).padStart(2, "0")}`;
    let nextLayoutId = 2147483648 + usedMasters.length;
    const LAYOUTS = { 0: "title", 7: "titleOnly", 16: "blank" };
    const layoutKind = (geom) => LAYOUTS[geom] || (geom === 2 ? "title" : "obj");
    let layoutN = 0, themeN = 0;
    const lvlXml = (lv, i, C) => {
      const pf = lv.pf || {}, cf = lv.cf || {};
      let a = ""; if (pf.leftMargin != null) a += ` marL="${Math.max(0, E(pf.leftMargin))}"`; if (pf.leftMargin != null || pf.indent != null) a += ` indent="${E((pf.indent || 0) - (pf.leftMargin || 0))}"`; if (pf.align != null && ALIGN[pf.align]) a += ` algn="${ALIGN[pf.align]}"`;
      let c = "";
      if (pf.lineSpacing != null) c += pf.lineSpacing >= 0 ? `<a:lnSpc><a:spcPct val="${pf.lineSpacing * 1000}"/></a:lnSpc>` : `<a:lnSpc><a:spcPts val="${Math.round(-pf.lineSpacing * 12.5)}"/></a:lnSpc>`;
      if (pf.bullet) { if (pf.bulletHasColor && pf.bulletColor) { const k = tcolor(pf.bulletColor, C); if (k) c += `<a:buClr>${clrXml(k)}</a:buClr>`; } if (pf.bulletHasFont && fontName(pf.bulletFont)) c += `<a:buFont typeface="${esc(fontName(pf.bulletFont))}"/>`; let ch = pf.bulletChar || 0x2022; if (ch >= 0xF000 && ch <= 0xF0FF) ch -= 0xF000; c += `<a:buChar char="${esc(String.fromCharCode(ch)) || "•"}"/>`; }
      else c += "<a:buNone/>";
      let ra = ""; if (cf.size) ra += ` sz="${clamp(cf.size, 1, 4000) * 100}"`; if (cf.bold != null) ra += ` b="${cf.bold ? 1 : 0}"`; if (cf.italic != null) ra += ` i="${cf.italic ? 1 : 0}"`;
      let rc = ""; const col = tcolor(cf.color, C); if (col) rc += `<a:solidFill>${clrXml(col)}</a:solidFill>`; if (fontName(cf.font)) rc += `<a:latin typeface="${esc(fontName(cf.font))}"/>`; const ea = fontName(cf.eaFont) || (cjkFont && cjkFont.name); if (ea) rc += `<a:ea typeface="${esc(ea)}"/>`;
      return `<a:lvl${i + 1}pPr${a}>${c}<a:defRPr${ra}>${rc}</a:defRPr></a:lvl${i + 1}pPr>`;
    };
    function themeXml(m, name) {
      const s = m.scheme; const c = (i) => `<a:srgbClr val="${hex(s[i])}"/>`;
      const titleFont = fontName(((m.styles[0] || [])[0] || { cf: {} }).cf.font) || fontName(defCF.font) || "Arial";
      const bodyFont = fontName(((m.styles[1] || [])[0] || { cf: {} }).cf.font) || fontName(defCF.font) || "Arial";
      const ea = cjkFont ? cjkFont.name : "";
      const fnt = (l) => `<a:latin typeface="${esc(l)}"/><a:ea typeface="${esc(ea)}"/><a:cs typeface=""/>${ea ? `<a:font script="Hang" typeface="${esc(ea)}"/>` : ""}`;
      return HEAD + `<a:theme xmlns:a="${NSA}" name="${esc(name)}"><a:themeElements><a:clrScheme name="${esc(name)}"><a:dk1>${c(1)}</a:dk1><a:lt1>${c(0)}</a:lt1><a:dk2>${c(3)}</a:dk2><a:lt2>${c(2)}</a:lt2><a:accent1>${c(4)}</a:accent1><a:accent2>${c(5)}</a:accent2><a:accent3>${c(6)}</a:accent3><a:accent4>${c(7)}</a:accent4><a:accent5>${c(2)}</a:accent5><a:accent6>${c(3)}</a:accent6><a:hlink>${c(6)}</a:hlink><a:folHlink>${c(7)}</a:folHlink></a:clrScheme>` +
        `<a:fontScheme name="${esc(name)}"><a:majorFont>${fnt(titleFont)}</a:majorFont><a:minorFont>${fnt(bodyFont)}</a:minorFont></a:fontScheme>` +
        `<a:fmtScheme name="${esc(name)}"><a:fillStyleLst><a:solidFill><a:schemeClr val="phClr"/></a:solidFill><a:solidFill><a:schemeClr val="phClr"><a:tint val="50000"/></a:schemeClr></a:solidFill><a:solidFill><a:schemeClr val="phClr"><a:shade val="80000"/></a:schemeClr></a:solidFill></a:fillStyleLst>` +
        `<a:lnStyleLst><a:ln w="9525"><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:ln><a:ln w="19050"><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:ln><a:ln w="28575"><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:ln></a:lnStyleLst>` +
        `<a:effectStyleLst><a:effectStyle><a:effectLst/></a:effectStyle><a:effectStyle><a:effectLst/></a:effectStyle><a:effectStyle><a:effectLst/></a:effectStyle></a:effectStyleLst>` +
        `<a:bgFillStyleLst><a:solidFill><a:schemeClr val="phClr"/></a:solidFill><a:solidFill><a:schemeClr val="phClr"><a:tint val="50000"/></a:schemeClr></a:solidFill><a:solidFill><a:schemeClr val="phClr"><a:shade val="80000"/></a:schemeClr></a:solidFill></a:bgFillStyleLst></a:fmtScheme></a:themeElements><a:objectDefaults/><a:extraClrSchemeLst/></a:theme>`;
    }
    const CLRMAP = '<p:clrMap bg1="lt1" tx1="dk1" bg2="lt2" tx2="dk2" accent1="accent1" accent2="accent2" accent3="accent3" accent4="accent4" accent5="accent5" accent6="accent6" hlink="hlink" folHlink="folHlink"/>';
    const masterParts = [];
    usedMasters.forEach((m, mi) => {
      const mp = `ppt/slideMasters/slideMaster${mi + 1}.xml`;
      const C = partCtx("master", m.scheme, m.styles); C.hf = docHF;
      const tn = ++themeN; put(`ppt/theme/theme${tn}.xml`, themeXml(m, "Office 테마 " + tn), "application/vnd.openxmlformats-officedocument.theme+xml");
      const kinds = []; for (const s of slides) if (s.master === m) { const k = layoutKind(s.atom.geom); if (!kinds.includes(k)) kinds.push(k); }
      if (!kinds.length) kinds.push("obj");
      const lids = [];
      const layoutOf = {};
      for (const k of kinds) {
        const ln = ++layoutN, lp = `ppt/slideLayouts/slideLayout${ln}.xml`; layoutOf[k] = `../slideLayouts/slideLayout${ln}.xml`;
        const ph = (id, type, nm, idx) => `<p:sp><p:nvSpPr><p:cNvPr id="${id}" name="${nm}"/><p:cNvSpPr><a:spLocks noGrp="1"/></p:cNvSpPr><p:nvPr><p:ph${type ? ` type="${type}"` : ""}${idx != null ? ` idx="${idx}"` : ""}/></p:nvPr></p:nvSpPr><p:spPr/></p:sp>`;
        let sh = "";
        if (k === "title") sh = ph(2, "ctrTitle", "제목 1") + ph(3, "subTitle", "부제목 2", 1);
        else if (k === "obj") sh = ph(2, "title", "제목 1") + ph(3, null, "내용 2", 1);
        else if (k === "titleOnly") sh = ph(2, "title", "제목 1");
        const nm = { title: "제목 슬라이드", obj: "제목 및 내용", titleOnly: "제목만", blank: "빈 화면" }[k];
        put(lp, HEAD + `<p:sldLayout ${NS3} type="${k}" preserve="1"><p:cSld name="${nm}"><p:spTree>${GRP}${sh}</p:spTree></p:cSld><p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr></p:sldLayout>`, CTP + "slideLayout+xml");
        zip.file(relsPath(lp), relsXml([{ id: "rId1", type: RT("slideMaster"), target: `../slideMasters/slideMaster${mi + 1}.xml` }]));
        lids.push({ id: nextLayoutId++, rid: C.rel(RT("slideLayout"), `../slideLayouts/slideLayout${ln}.xml`) });
      }
      m.layoutOf = layoutOf; m.part = mp;
      const dr = drawingOf(m.rec);
      const bgFrom = dr.bg || (m.parent && drawingOf(m.parent.rec).bg);
      const bg = bgXml(bgFrom, C) || `<p:bg><p:bgPr><a:solidFill>${clrXml(m.scheme[0])}</a:solidFill><a:effectLst/></p:bgPr></p:bg>`;
      const shapes = convChildren(dr.shapes, C, topMap, { texts: m.texts, dateText, bg: m.scheme[0] });
      const st = (t) => { const L = m.styles[t] || []; let x = ""; for (let i = 0; i < 5; i++) x += lvlXml(L[i] || { pf: {}, cf: {} }, i, C); return x; };
      const tx = `<p:txStyles><p:titleStyle>${st(0)}</p:titleStyle><p:bodyStyle>${st(1)}</p:bodyStyle><p:otherStyle>${st(4)}</p:otherStyle></p:txStyles>`;
      C.rel(RT("theme"), `../theme/theme${tn}.xml`);
      put(mp, HEAD + `<p:sldMaster ${NS3}><p:cSld>${bg}<p:spTree>${GRP}${shapes}</p:spTree></p:cSld>${CLRMAP}<p:sldLayoutIdLst>${lids.map((l) => `<p:sldLayoutId id="${l.id}" r:id="${l.rid}"/>`).join("")}</p:sldLayoutIdLst>${tx}</p:sldMaster>`, CTP + "slideMaster+main+xml");
      zip.file(relsPath(mp), relsXml(C.rels));
      masterParts.push({ path: mp, rid: null });
    });

    // ───────────── 노트 마스터 ─────────────
    const nW = E(notesW) || 6858000, nH = E(notesH) || 9144000;
    const m0 = usedMasters[0];
    const ntn = ++themeN; put(`ppt/theme/theme${ntn}.xml`, themeXml(m0, "노트 테마"), "application/vnd.openxmlformats-officedocument.theme+xml");
    const sW = E(slideW), sH = E(slideH);
    const imgH = Math.round(nH * 0.4), imgW = Math.round(Math.min(nW * 0.8, imgH * sW / Math.max(1, sH))), imgHH = Math.round(imgW * sH / Math.max(1, sW));
    const nImg = { x: Math.round((nW - imgW) / 2), y: Math.round(nH * 0.08), w: imgW, h: imgHH };
    const nBody = { x: Math.round(nW * 0.1), y: nImg.y + imgHH + Math.round(nH * 0.04), w: Math.round(nW * 0.8), h: Math.round(nH * 0.4) };
    const XF = (r) => `<a:xfrm><a:off x="${r.x}" y="${r.y}"/><a:ext cx="${r.w}" cy="${r.h}"/></a:xfrm>`;
    const notesStyle = (() => { const C = partCtx("notes", m0.scheme, m0.styles); const L = m0.styles[2] || []; let x = ""; for (let i = 0; i < 5; i++) x += lvlXml(L[i] || { pf: {}, cf: {} }, i, C); return x; })();
    put("ppt/notesMasters/notesMaster1.xml", HEAD + `<p:notesMaster ${NS3}><p:cSld><p:bg><p:bgRef idx="1001"><a:schemeClr val="bg1"/></p:bgRef></p:bg><p:spTree>${GRP}<p:sp><p:nvSpPr><p:cNvPr id="2" name="슬라이드 이미지 개체 틀 1"/><p:cNvSpPr><a:spLocks noGrp="1" noRot="1" noChangeAspect="1"/></p:cNvSpPr><p:nvPr><p:ph type="sldImg" idx="2"/></p:nvPr></p:nvSpPr><p:spPr>${XF(nImg)}<a:prstGeom prst="rect"><a:avLst/></a:prstGeom><a:noFill/><a:ln w="12700"><a:solidFill><a:prstClr val="black"/></a:solidFill></a:ln></p:spPr></p:sp><p:sp><p:nvSpPr><p:cNvPr id="3" name="슬라이드 노트 개체 틀 2"/><p:cNvSpPr><a:spLocks noGrp="1"/></p:cNvSpPr><p:nvPr><p:ph type="body" sz="quarter" idx="3"/></p:nvPr></p:nvSpPr><p:spPr>${XF(nBody)}<a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr><p:txBody><a:bodyPr/><a:lstStyle/><a:p><a:endParaRPr/></a:p></p:txBody></p:sp></p:spTree></p:cSld>${CLRMAP}<p:notesStyle>${notesStyle}</p:notesStyle></p:notesMaster>`, CTP + "notesMaster+xml");
    zip.file("ppt/notesMasters/_rels/notesMaster1.xml.rels", relsXml([{ id: "rId1", type: RT("theme"), target: `../theme/theme${ntn}.xml` }]));

    // ───────────── 슬라이드 ─────────────
    const TRANS = (type, dir) => {
      const d4 = ["l", "u", "r", "d"][dir] || "l", d8 = ["l", "u", "r", "d", "lu", "ru", "ld", "rd"][dir] || "l", hv = dir ? "horz" : "vert";
      switch (type) {
        case 0: return dir === 1 ? '<p:cut thruBlk="1"/>' : null;
        case 1: return "<p:random/>"; case 2: return `<p:blinds dir="${hv}"/>`; case 3: return `<p:checker dir="${hv}"/>`; case 4: return `<p:cover dir="${d8}"/>`; case 5: return "<p:dissolve/>"; case 6: return '<p:fade thruBlk="1"/>';
        case 7: return `<p:pull dir="${d8}"/>`; case 8: return `<p:randomBar dir="${hv}"/>`; case 9: return `<p:strips dir="${["lu", "ru", "ld", "rd"][dir - 4] || "lu"}"/>`; case 10: return `<p:wipe dir="${d4}"/>`; case 11: return `<p:zoom dir="${dir ? "in" : "out"}"/>`;
        case 13: return `<p:split orient="${dir < 2 ? "horz" : "vert"}" dir="${dir % 2 ? "in" : "out"}"/>`; case 17: return "<p:diamond/>"; case 18: return "<p:plus/>"; case 19: return "<p:wedge/>"; case 20: return `<p:push dir="${d4}"/>`; case 21: return `<p:comb dir="${hv}"/>`;
        case 22: return "<p:newsflash/>"; case 23: return "<p:fade/>"; case 26: return `<p:wheel spokes="${clamp(dir || 4, 1, 8)}"/>`; case 27: return "<p:circle/>";
      }
      return undefined;
    };
    const sldIds = []; let hasNotes = false;
    slides.forEach((s, si) => {
      const n = si + 1, sp = `ppt/slides/slide${n}.xml`, m = s.master;
      const fl = s.atom.flags;
      const scheme = fl & 2 ? m.scheme : schemeOf(s.rec) || m.scheme;
      const C = partCtx("slide", scheme, m.styles); C.slideNo = n;
      C.rel(RT("slideLayout"), m.layoutOf[layoutKind(s.atom.geom)] || Object.values(m.layoutOf)[0]);
      const hf = readHF(R.find(s.rec, 0xFD9)) || docHF; C.hf = hf;
      const dr = drawingOf(s.rec);
      const bg = fl & 4 ? "" : bgXml(dr.bg, C);
      let shapes = convChildren(dr.shapes, C, topMap, { texts: s.texts, dateText, bg: scheme[0] });
      // 머리글/바닥글(마스터 자리표시자 → 이 슬라이드에)
      if (hf && hf.flags && !(omitTitlePlace && s.atom.geom === 0) && m.rec) {
        const want = { 7: !!(hf.flags & 1), 8: !!(hf.flags & 8), 9: !!(hf.flags & 0x20) };
        const has = new Set(); for (const k of dr.shapes) if (k.type === 0xF004) { const q = readSp(k); if (q.ph) has.add(q.ph.type); }
        const md = drawingOf(m.rec);
        const C2 = Object.assign(C, {});
        const sub = convChildren(md.shapes.filter((k) => k.type === 0xF004), C2, topMap, {
          texts: m.texts, dateText, bg: scheme[0],
          skipPh: (ph) => !(want[ph.type] && !has.has(ph.type)),
          textOverride: (ph, g) => {
            if (ph.type === 7 && hf.flags & 4 && !(hf.flags & 2)) return { ...g, text: hf.userDate, fields: [], style: g.style && { pfs: [{ ...g.style.pfs[0], count: hf.userDate.length + 1 }], cfs: [{ ...g.style.cfs[0], count: hf.userDate.length + 1 }] } };
            if (ph.type === 9 && !g.fields.length) return { ...g, text: hf.footer, fields: [], style: g.style && { pfs: [{ ...g.style.pfs[0], count: hf.footer.length + 1 }], cfs: [{ ...g.style.cfs[0], count: hf.footer.length + 1 }] } };
            return null;
          },
        });
        shapes += sub;
      }
      // 슬라이드 쇼 정보
      const ssi = R.find(s.rec, 0x3F9);
      let show = "", trans = "";
      if (ssi) {
        const time = R.I32(ssi.off), dir = R.U8(ssi.off + 8), type = R.U8(ssi.off + 9), tf = R.U16(ssi.off + 10), speed = R.U8(ssi.off + 12);
        if (tf & 4) show = ' show="0"';
        const eff = TRANS(type, dir); if (eff === undefined) warn("일부 슬라이드 전환 효과는 ‘사라지기’로 바꿨습니다.");
        const effX = eff === undefined ? "<p:fade/>" : eff || "";
        const auto = tf & 0x400, manual = tf & 1;
        if (effX || auto || !manual) trans = `<p:transition spd="${["slow", "med", "fast"][speed] || "fast"}"${!manual ? ' advClick="0"' : ""}${auto ? ` advTm="${Math.max(0, time)}"` : ""}>${effX}</p:transition>`;
        if (tf & 0x10 && R.U32(ssi.off + 4)) warn("전환 소리는 옮기지 못했습니다.");
      }
      if (R.find(s.rec, 0x1388) && R.deep(R.find(s.rec, 0x1388), 0xF144)) C.anim = true;
      if (C.anim) warn("애니메이션 효과는 옮기지 못했습니다(도형은 그대로 보입니다).");
      if (R.deep(s.rec, 0x2EE0) || R.find(s.rec, 0x2EE0)) warn("메모(주석)는 옮기지 못했습니다.");
      const showMaster = fl & 1 ? "" : ' showMasterSp="0"';
      put(sp, HEAD + `<p:sld ${NS3}${show}${showMaster}><p:cSld>${bg}<p:spTree>${GRP}${shapes}</p:spTree></p:cSld><p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr>${trans}</p:sld>`, CTP + "slide+xml");
      // 노트
      const nl = notesById.get(s.atom.notes); const nrec = nl ? recOf(nl.pid) : null;
      if (nrec && nrec.type === 0x3F0) {
        const NC = partCtx("notes", scheme, m.styles);
        const nd = drawingOf(nrec); let body = "";
        const walk = (list) => { for (const k of list) { if (k.type === 0xF003) walk(R.kids(k).filter((x) => x.type === 0xF003 || x.type === 0xF004)); else if (k.type === 0xF004) { const q = readSp(k); if (q.ph && (q.ph.type === 12 || q.ph.type === 6) && !body) { const g = shapeText(q, NC, nl.texts); if (g && g.text) body = textXml(Object.assign({}, g, { type: 2 }), NC, { noBullets: true }); } } } };
        walk(nd.shapes);
        if (body) {
          hasNotes = true;
          const np = `ppt/notesSlides/notesSlide${n}.xml`;
          put(np, HEAD + `<p:notes ${NS3}><p:cSld><p:spTree>${GRP}<p:sp><p:nvSpPr><p:cNvPr id="2" name="슬라이드 이미지 개체 틀 1"/><p:cNvSpPr><a:spLocks noGrp="1" noRot="1" noChangeAspect="1"/></p:cNvSpPr><p:nvPr><p:ph type="sldImg"/></p:nvPr></p:nvSpPr><p:spPr/></p:sp><p:sp><p:nvSpPr><p:cNvPr id="3" name="슬라이드 노트 개체 틀 2"/><p:cNvSpPr><a:spLocks noGrp="1"/></p:cNvSpPr><p:nvPr><p:ph type="body" idx="1"/></p:nvPr></p:nvSpPr><p:spPr/><p:txBody><a:bodyPr/><a:lstStyle/>${body}</p:txBody></p:sp></p:spTree></p:cSld><p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr></p:notes>`, CTP + "notesSlide+xml");
          zip.file(relsPath(np), relsXml([{ id: "rId1", type: RT("notesMaster"), target: "../notesMasters/notesMaster1.xml" }, { id: "rId2", type: RT("slide"), target: `../slides/slide${n}.xml` }].concat(NC.rels.map((r, i) => ({ ...r, id: "rId" + (i + 3) })))));
          C.rel(RT("notesSlide"), `../notesSlides/notesSlide${n}.xml`);
        }
      }
      zip.file(relsPath(sp), relsXml(C.rels));
      sldIds.push(n);
    });
    void hasNotes;

    // ───────────── presentation · 기타 ─────────────
    const presRels = []; let pr = 0; const prel = (type, target) => { const id = "rId" + ++pr; presRels.push({ id, type, target }); return id; };
    const mIds = usedMasters.map((m, i) => `<p:sldMasterId id="${2147483648 + i}" r:id="${prel(RT("slideMaster"), `slideMasters/slideMaster${i + 1}.xml`)}"/>`).join("");
    const nmId = prel(RT("notesMaster"), "notesMasters/notesMaster1.xml");
    const sIds = sldIds.map((n, i) => `<p:sldId id="${256 + i}" r:id="${prel(RT("slide"), `slides/slide${n}.xml`)}"/>`).join("");
    for (let i = 1; i <= themeN; i++) prel(RT("theme"), `theme/theme${i}.xml`);
    prel(RT("presProps"), "presProps.xml"); prel(RT("viewProps"), "viewProps.xml"); prel(RT("tableStyles"), "tableStyles.xml");
    const defStyle = (() => { const C = partCtx("pres", m0.scheme, m0.styles); const L = m0.styles[4] || []; let x = ""; for (let i = 0; i < 5; i++) x += lvlXml(L[i] || { pf: {}, cf: {} }, i, C); return x; })();
    put("ppt/presentation.xml", HEAD + `<p:presentation ${NS3} saveSubsetFonts="1"><p:sldMasterIdLst>${mIds}</p:sldMasterIdLst><p:notesMasterIdLst><p:notesMasterId r:id="${nmId}"/></p:notesMasterIdLst>${sIds ? `<p:sldIdLst>${sIds}</p:sldIdLst>` : ""}<p:sldSz cx="${clamp(sW, 914400, 51206400)}" cy="${clamp(sH, 914400, 51206400)}"/><p:notesSz cx="${nW}" cy="${nH}"/><p:defaultTextStyle>${defStyle}</p:defaultTextStyle></p:presentation>`, CTP + "presentation.main+xml");
    zip.file("ppt/_rels/presentation.xml.rels", relsXml(presRels));
    put("ppt/presProps.xml", HEAD + `<p:presentationPr ${NS3}/>`, CTP + "presProps+xml");
    put("ppt/viewProps.xml", HEAD + `<p:viewPr ${NS3}><p:normalViewPr><p:restoredLeft sz="15620"/><p:restoredTop sz="94660"/></p:normalViewPr><p:gridSpacing cx="72008" cy="72008"/></p:viewPr>`, CTP + "viewProps+xml");
    put("ppt/tableStyles.xml", HEAD + `<a:tblStyleLst xmlns:a="${NSA}" def="{5C22544A-7EE6-4342-B048-85BDC9FD1C3A}"/>`, CTP + "tableStyles+xml");
    const iso = new Date().toISOString().replace(/\.\d+Z$/, "Z");
    put("docProps/core.xml", HEAD + `<cp:coreProperties xmlns:cp="http://schemas.openxmlformats.org/package/2006/metadata/core-properties" xmlns:dc="http://purl.org/dc/elements/1.1/" xmlns:dcterms="http://purl.org/dc/terms/" xmlns:dcmitype="http://purl.org/dc/dcmitype/" xmlns:xsi="http://www.w3.org/2001/XMLSchema-instance"><dcterms:created xsi:type="dcterms:W3CDTF">${iso}</dcterms:created><dcterms:modified xsi:type="dcterms:W3CDTF">${iso}</dcterms:modified></cp:coreProperties>`, "application/vnd.openxmlformats-package.core-properties+xml");
    put("docProps/app.xml", HEAD + `<Properties xmlns="http://schemas.openxmlformats.org/officeDocument/2006/extended-properties" xmlns:vt="http://schemas.openxmlformats.org/officeDocument/2006/docPropsVTypes"><Application>Hanjang ppt2pptx</Application><Slides>${sldIds.length}</Slides></Properties>`, "application/vnd.openxmlformats-officedocument.extended-properties+xml");
    zip.file("_rels/.rels", relsXml([{ id: "rId1", type: RT("officeDocument"), target: "ppt/presentation.xml" }, { id: "rId2", type: "http://schemas.openxmlformats.org/package/2006/relationships/metadata/core-properties", target: "docProps/core.xml" }, { id: "rId3", type: RT("extended-properties"), target: "docProps/app.xml" }]));
    zip.file("[Content_Types].xml", HEAD + `<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">${[...defaults].map(([e, t]) => `<Default Extension="${e}" ContentType="${t}"/>`).join("")}${overrides.map(([p, t]) => `<Override PartName="/${p}" ContentType="${t}"/>`).join("")}</Types>`);
    const bytes = await zip.generateAsync({ type: "uint8array", compression: "DEFLATE", compressionOptions: { level: 6 } });
    return { bytes, warnings: [...W] };
  }

  (G.FxConv || (G.FxConv = {})).ppt2pptx = ppt2pptx;
})();
