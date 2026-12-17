// 한장 에디터 — 옛 엑셀(.xls, BIFF8) 서식 읽기 · 직접 쓰기
// SheetJS 무료판은 xls 를 쓸 때 수식·서식·열 너비를 버리므로, 통합 문서 스트림(BIFF8)을 여기서 직접 만든다.
//   FxSheetXls.read(u8)   → 칸·열·행 서식(ExcelJS 모양 style 객체; 같은 XF 는 같은 객체)
//   FxSheetXls.write(model) → xls 바이트(Uint8Array). u8.skipped = 못 옮긴 수식 수, u8.dropped = 범위(65536행·256열) 밖이라 버린 칸 수
// 컴파운드 파일(CFB) 껍데기는 SheetJS 의 XLSX.CFB 를 쓴다. 바깥 요청 없음.
(function () {
  "use strict";
  const G = typeof window !== "undefined" ? window : globalThis;

  // ---------------- 색 ----------------
  const BASE8 = ["000000", "FFFFFF", "FF0000", "00FF00", "0000FF", "FFFF00", "FF00FF", "00FFFF"];
  const PAL = ["000000", "FFFFFF", "FF0000", "00FF00", "0000FF", "FFFF00", "FF00FF", "00FFFF", "800000", "008000", "000080", "808000", "800080", "008080", "C0C0C0", "808080", "9999FF", "993366", "FFFFCC", "CCFFFF", "660066", "FF8080", "0066CC", "CCCCFF", "000080", "FF00FF", "FFFF00", "00FFFF", "800080", "800000", "008080", "0000FF", "00CCFF", "CCFFFF", "CCFFCC", "FFFF99", "99CCFF", "FF99CC", "CC99FF", "FFCC99", "3366FF", "33CCCC", "99CC00", "FFCC00", "FF9900", "FF6600", "666699", "969696", "003366", "339966", "003300", "333300", "993300", "993366", "333399", "333333"];
  const THEME = ["FFFFFF", "000000", "E7E6E6", "44546A", "4472C4", "ED7D31", "A5A5A5", "FFC000", "5B9BD5", "70AD47", "0563C1", "954F72"];
  const INDEXED = BASE8.concat(PAL);
  // ExcelJS 색 → "RRGGBB" (없으면 null)
  function rgbOf(c) {
    if (!c) return null;
    let hex = null;
    if (typeof c === "string") hex = c.replace(/^#/, "").slice(-6);
    else if (c.argb) hex = String(c.argb).slice(-6);
    else if (c.theme != null) hex = THEME[c.theme] || null;
    else if (c.indexed != null) hex = c.indexed >= 64 ? null : INDEXED[c.indexed] || null;
    if (!hex || !/^[0-9a-f]{6}$/i.test(hex)) return null;
    hex = hex.toUpperCase();
    const t = c.tint || 0;
    if (t) {
      const f = (v) => Math.max(0, Math.min(255, Math.round(t < 0 ? v * (1 + t) : v + (255 - v) * t)));
      hex = [0, 2, 4].map((i) => f(parseInt(hex.slice(i, i + 2), 16)).toString(16).padStart(2, "0")).join("").toUpperCase();
    }
    return hex;
  }

  // ---------------- 숫자 서식(내장 0~49) ----------------
  const BUILTIN = { 0: "General", 1: "0", 2: "0.00", 3: "#,##0", 4: "#,##0.00", 9: "0%", 10: "0.00%", 11: "0.00E+00", 12: "# ?/?", 13: "# ??/??", 14: "mm-dd-yy", 15: "d-mmm-yy", 16: "d-mmm", 17: "mmm-yy", 18: "h:mm AM/PM", 19: "h:mm:ss AM/PM", 20: "h:mm", 21: "h:mm:ss", 22: "m/d/yy h:mm", 37: "#,##0 ;(#,##0)", 38: "#,##0 ;[Red](#,##0)", 39: "#,##0.00;(#,##0.00)", 40: "#,##0.00;[Red](#,##0.00)", 45: "mm:ss", 46: "[h]:mm:ss", 47: "mmss.0", 48: "##0.0E+0", 49: "@" };
  const BUILTIN_REV = new Map(Object.entries(BUILTIN).map(([k, v]) => [v, +k]));
  BUILTIN_REV.set("m/d/yy", 14); BUILTIN_REV.set("General", 0);

  const BORDER = ["", "thin", "medium", "dashed", "dotted", "thick", "double", "hair", "mediumDashed", "dashDot", "mediumDashDot", "dashDotDot", "mediumDashDotDot", "slantDashDot"];
  const BORDER_REV = new Map(BORDER.map((b, i) => [b, i]));
  const PATTERN = ["none", "solid", "mediumGray", "darkGray", "lightGray", "darkHorizontal", "darkVertical", "darkDown", "darkUp", "darkGrid", "darkTrellis", "lightHorizontal", "lightVertical", "lightDown", "lightUp", "lightGrid", "lightTrellis", "gray125", "gray0625"];
  const PATTERN_REV = new Map(PATTERN.map((p, i) => [p, i]));
  const HALIGN = ["general", "left", "center", "right", "fill", "justify", "centerContinuous", "distributed"];
  const VALIGN = ["top", "middle", "bottom", "justify", "distributed"];
  const ERRS = { "#NULL!": 0x00, "#DIV/0!": 0x07, "#VALUE!": 0x0f, "#REF!": 0x17, "#NAME?": 0x1d, "#NUM!": 0x24, "#N/A": 0x2a };

  // =====================================================================
  // 읽기 — 서식만
  // =====================================================================
  function workbookStream(u8) {
    const CFB = G.XLSX && G.XLSX.CFB; if (!CFB) throw new Error("XLSX.CFB 없음");
    const cfb = CFB.read(u8, { type: "array" });
    const e = CFB.find(cfb, "Workbook") || CFB.find(cfb, "/Workbook");
    if (!e || !e.content) return null;
    const c = e.content; return c instanceof Uint8Array ? c : Uint8Array.from(c);
  }
  function read(u8) {
    const out = { sheets: [] };
    let s;
    try { s = workbookStream(u8); } catch { return out; }
    if (!s) return out;
    const dv = new DataView(s.buffer, s.byteOffset, s.byteLength);
    const u16 = (p) => dv.getUint16(p, true), u32 = (p) => dv.getUint32(p, true);
    // XLUnicodeString 조각 읽기
    const str = (p, cch, hi) => { let t = ""; if (hi) for (let i = 0; i < cch; i++) t += String.fromCharCode(u16(p + i * 2)); else for (let i = 0; i < cch; i++) t += String.fromCharCode(s[p + i]); return t; };
    const fonts = [], fmts = {}, xfs = [], bound = [];
    let pal = PAL.slice(), pos = 0;
    // 첫 BOF 가 BIFF8 이 아니면 포기
    if (s.length < 8 || u16(0) !== 0x0809 || u16(4) !== 0x0600) return out;
    // 전역 부분
    while (pos + 4 <= s.length) {
      const t = u16(pos), n = u16(pos + 2), p = pos + 4; pos = p + n;
      if (t === 0x2f) return out;   // FILEPASS(암호)
      if (t === 0x31) { const cch = s[p + 14], hi = s[p + 15] & 1; fonts.push({ h: u16(p), grbit: u16(p + 2), icv: u16(p + 4), bls: u16(p + 6), sss: u16(p + 8), uls: s[p + 10], name: str(p + 16, cch, hi) }); }
      else if (t === 0x41e) { const cch = u16(p + 2), hi = s[p + 4] & 1; fmts[u16(p)] = str(p + 5, cch, hi); }
      else if (t === 0xe0) xfs.push({ ifnt: u16(p), ifmt: u16(p + 2), flags: u16(p + 4), al: s[p + 6], trot: s[p + 7], ind: s[p + 8], b1: u32(p + 10), b2: u32(p + 14), col: u16(p + 18) });
      else if (t === 0x92) { const n2 = u16(p); for (let i = 0; i < n2 && i < 56; i++) pal[i] = [0, 1, 2].map((j) => s[p + 2 + i * 4 + j].toString(16).padStart(2, "0")).join("").toUpperCase(); }
      else if (t === 0x85) { const cch = s[p + 6], hi = s[p + 7] & 1; bound.push({ pos: u32(p), hidden: s[p + 4] & 3, dt: s[p + 5], name: str(p + 8, cch, hi) }); }
      else if (t === 0x0a) break;
    }
    const icvHex = (i) => (i < 8 ? BASE8[i] : i < 64 ? pal[i - 8] : null);
    const fontAt = (i) => fonts[i >= 4 ? i - 1 : i];
    const f0 = fonts[0];
    // XF → style (같은 XF 는 같은 객체)
    const cache = new Map();
    function styleOf(ix) {
      if (ix === 15 || ix == null) return null;
      if (cache.has(ix)) return cache.get(ix);
      const x = xfs[ix]; let st = null;
      if (x && !(x.flags & 4)) {
        st = {};
        if (x.ifmt) { const f = fmts[x.ifmt] != null ? fmts[x.ifmt] : BUILTIN[x.ifmt]; if (f && f !== "General") st.numFmt = f; }
        const f = fontAt(x.ifnt);
        if (f && (!f0 || f.name !== f0.name || f.h !== f0.h || f.bls !== f0.bls || f.grbit !== f0.grbit || f.uls !== f0.uls || f.icv !== f0.icv)) {
          const font = { name: f.name, size: f.h / 20 };
          if (f.bls >= 700) font.bold = true;
          if (f.grbit & 2) font.italic = true;
          if (f.grbit & 8) font.strike = true;
          if (f.uls) font.underline = f.uls === 2 ? "double" : f.uls === 0x21 ? "singleAccounting" : f.uls === 0x22 ? "doubleAccounting" : true;
          if (f.sss === 1) font.vertAlign = "superscript"; else if (f.sss === 2) font.vertAlign = "subscript";
          const c = icvHex(f.icv); if (c) font.color = { argb: "FF" + c };
          st.font = font;
        }
        const ha = x.al & 7, wrap = !!(x.al & 8), va = (x.al >> 4) & 7, ind = x.ind & 15;
        if (ha || wrap || va !== 2 || ind || x.trot) {
          const a = {};
          if (ha) a.horizontal = HALIGN[ha];
          if (va !== 2 && VALIGN[va]) a.vertical = VALIGN[va];
          if (wrap) a.wrapText = true;
          if (ind) a.indent = ind;
          if (x.trot) a.textRotation = x.trot === 255 ? "vertical" : x.trot > 90 ? -(x.trot - 90) : x.trot;
          st.alignment = a;
        }
        const b = {}, side = (dg, icv) => { const o = { style: BORDER[dg] || "thin" }; const c = icvHex(icv); if (c) o.color = { argb: "FF" + c }; return o; };
        const dl = x.b1 & 15, dr = (x.b1 >> 4) & 15, dt = (x.b1 >> 8) & 15, db = (x.b1 >> 12) & 15;
        if (dl) b.left = side(dl, (x.b1 >>> 16) & 0x7f); if (dr) b.right = side(dr, (x.b1 >>> 23) & 0x7f);
        if (dt) b.top = side(dt, x.b2 & 0x7f); if (db) b.bottom = side(db, (x.b2 >>> 7) & 0x7f);
        if (Object.keys(b).length) st.border = b;
        const fls = (x.b2 >>> 26) & 0x3f, fg = x.col & 0x7f, bg = (x.col >> 7) & 0x7f;
        if (fls) {
          const fl = { type: "pattern", pattern: PATTERN[fls] || "solid" };
          const c1 = icvHex(fg), c2 = icvHex(bg);
          if (c1) fl.fgColor = { argb: "FF" + c1 };
          if (c2 && fls !== 1) fl.bgColor = { argb: "FF" + c2 };
          if (fls !== 1 || c1) st.fill = fl;
        }
        if (!Object.keys(st).length) st = null;
      }
      cache.set(ix, st); return st;
    }
    // 시트마다
    for (const b of bound) {
      const sh = { name: b.name, cellStyle: new Map(), colStyle: new Map(), cols: new Map(), rows: new Map(), defW: null, defH: null, freeze: null, merges: [] };
      out.sheets.push(sh);
      if (b.dt !== 0 || b.pos + 8 > s.length || u16(b.pos) !== 0x0809) continue;
      let q = b.pos; let frozen = false, pane = null;
      const put = (r, c, ix) => { const st = styleOf(ix); if (st) sh.cellStyle.set(r + ":" + c, st); };
      while (q + 4 <= s.length) {
        const t = u16(q), n = u16(q + 2), p = q + 4; q = p + n;
        if (t === 0x0a) break;
        switch (t) {
          case 0x203: case 0xfd: case 0x204: case 0x27e: case 0x201: case 0x205: case 0x06: case 0xd6: put(u16(p), u16(p + 2), u16(p + 4)); break;
          case 0xbd: { const r = u16(p), c0 = u16(p + 2), k = (n - 6) / 6; for (let i = 0; i < k; i++) put(r, c0 + i, u16(p + 4 + i * 6)); break; }
          case 0xbe: { const r = u16(p), c0 = u16(p + 2), k = (n - 6) / 2; for (let i = 0; i < k; i++) put(r, c0 + i, u16(p + 4 + i * 2)); break; }
          case 0x7d: { const a = u16(p), z = u16(p + 2), w = u16(p + 4), ix = u16(p + 6), fl = u16(p + 8); const st = styleOf(ix); for (let c = a; c <= Math.min(z, 255); c++) { sh.cols.set(c, { wpx: Math.round(w / 256 * 7 + 5), hidden: !!(fl & 1) }); if (st) sh.colStyle.set(c, st); } break; }
          case 0x208: { const r = u16(p), h = u16(p + 6) & 0x7fff, fl = u32(p + 12); if ((fl & 0x40) || (fl & 0x20)) sh.rows.set(r, { hpx: Math.round(h / 15), hidden: !!(fl & 0x20) }); break; }
          case 0x55: sh.defW = Math.round(u16(p) * 7 + 5); break;
          case 0x225: sh.defH = Math.round(u16(p + 2) / 15); break;
          case 0x23e: frozen = !!(u16(p) & 8); break;
          case 0x41: pane = { c: u16(p), r: u16(p + 2) }; break;
          case 0xe5: { const k = u16(p); for (let i = 0; i < k; i++) { const o = p + 2 + i * 8; sh.merges.push({ r1: u16(o), r2: u16(o + 2), c1: u16(o + 4), c2: u16(o + 6) }); } break; }
        }
      }
      if (frozen && pane && (pane.r || pane.c)) sh.freeze = { r: pane.r, c: pane.c };
    }
    return out;
  }

  // =====================================================================
  // 쓰기 도구 — 늘어나는 바이트 버퍼
  // =====================================================================
  class W {
    constructor(n = 1 << 16) { this.b = new Uint8Array(n); this.v = new DataView(this.b.buffer); this.p = 0; }
    need(k) { if (this.p + k <= this.b.length) return; let n = this.b.length * 2; while (n < this.p + k) n *= 2; const nb = new Uint8Array(n); nb.set(this.b.subarray(0, this.p)); this.b = nb; this.v = new DataView(nb.buffer); }
    u8(x) { this.need(1); this.b[this.p++] = x & 255; }
    u16(x) { this.need(2); this.v.setUint16(this.p, x & 0xffff, true); this.p += 2; }
    u32(x) { this.need(4); this.v.setUint32(this.p, x >>> 0, true); this.p += 4; }
    f64(x) { this.need(8); this.v.setFloat64(this.p, x, true); this.p += 8; }
    bytes(a) { this.need(a.length); this.b.set(a, this.p); this.p += a.length; }
    chars(t, wide) { const n = t.length; this.need(n * 2); if (wide) for (let i = 0; i < n; i++) { this.v.setUint16(this.p, t.charCodeAt(i), true); this.p += 2; } else for (let i = 0; i < n; i++) this.b[this.p++] = t.charCodeAt(i); }
    begin(t) { this.u16(t); const at = this.p; this.u16(0); return at; }
    end(at) { this.v.setUint16(at, this.p - at - 2, true); }
    rec(t, fn) { const a = this.begin(t); if (fn) fn(this); this.end(a); }
    out() { return this.b.slice(0, this.p); }
  }
  const isWide = (t) => { for (let i = 0; i < t.length; i++) if (t.charCodeAt(i) > 255) return true; return false; };
  const shortStr = (w, t) => { t = String(t).slice(0, 255); const wide = isWide(t); w.u8(t.length); w.u8(wide ? 1 : 0); w.chars(t, wide); };
  const longStr = (w, t) => { t = String(t).slice(0, 32767); const wide = isWide(t); w.u16(t.length); w.u8(wide ? 1 : 0); w.chars(t, wide); };

  // =====================================================================
  // 수식 → BIFF8 토큰(RPN)
  // =====================================================================
  // 이름: [번호, 최소 인수, 최대 인수]  (최소=최대면 ptgFunc, 아니면 ptgFuncVar)
  const FTAB = {};
  const V = 30;
  [["COUNT", 0, 0, V], ["IF", 1, 2, 3], ["ISNA", 2, 1, 1], ["ISERROR", 3, 1, 1], ["SUM", 4, 0, V], ["AVERAGE", 5, 1, V], ["MIN", 6, 1, V], ["MAX", 7, 1, V], ["ROW", 8, 0, 1], ["COLUMN", 9, 0, 1], ["NA", 10, 0, 0], ["NPV", 11, 2, V], ["STDEV", 12, 1, V], ["DOLLAR", 13, 1, 2], ["FIXED", 14, 1, 3], ["SIN", 15, 1, 1], ["COS", 16, 1, 1], ["TAN", 17, 1, 1], ["ATAN", 18, 1, 1], ["PI", 19, 0, 0], ["SQRT", 20, 1, 1], ["EXP", 21, 1, 1], ["LN", 22, 1, 1], ["LOG10", 23, 1, 1], ["ABS", 24, 1, 1], ["INT", 25, 1, 1], ["SIGN", 26, 1, 1], ["ROUND", 27, 2, 2], ["LOOKUP", 28, 2, 3], ["INDEX", 29, 2, 4], ["REPT", 30, 2, 2], ["MID", 31, 3, 3], ["LEN", 32, 1, 1], ["VALUE", 33, 1, 1], ["AND", 36, 1, V], ["OR", 37, 1, V], ["NOT", 38, 1, 1], ["MOD", 39, 2, 2], ["DCOUNT", 40, 3, 3], ["DSUM", 41, 3, 3], ["DAVERAGE", 42, 3, 3], ["DMIN", 43, 3, 3], ["DMAX", 44, 3, 3], ["DSTDEV", 45, 3, 3], ["VAR", 46, 1, V], ["DVAR", 47, 3, 3], ["TEXT", 48, 2, 2], ["LINEST", 49, 1, 4], ["TREND", 50, 1, 4], ["LOGEST", 51, 1, 4], ["GROWTH", 52, 1, 4], ["PV", 56, 3, 5], ["FV", 57, 3, 5], ["NPER", 58, 3, 5], ["PMT", 59, 3, 5], ["RATE", 60, 3, 6], ["MIRR", 61, 3, 3], ["IRR", 62, 1, 2], ["RAND", 63, 0, 0], ["MATCH", 64, 2, 3], ["DATE", 65, 3, 3], ["TIME", 66, 3, 3], ["DAY", 67, 1, 1], ["MONTH", 68, 1, 1], ["YEAR", 69, 1, 1], ["WEEKDAY", 70, 1, 2], ["HOUR", 71, 1, 1], ["MINUTE", 72, 1, 1], ["SECOND", 73, 1, 1], ["NOW", 74, 0, 0], ["AREAS", 75, 1, 1], ["ROWS", 76, 1, 1], ["COLUMNS", 77, 1, 1], ["OFFSET", 78, 3, 5], ["SEARCH", 82, 2, 3], ["TRANSPOSE", 83, 1, 1], ["TYPE", 86, 1, 1], ["ATAN2", 97, 2, 2], ["ASIN", 98, 1, 1], ["ACOS", 99, 1, 1], ["CHOOSE", 100, 2, V], ["HLOOKUP", 101, 3, 4], ["VLOOKUP", 102, 3, 4], ["ISREF", 105, 1, 1], ["LOG", 109, 1, 2], ["CHAR", 111, 1, 1], ["LOWER", 112, 1, 1], ["UPPER", 113, 1, 1], ["PROPER", 114, 1, 1], ["LEFT", 115, 1, 2], ["RIGHT", 116, 1, 2], ["EXACT", 117, 2, 2], ["TRIM", 118, 1, 1], ["REPLACE", 119, 4, 4], ["SUBSTITUTE", 120, 3, 4], ["CODE", 121, 1, 1], ["FIND", 124, 2, 3], ["CELL", 125, 1, 2], ["ISERR", 126, 1, 1], ["ISTEXT", 127, 1, 1], ["ISNUMBER", 128, 1, 1], ["ISBLANK", 129, 1, 1], ["T", 130, 1, 1], ["N", 131, 1, 1], ["DATEVALUE", 140, 1, 1], ["TIMEVALUE", 141, 1, 1], ["SLN", 142, 3, 3], ["SYD", 143, 4, 4], ["DDB", 144, 4, 5], ["INDIRECT", 148, 1, 2], ["CLEAN", 162, 1, 1], ["MDETERM", 163, 1, 1], ["MINVERSE", 164, 1, 1], ["MMULT", 165, 2, 2], ["IPMT", 167, 4, 6], ["PPMT", 168, 4, 6], ["COUNTA", 169, 0, V], ["PRODUCT", 183, 0, V], ["FACT", 184, 1, 1], ["DPRODUCT", 189, 3, 3], ["ISNONTEXT", 190, 1, 1], ["STDEVP", 193, 1, V], ["VARP", 194, 1, V], ["DSTDEVP", 195, 3, 3], ["DVARP", 196, 3, 3], ["TRUNC", 197, 1, 2], ["ISLOGICAL", 198, 1, 1], ["DCOUNTA", 199, 3, 3], ["ROUNDUP", 212, 2, 2], ["ROUNDDOWN", 213, 2, 2], ["RANK", 216, 2, 3], ["ADDRESS", 219, 2, 5], ["DAYS360", 220, 2, 3], ["TODAY", 221, 0, 0], ["VDB", 222, 5, 7], ["MEDIAN", 227, 1, V], ["SUMPRODUCT", 228, 1, V], ["SINH", 229, 1, 1], ["COSH", 230, 1, 1], ["TANH", 231, 1, 1], ["ASINH", 232, 1, 1], ["ACOSH", 233, 1, 1], ["ATANH", 234, 1, 1], ["DGET", 235, 3, 3], ["INFO", 244, 1, 1], ["DB", 247, 4, 5], ["FREQUENCY", 252, 2, 2], ["ERROR.TYPE", 261, 1, 1], ["AVEDEV", 269, 1, V], ["BETADIST", 270, 3, 5], ["GAMMALN", 271, 1, 1], ["BETAINV", 272, 3, 5], ["BINOMDIST", 273, 4, 4], ["CHIDIST", 274, 2, 2], ["CHIINV", 275, 2, 2], ["COMBIN", 276, 2, 2], ["CONFIDENCE", 277, 3, 3], ["CRITBINOM", 278, 3, 3], ["EVEN", 279, 1, 1], ["EXPONDIST", 280, 3, 3], ["FDIST", 281, 3, 3], ["FINV", 282, 3, 3], ["FISHER", 283, 1, 1], ["FISHERINV", 284, 1, 1], ["FLOOR", 285, 2, 2], ["GAMMADIST", 286, 4, 4], ["GAMMAINV", 287, 3, 3], ["CEILING", 288, 2, 2], ["HYPGEOMDIST", 289, 4, 4], ["LOGNORMDIST", 290, 3, 3], ["LOGINV", 291, 3, 3], ["NEGBINOMDIST", 292, 3, 3], ["NORMDIST", 293, 4, 4], ["NORMSDIST", 294, 1, 1], ["NORMINV", 295, 3, 3], ["NORMSINV", 296, 1, 1], ["STANDARDIZE", 297, 3, 3], ["ODD", 298, 1, 1], ["PERMUT", 299, 2, 2], ["POISSON", 300, 3, 3], ["TDIST", 301, 3, 3], ["WEIBULL", 302, 4, 4], ["SUMXMY2", 303, 2, 2], ["SUMX2MY2", 304, 2, 2], ["SUMX2PY2", 305, 2, 2], ["CHITEST", 306, 2, 2], ["CORREL", 307, 2, 2], ["COVAR", 308, 2, 2], ["FORECAST", 309, 3, 3], ["FTEST", 310, 2, 2], ["INTERCEPT", 311, 2, 2], ["PEARSON", 312, 2, 2], ["RSQ", 313, 2, 2], ["STEYX", 314, 2, 2], ["SLOPE", 315, 2, 2], ["TTEST", 316, 4, 4], ["PROB", 317, 3, 4], ["DEVSQ", 318, 1, V], ["GEOMEAN", 319, 1, V], ["HARMEAN", 320, 1, V], ["SUMSQ", 321, 0, V], ["KURT", 322, 1, V], ["SKEW", 323, 1, V], ["ZTEST", 324, 2, 3], ["LARGE", 325, 2, 2], ["SMALL", 326, 2, 2], ["QUARTILE", 327, 2, 2], ["PERCENTILE", 328, 2, 2], ["PERCENTRANK", 329, 2, 3], ["MODE", 330, 1, V], ["TRIMMEAN", 331, 2, 2], ["TINV", 332, 2, 2], ["CONCATENATE", 336, 1, V], ["POWER", 337, 2, 2], ["RADIANS", 342, 1, 1], ["DEGREES", 343, 1, 1], ["SUBTOTAL", 344, 2, V], ["SUMIF", 345, 2, 3], ["COUNTIF", 346, 2, 2], ["COUNTBLANK", 347, 1, 1], ["ISPMT", 350, 4, 4], ["DATEDIF", 351, 3, 3], ["ROMAN", 354, 1, 2], ["GETPIVOTDATA", 358, 2, V], ["HYPERLINK", 359, 1, 2], ["PHONETIC", 360, 1, 1], ["AVERAGEA", 361, 1, V], ["MAXA", 362, 1, V], ["MINA", 363, 1, V], ["STDEVPA", 364, 1, V], ["VARPA", 365, 1, V], ["STDEVA", 366, 1, V], ["VARA", 367, 1, V]]
    .forEach(([n, id, a, b]) => { FTAB[n] = [id, a, b]; });
  // 같은 뜻 다른 이름
  for (const [a, b] of [["STDEV.S", "STDEV"], ["STDEV.P", "STDEVP"], ["VAR.S", "VAR"], ["VAR.P", "VARP"], ["MODE.SNGL", "MODE"], ["PERCENTILE.INC", "PERCENTILE"], ["QUARTILE.INC", "QUARTILE"], ["RANK.EQ", "RANK"], ["NORM.DIST", "NORMDIST"], ["NORM.S.DIST", "NORMSDIST"], ["NORM.INV", "NORMINV"], ["NORM.S.INV", "NORMSINV"], ["CEILING.MATH", null], ["FORECAST.LINEAR", "FORECAST"]]) if (b) FTAB[a] = FTAB[b];
  // BIFF8 에 번호가 없는 함수 → 추가 기능 함수(번호 255 + 외부 이름)로. 엑셀 2007+ 함수는 _xlfn. 이 붙는다
  const ADDIN = new Set(["EDATE", "EOMONTH", "NETWORKDAYS", "WORKDAY", "WEEKNUM", "ISEVEN", "ISODD", "YEARFRAC", "MROUND", "QUOTIENT", "GCD", "LCM", "RANDBETWEEN", "SERIESSUM", "SQRTPI", "MULTINOMIAL", "FACTDOUBLE", "CONVERT", "DEC2BIN", "DEC2HEX", "DEC2OCT", "BIN2DEC", "HEX2DEC", "OCT2DEC", "DELTA", "GESTEP", "ERF", "ERFC", "EFFECT", "NOMINAL", "XIRR", "XNPV", "CUMIPMT", "CUMPRINC", "DOLLARDE", "DOLLARFR"]);
  const XLFN = new Set(["IFERROR", "SUMIFS", "COUNTIFS", "AVERAGEIF", "AVERAGEIFS", "IFS", "MAXIFS", "MINIFS", "SWITCH", "IFNA", "CONCAT", "TEXTJOIN", "XLOOKUP", "XMATCH", "DAYS", "ISOWEEKNUM", "XOR", "UNICHAR", "UNICODE", "NUMBERVALUE", "AGGREGATE", "SEQUENCE", "UNIQUE", "SORT", "FILTER"]);

  const MAXROW = 65535, MAXCOL = 255;
  function colIdx(s) { let n = 0; for (const ch of s.toUpperCase()) n = n * 26 + ch.charCodeAt(0) - 64; return n - 1; }
  const RX = {
    sheet: /(?:'((?:[^']|'')+)'|([A-Za-z_À-￿][\w.À-￿]*))!/y,
    cell: /(\$?)([A-Za-z]{1,3})(\$?)(\d+)(?::(\$?)([A-Za-z]{1,3})(\$?)(\d+))?(?![\w(.!])/y,
    cols: /(\$?)([A-Za-z]{1,3}):(\$?)([A-Za-z]{1,3})(?![\w(.!])/y,
    rows: /(\$?)(\d+):(\$?)(\d+)(?![\w(.])/y,
    num: /(\d+\.?\d*|\.\d+)([eE][-+]?\d+)?/y,
    id: /[A-Za-z_\\À-￿][\w.À-￿]*/y,
    err: /#(NULL!|DIV\/0!|VALUE!|REF!|NAME\?|NUM!|N\/A)/y,
    ws: /\s+/y,
  };
  const at = (re, f, i) => { re.lastIndex = i; const m = re.exec(f); return m ? [m, re.lastIndex] : null; };
  function tokenize(f) {
    const out = []; let i = 0;
    while (i < f.length) {
      let r, ch = f[i];
      if ((r = at(RX.ws, f, i))) { i = r[1]; continue; }
      if (ch === '"') { let s = ""; i++; for (;;) { if (i >= f.length) throw new Error("문자열"); if (f[i] === '"') { if (f[i + 1] === '"') { s += '"'; i += 2; continue; } i++; break; } s += f[i++]; } out.push({ t: "str", v: s }); continue; }
      if ((r = at(RX.err, f, i))) { out.push({ t: "err", v: r[0][0] }); i = r[1]; continue; }
      // 시트 이름 앞붙이
      let sheet = null, j = i;
      if (ch === "'" || /[A-Za-z_À-￿]/.test(ch)) { const m = at(RX.sheet, f, i); if (m) { sheet = m[0][1] != null ? m[0][1].replace(/''/g, "'") : m[0][2]; j = m[1]; } }
      const prevOk = !out.length || out[out.length - 1].t !== "ref";
      if ((r = at(RX.cell, f, j)) && prevOk) {
        const m = r[0], c1 = colIdx(m[2]), r1 = +m[4] - 1;
        const tk = { t: "ref", sheet, c1, r1, ac1: !!m[1], ar1: !!m[3], c2: c1, r2: r1, ac2: !!m[1], ar2: !!m[3], area: false };
        if (m[6]) Object.assign(tk, { c2: colIdx(m[6]), r2: +m[8] - 1, ac2: !!m[5], ar2: !!m[7], area: true });
        out.push(tk); i = r[1]; continue;
      }
      if ((r = at(RX.cols, f, j))) { const m = r[0]; out.push({ t: "ref", sheet, area: true, c1: colIdx(m[2]), c2: colIdx(m[4]), ac1: !!m[1], ac2: !!m[3], r1: 0, r2: MAXROW, ar1: true, ar2: true }); i = r[1]; continue; }
      if ((r = at(RX.rows, f, j)) && (sheet || /\$|\d/.test(ch))) { const m = r[0]; if (m[0].includes(":") && (sheet || !/^\d+(\.\d)/.test(f.slice(i)))) { out.push({ t: "ref", sheet, area: true, r1: +m[2] - 1, r2: +m[4] - 1, ar1: !!m[1], ar2: !!m[3], c1: 0, c2: MAXCOL, ac1: true, ac2: true }); i = r[1]; continue; } }
      if (sheet) throw new Error("시트 참조");
      if ((r = at(RX.num, f, i))) { out.push({ t: "num", v: Number(r[0][0]) }); i = r[1]; continue; }
      if ((r = at(RX.id, f, i))) {
        let name = r[0][0]; i = r[1];
        const k = at(RX.ws, f, i); const nx = f[k ? k[1] : i];
        if (nx === "(") { out.push({ t: "fn", v: name.toUpperCase().replace(/^_XLFN\.|^_XLWS\./, "") }); i = (k ? k[1] : i) + 1; continue; }
        if (/^(TRUE|FALSE)$/i.test(name)) { out.push({ t: "bool", v: /^TRUE$/i.test(name) }); continue; }
        out.push({ t: "name", v: name }); continue;
      }
      const two = f.substr(i, 2);
      if (two === "<>" || two === "<=" || two === ">=") { out.push({ t: "op", v: two }); i += 2; continue; }
      if ("+-*/^&=<>".includes(ch)) { out.push({ t: "op", v: ch }); i++; continue; }
      if (ch === "%") { out.push({ t: "%" }); i++; continue; }
      if (ch === "(" || ch === ")" || ch === ",") { out.push({ t: ch }); i++; continue; }
      if (ch === ";") { out.push({ t: "," }); i++; continue; }
      throw new Error("모르는 글자 " + ch);
    }
    return out;
  }
  const BINOP = { "+": 0x03, "-": 0x04, "*": 0x05, "/": 0x06, "^": 0x07, "&": 0x08, "<": 0x09, "<=": 0x0a, "=": 0x0b, ">=": 0x0c, ">": 0x0d, "<>": 0x0e };
  const PREC = [["=", "<>", "<", ">", "<=", ">="], ["&"], ["+", "-"], ["*", "/"], ["^"]];
  // ctx: { sheetIdx(name)→i|-1, xti(i)→ixti, nameIdx(name)→1-based|0, addin(name)→{ixti,iname} }
  function compile(f, ctx) {
    const toks = tokenize(f); let k = 0;
    const w = new W(64); let ntok = 0;
    const peek = () => toks[k], next = () => toks[k++];
    const colF = (c, abs, rowAbs) => (c & 0x3fff) | (abs ? 0 : 0x4000) | (rowAbs ? 0 : 0x8000);
    function emitRef(t) {
      if (t.r1 > MAXROW || t.r2 > MAXROW || t.c1 > MAXCOL || t.c2 > MAXCOL) throw new Error("범위 밖");
      let ixti = -1;
      if (t.sheet != null) { const si = ctx.sheetIdx(t.sheet); if (si < 0) throw new Error("모르는 시트"); ixti = ctx.xti(si); }
      const lo = (a, b) => Math.min(a, b);
      const r1 = lo(t.r1, t.r2), r2 = Math.max(t.r1, t.r2), c1 = lo(t.c1, t.c2), c2 = Math.max(t.c1, t.c2);
      ntok++;
      if (!t.area) {
        if (ixti >= 0) { w.u8(0x5a); w.u16(ixti); } else w.u8(0x44);
        w.u16(r1); w.u16(colF(c1, t.ac1, t.ar1));
      } else {
        if (ixti >= 0) { w.u8(0x5b); w.u16(ixti); } else w.u8(0x45);
        w.u16(r1); w.u16(r2); w.u16(colF(c1, t.ac1, t.ar1)); w.u16(colF(c2, t.ac2, t.ar2));
      }
    }
    function primary() {
      const t = next(); if (!t) throw new Error("끝");
      if (t.t === "num") { ntok++; if (Number.isInteger(t.v) && t.v >= 0 && t.v <= 65535) { w.u8(0x1e); w.u16(t.v); } else { w.u8(0x1f); w.f64(t.v); } return; }
      if (t.t === "str") { ntok++; if (t.v.length > 255) throw new Error("긴 문자열"); w.u8(0x17); shortStr(w, t.v); return; }
      if (t.t === "bool") { ntok++; w.u8(0x1d); w.u8(t.v ? 1 : 0); return; }
      if (t.t === "err") { ntok++; w.u8(0x1c); w.u8(ERRS[t.v]); return; }
      if (t.t === "ref") return emitRef(t);
      if (t.t === "name") { const i = ctx.nameIdx(t.v); if (!i) throw new Error("모르는 이름 " + t.v); ntok++; w.u8(0x43); w.u32(i); return; }
      if (t.t === "(") { expr(0); if (!peek() || peek().t !== ")") throw new Error(")"); k++; ntok++; w.u8(0x15); return; }
      if (t.t === "fn") return call(t.v);
      throw new Error("모르는 토큰");
    }
    function call(name) {
      const ft = FTAB[name];
      let ax = null;
      if (!ft) { if (!(ADDIN.has(name) || XLFN.has(name))) throw new Error("모르는 함수 " + name); ax = ctx.addin(XLFN.has(name) ? "_xlfn." + name : name); ntok++; w.u8(0x39); w.u16(ax.ixti); w.u32(ax.iname); }
      let argc = 0;
      if (peek() && peek().t === ")") k++;
      else for (;;) {
        const p = peek();
        if (p && (p.t === "," || p.t === ")")) { ntok++; w.u8(0x16); }
        else {
          const s = w.p, n0 = ntok; expr(0);
          // 인수가 참조 하나뿐이면 참조 형(R)으로
          if (ntok === n0 + 1 && [0x44, 0x45, 0x5a, 0x5b, 0x43].includes(w.b[s])) w.b[s] -= 0x20;
        }
        argc++;
        const q = next(); if (!q) throw new Error("괄호");
        if (q.t === ")") break; if (q.t !== ",") throw new Error(",");
      }
      ntok++;
      if (ax) { w.u8(0x42); w.u8(argc + 1); w.u16(0x00ff); return; }
      const [id, mn, mx] = ft;
      if (argc < mn || argc > mx) throw new Error("인수 수 " + name);
      if (mn === mx) { w.u8(0x41); w.u16(id); } else { w.u8(0x42); w.u8(argc); w.u16(id); }
    }
    function unary() {
      const t = peek();
      if (t && t.t === "op" && (t.v === "-" || t.v === "+")) { k++; unary(); ntok++; w.u8(t.v === "-" ? 0x13 : 0x12); return; }
      primary();
      while (peek() && peek().t === "%") { k++; ntok++; w.u8(0x14); }
    }
    function expr(lv) {
      if (lv >= PREC.length) return unary();
      expr(lv + 1);
      for (;;) { const t = peek(); if (!t || t.t !== "op" || !PREC[lv].includes(t.v)) break; k++; expr(lv + 1); ntok++; w.u8(BINOP[t.v]); }
    }
    expr(0);
    if (k !== toks.length) throw new Error("남은 토큰");
    const out = w.out(); if (out.length > 1800) throw new Error("긴 수식");
    return out;
  }

  // =====================================================================
  // 쓰기
  // =====================================================================
  function write(model) {
    const CFB = G.XLSX && G.XLSX.CFB; if (!CFB) throw new Error("XLSX.CFB 없음");
    const sheets = model.sheets || [];
    let skipped = 0, dropped = 0;

    // ---- 색 판 ----
    const pal = PAL.slice(), want = new Set(), slotOf = new Map();
    const noteColor = (c) => { const h = rgbOf(c); if (h) want.add(h); };
    // ---- 서식 모으기 ----
    const fontKeys = new Map(), fontList = [], fmtKeys = new Map(), xfKeys = new Map(), xfList = [];
    const sKey = new WeakMap();
    function prepStyle(s) {
      if (!s || typeof s !== "object") return;
      if (sKey.has(s)) return;
      const f = s.font || {};
      noteColor(f.color);
      if (s.fill) { noteColor(s.fill.fgColor); noteColor(s.fill.bgColor); }
      if (s.border) for (const k of ["top", "left", "bottom", "right"]) if (s.border[k]) noteColor(s.border[k].color);
      sKey.set(s, null);
    }
    for (const sh of sheets) { if (sh.tabColor) noteColor(sh.tabColor); for (const c of sh.cells || []) prepStyle(c.s); for (const c of sh.cols || []) prepStyle(c.s); }
    // 색 자리 정하기: 기본 판에 똑같은 색이 있으면 그대로, 아니면 겹치는 자리(24~31)부터 덮어쓰기
    const freeSlots = [16, 17, 18, 19, 20, 21, 22, 23].map((i) => i + 8).concat(Array.from({ length: 32 }, (_, i) => 63 - i)).filter((v, i, a) => a.indexOf(v) === i);
    for (const h of want) { const i = pal.indexOf(h); if (i >= 0) slotOf.set(h, i + 8); }
    const taken = new Set(slotOf.values());
    let palChanged = false;
    for (const h of want) {
      if (slotOf.has(h)) continue;
      const s = freeSlots.find((x) => !taken.has(x));
      if (s != null) { pal[s - 8] = h; taken.add(s); slotOf.set(h, s); palChanged = true; }
    }
    const nearest = (h) => { const r = parseInt(h.slice(0, 2), 16), g = parseInt(h.slice(2, 4), 16), b = parseInt(h.slice(4, 6), 16); let best = 8, bd = 1e9; pal.forEach((p, i) => { const d = (parseInt(p.slice(0, 2), 16) - r) ** 2 + (parseInt(p.slice(2, 4), 16) - g) ** 2 + (parseInt(p.slice(4, 6), 16) - b) ** 2; if (d < bd) { bd = d; best = i + 8; } }); return best; };
    const icv = (c, def) => { const h = rgbOf(c); if (!h) return def; return slotOf.get(h) || nearest(h); };

    const DEF_FONT = { name: "Calibri", size: 11 };
    function fontIdx(f) {
      f = f || {};
      const o = { name: String(f.name || DEF_FONT.name).slice(0, 255), h: Math.round((+f.size || DEF_FONT.size) * 20), b: f.bold ? 700 : 400, i: f.italic ? 2 : 0, st: f.strike ? 8 : 0, u: f.underline ? (f.underline === "double" ? 2 : f.underline === "singleAccounting" ? 0x21 : f.underline === "doubleAccounting" ? 0x22 : 1) : 0, ss: f.vertAlign === "superscript" ? 1 : f.vertAlign === "subscript" ? 2 : 0, c: icv(f.color, 0x7fff) };
      const key = [o.name, o.h, o.b, o.i, o.st, o.u, o.ss, o.c].join("|");
      if (key === [DEF_FONT.name, 220, 400, 0, 0, 0, 0, 0x7fff].join("|")) return 0;
      let i = fontKeys.get(key);
      if (i == null) { i = fontList.length + 5; fontKeys.set(key, i); fontList.push(o); }
      return i;
    }
    function fmtIdx(nf) {
      if (!nf || nf === "General") return 0;
      if (BUILTIN_REV.has(nf)) return BUILTIN_REV.get(nf);
      let i = fmtKeys.get(nf); if (i == null) { i = 164 + fmtKeys.size; fmtKeys.set(nf, i); }
      return i;
    }
    function xfIdx(s) {
      if (!s || typeof s !== "object") return 15;
      let cached = sKey.get(s); if (cached != null) return cached;
      const ifnt = fontIdx(s.font), ifmt = fmtIdx(s.numFmt);
      const a = s.alignment || {};
      const ha = Math.max(0, HALIGN.indexOf(a.horizontal || "general")), va = a.vertical ? Math.max(0, VALIGN.indexOf(a.vertical === "center" ? "middle" : a.vertical)) : 2;
      let trot = 0; if (a.textRotation === "vertical") trot = 255; else if (+a.textRotation > 0) trot = Math.min(90, +a.textRotation); else if (+a.textRotation < 0) trot = 90 + Math.min(90, -a.textRotation);
      const ind = Math.min(15, +a.indent || 0);
      const b = s.border || {}, bd = (x) => (x && x.style ? BORDER_REV.get(x.style) || 1 : 0), bc = (x) => (x && x.style ? icv(x.color, 0x40) : 0);
      const fl = s.fill && s.fill.type === "pattern" ? PATTERN_REV.get(s.fill.pattern) || 0 : 0;
      const fg = fl ? icv(s.fill.fgColor, fl === 1 ? icv(s.fill.bgColor, 0x40) : 0x40) : 0x40, bg = fl && fl !== 1 ? icv(s.fill.bgColor, 0x41) : 0x41;
      const x = [ifnt, ifmt, ha | (a.wrapText ? 8 : 0) | (va << 4), trot, ind | (a.shrinkToFit ? 16 : 0),
        (bd(b.left) | (bd(b.right) << 4) | (bd(b.top) << 8) | (bd(b.bottom) << 12) | (bc(b.left) << 16) | (bc(b.right) << 23)) >>> 0,
        (bc(b.top) | (bc(b.bottom) << 7) | (fl << 26)) >>> 0, fg | (bg << 7), s.protection && s.protection.locked === false ? 0 : 1];
      const key = x.join(",");
      let i = xfKeys.get(key);
      if (i == null) { if (key === "0,0,32,0,0,0,0,8384,1") i = 15; else { i = 16 + xfList.length; xfList.push(x); } xfKeys.set(key, i); }
      if (xfList.length > 4000) i = 15;   // XF 한도(4050) 근처면 기본으로
      sKey.set(s, i); return i;
    }

    // ---- 이름 · 시트 참조 표 ----
    const sheetIdx = (n) => { const l = String(n).toLowerCase(); return sheets.findIndex((s) => s.name.toLowerCase() === l); };
    const xtis = [], xtiMap = new Map();
    const xti = (si) => { const k = "s" + si; if (!xtiMap.has(k)) { xtiMap.set(k, xtis.length); xtis.push([0, si, si]); } return xtiMap.get(k); };
    const addins = [], addinMap = new Map(); let addinXti = -1;
    const addin = (name) => { if (addinXti < 0) { addinXti = xtis.length; xtis.push([1, 0xfffe, 0xfffe]); } if (!addinMap.has(name)) { addins.push(name); addinMap.set(name, addins.length); } return { ixti: addinXti, iname: addinMap.get(name) }; };
    const names = [];
    for (const n of model.names || []) { const si = sheetIdx(n.sheet); if (si < 0 || !n.name || n.r1 > MAXROW || n.c1 > MAXCOL) continue; names.push({ ...n, si, ixti: xti(si) }); }
    const nameIdx = (nm) => { const l = String(nm).toLowerCase(); const i = names.findIndex((x) => x.name.toLowerCase() === l); return i + 1; };
    const ctx = { sheetIdx, xti, nameIdx, addin };

    // ---- 칸 준비(수식 컴파일 · 문자열 표) ----
    const sst = new Map(), sstList = []; let sstTotal = 0;
    const sstIdx = (t) => { sstTotal++; let i = sst.get(t); if (i == null) { i = sstList.length; sst.set(t, i); sstList.push(t); } return i; };
    const prepared = sheets.map((sh) => {
      const rows = new Map(); let mr = -1, mc = -1, minC = 1e9, minR = 1e9;
      for (const c of sh.cells || []) {
        if (c.r > MAXROW || c.c > MAXCOL || c.r < 0 || c.c < 0) { dropped++; continue; }
        const x = { c: c.c, xf: xfIdx(c.s), v: c.v, rg: null };
        if (c.f != null && c.f !== "") { try { x.rg = compile(String(c.f).replace(/^=/, ""), ctx); } catch (e) { skipped++; } }
        if (!x.rg && typeof x.v === "string") { if (x.v === "") x.v = null; else x.sst = sstIdx(x.v.slice(0, 32767)); }
        if (!x.rg && x.v == null && x.xf === 15) continue;
        let row = rows.get(c.r); if (!row) rows.set(c.r, (row = []));
        row.push(x); mr = Math.max(mr, c.r); mc = Math.max(mc, c.c); minC = Math.min(minC, c.c); minR = Math.min(minR, c.r);
      }
      const cols = (sh.cols || []).filter((c) => c.c <= MAXCOL).map((c) => ({ ...c, xf: xfIdx(c.s) }));
      return { rows, mr, mc, minR: minR === 1e9 ? 0 : minR, minC: minC === 1e9 ? 0 : minC, cols };
    });

    // ---- 전역 부분 ----
    const w = new W(1 << 20);
    const bof = (dt) => w.rec(0x809, () => { w.u16(0x0600); w.u16(dt); w.u16(0x0dbb); w.u16(0x07cc); w.u32(0x000100c1); w.u32(0x00000406); });
    bof(0x0005);
    w.rec(0xe1, () => w.u16(0x04b0)); w.rec(0xc1, () => w.u16(0)); w.rec(0xe2);
    w.rec(0x5c, () => { const n = "Hanjang"; w.u16(n.length); w.u8(0); w.chars(n, false); for (let i = 3 + n.length; i < 112; i++) w.u8(0x20); });
    w.rec(0x42, () => w.u16(0x04b0));
    w.rec(0x161, () => w.u16(0));
    w.rec(0x13d, () => sheets.forEach((_, i) => w.u16(i + 1)));
    w.rec(0x9c, () => w.u16(0x0e));
    w.rec(0x19, () => w.u16(0)); w.rec(0x12, () => w.u16(0)); w.rec(0x13, () => w.u16(0));
    w.rec(0x1af, () => w.u16(0)); w.rec(0x1bc, () => w.u16(0));
    w.rec(0x40, () => w.u16(0)); w.rec(0x8d, () => w.u16(0));
    const firstVis = Math.max(0, sheets.findIndex((s) => !s.hidden));
    w.rec(0x3d, () => { w.u16(0x0168); w.u16(0x001e); w.u16(0x3a5c); w.u16(0x2328); w.u16(0x0038); w.u16(firstVis); w.u16(0); w.u16(1); w.u16(0x0258); });
    w.rec(0x22, () => w.u16(0)); w.rec(0x0e, () => w.u16(1)); w.rec(0x1b7, () => w.u16(0)); w.rec(0xda, () => w.u16(0));
    // 글꼴: 0~3 기본, 4번은 BIFF 에 없음, 5번부터 서식용
    const fontRec = (o) => w.rec(0x31, () => { w.u16(o.h); w.u16(o.i | o.st); w.u16(o.c); w.u16(o.b); w.u16(o.ss); w.u8(o.u); w.u8(0); w.u8(isWide(o.name) ? 0x81 : 0); w.u8(0); shortStr(w, o.name); });
    const def = { name: DEF_FONT.name, h: 220, b: 400, i: 0, st: 0, u: 0, ss: 0, c: 0x7fff };
    for (let i = 0; i < 4; i++) fontRec(def);
    for (const o of fontList) fontRec(o);
    for (const [nf, i] of fmtKeys) w.rec(0x41e, () => { w.u16(i); longStr(w, nf); });
    const xfRec = (x, style) => w.rec(0xe0, () => {
      w.u16(x[0]); w.u16(x[1]); w.u16(style ? 0xfff5 : x[8] ? 0x0001 : 0x0000); w.u8(x[2]); w.u8(x[3]); w.u8(x[4]); w.u8(style ? 0 : 0xfc);
      w.u32(x[5]); w.u32(x[6]); w.u16(x[7]);
    });
    const XF0 = [0, 0, 0x20, 0, 0, 0, 0, 0x20c0, 1];
    for (let i = 0; i < 15; i++) xfRec(XF0, true);
    xfRec(XF0, false);
    for (const x of xfList) xfRec(x, false);
    w.rec(0x293, () => { w.u16(0x8000); w.u8(0); w.u8(0xff); });
    if (palChanged) w.rec(0x92, () => { w.u16(56); for (const h of pal) { w.u8(parseInt(h.slice(0, 2), 16)); w.u8(parseInt(h.slice(2, 4), 16)); w.u8(parseInt(h.slice(4, 6), 16)); w.u8(0); } });
    w.rec(0x160, () => w.u16(1));
    const bsPos = [];
    sheets.forEach((sh) => w.rec(0x85, () => { bsPos.push(w.p); w.u32(0); w.u8(sh.hidden ? 1 : 0); w.u8(0); shortStr(w, String(sh.name).slice(0, 31)); }));
    w.rec(0x8c, () => { w.u16(1); w.u16(82); });
    if (xtis.length) {
      w.rec(0x1ae, () => { w.u16(sheets.length); w.u16(0x0401); });
      if (addins.length) {
        w.rec(0x1ae, () => { w.u16(1); w.u16(0x3a01); });
        for (const n of addins) w.rec(0x23, () => { w.u16(0); w.u16(0); w.u16(0); shortStr(w, n); w.u16(2); w.u8(0x1c); w.u8(0x17); });
      }
      w.rec(0x17, () => { w.u16(xtis.length); for (const [a, b, c] of xtis) { w.u16(a); w.u16(b); w.u16(c); } });
    }
    for (const n of names) w.rec(0x18, () => {
      const nm = String(n.name).slice(0, 255), one = n.r1 === n.r2 && n.c1 === n.c2;
      w.u16(0); w.u8(0); w.u8(nm.length); w.u16(one ? 7 : 11); w.u16(0); w.u16(0); w.u8(0); w.u8(0); w.u8(0); w.u8(0);
      const wide = isWide(nm); w.u8(wide ? 1 : 0); w.chars(nm, wide);
      if (one) { w.u8(0x3a); w.u16(n.ixti); w.u16(n.r1); w.u16(n.c1); }
      else { w.u8(0x3b); w.u16(n.ixti); w.u16(n.r1); w.u16(Math.min(n.r2, MAXROW)); w.u16(n.c1); w.u16(Math.min(n.c2, MAXCOL)); }
    });
    // 문자열 표(SST) + CONTINUE 나누기 + EXTSST
    const dsst = Math.max(8, Math.ceil(sstList.length / 128)), ext = [];
    {
      let at0 = w.begin(0xfc), recStart = at0 - 2, room = 8224 - 8;
      w.u32(sstTotal); w.u32(sstList.length);
      const cont = (flag) => { w.end(at0); at0 = w.begin(0x3c); recStart = at0 - 2; room = 8224; if (flag != null) { w.u8(flag); room--; } };
      sstList.forEach((t, idx) => {
        if (room < 4) cont(null);
        if (idx % dsst === 0) ext.push([w.p, w.p - recStart]);
        const wide = isWide(t), cb = wide ? 2 : 1;
        w.u16(t.length); w.u8(wide ? 1 : 0); room -= 3;
        let i = 0;
        while (i < t.length) {
          const n = Math.min(t.length - i, Math.floor(room / cb));
          if (n <= 0) { cont(wide ? 1 : 0); continue; }
          w.chars(t.substr(i, n), wide); room -= n * cb; i += n;
        }
      });
      w.end(at0);
    }
    w.rec(0xff, () => { w.u16(dsst); for (const [ib, cb] of ext) { w.u32(ib); w.u16(cb); w.u16(0); } });
    w.rec(0x0a);

    // ---- 시트 ----
    sheets.forEach((sh, si) => {
      const P = prepared[si];
      w.v.setUint32(bsPos[si], w.p, true);
      bof(0x0010);
      w.rec(0x0d, () => w.u16(1)); w.rec(0x0c, () => w.u16(100)); w.rec(0x0f, () => w.u16(1)); w.rec(0x11, () => w.u16(0));
      w.rec(0x10, () => w.f64(0.001)); w.rec(0x5f, () => w.u16(1)); w.rec(0x2a, () => w.u16(0)); w.rec(0x2b, () => w.u16(0)); w.rec(0x82, () => w.u16(1));
      w.rec(0x80, () => { w.u16(0); w.u16(0); w.u16(0); w.u16(0); });
      const defH = Math.round((sh.defH || 20) * 15);
      w.rec(0x225, () => { w.u16(0); w.u16(defH); });
      w.rec(0x81, () => w.u16(0x04c1));
      w.rec(0x55, () => w.u16(Math.max(1, Math.round(((sh.defW || 64) - 5) / 7))));
      for (const c of P.cols.sort((a, b) => a.c - b.c)) w.rec(0x7d, () => { w.u16(c.c); w.u16(c.c); w.u16(Math.max(0, Math.min(65535, Math.round(((c.wpx != null ? c.wpx : sh.defW || 64) - 5) / 7 * 256)))); w.u16(c.xf); w.u16(c.hidden ? 1 : 0); w.u16(0); });
      w.rec(0x200, () => { w.u32(P.mr < 0 ? 0 : P.minR); w.u32(P.mr + 1); w.u16(P.mr < 0 ? 0 : P.minC); w.u16(P.mc + 1); w.u16(0); });
      // 행 정보
      const rmeta = new Map(); for (const r of sh.rows || []) if (r.r <= MAXROW) rmeta.set(r.r, r);
      const allRows = new Set([...P.rows.keys(), ...rmeta.keys()]);
      const order = [...allRows].sort((a, b) => a - b);
      for (let b0 = 0; b0 < order.length; b0 += 32) {
        const blk = order.slice(b0, b0 + 32);
        for (const r of blk) {
          const cells = P.rows.get(r) || [], m = rmeta.get(r);
          let c0 = 0, c1 = 0; if (cells.length) { c0 = 1e9; for (const x of cells) { c0 = Math.min(c0, x.c); c1 = Math.max(c1, x.c + 1); } }
          const custom = m && m.hpx != null, hid = m && m.hidden;
          w.rec(0x208, () => { w.u16(r); w.u16(c0); w.u16(c1); w.u16(custom ? Math.min(8190, Math.round(m.hpx * 15)) : defH); w.u16(0); w.u16(0); w.u32(0x100 | (custom ? 0x40 : 0) | (hid ? 0x20 : 0) | (15 << 16)); });
        }
        for (const r of blk) {
          const cells = P.rows.get(r); if (!cells) continue;
          cells.sort((a, b) => a.c - b.c);
          for (const x of cells) {
            const v = x.v;
            if (x.rg) {
              w.rec(0x06, () => {
                w.u16(r); w.u16(x.c); w.u16(x.xf);
                if (typeof v === "number" && isFinite(v)) w.f64(v);
                else if (typeof v === "string") { w.u8(v === "" ? 3 : 0); w.u8(0); w.u8(0); w.u8(0); w.u8(0); w.u8(0); w.u16(0xffff); }
                else if (typeof v === "boolean") { w.u8(1); w.u8(0); w.u8(v ? 1 : 0); w.u8(0); w.u8(0); w.u8(0); w.u16(0xffff); }
                else if (v && typeof v === "object" && v.error) { w.u8(2); w.u8(0); w.u8(ERRS[v.error] != null ? ERRS[v.error] : 0x2a); w.u8(0); w.u8(0); w.u8(0); w.u16(0xffff); }
                else if (typeof v === "number") { w.u8(2); w.u8(0); w.u8(0x24); w.u8(0); w.u8(0); w.u8(0); w.u16(0xffff); }
                else { w.u8(3); w.u8(0); w.u8(0); w.u8(0); w.u8(0); w.u8(0); w.u16(0xffff); }
                w.u16(0x0001); w.u32(0); w.u16(x.rg.length); w.bytes(x.rg);
              });
              if (typeof v === "string" && v !== "") w.rec(0x207, () => longStr(w, v.slice(0, 4000)));
            } else if (typeof v === "number") {
              if (!isFinite(v)) w.rec(0x205, () => { w.u16(r); w.u16(x.c); w.u16(x.xf); w.u8(0x24); w.u8(1); });
              else if (Number.isInteger(v) && v >= -536870912 && v < 536870912) w.rec(0x27e, () => { w.u16(r); w.u16(x.c); w.u16(x.xf); w.u32(((v << 2) | 2) >>> 0); });
              else w.rec(0x203, () => { w.u16(r); w.u16(x.c); w.u16(x.xf); w.f64(v); });
            } else if (typeof v === "string") w.rec(0xfd, () => { w.u16(r); w.u16(x.c); w.u16(x.xf); w.u32(x.sst); });
            else if (typeof v === "boolean") w.rec(0x205, () => { w.u16(r); w.u16(x.c); w.u16(x.xf); w.u8(v ? 1 : 0); w.u8(0); });
            else if (v && typeof v === "object" && v.error) w.rec(0x205, () => { w.u16(r); w.u16(x.c); w.u16(x.xf); w.u8(ERRS[v.error] != null ? ERRS[v.error] : 0x2a); w.u8(1); });
            else w.rec(0x201, () => { w.u16(r); w.u16(x.c); w.u16(x.xf); });
          }
        }
      }
      // 창 · 틀 고정
      const fz = sh.freeze && (sh.freeze.r || sh.freeze.c) ? { r: Math.min(sh.freeze.r || 0, MAXROW), c: Math.min(sh.freeze.c || 0, MAXCOL) } : null;
      let g = 0x0004 | 0x0010 | 0x0020 | 0x0080 | 0x0400;
      if (sh.grid !== false) g |= 0x0002;
      if (fz) g |= 0x0008 | 0x0100;
      if (si === firstVis) g |= 0x0200;
      w.rec(0x23e, () => { w.u16(g); w.u16(0); w.u16(0); w.u32(0x40); w.u16(0); w.u16(0); w.u32(0); });
      if (fz) w.rec(0x41, () => { w.u16(fz.c); w.u16(fz.r); w.u16(fz.r); w.u16(fz.c); w.u8(fz.r && fz.c ? 0 : fz.r ? 2 : 1); w.u8(0); });
      const ms = (sh.merges || []).filter((m) => m.r1 <= MAXROW && m.c1 <= MAXCOL);
      for (let i = 0; i < ms.length; i += 1026) w.rec(0xe5, () => { const part = ms.slice(i, i + 1026); w.u16(part.length); for (const m of part) { w.u16(m.r1); w.u16(Math.min(m.r2, MAXROW)); w.u16(m.c1); w.u16(Math.min(m.c2, MAXCOL)); } });
      if (sh.tabColor) w.rec(0x862, () => { w.u16(0x862); w.u16(0); w.u32(0); w.u32(0); w.u32(0x14); w.u32(icv(sh.tabColor, 0x7f) & 0x7f); });
      w.rec(0x0a);
    });

    // 작은 스트림은 일부 엑셀이 싫어하므로 4096 바이트 이상으로(EOF 뒤 빈 바이트는 무시됨)
    let wb = w.out();
    if (wb.length < 4096) { const p = new Uint8Array(4096); p.set(wb); wb = p; }
    const cfb = CFB.utils.cfb_new();
    try { CFB.utils.cfb_del(cfb, "\u0001Sh33tJ5"); } catch {}
    CFB.utils.cfb_add(cfb, "Workbook", wb);
    let out = CFB.write(cfb, { type: "array" });
    out = out instanceof Uint8Array ? out : Uint8Array.from(out);
    out.skipped = skipped; out.dropped = dropped;
    return out;
  }

  G.FxSheetXls = { read, write, compile, tokenize, FTAB };
})();
