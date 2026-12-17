// 한장 에디터 — 표 편집기 바탕: 주소 · 수식 참조 · 함수 보강 · 계산 엔진
// sheet.js 가 먼저 읽는다. 전역 FxSheetCore 하나만 만든다.
(function () {
  "use strict";
  const MAXR = 1048576, MAXC = 16384;
  const K = (r, c) => r * MAXC + c;
  const KR = (k) => Math.floor(k / MAXC);
  const KC = (k) => k % MAXC;
  function colName(c) { let s = ""; c++; while (c > 0) { const m = (c - 1) % 26; s = String.fromCharCode(65 + m) + s; c = Math.floor((c - 1) / 26); } return s; }
  function colIdx(s) { let n = 0; for (const ch of s.toUpperCase()) n = n * 26 + ch.charCodeAt(0) - 64; return n - 1; }
  const addr = (r, c) => colName(c) + (r + 1);
  function rangeName(g) {
    if (g.r1 === 0 && g.r2 >= MAXR - 1) return colName(g.c1) + ":" + colName(g.c2);
    if (g.c1 === 0 && g.c2 >= MAXC - 1) return (g.r1 + 1) + ":" + (g.r2 + 1);
    if (g.r1 === g.r2 && g.c1 === g.c2) return addr(g.r1, g.c1);
    return addr(g.r1, g.c1) + ":" + addr(g.r2, g.c2);
  }
  const quoteSheet = (n) => (/^[A-Za-z_À-￿][\w.À-￿]*$/.test(n) && !/^[A-Za-z]{1,3}\d+$/.test(n) ? n : "'" + n.replace(/'/g, "''") + "'");

  // ---------- 수식 안 참조 찾기 (문자열 "…" 안은 건너뜀) ----------
  const IDC = "A-Za-z_\\u00C0-\\uFFFF";
  const RX_SHEET = new RegExp(`(?:'((?:[^']|'')+)'|([${IDC}][\\w.${IDC.slice(7)}]*))!`, "y");
  const RX_CELL = /(\$?)([A-Za-z]{1,3})(\$?)([1-9]\d{0,6})/y;
  const RX_COLS = /(\$?)([A-Za-z]{1,3}):(\$?)([A-Za-z]{1,3})/y;
  const RX_ROWS = /(\$?)([1-9]\d{0,6}):(\$?)([1-9]\d{0,6})/y;
  const RX_ID = new RegExp(`[${IDC}][\\w.${IDC.slice(7)}]*`, "y");
  const WORDCH = /[\w.$À-￿]/;
  const afterOk = (f, e) => { const ch = f[e]; return !ch || !/[\w.(!$À-￿]/.test(ch); };
  function refAt(f, j) {
    RX_CELL.lastIndex = j; let m = RX_CELL.exec(f);
    if (m) {
      const c1 = colIdx(m[2]), r1 = +m[4] - 1;
      let e = RX_CELL.lastIndex;
      if (f[e] === ":") {
        RX_CELL.lastIndex = e + 1; const m2 = RX_CELL.exec(f);
        if (m2 && afterOk(f, RX_CELL.lastIndex)) {
          const c2 = colIdx(m2[2]), r2 = +m2[4] - 1;
          if (c1 < MAXC && c2 < MAXC && r1 < MAXR && r2 < MAXR)
            return { kind: "range", e: RX_CELL.lastIndex, c1, r1, c2, r2, ac1: !!m[1], ar1: !!m[3], ac2: !!m2[1], ar2: !!m2[3] };
        }
      }
      if (afterOk(f, e) && c1 < MAXC && r1 < MAXR) return { kind: "cell", e, c1, r1, c2: c1, r2: r1, ac1: !!m[1], ar1: !!m[3], ac2: !!m[1], ar2: !!m[3] };
    }
    RX_COLS.lastIndex = j; m = RX_COLS.exec(f);
    if (m && afterOk(f, RX_COLS.lastIndex)) {
      const c1 = colIdx(m[2]), c2 = colIdx(m[4]);
      if (c1 < MAXC && c2 < MAXC) return { kind: "cols", e: RX_COLS.lastIndex, c1, c2, r1: 0, r2: MAXR - 1, ac1: !!m[1], ac2: !!m[3] };
    }
    RX_ROWS.lastIndex = j; m = RX_ROWS.exec(f);
    if (m && afterOk(f, RX_ROWS.lastIndex)) {
      const r1 = +m[2] - 1, r2 = +m[4] - 1;
      if (r1 < MAXR && r2 < MAXR) return { kind: "rows", e: RX_ROWS.lastIndex, r1, r2, c1: 0, c2: MAXC - 1, ar1: !!m[1], ar2: !!m[3] };
    }
    return null;
  }
  // 토큰: {s, e, sheet|null, kind: cell|range|cols|rows|name, r1,c1,r2,c2, ar1,ac1,ar2,ac2, name}
  function scanRefs(f) {
    const out = []; const n = f.length; let i = 0;
    while (i < n) {
      const ch = f[i];
      if (ch === '"') { i++; while (i < n) { if (f[i] === '"') { if (f[i + 1] === '"') { i += 2; continue; } i++; break; } i++; } continue; }
      if (i > 0 && WORDCH.test(f[i - 1])) { i++; continue; }
      let j = i, sheet = null;
      RX_SHEET.lastIndex = i; const ms = (ch === "'" || /[A-Za-z_À-￿]/.test(ch)) ? RX_SHEET.exec(f) : null;
      if (ms) { sheet = ms[1] != null ? ms[1].replace(/''/g, "'") : ms[2]; j = RX_SHEET.lastIndex; }
      const t = refAt(f, j);
      if (t) { t.s = i; t.sheet = sheet; out.push(t); i = t.e; continue; }
      if (ms) { i = j; continue; }
      if (/[A-Za-z_À-￿]/.test(ch)) {
        RX_ID.lastIndex = i; const mi = RX_ID.exec(f); const e = RX_ID.lastIndex;
        if (mi && f[e] !== "(" && !/^(TRUE|FALSE)$/i.test(mi[0])) out.push({ kind: "name", s: i, e, name: mi[0], sheet: null });
        i = e; continue;
      }
      i++;
    }
    return out;
  }
  const cellTxt = (ac, c, ar, r) => (ac ? "$" : "") + colName(c) + (ar ? "$" : "") + (r + 1);
  function fmtTok(t) {
    const sp = t.sheet != null ? quoteSheet(t.sheet) + "!" : "";
    if (t.kind === "cell") return sp + cellTxt(t.ac1, t.c1, t.ar1, t.r1);
    if (t.kind === "range") return sp + cellTxt(t.ac1, t.c1, t.ar1, t.r1) + ":" + cellTxt(t.ac2, t.c2, t.ar2, t.r2);
    if (t.kind === "cols") return sp + (t.ac1 ? "$" : "") + colName(t.c1) + ":" + (t.ac2 ? "$" : "") + colName(t.c2);
    if (t.kind === "rows") return sp + (t.ar1 ? "$" : "") + (t.r1 + 1) + ":" + (t.ar2 ? "$" : "") + (t.r2 + 1);
    return t.name;
  }
  // 참조마다 fn(tok) → 새 글자(그대로면 null)
  function mapRefs(f, fn) {
    const toks = scanRefs(f); if (!toks.length) return f;
    let out = "", p = 0, ch = false;
    for (const t of toks) { const r = fn(t); if (r == null) continue; out += f.slice(p, t.s) + r; p = t.e; ch = true; }
    return ch ? out + f.slice(p) : f;
  }
  const same = (a, b) => a != null && b != null && a.toLowerCase() === b.toLowerCase();
  // 행·열 끼우기(n>0)/지우기(n<0) 때 참조 고치기
  function shiftRefs(f, fSheet, tSheet, axis, at, n) {
    return mapRefs(f, (t) => {
      if (t.kind === "name") return null;
      if (!same(t.sheet != null ? t.sheet : fSheet, tSheet)) return null;
      if (axis === "r" && t.kind === "cols") return null;
      if (axis === "c" && t.kind === "rows") return null;
      const A = axis === "r" ? ["r1", "r2"] : ["c1", "c2"];
      let p1 = t[A[0]], p2 = t[A[1]];
      if (n > 0) { if (p1 >= at) p1 += n; if (p2 >= at) p2 += n; }
      else {
        const d1 = at, d2 = at - n - 1;
        if (p1 >= d1 && p2 <= d2) return "#REF!";
        p1 = p1 < d1 ? p1 : (p1 > d2 ? p1 + n : d1);
        p2 = p2 < d1 ? p2 : (p2 > d2 ? p2 + n : d1 - 1);
      }
      const lim = axis === "r" ? MAXR : MAXC;
      if (p1 >= lim || p2 >= lim) return "#REF!";
      if (p1 === t[A[0]] && p2 === t[A[1]]) return null;
      return fmtTok({ ...t, [A[0]]: p1, [A[1]]: p2 });
    });
  }
  // 복사해 붙일 때 상대 참조 옮기기
  function moveRefs(f, dr, dc) {
    if (!dr && !dc) return f;
    return mapRefs(f, (t) => {
      if (t.kind === "name") return null;
      const o = { ...t };
      if (t.kind !== "cols") { if (!t.ar1) o.r1 += dr; if (!t.ar2) o.r2 += dr; }
      if (t.kind !== "rows") { if (!t.ac1) o.c1 += dc; if (!t.ac2) o.c2 += dc; }
      if (o.r1 < 0 || o.r2 < 0 || o.c1 < 0 || o.c2 < 0 || o.r1 >= MAXR || o.r2 >= MAXR || o.c1 >= MAXC || o.c2 >= MAXC) return "#REF!";
      return fmtTok(o);
    });
  }
  function renameRefs(f, oldN, newN) {
    return mapRefs(f, (t) => (t.kind !== "name" && t.sheet != null && same(t.sheet, oldN) ? (newN == null ? "#REF!" : fmtTok({ ...t, sheet: newN })) : null));
  }
  // 이름 상자 · INDIRECT 용: 글자 하나가 통째로 참조인지
  function parseRef(text) {
    const s = String(text).trim(); if (!s) return null;
    const toks = scanRefs(s);
    if (toks.length !== 1 || toks[0].kind === "name" || toks[0].s !== 0 || toks[0].e !== s.length) return null;
    return toks[0];
  }
  // 새 함수는 파일에 _xlfn. 을 붙여야 엑셀이 안다
  const XLFN = ["XLOOKUP", "XMATCH", "IFS", "MAXIFS", "MINIFS", "SWITCH", "TEXTJOIN", "CONCAT", "IFNA", "STDEV.S", "STDEV.P", "VAR.S", "VAR.P", "MODE.SNGL", "PERCENTILE.INC", "PERCENTILE.EXC", "QUARTILE.INC", "QUARTILE.EXC", "RANK.EQ", "RANK.AVG", "DAYS", "ISOWEEKNUM", "CEILING.MATH", "FLOOR.MATH", "NORM.DIST", "NORM.S.DIST", "NORM.INV", "NORM.S.INV", "FORECAST.LINEAR", "UNIQUE", "SORT", "FILTER", "SEQUENCE", "XOR", "UNICHAR", "UNICODE", "NUMBERVALUE", "AGGREGATE"];
  const RX_XLFN = new RegExp(`(^|[^\\w.])(${XLFN.map((x) => x.replace(/\./g, "\\.")).join("|")})\\(`, "gi");
  function outsideStrings(f, fn) { return f.split(/("(?:[^"]|"")*")/).map((p, i) => (i % 2 ? p : fn(p))).join(""); }
  const addXlfn = (f) => outsideStrings(f, (p) => p.replace(RX_XLFN, (m, a, n) => a + "_xlfn." + n.toUpperCase() + "("));
  const stripXlfn = (f) => outsideStrings(f, (p) => p.replace(/_xlfn\.|_xlws\./gi, ""));

  // ---------- 날짜 ----------
  const EPOCH = Date.UTC(1899, 11, 30);
  const dateToSerial = (d) => (d.getTime() - EPOCH) / 864e5;
  const ymdSerial = (y, m, d) => (Date.UTC(y, m - 1, d) - EPOCH) / 864e5;

  // ---------- 함수 보강 (fast-formula-parser 에 없는 것) ----------
  function makeFns(FE, core) {
    const isE = (v) => v instanceof FE;
    const toNum = (x) => {
      if (typeof x === "number") return x; if (typeof x === "boolean") return +x;
      if (x == null) return null;
      const s = String(x).trim().replace(/,/g, ""); if (s === "") return null;
      const m = /^([-+]?(\d+\.?\d*|\.\d+)(e[-+]?\d+)?)%$/i.exec(s); if (m) return +m[1] / 100;
      const n = Number(s); return isNaN(n) ? null : n;
    };
    const isRef = (a) => a && (a.isRangeRef || a.isCellRef || Array.isArray(a.value));
    const flat = (a) => { if (a == null) return []; const v = a.value; if (Array.isArray(v)) { const o = []; for (const row of v) for (const x of row) o.push(x); return o; } return [v]; };
    const arr2 = (a) => (Array.isArray(a.value) ? a.value : [[a.value]]);
    const val1 = (a) => { if (a == null) return null; let v = a.value; if (Array.isArray(v)) v = v[0] ? v[0][0] : null; return v; };
    function nums(args, withText) {
      const o = [];
      for (const a of args) {
        if (!a || a.omitted) continue; const ref = isRef(a);
        for (const x of flat(a)) {
          if (isE(x)) throw x;
          if (typeof x === "number") o.push(x);
          else if (ref) { if (withText && x != null) o.push(typeof x === "boolean" ? +x : 0); }
          else if (typeof x === "boolean") o.push(+x);
          else if (typeof x === "string") { const n = toNum(x); if (n == null) throw FE.VALUE; o.push(n); }
        }
      }
      return o;
    }
    const num1 = (a, def) => {
      if (a == null || a.omitted) { if (def === undefined) throw FE.VALUE; return def; }
      const v = val1(a); if (isE(v)) throw v; if (v == null || v === "") return 0;
      const n = toNum(v); if (n == null) throw FE.VALUE; return n;
    };
    const str1 = (a, def = "") => { if (a == null || a.omitted) return def; const v = val1(a); if (isE(v)) throw v; if (v == null) return ""; if (typeof v === "boolean") return v ? "TRUE" : "FALSE"; return String(v); };
    const wild = (s) => new RegExp("^" + s.replace(/~\*/g, "\u0001").replace(/~\?/g, "\u0002").replace(/[.+^${}()|[\]\\]/g, "\\$&").replace(/\*/g, "[\\s\\S]*").replace(/\?/g, "[\\s\\S]").replace(/\u0001/g, "\\*").replace(/\u0002/g, "\\?") + "$", "i");
    function crit(c) {
      if (isE(c)) return (v) => isE(v) && v.error === c.error;
      if (typeof c === "number") return (v) => (typeof v === "number" ? v : typeof v === "string" ? toNum(v) : null) === c;
      if (typeof c === "boolean") return (v) => v === c;
      let s = c == null ? "" : String(c), op = "=";
      const m = /^(<=|>=|<>|=|<|>)/.exec(s); if (m) { op = m[1]; s = s.slice(op.length); }
      const n = s.trim() === "" ? null : toNum(s);
      if (n != null) {
        const get = (v) => (typeof v === "number" ? v : typeof v === "string" ? toNum(v) : null);
        return (v) => {
          const x = get(v);
          switch (op) { case "=": return x === n; case "<>": return x !== n; case "<": return x != null && x < n; case ">": return x != null && x > n; case "<=": return x != null && x <= n; default: return x != null && x >= n; }
        };
      }
      if (/^(TRUE|FALSE)$/i.test(s)) { const b = /^TRUE$/i.test(s); return op === "<>" ? (v) => v !== b : (v) => v === b; }
      if (op === "=" || op === "<>") {
        const re = s === "" ? null : wild(s);
        const eq = (v) => (re ? v != null && !isE(v) && typeof v !== "number" && re.test(String(v)) : v == null || v === "");
        return op === "=" ? eq : (v) => !eq(v);
      }
      const t = s.toLowerCase();
      return (v) => {
        if (typeof v !== "string") return false; const d = v.toLowerCase().localeCompare(t);
        return op === "<" ? d < 0 : op === ">" ? d > 0 : op === "<=" ? d <= 0 : d >= 0;
      };
    }
    function ifs(pairs) {
      const list = [];
      for (let i = 0; i + 1 < pairs.length; i += 2) list.push([arr2(pairs[i]), crit(val1(pairs[i + 1]))]);
      return (i, j) => list.every(([a, f]) => f(a[i] && a[i][j] !== undefined ? a[i][j] : null));
    }
    const each2 = (a, fn) => { for (let i = 0; i < a.length; i++) for (let j = 0; j < a[i].length; j++) fn(a[i][j], i, j); };
    const sum = (a) => { let t = 0; for (const x of a) t += x; return t; };
    const mean = (a) => sum(a) / a.length;
    const varr = (a, samp) => { const n = a.length; if (n < (samp ? 2 : 1)) throw FE.DIV0; const m = mean(a); let s = 0; for (const x of a) s += (x - m) * (x - m); return s / (samp ? n - 1 : n); };
    const sorted = (a) => a.slice().sort((x, y) => x - y);
    const pct = (a, k) => { if (!a.length || k < 0 || k > 1) throw FE.NUM; const s = sorted(a), p = (s.length - 1) * k, i = Math.floor(p); return i + 1 < s.length ? s[i] + (p - i) * (s[i + 1] - s[i]) : s[i]; };
    const cmpV = (a, b) => {
      if (typeof a === "number" && typeof b === "number") return a - b;
      if (typeof a === "string" && typeof b === "string") return a.toLowerCase().localeCompare(b.toLowerCase());
      if (typeof a === "boolean" && typeof b === "boolean") return +a - +b;
      return null;
    };
    const eqV = (a, b) => { if (typeof b === "string" && /[*?]/.test(b)) return typeof a === "string" && wild(b).test(a); const d = cmpV(a, b); return d === 0; };
    function findIdx(x, list, mode, rev) {
      const idx = [...list.keys()]; if (rev) idx.reverse();
      if (mode === 0 || mode === 2) { for (const i of idx) if (mode === 2 ? eqV(list[i], x) : cmpV(list[i], x) === 0) return i; return -1; }
      let best = -1;
      for (const i of idx) {
        const d = cmpV(list[i], x); if (d == null) continue;
        if (d === 0) return i;
        if (mode < 0 && d < 0 && (best < 0 || cmpV(list[i], list[best]) > 0)) best = i;
        if (mode > 0 && d > 0 && (best < 0 || cmpV(list[i], list[best]) < 0)) best = i;
      }
      return best;
    }
    const stat = {
      SUM: (a) => sum(nums(a)), AVERAGE: (a) => { const n = nums(a); if (!n.length) throw FE.DIV0; return mean(n); },
      COUNT: (a) => { let c = 0; for (const x of a) for (const v of flat(x)) if (typeof v === "number") c++; return c; },
      COUNTA: (a) => { let c = 0; for (const x of a) { if (!x || x.omitted) continue; for (const v of flat(x)) if (v != null) c++; } return c; },
      MAX: (a) => { const n = nums(a); let m = -Infinity; for (const x of n) if (x > m) m = x; return n.length ? m : 0; },
      MIN: (a) => { const n = nums(a); let m = Infinity; for (const x of n) if (x < m) m = x; return n.length ? m : 0; },
      PRODUCT: (a) => { const n = nums(a); let p = 1; for (const x of n) p *= x; return n.length ? p : 0; },
      "STDEV.S": (a) => Math.sqrt(varr(nums(a), true)), "STDEV.P": (a) => Math.sqrt(varr(nums(a), false)),
      "VAR.S": (a) => varr(nums(a), true), "VAR.P": (a) => varr(nums(a), false),
    };
    const F = {
      MAX: (...a) => stat.MAX(a), MIN: (...a) => stat.MIN(a),
      MAXA: (...a) => { const n = nums(a, true); return n.length ? Math.max(...n) : 0; },
      MINA: (...a) => { const n = nums(a, true); return n.length ? Math.min(...n) : 0; },
      COUNTA: (...a) => stat.COUNTA(a),
      COUNTBLANK: (...a) => { let c = 0; for (const x of a) for (const v of flat(x)) if (v == null || v === "") c++; return c; },
      MEDIAN: (...a) => { const s = sorted(nums(a)); if (!s.length) throw FE.NUM; const h = s.length >> 1; return s.length % 2 ? s[h] : (s[h - 1] + s[h]) / 2; },
      LARGE: (a, k) => { const s = sorted(nums([a])).reverse(), i = Math.ceil(num1(k)) - 1; if (i < 0 || i >= s.length) throw FE.NUM; return s[i]; },
      SMALL: (a, k) => { const s = sorted(nums([a])), i = Math.ceil(num1(k)) - 1; if (i < 0 || i >= s.length) throw FE.NUM; return s[i]; },
      "STDEV.S": (...a) => stat["STDEV.S"](a), "STDEV.P": (...a) => stat["STDEV.P"](a), "VAR.S": (...a) => stat["VAR.S"](a), "VAR.P": (...a) => stat["VAR.P"](a),
      "MODE.SNGL": (...a) => { const n = nums(a), m = new Map(); let best = null, bc = 1; for (const x of n) { const c = (m.get(x) || 0) + 1; m.set(x, c); if (c > bc) { bc = c; best = x; } } if (best == null) throw FE.NA; return best; },
      "PERCENTILE.INC": (a, k) => pct(nums([a]), num1(k)),
      "QUARTILE.INC": (a, q) => { const k = Math.trunc(num1(q)); if (k < 0 || k > 4) throw FE.NUM; return pct(nums([a]), k / 4); },
      "RANK.EQ": (x, ref, ord) => { const v = num1(x), n = nums([ref]), asc = num1(ord, 0) !== 0; if (!n.includes(v)) throw FE.NA; return 1 + n.filter((y) => (asc ? y < v : y > v)).length; },
      "RANK.AVG": (x, ref, ord) => { const v = num1(x), n = nums([ref]), asc = num1(ord, 0) !== 0; const eq = n.filter((y) => y === v).length; if (!eq) throw FE.NA; return 1 + n.filter((y) => (asc ? y < v : y > v)).length + (eq - 1) / 2; },
      SUMIFS: (s, ...p) => { const ok = ifs(p); let t = 0; each2(arr2(s), (v, i, j) => { if (typeof v === "number" && ok(i, j)) t += v; }); return t; },
      COUNTIFS: (...p) => { const ok = ifs(p); let c = 0; each2(arr2(p[0]), (v, i, j) => { if (ok(i, j)) c++; }); return c; },
      AVERAGEIFS: (s, ...p) => { const ok = ifs(p); let t = 0, c = 0; each2(arr2(s), (v, i, j) => { if (typeof v === "number" && ok(i, j)) { t += v; c++; } }); if (!c) throw FE.DIV0; return t / c; },
      MAXIFS: (s, ...p) => { const ok = ifs(p); let m = null; each2(arr2(s), (v, i, j) => { if (typeof v === "number" && ok(i, j) && (m == null || v > m)) m = v; }); return m == null ? 0 : m; },
      MINIFS: (s, ...p) => { const ok = ifs(p); let m = null; each2(arr2(s), (v, i, j) => { if (typeof v === "number" && ok(i, j) && (m == null || v < m)) m = v; }); return m == null ? 0 : m; },
      MATCH: (x, arr, t) => { const v = val1(x); if (isE(v)) throw v; const list = flat(arr), mode = num1(t, 1); const i = findIdx(v, list, mode === 0 ? (typeof v === "string" && /[*?]/.test(v) ? 2 : 0) : mode > 0 ? -1 : 1); if (i < 0) throw FE.NA; return i + 1; },
      LOOKUP: (x, look, res) => {
        const v = val1(x); const a = arr2(look);
        let keys, vals;
        if (res && !res.omitted) { keys = flat(look); vals = flat(res); }
        else if (a.length >= (a[0] || []).length) { keys = a.map((r) => r[0]); vals = a.map((r) => r[r.length - 1]); }
        else { keys = a[0]; vals = a[a.length - 1]; }
        const i = findIdx(v, keys, -1); if (i < 0) throw FE.NA; return vals[i] == null ? 0 : vals[i];
      },
      XLOOKUP: (x, look, ret, nf, mm, sm) => {
        const v = val1(x); if (isE(v)) throw v;
        const la = arr2(look), keys = flat(look), mode = num1(mm, 0), rev = num1(sm, 1) < 0;
        const i = findIdx(v, keys, mode, rev);
        if (i < 0) { if (nf && !nf.omitted) return val1(nf); throw FE.NA; }
        const ra = arr2(ret), vert = la.length > 1 || (la[0] || []).length === 1;
        const out = vert ? (ra[i] || [null])[0] : ra[0][i];
        return out == null ? 0 : out;
      },
      SWITCH: (e, ...p) => { const v = val1(e); for (let i = 0; i + 1 < p.length; i += 2) if (cmpV(v, val1(p[i])) === 0) return val1(p[i + 1]); if (p.length % 2) return val1(p[p.length - 1]); throw FE.NA; },
      SUBTOTAL: (fn, ...refs) => {
        const k = Math.trunc(num1(fn)) % 100;
        const m = { 1: stat.AVERAGE, 2: stat.COUNT, 3: stat.COUNTA, 4: stat.MAX, 5: stat.MIN, 6: stat.PRODUCT, 7: stat["STDEV.S"], 8: stat["STDEV.P"], 9: stat.SUM, 10: stat["VAR.S"], 11: stat["VAR.P"] }[k];
        if (!m) throw FE.VALUE; return m(refs);
      },
      TEXTJOIN: (d, ig, ...t) => { const sep = str1(d), skip = num1(ig, 1) !== 0, o = []; for (const a of t) for (const v of flat(a)) { if (isE(v)) throw v; const s = v == null ? "" : typeof v === "boolean" ? (v ? "TRUE" : "FALSE") : String(v); if (skip && s === "") continue; o.push(s); } return o.join(sep); },
      UPPER: (t) => str1(t).toUpperCase(), LOWER: (t) => str1(t).toLowerCase(),
      LEN: (t) => str1(t).length,
      VALUE: (t) => { const v = val1(t); if (typeof v === "number") return v; const n = toNum(str1(t)); if (n == null) throw FE.VALUE; return n; },
      SUBSTITUTE: (t, o, n, k) => { const s = str1(t), a = str1(o), b = str1(n); if (!a) return s; if (k == null || k.omitted) return s.split(a).join(b); let idx = -1, c = Math.trunc(num1(k)); for (let i = 0; i < c; i++) { idx = s.indexOf(a, idx + 1); if (idx < 0) return s; } return s.slice(0, idx) + b + s.slice(idx + a.length); },
    };
    F.STDEV = F["STDEV.S"]; F.STDEVP = F["STDEV.P"]; F.VAR = F["VAR.S"]; F.VARP = F["VAR.P"]; F.MODE = F["MODE.SNGL"];
    F.PERCENTILE = F["PERCENTILE.INC"]; F.QUARTILE = F["QUARTILE.INC"]; F.RANK = F["RANK.EQ"];
    // 참조를 그대로 받아야 하는 함수
    const toRef = (t, sheet) => (t.kind === "cell" ? { sheet: t.sheet || sheet, row: t.r1 + 1, col: t.c1 + 1 } : { sheet: t.sheet || sheet, from: { row: t.r1 + 1, col: t.c1 + 1 }, to: { row: t.r2 + 1, col: t.c2 + 1 } });
    const NC = {
      CHOOSE: (ctx, i, ...v) => { const n = Math.trunc(num1(i)); if (n < 1 || n > v.length) throw FE.VALUE; return v[n - 1].value; },
      INDIRECT: (ctx, t) => {
        if (t == null) throw FE.REF;
        const s = ctx.utils.extractRefValue(t).val; const tok = parseRef(Array.isArray(s) ? s[0][0] : s);
        if (!tok) throw FE.REF;
        return { ref: toRef(tok, ctx.position.sheet) };
      },
      OFFSET: (ctx, ref, rows, cols, h, w) => {
        if (!ref || !ref.ref) throw FE.VALUE;
        const g = ref.ref, n = (a, d) => (a == null ? d : Math.trunc(num1({ value: ctx.utils.extractRefValue(a).val })));
        const r1 = g.from ? g.from.row : g.row, c1 = g.from ? g.from.col : g.col;
        const hh = n(h, g.from ? g.to.row - g.from.row + 1 : 1), ww = n(w, g.from ? g.to.col - g.from.col + 1 : 1);
        const R = r1 + n(rows, 0), C = c1 + n(cols, 0);
        if (R < 1 || C < 1 || hh < 1 || ww < 1) throw FE.REF;
        const sheet = g.sheet;
        return hh === 1 && ww === 1 ? { ref: { sheet, row: R, col: C } } : { ref: { sheet, from: { row: R, col: C }, to: { row: R + hh - 1, col: C + ww - 1 } } };
      },
    };
    return { F, NC };
  }

  // ---------- 계산 엔진 ----------
  // book: { sheets: [sh], names: Map(대문자 이름 → [{sheet, r1,c1,r2,c2}]), kind }
  // sh: { uid, name, cells: Map(K → 칸), val: Map(K → 계산값), deps: Map(K → 참조 목록) }
  // 칸: { v, f?, s?, fr? } — f 는 '=' 뺀 수식, fr 는 파일에 들어 있던 결과
  const VOLATILE = /(^|[^\w.])(INDIRECT|OFFSET|NOW|TODAY|RAND|RANDBETWEEN|CELL|INFO)\s*\(/i;
  const FID = (sh, k) => sh.uid * 34359738368 + k;   // 2^35
    // 한글 이름 ↔ 해석기용 영문 별명
  function enName(f) {
    let o = "", i = 0;
    while (i < f.length) {
      const ch = f[i];
      if (ch === '"' || ch === "'") { let j = i + 1; while (j < f.length) { if (f[j] === ch) { if (f[j + 1] === ch) { j += 2; continue; } break; } j++; } o += f.slice(i, j + 1); i = j + 1; continue; }
      const m = /^[A-Za-z_\\\u3131-\u318E\uAC00-\uD7A3][\w.\u3131-\u318E\uAC00-\uD7A3]*/.exec(f.slice(i));
      if (m) {
        const w = m[0], nx = f.slice(i + w.length).match(/^\s*([(!])?/)[1];
        o += /[^\x00-\x7f]/.test(w) && !nx && !/[\w.]$/.test(o) ? "_XN_" + [...w].map((x) => x.codePointAt(0).toString(16).padStart(4, "0")).join("") : w;
        i += w.length; continue;
      }
      o += ch; i++;
    }
    return o;
  }
  const deName = (n) => n.slice(4).match(/.{4}/g).map((h) => String.fromCodePoint(parseInt(h, 16))).join("");

class Calc {
    constructor(book) {
      this.book = book; this.parsers = []; this.depth = 0; this.graph = null; this.pending = [];
      this.FE = window.FFP.FormulaError;
      this.CIRC = new this.FE("#CIRCULAR!"); this.ERR = new this.FE("#ERROR!");
      const { F, NC } = makeFns(this.FE, this);
      this.F = F; this.NC = NC;
    }
    parser(d) {
      if (this.parsers[d]) return this.parsers[d];
      const P = new window.FFP.FormulaParser({
        functions: this.F, functionsNeedContext: this.NC,
        onCell: (ref) => this.refVal(ref.sheet, ref.row - 1, ref.col - 1),
        onRange: (ref) => this.rangeVals(ref),
        onVariable: (name) => { if (/^_XN_/.test(name)) name = deName(name); const g = this.book.names && this.book.names.get(name.toUpperCase()); if (!g || !g.length) return null; const x = g[0]; return x.r1 === x.r2 && x.c1 === x.c2 ? { sheet: x.sheet, row: x.r1 + 1, col: x.c1 + 1 } : { sheet: x.sheet, from: { row: x.r1 + 1, col: x.c1 + 1 }, to: { row: x.r2 + 1, col: x.c2 + 1 } }; },
      });
      // 수식 해석기는 영문 이름만 읽는다 → 한글 이름은 _XN_… 로 바꿔 넘기고 onVariable 에서 되돌린다
      const parse0 = P.parse.bind(P); P.parse = (f, pos, ...a) => parse0(/[^\x00-\x7f]/.test(f) ? enName(f) : f, pos, ...a);
      for (const n of ["INDIRECT", "OFFSET"]) { P.funsNeedContextAndNoDataRetrieve.push(n); if (!P.funsNeedContext.includes(n)) P.funsNeedContext.push(n); }
      return (this.parsers[d] = P);
    }
    sheet(name) { if (name == null) return null; const s = this.book.sheets; for (const x of s) if (x.name === name) return x; const l = String(name).toLowerCase(); return s.find((x) => x.name.toLowerCase() === l) || null; }
    byUid(u) { return this.book.sheets.find((s) => s.uid === u); }
    // 수식 아닌 칸의 값
    plain(cell) {
      let v = cell.v;
      if (v == null) return null;
      if (typeof v === "object") {
        if (v instanceof Date) return dateToSerial(v);
        if (v.richText) return v.richText.map((x) => x.text).join("");
        if (v.error) return new this.FE(v.error);
        if (v.text != null) return typeof v.text === "object" && v.text.richText ? v.text.richText.map((x) => x.text).join("") : String(v.text);
        return null;
      }
      if (this.book.kind === "csv" && typeof v === "string") {
        if (v === "") return null;
        if (/^\s*[-+]?(\d{1,3}(,\d{3})+|\d+)?(\.\d+)?([eE][-+]?\d+)?\s*$/.test(v) && /\d/.test(v)) return Number(v.replace(/,/g, ""));
        if (/^(TRUE|FALSE)$/i.test(v)) return /^TRUE$/i.test(v);
      }
      return v;
    }
    value(sh, r, c) {
      const k = K(r, c), cell = sh.cells.get(k);
      if (!cell) return null;
      if (cell.f != null) return this.computed(sh, k);
      return this.plain(cell);
    }
    refVal(sheetName, r, c) { const sh = this.sheet(sheetName); if (!sh) return this.FE.REF; return this.value(sh, r, c); }
    ext(sh) {
      if (sh.extOk) return sh.ext;
      let mr = -1, mc = -1; for (const k of sh.cells.keys()) { const r = KR(k), c = KC(k); if (r > mr) mr = r; if (c > mc) mc = c; }
      sh.ext = { mr, mc }; sh.extOk = true; return sh.ext;
    }
    rangeVals(ref) {
      const sh = this.sheet(ref.sheet); if (!sh) return [[this.FE.REF]];
      const e = this.ext(sh);
      let r1 = ref.from.row - 1, c1 = ref.from.col - 1, r2 = ref.to.row - 1, c2 = ref.to.col - 1;
      if (r2 - r1 > 5000) r2 = Math.max(r1, Math.min(r2, e.mr));
      if (c2 - c1 > 200) c2 = Math.max(c1, Math.min(c2, e.mc));
      const out = new Array(r2 - r1 + 1);
      for (let r = r1; r <= r2; r++) { const row = new Array(c2 - c1 + 1); for (let c = c1; c <= c2; c++) row[c - c1] = this.value(sh, r, c); out[r - r1] = row; }
      return out;
    }
    // 수식 칸이 읽는 범위(시트 · 칸 범위). 이름도 풀어 둔다
    depsOf(sh, k, cell) {
      let d = sh.deps.get(k); if (d) return d;
      d = [];
      for (const t of scanRefs(cell.f)) {
        if (t.kind === "name") { const g = this.book.names && this.book.names.get(t.name.toUpperCase()); if (g) for (const x of g) d.push({ sheet: x.sheet, r1: x.r1, c1: x.c1, r2: x.r2, c2: x.c2 }); continue; }
        d.push({ sheet: t.sheet != null ? t.sheet : sh.name, r1: t.r1, c1: t.c1, r2: t.r2, c2: t.c2 });
      }
      d.volatile = VOLATILE.test(cell.f);
      sh.deps.set(k, d); return d;
    }
    // 시트의 수식 칸 위치(열 → 정렬된 행)
    fidx(sh) {
      if (sh.fix) return sh.fix;
      const m = new Map();
      for (const [k, cell] of sh.cells) if (cell.f != null) { const c = KC(k); let a = m.get(c); if (!a) m.set(c, (a = [])); a.push(KR(k)); }
      for (const a of m.values()) a.sort((x, y) => x - y);
      return (sh.fix = m);
    }
    formulasIn(sh, g, out) {
      const m = this.fidx(sh); if (!m.size) return;
      const scan = (c, rows) => { let lo = 0, hi = rows.length; while (lo < hi) { const mid = (lo + hi) >> 1; if (rows[mid] < g.r1) lo = mid + 1; else hi = mid; } for (let i = lo; i < rows.length && rows[i] <= g.r2; i++) out.push([sh, K(rows[i], c)]); };
      if (g.c2 - g.c1 + 1 > m.size) { for (const [c, rows] of m) if (c >= g.c1 && c <= g.c2) scan(c, rows); }
      else for (let c = g.c1; c <= g.c2; c++) { const rows = m.get(c); if (rows) scan(c, rows); }
    }
    kids(sh, k) {
      const cell = sh.cells.get(k), out = [];
      if (!cell || cell.f == null) return out;
      for (const d of this.depsOf(sh, k, cell)) { const s = this.sheet(d.sheet); if (s) this.formulasIn(s, d, out); }
      return out;
    }
    computed(sh, k) {
      if (sh.val.has(k)) return sh.val.get(k);
      if (this.depth > 40) return this.CIRC;
      this.evaluate(sh, k);
      return sh.val.has(k) ? sh.val.get(k) : this.CIRC;
    }
    // 의존 칸부터 차례로(재귀 없이) 계산 — 긴 사슬도 스택이 넘치지 않는다
    evaluate(sh0, k0) {
      const visiting = new Set(), stack = [];
      const push = (sh, k) => { stack.push({ sh, k, kids: this.kids(sh, k), i: 0, circ: false }); visiting.add(FID(sh, k)); };
      push(sh0, k0);
      while (stack.length) {
        const fr = stack[stack.length - 1]; let next = null;
        while (fr.i < fr.kids.length) {
          const [s, k] = fr.kids[fr.i++];
          if (s.val.has(k)) continue;
          if (visiting.has(FID(s, k))) { fr.circ = true; continue; }
          next = [s, k]; break;
        }
        if (next) { push(next[0], next[1]); continue; }
        stack.pop(); visiting.delete(FID(fr.sh, fr.k));
        if (!fr.sh.val.has(fr.k)) fr.sh.val.set(fr.k, fr.circ ? this.CIRC : this.run(fr.sh, fr.k));
      }
    }
    run(sh, k) {
      const cell = sh.cells.get(k); if (!cell || cell.f == null) return null;
      const P = this.parser(this.depth); this.depth++;
      let r;
      try {
        r = P.parse(cell.f, { sheet: sh.name, row: KR(k) + 1, col: KC(k) + 1 });
        if (Array.isArray(r)) r = r[0] && r[0][0];
        if (r == null) r = 0;
        else if (typeof r === "object" && !(r instanceof this.FE)) r = this.FE.VALUE;
      } catch (e) {
        const msg = String((e && (e.message || (e.details && e.details.message))) || "");
        r = /not implemented/i.test(msg) ? this.FE.NAME : (e instanceof this.FE && e.error && e.error !== "#ERROR!" ? e : this.ERR);
        if (r === this.FE.NAME && cell.fr !== undefined) r = cell.fr;   // 모르는 함수 → 파일에 있던 값
      } finally { this.depth--; }
      return r;
    }
    // ---- 바뀐 칸에 기대는 수식들 다시 계산하게 표시 ----
    build() {
      const cellR = new Map(), rangeR = new Map(), vol = [];
      for (const sh of this.book.sheets) for (const [k, cell] of sh.cells) {
        if (cell.f == null) continue;
        const id = FID(sh, k), d = this.depsOf(sh, k, cell);
        if (d.volatile) vol.push(id);
        for (const x of d) {
          const s = this.sheet(x.sheet); if (!s) continue;
          if (x.r1 === x.r2 && x.c1 === x.c2) { const t = FID(s, K(x.r1, x.c1)); let set = cellR.get(t); if (!set) cellR.set(t, (set = [])); set.push(id); continue; }
          let b = rangeR.get(s.uid); if (!b) rangeR.set(s.uid, (b = { col: new Map(), wide: { tall: [], blk: new Map() } }));
          const e = { r1: x.r1, c1: x.c1, r2: x.r2, c2: x.c2, id };
          if (x.c2 - x.c1 > 32) { const b1 = x.r1 >> 8, b2 = Math.min(x.r2, MAXR - 1) >> 8; if (b2 - b1 > 16) b.wide.tall.push(e); else for (let i = b1; i <= b2; i++) { let q = b.wide.blk.get(i); if (!q) b.wide.blk.set(i, (q = [])); q.push(e); } }
          else {
            // 열마다 · 256행 묶음마다 나눠 둔다(행마다 =SUM(D2:AC2) 같은 수식이 10만 개여도 바뀐 칸 근처만 본다)
            const b1 = x.r1 >> 8, b2 = Math.min(x.r2, MAXR - 1) >> 8, tall = b2 - b1 > 16;
            for (let c = x.c1; c <= x.c2; c++) {
              let l = b.col.get(c); if (!l) b.col.set(c, (l = { tall: [], blk: new Map() }));
              if (tall) l.tall.push(e); else for (let i = b1; i <= b2; i++) { let q = l.blk.get(i); if (!q) l.blk.set(i, (q = [])); q.push(e); }
            }
          }
        }
      }
      this.graph = { cellR, rangeR, vol };
    }
    touch(sh, k, formulaChanged) {
      sh.val.delete(k);
      if (formulaChanged) { sh.deps.delete(k); sh.fix = null; this.graph = null; }
      this.pending.push([sh, k]);
    }
    flush() {
      if (!this.pending.length) return;
      if (!this.graph) this.build();
      const { cellR, rangeR, vol } = this.graph, seen = new Set(), q = this.pending; this.pending = [];
      const mark = (id) => { if (seen.has(id)) return; seen.add(id); const s = this.byUid(Math.floor(id / 34359738368)); if (!s) return; const k = id % 34359738368; s.val.delete(k); q.push([s, k]); };
      for (const id of vol) mark(id);
      while (q.length) {
        const [s, k] = q.pop();
        const a = cellR.get(FID(s, k)); if (a) for (const id of a) mark(id);
        const b = rangeR.get(s.uid); if (!b) continue;
        const r = KR(k), c = KC(k);
        const hit = (e) => { if (r >= e.r1 && r <= e.r2 && c >= e.c1 && c <= e.c2) mark(e.id); };
        const l = b.col.get(c); if (l) { for (const e of l.tall) hit(e); const q2 = l.blk.get(r >> 8); if (q2) for (const e of q2) hit(e); }
        for (const e of b.wide.tall) hit(e); { const q3 = b.wide.blk.get(r >> 8); if (q3) for (const e of q3) hit(e); }
      }
    }
    // 모양이 바뀌면(행 끼우기 등) 모두 처음부터
    reset() {
      for (const sh of this.book.sheets) { sh.val.clear(); sh.deps.clear(); sh.fix = null; sh.extOk = false; }
      this.graph = null; this.pending = [];
    }
    // 칸에 넣지 않은 수식 하나를 (r,c) 자리에서 계산(조건부 서식 · 유효성 검사용)
    evalAt(sh, f, r, c) {
      const P = this.parser(this.depth); this.depth++;
      try { let x = P.parse(f, { sheet: sh.name, row: r + 1, col: c + 1 }); if (Array.isArray(x)) x = x[0] && x[0][0]; return x; }
      catch (e) { return e instanceof this.FE ? e : this.ERR; }
      finally { this.depth--; }
    }
    computeAll() { for (const sh of this.book.sheets) for (const [k, cell] of sh.cells) if (cell.f != null) this.computed(sh, k); }
  }

  // ---- 큰 시트 빠른 읽기: <sheetData> 를 직접 훑는다(ExcelJS 의 칸 읽기 대신, 결과 모양은 같게) ----
  const XENT = { amp: "&", lt: "<", gt: ">", quot: '"', apos: "'" };
  function xmlText(s) { return s.indexOf("&") < 0 ? s : s.replace(/&(#x[0-9a-fA-F]+|#\d+|\w+);/g, (m, e) => (e[0] === "#" ? String.fromCodePoint(e[1] === "x" || e[1] === "X" ? parseInt(e.slice(2), 16) : +e.slice(1)) : XENT[e] ?? m)); }
  function xattr(a, n) {
    let i = a.indexOf(n + '="');
    while (i > 0) { const ch = a.charCodeAt(i - 1); if (ch === 32 || ch === 9 || ch === 10 || ch === 13) break; i = a.indexOf(n + '="', i + 1); }
    if (i < 0) return null; const j = i + n.length + 2; return a.slice(j, a.indexOf('"', j));
  }
  // <t> 글자만 이어 붙인다(<rPh> 읽는 법 표기는 뺌)
  function tTexts(s) {
    if (s.indexOf("<rPh") >= 0) s = s.replace(/<rPh\b[\s\S]*?<\/rPh>/g, "");
    let out = "", p = 0;
    for (;;) {
      const a = s.indexOf("<t", p); if (a < 0) break;
      const ch = s.charCodeAt(a + 2); if (ch !== 62 && ch !== 32 && ch !== 47) { p = a + 2; continue; }
      const b = s.indexOf(">", a); if (s.charCodeAt(b - 1) === 47) { p = b + 1; continue; }
      const e = s.indexOf("</t>", b); out += s.slice(b + 1, e); p = e + 4;
    }
    return xmlText(out);
  }
  // 공유 문자열: 글자 배열과 서식 있는(rich) 항목 번호
  function parseSst(xml) {
    const list = [], rich = [];
    if (!xml) return { list, rich };
    let p = 0;
    for (;;) {
      const a = xml.indexOf("<si", p); if (a < 0) break;
      const b = xml.indexOf(">", a);
      if (xml.charCodeAt(b - 1) === 47) { list.push(""); p = b + 1; continue; }
      const e = xml.indexOf("</si>", b), body = xml.slice(b + 1, e);
      if (/<r[ >]/.test(body)) { rich.push(list.length); list.push(tTexts(body)); } else list.push(tTexts(body));
      p = e + 5;
    }
    return { list, rich };
  }
  // o: { sst(배열), style(i) → 스타일|undefined, cells, rowMeta, val, FE }  반환: 칸 수
  const FAST_C = /<c r="([A-Z]{1,3})\d+"(?: s="(\d+)")?(?: t="([a-zA-Z]+)")?(?:\/>| \/>|>(?:<f>([^<]*)<\/f>)?(?:<v>([^<]*)<\/v>)?<\/c>)/y;
  function parseSheetData(xml, from, to, o) {
    const { cells, rowMeta, val, sst, style, FE, gap } = o;
    // o.st 가 있으면 이어 읽기(o.maxRows 행씩) — 큰 시트를 첫 화면 먼저, 나머지는 뒤에서
    const S = o.st || (o.st = { p: from, rn: -1, shared: new Map(), done: false }), shared = S.shared, maxRows = o.maxRows || 0, pre = o.pre && o.pre.size ? o.pre : null;
    // 먼저 들어온 자리표 칸(메모 · 링크)은 진짜 칸에 옮겨 붙인다
    const put = pre ? (k, c) => { const x = pre.get(k); if (x) { if (x.note && !c.note) c.note = x.note; if (x.link && !c.link) c.link = x.link; } cells.set(k, c); } : (k, c) => cells.set(k, c);
    let p = S.p, rn = S.rn, n = 0, rows = 0;
    for (;;) {
      const rs = xml.indexOf("<row", p); if (rs < 0 || rs >= to) { S.done = true; break; }
      if (maxRows && rows >= maxRows) break;
      rows++;
      const re = xml.indexOf(">", rs), selfR = xml.charCodeAt(re - 1) === 47, ra = xml.slice(rs + 4, selfR ? re - 1 : re);
      const rr = xattr(ra, "r"); rn = rr ? +rr - 1 : rn + 1;
      if (ra.indexOf("ht=") >= 0 || ra.indexOf("hidden=") >= 0 || ra.indexOf("outlineLevel=") >= 0) {
        const m = {}, ht = xattr(ra, "ht"), hd = xattr(ra, "hidden"), ol = xattr(ra, "outlineLevel");
        if (ht && +ht) m.h = Math.round(+ht * 4 / 3);
        if (hd === "1" || hd === "true") m.hidden = true;
        if (ol && +ol) m.outline = +ol;
        if (m.h != null || m.hidden || m.outline) rowMeta.set(rn, m);
      }
      if (selfR) { p = re + 1; continue; }
      const rend = xml.indexOf("</row>", re);
      let q = re + 1, cn = -1, seen = 0, maxc = -1;
      const base = rn * 16384, rs0 = gap ? xattr(ra, "s") : null;
      for (;;) {
        const cs = xml.indexOf("<c", q); if (cs < 0 || cs >= rend) break;
        const c2 = xml.charCodeAt(cs + 2); if (c2 !== 32 && c2 !== 62 && c2 !== 47 && c2 !== 9 && c2 !== 10 && c2 !== 13) { q = cs + 2; continue; }
        // 흔한 모양은 정규식 한 번으로
        FAST_C.lastIndex = cs;
        const m = FAST_C.exec(xml);
        if (m) {
          q = FAST_C.lastIndex;
          const L = m[1]; cn = L.length === 1 ? L.charCodeAt(0) - 65 : L.length === 2 ? (L.charCodeAt(0) - 64) * 26 + L.charCodeAt(1) - 65 : ((L.charCodeAt(0) - 64) * 26 + L.charCodeAt(1) - 64) * 26 + L.charCodeAt(2) - 65;
          seen++; if (cn > maxc) maxc = cn;
          const st = m[2] ? style(+m[2]) : undefined, t = m[3], fx = m[4], vt = m[5];
          let v = null;
          if (vt !== undefined) {
            if (t === undefined || t === "n") { v = vt === "" ? null : +vt; if (v !== v) v = null; }
            else if (t === "s") v = sst[+vt] ?? "";
            else if (t === "str") v = xmlText(vt);
            else if (t === "b") v = vt === "1" || vt === "true";
            else if (t === "e") v = { error: xmlText(vt) };
            else if (t === "d") { const d = new Date(vt); v = isNaN(d) ? xmlText(vt) : dateToSerial(d); }
            else v = xmlText(vt);
          }
          if (fx) {
            const c = { v: null, f: stripXlfn(xmlText(fx)) };
            let fr = v; if (fr && typeof fr === "object" && fr.error) fr = new FE(fr.error);
            if (fr !== null) { c.fr = fr; val.set(base + cn, fr); }
            if (st) c.s = st;
            put(base + cn, c); n++; continue;
          }
          if (v == null && !st) continue;
          const c = st ? { v, s: st } : { v };
          put(base + cn, c); n++; continue;
        }
        const ce = xml.indexOf(">", cs), selfC = xml.charCodeAt(ce - 1) === 47, ca = xml.slice(cs + 2, selfC ? ce - 1 : ce);
        const ref = xattr(ca, "r");
        if (ref) { let c = 0, i = 0; for (; i < ref.length; i++) { const k = ref.charCodeAt(i); if (k < 65) break; c = c * 26 + (k > 96 ? k - 96 : k - 64); } cn = c - 1; } else cn++;
        seen++; if (cn > maxc) maxc = cn;
        let inner = "";
        if (selfC) q = ce + 1; else { const e = xml.indexOf("</c>", ce); inner = xml.slice(ce + 1, e); q = e + 4; }
        const si = xattr(ca, "s"), st = si ? style(+si) : undefined, t = xattr(ca, "t");
        let vt = null, ftxt = null, fa = "";
        if (inner) {
          const vi = inner.indexOf("<v");
          if (vi >= 0) { const vb = inner.indexOf(">", vi); if (inner.charCodeAt(vb - 1) !== 47) vt = inner.slice(vb + 1, inner.indexOf("</v>", vb)); else vt = ""; }
          const fi = inner.indexOf("<f");
          if (fi >= 0 && (inner.charCodeAt(fi + 2) === 32 || inner.charCodeAt(fi + 2) === 62 || inner.charCodeAt(fi + 2) === 47)) {
            const fb = inner.indexOf(">", fi), selfF = inner.charCodeAt(fb - 1) === 47; fa = inner.slice(fi + 2, selfF ? fb - 1 : fb);
            ftxt = selfF ? "" : xmlText(inner.slice(fb + 1, inner.indexOf("</f>", fb)));
          }
          if (t === "inlineStr" && vt == null) { const ii = inner.indexOf("<is"); if (ii >= 0) vt = inner.slice(ii, inner.indexOf("</is>", ii)); }
        }
        let v = null;
        if (vt != null) {
          if (t === "s") v = sst[+vt] ?? "";
          else if (t === "str") v = xmlText(vt);
          else if (t === "inlineStr") { v = vt.startsWith("<is") ? tTexts(vt) : xmlText(vt); if (v === "") v = null; }
          else if (t === "b") v = vt === "1" || vt === "true";
          else if (t === "e") v = { error: xmlText(vt) };
          else if (t === "d") { const d = new Date(vt); v = isNaN(d) ? xmlText(vt) : dateToSerial(d); }
          else { v = vt === "" ? null : +vt; if (v !== v) v = null; }
        }
        let f;
        if (ftxt != null) {
          const ft = xattr(fa, "t");
          if (ft === "shared") {
            const sid = xattr(fa, "si");
            if (ftxt) { if (sid != null) shared.set(sid, { f: ftxt, r: rn, c: cn }); f = ftxt; }
            else { const m = shared.get(sid); if (m) f = moveRefs(m.f, rn - m.r, cn - m.c); }
          } else if (ft !== "dataTable" && ftxt) f = ftxt;
          if (f != null) {
            const c = { v: null, f: stripXlfn(f) };
            if (ft === "array") { const ar = xattr(fa, "ref"); if (ar) c.arr = ar; }
            let fr = v;
            if (fr && typeof fr === "object" && fr.error) fr = new FE(fr.error);
            if (fr !== null && fr !== undefined) { c.fr = fr; val.set(base + cn, fr); }
            if (st) c.s = st;
            put(base + cn, c); n++;
            continue;
          }
        }
        if (v == null && !st) continue;
        const c = { v }; if (st) c.s = st;
        put(base + cn, c); n++;
      }
      // ExcelJS 처럼: 행 안 빈자리(첫 칸 ~ 마지막 칸)는 행 · 열 서식을 물려받은 빈 칸이 된다
      if (gap && seen <= maxc) for (let c = 0; c <= maxc; c++) { const k = base + c; if (cells.has(k)) continue; const st = gap(rs0, c); if (st) { cells.set(k, { v: null, s: st }); n++; } }
      p = rend + 6;
    }
    S.p = p; S.rn = rn;
    return n;
  }

  window.FxSheetCore = { MAXR, MAXC, K, KR, KC, colName, colIdx, addr, rangeName, quoteSheet, scanRefs, fmtTok, mapRefs, shiftRefs, moveRefs, renameRefs, parseRef, addXlfn, stripXlfn, dateToSerial, ymdSerial, EPOCH, Calc, parseSst, parseSheetData, xmlText };
})();
